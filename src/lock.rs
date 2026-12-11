//! Locks Explorer Quick Access backing files and gates cooperating wincent mutations.
//!
//! While a target is locked, its backing file is not writable through new
//! handles, and cooperating wincent instances reject mutations.
//! Explorer operations may still report success, time out, or create Recent
//! shortcuts while the lock is held.
//! Windows may still create Recent-folder `.lnk` shortcuts during the lock.
//!
//! # Behavior notes
//!
//! - Gate files (`.wincent-*.lock`) are created in the current user's Recent
//!   folder with `OPEN_ALWAYS` and persist after the handles are released.
//!   They are not `.lnk` files and are ignored by Recent-shortcut cleanup.
//! - Gates are acquired in Recent Files then Frequent Folders order; backing
//!   files are locked in the same order. The order is kept consistent to avoid
//!   cross-process lock inversion.
//! - `MutationPermit` opens shared gates: cooperating mutations may run
//!   concurrently, but they are rejected while an exclusive
//!   `QuickAccessLock` gate is held. `QuickAccessLock` opens exclusive gates.
//! - Gate files are advisory for cooperating wincent instances. Backing-file
//!   sharing is enforced by the operating system for new handles.
//!
//! # Cleanup semantics
//!
//! [`QuickAccessLock::unlock_and_cleanup`] captures the initial `.lnk` set after
//! the gates and backing-file handles are acquired, removes paths absent from
//! that snapshot, and reports per-path failures. Cleanup is best-effort and
//! not transactional. A missing link counts as cleaned. Links created after
//! the final snapshot are not removed. The lock handles are released even when
//! snapshotting fails.

use crate::error::WincentError;
use crate::platform::path::{normalize_path_lightweight, normalized_paths_equal};
use crate::platform::windows::{
    AUTOMATIC_DESTINATIONS_DIR, FREQUENT_FOLDERS_AUTOMATIC_DESTINATION,
    RECENT_FILES_AUTOMATIC_DESTINATION, get_windows_recent_folder, os_str_to_wide_null,
};
use crate::recent_links::recent_lnk_paths;
use crate::{QuickAccess, WincentResult};
use std::fs::{self, File, OpenOptions};
use std::io;
use std::os::windows::fs::OpenOptionsExt;
use std::os::windows::io::{FromRawHandle, OwnedHandle};
use std::path::{Path, PathBuf};
use windows::Win32::Foundation::{ERROR_SHARING_VIOLATION, GENERIC_READ};
use windows::Win32::Storage::FileSystem::{
    CreateFileW, FILE_ATTRIBUTE_NORMAL, FILE_SHARE_MODE, FILE_SHARE_NONE, FILE_SHARE_READ,
    OPEN_ALWAYS,
};
use windows::core::PCWSTR;

const RECENT_GATE: &str = ".wincent-recent-files.lock";
const FREQUENT_GATE: &str = ".wincent-frequent-folders.lock";

/// Quick Access backing file set to lock.
///
/// Locking a target rejects cooperating wincent mutations and inhibits writes
/// to the corresponding Explorer backing file while the lock is held.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum QuickAccessLockTarget {
    /// Lock the Recent Files automatic destination file.
    ///
    /// Recent Files mutations through wincent are rejected while this lock is
    /// held. Frequent Folders clears are also rejected because they remove
    /// matching Recent shortcuts.
    RecentFiles,
    /// Lock the Frequent Folders automatic destination file.
    ///
    /// Frequent Folders mutations through wincent are rejected while this lock is held.
    FrequentFolders,
    /// Lock both Recent Files and Frequent Folders automatic destination files.
    ///
    /// Mutations through wincent are rejected for both categories while held.
    All,
}

impl QuickAccessLockTarget {
    /// Returns the user-facing name of this lock target.
    #[must_use]
    pub const fn as_str(self) -> &'static str {
        match self {
            Self::RecentFiles => "Recent Files",
            Self::FrequentFolders => "Frequent Folders",
            Self::All => "All",
        }
    }

    const fn categories(self) -> &'static [LockCategory] {
        match self {
            Self::RecentFiles => &[LockCategory::RecentFiles],
            Self::FrequentFolders => &[LockCategory::FrequentFolders],
            Self::All => &[LockCategory::RecentFiles, LockCategory::FrequentFolders],
        }
    }

    const fn single_category(self) -> Option<LockCategory> {
        match self {
            Self::RecentFiles => Some(LockCategory::RecentFiles),
            Self::FrequentFolders => Some(LockCategory::FrequentFolders),
            Self::All => None,
        }
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum LockCategory {
    RecentFiles,
    FrequentFolders,
}

impl LockCategory {
    const fn target(self) -> QuickAccessLockTarget {
        match self {
            Self::RecentFiles => QuickAccessLockTarget::RecentFiles,
            Self::FrequentFolders => QuickAccessLockTarget::FrequentFolders,
        }
    }

    const fn gate_file(self) -> &'static str {
        match self {
            Self::RecentFiles => RECENT_GATE,
            Self::FrequentFolders => FREQUENT_GATE,
        }
    }

    const fn automatic_destination(self) -> &'static str {
        match self {
            Self::RecentFiles => RECENT_FILES_AUTOMATIC_DESTINATION,
            Self::FrequentFolders => FREQUENT_FOLDERS_AUTOMATIC_DESTINATION,
        }
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum GateAccess {
    Shared,
    Exclusive,
}

impl GateAccess {
    const fn share_mode(self) -> FILE_SHARE_MODE {
        match self {
            Self::Shared => FILE_SHARE_READ,
            Self::Exclusive => FILE_SHARE_NONE,
        }
    }
}

impl std::fmt::Display for QuickAccessLockTarget {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        f.write_str(self.as_str())
    }
}

impl From<QuickAccess> for QuickAccessLockTarget {
    fn from(value: QuickAccess) -> Self {
        match value {
            QuickAccess::RecentFiles => Self::RecentFiles,
            QuickAccess::FrequentFolders => Self::FrequentFolders,
            QuickAccess::All => Self::All,
        }
    }
}

/// Results from cleaning up shortcuts while releasing a Quick Access lock.
///
/// Cleanup paths are reported in sorted order. Missing paths are counted as
/// cleaned; only actual removal failures are listed in
/// [`UnlockReport::cleanup_failures`].
#[must_use = "inspect cleanup failures before discarding an unlock report"]
#[derive(Debug)]
#[non_exhaustive]
pub struct UnlockReport {
    cleaned_shortcuts: Vec<PathBuf>,
    cleanup_failures: Vec<ShortcutCleanupFailure>,
}

impl UnlockReport {
    /// Recent `.lnk` paths that were removed or were already absent.
    #[must_use]
    pub fn cleaned_shortcuts(&self) -> &[PathBuf] {
        &self.cleaned_shortcuts
    }

    /// Recent `.lnk` paths that could not be removed.
    #[must_use]
    pub fn cleanup_failures(&self) -> &[ShortcutCleanupFailure] {
        &self.cleanup_failures
    }

    /// Returns `true` when every discovered shortcut was cleaned up.
    #[must_use]
    pub fn is_complete(&self) -> bool {
        self.cleanup_failures.is_empty()
    }
}

/// A Recent `.lnk` file that could not be removed during unlock cleanup.
#[derive(Debug)]
#[non_exhaustive]
pub struct ShortcutCleanupFailure {
    path: PathBuf,
    error: io::Error,
}

impl ShortcutCleanupFailure {
    /// Returns the shortcut path that could not be removed.
    #[must_use]
    pub fn path(&self) -> &Path {
        &self.path
    }

    /// Returns the filesystem error raised while removing the shortcut.
    #[must_use]
    pub fn error(&self) -> &io::Error {
        &self.error
    }
}

/// Holds category admission gates and locks backing files.
///
/// While this guard is alive, Explorer cannot update the locked automatic
/// destination files. Mutations made through cooperating wincent instances
/// return [`WincentError::QuickAccessLocked`] for a locked category. Other
/// Explorer/Shell clients may still report success or time out even when a
/// backing-file write is denied.
///
/// The manager owns this value. Dropping it releases the backing-file locks
/// before the admission gates.
#[must_use = "dropping the lock releases the Quick Access backing files"]
pub(crate) struct QuickAccessLock {
    recent_folder: PathBuf,
    initial_lnk_paths: Vec<PathBuf>,
    /// Held only for their Drop behavior; keeping these handles open is the lock.
    _locks: Vec<LockedFile>,
    // Field order is intentional: `_locks` must drop before `_gates`.
    _gates: Vec<MutationPermit>,
}

/// Shared admission gates for both Quick Access categories.
///
/// Named fields keep callers from depending on the order of a vector.
#[must_use = "dropping the permits releases the Quick Access mutation gates"]
pub(crate) struct MutationPermits {
    recent: MutationPermit,
    frequent: MutationPermit,
}

impl MutationPermits {
    /// Pairs permits in `recent_files`, `frequent_folders` order.
    pub(crate) fn new(recent: MutationPermit, frequent: MutationPermit) -> Self {
        Self { recent, frequent }
    }

    /// Returns `(recent_files, frequent_folders)` permits.
    pub(crate) fn into_parts(self) -> (MutationPermit, MutationPermit) {
        (self.recent, self.frequent)
    }
}

/// An admission handle retained by a Shell worker after caller timeout.
///
/// Shared permits admit concurrent cooperating mutations; they gate against
/// exclusive [`QuickAccessLock`] operations rather than against each other.
#[must_use = "dropping the permit releases the Quick Access mutation gate"]
pub(crate) struct MutationPermit {
    _handle: OwnedHandle,
}

impl MutationPermit {
    pub(crate) fn acquire_all() -> WincentResult<MutationPermits> {
        let recent_folder = PathBuf::from(get_windows_recent_folder()?);
        let recent = Self::open_gate(
            LockCategory::RecentFiles,
            &recent_folder,
            GateAccess::Shared,
        )?;
        let frequent = Self::open_gate(
            LockCategory::FrequentFolders,
            &recent_folder,
            GateAccess::Shared,
        )?;
        Ok(MutationPermits { recent, frequent })
    }

    pub(crate) fn acquire_one(target: QuickAccessLockTarget) -> WincentResult<Self> {
        let category = target.single_category().ok_or_else(|| {
            WincentError::InvalidArgument(
                "QuickAccessLockTarget::All requires MutationPermit::acquire_all".into(),
            )
        })?;
        let recent_folder = PathBuf::from(get_windows_recent_folder()?);
        Self::open_gate(category, &recent_folder, GateAccess::Shared)
    }

    fn acquire_in_folder(
        target: QuickAccessLockTarget,
        recent_folder: &Path,
        access: GateAccess,
    ) -> WincentResult<Vec<Self>> {
        target
            .categories()
            .iter()
            .map(|&category| Self::open_gate(category, recent_folder, access))
            .collect()
    }

    fn open_gate(
        category: LockCategory,
        recent_folder: &Path,
        access: GateAccess,
    ) -> WincentResult<Self> {
        let path = recent_folder.join(category.gate_file());
        let wide_path = os_str_to_wide_null(path.as_os_str());
        // SAFETY: `wide_path` is null-terminated and lives through CreateFileW.
        // A successful handle is transferred to OwnedHandle for RAII cleanup.
        let handle = unsafe {
            CreateFileW(
                PCWSTR::from_raw(wide_path.as_ptr()),
                GENERIC_READ.0,
                access.share_mode(),
                None,
                OPEN_ALWAYS,
                FILE_ATTRIBUTE_NORMAL,
                None,
            )
        }
        .map_err(|error| {
            if is_sharing_violation(&error) {
                match access {
                    GateAccess::Shared => WincentError::QuickAccessLocked {
                        target: category.target(),
                    },
                    GateAccess::Exclusive => WincentError::SystemError(format!(
                        "Quick Access category {} is already locked or has an active mutation",
                        category.target()
                    )),
                }
            } else {
                WincentError::operation_context(
                    format!(
                        "Failed to open Quick Access admission file '{}'",
                        path.display()
                    ),
                    error,
                )
            }
        })?;
        // SAFETY: CreateFileW returned an owned handle and no other owner exists.
        let handle = unsafe { OwnedHandle::from_raw_handle(handle.0) };
        Ok(Self { _handle: handle })
    }
}

fn is_sharing_violation(error: &windows::core::Error) -> bool {
    error.code() == ERROR_SHARING_VIOLATION.into()
}

impl QuickAccessLock {
    pub(crate) fn lock_target(target: QuickAccessLockTarget) -> WincentResult<Self> {
        let recent_folder = PathBuf::from(get_windows_recent_folder()?);
        Self::lock_target_in_recent_folder(target, recent_folder)
    }

    pub(crate) fn lock_target_in_recent_folder(
        target: QuickAccessLockTarget,
        recent_folder: PathBuf,
    ) -> WincentResult<Self> {
        let gates =
            MutationPermit::acquire_in_folder(target, &recent_folder, GateAccess::Exclusive)?;
        let automatic_destinations = recent_folder.join(AUTOMATIC_DESTINATIONS_DIR);
        let categories = target.categories();
        let mut locks = Vec::with_capacity(categories.len());
        for &category in categories {
            let path = automatic_destinations.join(category.automatic_destination());
            locks.push(LockedFile::open(&path)?);
        }
        let initial_lnk_paths = recent_lnk_paths(&recent_folder)?;

        Ok(Self {
            recent_folder,
            initial_lnk_paths,
            _locks: locks,
            _gates: gates,
        })
    }

    /// Cleans up new Recent shortcuts and releases all held handles.
    ///
    /// # Errors
    ///
    /// Returns an error if the current Recent shortcut set cannot be
    /// enumerated. The lock handles are released even when this method returns
    /// an error.
    pub(crate) fn unlock_and_cleanup(self) -> WincentResult<UnlockReport> {
        let current_lnk_paths = recent_lnk_paths(&self.recent_folder)?;
        let new_lnk_paths = diff_new_paths(&self.initial_lnk_paths, &current_lnk_paths);
        Ok(cleanup_shortcuts(new_lnk_paths))
    }
}

fn cleanup_shortcuts(paths: Vec<PathBuf>) -> UnlockReport {
    cleanup_shortcuts_with(paths, |path| fs::remove_file(path))
}

fn cleanup_shortcuts_with<F>(paths: Vec<PathBuf>, mut remove: F) -> UnlockReport
where
    F: FnMut(&Path) -> io::Result<()>,
{
    let mut cleaned_shortcuts = Vec::new();
    let mut cleanup_failures = Vec::new();

    for path in paths {
        match remove(&path) {
            Ok(()) => cleaned_shortcuts.push(path),
            Err(error) if error.kind() == io::ErrorKind::NotFound => {
                cleaned_shortcuts.push(path);
            }
            Err(error) => cleanup_failures.push(ShortcutCleanupFailure { path, error }),
        }
    }

    UnlockReport {
        cleaned_shortcuts,
        cleanup_failures,
    }
}

/// Keeps an automatic destination file open with a read-only share mode.
struct LockedFile {
    _file: File,
}

impl LockedFile {
    fn open(path: &Path) -> WincentResult<Self> {
        let file = OpenOptions::new()
            .read(true)
            .share_mode(FILE_SHARE_READ.0)
            .open(path)
            .map_err(|error| {
                WincentError::operation_context(
                    format!("Failed to lock '{}'", path.display()),
                    error,
                )
            })?;

        Ok(Self { _file: file })
    }
}

fn normalized_path(path: &Path) -> String {
    normalize_path_lightweight(path.to_string_lossy().as_ref())
}

fn diff_new_paths(initial: &[PathBuf], current: &[PathBuf]) -> Vec<PathBuf> {
    // Both path sets are direct children of the same Recent folder. Lexical
    // Windows comparison is sufficient here; canonicalization would add I/O
    // without changing the result.
    let initial_paths: Vec<String> = initial.iter().map(|path| normalized_path(path)).collect();

    current
        .iter()
        .filter(|path| {
            let path = normalized_path(path);
            !initial_paths
                .iter()
                .any(|initial_path| normalized_paths_equal(initial_path, &path))
        })
        .cloned()
        .collect()
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn quick_access_lock_is_send_and_sync() {
        fn assert_send<T: Send>() {}
        fn assert_sync<T: Sync>() {}

        assert_send::<QuickAccessLock>();
        assert_sync::<QuickAccessLock>();
    }

    #[test]
    fn lock_target_variants_are_distinct() {
        assert_ne!(
            QuickAccessLockTarget::RecentFiles,
            QuickAccessLockTarget::FrequentFolders
        );
        assert_ne!(
            QuickAccessLockTarget::RecentFiles,
            QuickAccessLockTarget::All
        );
        assert_ne!(
            QuickAccessLockTarget::FrequentFolders,
            QuickAccessLockTarget::All
        );
    }

    #[test]
    fn quick_access_maps_to_lock_target() {
        assert_eq!(
            QuickAccessLockTarget::from(QuickAccess::RecentFiles),
            QuickAccessLockTarget::RecentFiles
        );
        assert_eq!(
            QuickAccessLockTarget::from(QuickAccess::FrequentFolders),
            QuickAccessLockTarget::FrequentFolders
        );
        assert_eq!(
            QuickAccessLockTarget::from(QuickAccess::All),
            QuickAccessLockTarget::All
        );
    }

    #[test]
    fn acquire_one_rejects_all_before_system_access() {
        let result = MutationPermit::acquire_one(QuickAccessLockTarget::All);

        assert!(matches!(
            result,
            Err(WincentError::InvalidArgument(message))
                if message == "QuickAccessLockTarget::All requires MutationPermit::acquire_all"
        ));
    }

    #[test]
    fn lock_categories_cover_target_variants() {
        assert_eq!(
            QuickAccessLockTarget::RecentFiles.categories(),
            &[LockCategory::RecentFiles]
        );
        assert_eq!(
            QuickAccessLockTarget::FrequentFolders.categories(),
            &[LockCategory::FrequentFolders]
        );
        assert_eq!(
            QuickAccessLockTarget::All.categories(),
            &[LockCategory::RecentFiles, LockCategory::FrequentFolders]
        );
    }

    #[test]
    fn lock_category_files_match_explorer_destinations() {
        assert_eq!(LockCategory::RecentFiles.gate_file(), RECENT_GATE);
        assert_eq!(
            LockCategory::RecentFiles.automatic_destination(),
            RECENT_FILES_AUTOMATIC_DESTINATION
        );
        assert_eq!(LockCategory::FrequentFolders.gate_file(), FREQUENT_GATE);
        assert_eq!(
            LockCategory::FrequentFolders.automatic_destination(),
            FREQUENT_FOLDERS_AUTOMATIC_DESTINATION
        );
    }

    #[test]
    fn gate_access_maps_to_windows_share_modes() {
        assert_eq!(GateAccess::Shared.share_mode(), FILE_SHARE_READ);
        assert_eq!(GateAccess::Exclusive.share_mode(), FILE_SHARE_NONE);
    }

    #[test]
    fn gate_share_modes_allow_shared_opens_and_reject_exclusive_conflicts() -> WincentResult<()> {
        let recent_folder = tempfile::tempdir()?;
        let first = MutationPermit::open_gate(
            LockCategory::RecentFiles,
            recent_folder.path(),
            GateAccess::Shared,
        )?;
        let second = MutationPermit::open_gate(
            LockCategory::RecentFiles,
            recent_folder.path(),
            GateAccess::Shared,
        )?;
        drop(second);
        drop(first);

        let exclusive = MutationPermit::open_gate(
            LockCategory::RecentFiles,
            recent_folder.path(),
            GateAccess::Exclusive,
        )?;
        let error = MutationPermit::open_gate(
            LockCategory::RecentFiles,
            recent_folder.path(),
            GateAccess::Shared,
        )
        .err()
        .expect("shared gate must fail while the exclusive gate is held");
        assert!(matches!(error, WincentError::QuickAccessLocked { .. }));
        drop(exclusive);

        let after = MutationPermit::open_gate(
            LockCategory::RecentFiles,
            recent_folder.path(),
            GateAccess::Shared,
        )?;
        drop(after);
        Ok(())
    }

    #[test]
    fn diff_new_paths_reports_only_paths_absent_from_initial_snapshot() {
        let initial = vec![PathBuf::from("a.lnk"), PathBuf::from("b.lnk")];
        let current = vec![
            PathBuf::from("a.lnk"),
            PathBuf::from("b.lnk"),
            PathBuf::from("c.lnk"),
        ];

        assert_eq!(
            diff_new_paths(&initial, &current),
            vec![PathBuf::from("c.lnk")]
        );
    }

    #[test]
    fn diff_new_paths_uses_windows_path_comparison() {
        let initial = vec![PathBuf::from("C:\\Users\\Me\\Recent\\Example.LNK")];
        let current = vec![
            PathBuf::from("c:/users/me/recent/example.lnk"),
            PathBuf::from("C:\\Users\\Me\\Recent\\New.lnk"),
        ];

        assert_eq!(
            diff_new_paths(&initial, &current),
            vec![PathBuf::from("C:\\Users\\Me\\Recent\\New.lnk")]
        );
    }

    #[test]
    fn diff_new_paths_matches_non_ascii_case_variants() {
        let initial = vec![PathBuf::from("C:\\Users\\Me\\Recent\\CAFÉ.LNK")];
        let current = vec![
            PathBuf::from("c:/users/me/recent/café.lnk"),
            PathBuf::from("C:\\Users\\Me\\Recent\\New.lnk"),
        ];

        assert_eq!(
            diff_new_paths(&initial, &current),
            vec![PathBuf::from("C:\\Users\\Me\\Recent\\New.lnk")]
        );
    }

    #[test]
    fn cleanup_report_classifies_removed_absent_and_failed_paths_without_file_system_access() {
        let removed = PathBuf::from("removed.lnk");
        let absent = PathBuf::from("absent.lnk");
        let denied = PathBuf::from("denied.lnk");

        let report = cleanup_shortcuts_with(
            vec![removed.clone(), absent.clone(), denied.clone()],
            |path| {
                if path == absent {
                    Err(io::Error::from(io::ErrorKind::NotFound))
                } else if path == denied {
                    Err(io::Error::from(io::ErrorKind::PermissionDenied))
                } else {
                    Ok(())
                }
            },
        );

        assert_eq!(report.cleaned_shortcuts(), &[removed, absent]);
        assert_eq!(report.cleanup_failures().len(), 1);
        assert_eq!(report.cleanup_failures()[0].path(), denied);
        assert!(!report.is_complete());
    }

    #[test]
    fn cleanup_report_is_complete_when_every_path_is_already_absent() {
        let path = PathBuf::from("already-absent.lnk");

        let report = cleanup_shortcuts_with(vec![path.clone()], |_| {
            Err(io::Error::from(io::ErrorKind::NotFound))
        });

        assert_eq!(report.cleaned_shortcuts(), &[path]);
        assert!(report.cleanup_failures().is_empty());
        assert!(report.is_complete());
    }
}
