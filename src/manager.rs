//! Synchronous facade for Windows Quick Access operations.
//!
//! ## Snapshots and preflight
//!
//! Queries return UI-visible `DestList` snapshots. Add duplicate detection and
//! Recent Files removal use the same UI-visible snapshot, so hidden entries
//! and Recent entries outside the result window are not matched. Frequent
//! Folders removal checks persisted pin state inside the backend.
//!
//! ## Paths and timeouts
//!
//! Add and remove operations resolve relative paths to absolute paths before
//! validation and Shell dispatch. The configured timeout covers Shell/COM work
//! and Explorer refresh; path metadata, `DestList`, and registry reads are not
//! timeout-bounded.
//!
//! ## Locking
//!
//! Manager clones share one lock state. Lock acquisition performs I/O without
//! holding the state mutex, so concurrent operations report
//! [`WincentError::ManagerAlreadyLocked`] or
//! [`WincentError::ManagerNotLocked`]. Holding a [`QuickAccessItem`] keeps a
//! manager handle and can extend the lock state lifetime.

use crate::{
    QuickAccess, VisibilityTarget, WincentResult,
    backend::{QuickAccessBackend, SystemQuickAccessBackend},
    clear,
    destlist::{DestListEntry, DestListManager},
    error::WincentError,
    lock::{QuickAccessLock, QuickAccessLockTarget, UnlockReport},
    platform::path::{PathComparisonCache, PathType, path_to_absolute_shell_string},
    visible,
};
use std::fmt;
use std::path::{Path, PathBuf};
use std::sync::{Arc, Mutex, PoisonError};
use std::time::Duration;

/// Read-only source of UI-visible `DestList` entries.
///
/// This is separate from [`QuickAccessBackend`] so queries and mutations can be
/// substituted independently in tests.
pub(crate) trait ItemSource: Send + Sync {
    fn ui_entries(&self, category: QuickAccess) -> WincentResult<Vec<DestListEntry>>;
}

impl ItemSource for DestListManager {
    fn ui_entries(&self, category: QuickAccess) -> WincentResult<Vec<DestListEntry>> {
        Self::ui_entries(self, category)
    }
}

/// An item in a UI-visible Recent Files or Frequent Folders query.
///
/// The position and pin state are a snapshot, and the position is not a stable
/// identifier. Removal uses the item's category and path, not its position; a
/// failed removal consumes the snapshot.
///
/// An item keeps a handle to its manager, so holding it can extend the
/// manager's lock state lifetime.
#[derive(Clone, Debug)]
#[non_exhaustive]
pub struct QuickAccessItem {
    path: PathBuf,
    index: usize,
    is_pinned: bool,
    category: QuickAccess,
    manager: QuickAccessManager,
}

impl QuickAccessItem {
    /// Returns the resolved path shown for this item.
    #[must_use]
    pub fn path(&self) -> &Path {
        &self.path
    }

    /// Returns the zero-based position within this item's category at query time.
    ///
    /// This is a snapshot position, not a stable identifier.
    #[must_use]
    pub const fn index(&self) -> usize {
        self.index
    }

    /// Returns the pin state recorded when this item was queried.
    #[must_use]
    pub const fn is_pinned(&self) -> bool {
        self.is_pinned
    }

    /// Removes this item through the Shell, checking current Frequent pin state.
    ///
    /// Removal uses the category captured at query time and does not require
    /// the target path to still exist.
    ///
    /// # Errors
    ///
    /// Returns `NotInQuickAccess` when the item has disappeared, `QuickAccessLocked`
    /// for a cooperating lock, or a Shell error. A timeout leaves the mutation
    /// outcome unknown; query again before retrying.
    pub fn remove(self) -> WincentResult<()> {
        let path = path_to_absolute_shell_string(&self.path)?;
        self.manager.remove_in_category(&path, self.category)
    }
}

/// Builder for configuring [`QuickAccessManager`].
///
/// # Examples
///
/// ```rust
/// use std::time::Duration;
/// use wincent::prelude::QuickAccessManager;
///
/// let manager = QuickAccessManager::builder()
///     .timeout(Duration::from_secs(30))
///     .build();
///
/// assert_eq!(manager.timeout(), Duration::from_secs(30));
/// ```
#[derive(Clone)]
#[must_use]
pub struct QuickAccessManagerBuilder {
    timeout: Duration,
    backend: Arc<dyn QuickAccessBackend>,
    destlist: Arc<dyn ItemSource>,
}

impl fmt::Debug for QuickAccessManagerBuilder {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        f.debug_struct("QuickAccessManagerBuilder")
            .field("timeout", &self.timeout)
            .finish_non_exhaustive()
    }
}

impl Default for QuickAccessManagerBuilder {
    fn default() -> Self {
        Self {
            timeout: Duration::from_secs(10),
            backend: Arc::new(SystemQuickAccessBackend),
            destlist: Arc::new(DestListManager::new()),
        }
    }
}

impl QuickAccessManagerBuilder {
    /// Sets the caller-side wait timeout for shell operations that support timeout control.
    ///
    /// This bounds how long wincent waits for supported Shell and COM
    /// operations to report a result. It does not cancel a Shell COM call that
    /// is already running inside Windows. A timeout therefore means
    /// the final mutation state is unknown: the underlying operation may still
    /// complete later and affect Explorer state. Mutation operations are not
    /// retried automatically.
    ///
    /// # Panics
    ///
    /// Panics if `duration` is zero.
    pub fn timeout(mut self, duration: Duration) -> Self {
        assert!(!duration.is_zero(), "Timeout must be greater than zero");
        self.timeout = duration;
        self
    }

    /// Tries to set the caller-side wait timeout for shell operations that support timeout control.
    ///
    /// This bounds how long wincent waits for supported Shell and COM
    /// operations to report a result. It does not cancel a Shell COM call that
    /// is already running inside Windows. A timeout therefore means
    /// the final mutation state is unknown: the underlying operation may still
    /// complete later and affect Explorer state. Mutation operations are not
    /// retried automatically.
    ///
    /// Unlike [`QuickAccessManagerBuilder::timeout`], this returns
    /// [`WincentError::InvalidArgument`] instead of panicking when `duration` is
    /// zero.
    ///
    /// # Errors
    ///
    /// Returns [`WincentError::InvalidArgument`] when `duration` is zero.
    pub fn try_timeout(mut self, duration: Duration) -> WincentResult<Self> {
        if duration.is_zero() {
            return Err(WincentError::InvalidArgument(
                "timeout must be greater than zero".to_string(),
            ));
        }
        self.timeout = duration;
        Ok(self)
    }

    #[cfg(test)]
    pub(crate) fn with_backend_for_tests<T>(mut self, backend: Arc<T>) -> Self
    where
        T: QuickAccessBackend + ItemSource + 'static,
    {
        self.backend = backend.clone();
        self.destlist = backend;
        self
    }

    /// Builds a configured [`QuickAccessManager`].
    #[must_use]
    pub fn build(self) -> QuickAccessManager {
        QuickAccessManager {
            timeout: self.timeout,
            backend: self.backend,
            destlist: self.destlist,
            lock_state: Arc::new(Mutex::new(ManagerLockState::Unlocked)),
        }
    }
}

/// Windows Quick Access manager.
///
/// This type is a thin synchronous facade over Quick Access query, mutation,
/// clearing, locking, refresh, and visibility operations.
///
/// Prefer this facade over lower-level modules for a consistent API to query
/// and manage Quick Access.
///
/// # Examples
///
/// ```rust,no_run
/// use wincent::prelude::*;
///
/// # fn main() -> WincentResult<()> {
/// let manager = QuickAccessManager::new();
/// let recent = manager.recent_files()?;
///
/// for item in recent {
///     println!("{}", item.path().display());
/// }
/// # Ok(())
/// # }
/// ```
#[derive(Clone)]
pub struct QuickAccessManager {
    timeout: Duration,
    backend: Arc<dyn QuickAccessBackend>,
    destlist: Arc<dyn ItemSource>,
    lock_state: Arc<Mutex<ManagerLockState>>,
}

enum ManagerLockState {
    Unlocked,
    Acquiring,
    Locked(QuickAccessLock),
}

struct LockAcquisitionReservation {
    lock_state: Arc<Mutex<ManagerLockState>>,
    active: bool,
}

impl LockAcquisitionReservation {
    fn publish(mut self, lock: QuickAccessLock) {
        let mut state = self
            .lock_state
            .lock()
            .unwrap_or_else(PoisonError::into_inner);
        debug_assert!(matches!(*state, ManagerLockState::Acquiring));
        *state = ManagerLockState::Locked(lock);
        self.active = false;
    }
}

impl Drop for LockAcquisitionReservation {
    fn drop(&mut self) {
        if !self.active {
            return;
        }

        let mut state = self
            .lock_state
            .lock()
            .unwrap_or_else(PoisonError::into_inner);
        if matches!(*state, ManagerLockState::Acquiring) {
            *state = ManagerLockState::Unlocked;
        }
    }
}

impl fmt::Debug for QuickAccessManager {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        f.debug_struct("QuickAccessManager")
            .field("timeout", &self.timeout)
            .finish_non_exhaustive()
    }
}

impl Default for QuickAccessManager {
    fn default() -> Self {
        Self::new()
    }
}

impl QuickAccessManager {
    /// Creates a new builder for [`QuickAccessManager`].
    pub fn builder() -> QuickAccessManagerBuilder {
        QuickAccessManagerBuilder::default()
    }

    /// Creates a manager with default configuration.
    #[must_use]
    pub fn new() -> Self {
        Self::builder().build()
    }

    /// Returns the configured caller-side wait timeout for supported Shell and
    /// COM operations.
    #[must_use]
    pub fn timeout(&self) -> Duration {
        self.timeout
    }

    #[cfg(test)]
    pub(crate) fn with_backend_for_tests<T>(timeout: Duration, backend: Arc<T>) -> Self
    where
        T: QuickAccessBackend + ItemSource + 'static,
    {
        Self {
            timeout,
            backend: backend.clone(),
            destlist: backend,
            lock_state: Arc::new(Mutex::new(ManagerLockState::Unlocked)),
        }
    }

    /// Returns UI-visible recent files in their displayed order.
    ///
    /// A missing backing file produces an empty list. Results are snapshots
    /// of the persisted `DestList`, which can lag behind an open Explorer window.
    ///
    /// # Errors
    ///
    /// Returns I/O, parsing, or visibility-setting errors.
    pub fn recent_files(&self) -> WincentResult<Vec<QuickAccessItem>> {
        self.query_items(QuickAccess::RecentFiles)
    }

    /// Returns UI-visible frequent folders, pinned first, in displayed order.
    ///
    /// # Errors
    ///
    /// Returns I/O, parsing, or visibility-setting errors.
    pub fn frequent_folders(&self) -> WincentResult<Vec<QuickAccessItem>> {
        self.query_items(QuickAccess::FrequentFolders)
    }

    fn query_items(&self, category: QuickAccess) -> WincentResult<Vec<QuickAccessItem>> {
        Ok(self
            .destlist
            .ui_entries(category)?
            .into_iter()
            .enumerate()
            .map(|(index, entry)| QuickAccessItem {
                path: PathBuf::from(entry.path()),
                index,
                is_pinned: category == QuickAccess::FrequentFolders && entry.is_pinned(),
                category,
                manager: self.clone(),
            })
            .collect())
    }

    fn contains_in_category(&self, path: &str, category: QuickAccess) -> WincentResult<bool> {
        let mut comparisons = PathComparisonCache::default();
        Ok(self
            .destlist
            .ui_entries(category)?
            .iter()
            .any(|entry| comparisons.paths_equal(entry.path(), path)))
    }

    /// Adds an existing file or directory to Quick Access.
    ///
    /// Files are added to Recent Files and directories are pinned to Frequent
    /// Folders. Relative paths are resolved against the current directory
    /// before validation and Shell dispatch.
    ///
    /// `Ok(())` means the operation completed, not that Explorer has immediately
    /// applied the change. Use [`QuickAccessManager::refresh`] to update the view,
    /// then inspect it to confirm the result.
    ///
    /// A timeout does not confirm failure; check the result before retrying.
    ///
    /// Duplicate detection is best-effort against the same UI-visible snapshot
    /// returned by [`Self::recent_files`] and [`Self::frequent_folders`]. Hidden
    /// entries and Recent entries outside the result window may be updated
    /// through the Shell instead of returning [`WincentError::AlreadyExists`].
    ///
    /// On observed Windows 10 builds, removing a Recent file through the Shell
    /// leaves a blocked/tombstoned DestList entry (`reserved_78=1`, zero
    /// count/score) and its numeric stream and Recent shortcut. Re-adding the
    /// same path can return `Ok(())` without clearing that block, so the item
    /// remains hidden from the Quick Access UI. Use a different path or clear
    /// Recent history if a visible entry is required.
    ///
    /// # Errors
    ///
    /// Returns [`WincentError::InvalidPath`] when `path` is empty, not
    /// representable as UTF-8, missing, or is neither a file nor directory;
    /// [`WincentError::AlreadyExists`] when the UI snapshot already contains
    /// the item; [`WincentError::QuickAccessLocked`] when a cooperating lock
    /// denies the mutation; or the underlying operation error.
    ///
    /// [`WincentError::Timeout`] and [`WincentError::WorkerSaturated`] can
    /// leave the mutation outcome indeterminate. Inspect the resulting state
    /// before retrying.
    ///
    /// # Examples
    ///
    /// ```rust,no_run
    /// use wincent::prelude::*;
    ///
    /// # fn main() -> WincentResult<()> {
    /// let manager = QuickAccessManager::new();
    /// manager.add_item("C:\\Work\\report.docx")?;
    /// # Ok(())
    /// # }
    /// ```
    pub fn add_item<P: AsRef<Path>>(&self, path: P) -> WincentResult<()> {
        let path = path_to_absolute_shell_string(path.as_ref())?;
        let qa_type = self.resolve_path_category(&path)?;
        self.ensure_not_present(&path, qa_type)?;

        match qa_type {
            QuickAccess::RecentFiles => self.backend.add_recent_file(&path, self.timeout),
            QuickAccess::FrequentFolders => self.backend.add_frequent_folder(&path, self.timeout),
            QuickAccess::All => unreachable!(),
        }
    }

    /// Removes an existing file or directory from Quick Access.
    ///
    /// Relative paths are resolved against the current directory before
    /// validation and Shell dispatch.
    ///
    /// `Ok(())` means the operation completed, not that Explorer has immediately
    /// applied the change. Use [`QuickAccessManager::refresh`] to update the view,
    /// then inspect it to confirm the result.
    ///
    /// A timeout does not confirm failure; check the result before retrying.
    ///
    /// A missing target path returns [`WincentError::InvalidPath`] even when a
    /// stale persisted entry exists; use a queried [`QuickAccessItem`] to
    /// remove stale entries.
    ///
    /// Recent Files removal uses Explorer's `remove` verb, which on observed
    /// Windows 10 builds performs a logical block rather than deleting the
    /// DestList entry: the entry, numeric stream, and Recent shortcut remain,
    /// with `reserved_78=1` and zero count/score. Frequent Folders removal uses
    /// the path's current pin state to choose the Shell verb. This differs from
    /// the physical removal performed by
    /// [`crate::destlist::DestListManager::remove_entry`].
    ///
    /// # Errors
    ///
    /// Returns [`WincentError::InvalidPath`] when `path` is empty, not
    /// representable as UTF-8, missing, or is neither a file nor directory;
    /// [`WincentError::NotInQuickAccess`] when the item is absent from the
    /// selected category. Recent Files uses the UI-visible snapshot; Frequent
    /// Folders uses persisted pin metadata. Returns
    /// [`WincentError::QuickAccessLocked`] when a cooperating lock denies the
    /// mutation, or an underlying Shell/COM error.
    ///
    /// [`WincentError::Timeout`] and [`WincentError::WorkerSaturated`] can
    /// leave the mutation outcome indeterminate. Inspect the resulting state
    /// before retrying.
    ///
    /// # Examples
    ///
    /// ```rust,no_run
    /// use wincent::prelude::*;
    ///
    /// # fn main() -> WincentResult<()> {
    /// let manager = QuickAccessManager::new();
    /// manager.remove_item("C:\\Work\\report.docx")?;
    /// # Ok(())
    /// # }
    /// ```
    pub fn remove_item<P: AsRef<Path>>(&self, path: P) -> WincentResult<()> {
        let path = path_to_absolute_shell_string(path.as_ref())?;
        let qa_type = self.resolve_path_category(&path)?;
        self.remove_in_category(&path, qa_type)
    }

    fn remove_in_category(&self, path: &str, qa_type: QuickAccess) -> WincentResult<()> {
        debug_assert!(Path::new(path).is_absolute());
        match qa_type {
            QuickAccess::RecentFiles => {
                self.ensure_present(path, qa_type)?;
                self.backend.remove_recent_file(path, self.timeout)
            }
            QuickAccess::FrequentFolders => self.backend.remove_frequent_folder(path, self.timeout),
            QuickAccess::All => unreachable!(),
        }
    }

    /// Locks the selected Quick Access backing files.
    ///
    /// `QuickAccess::All` locks both categories. The lock rejects cooperating
    /// mutations and inhibits writes to the selected backing files until
    /// [`QuickAccessManager::unlock`], [`QuickAccessManager::unlock_and_cleanup`],
    /// or the last manager clone is dropped.
    /// A manager and its clones can hold only one lock at a time.
    /// Independent managers may lock different categories concurrently; an
    /// overlapping lock attempt fails at the system file gate.
    ///
    /// # Errors
    ///
    /// Returns [`WincentError::ManagerAlreadyLocked`] if this manager or a
    /// clone already holds a lock or is acquiring one. An overlapping lock from
    /// an independent manager fails with the underlying system file error.
    /// Also returns an error if a backing file cannot be locked.
    ///
    /// # Examples
    ///
    /// ```rust,no_run
    /// use wincent::prelude::*;
    ///
    /// # fn main() -> WincentResult<()> {
    /// let manager = QuickAccessManager::new();
    /// manager.lock(QuickAccess::RecentFiles)?;
    /// manager.unlock()?;
    /// # Ok(())
    /// # }
    /// ```
    pub fn lock(&self, qa_type: QuickAccess) -> WincentResult<()> {
        let target = qa_type.into();
        self.lock_with_target(target, QuickAccessLock::lock_target)
    }

    fn lock_with_target<F>(&self, target: QuickAccessLockTarget, acquire: F) -> WincentResult<()>
    where
        F: FnOnce(QuickAccessLockTarget) -> WincentResult<QuickAccessLock>,
    {
        let reservation = {
            let mut state = self
                .lock_state
                .lock()
                .unwrap_or_else(PoisonError::into_inner);
            if !matches!(*state, ManagerLockState::Unlocked) {
                return Err(WincentError::ManagerAlreadyLocked);
            }
            *state = ManagerLockState::Acquiring;
            LockAcquisitionReservation {
                lock_state: Arc::clone(&self.lock_state),
                active: true,
            }
        };

        let lock = acquire(target)?;
        reservation.publish(lock);
        Ok(())
    }

    /// Releases the lock without scanning or deleting Recent shortcuts.
    ///
    /// Use [`QuickAccessManager::unlock_and_cleanup`] when new Recent `.lnk`
    /// files created while locked should also be removed.
    ///
    /// # Errors
    ///
    /// Returns [`WincentError::ManagerNotLocked`] if no lock is held.
    pub fn unlock(&self) -> WincentResult<()> {
        drop(self.take_lock()?);
        Ok(())
    }

    /// Releases the lock and cleans up new Recent `.lnk` files.
    ///
    /// Cleanup is best-effort. Individual deletion failures are returned in
    /// [`UnlockReport::cleanup_failures`] while successfully cleaned paths are
    /// retained in the same report. The lock is released even when collecting
    /// the Recent shortcut snapshot returns an error.
    ///
    /// The shortcut delta covers the entire Recent directory and is not limited
    /// to the locked Quick Access category.
    ///
    /// # Errors
    ///
    /// Returns [`WincentError::ManagerNotLocked`] if no lock is held, or an
    /// error if the current Recent shortcuts cannot be enumerated.
    pub fn unlock_and_cleanup(&self) -> WincentResult<UnlockReport> {
        self.take_lock()?.unlock_and_cleanup()
    }

    fn take_lock(&self) -> WincentResult<QuickAccessLock> {
        let mut state = self
            .lock_state
            .lock()
            .unwrap_or_else(PoisonError::into_inner);
        match std::mem::replace(&mut *state, ManagerLockState::Unlocked) {
            ManagerLockState::Locked(lock) => Ok(lock),
            ManagerLockState::Acquiring => {
                *state = ManagerLockState::Acquiring;
                Err(WincentError::ManagerNotLocked)
            }
            ManagerLockState::Unlocked => Err(WincentError::ManagerNotLocked),
        }
    }

    /// Notifies the Shell about Quick Access changes and refreshes matching
    /// Quick Access or Home Explorer windows.
    ///
    /// This refreshes presentation state only. It does not wait for an earlier
    /// mutation to be persisted and does not verify the result of that mutation.
    ///
    /// # Errors
    ///
    /// Returns an error when matching Explorer windows are found but none of
    /// their active Shell views can be refreshed, or when the refresh worker
    /// exceeds the manager timeout.
    pub fn refresh(&self) -> WincentResult<()> {
        self.backend.refresh(self.timeout)
    }

    /// Clears Quick Access items.
    ///
    /// - `QuickAccess::RecentFiles` clears Recent Files and Recent `.lnk`
    ///   shortcuts through `SHAddToRecentDocs(NULL)`.
    /// - `QuickAccess::FrequentFolders` clears unpinned Frequent Folders and
    ///   their matching Recent `.lnk` shortcuts while preserving pinned folders.
    ///   Because it also removes Recent shortcuts, a `RecentFiles` lock blocks
    ///   this request just like a `FrequentFolders` lock.
    /// - `QuickAccess::All` clears both categories.
    ///
    /// Frequent Folders clearing may reset the usage data of retained pins.
    /// The Recent Files Shell API may also remove other Recent shortcuts.
    /// A successful clear refreshes matching Quick Access or Home windows.
    ///
    /// # Errors
    ///
    /// Returns Shell, registry, or I/O errors from the requested cleanup
    /// operations. If one category is cleared and a later cleanup step
    /// fails, returns [`WincentError::PartialClear`] so callers can distinguish
    /// partial progress from a complete failure. When neither category is
    /// cleared, also returns [`WincentError::PartialClear`] with both flags
    /// `false`; `source` is then the single underlying error or
    /// [`WincentError::MultipleErrors`]. Returns
    /// [`WincentError::PostClearLinkCleanup`] if the Frequent Folders Shell
    /// clear succeeds but matching shortcut cleanup fails. Returns
    /// [`WincentError::QuickAccessLocked`] before clearing either category
    /// when a cooperating lock denies the request.
    ///
    /// When cleanup succeeds but the follow-up Explorer refresh fails, returns
    /// [`WincentError::PostClearRefresh`]; the destructive cleanup has already
    /// completed in that case. [`WincentError::Timeout`] and
    /// [`WincentError::WorkerSaturated`] can also leave individual steps
    /// indeterminate.
    ///
    /// The configured timeout bounds the Shell worker and Explorer refresh.
    /// A timed-out worker may still finish clearing or deleting links later.
    ///
    /// # Examples
    ///
    /// ```rust,no_run
    /// use wincent::prelude::*;
    ///
    /// # fn main() -> WincentResult<()> {
    /// let manager = QuickAccessManager::new();
    /// manager.clear(QuickAccess::All)?;
    /// # Ok(())
    /// # }
    /// ```
    pub fn clear(&self, qa_type: QuickAccess) -> WincentResult<()> {
        clear::clear_with_backend(qa_type, self.timeout, self.backend.as_ref())
    }

    /// Checks the configured visibility of one Explorer section or Start Recommended.
    ///
    /// Missing registry values are treated as visible. This reads configured
    /// registry values, not the current rendered UI state.
    ///
    /// # Errors
    ///
    /// Returns registry I/O errors when the current user's visibility settings
    /// cannot be read.
    ///
    /// # Examples
    ///
    /// ```rust,no_run
    /// # fn main() -> wincent::WincentResult<()> {
    /// use wincent::prelude::*;
    ///
    /// let manager = QuickAccessManager::new();
    /// let visible = manager.is_visible(VisibilityTarget::RecentFiles)?;
    /// println!("Recent Files visible: {visible}");
    /// # Ok(())
    /// # }
    /// ```
    pub fn is_visible(&self, target: VisibilityTarget) -> WincentResult<bool> {
        visible::is_visible(target)
    }

    /// Sets the configured visibility of one Explorer section or Start Recommended.
    ///
    /// - `VisibilityTarget::RecentFiles` controls Recent Files visibility.
    /// - `VisibilityTarget::FrequentFolders` controls unpinned Frequent Folders
    ///   visibility; pinned folders remain visible when set to `false`.
    /// - `VisibilityTarget::StartRecommended` controls recent files in Windows
    ///   Recommended items. On some Windows 11 builds, hiding it also hides
    ///   Explorer Recent Files. On Windows 10, no visible Start Recommended
    ///   effect has been observed; this remains a best-effort registry update.
    ///
    /// Success means the current-user registry value was written, not that
    /// Explorer or the Start menu has already reflected the change. This does
    /// not refresh either UI.
    ///
    /// # Errors
    ///
    /// Returns registry I/O errors when the current user's visibility settings
    /// cannot be created or updated.
    ///
    /// # Examples
    ///
    /// ```rust,no_run
    /// # fn main() -> wincent::WincentResult<()> {
    /// use wincent::prelude::*;
    ///
    /// let manager = QuickAccessManager::new();
    /// manager.set_visible(VisibilityTarget::RecentFiles, true)?;
    /// # Ok(())
    /// # }
    /// ```
    pub fn set_visible(&self, target: VisibilityTarget, visible: bool) -> WincentResult<()> {
        visible::set_visible(target, visible)
    }

    fn resolve_path_category(&self, path: &str) -> WincentResult<QuickAccess> {
        let path_type = self.backend.path_type(path)?;
        match path_type {
            PathType::File => Ok(QuickAccess::RecentFiles),
            PathType::Directory => Ok(QuickAccess::FrequentFolders),
        }
    }

    fn ensure_not_present(&self, path: &str, qa_type: QuickAccess) -> WincentResult<()> {
        // Best-effort preflight: Explorer state may change before the Shell
        // operation runs. A missing backing file is exposed by the item source
        // as an empty category, so the add may initialize it.
        if self.contains_in_category(path, qa_type)? {
            return Err(WincentError::already_exists(path, qa_type));
        }
        Ok(())
    }

    fn ensure_present(&self, path: &str, qa_type: QuickAccess) -> WincentResult<()> {
        // Best-effort preflight: Explorer state may change before the Shell
        // operation runs. A missing backing file is an empty UI snapshot and
        // therefore produces `NotInQuickAccess`.
        if !self.contains_in_category(path, qa_type)? {
            return Err(WincentError::not_in_quick_access(path, qa_type));
        }

        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::destlist::FrequentFolderPinStatus;
    use std::sync::Mutex;

    #[test]
    fn manager_lock_state_stays_available_during_backing_file_io() {
        let manager = QuickAccessManager::new();
        let target = QuickAccessLockTarget::RecentFiles;
        let error = manager
            .lock_with_target(target, |_| {
                Err(WincentError::SystemError(
                    "expected acquisition failure".into(),
                ))
            })
            .unwrap_err();
        assert!(matches!(error, WincentError::SystemError(_)));

        let recent_folder = std::env::temp_dir().join(format!(
            "wincent-manager-lock-{}-{}",
            std::process::id(),
            LOCK_TEST_ID.fetch_add(1, std::sync::atomic::Ordering::Relaxed)
        ));
        let automatic_destinations = recent_folder.join("AutomaticDestinations");
        std::fs::create_dir_all(&automatic_destinations).unwrap();
        std::fs::write(
            automatic_destinations
                .join(crate::platform::windows::RECENT_FILES_AUTOMATIC_DESTINATION),
            [],
        )
        .unwrap();

        let (started_tx, started_rx) = std::sync::mpsc::sync_channel(0);
        let (continue_tx, continue_rx) = std::sync::mpsc::channel();
        let acquiring_manager = manager.clone();
        let acquire_folder = recent_folder.clone();
        let acquisition = std::thread::spawn(move || {
            acquiring_manager.lock_with_target(target, move |target| {
                let _ = started_tx.send(());
                continue_rx
                    .recv()
                    .map_err(|error| WincentError::SystemError(error.to_string()))?;
                QuickAccessLock::lock_target_in_recent_folder(target, acquire_folder)
            })
        });
        let started = started_rx.recv_timeout(Duration::from_secs(2));

        let (lock_tx, lock_rx) = std::sync::mpsc::channel();
        let lock_manager = manager.clone();
        let lock_probe = std::thread::spawn(move || {
            let _ = lock_tx.send(lock_manager.lock(QuickAccess::RecentFiles));
        });
        let (unlock_tx, unlock_rx) = std::sync::mpsc::channel();
        let unlock_manager = manager.clone();
        let unlock_probe = std::thread::spawn(move || {
            let _ = unlock_tx.send(unlock_manager.unlock());
        });
        let (cleanup_tx, cleanup_rx) = std::sync::mpsc::channel();
        let cleanup_manager = manager.clone();
        let cleanup_probe = std::thread::spawn(move || {
            let _ = cleanup_tx.send(cleanup_manager.unlock_and_cleanup());
        });
        let lock_result = lock_rx.recv_timeout(Duration::from_secs(2));
        let unlock_result = unlock_rx.recv_timeout(Duration::from_secs(2));
        let cleanup_result = cleanup_rx.recv_timeout(Duration::from_secs(2));
        let _ = continue_tx.send(());

        assert!(started.is_ok(), "acquisition did not reach the I/O pause");
        assert!(matches!(
            lock_result,
            Ok(Err(WincentError::ManagerAlreadyLocked))
        ));
        assert!(matches!(
            unlock_result,
            Ok(Err(WincentError::ManagerNotLocked))
        ));
        assert!(matches!(
            cleanup_result,
            Ok(Err(WincentError::ManagerNotLocked))
        ));
        assert!(acquisition.join().unwrap().is_ok());
        lock_probe.join().unwrap();
        unlock_probe.join().unwrap();
        cleanup_probe.join().unwrap();
        manager.unlock().unwrap();
        std::fs::remove_dir_all(recent_folder).unwrap();
    }

    static LOCK_TEST_ID: std::sync::atomic::AtomicU64 = std::sync::atomic::AtomicU64::new(0);

    #[derive(Default)]
    struct FakeBackend {
        items: Mutex<Vec<String>>,
        query_pinned: Mutex<bool>,
        calls: Mutex<Vec<String>>,
        ui_entries_error: Mutex<Option<WincentError>>,
        refresh_timeouts: Mutex<Vec<Duration>>,
        path_type_error: Mutex<Option<WincentError>>,
        add_frequent_folder_error: Mutex<Option<WincentError>>,
        remove_recent_file_error: Mutex<Option<WincentError>>,
        frequent_pin_status: Mutex<Option<FrequentFolderPinStatus>>,
        refresh_error: Mutex<Option<WincentError>>,
    }

    impl FakeBackend {
        fn with_items(items: Vec<String>) -> Self {
            Self {
                items: Mutex::new(items),
                ..Self::default()
            }
        }

        fn calls(&self) -> Vec<String> {
            self.calls.lock().unwrap().clone()
        }

        fn record(&self, call: impl Into<String>) {
            self.calls.lock().unwrap().push(call.into());
        }

        fn fail_path_type_with(&self, error: WincentError) {
            *self.path_type_error.lock().unwrap() = Some(error);
        }

        fn fail_ui_entries_with(&self, error: WincentError) {
            *self.ui_entries_error.lock().unwrap() = Some(error);
        }

        fn fail_add_frequent_folder_with(&self, error: WincentError) {
            *self.add_frequent_folder_error.lock().unwrap() = Some(error);
        }

        fn fail_remove_recent_file_with(&self, error: WincentError) {
            *self.remove_recent_file_error.lock().unwrap() = Some(error);
        }

        fn fail_refresh_with(&self, error: WincentError) {
            *self.refresh_error.lock().unwrap() = Some(error);
        }

        fn set_frequent_pin_status(&self, status: FrequentFolderPinStatus) {
            *self.frequent_pin_status.lock().unwrap() = Some(status);
        }
    }

    impl ItemSource for FakeBackend {
        fn ui_entries(&self, category: QuickAccess) -> WincentResult<Vec<DestListEntry>> {
            if let Some(error) = self.ui_entries_error.lock().unwrap().take() {
                return Err(error);
            }
            let entries = self.items.lock().unwrap();
            Ok(entries
                .iter()
                .enumerate()
                .map(|(index, path)| {
                    let entry_id = u32::try_from(index).expect("test index fits u32") + 1;
                    let rank = if category == QuickAccess::RecentFiles {
                        -1
                    } else {
                        i32::try_from(index).expect("test index fits i32")
                    };
                    crate::destlist::test_support::dest_list_entry_for_test(
                        path,
                        entry_id,
                        0,
                        rank,
                        3,
                        if category == QuickAccess::FrequentFolders
                            && *self.query_pinned.lock().unwrap()
                        {
                            Some(0)
                        } else {
                            None
                        },
                    )
                })
                .collect())
        }
    }

    impl crate::backend::QuickAccessBackend for FakeBackend {
        fn path_type(&self, path: &str) -> WincentResult<crate::platform::path::PathType> {
            if let Some(error) = self.path_type_error.lock().unwrap().take() {
                return Err(error);
            }
            if Path::new(path).extension().is_some() {
                Ok(crate::platform::path::PathType::File)
            } else {
                Ok(crate::platform::path::PathType::Directory)
            }
        }

        fn add_recent_file(&self, path: &str, _timeout: Duration) -> WincentResult<()> {
            self.record(format!("add_recent_file:{path}"));
            Ok(())
        }

        fn add_frequent_folder(&self, path: &str, _timeout: Duration) -> WincentResult<()> {
            self.record(format!("add_frequent_folder:{path}"));
            if let Some(error) = self.add_frequent_folder_error.lock().unwrap().take() {
                return Err(error);
            }
            Ok(())
        }

        fn remove_recent_file(&self, path: &str, _timeout: Duration) -> WincentResult<()> {
            self.record(format!("remove_recent_file:{path}"));
            if let Some(error) = self.remove_recent_file_error.lock().unwrap().take() {
                return Err(error);
            }
            Ok(())
        }

        fn remove_frequent_folder(&self, path: &str, timeout: Duration) -> WincentResult<()> {
            let status = self
                .frequent_pin_status
                .lock()
                .unwrap()
                .unwrap_or(FrequentFolderPinStatus::Pinned);
            self.record(format!(
                "remove_frequent_folder:{path}:{}:{status:?}",
                timeout.as_secs()
            ));
            if status == FrequentFolderPinStatus::NotFound {
                return Err(WincentError::not_in_quick_access(
                    path,
                    QuickAccess::FrequentFolders,
                ));
            }
            Ok(())
        }

        fn clear_recent_files(&self, _timeout: Duration) -> WincentResult<()> {
            self.record("clear_recent_files");
            Ok(())
        }

        fn clear_frequent_folders_jumplist(&self, _timeout: Duration) -> WincentResult<()> {
            self.record("clear_frequent_folders_jumplist");
            Ok(())
        }

        fn notify_shell_change(&self) {
            self.record("notify_shell_change");
        }

        fn refresh_shell_views(&self, timeout: Duration) -> WincentResult<()> {
            self.record("refresh_shell_views");
            self.refresh_timeouts.lock().unwrap().push(timeout);
            if let Some(error) = self.refresh_error.lock().unwrap().take() {
                return Err(error);
            }
            Ok(())
        }
    }

    #[test]
    fn builder_default_timeout() {
        let manager = QuickAccessManager::builder().build();
        assert_eq!(manager.timeout(), Duration::from_secs(10));
    }

    #[test]
    fn builder_custom_timeout() {
        let manager = QuickAccessManager::builder()
            .timeout(Duration::from_secs(30))
            .build();
        assert_eq!(manager.timeout(), Duration::from_secs(30));
    }

    #[test]
    fn manager_and_items_are_send_and_sync() {
        fn assert_send_sync<T: Send + Sync>() {}

        assert_send_sync::<QuickAccessManager>();
        assert_send_sync::<QuickAccessItem>();
    }

    #[test]
    fn query_does_not_call_mutation_backend() -> WincentResult<()> {
        let backend = Arc::new(FakeBackend::default());
        let manager = QuickAccessManager::builder()
            .timeout(Duration::from_secs(7))
            .with_backend_for_tests(backend.clone())
            .build();

        let _ = manager.recent_files()?;

        assert!(backend.calls().is_empty());
        Ok(())
    }

    #[test]
    fn category_queries_preserve_order_and_local_indexes() -> WincentResult<()> {
        let backend = Arc::new(FakeBackend::with_items(vec![
            r"C:\Work\first.txt".to_string(),
            r"D:\Work\second.txt".to_string(),
        ]));
        let manager = QuickAccessManager::with_backend_for_tests(Duration::from_secs(10), backend);

        for items in [manager.recent_files()?, manager.frequent_folders()?] {
            assert_eq!(items[0].path(), Path::new(r"C:\Work\first.txt"));
            assert_eq!(items[0].index(), 0);
            assert_eq!(items[1].path(), Path::new(r"D:\Work\second.txt"));
            assert_eq!(items[1].index(), 1);
        }
        Ok(())
    }

    #[test]
    fn item_remove_uses_category_and_current_pin_state() -> WincentResult<()> {
        let backend = Arc::new(FakeBackend::with_items(vec![r"C:\Projects".to_string()]));
        let manager =
            QuickAccessManager::with_backend_for_tests(Duration::from_secs(10), backend.clone());
        let item = manager.frequent_folders()?.remove(0);
        assert!(!item.is_pinned());
        backend.set_frequent_pin_status(FrequentFolderPinStatus::Pinned);
        item.remove()?;
        assert_eq!(
            backend.calls(),
            vec!["remove_frequent_folder:C:\\Projects:10:Pinned".to_string()]
        );
        Ok(())
    }

    #[test]
    fn item_pin_state_is_a_snapshot() -> WincentResult<()> {
        let backend = Arc::new(FakeBackend::with_items(vec![r"C:\Projects".to_string()]));
        *backend.query_pinned.lock().unwrap() = true;
        let manager =
            QuickAccessManager::with_backend_for_tests(Duration::from_secs(10), backend.clone());
        let pinned = manager.frequent_folders()?.remove(0);
        assert!(pinned.is_pinned());
        assert_eq!(pinned.index(), 0);
        *backend.query_pinned.lock().unwrap() = false;
        assert!(!manager.frequent_folders()?[0].is_pinned());
        assert!(pinned.is_pinned());
        Ok(())
    }

    #[test]
    fn recent_items_are_never_pinned() -> WincentResult<()> {
        let backend = Arc::new(FakeBackend::with_items(vec![r"C:\report.docx".to_string()]));
        *backend.query_pinned.lock().unwrap() = true;
        let manager = QuickAccessManager::with_backend_for_tests(Duration::from_secs(10), backend);

        let item = manager.recent_files()?.remove(0);

        assert_eq!(item.index(), 0);
        assert!(!item.is_pinned());
        Ok(())
    }

    #[test]
    fn item_remove_recent_dispatches_native_remove() -> WincentResult<()> {
        let backend = Arc::new(FakeBackend::with_items(vec![r"C:\report.docx".to_string()]));
        let manager =
            QuickAccessManager::with_backend_for_tests(Duration::from_secs(10), backend.clone());
        let item = manager.recent_files()?.remove(0);

        item.remove()?;

        assert_eq!(
            backend.calls(),
            vec!["remove_recent_file:C:\\report.docx".to_string()]
        );
        Ok(())
    }

    #[test]
    fn item_remove_after_disappearance_returns_not_in_quick_access() -> WincentResult<()> {
        let backend = Arc::new(FakeBackend::with_items(vec![r"C:\report.docx".to_string()]));
        let manager =
            QuickAccessManager::with_backend_for_tests(Duration::from_secs(10), backend.clone());
        let item = manager.recent_files()?.remove(0);
        backend.items.lock().unwrap().clear();

        let error = item.remove().unwrap_err();

        assert!(matches!(error, WincentError::NotInQuickAccess { .. }));
        assert!(backend.calls().is_empty());
        Ok(())
    }

    #[test]
    fn item_remove_propagates_quick_access_locked() -> WincentResult<()> {
        let backend = Arc::new(FakeBackend::with_items(vec![r"C:\report.docx".to_string()]));
        let manager =
            QuickAccessManager::with_backend_for_tests(Duration::from_secs(10), backend.clone());
        let item = manager.recent_files()?.remove(0);
        backend.fail_remove_recent_file_with(WincentError::QuickAccessLocked {
            target: QuickAccessLockTarget::RecentFiles,
        });

        let error = item.remove().unwrap_err();

        assert!(matches!(error, WincentError::QuickAccessLocked { .. }));
        assert_eq!(
            backend.calls(),
            vec!["remove_recent_file:C:\\report.docx".to_string()]
        );
        Ok(())
    }

    #[test]
    fn item_remove_unpinned_frequent_folder_uses_current_pin_state() -> WincentResult<()> {
        let backend = Arc::new(FakeBackend::with_items(vec![r"C:\Projects".to_string()]));
        backend.set_frequent_pin_status(FrequentFolderPinStatus::Unpinned);
        let manager =
            QuickAccessManager::with_backend_for_tests(Duration::from_secs(10), backend.clone());
        let item = manager.frequent_folders()?.remove(0);
        assert!(!item.is_pinned());

        item.remove()?;

        assert_eq!(
            backend.calls(),
            vec!["remove_frequent_folder:C:\\Projects:10:Unpinned".to_string()]
        );
        Ok(())
    }

    #[test]
    fn clear_frequent_folders_refreshes_after_clear() -> WincentResult<()> {
        let backend = Arc::new(FakeBackend::with_items(vec!["C:\\Projects".to_string()]));
        let manager =
            QuickAccessManager::with_backend_for_tests(Duration::from_secs(9), backend.clone());

        manager.clear(QuickAccess::FrequentFolders)?;

        assert_eq!(
            backend.calls(),
            vec![
                "clear_frequent_folders_jumplist".to_string(),
                "notify_shell_change".to_string(),
                "refresh_shell_views".to_string(),
            ]
        );
        Ok(())
    }

    #[test]
    fn refresh_notifies_before_refreshing_views() -> WincentResult<()> {
        let backend = Arc::new(FakeBackend::with_items(Vec::new()));
        let manager =
            QuickAccessManager::with_backend_for_tests(Duration::from_secs(9), backend.clone());

        manager.refresh()?;

        assert_eq!(
            backend.calls(),
            vec![
                "notify_shell_change".to_string(),
                "refresh_shell_views".to_string(),
            ]
        );
        assert_eq!(
            *backend.refresh_timeouts.lock().unwrap(),
            vec![Duration::from_secs(9)]
        );
        Ok(())
    }

    #[test]
    fn refresh_propagates_backend_error() {
        let backend = Arc::new(FakeBackend::default());
        backend.fail_refresh_with(WincentError::SystemError("refresh failed".to_string()));
        let manager = QuickAccessManager::with_backend_for_tests(Duration::from_secs(9), backend);

        let error = manager.refresh().unwrap_err();

        assert!(matches!(
            error,
            WincentError::SystemError(ref message) if message == "refresh failed"
        ));
    }

    #[test]
    fn builder_try_timeout_returns_error_for_zero() {
        let error = QuickAccessManager::builder()
            .try_timeout(Duration::ZERO)
            .unwrap_err();

        assert!(matches!(error, WincentError::InvalidArgument(_)));
    }

    #[test]
    #[should_panic(expected = "Timeout must be greater than zero")]
    fn builder_zero_timeout_panics() {
        let _ = QuickAccessManager::builder().timeout(Duration::ZERO);
    }

    #[test]
    fn manager_new_uses_default_timeout() {
        let manager = QuickAccessManager::new();
        assert_eq!(manager.timeout(), Duration::from_secs(10));
    }

    #[test]
    fn add_item_dispatches_file_without_post_processing() -> WincentResult<()> {
        let backend = Arc::new(FakeBackend::default());
        let manager = QuickAccessManager::builder()
            .with_backend_for_tests(backend.clone())
            .build();

        manager.add_item("C:\\report.docx")?;

        assert_eq!(
            backend.calls(),
            vec!["add_recent_file:C:\\report.docx".to_string()]
        );
        Ok(())
    }

    #[test]
    fn add_item_dispatches_directory_without_post_processing() -> WincentResult<()> {
        let backend = Arc::new(FakeBackend::default());
        let manager = QuickAccessManager::builder()
            .with_backend_for_tests(backend.clone())
            .build();

        manager.add_item("C:\\Projects")?;

        assert_eq!(
            backend.calls(),
            vec!["add_frequent_folder:C:\\Projects".to_string()]
        );
        Ok(())
    }

    #[test]
    fn add_duplicate_skips_backend_mutation() {
        let backend = Arc::new(FakeBackend::with_items(vec!["C:\\report.docx".to_string()]));
        let manager =
            QuickAccessManager::with_backend_for_tests(Duration::from_secs(10), backend.clone());

        let error = manager.add_item("c:/REPORT.docx").unwrap_err();

        assert!(matches!(error, WincentError::AlreadyExists { .. }));
        assert!(backend.calls().is_empty());
    }

    #[test]
    fn add_frequent_folder_rejects_existing_before_mutation() {
        let backend = Arc::new(FakeBackend::with_items(vec!["C:\\Projects".to_string()]));
        let manager =
            QuickAccessManager::with_backend_for_tests(Duration::from_secs(10), backend.clone());

        let result = manager.add_item("C:\\Projects");

        assert!(matches!(result, Err(WincentError::AlreadyExists { .. })));
        assert!(backend.calls().is_empty());
    }

    #[test]
    fn add_frequent_folder_propagates_backend_already_exists() {
        let backend = Arc::new(FakeBackend::default());
        backend.fail_add_frequent_folder_with(WincentError::already_exists(
            "C:\\Projects",
            QuickAccess::FrequentFolders,
        ));
        let manager =
            QuickAccessManager::with_backend_for_tests(Duration::from_secs(10), backend.clone());

        let result = manager.add_item("C:\\Projects");

        assert!(matches!(result, Err(WincentError::AlreadyExists { .. })));
        assert_eq!(
            backend.calls(),
            vec!["add_frequent_folder:C:\\Projects".to_string()]
        );
    }

    #[test]
    fn add_item_path_type_error_skips_membership_preflight() {
        let backend = Arc::new(FakeBackend::default());
        backend.fail_path_type_with(WincentError::invalid_path_without_path(
            "Path is not a directory",
        ));
        let manager =
            QuickAccessManager::with_backend_for_tests(Duration::from_secs(10), backend.clone());

        let result = manager.add_item("C:\\Projects");

        assert!(matches!(result, Err(WincentError::InvalidPath(_))));
        assert!(backend.calls().is_empty());
    }

    #[test]
    fn add_item_propagates_item_source_errors() {
        let backend = Arc::new(FakeBackend::default());
        backend.fail_ui_entries_with(WincentError::Io(std::io::Error::from(
            std::io::ErrorKind::PermissionDenied,
        )));
        let manager =
            QuickAccessManager::with_backend_for_tests(Duration::from_secs(10), backend.clone());

        let result = manager.add_item("C:\\report.docx");

        assert!(matches!(result, Err(WincentError::Io(_))));
        assert!(backend.calls().is_empty());
    }

    #[test]
    fn remove_recent_file_default_does_not_refresh_explorer() -> WincentResult<()> {
        let backend = Arc::new(FakeBackend::with_items(vec!["C:\\report.docx".to_string()]));
        let manager =
            QuickAccessManager::with_backend_for_tests(Duration::from_secs(10), backend.clone());

        manager.remove_item("C:\\report.docx")?;

        assert_eq!(
            backend.calls(),
            vec!["remove_recent_file:C:\\report.docx".to_string()]
        );
        Ok(())
    }

    #[test]
    fn remove_recent_file_propagates_error_without_retrying() {
        let backend = Arc::new(FakeBackend::with_items(vec!["C:\\report.docx".to_string()]));
        backend.fail_remove_recent_file_with(WincentError::Timeout(
            "mutation outcome is unknown".to_string(),
        ));
        let manager =
            QuickAccessManager::with_backend_for_tests(Duration::from_secs(10), backend.clone());

        let result = manager.remove_item("C:\\report.docx");

        assert!(matches!(result, Err(WincentError::Timeout(_))));
        assert_eq!(
            backend.calls(),
            vec!["remove_recent_file:C:\\report.docx".to_string()]
        );
    }

    #[test]
    fn remove_unpinned_frequent_folder_dispatches_current_state() -> WincentResult<()> {
        let backend = Arc::new(FakeBackend::with_items(vec!["C:\\Projects".to_string()]));
        backend.set_frequent_pin_status(FrequentFolderPinStatus::Unpinned);
        let manager =
            QuickAccessManager::with_backend_for_tests(Duration::from_secs(10), backend.clone());

        manager.remove_item("C:\\Projects")?;

        assert_eq!(
            backend.calls(),
            vec!["remove_frequent_folder:C:\\Projects:10:Unpinned".to_string()]
        );
        Ok(())
    }

    #[test]
    fn frequent_folder_not_found_propagates() {
        let backend = Arc::new(FakeBackend::with_items(vec!["C:\\Projects".to_string()]));
        backend.set_frequent_pin_status(FrequentFolderPinStatus::NotFound);
        let manager = QuickAccessManager::with_backend_for_tests(Duration::from_secs(10), backend);

        let error = manager.remove_item("C:\\Projects").unwrap_err();

        assert!(matches!(
            error,
            WincentError::NotInQuickAccess {
                qa_type: QuickAccess::FrequentFolders,
                ..
            }
        ));
    }

    #[test]
    fn add_item_rejects_missing_path_before_membership_check() {
        let manager = QuickAccessManager::new();
        let missing = unique_temp_path("missing-add-recent.txt");
        let error = manager.add_item(&missing).unwrap_err();

        assert!(matches!(error, WincentError::InvalidPath(_)));
    }

    #[test]
    fn add_item_resolves_relative_paths_before_validation() {
        let manager = QuickAccessManager::new();
        let relative = format!("wincent-relative-missing-add-{}.txt", std::process::id());
        let error = manager.add_item(&relative).unwrap_err();

        match error {
            WincentError::InvalidPath(details) => {
                assert!(details.path().is_some_and(Path::is_absolute));
            }
            other => panic!("Expected InvalidPath, got: {other:?}"),
        }
    }

    #[test]
    fn remove_recent_file_validates_path_before_membership_check() {
        let manager = QuickAccessManager::new();
        let missing = unique_temp_path("missing-remove-recent.txt");
        let error = manager.remove_item(&missing).unwrap_err();

        assert!(matches!(error, WincentError::InvalidPath(_)));
    }

    fn unique_temp_path(name: &str) -> PathBuf {
        std::env::temp_dir().join(format!("wincent-rs-{}-{}", std::process::id(), name))
    }
}
