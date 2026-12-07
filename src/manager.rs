//! Synchronous facade for Windows Quick Access operations.

use crate::visible;
use crate::{
    QuickAccess, VisibilityTarget, WincentResult,
    backend::{QuickAccessBackend, SystemQuickAccessBackend},
    empty,
    error::WincentError,
    lock::{QuickAccessLock, QuickAccessLockTarget, UnlockReport},
    platform::path::{PathComparisonCache, path_to_shell_string},
    status::QuickAccessStatus,
};
use std::fmt;
use std::path::{Path, PathBuf};
use std::sync::{Arc, Mutex, PoisonError};
use std::time::Duration;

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
    pub(crate) fn with_backend_for_tests(mut self, backend: Arc<dyn QuickAccessBackend>) -> Self {
        self.backend = backend;
        self
    }

    /// Builds a configured [`QuickAccessManager`].
    pub fn build(self) -> QuickAccessManager {
        QuickAccessManager {
            timeout: self.timeout,
            backend: self.backend,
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
/// let recent = manager.item_paths(QuickAccess::RecentFiles)?;
///
/// for path in recent {
///     println!("{}", path.display());
/// }
/// # Ok(())
/// # }
/// ```
#[derive(Clone)]
pub struct QuickAccessManager {
    timeout: Duration,
    backend: Arc<dyn QuickAccessBackend>,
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
    pub(crate) fn with_backend_for_tests(
        timeout: Duration,
        backend: Arc<dyn QuickAccessBackend>,
    ) -> Self {
        Self {
            timeout,
            backend,
            lock_state: Arc::new(Mutex::new(ManagerLockState::Unlocked)),
        }
    }

    /// Returns the selected Quick Access items as paths.
    ///
    /// The returned paths are the UI-visible DestList results converted into
    /// [`PathBuf`]. They may point to files or folders that no longer exist.
    /// A missing category backing file is treated as an empty category.
    ///
    /// # Errors
    ///
    /// Returns an error if the items cannot be retrieved.
    ///
    /// # Examples
    ///
    /// ```rust,no_run
    /// use wincent::prelude::*;
    ///
    /// # fn main() -> WincentResult<()> {
    /// let manager = QuickAccessManager::new();
    /// for path in manager.item_paths(QuickAccess::RecentFiles)? {
    ///     println!("{}", path.display());
    /// }
    /// # Ok(())
    /// # }
    /// ```
    pub fn item_paths(&self, qa_type: QuickAccess) -> WincentResult<Vec<PathBuf>> {
        Ok(self
            .backend
            .get_items(qa_type, self.timeout)?
            .into_iter()
            .map(PathBuf::from)
            .collect())
    }

    /// Checks whether Quick Access contains the given path.
    ///
    /// This is exact **path** membership using Windows matching semantics.
    /// Case, separators, duplicate separators, and `.` components are
    /// normalized. Paths are canonicalized when possible, so symlinks,
    /// junctions, and short names also match. Missing and UNC paths use
    /// Windows ordinal case-insensitive comparison without filesystem access.
    /// It is not a substring search; use
    /// [`QuickAccessManager::contains_keyword`] for keyword matching.
    ///
    /// # Errors
    ///
    /// Returns [`WincentError::InvalidPath`] when `path` is empty or is not
    /// representable as UTF-8. Also returns query errors from
    /// [`Self::item_paths`].
    ///
    /// # Examples
    ///
    /// ```rust,no_run
    /// use wincent::prelude::*;
    ///
    /// # fn main() -> WincentResult<()> {
    /// let manager = QuickAccessManager::new();
    /// let exists = manager.contains_path(
    ///     "C:\\Work\\report.docx",
    ///     QuickAccess::RecentFiles,
    /// )?;
    /// println!("exact match: {exists}");
    /// # Ok(())
    /// # }
    /// ```
    pub fn contains_path<P: AsRef<Path>>(
        &self,
        path: P,
        qa_type: QuickAccess,
    ) -> WincentResult<bool> {
        let path = path_to_shell_string(path.as_ref())?;
        let items = self.backend.get_items(qa_type, self.timeout)?;
        let mut path_comparisons = PathComparisonCache::default();
        Ok(items
            .iter()
            .any(|item| path_comparisons.paths_equal(item, &path)))
    }

    /// Returns a path's Quick Access status, primarily to check whether a
    /// frequent folder is pinned. A path not shown in Quick Access returns
    /// the default [`QuickAccessStatus`].
    ///
    /// This uses the same DestList UI rules as
    /// [`QuickAccessManager::item_paths`], including Folder Options hidden and
    /// protected-item filtering.
    ///
    /// # Errors
    ///
    /// Returns [`WincentError::InvalidPath`] when `path` is empty or is not
    /// representable as UTF-8, or an error if its status cannot be retrieved.
    ///
    /// # Examples
    ///
    /// ```rust,no_run
    /// use wincent::prelude::*;
    ///
    /// # fn main() -> WincentResult<()> {
    /// let manager = QuickAccessManager::new();
    /// let status = manager.item_status(r"C:\Work\report.docx")?;
    /// if let Some(position) = status.recent_file() {
    ///     println!("recent file at position {position}");
    /// }
    /// if let Some(slot) = status.frequent_folder() {
    ///     println!("frequent folder pinned={}", slot.is_pinned());
    /// }
    /// # Ok(())
    /// # }
    /// ```
    pub fn item_status<P: AsRef<Path>>(&self, path: P) -> WincentResult<QuickAccessStatus> {
        let path = path_to_shell_string(path.as_ref())?;
        crate::status::status_for_path(&path)
    }

    /// Finds Quick Access items containing the given keyword.
    ///
    /// This is a case-insensitive substring check against Explorer's path
    /// strings. It is useful for loose search, but it can produce false
    /// positives. Use [`QuickAccessManager::contains_path`] for exact path
    /// membership. An empty keyword returns all queried items, matching
    /// [`str::contains`] behavior.
    ///
    /// The matching items are returned as [`PathBuf`] values.
    ///
    /// # Errors
    ///
    /// Returns query errors from [`Self::item_paths`].
    ///
    /// # Examples
    ///
    /// ```rust,no_run
    /// use wincent::prelude::*;
    ///
    /// # fn main() -> WincentResult<()> {
    /// let manager = QuickAccessManager::new();
    /// for item in manager.find_items_containing("projects", QuickAccess::All)? {
    ///     println!("{}", item.display());
    /// }
    /// # Ok(())
    /// # }
    /// ```
    pub fn find_items_containing(
        &self,
        keyword: &str,
        qa_type: QuickAccess,
    ) -> WincentResult<Vec<PathBuf>> {
        let keyword = keyword.to_lowercase();
        Ok(self
            .backend
            .get_items(qa_type, self.timeout)?
            .into_iter()
            .filter(|item| item.to_lowercase().contains(&keyword))
            .map(PathBuf::from)
            .collect())
    }

    /// Checks whether any Quick Access item contains the given keyword.
    ///
    /// This is a case-insensitive substring search, not exact path matching;
    /// use [`QuickAccessManager::contains_path`] for path membership. An empty
    /// keyword matches any non-empty list, matching [`str::contains`] behavior.
    ///
    /// Items are evaluated lazily without collecting a temporary match list.
    /// Use [`QuickAccessManager::find_items_containing`] when the matching
    /// items themselves are needed.
    ///
    /// # Errors
    ///
    /// Returns query errors from [`Self::item_paths`].
    ///
    /// # Examples
    ///
    /// ```rust,no_run
    /// use wincent::prelude::*;
    ///
    /// # fn main() -> WincentResult<()> {
    /// let manager = QuickAccessManager::new();
    /// if manager.contains_keyword("projects", QuickAccess::All)? {
    ///     println!("Found a matching Quick Access item");
    /// }
    /// # Ok(())
    /// # }
    /// ```
    pub fn contains_keyword(&self, keyword: &str, qa_type: QuickAccess) -> WincentResult<bool> {
        let keyword = keyword.to_lowercase();
        Ok(self
            .backend
            .get_items(qa_type, self.timeout)?
            .iter()
            .any(|item| item.to_lowercase().contains(&keyword)))
    }

    /// Adds an existing file or directory to Quick Access.
    ///
    /// Files are added to Recent Files and directories are pinned to Frequent
    /// Folders.
    ///
    /// `Ok(())` means the operation completed, not that Explorer has immediately
    /// applied the change. Use [`QuickAccessManager::refresh`] to update the view,
    /// then inspect it to confirm the result.
    ///
    /// A timeout does not confirm failure; check the result before retrying.
    ///
    /// # Errors
    ///
    /// Returns [`WincentError::InvalidPath`] when `path` is empty, not
    /// representable as UTF-8, missing, or is neither a file nor directory;
    /// [`WincentError::AlreadyExists`] when the item is already present;
    /// [`WincentError::QuickAccessLocked`] when a cooperating lock denies the
    /// mutation; or the underlying operation error.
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
        let path = path_to_shell_string(path.as_ref())?;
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
    /// `Ok(())` means the operation completed, not that Explorer has immediately
    /// applied the change. Use [`QuickAccessManager::refresh`] to update the view,
    /// then inspect it to confirm the result.
    ///
    /// A timeout does not confirm failure; check the result before retrying.
    ///
    /// # Errors
    ///
    /// Returns [`WincentError::InvalidPath`] when `path` is empty, not
    /// representable as UTF-8, missing, or is neither a file nor directory;
    /// [`WincentError::NotInQuickAccess`] if Frequent Folders metadata does not contain
    /// the item; [`WincentError::QuickAccessLocked`] when a cooperating lock
    /// denies the mutation; or an underlying Shell/COM error.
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
        let path = path_to_shell_string(path.as_ref())?;
        let qa_type = self.resolve_path_category(&path)?;

        match qa_type {
            QuickAccess::RecentFiles => {
                self.ensure_present(&path, qa_type)?;
                self.backend.remove_recent_file(&path, self.timeout)
            }
            QuickAccess::FrequentFolders => {
                let pin_status = self.backend.frequent_folder_pin_status(&path)?;
                match pin_status {
                    crate::destlist::FrequentFolderPinStatus::Pinned => {
                        self.backend
                            .remove_pinned_frequent_folder(&path, self.timeout)?;
                    }
                    crate::destlist::FrequentFolderPinStatus::Unpinned => {
                        self.backend
                            .remove_unpinned_frequent_folder(&path, self.timeout)?;
                    }
                    crate::destlist::FrequentFolderPinStatus::NotFound => {
                        return Err(WincentError::not_in_quick_access(&path, qa_type));
                    }
                }
                Ok(())
            }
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
    /// Returns [`WincentError::ManagerAlreadyLocked`] if this manager already
    /// holds a lock, or an error if a backing file cannot be locked.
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
    /// - `QuickAccess::RecentFiles` removes Recent Files history and its shortcuts.
    /// - `QuickAccess::FrequentFolders` removes recorded Frequent Folders and
    ///   their shortcuts.
    /// - `QuickAccess::All` clears both categories.
    ///
    /// User-created Frequent Folders entries, including user-pinned folders,
    /// are not preserved. Windows may recreate system-default pinned folders.
    /// A successful clear refreshes matching Quick Access or Home windows.
    ///
    /// # Errors
    ///
    /// Returns Shell, registry, or I/O errors from the requested cleanup
    /// operations. If one category is cleared and a later cleanup step
    /// fails, returns [`WincentError::PartialEmpty`] so callers can distinguish
    /// partial progress from a complete failure. Returns
    /// [`WincentError::QuickAccessLocked`] before clearing either category
    /// when a cooperating lock denies the request.
    ///
    /// When cleanup succeeds but the follow-up Explorer refresh fails, returns
    /// [`WincentError::PostEmptyRefresh`]; the destructive cleanup has already
    /// completed in that case. [`WincentError::Timeout`] and
    /// [`WincentError::WorkerSaturated`] can also leave individual steps
    /// indeterminate.
    ///
    /// The configured timeout bounds native Recent Files work and Explorer
    /// refreshes. Frequent Folders filesystem cleanup is synchronous and is
    /// not cancelled when that timeout elapses.
    ///
    /// # Examples
    ///
    /// ```rust,no_run
    /// use wincent::prelude::*;
    ///
    /// # fn main() -> WincentResult<()> {
    /// let manager = QuickAccessManager::new();
    /// manager.empty_items(QuickAccess::All)?;
    /// # Ok(())
    /// # }
    /// ```
    pub fn empty_items(&self, qa_type: QuickAccess) -> WincentResult<()> {
        empty::empty_items_with_backend(qa_type, self.timeout, self.backend.as_ref())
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
            crate::platform::path::PathType::File => Ok(QuickAccess::RecentFiles),
            crate::platform::path::PathType::Directory => Ok(QuickAccess::FrequentFolders),
        }
    }

    fn ensure_not_present(&self, path: &str, qa_type: QuickAccess) -> WincentResult<()> {
        // Best-effort preflight: Explorer state may change before the shell
        // operation runs. A missing backing file is exposed by the backend as
        // an empty category, so the add may initialize it.
        if self.contains_path(path, qa_type)? {
            return Err(WincentError::already_exists(path, qa_type));
        }
        Ok(())
    }

    fn ensure_present(&self, path: &str, qa_type: QuickAccess) -> WincentResult<()> {
        // Best-effort preflight: Explorer state may change before the shell
        // operation runs. A missing backing file is an empty category and
        // therefore produces `NotInQuickAccess`.
        if !self.contains_path(path, qa_type)? {
            return Err(WincentError::not_in_quick_access(path, qa_type));
        }

        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::*;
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
            automatic_destinations.join(crate::lock::RECENT_FILES_AUTOMATIC_DESTINATION),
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
        calls: Mutex<Vec<String>>,
        get_item_timeouts: Mutex<Vec<Duration>>,
        get_items_error: Mutex<Option<WincentError>>,
        refresh_timeouts: Mutex<Vec<Duration>>,
        path_type_error: Mutex<Option<WincentError>>,
        add_frequent_folder_error: Mutex<Option<WincentError>>,
        remove_recent_file_error: Mutex<Option<WincentError>>,
        frequent_pin_status: Mutex<Option<crate::destlist::FrequentFolderPinStatus>>,
        refresh_error: Mutex<Option<WincentError>>,
    }

    impl FakeBackend {
        fn with_items(items: Vec<String>) -> Self {
            Self {
                items: Mutex::new(items),
                calls: Mutex::new(Vec::new()),
                get_item_timeouts: Mutex::new(Vec::new()),
                get_items_error: Mutex::new(None),
                refresh_timeouts: Mutex::new(Vec::new()),
                path_type_error: Mutex::new(None),
                add_frequent_folder_error: Mutex::new(None),
                remove_recent_file_error: Mutex::new(None),
                frequent_pin_status: Mutex::new(None),
                refresh_error: Mutex::new(None),
            }
        }

        fn calls(&self) -> Vec<String> {
            self.calls.lock().unwrap().clone()
        }

        fn record(&self, call: impl Into<String>) {
            self.calls.lock().unwrap().push(call.into());
        }

        fn get_item_timeouts(&self) -> Vec<Duration> {
            self.get_item_timeouts.lock().unwrap().clone()
        }

        fn fail_path_type_with(&self, error: WincentError) {
            *self.path_type_error.lock().unwrap() = Some(error);
        }

        fn fail_get_items_with(&self, error: WincentError) {
            *self.get_items_error.lock().unwrap() = Some(error);
        }

        fn fail_add_frequent_folder_with(&self, error: WincentError) {
            *self.add_frequent_folder_error.lock().unwrap() = Some(error);
        }

        fn fail_remove_recent_file_with(&self, error: WincentError) {
            *self.remove_recent_file_error.lock().unwrap() = Some(error);
        }

        fn set_frequent_pin_status(&self, status: crate::destlist::FrequentFolderPinStatus) {
            *self.frequent_pin_status.lock().unwrap() = Some(status);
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

        fn get_items(
            &self,
            _qa_type: QuickAccess,
            timeout: Duration,
        ) -> WincentResult<Vec<String>> {
            self.get_item_timeouts.lock().unwrap().push(timeout);
            if let Some(error) = self.get_items_error.lock().unwrap().take() {
                return Err(error);
            }
            Ok(self.items.lock().unwrap().clone())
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

        fn frequent_folder_pin_status(
            &self,
            _path: &str,
        ) -> WincentResult<crate::destlist::FrequentFolderPinStatus> {
            Ok(self
                .frequent_pin_status
                .lock()
                .unwrap()
                .unwrap_or(crate::destlist::FrequentFolderPinStatus::Pinned))
        }

        fn remove_pinned_frequent_folder(
            &self,
            path: &str,
            timeout: Duration,
        ) -> WincentResult<()> {
            self.record(format!(
                "remove_pinned_frequent_folder:{path}:{}",
                timeout.as_secs()
            ));
            Ok(())
        }

        fn remove_unpinned_frequent_folder(
            &self,
            path: &str,
            timeout: Duration,
        ) -> WincentResult<()> {
            self.record(format!(
                "remove_unpinned_frequent_folder:{path}:{}",
                timeout.as_secs()
            ));
            Ok(())
        }

        fn clear_recent_files(&self, _timeout: Duration) -> WincentResult<()> {
            self.record("clear_recent_files");
            Ok(())
        }

        fn clear_frequent_folders_jumplist(&self) -> WincentResult<()> {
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
    fn item_paths_passes_manager_timeout_to_backend() -> WincentResult<()> {
        let backend = Arc::new(FakeBackend::default());
        let manager = QuickAccessManager::builder()
            .timeout(Duration::from_secs(7))
            .with_backend_for_tests(backend.clone())
            .build();

        let _ = manager.item_paths(QuickAccess::RecentFiles)?;

        assert_eq!(backend.get_item_timeouts(), vec![Duration::from_secs(7)]);
        Ok(())
    }

    #[test]
    fn item_paths_preserves_backend_order_as_path_buffers() -> WincentResult<()> {
        let backend = Arc::new(FakeBackend::with_items(vec![
            r"C:\Work\first.txt".to_string(),
            r"D:\Work\second.txt".to_string(),
        ]));
        let manager = QuickAccessManager::with_backend_for_tests(Duration::from_secs(10), backend);

        assert_eq!(
            manager.item_paths(QuickAccess::All)?,
            vec![
                PathBuf::from(r"C:\Work\first.txt"),
                PathBuf::from(r"D:\Work\second.txt"),
            ]
        );
        Ok(())
    }

    #[test]
    fn find_items_containing_returns_matching_items() -> WincentResult<()> {
        let backend = Arc::new(FakeBackend::with_items(vec![
            "C:\\Projects\\report.docx".to_string(),
            "C:\\Temp\\notes.txt".to_string(),
            "D:\\Projects\\README.md".to_string(),
        ]));
        let manager = QuickAccessManager::with_backend_for_tests(Duration::from_secs(10), backend);

        let matches = manager.find_items_containing("projects", QuickAccess::All)?;

        assert_eq!(
            matches,
            vec![
                PathBuf::from("C:\\Projects\\report.docx"),
                PathBuf::from("D:\\Projects\\README.md"),
            ]
        );
        Ok(())
    }

    #[test]
    fn find_items_containing_returns_empty_vec_without_matches() -> WincentResult<()> {
        let backend = Arc::new(FakeBackend::with_items(vec![
            "C:\\Temp\\notes.txt".to_string(),
        ]));
        let manager = QuickAccessManager::with_backend_for_tests(Duration::from_secs(10), backend);

        let matches = manager.find_items_containing("Projects", QuickAccess::All)?;

        assert!(matches.is_empty());
        Ok(())
    }

    #[test]
    fn find_items_containing_empty_keyword_returns_all_items() -> WincentResult<()> {
        let items = vec![
            "C:\\Projects\\report.docx".to_string(),
            "C:\\Temp\\notes.txt".to_string(),
        ];
        let backend = Arc::new(FakeBackend::with_items(items.clone()));
        let manager = QuickAccessManager::with_backend_for_tests(Duration::from_secs(10), backend);

        let matches = manager.find_items_containing("", QuickAccess::All)?;

        assert_eq!(
            matches,
            items.into_iter().map(PathBuf::from).collect::<Vec<_>>()
        );
        Ok(())
    }

    #[test]
    fn contains_keyword_matches_substring_case_insensitively() -> WincentResult<()> {
        let backend = Arc::new(FakeBackend::with_items(vec!["C:\\Projects".to_string()]));
        let manager = QuickAccessManager::with_backend_for_tests(Duration::from_secs(10), backend);

        assert!(manager.contains_keyword("projects", QuickAccess::All)?);
        assert!(!manager.contains_keyword("Missing", QuickAccess::All)?);
        Ok(())
    }

    #[test]
    fn contains_keyword_empty_keyword_matches_non_empty_list() -> WincentResult<()> {
        let backend = Arc::new(FakeBackend::with_items(vec!["C:\\Projects".to_string()]));
        let manager = QuickAccessManager::with_backend_for_tests(Duration::from_secs(10), backend);

        assert!(
            manager.contains_keyword("", QuickAccess::All)?,
            "an empty keyword matches any item, matching str::contains behavior"
        );

        let empty_backend = Arc::new(FakeBackend::with_items(vec![]));
        let empty_manager =
            QuickAccessManager::with_backend_for_tests(Duration::from_secs(10), empty_backend);
        assert!(!empty_manager.contains_keyword("", QuickAccess::All)?);
        Ok(())
    }

    #[test]
    fn empty_frequent_folders_refreshes_after_clear() -> WincentResult<()> {
        let backend = Arc::new(FakeBackend::with_items(vec!["C:\\Projects".to_string()]));
        let manager =
            QuickAccessManager::with_backend_for_tests(Duration::from_secs(9), backend.clone());

        manager.empty_items(QuickAccess::FrequentFolders)?;

        assert!(backend.get_item_timeouts().is_empty());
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
        assert_eq!(backend.get_item_timeouts(), vec![Duration::from_secs(10)]);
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
        assert_eq!(backend.get_item_timeouts(), vec![Duration::from_secs(10)]);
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
        assert!(backend.get_item_timeouts().is_empty());
        assert!(backend.calls().is_empty());
    }

    #[test]
    fn add_item_propagates_backend_query_errors() {
        let backend = Arc::new(FakeBackend::default());
        backend.fail_get_items_with(WincentError::Io(std::io::Error::from(
            std::io::ErrorKind::PermissionDenied,
        )));
        let manager =
            QuickAccessManager::with_backend_for_tests(Duration::from_secs(10), backend.clone());

        let result = manager.add_item("C:\\report.docx");

        assert!(matches!(result, Err(WincentError::Io(_))));
        assert!(backend.calls().is_empty());
    }

    #[test]
    fn status_queries_reject_empty_path_before_reading_destlist() {
        let manager = QuickAccessManager::new();

        assert!(matches!(
            manager.item_status(""),
            Err(WincentError::InvalidPath(_))
        ));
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
    fn remove_unpinned_frequent_folder_uses_native_verb_path() -> WincentResult<()> {
        let backend = Arc::new(FakeBackend::with_items(vec!["C:\\Projects".to_string()]));
        backend.set_frequent_pin_status(crate::destlist::FrequentFolderPinStatus::Unpinned);
        let manager =
            QuickAccessManager::with_backend_for_tests(Duration::from_secs(10), backend.clone());

        manager.remove_item("C:\\Projects")?;

        assert_eq!(
            backend.calls(),
            vec!["remove_unpinned_frequent_folder:C:\\Projects:10".to_string()]
        );
        assert!(backend.get_item_timeouts().is_empty());
        Ok(())
    }

    #[test]
    fn add_item_rejects_missing_path_before_membership_check() {
        let manager = QuickAccessManager::new();
        let missing = unique_temp_path("missing-add-recent.txt");
        let error = manager.add_item(&missing).unwrap_err();

        assert!(matches!(error, WincentError::InvalidPath(_)));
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
