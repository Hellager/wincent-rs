use crate::{
    QuickAccess, WincentResult,
    lock::{MutationPermit, QuickAccessLockTarget},
    platform::path::PathType,
    shell::{
        clear,
        mutation::{
            add_recent_file_native, add_to_frequent_folders_with_timeout,
            remove_from_recent_files_with_timeout, remove_pinned_frequent_folder_with_timeout,
            remove_unpinned_frequent_folder_with_timeout,
        },
    },
};
use std::time::Duration;

/// Owns system mutation admission for every backend mutation operation.
///
/// Facade layers perform path-type validation through [`Self::path_type`] and
/// membership preflights before calling mutation methods. Implementations may
/// rely on that preflight and should not repeat filesystem metadata validation.
/// Facades must not acquire [`MutationPermit`] handles before calling these
/// mutation methods.
pub(crate) trait QuickAccessBackend: Send + Sync {
    fn path_type(&self, path: &str) -> WincentResult<PathType> {
        crate::platform::path::detect_path_type(path)
    }

    fn add_recent_file(&self, path: &str, timeout: Duration) -> WincentResult<()>;
    fn add_frequent_folder(&self, path: &str, timeout: Duration) -> WincentResult<()>;
    fn remove_recent_file(&self, path: &str, timeout: Duration) -> WincentResult<()>;
    fn frequent_folder_pin_status(
        &self,
        _path: &str,
    ) -> WincentResult<crate::destlist::FrequentFolderPinStatus> {
        Ok(crate::destlist::FrequentFolderPinStatus::NotFound)
    }
    fn remove_pinned_frequent_folder(&self, path: &str, timeout: Duration) -> WincentResult<()>;
    fn remove_unpinned_frequent_folder(&self, path: &str, timeout: Duration) -> WincentResult<()>;
    fn clear_recent_files(&self, timeout: Duration) -> WincentResult<()>;
    fn clear_frequent_folders_jumplist(&self, timeout: Duration) -> WincentResult<()>;
    fn clear_items(&self, qa_type: QuickAccess, timeout: Duration) -> WincentResult<()> {
        match qa_type {
            QuickAccess::RecentFiles => self.clear_recent_files(timeout),
            QuickAccess::FrequentFolders => self.clear_frequent_folders_jumplist(timeout),
            QuickAccess::All => clear_all_items(
                || self.clear_recent_files(timeout),
                || self.clear_frequent_folders_jumplist(timeout),
            ),
        }
    }
    fn notify_shell_change(&self);
    fn refresh_shell_views(&self, timeout: Duration) -> WincentResult<()>;

    fn refresh(&self, timeout: Duration) -> WincentResult<()> {
        self.notify_shell_change();
        self.refresh_shell_views(timeout)
    }
}

fn clear_all_items<FRecent, FFrequent>(
    clear_recent_files: FRecent,
    clear_frequent_folders: FFrequent,
) -> WincentResult<()>
where
    FRecent: FnOnce() -> WincentResult<()>,
    FFrequent: FnOnce() -> WincentResult<()>,
{
    let recent_files_cleared;
    let frequent_folders_cleared;
    let recent_error = match clear_recent_files() {
        Ok(()) => {
            recent_files_cleared = true;
            None
        }
        Err(error) => {
            recent_files_cleared =
                matches!(error, crate::WincentError::PostClearLinkCleanup { .. });
            Some(error)
        }
    };

    let frequent_error = match clear_frequent_folders() {
        Ok(()) => {
            frequent_folders_cleared = true;
            None
        }
        Err(error) => {
            frequent_folders_cleared =
                matches!(error, crate::WincentError::PostClearLinkCleanup { .. });
            Some(error)
        }
    };

    let source = match (recent_error, frequent_error) {
        (Some(recent), Some(frequent)) => crate::WincentError::MultipleErrors {
            first: Box::new(recent),
            second: Box::new(frequent),
        },
        (Some(error), None) | (None, Some(error)) => error,
        (None, None) => return Ok(()),
    };

    Err(crate::WincentError::PartialClear {
        recent_files_cleared,
        frequent_folders_cleared,
        source: Box::new(source),
    })
}

#[derive(Debug, Default)]
pub(crate) struct SystemQuickAccessBackend;

impl QuickAccessBackend for SystemQuickAccessBackend {
    fn add_recent_file(&self, path: &str, timeout: Duration) -> WincentResult<()> {
        let permits = MutationPermit::acquire_all()?.into_vec();
        add_recent_file_native(path, timeout, permits)
    }

    fn add_frequent_folder(&self, path: &str, timeout: Duration) -> WincentResult<()> {
        let permit = MutationPermit::acquire_one(QuickAccessLockTarget::FrequentFolders)?;
        add_to_frequent_folders_with_timeout(path, timeout, permit)
    }

    fn remove_recent_file(&self, path: &str, timeout: Duration) -> WincentResult<()> {
        let permit = MutationPermit::acquire_one(QuickAccessLockTarget::RecentFiles)?;
        remove_from_recent_files_with_timeout(path, timeout, permit)
    }

    fn frequent_folder_pin_status(
        &self,
        path: &str,
    ) -> WincentResult<crate::destlist::FrequentFolderPinStatus> {
        crate::destlist::frequent_folder_pin_status(path)
    }

    fn remove_pinned_frequent_folder(&self, path: &str, timeout: Duration) -> WincentResult<()> {
        let permit = MutationPermit::acquire_one(QuickAccessLockTarget::FrequentFolders)?;
        remove_pinned_frequent_folder_with_timeout(path, timeout, permit)
    }

    fn remove_unpinned_frequent_folder(&self, path: &str, timeout: Duration) -> WincentResult<()> {
        let permit = MutationPermit::acquire_one(QuickAccessLockTarget::FrequentFolders)?;
        remove_unpinned_frequent_folder_with_timeout(path, timeout, permit)
    }

    fn clear_recent_files(&self, timeout: Duration) -> WincentResult<()> {
        let permit = MutationPermit::acquire_one(QuickAccessLockTarget::RecentFiles)?;
        clear::clear_recent_files(timeout, permit)
    }

    fn clear_frequent_folders_jumplist(&self, timeout: Duration) -> WincentResult<()> {
        let permit = MutationPermit::acquire_one(QuickAccessLockTarget::FrequentFolders)?;
        clear::clear_frequent_folders(timeout, permit)
    }

    fn clear_items(&self, qa_type: QuickAccess, timeout: Duration) -> WincentResult<()> {
        match qa_type {
            QuickAccess::RecentFiles => self.clear_recent_files(timeout),
            QuickAccess::FrequentFolders => self.clear_frequent_folders_jumplist(timeout),
            QuickAccess::All => {
                let (recent_permit, frequent_permit) = MutationPermit::acquire_all()?.into_parts();

                clear_all_items(
                    || clear::clear_recent_files(timeout, recent_permit),
                    || clear::clear_frequent_folders(timeout, frequent_permit),
                )
            }
        }
    }

    fn notify_shell_change(&self) {
        crate::shell::explorer::notify_shell_change();
    }

    fn refresh_shell_views(&self, timeout: Duration) -> WincentResult<()> {
        crate::shell::explorer::refresh_shell_views_with_timeout(timeout)
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::WincentError;

    fn link_failure() -> WincentError {
        WincentError::PostClearLinkCleanup {
            source: Box::new(WincentError::SystemError("link failure".to_string())),
        }
    }

    #[test]
    fn all_clear_records_recent_shell_success_before_link_failure() {
        let error = clear_all_items(|| Err(link_failure()), || Ok(())).unwrap_err();
        assert!(matches!(
            error,
            WincentError::PartialClear {
                recent_files_cleared: true,
                frequent_folders_cleared: true,
                source,
            } if matches!(*source, WincentError::PostClearLinkCleanup { .. })
        ));
    }

    #[test]
    fn all_clear_records_frequent_shell_success_before_link_failure() {
        let error = clear_all_items(|| Ok(()), || Err(link_failure())).unwrap_err();
        assert!(matches!(
            error,
            WincentError::PartialClear {
                recent_files_cleared: true,
                frequent_folders_cleared: true,
                source,
            } if matches!(*source, WincentError::PostClearLinkCleanup { .. })
        ));
    }
}
