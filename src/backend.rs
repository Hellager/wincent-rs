//! Backend adapter for Quick Access mutations, clearing, and Explorer refresh.
//!
//! ## Admission
//!
//! Implementations acquire admission permits inside each mutation method;
//! facades must not hold permits across calls. Permits are acquired in Recent
//! Files then Frequent Folders order to match the Quick Access lock order.
//! Timeouts are validated before admission files are opened.
//!
//! ## Clearing
//!
//! [`QuickAccessBackend::clear_all`] merges per-category results:
//! `PostClearLinkCleanup` counts as a cleared category, a single failure is kept
//! unwrapped, and two failures are combined into `MultipleErrors` inside
//! `PartialClear`. Frequent Folders clearing also removes Recent shortcuts, so
//! it requires admission for both categories.
//!
//! ## Preflight
//!
//! Facades validate path type and membership before calling mutation methods;
//! backend implementations may rely on that best-effort preflight.

use crate::{
    QuickAccess, WincentResult,
    error::WincentError,
    lock::{MutationPermit, MutationPermits, QuickAccessLockTarget},
    platform::path::PathType,
    shell::{
        clear,
        mutation::{
            add_recent_file_native, add_to_frequent_folders_with_timeout,
            remove_frequent_folder_with_timeout, remove_from_recent_files_with_timeout,
        },
    },
};
use std::time::Duration;

/// Owns system mutation admission for every backend mutation operation.
///
/// Facade layers perform path-type validation through [`Self::path_type`] and
/// best-effort UI membership preflights before calling mutation methods.
/// Frequent Folders removal additionally checks persisted pin state here
/// because that state selects the required Shell verb. Implementations may
/// rely on the facade preflight and should not repeat filesystem metadata
/// validation. Facades must not acquire [`MutationPermit`] handles before
/// calling these mutation methods.
pub(crate) trait QuickAccessBackend: Send + Sync {
    fn path_type(&self, path: &str) -> WincentResult<PathType> {
        crate::platform::path::detect_path_type(path)
    }

    /// Adds a file to Recent Files.
    ///
    /// Admission covers both categories because the Shell can also record
    /// parent-folder usage in Frequent Folders.
    fn add_recent_file(&self, path: &str, timeout: Duration) -> WincentResult<()>;
    fn add_frequent_folder(&self, path: &str, timeout: Duration) -> WincentResult<()>;
    fn remove_recent_file(&self, path: &str, timeout: Duration) -> WincentResult<()>;
    /// Removes a Frequent Folders entry using its current persisted pin state.
    ///
    /// Returns `NotInQuickAccess` when no matching persisted entry exists.
    fn remove_frequent_folder(&self, path: &str, timeout: Duration) -> WincentResult<()>;
    fn clear_recent_files(&self, timeout: Duration) -> WincentResult<()>;
    /// Clears unpinned Frequent Folders and matching Recent shortcuts.
    ///
    /// Admission covers both categories because Recent links are removed.
    fn clear_frequent_folders_jumplist(&self, timeout: Duration) -> WincentResult<()>;
    fn clear_items(&self, qa_type: QuickAccess, timeout: Duration) -> WincentResult<()> {
        match qa_type {
            QuickAccess::RecentFiles => self.clear_recent_files(timeout),
            QuickAccess::FrequentFolders => self.clear_frequent_folders_jumplist(timeout),
            QuickAccess::All => self.clear_all(timeout),
        }
    }

    /// Clears both categories and merges their results.
    ///
    /// The default acquires admission per category through
    /// [`Self::clear_recent_files`] and [`Self::clear_frequent_folders_jumplist`],
    /// which keeps test doubles simple. Real backends should override this to
    /// acquire all required permits before clearing, so a denied lock prevents
    /// either category from being changed.
    fn clear_all(&self, timeout: Duration) -> WincentResult<()> {
        merge_clear_results(
            self.clear_recent_files(timeout),
            self.clear_frequent_folders_jumplist(timeout),
        )
    }
    fn notify_shell_change(&self);
    fn refresh_shell_views(&self, timeout: Duration) -> WincentResult<()>;

    fn refresh(&self, timeout: Duration) -> WincentResult<()> {
        crate::shell::thread::validate_timeout(timeout)?;
        self.notify_shell_change();
        self.refresh_shell_views(timeout)
    }
}

/// Merges the two per-category clear results into the aggregate clear error.
///
/// Both results are evaluated by the caller before this function runs, so a
/// failure in one category never prevents the other category from being
/// attempted. Recent Files stays the first error for a stable diagnostic order.
fn merge_clear_results(
    recent_result: WincentResult<()>,
    frequent_result: WincentResult<()>,
) -> WincentResult<()> {
    let recent_files_cleared = category_clear_succeeded(&recent_result);
    let frequent_folders_cleared = category_clear_succeeded(&frequent_result);

    let source = match (recent_result, frequent_result) {
        (Ok(()), Ok(())) => return Ok(()),
        (Err(recent), Err(frequent)) => WincentError::MultipleErrors {
            first: Box::new(recent),
            second: Box::new(frequent),
        },
        (Err(error), Ok(())) | (Ok(()), Err(error)) => error,
    };

    Err(WincentError::PartialClear {
        recent_files_cleared,
        frequent_folders_cleared,
        source: Box::new(source),
    })
}

/// Returns whether a per-category clear changed the category.
///
/// `PostClearLinkCleanup` means the Shell clear completed but matching shortcut
/// cleanup failed, so the category still counts as cleared. Other errors are
/// treated as not cleared, including a nested partial-clear result.
fn category_clear_succeeded(result: &WincentResult<()>) -> bool {
    matches!(
        result,
        Ok(()) | Err(WincentError::PostClearLinkCleanup { .. })
    )
}

/// Validates the timeout before opening any admission gate.
fn acquire_permit(
    target: QuickAccessLockTarget,
    timeout: Duration,
) -> WincentResult<MutationPermit> {
    crate::shell::thread::validate_timeout(timeout)?;
    MutationPermit::acquire_one(target)
}

/// Validates the timeout before opening both admission gates.
fn acquire_all_permits(timeout: Duration) -> WincentResult<MutationPermits> {
    crate::shell::thread::validate_timeout(timeout)?;
    MutationPermit::acquire_all()
}

#[derive(Debug)]
pub(crate) struct SystemQuickAccessBackend;

impl QuickAccessBackend for SystemQuickAccessBackend {
    fn add_recent_file(&self, path: &str, timeout: Duration) -> WincentResult<()> {
        let permits = acquire_all_permits(timeout)?;
        add_recent_file_native(path, timeout, permits)
    }

    fn add_frequent_folder(&self, path: &str, timeout: Duration) -> WincentResult<()> {
        let permit = acquire_permit(QuickAccessLockTarget::FrequentFolders, timeout)?;
        add_to_frequent_folders_with_timeout(path, timeout, permit)
    }

    fn remove_recent_file(&self, path: &str, timeout: Duration) -> WincentResult<()> {
        let permit = acquire_permit(QuickAccessLockTarget::RecentFiles, timeout)?;
        remove_from_recent_files_with_timeout(path, timeout, permit)
    }

    fn remove_frequent_folder(&self, path: &str, timeout: Duration) -> WincentResult<()> {
        let permit = acquire_permit(QuickAccessLockTarget::FrequentFolders, timeout)?;
        remove_frequent_folder_with_timeout(path, timeout, permit)
    }

    fn clear_recent_files(&self, timeout: Duration) -> WincentResult<()> {
        let permit = acquire_permit(QuickAccessLockTarget::RecentFiles, timeout)?;
        clear::clear_recent_files(timeout, permit)
    }

    fn clear_frequent_folders_jumplist(&self, timeout: Duration) -> WincentResult<()> {
        let permits = acquire_all_permits(timeout)?;
        clear::clear_frequent_folders(timeout, permits)
    }

    fn clear_all(&self, timeout: Duration) -> WincentResult<()> {
        let (recent_permit, frequent_permit) = acquire_all_permits(timeout)?.into_parts();
        // Frequent clearing removes matching Recent shortcuts. Keep an extra
        // Recent permit alive for that phase after the Recent worker releases
        // the first one.
        let recent_link_permit = acquire_permit(QuickAccessLockTarget::RecentFiles, timeout)?;

        merge_clear_results(
            clear::clear_recent_files(timeout, recent_permit),
            clear::clear_frequent_folders(
                timeout,
                MutationPermits::new(recent_link_permit, frequent_permit),
            ),
        )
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

    fn link_failure() -> WincentError {
        WincentError::PostClearLinkCleanup {
            source: Box::new(WincentError::SystemError("link failure".to_string())),
        }
    }

    #[test]
    fn all_clear_succeeds_when_both_categories_succeed() {
        assert!(merge_clear_results(Ok(()), Ok(())).is_ok());
    }

    #[test]
    fn all_clear_records_recent_shell_success_before_link_failure() {
        let error = merge_clear_results(Err(link_failure()), Ok(())).unwrap_err();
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
        let error = merge_clear_results(Ok(()), Err(link_failure())).unwrap_err();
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
    fn all_clear_marks_both_categories_cleared_when_both_hit_link_cleanup_failure() {
        let error = merge_clear_results(Err(link_failure()), Err(link_failure())).unwrap_err();
        assert!(matches!(
            error,
            WincentError::PartialClear {
                recent_files_cleared: true,
                frequent_folders_cleared: true,
                source,
            } if matches!(*source, WincentError::MultipleErrors { .. })
        ));
    }

    #[test]
    fn all_clear_reports_recent_failure_without_wrapping_it_in_multiple_errors() {
        let error = merge_clear_results(
            Err(WincentError::SystemError("recent failed".to_string())),
            Ok(()),
        )
        .unwrap_err();

        assert!(matches!(
            error,
            WincentError::PartialClear {
                recent_files_cleared: false,
                frequent_folders_cleared: true,
                source,
            } if matches!(
                *source,
                WincentError::SystemError(ref message) if message == "recent failed"
            )
        ));
    }

    #[test]
    fn all_clear_reports_frequent_failure_without_wrapping_it_in_multiple_errors() {
        let error = merge_clear_results(
            Ok(()),
            Err(WincentError::SystemError("frequent failed".to_string())),
        )
        .unwrap_err();

        assert!(matches!(
            error,
            WincentError::PartialClear {
                recent_files_cleared: true,
                frequent_folders_cleared: false,
                source,
            } if matches!(
                *source,
                WincentError::SystemError(ref message) if message == "frequent failed"
            )
        ));
    }

    #[test]
    fn all_clear_preserves_both_failures_in_recent_frequent_order() {
        let error = merge_clear_results(
            Err(WincentError::SystemError("recent failed".to_string())),
            Err(WincentError::SystemError("frequent failed".to_string())),
        )
        .unwrap_err();

        match error {
            WincentError::PartialClear {
                recent_files_cleared: false,
                frequent_folders_cleared: false,
                source,
            } => match *source {
                WincentError::MultipleErrors { first, second } => {
                    assert!(matches!(
                        *first,
                        WincentError::SystemError(ref message) if message == "recent failed"
                    ));
                    assert!(matches!(
                        *second,
                        WincentError::SystemError(ref message) if message == "frequent failed"
                    ));
                }
                other => panic!("Expected MultipleErrors, got: {other:?}"),
            },
            other => panic!("Expected a total partial clear, got: {other:?}"),
        }
    }

    #[test]
    fn category_clear_success_counts_link_cleanup_failure_as_cleared() {
        assert!(category_clear_succeeded(&Ok(())));
        assert!(category_clear_succeeded(&Err(link_failure())));
        assert!(!category_clear_succeeded(&Err(WincentError::SystemError(
            "failed".to_string()
        ))));
    }

    #[test]
    fn zero_timeout_is_rejected_before_mutation_admission() {
        let error = SystemQuickAccessBackend
            .add_recent_file(
                "C:\\WincentMissing\\zero-timeout.txt",
                std::time::Duration::ZERO,
            )
            .unwrap_err();

        assert!(matches!(error, WincentError::InvalidArgument(_)));
    }
}
