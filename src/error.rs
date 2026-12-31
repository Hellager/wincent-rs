//! Error types returned by wincent operations.
//!
//! [`WincentError`] is `#[non_exhaustive]`; downstream matches must include a
//! wildcard arm. [`Display`](std::fmt::Display) output is intended for humans
//! and is not a stable parsing format. Match the enum variants and fields when
//! behavior depends on the failure category.
//!
//! # Error categories
//!
//! - Input errors: [`WincentError::InvalidPath`],
//!   [`WincentError::InvalidArgument`], [`WincentError::AlreadyExists`], and
//!   [`WincentError::NotInQuickAccess`].
//! - System errors: [`WincentError::Io`], [`WincentError::WindowsApi`],
//!   [`WincentError::SystemError`], [`WincentError::OperationContext`], and
//!   [`WincentError::ComApartmentMismatch`].
//! - Lifecycle errors: [`WincentError::Timeout`],
//!   [`WincentError::WorkerSaturated`], and the Quick Access lock errors.
//! - Aggregate errors: [`WincentError::MultipleErrors`],
//!   [`WincentError::PartialClear`], [`WincentError::PostClearLinkCleanup`],
//!   and [`WincentError::PostClearRefresh`].
//! - `DestList` errors: [`WincentError::DestListParse`],
//!   [`WincentError::DestListMissingBackingFile`],
//!   [`WincentError::DestListConcurrentModification`],
//!   [`WincentError::DestListPostCommit`], and
//!   [`WincentError::DestListUnsupportedVersion`].
//!
//! # Indeterminate outcomes
//!
//! For Shell and COM mutations, [`WincentError::Timeout`] and
//! [`WincentError::WorkerSaturated`] can mean the operation was started and may
//! still complete later. Inspect the resulting state before retrying.
//!
//! # Examples
//!
//! ```rust
//! use wincent::error::{InvalidPathError, WincentError};
//!
//! let error = WincentError::InvalidPath(InvalidPathError::new(
//!     "C:\\missing.txt",
//!     "Path does not exist",
//! ));
//!
//! match error {
//!     WincentError::InvalidPath(details) => {
//!         assert_eq!(details.reason(), "Path does not exist");
//!     }
//!     WincentError::Timeout(message) => println!("still running: {message}"),
//!     _ => {}
//! }
//! ```

use crate::{QuickAccess, QuickAccessLockTarget};
use std::path::{Path, PathBuf};
use thiserror::Error;

/// Progress of one category in a direct DestList operation.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
#[non_exhaustive]
pub enum DestListWriteState {
    /// No backing-file replacement completed for this category.
    #[default]
    NotCommitted,
    /// The staged image was installed or already current, but verification or
    /// shortcut effects failed.
    ///
    /// Another process may subsequently change the file. Inspect state before retrying.
    Committed,
    /// The category operation, including its shortcut effects, completed.
    ///
    /// This also includes an operation that required no persisted change.
    Complete,
}

/// Per-category progress when a direct operation fails after committing data.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub struct DestListWriteProgress {
    /// Progress of the Recent Files operation.
    pub recent_files: DestListWriteState,
    /// Progress of the Frequent Folders operation.
    pub frequent_folders: DestListWriteState,
}

impl DestListWriteProgress {
    pub(crate) fn committed(category: QuickAccess) -> Self {
        let mut progress = Self::default();
        match category {
            QuickAccess::RecentFiles => progress.recent_files = DestListWriteState::Committed,
            QuickAccess::FrequentFolders => {
                progress.frequent_folders = DestListWriteState::Committed;
            }
            QuickAccess::All => unreachable!("a direct commit targets one category"),
        }
        progress
    }
}

/// Structured details for [`WincentError::InvalidPath`].
///
/// The path is optional because some validation failures only have a reason.
///
/// # Examples
///
/// ```rust
/// use std::path::Path;
/// use wincent::error::InvalidPathError;
///
/// let error = InvalidPathError::new("C:\\missing.txt", "Path does not exist");
/// assert_eq!(error.path(), Some(Path::new("C:\\missing.txt")));
/// assert_eq!(error.reason(), "Path does not exist");
/// assert_eq!(error.to_string(), "Path does not exist: C:\\missing.txt");
///
/// let reason_only = InvalidPathError::without_path("Empty path provided");
/// assert!(reason_only.path().is_none());
/// assert_eq!(reason_only.to_string(), "Empty path provided");
/// ```
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct InvalidPathError {
    path: Option<PathBuf>,
    reason: String,
}

impl InvalidPathError {
    /// Creates an invalid path error with a path and reason.
    #[must_use]
    pub fn new(path: impl Into<PathBuf>, reason: impl Into<String>) -> Self {
        Self {
            path: Some(path.into()),
            reason: reason.into(),
        }
    }

    /// Creates an invalid path error with only a reason.
    #[must_use]
    pub fn without_path(reason: impl Into<String>) -> Self {
        Self {
            path: None,
            reason: reason.into(),
        }
    }

    /// Returns the invalid path, if one was recorded.
    #[must_use]
    pub fn path(&self) -> Option<&Path> {
        self.path.as_deref()
    }

    /// Returns the reason the path is invalid.
    #[must_use]
    pub fn reason(&self) -> &str {
        &self.reason
    }
}

impl std::fmt::Display for InvalidPathError {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        match &self.path {
            Some(path) => write!(f, "{}: {}", self.reason, path.display()),
            None => f.write_str(&self.reason),
        }
    }
}

impl std::error::Error for InvalidPathError {}

/// Error type returned by wincent operations.
///
/// This enum is `#[non_exhaustive]`; always include a wildcard arm when
/// matching. Several struct variants are also `#[non_exhaustive]` so fields can
/// be added without breaking downstream matches.
#[derive(Error, Debug)]
#[non_exhaustive]
pub enum WincentError {
    /// Filesystem or process I/O failed.
    #[error("I/O error: {0}")]
    Io(#[from] std::io::Error),

    /// UTF-8 decoding failed.
    #[error("UTF-8 conversion error: {0}")]
    Utf8(#[from] std::string::FromUtf8Error),

    /// A supplied path is empty, malformed, missing, or has the wrong type.
    #[error("Invalid path: {0}")]
    InvalidPath(InvalidPathError),

    /// A function argument or requested option is invalid.
    #[error("Invalid argument: {0}")]
    InvalidArgument(String),

    /// The requested operation is not supported by this implementation.
    #[error("Operation not supported: {0}")]
    UnsupportedOperation(String),

    /// A non-I/O system or internal operation failed without a more specific
    /// structured error.
    #[error("System error: {0}")]
    SystemError(String),

    /// A higher-level operation failed and wrapped a lower-level error.
    #[error("{context}: {source}")]
    #[non_exhaustive]
    OperationContext {
        /// Description of the operation that failed.
        context: String,
        /// Underlying failure.
        #[source]
        source: Box<WincentError>,
    },

    /// Fixed-size array conversion failed while parsing binary data.
    #[error("Array conversion error: {0}")]
    ArrayConversion(#[from] std::array::TryFromSliceError),

    /// A Windows API call returned a failing HRESULT.
    #[error("Windows API error: HRESULT 0x{code:08X}: {message}")]
    #[non_exhaustive]
    WindowsApi {
        /// Raw failing HRESULT value.
        code: i32,
        /// Windows-provided or HRESULT-derived error message.
        message: String,
    },

    /// An operation exceeded its caller-provided wait timeout.
    ///
    /// For Shell and COM mutations this is an indeterminate outcome, not proof
    /// that the operation failed. The underlying operation may still complete
    /// after the caller receives this error.
    #[error("Operation timed out: {0}")]
    Timeout(String),

    /// The active Shell COM worker limit prevented an operation or verification
    /// step from starting.
    ///
    /// When returned before a mutation starts, the operation was not started.
    /// When returned during post-mutation verification, the mutation may already
    /// have run and the outcome is indeterminate; inspect state before retrying.
    #[error("Shell COM worker capacity is exhausted")]
    WorkerSaturated,

    /// A cooperating Quick Access lock denies mutation of this target.
    #[error("Quick Access category is locked: {target}")]
    #[non_exhaustive]
    QuickAccessLocked {
        /// Lock target whose mutation was refused.
        target: QuickAccessLockTarget,
    },

    /// This manager already has an outstanding Quick Access lock.
    #[error("Quick Access manager already holds a lock")]
    ManagerAlreadyLocked,

    /// This manager has no outstanding Quick Access lock.
    #[error("Quick Access manager has no lock to release")]
    ManagerNotLocked,

    /// Multiple independent cleanup steps failed.
    ///
    /// This variant has no single [`std::error::Error::source`]; inspect both
    /// fields instead.
    #[error("Multiple errors: {first}; {second}")]
    #[non_exhaustive]
    MultipleErrors {
        /// Error from the first failed cleanup step.
        first: Box<WincentError>,
        /// Error from the second failed cleanup step.
        second: Box<WincentError>,
    },

    /// A multi-category clear did not complete.
    ///
    /// Both flags can be `false` when neither Shell clear succeeded. A flag is
    /// also `true` when its Shell or direct clear succeeded but shortcut cleanup
    /// failed; inspect `source` before assuming the category is fully clean.
    #[error(
        "Quick Access clear incomplete (recent_files_cleared: {recent_files_cleared}, frequent_folders_cleared: {frequent_folders_cleared}): {source}"
    )]
    #[non_exhaustive]
    PartialClear {
        /// Whether the Recent Files Shell clear or direct CFB clear committed.
        recent_files_cleared: bool,
        /// Whether the Frequent Folders Shell clear or direct CFB clear committed.
        frequent_folders_cleared: bool,
        /// The underlying error that prevented the full clear from completing.
        #[source]
        source: Box<WincentError>,
    },

    /// Quick Access cleanup succeeded, but the follow-up Explorer refresh failed.
    ///
    /// The destructive cleanup has already completed. Do not repeat it merely
    /// because this error was returned.
    #[error("Quick Access clear succeeded but refresh failed: {source}")]
    #[non_exhaustive]
    PostClearRefresh {
        /// Refresh failure.
        #[source]
        source: Box<WincentError>,
    },

    /// The Frequent Folders Shell clear completed, but matching shortcut cleanup failed.
    ///
    /// The category was already changed; inspect remaining shortcuts before
    /// retrying. Link deletions before the failure are not rolled back.
    #[error("Quick Access Shell clear succeeded but link cleanup failed: {source}")]
    #[non_exhaustive]
    PostClearLinkCleanup {
        /// Shortcut cleanup failure.
        #[source]
        source: Box<WincentError>,
    },

    /// The item is already present in the requested Quick Access category.
    #[error("Item already exists in {qa_type}: {path}")]
    #[non_exhaustive]
    AlreadyExists {
        /// Path that was already present.
        path: String,
        /// Quick Access category where the item was found.
        qa_type: QuickAccess,
    },

    /// The item is not present in the requested Quick Access category.
    #[error("Item not found in {qa_type}: {path}")]
    #[non_exhaustive]
    NotInQuickAccess {
        /// Path that was not found.
        path: String,
        /// Quick Access category where the item was expected.
        qa_type: QuickAccess,
    },

    /// COM is already initialized on the current thread with an incompatible apartment model.
    #[error("COM apartment model mismatch: {0}")]
    ComApartmentMismatch(String),

    /// A `DestList` or Compound File Binary operation failed during parsing,
    /// validation, or serialization.
    #[error("DestList error: {0}")]
    DestListParse(String),

    /// The backing file changed after a direct `DestList` mutation took its snapshot.
    #[error("DestList backing file changed during direct mutation: {0}")]
    DestListConcurrentModification(PathBuf),

    /// A direct edit requires an existing backing file.
    ///
    /// Queries treat this state as empty. Direct edits do not create the file
    /// or ask Explorer to initialize it; existing empty CFBs remain editable.
    #[error("DestList backing file is missing: {0}")]
    DestListMissingBackingFile(PathBuf),

    /// A direct write reached its commit point, but a subsequent step failed.
    ///
    /// No automatic rollback is attempted. Inspect `progress` and check the
    /// live state before repeating a mutation.
    #[error("DestList commit succeeded but post-commit step `{step}` failed: {source}")]
    #[non_exhaustive]
    DestListPostCommit {
        /// Structured progress of both categories. Inspect this before retrying.
        progress: DestListWriteProgress,
        /// Post-commit step that failed.
        ///
        /// This is a diagnostic label. Do not rely on its exact value for
        /// programmatic control flow; match `source` instead.
        step: &'static str,
        /// Underlying failure.
        #[source]
        source: Box<WincentError>,
    },

    /// The `DestList` file uses a version that this parser does not support.
    ///
    /// Persisted versions 4 and 6 are supported. Version 0 represents an
    /// uninitialized stream and is handled separately.
    #[error("Unsupported DestList version: {0}")]
    DestListUnsupportedVersion(u32),
}

impl From<windows::core::Error> for WincentError {
    fn from(err: windows::core::Error) -> Self {
        Self::WindowsApi {
            code: err.code().0,
            message: err.message(),
        }
    }
}

impl WincentError {
    pub(crate) fn destlist_post_commit(
        category: QuickAccess,
        step: &'static str,
        source: Self,
    ) -> Self {
        Self::DestListPostCommit {
            progress: DestListWriteProgress::committed(category),
            step,
            source: Box::new(source),
        }
    }

    pub(crate) fn after_recent_commit(mut self) -> Self {
        match &mut self {
            Self::DestListPostCommit { progress, .. } => {
                progress.recent_files = DestListWriteState::Complete;
                self
            }
            _ => Self::DestListPostCommit {
                progress: DestListWriteProgress {
                    recent_files: DestListWriteState::Complete,
                    frequent_folders: DestListWriteState::NotCommitted,
                },
                step: "record_parent_folder_usage",
                source: Box::new(self),
            },
        }
    }

    pub(crate) fn operation_context(
        context: impl Into<String>,
        source: impl Into<WincentError>,
    ) -> Self {
        Self::OperationContext {
            context: context.into(),
            source: Box::new(source.into()),
        }
    }

    pub(crate) fn invalid_path_without_path(reason: impl Into<String>) -> Self {
        Self::InvalidPath(InvalidPathError::without_path(reason))
    }

    pub(crate) fn invalid_path(path: impl Into<PathBuf>, reason: impl Into<String>) -> Self {
        Self::InvalidPath(InvalidPathError::new(path, reason))
    }

    pub(crate) fn already_exists(path: impl Into<String>, qa_type: QuickAccess) -> Self {
        Self::AlreadyExists {
            path: path.into(),
            qa_type,
        }
    }

    pub(crate) fn not_in_quick_access(path: impl Into<String>, qa_type: QuickAccess) -> Self {
        Self::NotInQuickAccess {
            path: path.into(),
            qa_type,
        }
    }

    /// Returns `true` when a partial clear made user-visible progress.
    #[must_use]
    pub const fn clear_made_progress(&self) -> bool {
        match self {
            Self::PartialClear {
                recent_files_cleared,
                frequent_folders_cleared,
                ..
            } => *recent_files_cleared || *frequent_folders_cleared,
            Self::PostClearLinkCleanup { .. } => true,
            _ => false,
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::WincentResult;
    use std::io::{Error, ErrorKind};

    #[test]
    fn dual_write_reports_replacement_failure_and_post_commit_failure() {
        let source = WincentError::Io(Error::from(ErrorKind::PermissionDenied));
        let error = source.after_recent_commit();
        assert!(matches!(
            error,
            WincentError::DestListPostCommit { progress, source, .. }
                if progress.recent_files == DestListWriteState::Complete
                    && progress.frequent_folders == DestListWriteState::NotCommitted
                    && matches!(*source, WincentError::Io(_))
        ));

        let error = WincentError::destlist_post_commit(
            QuickAccess::FrequentFolders,
            "validate_live_destlist",
            WincentError::DestListParse("changed externally".to_string()),
        )
        .after_recent_commit();
        assert!(matches!(
            error,
            WincentError::DestListPostCommit { progress, step, .. }
                if progress.recent_files == DestListWriteState::Complete
                    && progress.frequent_folders == DestListWriteState::Committed
                    && step == "validate_live_destlist"
        ));
    }

    fn assert_error<T: std::error::Error>() {}

    #[test]
    fn error_conversions_preserve_variants() {
        let io_error = Error::new(ErrorKind::NotFound, "file not found");
        let wincent_error = WincentError::from(io_error);
        assert!(matches!(wincent_error, WincentError::Io(_)));

        let utf8_error = String::from_utf8(vec![0xff]).unwrap_err();
        assert!(matches!(
            WincentError::from(utf8_error),
            WincentError::Utf8(_)
        ));
    }

    #[test]
    fn invalid_path_error_exposes_path_and_reason() {
        assert_error::<InvalidPathError>();

        let error = InvalidPathError::new("test/path", "Path does not exist");
        assert_eq!(error.path(), Some(Path::new("test/path")));
        assert_eq!(error.reason(), "Path does not exist");
        assert_eq!(error.to_string(), "Path does not exist: test/path");

        let reason_only = InvalidPathError::without_path("Empty path provided");
        assert!(reason_only.path().is_none());
        assert_eq!(reason_only.reason(), "Empty path provided");
        assert_eq!(reason_only.to_string(), "Empty path provided");
    }

    #[test]
    fn result_alias_accepts_ok_and_err() {
        let success: WincentResult<()> = Ok(());
        assert!(success.is_ok());

        let failure: WincentResult<()> =
            Err(WincentError::InvalidArgument("missing value".to_string()));
        assert!(failure.is_err());
    }

    #[test]
    fn partial_clear_reports_flags_and_source() {
        let partial_clear = WincentError::PartialClear {
            recent_files_cleared: true,
            frequent_folders_cleared: false,
            source: Box::new(WincentError::SystemError(
                "failed to clear pinned folders".into(),
            )),
        };
        let rendered = partial_clear.to_string();
        assert!(rendered.contains("clear incomplete"));
        assert!(rendered.contains("recent_files_cleared: true"));
        assert!(rendered.contains("frequent_folders_cleared: false"));
        assert!(rendered.contains("failed to clear pinned folders"));
        assert!(partial_clear.clear_made_progress());
        assert!(std::error::Error::source(&partial_clear).is_some());

        let total_failure = WincentError::PartialClear {
            recent_files_cleared: false,
            frequent_folders_cleared: false,
            source: Box::new(WincentError::SystemError("all failed".into())),
        };
        assert!(!total_failure.clear_made_progress());
        assert!(
            WincentError::PostClearLinkCleanup {
                source: Box::new(WincentError::SystemError("link failure".into())),
            }
            .clear_made_progress()
        );
    }

    #[test]
    fn multiple_errors_reports_both_causes() {
        let error = WincentError::MultipleErrors {
            first: Box::new(WincentError::SystemError("recent failed".into())),
            second: Box::new(WincentError::SystemError("frequent failed".into())),
        };
        let rendered = error.to_string();
        assert!(rendered.starts_with("Multiple errors:"));
        assert!(rendered.contains("recent failed"));
        assert!(rendered.contains("frequent failed"));
    }

    #[test]
    fn quick_access_error_messages_use_display_names() {
        let already_exists = WincentError::AlreadyExists {
            path: "C:\\Work\\report.docx".to_string(),
            qa_type: QuickAccess::RecentFiles,
        };
        assert_eq!(
            already_exists.to_string(),
            "Item already exists in Recent Files: C:\\Work\\report.docx"
        );

        let locked = WincentError::QuickAccessLocked {
            target: QuickAccessLockTarget::FrequentFolders,
        };
        assert_eq!(
            locked.to_string(),
            "Quick Access category is locked: Frequent Folders"
        );
    }

    #[test]
    fn windows_api_display_uses_hex_hresult() {
        let error = WincentError::WindowsApi {
            code: -2_147_024_891,
            message: "Access is denied.".to_string(),
        };
        let rendered = error.to_string();
        assert!(rendered.contains("0x80070005"));
        assert!(rendered.contains("Access is denied."));
    }

    #[test]
    fn post_clear_refresh_preserves_source() {
        let error = WincentError::PostClearRefresh {
            source: Box::new(WincentError::SystemError("refresh failed".into())),
        };
        assert!(std::error::Error::source(&error).is_some());
        assert!(error.to_string().contains("clear succeeded"));
    }

    #[test]
    fn operation_context_preserves_source() {
        let error = WincentError::operation_context(
            "Failed to open Shell namespace",
            WincentError::WindowsApi {
                code: -2_147_024_891,
                message: "Access is denied.".to_string(),
            },
        );
        assert!(error.to_string().contains("Failed to open Shell namespace"));
        assert!(std::error::Error::source(&error).is_some());
    }
}
