//! # wincent
//!
//! `wincent` is a Rust library for managing Windows Quick Access items, providing a safe and
//! efficient interface to interact with Windows Quick Access functionality.
//!
//! ## Key Features
//!
//! ### Core Operations
//! - Query Quick Access items (recent files and frequent folders)
//! - Add/Remove items to/from Quick Access
//! - Clear Quick Access categories
//! - Remove queried items directly via `QuickAccessItem::remove`
//!
//! ### Advanced Management
//! - On-disk DestList queries using rules recovered from Shell behavior
//! - Timeout protection for shell operations
//! - Force refresh support
//!
//! ### System Integration
//! - Windows API integration for reliable operations
//! - Native Shell and COM mutation paths
//! - Cross-version Windows support
//!
//! ## Quick Start
//!
//! ```rust,no_run
//! use wincent::prelude::*;
//!
//! fn main() -> WincentResult<()> {
//!     // Create manager instance
//!     let manager = QuickAccessManager::new();
//!     
//!     // Add a file to Recent Files
//!     manager.add_item("C:\\path\\to\\file.txt")?;
//!     
//!     // Query each category's UI-visible items
//!     for item in manager.recent_files()? {
//!         println!("{}", item.path().display());
//!     }
//!     
//!     Ok(())
//! }
//! ```
//!
//! ## Implementation Details
//!
//! - Implements timeout mechanism to prevent deadlocks
//! - Reads Quick Access directly from DestList data without live Shell queries
//! - Applies Quick Access UI filtering recovered from observed Explorer behavior
//! - Handles system-specific edge cases
//!
//! ## Safety and Reliability
//!
//! - Validates all paths before operations
//! - Provides comprehensive error handling
//! - Separates Recent Files backing-data rebuilds from Explorer window refreshes
//! - Manages system resources properly
//!
//! ## Best Practices
//!
//! - Treat successful add/remove calls as successful Shell mutations, not as a
//!   guarantee that persisted queries and open Explorer views are synchronized
//! - Treat mutation timeouts as indeterminate outcomes; inspect state before
//!   issuing another mutation
//! - Call [`manager::QuickAccessManager::refresh`] explicitly when an open
//!   Explorer Quick Access or Home view should be notified and refreshed
//!

mod backend;
mod clear;
pub mod error;
mod lock;
pub mod manager;
mod platform;
mod recent_links;
mod shell;

#[cfg(test)]
extern crate self as wincent;

#[cfg(all(test, windows))]
#[path = "destlist/diagnostics/add_item_latency.rs"]
mod add_item_latency_diagnostics;
#[cfg(all(test, windows))]
#[path = "destlist/diagnostics/get_item_latency.rs"]
mod get_item_latency_diagnostics;
#[cfg(all(test, windows))]
#[path = "destlist/diagnostics/quick_access_manager/main.rs"]
mod quick_access_manager_diagnostics;
#[cfg(all(test, windows))]
#[path = "destlist/diagnostics/refresh_sync.rs"]
mod refresh_sync_diagnostics;
mod visible;

pub mod destlist;

/// Convenient re-exports for common Quick Access operations.
pub mod prelude {
    pub use crate::error::{InvalidPathError, WincentError};
    pub use crate::lock::{QuickAccessLockTarget, ShortcutCleanupFailure, UnlockReport};
    pub use crate::manager::{QuickAccessItem, QuickAccessManager, QuickAccessManagerBuilder};
    pub use crate::visible::VisibilityTarget;

    pub use crate::{QuickAccess, WincentResult};

    pub use crate::destlist::{
        AutomaticDestinations, CfbInfo, CfbStream, DEFAULT_FREQUENT_FOLDERS_NORMAL_SLOTS,
        DEFAULT_RECENT_FILES_RESULT_LIMIT, DEST_LIST_PROPERTY_STORE_STREAM, DestList,
        DestListCommitResult, DestListEditSession, DestListEntry, DestListItemUpdate, DestListKind,
        DestListManager, DestListPosition, DestListRuleSet, Diagnostic, DiagnosticSeverity,
        FREQUENT_FOLDERS_MIN_ACCESS_COUNT, PathSource,
    };
}

pub use crate::error::{InvalidPathError, WincentError};

pub use crate::lock::{QuickAccessLockTarget, ShortcutCleanupFailure, UnlockReport};
pub use crate::manager::{QuickAccessItem, QuickAccessManager, QuickAccessManagerBuilder};
pub use crate::visible::VisibilityTarget;

/// Quick Access categories supported by this crate.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum QuickAccess {
    /// Frequently used or pinned folders shown by Quick Access.
    FrequentFolders,
    /// Recently used files shown by Quick Access.
    RecentFiles,
    /// Both Recent Files and Frequent Folders.
    All,
}

impl QuickAccess {
    /// Returns the user-facing name of this category.
    #[must_use]
    pub const fn as_str(self) -> &'static str {
        match self {
            Self::FrequentFolders => "Frequent Folders",
            Self::RecentFiles => "Recent Files",
            Self::All => "All",
        }
    }
}

impl std::fmt::Display for QuickAccess {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        f.write_str(self.as_str())
    }
}

/// Result type used by wincent APIs.
pub type WincentResult<T> = Result<T, WincentError>;
