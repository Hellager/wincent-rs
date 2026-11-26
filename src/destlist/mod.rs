//! Direct CFB parser for `.automaticDestinations-ms` Jump List backing files.
//!
//! This module provides rich per-entry metadata (access count, pin status, rank,
//! score, FILETIME) that is not available through the COM/Shell API used by the
//! rest of this crate.
//!
//! Offsets exposed by [`DestListEntry`] are logical
//! DestList stream offsets, not physical file offsets. CFB stream allocation
//! may be non-contiguous, and an embedded Shell Link payload is not guaranteed
//! to be byte-identical to the standalone `.lnk` in the Recent directory.
//! One Shell operation may update both Explorer backing files: adding a recent
//! file can also record access to its parent in Frequent Folders.
//!
//! # Quick Start
//!
//! ```rust,no_run
//! # {
//! use wincent::destlist::{parse_file, entries, recent_files_dest_path};
//!
//! let path = recent_files_dest_path().unwrap();
//! let parsed = parse_file(&path).unwrap();
//! for entry in entries(parsed.dest_list()) {
//!     println!("{} (count={})", entry.path(), entry.count());
//! }
//! # }
//! ```
//!
//! # Known Limitations
//!
//! **DestList versions 4 and 6 are supported.** Other persisted versions return
//! [`crate::error::WincentError::DestListUnsupportedVersion`].
//! Windows 11 build 26100.6584 v6 samples use the same observed header, entry,
//! variable path/SPS layout, and CRC-64 algorithm as v4. V6 Recent Files and
//! Frequent Folders still require different metadata rules: Recent entries
//! commonly use rank `-1`, while unpinned Frequent entries use nonnegative
//! ranks. V6 files may also contain a `DestListPropertyStore` stream, exposed
//! through [`AutomaticDestinations::dest_list_property_store`].
//! Explorer can also keep a zero-length `DestList` stream before the first
//! item is recorded. The parser represents that uninitialized state as version
//! `0`; it is not a persisted DestList format version.
//!
//! A parsed entry is not necessarily visible in Explorer. Explorer also
//! applies version- and list-specific metadata filters and loads the expected
//! Shell Link stream for visible candidates. In observed Windows 10 v4 Recent
//! Files, a missing stream caused only that candidate to be skipped; Explorer
//! did not repair the stream, remove the dangling entry, or rebuild the file.
//! [`visible_entries`] returns metadata-level candidates and does not validate
//! stream availability or apply a caller-specific result limit. Parsed files
//! expose [`AutomaticDestinations::rule_entries`] for the complete custom
//! CAutoList rule result driven by the built-in version- and list-specific rules,
//! [`AutomaticDestinations::shell_entries`] for a bounded, Shell-query-shaped
//! result, and [`AutomaticDestinations::cfb_entries`] for the raw parsed
//! DestList entries.

mod add;
pub(super) mod cfb;
mod edit;
mod empty;
mod manager;
/// Parser for Explorer `.automaticDestinations-ms` Jump List files.
pub mod parser;
mod remove;
#[cfg(test)]
pub(crate) mod test_support;
/// FILETIME conversion helpers for DestList timestamps.
pub mod time;
mod transaction;
mod update;
mod validation;

pub use edit::{DestListCommitResult, DestListEditSession};
pub use manager::DestListManager;
pub(crate) use parser::parse_file_if_exists;
pub use parser::{
    entries, frequent_folders_dest_path, parse_bytes, parse_bytes_with_kind, parse_file,
    parse_file_with_kind, quick_access_entries, quick_access_entries_for_kind,
    recent_files_dest_path, visible_entries, visible_entries_for_kind, AutomaticDestinations,
    CfbDirectoryEntry, CfbInfo, CfbStream, DestList, DestListEntry, DestListKind, Diagnostic,
    DiagnosticSeverity, PathSource, DEFAULT_FREQUENT_FOLDERS_NORMAL_SLOTS,
    DEFAULT_RECENT_FILES_RESULT_LIMIT, DEST_LIST_PROPERTY_STORE_STREAM,
    FREQUENT_FOLDERS_MIN_ACCESS_COUNT,
};
pub(crate) use parser::{frequent_folder_pin_status, FrequentFolderPinStatus};
pub use time::filetime_to_system_time;

/// Zero-based destination for a direct DestList item move.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum DestListPosition {
    /// Move the item to the first position in its list or pin group.
    First,
    /// Move the item to the last position in its list or pin group.
    Last,
    /// Move the item to a zero-based position in its list or pin group.
    Index(usize),
}

/// Changes supported for one DestList entry.
#[derive(Debug, Clone, Copy, Default, PartialEq)]
pub struct DestListItemUpdate {
    score: Option<f32>,
    pin_status: Option<i32>,
    rank: Option<i32>,
    access_count: Option<u32>,
    reserved_78: Option<u32>,
    position: Option<DestListPosition>,
}

impl DestListItemUpdate {
    /// Creates an empty update.
    #[must_use]
    pub const fn new() -> Self {
        Self {
            score: None,
            pin_status: None,
            rank: None,
            access_count: None,
            reserved_78: None,
            position: None,
        }
    }

    /// Sets the score written at entry offset `0x60`.
    #[must_use]
    pub const fn with_score(mut self, score: f32) -> Self {
        self.score = Some(score);
        self
    }

    /// Sets the raw pin status written at entry offset `0x6c`.
    #[must_use]
    pub const fn with_pin_status(mut self, pin_status: i32) -> Self {
        self.pin_status = Some(pin_status);
        self
    }

    /// Sets the raw rank written at entry offset `0x70`.
    #[must_use]
    pub const fn with_rank(mut self, rank: i32) -> Self {
        self.rank = Some(rank);
        self
    }

    /// Sets the access count written at entry offset `0x74`.
    #[must_use]
    pub const fn with_access_count(mut self, access_count: u32) -> Self {
        self.access_count = Some(access_count);
        self
    }

    /// Sets the raw reserved field written at entry offset `0x78`.
    #[must_use]
    pub const fn with_reserved_78(mut self, reserved_78: u32) -> Self {
        self.reserved_78 = Some(reserved_78);
        self
    }

    /// Sets the observed Windows 10 v4 ordinary-candidate hidden state.
    ///
    /// `true` writes `reserved_78 = 1`; `false` writes `reserved_78 = 0`.
    /// Pinned Frequent entries bypass this field and can remain visible when
    /// this is `true`.
    #[must_use]
    pub const fn with_ordinary_candidate_hidden(self, hidden: bool) -> Self {
        self.with_reserved_78(if hidden { 1 } else { 0 })
    }

    /// Moves the entry within its list or pin group.
    #[must_use]
    pub const fn with_position(mut self, position: DestListPosition) -> Self {
        self.position = Some(position);
        self
    }

    pub(crate) const fn score_value(&self) -> Option<f32> {
        self.score
    }

    pub(crate) const fn pin_status_value(&self) -> Option<i32> {
        self.pin_status
    }

    pub(crate) const fn rank_value(&self) -> Option<i32> {
        self.rank
    }

    pub(crate) const fn access_count_value(&self) -> Option<u32> {
        self.access_count
    }

    pub(crate) const fn reserved_78_value(&self) -> Option<u32> {
        self.reserved_78
    }

    pub(crate) const fn position_value(&self) -> Option<DestListPosition> {
        self.position
    }

    pub(crate) const fn is_empty(&self) -> bool {
        self.score.is_none()
            && self.pin_status.is_none()
            && self.rank.is_none()
            && self.access_count.is_none()
            && self.reserved_78.is_none()
            && self.position.is_none()
    }
}
