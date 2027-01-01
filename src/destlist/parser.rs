//! Read-only parser for Explorer `.automaticDestinations-ms` backing files.
//!
//! This module consumes a Compound File Binary container through
//! [`super::cfb`], extracts the `DestList` stream and per-entry numeric Shell
//! Link streams, and exposes raw metadata plus rule-filtered views through
//! [`AutomaticDestinations`], [`DestList`], and [`DestListEntry`].
//!
//! ## Parse pipeline
//!
//! 1. [`parse_file`], [`parse_file_if_exists`], and
//!    [`parse_bytes_with_kind`] read the CFB container and preserve all
//!    directory entries and bytes in [`CfbInfo`].
//! 2. A stream-free CFB without `DestList`, or a zero-length `DestList`
//!    stream, is represented as uninitialized version `0` with an informational
//!    diagnostic. Other versions besides `4` and `6` return
//!    [`WincentError::DestListUnsupportedVersion`].
//! 3. The 32-byte header and variable-length entries are decoded from the
//!    logical DestList stream. Truncated tails and trailing bytes produce
//!    warnings; each entry records its checksum validity and per-entry
//!    diagnostics.
//! 4. Entries resolve a display path from the numeric Shell Link stream when
//!    possible (`LinkInfo` local path, network path, then `StringData` relative
//!    path for `knownfolder:`/`::` entries); the raw path is retained when the
//!    stream is missing or unusable. Ordinary entries prefer a valid Shell Link
//!    local/network target because the stored raw path can be stale.
//!
//! ## Rule evaluation and UI filtering
//!
//! [`AutomaticDestinations::rule_entries`] applies [`DestListRuleSet`] for the
//! detected [`DestListKind`]: whole-table CRC/score validation, `reserved_78`
//! filtering, Shell Link stream checks, version/kind-specific Frequent
//! ordering and slot limits, path deduplication, and optional Jump List
//! backing-file retention. [`AutomaticDestinations::shell_entries`] applies
//! the caller-supplied query window. [`AutomaticDestinations::ui_entries`]
//! adds the Folder Options hidden/protected-item filter from file attributes
//! serialized in the numeric Shell Link stream; it models the Quick Access UI
//! and is not an independent Shell query oracle.
//!
//! `super::manager` and `super::edit` build user-facing operations on these
//! types, while `super::validation` applies the table-level acceptance boundary
//! before rewrites are committed. Defaults reflect the Windows 10 1809 and
//! 22H2 v4 records plus the limited Windows 11 26100.6584 v6 observations.
//!
//! ## Known limitations
//!
//! - DestList versions other than `4` and `6` are rejected rather than decoded.
//! - Slot, access-count, and score defaults are observed heuristics and may
//!   need a custom [`DestListRuleSet`] on untested Windows builds.
//! - `CfbDirectoryEntry::start_sector` is always `None` because the `cfb`
//!   backend exposes logical streams rather than allocator sector ids.
//! - Shell Link path resolution reads `LinkInfo` and `StringData` only;
//!   `LinkTargetIDList` is skipped and relative paths are returned as stored
//!   rather than joined to a directory. SPS payload bytes are skipped, not
//!   interpreted.
//! - Hostname decoding is heuristic: NUL-padded single-byte text decoded with
//!   the system ANSI code page is preferred, with a limited UTF-16 fallback for
//!   empty or UTF-16-patterned fields.

use std::cmp::Ordering;
use std::collections::HashSet;
use std::fs;
use std::path::{Path, PathBuf};

use crate::WincentResult;
use crate::error::WincentError;
use crate::platform::path::{PathComparisonCache, normalize_path_for_ui_dedupe};
use crate::platform::windows::{
    AUTOMATIC_DESTINATIONS_DIR, decode_system_ansi, get_windows_recent_folder,
};
pub(crate) use crate::platform::windows::{
    FREQUENT_FOLDERS_AUTOMATIC_DESTINATION as FREQUENT_FOLDERS_APPID,
    RECENT_FILES_AUTOMATIC_DESTINATION as RECENT_FILES_APPID,
};

use super::cfb::{CompoundFile, decode_utf16_lossy, read_i32, read_u16, read_u32, read_u64};
/// CFB stream observed alongside the DestList stream in Windows 11 v6 files.
pub const DEST_LIST_PROPERTY_STORE_STREAM: &str = "DestListPropertyStore";
/// Observed result window for Explorer's default Recent Files namespace query.
///
/// Windows 10 1809 (`17763.1`) and 22H2 (`19045.6456`) both retained more raw
/// entries while returning at most 20 Recent Files from the default Shell
/// query. This is an implementation detail observed on those builds, not a
/// public registry/SDK constant; callers of public Shell APIs can request a
/// different count.
pub const DEFAULT_RECENT_FILES_RESULT_LIMIT: usize = 20;
/// Observed number of unpinned Frequent Folders slots in Explorer Quick Access.
///
/// The value `4` was read from the private `s_unpinnedDisplayCap` variable on
/// Windows 10 1809 (`17763.1`). The 22H2 experiments confirmed the access-count
/// threshold but did not independently inspect this private variable, so this
/// remains an observed heuristic rather than a cross-version Windows contract.
pub const DEFAULT_FREQUENT_FOLDERS_NORMAL_SLOTS: i32 = 4;
/// Minimum access count observed for an unpinned Frequent Folders entry to be
/// returned by Explorer on Windows 10 1809 and 22H2.
pub const FREQUENT_FOLDERS_MIN_ACCESS_COUNT: u32 = 3;

const DEST_LIST_HEADER_LEN: usize = 0x20;
/// `_IsValidHeader` in `windows.storage.dll` rejects headers declaring more
/// than `0x7D0` entries. The same limit is confirmed in Windows 11 25H2.
pub(super) const MAX_DEST_LIST_ENTRY_COUNT: usize = 0x7D0;
const HEADER_VERSION_OFFSET: usize = 0x00;
const HEADER_ENTRY_COUNT_OFFSET: usize = 0x04;
const HEADER_PINNED_COUNT_OFFSET: usize = 0x08;
const HEADER_COUNTER_OFFSET: usize = 0x0c;
const HEADER_LAST_ENTRY_ID_OFFSET: usize = 0x10;
const HEADER_ACTION_COUNT_OFFSET: usize = 0x18;

const SHELL_LINK_HEADER_LEN: usize = 0x4c;
const SHELL_LINK_HEADER_FLAGS_OFFSET: usize = 0x14;
const SHELL_LINK_FILE_ATTRIBUTES_OFFSET: usize = 0x18;
const SHELL_LINK_CLSID: [u8; 16] = [
    0x01, 0x14, 0x02, 0x00, 0x00, 0x00, 0x00, 0x00, 0xC0, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x46,
];
const LINK_FLAG_HAS_ID_LIST: u32 = 0x1;
const LINK_FLAG_HAS_LINK_INFO: u32 = 0x2;
const LINK_FLAG_HAS_NAME: u32 = 0x4;
const LINK_FLAG_HAS_RELATIVE_PATH: u32 = 0x8;
const LINK_FLAG_HAS_WORKING_DIR: u32 = 0x10;
const LINK_FLAG_HAS_ARGUMENTS: u32 = 0x20;
const LINK_FLAG_HAS_ICON_LOCATION: u32 = 0x40;
const LINK_FLAG_IS_UNICODE: u32 = 0x80;
const LINK_FLAG_FORCE_NO_LINK_INFO: u32 = 0x0000_0200;
const LINK_INFO_VOLUME_ID_AND_LOCAL_BASE_PATH: u32 = 0x0000_0001;
const LINK_INFO_COMMON_NETWORK_RELATIVE_LINK_AND_PATH_SUFFIX: u32 = 0x0000_0002;
const FILE_ATTRIBUTE_HIDDEN: u32 = 0x0000_0002;
const FILE_ATTRIBUTE_SYSTEM: u32 = 0x0000_0004;

/// Configuration for custom CAutoList-style rule evaluation.
///
/// The crate ships one default configuration per list kind; use
/// [`DestListRuleSet::for_kind`] to obtain it. The defaults encode the rules
/// observed on Windows 10 1809 and 22H2 so a future Windows version that
/// changes one of these behaviors only needs a new default configuration, not
/// a code change.
#[derive(Debug, Clone, PartialEq)]
pub struct DestListRuleSet {
    /// Requires every entry to have a valid CRC-64 checksum; one invalid
    /// checksum empties the whole result, matching the observed system
    /// behavior.
    pub require_all_checksums_valid: bool,
    /// Requires `score >= 0.0` for every entry; ordinary negative values,
    /// `-Infinity`, and `NaN` invalidate the whole result while `-0.0` and
    /// `+Infinity` remain valid, matching the observed system behavior.
    pub require_non_negative_scores: bool,
    /// Drops ordinary candidates whose reserved field at offset `0x78` is
    /// nonzero. Observed Windows 10 v4 pinned Frequent entries bypass this
    /// field check.
    pub hide_entries_with_reserved_78: bool,
    /// Drops candidates whose numeric Shell Link stream is missing or does not
    /// look like a valid Shell Link header.
    pub require_shell_link_stream: bool,
    /// Drops duplicate Windows paths after the first occurrence in MRU order.
    pub dedupe_windows_paths: bool,
    /// Keeps the best Jump List backing file as a Recent Files candidate.
    pub keep_jump_list_backing_file: bool,
    /// Minimum `count` for an unpinned Frequent Folders entry.
    pub frequent_min_access_count: u32,
    /// Prefers unpinned Frequent Folders candidates with a nonzero score when
    /// filling the available normal slots.
    ///
    /// Positive-score candidates fill up to `frequent_normal_slots` first; if
    /// slots remain, zero-score candidates fill them in rank order. When
    /// enough positive-score candidates exist, zero-score candidates are
    /// excluded. Observed on Windows 10 1809 and 22H2 (including VM probes with
    /// both filled and unfilled slots). Pinned entries bypass this preference.
    pub frequent_prefer_nonzero_score: bool,
    /// Maximum number of unpinned Frequent Folders entries returned before
    /// pinned entries are prepended.
    ///
    /// v4 truncates the sorted candidate list to this many entries; v6 requires
    /// a nonnegative rank below this threshold.
    pub frequent_normal_slots: i32,
    /// Sorts Frequent Folders candidates by `rank` ascending.
    ///
    /// v4 additionally treats the legacy `rank = -1` default-folder state as
    /// unranked (eligible after ranked entries), breaks ties by newest
    /// interaction first, then entry number; unranked ties use ascending entry
    /// number. v6 observed direct-write order uses rank ascending only.
    pub frequent_sort_by_rank: bool,
}

impl DestListRuleSet {
    /// Returns the default configuration for the given list kind.
    ///
    /// Recent Files and Frequent Folders use different rules despite sharing
    /// the same persisted v4/v6 entry layout. `Unknown` receives the Recent
    /// Files configuration; `apply_rule_set` still selects Frequent rules
    /// when pinned entries are present, matching the observed Explorer
    /// heuristic.
    #[must_use]
    pub fn for_kind(kind: DestListKind) -> Self {
        match kind {
            DestListKind::FrequentFolders => Self::frequent_folders(),
            DestListKind::RecentFiles | DestListKind::Unknown => Self::recent_files(),
        }
    }

    /// Default Recent Files rules observed on Windows 10 1809 and 22H2.
    #[must_use]
    pub fn recent_files() -> Self {
        Self {
            require_all_checksums_valid: true,
            require_non_negative_scores: true,
            hide_entries_with_reserved_78: true,
            require_shell_link_stream: true,
            dedupe_windows_paths: true,
            keep_jump_list_backing_file: true,
            frequent_min_access_count: FREQUENT_FOLDERS_MIN_ACCESS_COUNT,
            frequent_prefer_nonzero_score: true,
            frequent_normal_slots: DEFAULT_FREQUENT_FOLDERS_NORMAL_SLOTS,
            frequent_sort_by_rank: true,
        }
    }

    /// Default Frequent Folders rules observed on Windows 10 1809 and 22H2.
    #[must_use]
    pub fn frequent_folders() -> Self {
        Self {
            require_all_checksums_valid: true,
            require_non_negative_scores: true,
            hide_entries_with_reserved_78: true,
            require_shell_link_stream: true,
            dedupe_windows_paths: true,
            keep_jump_list_backing_file: false,
            frequent_min_access_count: FREQUENT_FOLDERS_MIN_ACCESS_COUNT,
            frequent_prefer_nonzero_score: true,
            frequent_normal_slots: DEFAULT_FREQUENT_FOLDERS_NORMAL_SLOTS,
            frequent_sort_by_rank: true,
        }
    }
}

impl Default for DestListRuleSet {
    fn default() -> Self {
        Self::recent_files()
    }
}

/// Logical Explorer list stored in an Automatic Destinations file.
///
/// DestList v4 does not contain a reliable discriminator between Recent Files
/// and Frequent Folders. Prefer the kind detected from the well-known AppID
/// filename, or pass it explicitly when parsing a renamed evidence file.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
#[non_exhaustive]
pub enum DestListKind {
    /// Explorer Recent Files.
    RecentFiles,
    /// Explorer Frequent Folders.
    FrequentFolders,
    /// The source filename did not identify a well-known Explorer list.
    Unknown,
}

/// Pin state for a path in Explorer's Frequent Folders DestList.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum FrequentFolderPinStatus {
    /// A matching Frequent Folders entry is pinned.
    Pinned,
    /// Matching Frequent Folders entries exist, but none are pinned.
    Unpinned,
    /// No matching Frequent Folders entry was found.
    NotFound,
}

/// Parsed `.automaticDestinations-ms` file.
#[derive(Debug, Clone, PartialEq)]
pub struct AutomaticDestinations {
    /// Logical Explorer list identified by the source filename or caller.
    pub(crate) kind: DestListKind,
    /// Compound File Binary container metadata.
    pub(crate) cfb_info: CfbInfo,
    /// Parsed DestList stream.
    pub(crate) dest_list: DestList,
}

impl AutomaticDestinations {
    /// Logical Explorer list represented by this file.
    #[must_use]
    pub fn kind(&self) -> DestListKind {
        self.kind
    }

    /// Compound File Binary container metadata.
    #[must_use]
    pub fn cfb_info(&self) -> &CfbInfo {
        &self.cfb_info
    }

    /// Parsed DestList stream.
    #[must_use]
    pub fn dest_list(&self) -> &DestList {
        &self.dest_list
    }

    /// Returns the optional Windows 11 DestList property-store stream.
    ///
    /// Build 26100.6584 v6 samples contained a four-byte zero value. The
    /// stream is exposed without assigning semantics to future nonzero or
    /// differently sized payloads.
    #[must_use]
    pub fn dest_list_property_store(&self) -> Option<&CfbStream> {
        self.cfb_info.stream(DEST_LIST_PROPERTY_STORE_STREAM)
    }

    /// Interprets the first four property-store bytes as a little-endian value.
    ///
    /// Returns `None` when the stream is absent or shorter than four bytes.
    #[must_use]
    pub fn dest_list_property_store_value(&self) -> Option<u32> {
        let bytes = self.dest_list_property_store()?.data().get(..4)?;
        Some(u32::from_le_bytes([bytes[0], bytes[1], bytes[2], bytes[3]]))
    }

    /// Returns stream-backed entries that satisfy the list's visibility rules.
    ///
    /// This method uses the list kind captured while parsing and drops entries
    /// whose expected numeric Shell Link stream is absent or does not have a
    /// valid Shell Link header. It does not apply a caller result limit; use
    /// [`AutomaticDestinations::shell_entries`] for a Shell-query-shaped result.
    #[must_use]
    pub fn visible_entries(&self) -> Vec<DestListEntry> {
        self.rule_entries()
    }

    /// Applies the observed CAutoList rules without a caller result limit.
    ///
    /// This is the complete custom rule-parser result. It validates entry
    /// checksums and scores, applies version/list-specific metadata rules, requires a
    /// loadable numeric Shell Link stream, and preserves the resulting list
    /// order. Raw CFB entries remain available through [`Self::cfb_entries`].
    #[must_use]
    pub fn rule_entries(&self) -> Vec<DestListEntry> {
        self.entries_for_rule_set(&DestListRuleSet::for_kind(self.kind))
    }

    /// Applies the Quick Access UI hidden-item rule to the custom rule result.
    ///
    /// Explorer uses the file attributes serialized in each numeric Shell Link
    /// stream when the item was added. It does not re-read the target's current
    /// filesystem attributes for this decision. Therefore an item hidden after
    /// it was added remains visible, while an item already hidden when added is
    /// omitted unless Folder Options is configured to show hidden items.
    ///
    /// Protected operating-system entries (`Hidden` plus `System`) additionally
    /// require `ShowSuperHidden`.
    #[must_use]
    pub(crate) fn ui_entries(
        &self,
        show_hidden_items: bool,
        show_super_hidden_items: bool,
    ) -> Vec<DestListEntry> {
        let mut entries = self.rule_entries();
        if !(show_hidden_items && show_super_hidden_items) {
            entries.retain(|entry| {
                !self.shell_link_target_is_filtered(
                    entry,
                    show_hidden_items,
                    show_super_hidden_items,
                )
            });
        }
        entries
    }

    /// Applies a caller-supplied [`DestListRuleSet`] without a result limit.
    ///
    /// Most callers should prefer [`Self::rule_entries`], which applies the
    /// built-in default configuration for the parsed list kind. This entry
    /// point exists for advanced version-adaptation and diagnostic work; the
    /// same filtering can always be reproduced from [`Self::cfb_entries`].
    #[must_use]
    pub fn entries_for_rule_set(&self, rules: &DestListRuleSet) -> Vec<DestListEntry> {
        let mut entries = apply_rule_set(&self.dest_list, self.kind, rules);
        if rules.require_shell_link_stream {
            entries.retain(|entry| self.has_shell_link_stream(entry));
        }
        entries
    }

    /// Returns stream-backed visibility candidates using a custom number of
    /// unpinned Frequent Folders slots.
    #[must_use]
    pub fn quick_access_entries(&self, normal_slot_count: i32) -> Vec<DestListEntry> {
        quick_access_entries_for_kind(&self.dest_list, self.kind, normal_slot_count)
            .into_iter()
            .filter(|entry| self.has_shell_link_stream(entry))
            .collect()
    }

    /// Returns the entries a bounded Shell list query can return.
    ///
    /// The limit is a query window, not a storage cap. Raw entries remain
    /// available through [`DestList::entries`]. Use
    /// [`DEFAULT_RECENT_FILES_RESULT_LIMIT`] to mirror the default Windows 10
    /// Recent Files query observed on 1809 and 22H2.
    #[must_use]
    pub fn shell_entries(&self, result_limit: usize) -> Vec<DestListEntry> {
        let mut entries = self.rule_entries();
        entries.truncate(result_limit);
        entries
    }

    /// Returns every raw DestList entry parsed from the CFB container.
    ///
    /// No CAutoList validity, visibility, stream, deduplication, ordering, or
    /// query-window rule is applied. Use [`Self::rule_entries`] for the custom
    /// rule-parser result and [`Self::shell_entries`] for a bounded view.
    #[must_use]
    pub fn cfb_entries(&self) -> &[DestListEntry] {
        self.dest_list.entries()
    }

    /// Checks for a numeric stream with a valid Shell Link header.
    fn has_shell_link_stream(&self, entry: &DestListEntry) -> bool {
        self.cfb_info
            .stream(entry.stream_name())
            .is_some_and(|stream| looks_like_lnk_stream(stream.data()))
    }

    /// Applies the Folder Options hidden/super-hidden rule to one entry.
    fn shell_link_target_is_filtered(
        &self,
        entry: &DestListEntry,
        show_hidden_items: bool,
        show_super_hidden_items: bool,
    ) -> bool {
        let Some(attributes) = self
            .cfb_info
            .stream(entry.stream_name())
            .and_then(|stream| shell_link_file_attributes(stream.data()))
        else {
            return false;
        };

        let hidden = attributes & FILE_ATTRIBUTE_HIDDEN != 0;
        let system = attributes & FILE_ATTRIBUTE_SYSTEM != 0;

        hidden && (!show_hidden_items || (system && !show_super_hidden_items))
    }
}

/// CFB container metadata.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct CfbInfo {
    /// CFB major version (`3` or `4`).
    pub(crate) major_version: u16,
    /// Regular sector size in bytes.
    pub(crate) sector_size: usize,
    /// Mini-sector size in bytes.
    pub(crate) mini_sector_size: usize,
    /// Stream-size threshold below which CFB mini streams are used.
    pub(crate) mini_cutoff_size: u32,
    /// Directory entries found in the CFB container.
    pub(crate) directory_entries: Vec<CfbDirectoryEntry>,
    /// Complete contents of every stream in the CFB container.
    pub(crate) streams: Vec<CfbStream>,
}

impl CfbInfo {
    /// CFB major version (`3` or `4`).
    #[must_use]
    pub fn major_version(&self) -> u16 {
        self.major_version
    }

    /// Regular sector size in bytes.
    #[must_use]
    pub fn sector_size(&self) -> usize {
        self.sector_size
    }

    /// Mini-sector size in bytes.
    #[must_use]
    pub fn mini_sector_size(&self) -> usize {
        self.mini_sector_size
    }

    /// Stream-size threshold below which CFB mini streams are used.
    #[must_use]
    pub fn mini_cutoff_size(&self) -> u32 {
        self.mini_cutoff_size
    }

    /// Directory entries found in the CFB container.
    #[must_use]
    pub fn directory_entries(&self) -> &[CfbDirectoryEntry] {
        &self.directory_entries
    }

    /// Complete contents of every stream in the CFB container.
    #[must_use]
    pub fn streams(&self) -> &[CfbStream] {
        &self.streams
    }

    /// Finds a stream by its entry name using ASCII case-insensitive matching.
    ///
    /// This covers Explorer's `DestList`, `DestListPropertyStore`, and
    /// hexadecimal numeric Shell Link stream names.
    #[must_use]
    pub fn stream(&self, name: &str) -> Option<&CfbStream> {
        self.streams
            .iter()
            .find(|stream| stream.name.eq_ignore_ascii_case(name))
    }

    /// Finds a stream by its full path inside the CFB container.
    #[must_use]
    pub fn stream_at(&self, path: impl AsRef<Path>) -> Option<&CfbStream> {
        let path = path.as_ref();
        self.streams.iter().find(|stream| stream.path == path)
    }
}

/// A single CFB directory entry (stream or storage).
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct CfbDirectoryEntry {
    /// Directory entry name.
    pub(crate) name: String,
    /// Full logical path inside the CFB container.
    pub(crate) path: PathBuf,
    /// Raw CFB object type.
    pub(crate) object_type: u8,
    /// Allocator start sector when exposed by the CFB backend.
    ///
    /// The current `cfb` backend exposes logical streams rather than physical
    /// sector chains, so this value is always `None`. DestList entry offsets
    /// are likewise logical stream offsets, not physical file offsets.
    pub(crate) start_sector: Option<u32>,
    /// Stream size in bytes.
    pub(crate) stream_size: u64,
}

impl CfbDirectoryEntry {
    /// Directory entry name.
    #[must_use]
    pub fn name(&self) -> &str {
        &self.name
    }

    /// Full logical path inside the CFB container.
    #[must_use]
    pub fn path(&self) -> &Path {
        &self.path
    }

    /// Raw CFB object type.
    #[must_use]
    pub fn object_type(&self) -> u8 {
        self.object_type
    }

    /// Allocator start sector when exposed by the CFB backend.
    ///
    /// The current `cfb` backend exposes logical streams rather than physical
    /// sector chains, so this value is always `None`. DestList entry offsets
    /// are likewise logical stream offsets, not physical file offsets.
    #[must_use]
    pub fn start_sector(&self) -> Option<u32> {
        self.start_sector
    }

    /// Stream size in bytes.
    #[must_use]
    pub fn stream_size(&self) -> u64 {
        self.stream_size
    }
}

/// A fully-read CFB stream.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct CfbStream {
    /// Stream entry name.
    pub(crate) name: String,
    /// Full logical path inside the CFB container.
    pub(crate) path: PathBuf,
    /// Complete stream contents.
    pub(crate) data: Vec<u8>,
}

impl CfbStream {
    /// Stream entry name.
    #[must_use]
    pub fn name(&self) -> &str {
        &self.name
    }

    /// Full logical path inside the CFB container.
    #[must_use]
    pub fn path(&self) -> &Path {
        &self.path
    }

    /// Stream length in bytes.
    #[must_use]
    pub fn len(&self) -> usize {
        self.data.len()
    }

    /// Whether the stream is empty.
    #[must_use]
    pub fn is_empty(&self) -> bool {
        self.data.is_empty()
    }

    /// Complete stream contents.
    #[must_use]
    pub fn data(&self) -> &[u8] {
        &self.data
    }
}

/// Severity for non-fatal DestList parse diagnostics.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum DiagnosticSeverity {
    /// Informational parser note.
    Info,
    /// Non-fatal parse issue; hard failures are returned as [`WincentError`].
    Warning,
}

/// Non-fatal parse diagnostic.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Diagnostic {
    severity: DiagnosticSeverity,
    context: String,
    message: String,
}

impl Diagnostic {
    /// Creates an informational diagnostic.
    #[must_use]
    pub fn info(context: impl Into<String>, message: impl Into<String>) -> Self {
        Self {
            severity: DiagnosticSeverity::Info,
            context: context.into(),
            message: message.into(),
        }
    }

    /// Creates a warning diagnostic.
    #[must_use]
    pub fn warning(context: impl Into<String>, message: impl Into<String>) -> Self {
        Self {
            severity: DiagnosticSeverity::Warning,
            context: context.into(),
            message: message.into(),
        }
    }

    /// Diagnostic severity.
    #[must_use]
    pub fn severity(&self) -> DiagnosticSeverity {
        self.severity
    }

    /// Parser context that emitted this diagnostic.
    #[must_use]
    pub fn context(&self) -> &str {
        &self.context
    }

    /// Human-readable diagnostic message.
    #[must_use]
    pub fn message(&self) -> &str {
        &self.message
    }
}

/// Origin of a path candidate observed while parsing a DestList entry.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct PathSource {
    source: String,
    value: String,
}

impl PathSource {
    /// Creates a path candidate tagged with the parser location that produced it.
    pub(crate) fn new(source: impl Into<String>, value: impl Into<String>) -> Self {
        Self {
            source: source.into(),
            value: value.into(),
        }
    }

    /// Name of the source that produced this path candidate.
    #[must_use]
    pub fn source(&self) -> &str {
        &self.source
    }

    /// Path candidate value.
    #[must_use]
    pub fn value(&self) -> &str {
        &self.value
    }
}

/// Parsed DestList stream header + entries.
#[derive(Debug, Clone, PartialEq)]
pub struct DestList {
    /// DestList format version.
    pub(crate) version: u32,
    /// Entry count declared by the DestList header.
    ///
    /// This can include logically hidden entries and entries whose expected
    /// Shell Link stream is missing.
    pub(crate) declared_entry_count: usize,
    /// Number of pinned entries declared by the DestList header.
    pub(crate) pinned_entry_count: u32,
    /// Raw field at header offset `0x0c`.
    pub(crate) header_counter_raw: u32,
    /// Raw header field interpreted as `f32`. In observed v4 files this is
    /// approximately the sum of the entry scores.
    pub(crate) header_counter_f32: f32,
    /// Last entry id assigned by Explorer.
    pub(crate) last_entry_id: u64,
    /// Low 32 bits of [`DestList::last_entry_id`].
    pub(crate) last_entry_number: u32,
    /// Raw 64-bit field stored at header offset `0x18`.
    ///
    /// Its exact meaning is not confirmed. Observed v4 files advanced it by
    /// two for one add operation and left it unchanged for a Shell/COM logical
    /// remove operation. A Windows 11 v6 revisit advanced it by one.
    pub(crate) add_delete_action_count: u64,
    /// Parsed DestList entries, including hidden or dangling entries that
    /// Explorer may omit from a query.
    pub(crate) entries: Vec<DestListEntry>,
    /// Non-fatal parse diagnostics.
    pub(crate) diagnostics: Vec<Diagnostic>,
}

impl DestList {
    /// DestList format version.
    ///
    /// Explorer can keep an initialized CFB with a zero-length `DestList`
    /// stream before the first Recent item is recorded. A stream-free CFB
    /// also has version `0`; it is not a persisted DestList format.
    #[must_use]
    pub fn version(&self) -> u32 {
        self.version
    }

    /// Returns whether the DestList is uninitialized (version `0`).
    ///
    /// This covers both a stream-free CFB without a `DestList` stream and an
    /// Explorer-created zero-length `DestList` stream before the first item is
    /// recorded. A parsed version-0 state always has no entries.
    #[must_use]
    pub fn is_uninitialized(&self) -> bool {
        self.version == 0 && self.declared_entry_count == 0 && self.entries.is_empty()
    }

    /// Entry count declared by the DestList header.
    ///
    /// This can include logically hidden entries and entries whose expected
    /// Shell Link stream is missing.
    #[must_use]
    pub fn declared_entry_count(&self) -> usize {
        self.declared_entry_count
    }

    /// Number of pinned entries declared by the DestList header.
    #[must_use]
    pub fn pinned_entry_count(&self) -> u32 {
        self.pinned_entry_count
    }

    /// Raw field at header offset `0x0c`.
    #[must_use]
    pub fn header_counter_raw(&self) -> u32 {
        self.header_counter_raw
    }

    /// Raw header field at `0x0c` interpreted as `f32`.
    ///
    /// In observed v4 and v6 files this is approximately the sum of the entry
    /// scores; its meaning in every supported build is not yet confirmed.
    #[must_use]
    pub fn header_counter_f32(&self) -> f32 {
        self.header_counter_f32
    }

    /// Last entry id assigned by Explorer.
    #[must_use]
    pub fn last_entry_id(&self) -> u64 {
        self.last_entry_id
    }

    /// Low 32 bits of [`DestList::last_entry_id`].
    ///
    /// Explorer uses this value as the hexadecimal CFB stream name for the
    /// entry Shell Link payload.
    #[must_use]
    pub fn last_entry_number(&self) -> u32 {
        self.last_entry_number
    }

    /// Raw 64-bit field stored at header offset `0x18`.
    ///
    /// Its exact meaning is not confirmed. Observed v4 files advanced it by
    /// two for one add operation and left it unchanged for a Shell/COM logical
    /// remove operation. A Windows 11 v6 revisit advanced it by one.
    #[must_use]
    pub fn add_delete_action_count(&self) -> u64 {
        self.add_delete_action_count
    }

    /// Parsed DestList entries, including hidden or dangling entries that
    /// Explorer may omit from a query.
    ///
    /// This returns the entries of this already-parsed DestList. To query a
    /// Quick Access category's backing file, use
    /// [`crate::destlist::DestListManager::entries`].
    #[must_use]
    pub fn entries(&self) -> &[DestListEntry] {
        &self.entries
    }

    /// Non-fatal parse diagnostics.
    #[must_use]
    pub fn diagnostics(&self) -> &[Diagnostic] {
        &self.diagnostics
    }
}

/// A single DestList entry.
#[derive(Debug, Clone, PartialEq)]
pub struct DestListEntry {
    /// Logical byte offset of this entry inside the DestList stream.
    ///
    /// This is not a physical file offset because the stream may span
    /// non-contiguous CFB sectors.
    pub(crate) entry_offset: usize,
    /// Parsed byte length of this entry.
    pub(crate) entry_len: usize,
    /// Zero-based entry order in the logical DestList stream, normally MRU
    /// order for Explorer's v4 Recent Files and Frequent Folders lists.
    pub(crate) mru_position: usize,
    /// Stored CRC-64 at entry offset `0x00`, exposed as a signed value for
    /// compatibility with earlier releases.
    ///
    /// Windows 10 v4 and Windows 11 build 26100.6584 v6 use the same checksum
    /// over the first `0x70` entry bytes, treating the checksum field itself as
    /// zero. One invalid entry invalidates the complete observed v4 query result.
    pub(crate) checksum: i64,
    /// Whether the stored CRC-64 matches the first 0x70 entry bytes.
    pub(crate) checksum_valid: bool,
    /// Full 64-bit Explorer entry id at entry offset `0x58`.
    ///
    /// Observed Windows 10 v4 queries use its low 32 bits for the numeric
    /// stream name; the role of its high 32 bits remains unconfirmed.
    pub(crate) entry_id: u64,
    /// Hostname recorded in the DestList entry.
    pub(crate) hostname: String,
    /// Volume Droid GUID.
    pub(crate) volume_droid: String,
    /// File Droid GUID.
    pub(crate) file_droid: String,
    /// Volume birth Droid GUID.
    pub(crate) volume_birth_droid: String,
    /// File birth Droid GUID.
    pub(crate) file_birth_droid: String,
    /// MAC address embedded in the file Droid GUID.
    pub(crate) file_droid_mac: String,
    /// Lower 32 bits of the entry id formatted as the expected hexadecimal CFB
    /// stream name for its Shell Link payload.
    ///
    /// The embedded payload can differ from the standalone `.lnk` in the
    /// user's Recent directory while still identifying the same target. The
    /// CFB stream may be missing; observed Windows 10 v4 Recent Files queries
    /// skipped a visible candidate with a missing stream without repairing or
    /// rebuilding the DestList.
    pub(crate) stream_name: String,
    /// Raw path as stored; may be `"knownfolder:{GUID}"`.
    pub(crate) raw_path: String,
    /// Resolved path, falling back to the raw path when the Shell Link stream
    /// is missing, unreadable, or does not provide a usable path.
    pub(crate) path: String,
    /// `-1` if not pinned.
    pub(crate) pin_status: i32,
    /// Pin order when the entry is pinned, if known.
    pub(crate) pin_order: Option<i32>,
    /// Raw rank at entry offset `0x70`.
    ///
    /// It is commonly `-1` in the Recent Files list and is actively updated
    /// as a sort rank in the Frequent Folders list.
    pub(crate) rank: i32,
    /// Access count reported by the DestList entry.
    ///
    /// In observed Windows 10 v4 Recent Files, a value of `0` does not hide an
    /// otherwise valid entry. Frequent Folders applies an access-count
    /// threshold to unpinned entries.
    pub(crate) count: u32,
    /// Explorer score value reported by the DestList entry. Frequent Folders
    /// may recompute this value for every entry after one folder is accessed.
    /// A negative score invalidates the complete observed Windows 10 v4 query
    /// result; non-negative values do not independently control visibility.
    pub(crate) score: f32,
    /// Last interaction timestamp as a raw Windows FILETIME value.
    pub(crate) last_access_filetime: Option<u64>,
    /// Serialized property-store size when present.
    pub(crate) sps_size: Option<u32>,
    /// Field at entry offset `0x78` for v4/v6.
    ///
    /// In observed Windows 10 v4, a nonzero low byte hides Recent Files and
    /// unpinned Frequent Folders candidates. Windows 11 25H2
    /// `GetItemsMatchingLinks` confirms the same byte-wise test. Pinned
    /// Frequent entries bypass this field check in both build 17763.1 and
    /// build 19045.6466. Its meaning in other DestList versions remains
    /// unconfirmed.
    pub(crate) hide: Option<u32>,
    /// Reserved field at entry offset `0x7c` for v4/v6.
    pub(crate) reserved_7c: Option<u32>,
    /// Path candidates observed while resolving this entry.
    pub(crate) path_sources: Vec<PathSource>,
    /// Non-fatal entry-specific parse diagnostics.
    pub(crate) warnings: Vec<Diagnostic>,
}

impl DestListEntry {
    /// Logical byte offset of this entry inside the DestList stream.
    ///
    /// This is not a physical file offset because the stream may span
    /// non-contiguous CFB sectors.
    #[must_use]
    pub fn entry_offset(&self) -> usize {
        self.entry_offset
    }

    /// Parsed byte length of this entry.
    #[must_use]
    pub fn entry_len(&self) -> usize {
        self.entry_len
    }

    /// Zero-based entry order in the logical DestList stream, normally MRU
    /// order for Explorer's v4 Recent Files and Frequent Folders lists.
    #[must_use]
    pub fn mru_position(&self) -> usize {
        self.mru_position
    }

    /// Stored CRC-64 at entry offset `0x00`, exposed as a signed value for
    /// compatibility with earlier releases.
    #[must_use]
    pub fn checksum(&self) -> i64 {
        self.checksum
    }

    /// Whether the stored entry checksum matches Explorer's v4/v6 CRC-64 algorithm.
    #[must_use]
    pub fn checksum_valid(&self) -> bool {
        self.checksum_valid
    }

    /// Full 64-bit Explorer entry id at entry offset `0x58`.
    ///
    /// Observed Windows 10 v4 queries use its low 32 bits for the numeric
    /// stream name; the role of its high 32 bits remains unconfirmed.
    #[must_use]
    pub fn entry_id(&self) -> u64 {
        self.entry_id
    }

    /// Hostname recorded in the DestList entry.
    #[must_use]
    pub fn hostname(&self) -> &str {
        &self.hostname
    }

    /// Volume Droid GUID.
    #[must_use]
    pub fn volume_droid(&self) -> &str {
        &self.volume_droid
    }

    /// File Droid GUID.
    #[must_use]
    pub fn file_droid(&self) -> &str {
        &self.file_droid
    }

    /// Volume birth Droid GUID.
    #[must_use]
    pub fn volume_birth_droid(&self) -> &str {
        &self.volume_birth_droid
    }

    /// File birth Droid GUID.
    #[must_use]
    pub fn file_birth_droid(&self) -> &str {
        &self.file_birth_droid
    }

    /// MAC address embedded in the file Droid GUID.
    #[must_use]
    pub fn file_droid_mac(&self) -> &str {
        &self.file_droid_mac
    }

    /// Lower 32 bits of the entry id formatted as the expected hexadecimal CFB
    /// stream name for its Shell Link payload.
    ///
    /// The embedded payload can differ from the standalone `.lnk` in the
    /// user's Recent directory while still identifying the same target. The
    /// CFB stream may be missing; observed Windows 10 v4 Recent Files queries
    /// skipped a visible candidate with a missing stream without repairing or
    /// rebuilding the DestList.
    #[must_use]
    pub fn stream_name(&self) -> &str {
        &self.stream_name
    }

    /// Raw path as stored; may be `"knownfolder:{GUID}"`.
    #[must_use]
    pub fn raw_path(&self) -> &str {
        &self.raw_path
    }

    /// Resolved path, falling back to the raw path when the Shell Link stream
    /// is missing, unreadable, or does not provide a usable path.
    #[must_use]
    pub fn path(&self) -> &str {
        &self.path
    }

    /// Pin status; `-1` means not pinned.
    #[must_use]
    pub fn pin_status(&self) -> i32 {
        self.pin_status
    }

    /// Pin order when the entry is pinned, if known.
    #[must_use]
    pub fn pin_order(&self) -> Option<i32> {
        self.pin_order
    }

    /// Whether this entry is pinned.
    #[must_use]
    pub fn is_pinned(&self) -> bool {
        self.pin_order.is_some()
    }

    /// Raw rank at entry offset `0x70`.
    ///
    /// It is commonly `-1` in the Recent Files list and is actively updated
    /// as a sort rank in the Frequent Folders list.
    #[must_use]
    pub fn rank(&self) -> i32 {
        self.rank
    }

    /// Access count reported by the DestList entry.
    ///
    /// In observed Windows 10 v4 Recent Files, `0` does not hide an entry by
    /// itself. It is a candidate-ranking input, not a Recent Files visibility
    /// gate; a missing stream, path deduplication, or a caller limit can still
    /// prevent Explorer from returning the entry. Frequent Folders is
    /// different: an unpinned entry needs at least
    /// [`FREQUENT_FOLDERS_MIN_ACCESS_COUNT`] and a nonzero score.
    #[must_use]
    pub fn count(&self) -> u32 {
        self.count
    }

    /// Explorer score value reported by the DestList entry.
    ///
    /// Frequent Folders may recompute this value for every entry after one
    /// folder is accessed. A negative score, negative infinity, or `NaN`
    /// invalidates the whole table in observed v4 queries, while `+Infinity` is
    /// accepted. For Recent Files a nonnegative score is not an independent
    /// visibility indicator; for unpinned Frequent Folders, `0.0` is filtered.
    #[must_use]
    pub fn score(&self) -> f32 {
        self.score
    }

    /// Last interaction timestamp as a raw Windows FILETIME value.
    #[must_use]
    pub fn last_access_filetime(&self) -> Option<u64> {
        self.last_access_filetime
    }

    /// Serialized property-store size when present.
    #[must_use]
    pub fn sps_size(&self) -> Option<u32> {
        self.sps_size
    }

    /// Field at entry offset `0x78` for v4/v6.
    ///
    /// Windows 10 v4 experiments independently varied this field and confirmed
    /// that `0` leaves an ordinary Recent or unpinned Frequent candidate
    /// enabled, while a nonzero low byte marks that candidate hidden. A pinned
    /// Frequent entry can remain visible despite a nonzero value, so this is
    /// not a complete UI visibility field. Its meaning in other DestList
    /// versions is unconfirmed.
    #[must_use]
    pub fn hide(&self) -> Option<u32> {
        self.hide
    }

    /// Returns the observed Windows 10 v4 ordinary-candidate hidden state.
    ///
    /// `Some(true)` means the low byte of `hide` is nonzero and filters an
    /// ordinary Recent or unpinned Frequent candidate. `Some(false)` means
    /// this field does not filter that candidate. This is not a complete UI
    /// visibility result: pinned Frequent entries bypass this field, while invalid
    /// checksums or scores, missing or invalid Shell Link streams, hidden file
    /// attributes, deduplication, result windows, and Frequent slot rules can
    /// independently affect the final result.
    #[must_use]
    pub fn ordinary_candidate_hidden(&self) -> Option<bool> {
        self.hide.map(|value| value & 0xff != 0)
    }

    /// Reserved field at entry offset `0x7c` for v4/v6.
    #[must_use]
    pub fn reserved_7c(&self) -> Option<u32> {
        self.reserved_7c
    }

    /// Path candidates observed while resolving this entry.
    #[must_use]
    pub fn path_sources(&self) -> &[PathSource] {
        &self.path_sources
    }

    /// Non-fatal entry-specific parse diagnostics.
    #[must_use]
    pub fn warnings(&self) -> &[Diagnostic] {
        &self.warnings
    }
}

/// Returns entries that are likely visible in Explorer Quick Access.
///
/// This compatibility helper infers the v4 list kind from entry metadata.
/// Prefer [`quick_access_entries_for_kind`] or
/// [`AutomaticDestinations::quick_access_entries`] when the AppID is known.
/// The `normal_slot_count` controls how many non-pinned normal entries are
/// considered; 4 is the observed Windows 10 1809 heuristic.
///
/// These are metadata-level candidates. The function does not verify that an
/// entry's expected Shell Link stream exists or can be loaded, and it does not
/// apply a caller-specific result limit. Explorer may therefore return fewer
/// entries than this function.
#[must_use]
#[cfg(test)]
fn quick_access_entries(dest_list: &DestList, normal_slot_count: i32) -> Vec<DestListEntry> {
    quick_access_entries_for_kind(dest_list, DestListKind::Unknown, normal_slot_count)
}

/// Returns metadata-level visibility candidates for an explicit list kind.
///
/// DestList v4/v6 Recent Files and Frequent Folders use different visibility
/// rules despite sharing the same persisted entry layout. Supplying the kind
/// avoids relying on pinned entries as an unreliable discriminator. This is
/// especially important for v6 Recent Files, whose normal entries use rank
/// `-1` and must not be evaluated as Frequent Folders candidates.
#[must_use]
fn quick_access_entries_for_kind(
    dest_list: &DestList,
    kind: DestListKind,
    normal_slot_count: i32,
) -> Vec<DestListEntry> {
    let mut rules = DestListRuleSet::for_kind(kind);
    rules.frequent_normal_slots = normal_slot_count;
    apply_rule_set(dest_list, kind, &rules)
}

/// Returns metadata-level visibility candidates using the observed four normal slots.
///
/// See [`quick_access_entries`] for limitations around missing Shell Link
/// streams and caller-specific result limits.
#[must_use]
#[cfg(test)]
fn visible_entries(dest_list: &DestList) -> Vec<DestListEntry> {
    quick_access_entries(dest_list, DEFAULT_FREQUENT_FOLDERS_NORMAL_SLOTS)
}

/// Returns metadata-level visibility candidates for an explicit list kind
/// using Explorer's default four unpinned Frequent Folders slots.
#[must_use]
#[cfg(test)]
fn visible_entries_for_kind(dest_list: &DestList, kind: DestListKind) -> Vec<DestListEntry> {
    quick_access_entries_for_kind(dest_list, kind, DEFAULT_FREQUENT_FOLDERS_NORMAL_SLOTS)
}

pub(crate) fn frequent_folder_pin_status(path: &str) -> WincentResult<FrequentFolderPinStatus> {
    frequent_folder_pin_status_from_file(frequent_folders_dest_path()?, path)
}

fn frequent_folder_pin_status_from_file(
    backing_path: impl AsRef<Path>,
    path: &str,
) -> WincentResult<FrequentFolderPinStatus> {
    let Some(parsed) = parse_file_if_exists(backing_path)? else {
        return Ok(FrequentFolderPinStatus::NotFound);
    };
    Ok(frequent_folder_pin_status_from_entries(
        path,
        parsed.dest_list().entries(),
    ))
}

/// Classifies `path` against parsed Frequent Folders entries without I/O.
pub(crate) fn frequent_folder_pin_status_from_entries(
    path: &str,
    entries: &[DestListEntry],
) -> FrequentFolderPinStatus {
    let mut matched = false;
    let mut path_comparisons = PathComparisonCache::default();

    for entry in entries
        .iter()
        .filter(|entry| path_comparisons.paths_equal(entry.path(), path))
    {
        matched = true;
        if entry.is_pinned() {
            return FrequentFolderPinStatus::Pinned;
        }
    }

    if matched {
        FrequentFolderPinStatus::Unpinned
    } else {
        FrequentFolderPinStatus::NotFound
    }
}

/// Evaluates v6 Frequent Folders pinned and ranked normal candidates.
fn frequent_folder_entries_v6(
    entries: &[DestListEntry],
    rules: &DestListRuleSet,
) -> Vec<DestListEntry> {
    let mut pinned: Vec<_> = entries
        .iter()
        .filter(|entry| entry.pin_order.is_some())
        .cloned()
        .collect();
    pinned.sort_by_key(|entry| entry.pin_order.unwrap_or(i32::MAX));

    let mut used_paths: HashSet<String> = pinned
        .iter()
        .map(|entry| normalize_path_for_ui_dedupe(&entry.path))
        .collect();

    let mut normal: Vec<_> = entries
        .iter()
        .filter(|entry| {
            entry.pin_order.is_none()
                && entry_passes_reserved_78_filter(entry, rules)
                && entry.count >= rules.frequent_min_access_count
                && entry.rank >= 0
                && entry.rank < rules.frequent_normal_slots
        })
        .cloned()
        .collect();
    // Windows 11 v6 uses ascending rank order for unpinned normal entries.
    // Direct-write experiments on build 26100.6584 showed the newest native-like
    // entry at rank 0 and first in both the raw list and Quick Access.
    if rules.frequent_sort_by_rank {
        normal.sort_by_key(|entry| entry.rank);
    }
    if rules.dedupe_windows_paths {
        normal.retain(|entry| used_paths.insert(normalize_path_for_ui_dedupe(&entry.path)));
    }
    let normal_slot_limit = usize::try_from(rules.frequent_normal_slots).unwrap_or_default();
    let normal = select_frequent_normal_candidates(normal, rules, normal_slot_limit);

    pinned.extend(normal);
    pinned
}

/// Applies the observed positive-score-first slot allocation for unpinned
/// Frequent Folders candidates while preserving their incoming order.
fn select_frequent_normal_candidates(
    candidates: Vec<DestListEntry>,
    rules: &DestListRuleSet,
    slot_limit: usize,
) -> Vec<DestListEntry> {
    if !rules.frequent_prefer_nonzero_score {
        return candidates.into_iter().take(slot_limit).collect();
    }
    let positive_count = candidates.iter().filter(|entry| entry.score != 0.0).count();
    let zero_slots = slot_limit.saturating_sub(positive_count.min(slot_limit));
    let mut positive_taken = 0_usize;
    let mut zero_taken = 0_usize;
    let mut selected = Vec::with_capacity(slot_limit.min(candidates.len()));
    for entry in candidates {
        if selected.len() >= slot_limit {
            break;
        }
        if entry.score != 0.0 {
            if positive_taken < slot_limit {
                positive_taken += 1;
                selected.push(entry);
            }
        } else if zero_taken < zero_slots {
            zero_taken += 1;
            selected.push(entry);
        }
    }
    selected
}

/// Applies whole-table checks and kind/version-specific ordering rules.
fn apply_rule_set(
    dest_list: &DestList,
    kind: DestListKind,
    rules: &DestListRuleSet,
) -> Vec<DestListEntry> {
    if dest_list.version < 4 {
        return dest_list.entries.clone();
    }
    if rules.require_all_checksums_valid
        && dest_list.entries.iter().any(|entry| !entry.checksum_valid)
    {
        return Vec::new();
    }
    if rules.require_non_negative_scores
        && dest_list
            .entries
            .iter()
            .any(|entry| matches!(entry.score.partial_cmp(&0.0), None | Some(Ordering::Less),))
    {
        return Vec::new();
    }

    let entries = &dest_list.entries;
    if dest_list.version == 6 {
        return match kind {
            DestListKind::RecentFiles => recent_file_entries(entries, rules),
            DestListKind::FrequentFolders => frequent_folder_entries_v6(entries, rules),
            DestListKind::Unknown => {
                if entries.iter().any(|entry| entry.pin_order.is_some()) {
                    frequent_folder_entries_v6(entries, rules)
                } else {
                    recent_file_entries(entries, rules)
                }
            }
        };
    }

    match kind {
        DestListKind::RecentFiles => recent_file_entries(entries, rules),
        DestListKind::FrequentFolders => frequent_folder_entries_v4(entries, rules),
        DestListKind::Unknown => {
            if entries.iter().any(|entry| entry.pin_order.is_some()) {
                frequent_folder_entries_v4(entries, rules)
            } else {
                recent_file_entries(entries, rules)
            }
        }
    }
}

/// Evaluates v4 Frequent Folders pinned and ranked normal candidates.
fn frequent_folder_entries_v4(
    entries: &[DestListEntry],
    rules: &DestListRuleSet,
) -> Vec<DestListEntry> {
    let mut pinned: Vec<_> = entries
        .iter()
        .filter(|entry| entry.pin_order.is_some())
        .cloned()
        .collect();
    pinned.sort_by_key(|entry| entry.pin_order.unwrap_or(i32::MAX));

    let mut used_paths: HashSet<String> = pinned
        .iter()
        .map(|entry| normalize_path_for_ui_dedupe(&entry.path))
        .collect();

    let mut frequent_candidates: Vec<_> = entries
        .iter()
        .filter(|entry| {
            entry.pin_order.is_none()
                && entry_passes_reserved_78_filter(entry, rules)
                && entry.count >= rules.frequent_min_access_count
                // Fresh v4 profiles can keep unpinned system folders at rank -1
                // while Explorer still returns them (observed on Windows 10 1809).
                && entry.rank >= -1
        })
        .cloned()
        .collect();
    if rules.frequent_sort_by_rank {
        frequent_candidates.sort_by(|left, right| {
            frequent_v4_rank_key(left.rank)
                .cmp(&frequent_v4_rank_key(right.rank))
                .then_with(|| right.last_access_filetime.cmp(&left.last_access_filetime))
                .then_with(|| {
                    if left.rank < 0 && right.rank < 0 {
                        (left.entry_id as u32).cmp(&(right.entry_id as u32))
                    } else {
                        (right.entry_id as u32).cmp(&(left.entry_id as u32))
                    }
                })
        });
    }
    if rules.dedupe_windows_paths {
        frequent_candidates
            .retain(|entry| used_paths.insert(normalize_path_for_ui_dedupe(&entry.path)));
    }
    let normal_slot_limit = usize::try_from(rules.frequent_normal_slots).unwrap_or_default();
    let frequent_candidates =
        select_frequent_normal_candidates(frequent_candidates, rules, normal_slot_limit);

    pinned.extend(frequent_candidates);
    pinned
}

/// Sorts legacy v4 rank `-1` entries after nonnegative ranks.
fn frequent_v4_rank_key(rank: i32) -> i32 {
    if rank < 0 { i32::MAX } else { rank }
}

/// Evaluates Recent Files visibility, deduplication, and Jump List retention.
fn recent_file_entries(entries: &[DestListEntry], rules: &DestListRuleSet) -> Vec<DestListEntry> {
    let mut visible = Vec::new();
    let mut used_paths = HashSet::new();
    let mut jump_list_backing_files = Vec::new();

    for entry in entries {
        if !entry_passes_reserved_78_filter(entry, rules) {
            continue;
        }

        if rules.keep_jump_list_backing_file && is_automatic_destinations_path(&entry.path) {
            jump_list_backing_files.push(entry.clone());
            continue;
        }

        if !rules.dedupe_windows_paths
            || used_paths.insert(normalize_path_for_ui_dedupe(&entry.path))
        {
            visible.push(entry.clone());
        }
    }

    if let Some(best_backing_file) = jump_list_backing_files.into_iter().max_by(|left, right| {
        left.count
            .cmp(&right.count)
            .then_with(|| left.last_access_filetime.cmp(&right.last_access_filetime))
            .then_with(|| (left.entry_id as u32).cmp(&(right.entry_id as u32)))
    }) {
        if used_paths.insert(normalize_path_for_ui_dedupe(&best_backing_file.path)) {
            visible.push(best_backing_file);
        }
    }

    visible
}

/// Applies the optional `reserved_78` hidden-candidate filter.
fn entry_passes_reserved_78_filter(entry: &DestListEntry, rules: &DestListRuleSet) -> bool {
    !rules.hide_entries_with_reserved_78 || entry.hide.unwrap_or(0) & 0xff == 0
}

/// Checks for a `.automaticDestinations-ms` file name suffix.
fn is_automatic_destinations_path(path: &str) -> bool {
    path.to_ascii_lowercase()
        .ends_with(".automaticdestinations-ms")
}

/// Returns the path to the Explorer recent-files `.automaticDestinations-ms` file.
///
/// # Errors
///
/// Returns an error if the current user's Windows Recent folder cannot be
/// resolved.
pub(crate) fn recent_files_dest_path() -> WincentResult<PathBuf> {
    Ok(PathBuf::from(get_windows_recent_folder()?)
        .join(AUTOMATIC_DESTINATIONS_DIR)
        .join(RECENT_FILES_APPID))
}

/// Returns the path to the Explorer frequent-folders `.automaticDestinations-ms` file.
///
/// # Errors
///
/// Returns an error if the current user's Windows Recent folder cannot be
/// resolved.
pub(crate) fn frequent_folders_dest_path() -> WincentResult<PathBuf> {
    Ok(PathBuf::from(get_windows_recent_folder()?)
        .join(AUTOMATIC_DESTINATIONS_DIR)
        .join(FREQUENT_FOLDERS_APPID))
}

/// Parses an `.automaticDestinations-ms` file from disk.
///
/// # Errors
///
/// Returns [`WincentError::Io`] if the file cannot be read,
/// [`WincentError::DestListParse`] if the Compound File Binary container or
/// DestList stream is malformed, or
/// [`WincentError::DestListUnsupportedVersion`] if Explorer uses a DestList
/// format version this crate does not yet support.
pub(crate) fn parse_file(path: impl AsRef<Path>) -> WincentResult<AutomaticDestinations> {
    let path = path.as_ref();
    let data = fs::read(path).map_err(WincentError::Io)?;
    parse_bytes_with_kind(data, dest_list_kind_from_path(path))
}

/// Parses an `.automaticDestinations-ms` file when it exists.
///
/// A missing backing file represents an uninitialized or empty persisted list.
/// Other I/O and parsing failures are propagated unchanged.
pub(crate) fn parse_file_if_exists(
    path: impl AsRef<Path>,
) -> WincentResult<Option<AutomaticDestinations>> {
    match parse_file(path) {
        Ok(parsed) => Ok(Some(parsed)),
        Err(WincentError::Io(error)) if error.kind() == std::io::ErrorKind::NotFound => Ok(None),
        Err(error) => Err(error),
    }
}

/// Parses an `.automaticDestinations-ms` file from an in-memory buffer.
///
/// # Errors
///
/// Returns [`WincentError::DestListParse`] if the bytes are not a supported CFB
/// container with a readable DestList stream, or
/// [`WincentError::DestListUnsupportedVersion`] if the DestList version is not
/// supported.
#[cfg(test)]
fn parse_bytes(data: Vec<u8>) -> WincentResult<AutomaticDestinations> {
    parse_bytes_with_kind(data, DestListKind::Unknown)
}

/// Parses an in-memory Automatic Destinations file with an explicit logical
/// list kind.
///
/// # Errors
///
/// Returns [`WincentError::DestListParse`] if the bytes are not a supported CFB
/// container with a readable DestList stream, or
/// [`WincentError::DestListUnsupportedVersion`] if the DestList version is not
/// supported.
pub(crate) fn parse_bytes_with_kind(
    data: Vec<u8>,
    kind: DestListKind,
) -> WincentResult<AutomaticDestinations> {
    let cfb = CompoundFile::parse(data).map_err(WincentError::DestListParse)?;
    let dest_list = parse_dest_list(&cfb)?;
    let cfb_info = CfbInfo {
        major_version: cfb.major_version,
        sector_size: cfb.sector_size,
        mini_sector_size: cfb.mini_sector_size,
        mini_cutoff_size: cfb.mini_cutoff_size,
        directory_entries: cfb
            .directory
            .iter()
            .map(|entry| CfbDirectoryEntry {
                name: entry.name.clone(),
                path: entry.path.clone(),
                object_type: entry.object_type,
                start_sector: entry.start_sector,
                stream_size: entry.stream_size,
            })
            .collect(),
        streams: cfb
            .streams
            .iter()
            .map(|stream| CfbStream {
                name: stream.name.clone(),
                path: stream.path.clone(),
                data: stream.data.clone(),
            })
            .collect(),
    };
    Ok(AutomaticDestinations {
        kind,
        cfb_info,
        dest_list,
    })
}

fn dest_list_kind_from_path(path: &Path) -> DestListKind {
    let Some(file_name) = path.file_name().and_then(|value| value.to_str()) else {
        return DestListKind::Unknown;
    };

    if file_name.eq_ignore_ascii_case(RECENT_FILES_APPID) {
        DestListKind::RecentFiles
    } else if file_name.eq_ignore_ascii_case(FREQUENT_FOLDERS_APPID) {
        DestListKind::FrequentFolders
    } else {
        DestListKind::Unknown
    }
}

/// Decodes the `DestList` header and entry table from a parsed CFB container.
fn parse_dest_list(cfb: &CompoundFile) -> WincentResult<DestList> {
    let dest_list = match cfb.stream("DestList") {
        Some(stream) => stream,
        None if cfb.streams.is_empty() => &[],
        None => {
            return Err(WincentError::DestListParse(
                "DestList stream not found".to_string(),
            ));
        }
    };

    if dest_list.is_empty() {
        return Ok(DestList {
            version: 0,
            declared_entry_count: 0,
            pinned_entry_count: 0,
            header_counter_raw: 0,
            header_counter_f32: 0.0,
            last_entry_id: 0,
            last_entry_number: 0,
            add_delete_action_count: 0,
            entries: Vec::new(),
            diagnostics: vec![Diagnostic::info(
                "destlist",
                "DestList stream is absent or empty and has not been initialized",
            )],
        });
    }

    if dest_list.len() < DEST_LIST_HEADER_LEN {
        return Err(WincentError::DestListParse(format!(
            "DestList stream is too small: {} bytes",
            dest_list.len()
        )));
    }

    let version =
        read_u32(dest_list, HEADER_VERSION_OFFSET).map_err(WincentError::DestListParse)?;
    if !matches!(version, 4 | 6) {
        return Err(WincentError::DestListUnsupportedVersion(version));
    }

    let entry_count = read_u32(dest_list, HEADER_ENTRY_COUNT_OFFSET)
        .map_err(WincentError::DestListParse)? as usize;
    if entry_count > MAX_DEST_LIST_ENTRY_COUNT {
        return Err(WincentError::DestListParse(format!(
            "DestList header entry count {entry_count} exceeds the Explorer limit of {MAX_DEST_LIST_ENTRY_COUNT}"
        )));
    }
    let pinned_entry_count =
        read_u32(dest_list, HEADER_PINNED_COUNT_OFFSET).map_err(WincentError::DestListParse)?;
    let header_counter_raw =
        read_u32(dest_list, HEADER_COUNTER_OFFSET).map_err(WincentError::DestListParse)?;
    let header_counter_f32 = f32::from_bits(header_counter_raw);
    let last_entry_id =
        read_u64(dest_list, HEADER_LAST_ENTRY_ID_OFFSET).map_err(WincentError::DestListParse)?;
    let last_entry_number = last_entry_id as u32;
    let add_delete_action_count =
        read_u64(dest_list, HEADER_ACTION_COUNT_OFFSET).map_err(WincentError::DestListParse)?;
    let mut offset = DEST_LIST_HEADER_LEN;
    let mut entries = Vec::new();
    let mut diagnostics = Vec::new();

    for i in 0..entry_count {
        let Some(entry) = parse_dest_list_entry(cfb, dest_list, version, i, offset)
            .map_err(WincentError::DestListParse)?
        else {
            if i == 0 {
                return Err(WincentError::DestListParse(format!(
                    "DestList truncated before first entry (declared {entry_count})"
                )));
            }
            diagnostics.push(Diagnostic::warning(
                "destlist.entry",
                format!(
                    "stopped parsing at entry {i}, offset 0x{offset:x}; declared {entry_count}, parsed {}",
                    entries.len()
                ),
            ));
            break;
        };

        offset = offset.checked_add(entry.entry_len).ok_or_else(|| {
            WincentError::DestListParse("DestList entry offset overflow".to_string())
        })?;
        entries.push(entry);
    }

    if offset < dest_list.len() {
        diagnostics.push(Diagnostic::warning(
            "destlist.trailing_bytes",
            format!(
                "{} trailing bytes remain after {} parsed entries",
                dest_list.len() - offset,
                entries.len()
            ),
        ));
    }

    Ok(DestList {
        version,
        declared_entry_count: entry_count,
        pinned_entry_count,
        header_counter_raw,
        header_counter_f32,
        last_entry_id,
        last_entry_number,
        add_delete_action_count,
        entries,
        diagnostics,
    })
}

/// Parses one entry at `offset`, returning `None` when the remaining bytes are
/// truncated at this entry boundary.
fn parse_dest_list_entry(
    cfb: &CompoundFile,
    dest_list: &[u8],
    version: u32,
    mru_position: usize,
    offset: usize,
) -> Result<Option<DestListEntry>, String> {
    match version {
        4 | 6 => parse_dest_list_entry_v4_or_v6(cfb, dest_list, mru_position, offset),
        _ => Err(format!("unsupported DestList version {version}")),
    }
}

/// Parses one shared v4/v6 entry and resolves its path from the numeric stream.
fn parse_dest_list_entry_v4_or_v6(
    cfb: &CompoundFile,
    dest_list: &[u8],
    mru_position: usize,
    offset: usize,
) -> Result<Option<DestListEntry>, String> {
    if offset + 0x82 > dest_list.len() {
        return Ok(None);
    }

    let entry_id = read_u64(dest_list, offset + 0x58)?;
    let score = f32::from_bits(read_u32(dest_list, offset + 0x60)?);
    let last_access_filetime = read_u64(dest_list, offset + 0x64).ok();
    let pin_status = read_i32(dest_list, offset + 0x6c)?;
    let rank = read_i32(dest_list, offset + 0x70)?;
    let count = read_u32(dest_list, offset + 0x74)?;
    let hide = read_u32(dest_list, offset + 0x78)?;
    let reserved_7c = read_u32(dest_list, offset + 0x7c)?;
    let path_chars = read_u16(dest_list, offset + 0x80)? as usize;
    let path_start = offset + 0x82;
    let path_end = path_start
        .checked_add(path_chars.saturating_mul(2))
        .ok_or_else(|| "DestList path size overflow".to_string())?;
    if path_end > dest_list.len() || path_end + 4 > dest_list.len() {
        return Ok(None);
    }

    let sps_size = read_u32(dest_list, path_end)?;
    let entry_end = path_end
        .checked_add(4)
        .and_then(|value| value.checked_add(sps_size as usize))
        .ok_or_else(|| "DestList entry size overflow".to_string())?;
    if entry_end > dest_list.len() {
        return Ok(None);
    }

    Ok(Some(build_dest_list_entry(
        cfb,
        dest_list,
        offset,
        entry_end - offset,
        mru_position,
        entry_id,
        &dest_list[path_start..path_end],
        pin_status,
        rank,
        count,
        score,
        last_access_filetime,
        Some(sps_size),
        Some(hide),
        Some(reserved_7c),
    )))
}

/// Builds a `DestListEntry` from one already-bounded entry byte range.
#[allow(clippy::too_many_arguments)]
fn build_dest_list_entry(
    cfb: &CompoundFile,
    dest_list: &[u8],
    entry_offset: usize,
    entry_len: usize,
    mru_position: usize,
    entry_id: u64,
    raw_path_bytes: &[u8],
    pin_status: i32,
    rank: i32,
    count: u32,
    score: f32,
    last_access_filetime: Option<u64>,
    sps_size: Option<u32>,
    hide: Option<u32>,
    reserved_7c: Option<u32>,
) -> DestListEntry {
    let raw_path = decode_utf16_lossy(raw_path_bytes);
    let stream_name = format!("{:x}", entry_id as u32);
    let mut resolved = resolve_path(cfb, &stream_name, &raw_path);
    let checksum = read_u64(dest_list, entry_offset).unwrap_or_default();
    let checksum_valid = entry_checksum_at(dest_list, entry_offset) == Some(checksum);
    if !checksum_valid {
        resolved.warnings.push(Diagnostic::warning(
            "destlist.checksum",
            "entry CRC-64 does not match the stored checksum",
        ));
    }

    DestListEntry {
        entry_offset,
        entry_len,
        mru_position,
        checksum: checksum as i64,
        checksum_valid,
        entry_id,
        hostname: decode_hostname(&dest_list[entry_offset + 0x48..entry_offset + 0x58]),
        volume_droid: format_guid_from_le_bytes(
            &dest_list[entry_offset + 0x08..entry_offset + 0x18],
        ),
        file_droid: format_guid_from_le_bytes(&dest_list[entry_offset + 0x18..entry_offset + 0x28]),
        volume_birth_droid: format_guid_from_le_bytes(
            &dest_list[entry_offset + 0x28..entry_offset + 0x38],
        ),
        file_birth_droid: format_guid_from_le_bytes(
            &dest_list[entry_offset + 0x38..entry_offset + 0x48],
        ),
        file_droid_mac: mac_from_droid_bytes(&dest_list[entry_offset + 0x18..entry_offset + 0x28]),
        stream_name,
        raw_path,
        path: resolved.best_path,
        pin_status,
        pin_order: (pin_status >= 0).then_some(pin_status),
        rank,
        count,
        score,
        last_access_filetime,
        sps_size,
        hide,
        reserved_7c,
        path_sources: resolved.path_sources,
        warnings: resolved.warnings,
    }
}

/// Computes the CRC-64 of the entry beginning at `offset` in `data`.
fn entry_checksum_at(data: &[u8], offset: usize) -> Option<u64> {
    dest_list_entry_checksum(data.get(offset..)?)
}

/// Computes Explorer's CRC-64 over the first `0x70` entry bytes.
///
/// The first eight bytes (the stored checksum field) are treated as zero.
/// Returns `None` when `entry` is shorter than the CRC span.
pub(super) fn dest_list_entry_checksum(entry: &[u8]) -> Option<u64> {
    const SPAN: usize = 0x70;
    const POLYNOMIAL: u64 = 0x92C6_4265_D321_39A4;

    let prefix = entry.get(..SPAN)?;
    let mut crc = u64::MAX;
    for (index, byte) in prefix.iter().copied().enumerate() {
        crc ^= u64::from(if index < 8 { 0 } else { byte });
        for _ in 0..8 {
            crc = if crc & 1 == 0 {
                crc >> 1
            } else {
                (crc >> 1) ^ POLYNOMIAL
            };
        }
    }
    Some(crc)
}

/// Resolved display path plus the observed candidates and parse warnings.
struct ResolvedPath {
    best_path: String,
    path_sources: Vec<PathSource>,
    warnings: Vec<Diagnostic>,
}

/// Path-related fields extracted from one numeric Shell Link stream.
#[derive(Debug)]
struct ShellLinkSummary {
    local_path: Option<String>,
    network_path: Option<String>,
    relative_path: Option<String>,
    warnings: Vec<Diagnostic>,
}

/// Decoded `LinkInfo` paths and the declared block size.
#[derive(Debug)]
struct LinkInfoSummary {
    size: usize,
    local_path: Option<String>,
    network_path: Option<String>,
}

/// Decoded `CommonNetworkRelativeLink` fields.
#[derive(Debug)]
struct NetworkLinkSummary {
    net_name: Option<String>,
}

/// Resolves an entry display path, preferring valid Shell Link targets.
fn resolve_path(cfb: &CompoundFile, stream_name: &str, raw_path: &str) -> ResolvedPath {
    let mut path_sources = vec![PathSource::new("destlist.raw_path", raw_path)];
    let mut warnings = Vec::new();

    let needs_link_resolution = starts_with_known_folder(raw_path) || raw_path.starts_with("::");
    let linked_lnk = match cfb.stream(stream_name) {
        Some(stream) => parse_shell_link_summary(stream),
        None => {
            if needs_link_resolution {
                warnings.push(Diagnostic::warning(
                    "destlist.link",
                    format!("missing Shell Link stream `{stream_name}`"),
                ));
            }
            None
        }
    };

    let mut best_path = None;
    if let Some(link) = linked_lnk {
        if needs_link_resolution {
            warnings.extend(link.warnings);
        }
        if let Some(path) = link.local_path {
            path_sources.push(PathSource::new("lnk.linkinfo.local", path.clone()));
            best_path = Some(path);
        }
        if let Some(path) = link.network_path {
            path_sources.push(PathSource::new("lnk.linkinfo.network", path.clone()));
            if best_path.is_none() {
                best_path = Some(path);
            }
        }
        if let Some(path) = link.relative_path {
            path_sources.push(PathSource::new(
                "lnk.stringdata.relative_path",
                path.clone(),
            ));
            if best_path.is_none() && needs_link_resolution {
                best_path = Some(path);
            }
        }
    }

    if best_path.is_none() && needs_link_resolution {
        warnings.push(Diagnostic::warning(
            "destlist.path",
            format!("could not resolve Shell Link path for `{raw_path}`"),
        ));
    }

    ResolvedPath {
        best_path: best_path.unwrap_or_else(|| raw_path.to_string()),
        path_sources,
        warnings,
    }
}

/// Returns whether `raw_path` starts with `knownfolder:` ASCII case-insensitively.
pub(crate) fn starts_with_known_folder(raw_path: &str) -> bool {
    raw_path
        .get(..raw_path.len().min("knownfolder:".len()))
        .is_some_and(|prefix| prefix.eq_ignore_ascii_case("knownfolder:"))
}

/// Test helper returning a Shell Link's local or network path.
#[cfg(test)]
fn parse_lnk_local_path(data: &[u8]) -> Option<String> {
    let summary = parse_shell_link_summary(data)?;
    summary.local_path.or(summary.network_path)
}

/// Parses the supported Shell Link sections into path candidates and warnings.
fn parse_shell_link_summary(data: &[u8]) -> Option<ShellLinkSummary> {
    if !looks_like_lnk_stream(data) {
        return None;
    }

    let mut warnings = Vec::new();
    let flags = read_u32(data, SHELL_LINK_HEADER_FLAGS_OFFSET).ok()?;
    let mut offset = SHELL_LINK_HEADER_LEN;

    if flags & LINK_FLAG_HAS_ID_LIST != 0 {
        match read_u16(data, offset) {
            Ok(id_list_size) => {
                let next = offset.checked_add(2)?.checked_add(id_list_size as usize)?;
                if next > data.len() {
                    warnings.push(Diagnostic::warning(
                        "lnk.idlist",
                        "IDList extends past stream end",
                    ));
                } else {
                    offset = next;
                }
            }
            Err(error) => {
                warnings.push(Diagnostic::warning(
                    "lnk.idlist",
                    format!("failed to read IDList size: {error}"),
                ));
            }
        }
    }

    let mut local_path = None;
    let mut network_path = None;
    if flags & LINK_FLAG_HAS_LINK_INFO != 0 && flags & LINK_FLAG_FORCE_NO_LINK_INFO == 0 {
        if offset.checked_add(28).is_some_and(|end| end <= data.len()) {
            if let Some(info) = parse_link_info(data, offset) {
                local_path = info.local_path;
                network_path = info.network_path;
                offset = offset.saturating_add(info.size).min(data.len());
            } else {
                warnings.push(Diagnostic::warning(
                    "lnk.linkinfo",
                    "failed to parse LinkInfo",
                ));
                // The LinkInfo size is unusable, so the following StringData
                // boundary cannot be located reliably.
                offset = data.len();
            }
        } else {
            warnings.push(Diagnostic::warning(
                "lnk.linkinfo",
                "LinkInfo header extends past stream end",
            ));
            offset = data.len();
        }
    }

    let mut relative_path = None;
    if flags & LINK_FLAG_HAS_NAME != 0 {
        let (_, next) = read_lnk_string(data, offset, flags);
        offset = next;
    }
    if flags & LINK_FLAG_HAS_RELATIVE_PATH != 0 {
        let (value, next) = read_lnk_string(data, offset, flags);
        relative_path = value;
        offset = next;
    }
    if flags & LINK_FLAG_HAS_WORKING_DIR != 0 {
        let (_, next) = read_lnk_string(data, offset, flags);
        offset = next;
    }
    if flags & LINK_FLAG_HAS_ARGUMENTS != 0 {
        let (_, next) = read_lnk_string(data, offset, flags);
        offset = next;
    }
    if flags & LINK_FLAG_HAS_ICON_LOCATION != 0 {
        let (_, _next) = read_lnk_string(data, offset, flags);
    }

    Some(ShellLinkSummary {
        local_path,
        network_path,
        relative_path,
        warnings,
    })
}

/// Checks the Shell Link header size and CLSID.
fn looks_like_lnk_stream(data: &[u8]) -> bool {
    data.len() >= SHELL_LINK_HEADER_LEN
        && read_u32(data, 0).ok() == Some(SHELL_LINK_HEADER_LEN as u32)
        && data.get(4..20) == Some(SHELL_LINK_CLSID.as_slice())
}

/// Reads the serialized file attributes from a valid Shell Link header.
fn shell_link_file_attributes(data: &[u8]) -> Option<u32> {
    if !looks_like_lnk_stream(data) {
        return None;
    }
    read_u32(data, SHELL_LINK_FILE_ATTRIBUTES_OFFSET).ok()
}

/// Parses one `LinkInfo` structure beginning at `link_info_start`.
fn parse_link_info(data: &[u8], link_info_start: usize) -> Option<LinkInfoSummary> {
    let link_info_size = read_u32(data, link_info_start).ok()? as usize;
    let link_info_header_size = read_u32(data, link_info_start + 4).ok()? as usize;
    let link_info_end = link_info_start.checked_add(link_info_size)?;
    if link_info_size < 28
        || link_info_header_size < 28
        || link_info_header_size > link_info_size
        || link_info_end > data.len()
    {
        return None;
    }

    let link_info_flags = read_u32(data, link_info_start + 8).ok()?;
    let local_base_offset = read_u32(data, link_info_start + 16).ok()? as usize;
    let network_offset = read_u32(data, link_info_start + 20).ok()? as usize;
    let common_suffix_offset = read_u32(data, link_info_start + 24).ok()? as usize;
    let local_base_unicode_offset = if link_info_header_size >= 0x24 {
        read_u32(data, link_info_start + 28).ok()? as usize
    } else {
        0
    };
    let common_suffix_unicode_offset = if link_info_header_size >= 0x24 {
        read_u32(data, link_info_start + 32).ok()? as usize
    } else {
        0
    };

    let base = if link_info_flags & LINK_INFO_VOLUME_ID_AND_LOCAL_BASE_PATH != 0 {
        read_utf16_z_string_in_link_info(
            data,
            link_info_start,
            link_info_size,
            local_base_unicode_offset,
        )
        .or_else(|| {
            read_c_string_in_link_info(data, link_info_start, link_info_size, local_base_offset)
        })
    } else {
        None
    };
    let suffix = read_utf16_z_string_in_link_info(
        data,
        link_info_start,
        link_info_size,
        common_suffix_unicode_offset,
    )
    .or_else(|| {
        read_c_string_in_link_info(data, link_info_start, link_info_size, common_suffix_offset)
    });
    let network = if link_info_flags & LINK_INFO_COMMON_NETWORK_RELATIVE_LINK_AND_PATH_SUFFIX != 0 {
        parse_common_network_relative_link(data, link_info_start, link_info_size, network_offset)
    } else {
        None
    };
    let network_base = network.and_then(|network| network.net_name);

    let local_path = match (&base, &suffix) {
        (Some(base), Some(suffix)) if !base.is_empty() && !suffix.is_empty() => {
            Some(join_windows_path(base, suffix))
        }
        (Some(base), _) if looks_like_windows_path(base) => Some(base.clone()),
        (_, Some(suffix)) if looks_like_windows_path(suffix) => Some(suffix.clone()),
        _ => None,
    };
    let network_path = match (&network_base, &suffix) {
        (Some(base), Some(suffix)) if !base.is_empty() && !suffix.is_empty() => {
            Some(join_windows_path(base, suffix))
        }
        (Some(base), _) if looks_like_unc_path(base) => Some(base.clone()),
        _ => None,
    };

    Some(LinkInfoSummary {
        size: link_info_size,
        local_path,
        network_path,
    })
}

/// Parses one `CommonNetworkRelativeLink` block within `LinkInfo`.
fn parse_common_network_relative_link(
    data: &[u8],
    link_info_start: usize,
    link_info_size: usize,
    relative_offset: usize,
) -> Option<NetworkLinkSummary> {
    let minimum_size = relative_offset.checked_add(20)?;
    if relative_offset == 0 || minimum_size > link_info_size {
        return None;
    }
    let start = link_info_start.checked_add(relative_offset)?;
    let size = read_u32(data, start).ok()? as usize;
    if size < 20 || relative_offset.checked_add(size)? > link_info_size {
        return None;
    }

    let net_name_offset = read_u32(data, start + 8).ok()? as usize;
    let net_name_unicode_offset = if net_name_offset > 0x14 && size >= 24 {
        read_u32(data, start + 20).unwrap_or_default() as usize
    } else {
        0
    };
    let net_name = read_utf16_z_string_in_link_info(data, start, size, net_name_unicode_offset)
        .or_else(|| read_c_string_in_link_info(data, start, size, net_name_offset));

    Some(NetworkLinkSummary { net_name })
}

/// Reads a NUL-terminated ANSI string bounded by one `LinkInfo` block.
fn read_c_string_in_link_info(
    data: &[u8],
    link_info_start: usize,
    link_info_size: usize,
    relative_offset: usize,
) -> Option<String> {
    if relative_offset == 0 || relative_offset >= link_info_size {
        return None;
    }
    let absolute_offset = link_info_start.checked_add(relative_offset)?;
    let link_info_end = link_info_start.checked_add(link_info_size)?;
    read_c_string(data.get(..link_info_end)?, absolute_offset)
}

/// Reads a NUL-terminated UTF-16 string bounded by one `LinkInfo` block.
fn read_utf16_z_string_in_link_info(
    data: &[u8],
    link_info_start: usize,
    link_info_size: usize,
    relative_offset: usize,
) -> Option<String> {
    if relative_offset == 0 || relative_offset >= link_info_size {
        return None;
    }
    let absolute_offset = link_info_start.checked_add(relative_offset)?;
    let link_info_end = link_info_start.checked_add(link_info_size)?;
    read_utf16_z_string(data.get(..link_info_end)?, absolute_offset)
}

/// Joins a LinkInfo base path and suffix, keeping absolute suffixes intact.
fn join_windows_path(base: &str, suffix: &str) -> String {
    if looks_like_windows_path(suffix) || looks_like_unc_path(suffix) {
        return suffix.to_string();
    }
    if base.ends_with('\\') || base.ends_with('/') || suffix.is_empty() {
        format!("{base}{suffix}")
    } else {
        format!("{base}\\{suffix}")
    }
}

/// Checks for a drive-letter path such as `C:\...` or `C:/...`.
fn looks_like_windows_path(value: &str) -> bool {
    let bytes = value.as_bytes();
    bytes.len() >= 3 && bytes[1] == b':' && (bytes[2] == b'\\' || bytes[2] == b'/')
}

/// Checks for a UNC path beginning with `\\` or `//`.
fn looks_like_unc_path(value: &str) -> bool {
    value.starts_with("\\\\") || value.starts_with("//")
}

/// Reads a Shell Link `StringData` entry using the header's Unicode flag.
fn read_lnk_string(data: &[u8], offset: usize, flags: u32) -> (Option<String>, usize) {
    let Some(length_end) = offset.checked_add(2) else {
        return (None, offset);
    };
    let Some(length_bytes) = data.get(offset..length_end) else {
        return (None, offset);
    };
    let chars = u16::from_le_bytes(length_bytes.try_into().expect("2-byte chunk")) as usize;
    let string_start = length_end;
    if flags & LINK_FLAG_IS_UNICODE != 0 {
        let Some(string_end) = chars
            .checked_mul(2)
            .and_then(|length| string_start.checked_add(length))
        else {
            return (None, string_start);
        };
        if string_end > data.len() {
            return (None, string_start);
        }
        (
            Some(decode_utf16_lossy(&data[string_start..string_end])),
            string_end,
        )
    } else {
        let Some(string_end) = string_start.checked_add(chars) else {
            return (None, string_start);
        };
        if string_end > data.len() {
            return (None, string_start);
        }
        (
            Some(decode_system_ansi(&data[string_start..string_end])),
            string_end,
        )
    }
}

/// Reads a NUL-terminated ANSI string from `offset`.
fn read_c_string(data: &[u8], offset: usize) -> Option<String> {
    if offset >= data.len() {
        return None;
    }
    let end = data[offset..].iter().position(|byte| *byte == 0)? + offset;
    Some(decode_system_ansi(&data[offset..end]))
}

/// Reads a non-empty NUL-terminated UTF-16LE string from `offset`.
fn read_utf16_z_string(data: &[u8], offset: usize) -> Option<String> {
    if offset + 1 >= data.len() {
        return None;
    }

    let mut end = offset;
    while end + 1 < data.len() {
        if data[end] == 0 && data[end + 1] == 0 {
            break;
        }
        end += 2;
    }

    if end == offset || end + 1 >= data.len() {
        return None;
    }

    Some(decode_utf16_lossy(&data[offset..end]))
}

/// Decodes the 16-byte hostname field using the observed ANSI/UTF-16 heuristics.
fn decode_hostname(bytes: &[u8]) -> String {
    if looks_like_utf16_ascii_hostname(bytes) {
        return decode_utf16_lossy(bytes).trim_end_matches('\0').to_string();
    }
    let single_byte = decode_single_byte_nul_padded(bytes);
    if !single_byte.is_empty() {
        single_byte
    } else {
        decode_utf16_lossy(bytes).trim_end_matches('\0').to_string()
    }
}

/// Detects UTF-16LE pairs that all fall in the ASCII range before a NUL unit.
fn looks_like_utf16_ascii_hostname(bytes: &[u8]) -> bool {
    if bytes.len() < 4 || bytes.len() % 2 != 0 {
        return false;
    }
    let mut saw_character = false;
    for pair in bytes.chunks_exact(2) {
        let unit = u16::from_le_bytes([pair[0], pair[1]]);
        if unit == 0 {
            return saw_character;
        }
        if unit > 0x7f {
            return false;
        }
        saw_character = true;
    }
    saw_character
}

/// Decodes a NUL-terminated single-byte hostname with the system ANSI code page.
fn decode_single_byte_nul_padded(bytes: &[u8]) -> String {
    let end = bytes
        .iter()
        .position(|byte| *byte == 0)
        .unwrap_or(bytes.len());
    decode_system_ansi(&bytes[..end]).trim().to_string()
}

/// Formats a 16-byte little-endian GUID in lowercase hyphenated form.
fn format_guid_from_le_bytes(bytes: &[u8]) -> String {
    if bytes.len() != 16 {
        return String::new();
    }

    let data1 = u32::from_le_bytes(bytes[0..4].try_into().expect("4-byte chunk"));
    let data2 = u16::from_le_bytes(bytes[4..6].try_into().expect("2-byte chunk"));
    let data3 = u16::from_le_bytes(bytes[6..8].try_into().expect("2-byte chunk"));
    format!(
        "{data1:08x}-{data2:04x}-{data3:04x}-{:02x}{:02x}-{:02x}{:02x}{:02x}{:02x}{:02x}{:02x}",
        bytes[8], bytes[9], bytes[10], bytes[11], bytes[12], bytes[13], bytes[14], bytes[15]
    )
}

/// Formats the trailing six bytes of a `FileDroid` GUID as a colon MAC string.
fn mac_from_droid_bytes(bytes: &[u8]) -> String {
    if bytes.len() != 16 {
        return String::new();
    }

    bytes[10..16]
        .iter()
        .map(|byte| format!("{byte:02x}"))
        .collect::<Vec<_>>()
        .join(":")
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::destlist::test_support::{
        automatic_destinations_for_test, dest_list_entry_for_test, dest_list_for_test,
    };
    use std::io::{Cursor, Write};
    use std::iter;
    use tempfile::tempdir;

    #[test]
    fn optional_parser_treats_a_missing_file_as_empty() -> WincentResult<()> {
        let directory = tempdir().map_err(WincentError::Io)?;
        let missing = directory.path().join("missing.automaticDestinations-ms");

        assert!(parse_file_if_exists(missing)?.is_none());
        Ok(())
    }

    #[test]
    fn optional_parser_propagates_other_io_errors() -> WincentResult<()> {
        let directory = tempdir().map_err(WincentError::Io)?;

        let error = parse_file_if_exists(directory.path()).unwrap_err();

        assert!(matches!(error, WincentError::Io(_)));
        Ok(())
    }

    #[test]
    fn pin_status_treats_a_missing_backing_file_as_not_found() -> WincentResult<()> {
        let directory = tempdir().map_err(WincentError::Io)?;
        let missing = directory.path().join("missing.automaticDestinations-ms");

        assert_eq!(
            frequent_folder_pin_status_from_file(missing, "C:\\Projects")?,
            FrequentFolderPinStatus::NotFound
        );
        Ok(())
    }

    #[test]
    fn parse_bytes_rejects_wrong_magic() {
        let data = vec![0u8; 512];
        let result = parse_bytes(data);
        assert!(result.is_err());
        match result.unwrap_err() {
            WincentError::DestListParse(msg) => {
                assert!(msg.contains("OLE Compound File Binary"));
            }
            other => panic!("unexpected error: {other}"),
        }
    }

    #[test]
    fn parse_bytes_rejects_truncated() {
        let data = vec![0u8; 100];
        let result = parse_bytes(data);
        assert!(result.is_err());
        assert!(matches!(
            result.unwrap_err(),
            WincentError::DestListParse(_)
        ));
    }

    #[test]
    fn parse_bytes_reads_true_header_and_entry_ids() {
        let parsed = parse_bytes(build_minimal_cfb_with_dest_list("C:\\Test\\file.txt"))
            .expect("minimal CFB should parse");
        let dest_list = parsed.dest_list();

        assert_eq!(dest_list.version(), 4);
        assert_eq!(dest_list.header_counter_raw(), 0x3fc0_0000);
        assert_eq!(dest_list.header_counter_f32(), 1.5);
        assert_eq!(dest_list.last_entry_id(), 0x0000_0001_0000_002a);
        assert_eq!(dest_list.last_entry_number(), 42);
        assert_eq!(dest_list.add_delete_action_count(), 0x0000_0002_0000_0064);

        let entry = &dest_list.entries()[0];
        assert_eq!(entry.entry_id(), 0x0000_0063_0000_002a);
        assert_eq!(entry.entry_id() as u32, 42);
        assert_eq!(entry.entry_id() >> 32, 99);
        assert_eq!(entry.stream_name(), "2a");
        assert_eq!(entry.checksum(), -7);
        assert_eq!(entry.hostname(), "HOST");
        assert_eq!(entry.volume_droid(), "33221100-5544-7766-8899-aabbccddeeff");
        assert_eq!(entry.file_droid_mac(), "aa:bb:cc:dd:ee:01");
        assert_eq!(entry.hide(), Some(0x1111_2222));
        assert_eq!(entry.reserved_7c(), Some(0x3333_4444));
    }

    #[test]
    fn parse_bytes_accepts_zero_length_uninitialized_dest_list() {
        let parsed = parse_bytes_with_kind(
            build_minimal_cfb_from_dest_list(Vec::new()),
            DestListKind::RecentFiles,
        )
        .expect("zero-length Explorer DestList should parse");

        assert_eq!(parsed.kind(), DestListKind::RecentFiles);
        assert!(parsed.dest_list().is_uninitialized());
        assert_eq!(parsed.dest_list().version(), 0);
        assert_eq!(parsed.dest_list().entries(), []);
        assert_eq!(parsed.dest_list().diagnostics().len(), 1);
        assert_eq!(
            parsed.dest_list().diagnostics()[0].severity(),
            DiagnosticSeverity::Info
        );
    }

    #[test]
    fn parse_bytes_accepts_stream_free_cfb_as_uninitialized() -> WincentResult<()> {
        let mut compound =
            ::cfb::CompoundFile::create_with_version(::cfb::Version::V3, Cursor::new(Vec::new()))
                .map_err(WincentError::Io)?;
        compound.flush().map_err(WincentError::Io)?;

        let parsed = parse_bytes_with_kind(
            compound.into_inner().into_inner(),
            DestListKind::RecentFiles,
        )
        .expect("stream-free CFB should parse as uninitialized");

        assert!(parsed.dest_list().is_uninitialized());
        assert_eq!(parsed.dest_list().version(), 0);
        assert!(parsed.cfb_info().streams().is_empty());
        assert_eq!(parsed.dest_list().diagnostics().len(), 1);
        assert_eq!(
            parsed.dest_list().diagnostics()[0].severity(),
            DiagnosticSeverity::Info
        );
        Ok(())
    }

    #[test]
    fn parse_bytes_rejects_short_nonempty_dest_list() {
        let result = parse_bytes(build_minimal_cfb_from_dest_list(vec![0; 4]));

        assert!(matches!(result, Err(WincentError::DestListParse(_))));
    }

    #[test]
    fn parse_bytes_rejects_dest_list_versions_before_v4() {
        for version in 0..4 {
            let result = parse_bytes(build_minimal_cfb_from_dest_list(build_empty_dest_list(
                version,
            )));

            assert!(matches!(
                result,
                Err(WincentError::DestListUnsupportedVersion(actual)) if actual == version
            ));
        }
    }

    #[test]
    fn parse_bytes_rejects_header_entry_count_above_explorer_limit() {
        let mut header = build_empty_dest_list(4);
        write_u32(&mut header, 4, 2001);
        let result = parse_bytes(build_minimal_cfb_from_dest_list(header));

        assert!(
            matches!(&result, Err(WincentError::DestListParse(message)) if message.contains("2000")),
            "unexpected result: {result:?}"
        );
    }

    #[test]
    fn parse_bytes_accepts_empty_v4_and_v6_dest_lists() {
        for version in [4, 6] {
            let parsed = parse_bytes(build_minimal_cfb_from_dest_list(build_empty_dest_list(
                version,
            )))
            .expect("supported empty DestList header should parse");

            assert_eq!(parsed.dest_list().version(), version);
            assert_eq!(parsed.dest_list().declared_entry_count(), 0);
            assert!(parsed.dest_list().entries().is_empty());
            assert!(!parsed.dest_list().is_uninitialized());
        }
    }

    #[test]
    fn dest_list_kind_is_detected_from_well_known_appid() {
        assert_eq!(
            dest_list_kind_from_path(Path::new(RECENT_FILES_APPID)),
            DestListKind::RecentFiles
        );
        assert_eq!(
            dest_list_kind_from_path(Path::new(&FREQUENT_FOLDERS_APPID.to_ascii_uppercase())),
            DestListKind::FrequentFolders
        );
        assert_eq!(
            dest_list_kind_from_path(Path::new("captured.cfb")),
            DestListKind::Unknown
        );
    }

    #[test]
    fn visible_entries_v4_frequent_folders_orders_filters_and_dedupes() {
        let entries = vec![
            dest_list_entry_for_test("C:\\Pinned2", 2, 2, 5, 3, Some(1)),
            dest_list_entry_for_test("C:\\Pinned1", 1, 1, 5, 3, Some(0)),
            dest_list_entry_for_test("c:/pinned1/", 7, 7, 0, 4, None),
            dest_list_entry_for_test("C:\\FrequentA", 3, 3, 1, 3, None),
            dest_list_entry_for_test("C:\\Count2Hidden", 4, 4, 0, 2, None),
            dest_list_entry_for_test("C:\\FrequentA", 5, 5, 2, 4, None),
            dest_list_entry_for_test("C:\\LowCount", 6, 6, 0, 1, None),
        ];
        let dest_list = dest_list_for_test(4, entries);

        let visible: Vec<_> = visible_entries_for_kind(&dest_list, DestListKind::FrequentFolders)
            .into_iter()
            .map(|entry| entry.path().to_string())
            .collect();

        assert_eq!(visible, vec!["C:\\Pinned1", "C:\\Pinned2", "C:\\FrequentA"]);
    }

    #[test]
    fn explicit_v4_kind_handles_unpinned_frequent_folders() {
        let entries = vec![
            dest_list_entry_for_test("C:\\Count1", 1, 1, 0, 1, None),
            dest_list_entry_for_test("C:\\Count2", 2, 2, 1, 2, None),
            dest_list_entry_for_test("C:\\Count3", 3, 3, 2, 3, None),
        ];
        let dest_list = dest_list_for_test(4, entries);

        let frequent: Vec<_> = visible_entries_for_kind(&dest_list, DestListKind::FrequentFolders)
            .into_iter()
            .map(|entry| entry.path().to_string())
            .collect();
        let recent: Vec<_> = visible_entries_for_kind(&dest_list, DestListKind::RecentFiles)
            .into_iter()
            .map(|entry| entry.path().to_string())
            .collect();

        assert_eq!(frequent, vec!["C:\\Count3"]);
        assert_eq!(recent, vec!["C:\\Count1", "C:\\Count2", "C:\\Count3"]);
    }

    #[test]
    fn frequent_v4_pinned_entry_bypasses_reserved_78_filter() {
        let mut pinned = dest_list_entry_for_test("C:\\Pinned", 1, 1, 0, 3, Some(0));
        pinned.hide = Some(1);

        assert_eq!(pinned.ordinary_candidate_hidden(), Some(true));

        let visible = visible_entries_for_kind(
            &dest_list_for_test(4, vec![pinned]),
            DestListKind::FrequentFolders,
        );

        assert_eq!(visible.len(), 1);
        assert_eq!(visible[0].path(), "C:\\Pinned");
    }

    #[test]
    fn frequent_v4_unpinned_entry_uses_reserved_78_filter() {
        let mut hidden = dest_list_entry_for_test("C:\\Hidden", 1, 1, 0, 3, None);
        hidden.hide = Some(1);

        assert_eq!(hidden.ordinary_candidate_hidden(), Some(true));

        assert!(
            visible_entries_for_kind(
                &dest_list_for_test(4, vec![hidden]),
                DestListKind::FrequentFolders,
            )
            .is_empty()
        );
    }

    #[test]
    fn reserved_78_visibility_uses_only_the_low_byte() {
        let mut upper_bytes_only = dest_list_entry_for_test("C:\\Visible", 1, 1, -1, 1, None);
        upper_bytes_only.hide = Some(0x0000_0100);
        assert_eq!(upper_bytes_only.ordinary_candidate_hidden(), Some(false));
        assert_eq!(
            visible_entries_for_kind(
                &dest_list_for_test(4, vec![upper_bytes_only]),
                DestListKind::RecentFiles,
            )
            .len(),
            1
        );

        let mut hidden = dest_list_entry_for_test("C:\\Hidden", 1, 1, -1, 1, None);
        hidden.hide = Some(0x0000_0101);
        assert_eq!(hidden.ordinary_candidate_hidden(), Some(true));
    }

    #[test]
    fn frequent_v4_unranked_system_folders_remain_visible_after_ranked_entries() {
        let mut pinned = dest_list_entry_for_test("C:\\Users\\user\\Desktop", 1, 1, 2, 3, Some(0));
        pinned.last_access_filetime = Some(100);
        let mut videos = dest_list_entry_for_test("C:\\Users\\user\\Videos", 6, 6, -1, 3, None);
        videos.last_access_filetime = Some(100);
        let mut music = dest_list_entry_for_test("C:\\Users\\user\\Music", 5, 5, -1, 3, None);
        music.last_access_filetime = Some(100);
        let mut ranked = dest_list_entry_for_test("C:\\Ranked", 7, 7, 0, 3, None);
        ranked.last_access_filetime = Some(100);
        let mut low_count = dest_list_entry_for_test("C:\\LowCount", 8, 8, -1, 2, None);
        low_count.last_access_filetime = Some(100);

        let visible = visible_entries_for_kind(
            &dest_list_for_test(4, vec![pinned, videos, music, ranked, low_count]),
            DestListKind::FrequentFolders,
        );
        let paths: Vec<_> = visible.iter().map(DestListEntry::path).collect();

        assert_eq!(
            paths,
            vec![
                "C:\\Users\\user\\Desktop",
                "C:\\Ranked",
                "C:\\Users\\user\\Music",
                "C:\\Users\\user\\Videos",
            ]
        );
    }

    #[test]
    fn frequent_zero_score_entry_fills_unfilled_slots() {
        for version in [4, 6] {
            let mut entry = dest_list_entry_for_test("C:\\ZeroScore", 1, 1, 0, 3, None);
            entry.score = 0.0;

            let visible = visible_entries_for_kind(
                &dest_list_for_test(version, vec![entry]),
                DestListKind::FrequentFolders,
            );

            assert_eq!(visible.len(), 1, "version {version}");
            assert_eq!(visible[0].path(), "C:\\ZeroScore");
        }
    }

    #[test]
    fn frequent_positive_candidates_fill_slots_before_zero_score_entries() {
        let mut zero = dest_list_entry_for_test("C:\\ZeroScore", 1, 1, 0, 3, None);
        zero.score = 0.0;
        let entries = vec![
            zero,
            dest_list_entry_for_test("C:\\Positive1", 2, 2, 1, 3, None),
            dest_list_entry_for_test("C:\\Positive2", 3, 3, 2, 3, None),
            dest_list_entry_for_test("C:\\Positive3", 4, 4, 3, 3, None),
            dest_list_entry_for_test("C:\\Positive4", 5, 5, 4, 3, None),
        ];

        let visible = visible_entries_for_kind(
            &dest_list_for_test(4, entries),
            DestListKind::FrequentFolders,
        );
        let paths: Vec<_> = visible.iter().map(DestListEntry::path).collect();

        assert_eq!(
            paths,
            vec![
                "C:\\Positive1",
                "C:\\Positive2",
                "C:\\Positive3",
                "C:\\Positive4"
            ]
        );
    }

    #[test]
    fn frequent_zero_score_entry_uses_slot_left_by_positive_candidates() {
        let mut zero = dest_list_entry_for_test("C:\\ZeroScore", 1, 1, 0, 3, None);
        zero.score = 0.0;
        let entries = vec![
            zero,
            dest_list_entry_for_test("C:\\Positive1", 2, 2, 1, 3, None),
            dest_list_entry_for_test("C:\\Positive2", 3, 3, 2, 3, None),
            dest_list_entry_for_test("C:\\Positive3", 4, 4, 3, 3, None),
        ];
        for version in [4, 6] {
            let visible = visible_entries_for_kind(
                &dest_list_for_test(version, entries.clone()),
                DestListKind::FrequentFolders,
            );
            let paths: Vec<_> = visible.iter().map(DestListEntry::path).collect();

            assert_eq!(
                paths,
                vec![
                    "C:\\ZeroScore",
                    "C:\\Positive1",
                    "C:\\Positive2",
                    "C:\\Positive3"
                ],
                "version {version}"
            );
        }
    }

    #[test]
    fn frequent_score_preference_can_be_disabled() {
        let mut zero = dest_list_entry_for_test("C:\\ZeroScore", 1, 1, 0, 3, None);
        zero.score = 0.0;
        let entries = vec![
            zero,
            dest_list_entry_for_test("C:\\Positive1", 2, 2, 1, 3, None),
            dest_list_entry_for_test("C:\\Positive2", 3, 3, 2, 3, None),
            dest_list_entry_for_test("C:\\Positive3", 4, 4, 3, 3, None),
            dest_list_entry_for_test("C:\\Positive4", 5, 5, 4, 3, None),
        ];
        let mut rules = DestListRuleSet::frequent_folders();
        rules.frequent_prefer_nonzero_score = false;

        let visible = apply_rule_set(
            &dest_list_for_test(4, entries),
            DestListKind::FrequentFolders,
            &rules,
        );
        let paths: Vec<_> = visible.iter().map(DestListEntry::path).collect();

        assert_eq!(
            paths,
            vec![
                "C:\\ZeroScore",
                "C:\\Positive1",
                "C:\\Positive2",
                "C:\\Positive3"
            ]
        );
    }

    #[test]
    fn frequent_pinned_entries_bypass_score_preference() {
        for version in [4, 6] {
            let mut pinned = dest_list_entry_for_test("C:\\Pinned", 1, 1, 0, 0, Some(0));
            pinned.score = 0.0;

            let visible = visible_entries_for_kind(
                &dest_list_for_test(version, vec![pinned]),
                DestListKind::FrequentFolders,
            );

            assert_eq!(visible.len(), 1, "version {version}");
            assert_eq!(visible[0].path(), "C:\\Pinned");
        }
    }

    #[test]
    fn recent_v4_entry_uses_reserved_78_filter() {
        let mut hidden = dest_list_entry_for_test("C:\\Hidden.txt", 1, 1, -1, 1, None);
        hidden.hide = Some(1);

        assert_eq!(hidden.ordinary_candidate_hidden(), Some(true));

        assert!(
            visible_entries_for_kind(
                &dest_list_for_test(4, vec![hidden]),
                DestListKind::RecentFiles,
            )
            .is_empty()
        );
    }

    #[test]
    fn visible_entries_v4_recent_files_skips_hidden_and_dedupes() {
        let mut hidden = dest_list_entry_for_test("C:\\Hidden.txt", 1, 1, 0, 0, None);
        hidden.hide = Some(1);
        let entries = vec![
            hidden,
            dest_list_entry_for_test("C:\\Report.txt", 2, 2, 0, 1, None),
            dest_list_entry_for_test("c:\\report.txt", 3, 3, 0, 5, None),
            dest_list_entry_for_test("C:/Folder/İtem.txt/", 5, 5, 0, 3, None),
            dest_list_entry_for_test("c:\\folder\\i\u{307}tem.txt", 6, 6, 0, 4, None),
            dest_list_entry_for_test("C:\\Other.txt", 4, 4, 0, 1, None),
        ];
        let dest_list = dest_list_for_test(4, entries);

        let visible: Vec<_> = visible_entries(&dest_list)
            .into_iter()
            .map(|entry| entry.path().to_string())
            .collect();

        assert_eq!(
            visible,
            vec!["C:\\Report.txt", "C:/Folder/İtem.txt/", "C:\\Other.txt"]
        );
    }

    #[test]
    fn recent_v4_visibility_uses_reserved_flag_and_score_not_access_count() {
        let mut hidden = dest_list_entry_for_test("C:\\Hidden.txt", 1, 1, 0, 10, None);
        hidden.hide = Some(1);
        let mut zero_count = dest_list_entry_for_test("C:\\Zero.txt", 2, 2, 0, 0, None);
        zero_count.score = 1.0;
        let visible = visible_entries_for_kind(
            &dest_list_for_test(4, vec![hidden, zero_count]),
            DestListKind::RecentFiles,
        );

        assert_eq!(visible.len(), 1);
        assert_eq!(visible[0].path(), "C:\\Zero.txt");

        let mut negative_score = dest_list_entry_for_test("C:\\Negative.txt", 3, 3, 0, 10, None);
        negative_score.score = -1.0;
        assert!(
            visible_entries_for_kind(
                &dest_list_for_test(4, vec![negative_score]),
                DestListKind::RecentFiles,
            )
            .is_empty()
        );
    }

    #[test]
    fn entry_checksum_matches_recovered_crc64_vector() {
        assert_eq!(
            entry_checksum_at(&[0; 0x70], 0),
            Some(0xA612_2109_D6C9_39F4)
        );
    }

    #[test]
    fn parsed_visibility_drops_missing_streams_and_shell_query_applies_limit() {
        let entries: Vec<_> = (1..=25)
            .map(|number| {
                dest_list_entry_for_test(
                    &format!("C:\\Recent\\item-{number:02}.txt"),
                    number,
                    0,
                    -1,
                    1,
                    None,
                )
            })
            .collect();
        let stream_names: Vec<_> = (1..=24).map(|number| format!("{number:x}")).collect();
        let parsed =
            automatic_destinations_for_test(DestListKind::RecentFiles, entries, &stream_names);

        let visible = parsed.visible_entries();
        let shell = parsed.shell_entries(DEFAULT_RECENT_FILES_RESULT_LIMIT);

        assert_eq!(visible.len(), 24);
        assert_eq!(shell.len(), DEFAULT_RECENT_FILES_RESULT_LIMIT);
        assert_eq!(shell[0].entry_id() as u32, 1);
        assert_eq!(shell[19].entry_id() as u32, 20);
        assert!(!visible.iter().any(|entry| entry.entry_id() as u32 == 25));
    }

    #[test]
    fn cfb_entries_are_raw_while_rule_entries_are_unbounded_and_stream_aware() {
        let entries: Vec<_> = (1..=25)
            .map(|number| {
                dest_list_entry_for_test(
                    &format!("C:\\Recent\\item-{number:02}.txt"),
                    number,
                    0,
                    -1,
                    1,
                    None,
                )
            })
            .collect();
        let stream_names: Vec<_> = (1..=24).map(|number| format!("{number:x}")).collect();
        let parsed =
            automatic_destinations_for_test(DestListKind::RecentFiles, entries, &stream_names);

        assert_eq!(parsed.cfb_entries().len(), 25);
        assert_eq!(parsed.rule_entries().len(), 24);
        assert_eq!(
            parsed
                .shell_entries(DEFAULT_RECENT_FILES_RESULT_LIMIT)
                .len(),
            20
        );
    }

    #[test]
    fn rule_entries_invalidate_v4_list_without_hiding_raw_cfb_entries() {
        let valid = dest_list_entry_for_test("C:\\Valid.txt", 1, 1, 0, 1, None);
        let mut invalid = dest_list_entry_for_test("C:\\Invalid.txt", 2, 2, 0, 1, None);
        invalid.checksum_valid = false;
        let parsed = automatic_destinations_for_test(
            DestListKind::RecentFiles,
            vec![valid, invalid],
            &["1".to_string(), "2".to_string()],
        );

        assert_eq!(parsed.cfb_entries().len(), 2);
        assert!(parsed.rule_entries().is_empty());
        assert!(
            parsed
                .shell_entries(DEFAULT_RECENT_FILES_RESULT_LIMIT)
                .is_empty()
        );
    }

    #[test]
    fn rule_entries_match_observed_v4_score_float_boundaries() {
        for invalid_score in [f32::NAN, f32::NEG_INFINITY, -1.0] {
            let mut entry = dest_list_entry_for_test("C:\\Invalid.txt", 1, 1, 0, 1, None);
            entry.score = invalid_score;
            let parsed = automatic_destinations_for_test(
                DestListKind::RecentFiles,
                vec![entry],
                &["1".to_string()],
            );
            assert!(parsed.rule_entries().is_empty());
        }

        for valid_score in [-0.0, 0.0, 100.0, f32::INFINITY] {
            let mut entry = dest_list_entry_for_test("C:\\Valid.txt", 1, 1, 0, 1, None);
            entry.score = valid_score;
            let parsed = automatic_destinations_for_test(
                DestListKind::RecentFiles,
                vec![entry],
                &["1".to_string()],
            );
            assert_eq!(parsed.rule_entries().len(), 1);
        }
    }

    #[test]
    fn rule_entries_require_a_valid_shell_link_header() {
        let entries = vec![
            dest_list_entry_for_test("C:\\Valid.txt", 1, 1, 0, 1, None),
            dest_list_entry_for_test("C:\\Invalid.txt", 2, 2, 0, 1, None),
        ];
        let mut parsed = automatic_destinations_for_test(
            DestListKind::RecentFiles,
            entries,
            &["1".to_string(), "2".to_string()],
        );
        let stream = parsed
            .cfb_info
            .streams
            .iter_mut()
            .find(|stream| stream.name == "2")
            .expect("test stream");
        stream.data[0..4].copy_from_slice(&0u32.to_le_bytes());

        assert_eq!(parsed.cfb_entries().len(), 2);
        let rules = parsed.rule_entries();
        assert_eq!(rules.len(), 1);
        assert_eq!(rules[0].path(), "C:\\Valid.txt");
    }

    #[test]
    fn ui_entries_use_serialized_hidden_attribute() {
        let entries = vec![
            dest_list_entry_for_test("C:\\AddedThenHidden.txt", 1, 1, 0, 1, None),
            dest_list_entry_for_test("C:\\HiddenBeforeAdd.txt", 2, 2, 0, 1, None),
        ];
        let mut parsed = automatic_destinations_for_test(
            DestListKind::RecentFiles,
            entries,
            &["1".to_string(), "2".to_string()],
        );
        let hidden_stream = parsed
            .cfb_info
            .streams
            .iter_mut()
            .find(|stream| stream.name == "2")
            .expect("test stream");
        hidden_stream.data[0x18..0x1c].copy_from_slice(&0x22u32.to_le_bytes());

        let hidden_disabled = parsed.ui_entries(false, false);
        let super_hidden_disabled = parsed.ui_entries(true, false);
        let hidden_enabled = parsed.ui_entries(true, true);

        assert_eq!(hidden_disabled.len(), 1);
        assert_eq!(hidden_disabled[0].path(), "C:\\AddedThenHidden.txt");
        assert_eq!(super_hidden_disabled.len(), 2);
        assert_eq!(hidden_enabled.len(), 2);
    }

    #[test]
    fn ui_entries_require_show_super_hidden_for_protected_entries() {
        let entries = vec![dest_list_entry_for_test(
            "C:\\Protected.txt",
            1,
            1,
            0,
            1,
            None,
        )];
        let mut parsed =
            automatic_destinations_for_test(DestListKind::RecentFiles, entries, &["1".to_string()]);
        let stream = parsed
            .cfb_info
            .streams
            .iter_mut()
            .find(|stream| stream.name == "1")
            .expect("test stream");
        stream.data[0x18..0x1c]
            .copy_from_slice(&(FILE_ATTRIBUTE_HIDDEN | FILE_ATTRIBUTE_SYSTEM).to_le_bytes());

        assert!(parsed.ui_entries(false, false).is_empty());
        assert!(parsed.ui_entries(false, true).is_empty());
        assert!(parsed.ui_entries(true, false).is_empty());
        assert_eq!(parsed.ui_entries(true, true).len(), 1);
    }

    #[test]
    fn ui_entries_apply_hidden_filter_to_pinned_and_unpinned_frequent() {
        let entries = vec![
            dest_list_entry_for_test("C:\\Pinned", 1, 0, 0, 3, Some(0)),
            dest_list_entry_for_test("C:\\Unpinned", 2, 0, 1, 3, None),
        ];
        let mut parsed = automatic_destinations_for_test(
            DestListKind::FrequentFolders,
            entries,
            &["1".to_string(), "2".to_string()],
        );
        for (stream_name, attributes) in [
            ("1", FILE_ATTRIBUTE_HIDDEN | FILE_ATTRIBUTE_SYSTEM),
            ("2", FILE_ATTRIBUTE_HIDDEN),
        ] {
            let stream = parsed
                .cfb_info
                .streams
                .iter_mut()
                .find(|stream| stream.name == stream_name)
                .expect("test stream");
            stream.data[0x18..0x1c].copy_from_slice(&attributes.to_le_bytes());
        }

        let shown = parsed.ui_entries(true, false);
        assert_eq!(shown.len(), 1);
        assert_eq!(shown[0].path(), "C:\\Unpinned");
        assert_eq!(parsed.ui_entries(true, true).len(), 2);
        assert!(parsed.ui_entries(false, true).is_empty());
    }

    #[test]
    fn shell_link_hidden_attribute_requires_valid_header() {
        let mut data = vec![0u8; 0x4c];
        data[0x18..0x1c].copy_from_slice(&FILE_ATTRIBUTE_HIDDEN.to_le_bytes());
        assert_eq!(shell_link_file_attributes(&data), None);

        data[0..4].copy_from_slice(&0x4cu32.to_le_bytes());
        data[4..20].copy_from_slice(&[
            0x01, 0x14, 0x02, 0x00, 0x00, 0x00, 0x00, 0x00, 0xC0, 0x00, 0x00, 0x00, 0x00, 0x00,
            0x00, 0x46,
        ]);
        assert_eq!(
            shell_link_file_attributes(&data),
            Some(FILE_ATTRIBUTE_HIDDEN)
        );
    }

    #[test]
    fn visible_entries_v6_uses_pinned_then_ascending_ranked_normal_slots() {
        let mut hidden = dest_list_entry_for_test("C:\\Hidden", 6, 6, 1, 3, None);
        hidden.hide = Some(1);
        let entries = vec![
            dest_list_entry_for_test("C:\\Normal0", 1, 1, 0, 3, None),
            dest_list_entry_for_test("C:\\Normal3", 2, 2, 3, 3, None),
            dest_list_entry_for_test("C:\\Normal4", 3, 3, 4, 3, None),
            dest_list_entry_for_test("C:\\Pinned", 4, 4, 0, 1, Some(0)),
            dest_list_entry_for_test("c:/pinned/", 5, 5, 2, 1, None),
            hidden,
            dest_list_entry_for_test("C:\\LowCount", 7, 7, 2, 1, None),
        ];
        let dest_list = dest_list_for_test(6, entries);

        let visible: Vec<_> = visible_entries(&dest_list)
            .into_iter()
            .map(|entry| entry.path().to_string())
            .collect();

        assert_eq!(visible, vec!["C:\\Pinned", "C:\\Normal0", "C:\\Normal3"]);
    }

    #[test]
    fn visible_entries_v6_recent_keeps_rank_minus_one_entries() {
        let entries = vec![
            dest_list_entry_for_test("C:\\Newest.txt", 2, 2, -1, 2, None),
            dest_list_entry_for_test("C:\\Older.txt", 1, 1, -1, 1, None),
        ];
        let dest_list = dest_list_for_test(6, entries);

        let visible: Vec<_> = visible_entries_for_kind(&dest_list, DestListKind::RecentFiles)
            .into_iter()
            .map(|entry| entry.path().to_string())
            .collect();

        assert_eq!(visible, vec!["C:\\Newest.txt", "C:\\Older.txt"]);
    }

    #[test]
    fn visible_entries_v6_rejects_an_invalid_checksum() {
        let mut entries = vec![dest_list_entry_for_test(
            "C:\\Recent.txt",
            1,
            1,
            -1,
            1,
            None,
        )];
        entries[0].checksum_valid = false;
        let dest_list = dest_list_for_test(6, entries);

        assert!(visible_entries_for_kind(&dest_list, DestListKind::RecentFiles).is_empty());
    }

    #[test]
    fn frequent_folder_pin_status_from_entries_detects_pinned_entry() {
        let entries = vec![dest_list_entry_for_test("C:\\Folder", 1, 1, 0, 1, Some(0))];

        assert_eq!(
            frequent_folder_pin_status_from_entries("c:/folder", &entries),
            FrequentFolderPinStatus::Pinned
        );
    }

    #[test]
    fn frequent_folder_pin_status_from_entries_detects_unpinned_entry() {
        let entries = vec![dest_list_entry_for_test("C:\\Folder", 1, 1, 0, 1, None)];

        assert_eq!(
            frequent_folder_pin_status_from_entries("C:\\Folder", &entries),
            FrequentFolderPinStatus::Unpinned
        );
    }

    #[test]
    fn frequent_folder_pin_status_from_entries_prefers_any_pinned_match() {
        let entries = vec![
            dest_list_entry_for_test("C:\\Folder", 1, 1, 0, 1, None),
            dest_list_entry_for_test("C:\\Folder", 2, 2, 0, 1, Some(0)),
        ];

        assert_eq!(
            frequent_folder_pin_status_from_entries("C:\\Folder", &entries),
            FrequentFolderPinStatus::Pinned
        );
    }

    #[test]
    fn frequent_folder_pin_status_from_entries_returns_not_found_for_unmatched_path() {
        let entries = vec![dest_list_entry_for_test("C:\\Other", 1, 1, 0, 1, Some(0))];

        assert_eq!(
            frequent_folder_pin_status_from_entries("C:\\Folder", &entries),
            FrequentFolderPinStatus::NotFound
        );
    }

    #[test]
    fn frequent_folder_pin_status_from_entries_matches_windows_path_variants() {
        let entries = vec![dest_list_entry_for_test("C:\\Folder\\", 1, 1, 0, 1, None)];

        assert_eq!(
            frequent_folder_pin_status_from_entries("c:/folder", &entries),
            FrequentFolderPinStatus::Unpinned
        );
    }

    #[test]
    fn parse_lnk_local_path_reads_unicode_local_base_and_suffix() {
        let lnk = build_lnk_with_link_info(Some(("C:\\Base", "Child.txt")), None, None);

        assert_eq!(
            parse_lnk_local_path(&lnk).as_deref(),
            Some("C:\\Base\\Child.txt")
        );
    }

    #[test]
    fn parse_lnk_local_path_reads_unc_network_path() {
        let lnk =
            build_lnk_with_link_info(None, Some(("\\\\server\\share", "Folder\\File.txt")), None);

        assert_eq!(
            parse_lnk_local_path(&lnk).as_deref(),
            Some("\\\\server\\share\\Folder\\File.txt")
        );
    }

    #[test]
    fn decode_hostname_supports_utf16_ascii_text() {
        let mut bytes = [0_u8; 16];
        for (index, code_unit) in "HOST".encode_utf16().enumerate() {
            bytes[index * 2..index * 2 + 2].copy_from_slice(&code_unit.to_le_bytes());
        }

        assert_eq!(decode_hostname(&bytes), "HOST");
    }

    #[test]
    fn decode_hostname_supports_full_width_utf16_ascii_text() {
        let mut bytes = [0_u8; 16];
        for (index, code_unit) in "HOSTNAME".encode_utf16().enumerate() {
            bytes[index * 2..index * 2 + 2].copy_from_slice(&code_unit.to_le_bytes());
        }

        assert_eq!(decode_hostname(&bytes), "HOSTNAME");
    }

    #[test]
    fn parse_bytes_prefers_shell_link_path_for_ordinary_raw_path() -> WincentResult<()> {
        let raw_path = "Z:\\Original\\report.txt";
        let dest_list = build_dest_list(raw_path);
        let lnk = build_lnk_with_link_info(Some(("C:\\Original", "report.txt")), None, None);
        let mut compound =
            ::cfb::CompoundFile::create_with_version(::cfb::Version::V3, Cursor::new(Vec::new()))
                .map_err(WincentError::Io)?;
        compound.create_stream("/DestList")?.write_all(&dest_list)?;
        compound.create_stream("/2a")?.write_all(&lnk)?;
        compound.flush().map_err(WincentError::Io)?;
        let parsed = parse_bytes_with_kind(
            compound.into_inner().into_inner(),
            DestListKind::RecentFiles,
        )?;
        let entry = &parsed.dest_list().entries()[0];

        assert_eq!(entry.raw_path(), raw_path);
        assert_eq!(entry.path(), "C:\\Original\\report.txt");
        Ok(())
    }

    #[test]
    fn parse_shell_link_summary_reads_relative_path_as_source() {
        let lnk = build_lnk_with_link_info(None, None, Some("..\\Relative.txt"));
        let summary = parse_shell_link_summary(&lnk).expect("lnk should parse");

        assert_eq!(summary.relative_path.as_deref(), Some("..\\Relative.txt"));
    }

    #[test]
    fn parse_shell_link_summary_respects_force_no_link_info() {
        let mut lnk = build_lnk_with_link_info(Some(("C:\\Base", "Child.txt")), None, None);
        write_u32(
            &mut lnk,
            0x14,
            LINK_FLAG_HAS_LINK_INFO | LINK_FLAG_IS_UNICODE | LINK_FLAG_FORCE_NO_LINK_INFO,
        );

        let summary = parse_shell_link_summary(&lnk).expect("lnk should parse");

        assert_eq!(summary.local_path, None);
        assert_eq!(summary.network_path, None);
    }

    #[test]
    fn parse_shell_link_summary_recovers_link_info_after_invalid_id_list() {
        let mut lnk = build_lnk_with_link_info(Some(("C:\\Base", "Child.txt")), None, None);
        write_u32(
            &mut lnk,
            0x14,
            LINK_FLAG_HAS_ID_LIST | LINK_FLAG_HAS_LINK_INFO | LINK_FLAG_IS_UNICODE,
        );

        let summary = parse_shell_link_summary(&lnk).expect("lnk should parse");

        assert_eq!(summary.local_path.as_deref(), Some("C:\\Base\\Child.txt"));
    }

    #[test]
    fn parse_shell_link_summary_recovers_relative_path_after_invalid_length() {
        let mut lnk = build_lnk_with_link_info(None, None, None);
        write_u32(
            &mut lnk,
            0x14,
            LINK_FLAG_HAS_LINK_INFO
                | LINK_FLAG_HAS_NAME
                | LINK_FLAG_HAS_RELATIVE_PATH
                | LINK_FLAG_IS_UNICODE,
        );
        lnk.extend_from_slice(&u16::MAX.to_le_bytes());
        append_lnk_string(&mut lnk, "relative\\target");

        let summary = parse_shell_link_summary(&lnk).expect("lnk should parse");

        assert_eq!(summary.relative_path.as_deref(), Some("relative\\target"));
    }

    fn build_minimal_cfb_with_dest_list(path: &str) -> Vec<u8> {
        build_minimal_cfb_from_dest_list(build_dest_list(path))
    }

    fn build_minimal_cfb_from_dest_list(dest_list: Vec<u8>) -> Vec<u8> {
        let cursor = Cursor::new(Vec::new());
        let mut compound = ::cfb::CompoundFile::create_with_version(::cfb::Version::V3, cursor)
            .expect("failed to create test CFB");
        compound
            .create_stream("/DestList")
            .expect("failed to create DestList stream")
            .write_all(&dest_list)
            .expect("failed to write DestList stream");
        compound.flush().expect("failed to flush test CFB");
        compound.into_inner().into_inner()
    }

    fn build_dest_list(path: &str) -> Vec<u8> {
        let path_bytes = utf16_bytes(path);
        let entry_len = 0x82 + path_bytes.len() + 4;
        let mut data = vec![0u8; 32 + entry_len];
        write_u32(&mut data, 0, 4);
        write_u32(&mut data, 4, 1);
        write_u32(&mut data, 8, 0);
        write_u32(&mut data, 0x0c, 0x3fc0_0000);
        write_u64(&mut data, 0x10, 0x0000_0001_0000_002a);
        write_u64(&mut data, 0x18, 0x0000_0002_0000_0064);

        let offset = 32;
        write_i64(&mut data, offset, -7);
        data[offset + 0x08..offset + 0x18].copy_from_slice(&[
            0x00, 0x11, 0x22, 0x33, 0x44, 0x55, 0x66, 0x77, 0x88, 0x99, 0xaa, 0xbb, 0xcc, 0xdd,
            0xee, 0xff,
        ]);
        data[offset + 0x18..offset + 0x28].copy_from_slice(&[
            0x10, 0x11, 0x22, 0x33, 0x44, 0x55, 0x66, 0x77, 0x88, 0x99, 0xaa, 0xbb, 0xcc, 0xdd,
            0xee, 0x01,
        ]);
        data[offset + 0x28..offset + 0x38].copy_from_slice(&[0x22; 16]);
        data[offset + 0x38..offset + 0x48].copy_from_slice(&[0x33; 16]);
        data[offset + 0x48..offset + 0x4c].copy_from_slice(b"HOST");
        write_u64(&mut data, offset + 0x58, 0x0000_0063_0000_002a);
        write_u32(&mut data, offset + 0x60, 1.5f32.to_bits());
        write_u64(&mut data, offset + 0x64, 132_537_600_000_000_000);
        write_i32(&mut data, offset + 0x6c, -1);
        write_i32(&mut data, offset + 0x70, 7);
        write_u32(&mut data, offset + 0x74, 3);
        write_u32(&mut data, offset + 0x78, 0x1111_2222);
        write_u32(&mut data, offset + 0x7c, 0x3333_4444);
        write_u16(&mut data, offset + 0x80, path.encode_utf16().count() as u16);
        data[offset + 0x82..offset + 0x82 + path_bytes.len()].copy_from_slice(&path_bytes);
        write_u32(&mut data, offset + 0x82 + path_bytes.len(), 0);
        data
    }

    fn build_empty_dest_list(version: u32) -> Vec<u8> {
        let mut data = vec![0u8; 32];
        write_u32(&mut data, 0, version);
        data
    }

    fn build_lnk_with_link_info(
        local: Option<(&str, &str)>,
        network: Option<(&str, &str)>,
        relative_path: Option<&str>,
    ) -> Vec<u8> {
        let mut link_info = vec![0u8; 0x24];
        let mut flags = 0u32;
        let local_base_offset = 0u32;
        let mut network_offset = 0u32;
        let suffix_offset = 0u32;
        let mut local_base_unicode_offset = 0u32;
        let mut suffix_unicode_offset = 0u32;

        if let Some((base, suffix)) = local {
            flags |= 0x1;
            local_base_unicode_offset = link_info.len() as u32;
            link_info.extend(utf16_z_bytes(base));
            suffix_unicode_offset = link_info.len() as u32;
            link_info.extend(utf16_z_bytes(suffix));
        }

        if let Some((net_name, suffix)) = network {
            flags |= 0x2;
            network_offset = link_info.len() as u32;
            let mut network_block = vec![0u8; 0x18];
            write_u32(&mut network_block, 4, 0x2);
            write_u32(&mut network_block, 8, 0x18);
            write_u32(&mut network_block, 12, 0);
            write_u32(&mut network_block, 16, 0);
            write_u32(&mut network_block, 20, 0x18);
            network_block.extend(utf16_z_bytes(net_name));
            let network_size = network_block.len() as u32;
            write_u32(&mut network_block, 0, network_size);
            link_info.extend(network_block);

            suffix_unicode_offset = link_info.len() as u32;
            link_info.extend(utf16_z_bytes(suffix));
        }

        let link_info_size = link_info.len() as u32;
        write_u32(&mut link_info, 0, link_info_size);
        write_u32(&mut link_info, 4, 0x24);
        write_u32(&mut link_info, 8, flags);
        write_u32(&mut link_info, 16, local_base_offset);
        write_u32(&mut link_info, 20, network_offset);
        write_u32(&mut link_info, 24, suffix_offset);
        write_u32(&mut link_info, 28, local_base_unicode_offset);
        write_u32(&mut link_info, 32, suffix_unicode_offset);

        let mut lnk = vec![0u8; 0x4c];
        write_u32(&mut lnk, 0, 0x4c);
        lnk[4..20].copy_from_slice(&[
            0x01, 0x14, 0x02, 0x00, 0x00, 0x00, 0x00, 0x00, 0xC0, 0x00, 0x00, 0x00, 0x00, 0x00,
            0x00, 0x46,
        ]);
        let mut shell_flags = 0x2u32 | 0x80;
        if relative_path.is_some() {
            shell_flags |= 0x8;
        }
        write_u32(&mut lnk, 0x14, shell_flags);
        lnk.extend(link_info);
        if let Some(relative_path) = relative_path {
            append_lnk_string(&mut lnk, relative_path);
        }
        lnk
    }

    fn append_lnk_string(data: &mut Vec<u8>, value: &str) {
        write_u16_to_vec(data, value.encode_utf16().count() as u16);
        data.extend(utf16_bytes(value));
    }

    fn utf16_bytes(value: &str) -> Vec<u8> {
        value.encode_utf16().flat_map(u16::to_le_bytes).collect()
    }

    fn utf16_z_bytes(value: &str) -> Vec<u8> {
        value
            .encode_utf16()
            .chain(iter::once(0))
            .flat_map(u16::to_le_bytes)
            .collect()
    }

    fn write_u16(data: &mut [u8], offset: usize, value: u16) {
        data[offset..offset + 2].copy_from_slice(&value.to_le_bytes());
    }

    fn write_u32(data: &mut [u8], offset: usize, value: u32) {
        data[offset..offset + 4].copy_from_slice(&value.to_le_bytes());
    }

    fn write_u64(data: &mut [u8], offset: usize, value: u64) {
        data[offset..offset + 8].copy_from_slice(&value.to_le_bytes());
    }

    fn write_i32(data: &mut [u8], offset: usize, value: i32) {
        data[offset..offset + 4].copy_from_slice(&value.to_le_bytes());
    }

    fn write_i64(data: &mut [u8], offset: usize, value: i64) {
        data[offset..offset + 8].copy_from_slice(&value.to_le_bytes());
    }

    fn write_u16_to_vec(data: &mut Vec<u8>, value: u16) {
        data.extend(value.to_le_bytes());
    }
}
