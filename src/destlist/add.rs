//! Direct DestList v4/v6 creation and folder-usage updates.
//!
//! [`rewrite_add_entry_bytes`] and [`rewrite_folder_usage_bytes`] are
//! byte-level staging operations behind `DestListEditSession` in
//! `destlist/edit.rs`. Both accept the editor states permitted by
//! `destlist::validation::validate_editor_input`, update the DestList header
//! and entry table for one path, and rewrite only the affected CFB streams
//! while preserving unrelated streams and storages.
//!
//! Creation behavior follows the observed Explorer v4/v6 writers:
//! - [`AddMode::RecentFile`] inserts a rank `-1` entry, applies native
//!   `AddPoints` score decay, score-counter recomputation, and low-score
//!   maintenance, advances the action counter by two (plus any pruned entries),
//!   and records the new entry id and score counter.
//! - [`AddMode::FrequentFolder`] inserts an unpinned rank `0` entry and shifts
//!   only nonnegative unpinned ranks; pinned ranks stay unchanged.
//! - [`AddMode::PinnedFrequentFolder`] appends to the pinned group using the
//!   current pinned count as pin order, without shifting ranks or adding usage.
//! - [`AddMode::FolderUsage`] updates an existing folder's score, FILETIME,
//!   count, checksum, score counter, and action counter, coalescing visits
//!   within 30 seconds. As observed in Explorer's `AddPoints` /
//!   `ExplorerSwapBuffer` path, that update moves the entry to the front of the
//!   raw stream and rewrites ranks (up to four unpinned entries by unsigned
//!   rank, then remaining entries by descending score). A missing folder is
//!   created through [`rewrite_add_entry_bytes`] and participates in the same
//!   score selection and rank normalization. Its action counter advances by two,
//!   matching `SHAddToRecentDocs` parent-folder usage.
//!   At the observed total-score threshold of 150, usage scales existing scores
//!   before adding a point and recomputes the counter in raw entry order.
//!   When the action counter is a multiple of 20, usage also prunes low-score
//!   unpinned and visible entries after the first 20, matching
//!   `_DecayAndAddPoints` in Windows 11 25H2. Adding an entry to a full
//!   2000-entry table first prunes visible unpinned entries above index 1000,
//!   matching `AddItem` in Windows 10 22H2 and Windows 11 25H2. A hidden target
//!   (`reserved_78` low byte nonzero) is ignored before coalescing. The first
//!   usage in an uninitialized list retains rank -1. An initialized empty list
//!   already participates in rank normalization.
//!
//! Uninitialized files choose the platform default version: v6 on Windows 11
//! build 22000 and later, v4 otherwise. V6 rewrites create the observed
//! four-byte zero `DestListPropertyStore` stream when it is absent. Recent
//! `.lnk` data is serialized in memory by [`prepare_recent_links`] before
//! replacement. The committing thread applies link effects under the write guard.

use std::io::{Cursor, Write};
use std::path::{Path, PathBuf};
use std::time::SystemTime;

use windows::Win32::Foundation::{PROPERTYKEY, VARIANT_BOOL};
use windows::Win32::System::Com::StructuredStorage::{
    CreateStreamOnHGlobal, PROPVARIANT, PROPVARIANT_0, PROPVARIANT_0_0, PROPVARIANT_0_0_0,
};
use windows::Win32::System::Com::{
    CLSCTX_INPROC_SERVER, CoCreateInstance, IPersistStream, IStream, STREAM_SEEK_SET,
};
use windows::Win32::System::Variant::VT_BOOL;
use windows::Win32::UI::Shell::{IShellLinkDataList, IShellLinkW, SHChangeNotify, ShellLink};
use windows::Win32::UI::Shell::{SHCNE_ASSOCCHANGED, SHCNF_IDLIST};
use windows::Win32::UI::WindowsAndMessaging::SW_SHOWNORMAL;
use windows::core::{GUID, Interface, PCWSTR};

use crate::destlist::parser::{
    AutomaticDestinations, DEST_LIST_PROPERTY_STORE_STREAM, DestListEntry, DestListKind,
    MAX_DEST_LIST_ENTRY_COUNT, dest_list_entry_checksum, parse_bytes_with_kind,
};
use crate::error::WincentError;
use crate::platform::path::{PathComparisonCache, path_to_absolute_shell_string};
use crate::platform::windows::get_windows_recent_folder;
use crate::recent_links::resolve_lnk_target;
use crate::shell::thread::run_on_sta_thread;
use crate::{QuickAccess, WincentResult};

const DEST_LIST_HEADER_LEN: usize = 0x20;
const ENTRY_COUNT_OFFSET: usize = 0x04;
const PINNED_COUNT_OFFSET: usize = 0x08;
const SCORE_COUNTER_OFFSET: usize = 0x0c;
const LAST_ENTRY_ID_OFFSET: usize = 0x10;
const ACTION_COUNT_OFFSET: usize = 0x18;
const ENTRY_FIXED_LEN: usize = 0x82;
const RECENT_LINK_FLAGS: u32 = 0x0020_009b;
const DESTLIST_LINK_FLAGS: u32 = 0x00a0_0000;
const PKEY_APP_USER_MODEL_IS_DEST_LIST_LINK: PROPERTYKEY = PROPERTYKEY {
    fmtid: GUID::from_u128(0x9f4c2855_9f79_4b39_a8d0_e1d42de1d5f3),
    pid: 7,
};
/// Explorer coalesces visits to the same parent folder within 30 seconds
/// (`CAutoDestList::s_uldebounceTime` is `0x11E1A300` ticks in observed
/// Windows 10 1809/22H2 and Windows 11 25H2 builds).
const FOLDER_USAGE_COALESCE_WINDOW: u64 = 30 * 10_000_000;

/// Default value of Explorer's `MFU\UnpinnedDisplayCap` registry setting,
/// used by `CAutoDestList::SortBySwapBuffer` when the value is absent.
/// Windows 11 25H2 also stores `UnpinnedDisplayCap=4` in HKLM.
const UNPINNED_DISPLAY_CAP_DEFAULT: usize = 4;

/// Observed default `CAutoDestListParser::s_decayThreshold` on Windows 10 22H2
/// and `DecayThreshold=150` in the Windows 11 25H2 registry configuration.
const FOLDER_USAGE_DECAY_THRESHOLD: f32 = 150.0;

/// `_DecayAndAddPoints` only performs low-score maintenance when the action
/// counter is a multiple of this value.
const LOW_SCORE_PRUNE_ACTION_STRIDE: u64 = 20;

/// `_DecayAndAddPoints` keeps the first 20 low-score unpinned visible entries
/// and removes later candidates when the action-counter stride matches.
const LOW_SCORE_PRUNE_KEEP: usize = 20;

/// `_DecayAndAddPoints` treats unpinned visible scores below `0.1` as
/// low-score maintenance candidates.
const LOW_SCORE_PRUNE_THRESHOLD: f32 = 0.1;

/// `AddItem` removes unpinned visible entries above index 1000 when the table
/// has reached the 2000-entry header limit.
const ADD_OVERFLOW_PRUNE_INDEX: usize = 1000;

/// Kind of entry or usage record staged by this module.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(super) enum AddMode {
    /// New Recent Files entry with a fresh numeric Shell Link payload.
    RecentFile,
    /// New visible unpinned Frequent Folders entry at rank `0`.
    FrequentFolder,
    /// New pinned Frequent Folders entry appended to the pin group.
    PinnedFrequentFolder,
    /// Increment or create usage for a parent folder in Frequent Folders.
    FolderUsage,
}

impl AddMode {
    /// Returns the DestList kind this mode can be applied to.
    pub(super) const fn dest_list_kind(self) -> DestListKind {
        match self {
            Self::RecentFile => DestListKind::RecentFiles,
            Self::FrequentFolder | Self::PinnedFrequentFolder | Self::FolderUsage => {
                DestListKind::FrequentFolders
            }
        }
    }
}

/// Stages a new DestList entry plus its numeric Shell Link stream bytes.
///
/// Rejects a target that already exists under normalized path comparison,
/// wrong target file/directory types, and mismatched `kind`/`mode` pairs.
pub(super) fn rewrite_add_entry_bytes(
    original: Vec<u8>,
    kind: DestListKind,
    qa_type: QuickAccess,
    target_path: &str,
    timeout: std::time::Duration,
    mode: AddMode,
) -> WincentResult<Vec<u8>> {
    if kind != mode.dest_list_kind() {
        return Err(WincentError::InvalidArgument(
            "add mode does not match the DestList kind".to_string(),
        ));
    }
    let target = Path::new(target_path);
    if !target.exists() {
        return Err(WincentError::invalid_path(
            target_path,
            "Path does not exist",
        ));
    }
    if qa_type == QuickAccess::RecentFiles && !target.is_file() {
        return Err(WincentError::invalid_path(
            target_path,
            "Expected a file path",
        ));
    }
    if qa_type == QuickAccess::FrequentFolders && !target.is_dir() {
        return Err(WincentError::invalid_path(
            target_path,
            "Expected a directory path",
        ));
    }

    let parsed = parse_bytes_with_kind(original.clone(), kind)?;
    super::validation::validate_editor_input(&parsed, kind)?;
    let mut path_comparisons = PathComparisonCache::default();
    if parsed.dest_list().entries().iter().any(|entry| {
        path_comparisons.paths_equal(entry.path(), target_path)
            || path_comparisons.paths_equal(entry.raw_path(), target_path)
    }) {
        return Err(WincentError::already_exists(target_path, qa_type));
    }
    let (original, parsed) = if parsed.dest_list().entries().len() >= MAX_DEST_LIST_ENTRY_COUNT {
        prune_add_item_overflow(original, parsed, kind)?
    } else {
        (original, parsed)
    };

    let version = if parsed.dest_list().version() == 0 {
        default_dest_list_version()?
    } else {
        parsed.dest_list().version()
    };
    let entry_id = next_entry_id(&parsed, version)?;
    let shell_link_payload = create_dest_list_shell_link(target_path, timeout)?;
    let old_dest_list = parsed
        .cfb_info()
        .stream("DestList")
        .map_or_else(Vec::new, |stream| stream.data().to_vec());
    let built = build_dest_list_with_removed_streams(
        parsed.dest_list().entries(),
        &old_dest_list,
        target_path,
        &shell_link_payload,
        kind,
        version,
        entry_id,
        mode,
    )?;
    let rewritten = replace_cfb_streams(
        original,
        &built.dest_list_bytes,
        &built.stream_name,
        &shell_link_payload,
        version,
        &built.removed_stream_names,
    )?;
    validate_rewritten(&rewritten, kind, target_path, &built.stream_name, mode)?;
    Ok(rewritten)
}

/// Records one parent-folder visit in staged Frequent Folders bytes.
///
/// Existing entries are coalesced within [`FOLDER_USAGE_COALESCE_WINDOW`];
/// missing entries are created through [`rewrite_add_entry_bytes`] using
/// [`AddMode::FolderUsage`].
pub(super) fn rewrite_folder_usage_bytes(
    original: Vec<u8>,
    target_path: &str,
    timeout: std::time::Duration,
) -> WincentResult<Vec<u8>> {
    let kind = DestListKind::FrequentFolders;
    let parsed = parse_bytes_with_kind(original.clone(), kind)?;
    super::validation::validate_editor_input(&parsed, kind)?;
    let mut path_comparisons = PathComparisonCache::default();
    let matching = parsed.dest_list().entries().iter().find(|entry| {
        path_comparisons.paths_equal(entry.path(), target_path)
            || path_comparisons.paths_equal(entry.raw_path(), target_path)
    });
    let Some(existing) = matching else {
        return rewrite_add_entry_bytes(
            original,
            kind,
            QuickAccess::FrequentFolders,
            target_path,
            timeout,
            AddMode::FolderUsage,
        );
    };
    // AddPoints returns early for a hidden entry before checking the bounce
    // window or mutating scores, counts, ranks, or counters.
    if existing.hide().unwrap_or(0) & 0xff != 0 {
        return Ok(original);
    }
    let now = current_filetime();
    // Explorer coalesces nearby visits to the same parent folder.
    if !should_record_folder_usage(existing.last_access_filetime(), now) {
        return Ok(original);
    }
    rewrite_existing_folder_usage_bytes(original, &parsed, existing, now)
}

/// Applies Explorer's `AddItem` overflow cleanup when the table is at 2000.
fn prune_add_item_overflow(
    original: Vec<u8>,
    parsed: AutomaticDestinations,
    kind: DestListKind,
) -> WincentResult<(Vec<u8>, AutomaticDestinations)> {
    let entries = parsed.dest_list().entries();
    let old_dest_list = parsed
        .cfb_info()
        .stream("DestList")
        .ok_or_else(|| WincentError::DestListParse("missing DestList stream".to_string()))?
        .data();
    let removed_indices: Vec<usize> = (ADD_OVERFLOW_PRUNE_INDEX + 1..entries.len())
        .filter(|&index| {
            let entry = &entries[index];
            !entry.is_pinned() && entry.hide().unwrap_or(0) & 0xff == 0
        })
        .collect();
    if removed_indices.is_empty() {
        return Err(WincentError::DestListParse(format!(
            "DestList entry count limit of {MAX_DEST_LIST_ENTRY_COUNT} reached"
        )));
    }

    let mut counter = read_u32(old_dest_list, SCORE_COUNTER_OFFSET).map(f32::from_bits)?;
    let mut removed_stream_names = Vec::new();
    for &index in removed_indices.iter().rev() {
        counter -= entries[index].score();
        removed_stream_names.push(entries[index].stream_name().to_string());
    }
    let removed_count = u32::try_from(removed_indices.len())
        .map_err(|_| WincentError::DestListParse("removal count overflow".to_string()))?;

    let mut dest_list_bytes = Vec::with_capacity(old_dest_list.len());
    dest_list_bytes.extend_from_slice(&old_dest_list[..DEST_LIST_HEADER_LEN]);
    for (index, entry) in entries.iter().enumerate() {
        if removed_indices.contains(&index) {
            continue;
        }
        let end = entry
            .entry_offset()
            .checked_add(entry.entry_len())
            .ok_or_else(|| {
                WincentError::DestListParse("Frequent Folder entry range overflow".to_string())
            })?;
        dest_list_bytes.extend_from_slice(
            old_dest_list
                .get(entry.entry_offset()..end)
                .ok_or_else(|| {
                    WincentError::DestListParse(
                        "Frequent Folder entry range exceeds DestList stream".to_string(),
                    )
                })?,
        );
    }
    let old_count = read_u32(old_dest_list, ENTRY_COUNT_OFFSET)?;
    write_u32(
        &mut dest_list_bytes,
        ENTRY_COUNT_OFFSET,
        old_count
            .checked_sub(removed_count)
            .ok_or_else(|| WincentError::DestListParse("entry count underflow".to_string()))?,
    )?;
    write_u32(
        &mut dest_list_bytes,
        SCORE_COUNTER_OFFSET,
        counter.to_bits(),
    )?;
    let old_action = read_u64(old_dest_list, ACTION_COUNT_OFFSET)?;
    write_u64(
        &mut dest_list_bytes,
        ACTION_COUNT_OFFSET,
        old_action
            .checked_add(u64::from(removed_count))
            .ok_or_else(|| WincentError::DestListParse("action count overflow".to_string()))?,
    )?;
    let rewritten = super::cfb::replace_stream_and_remove_streams(
        original,
        "/DestList",
        &dest_list_bytes,
        &unique_stream_names(&removed_stream_names),
    )?;
    let pruned = parse_bytes_with_kind(rewritten.clone(), kind)?;
    super::validation::validate_writer_input(&pruned, kind)?;
    Ok((rewritten, pruned))
}

/// Returns stream names de-duplicated with ASCII case-insensitive matching.
fn unique_stream_names(names: &[String]) -> Vec<String> {
    let mut unique = Vec::new();
    for name in names {
        if !unique
            .iter()
            .any(|existing: &String| existing.eq_ignore_ascii_case(name))
        {
            unique.push(name.clone());
        }
    }
    unique
}

/// Applies an existing-parent usage update using the observed 22H2
/// `CAutoDestList::AddPoints` layout.
///
/// The target entry is updated in place, moved to the front of the raw stream
/// (`_MakeEntryMostRecent`), and all ranks are rewritten using
/// `ExplorerSwapBuffer` / `SortBySwapBuffer`: the first
/// [`UNPINNED_DISPLAY_CAP_DEFAULT`] unpinned entries from the score-sorted list
/// are ordered by unsigned rank (legacy negative ranks last), followed by all
/// remaining entries in descending score order, with raw order breaking ties.
fn rewrite_existing_folder_usage_bytes(
    original: Vec<u8>,
    parsed: &AutomaticDestinations,
    existing: &DestListEntry,
    now: u64,
) -> WincentResult<Vec<u8>> {
    let kind = DestListKind::FrequentFolders;
    let old_dest_list = parsed
        .cfb_info()
        .stream("DestList")
        .ok_or_else(|| WincentError::DestListParse("missing DestList stream".to_string()))?
        .data();
    let entries = parsed.dest_list().entries();
    let target_index = entries
        .iter()
        .position(|entry| entry.entry_offset() == existing.entry_offset())
        .ok_or_else(|| {
            WincentError::DestListParse("updated folder usage entry is missing".to_string())
        })?;
    let mut raw_entries = Vec::with_capacity(entries.len());
    for entry in entries {
        let end = entry
            .entry_offset()
            .checked_add(entry.entry_len())
            .ok_or_else(|| {
                WincentError::DestListParse("Frequent Folder entry range overflow".to_string())
            })?;
        raw_entries.push(
            old_dest_list
                .get(entry.entry_offset()..end)
                .ok_or_else(|| {
                    WincentError::DestListParse(
                        "Frequent Folder entry range exceeds DestList stream".to_string(),
                    )
                })?
                .to_vec(),
        );
    }
    // _MakeEntryMostRecent runs before _DecayAndAddPoints. Preserve that order
    // for scalar f32 accumulation, including pinned scores.
    let usage_indices: Vec<_> = std::iter::once(target_index)
        .chain((0..entries.len()).filter(|&index| index != target_index))
        .collect();
    let score_inputs: Vec<_> = usage_indices
        .iter()
        .map(|&index| entries[index].score())
        .collect();
    let pinned: Vec<_> = usage_indices
        .iter()
        .map(|&index| entries[index].is_pinned())
        .collect();
    let hidden: Vec<_> = usage_indices
        .iter()
        .map(|&index| entries[index].hide().unwrap_or(0) & 0xff != 0)
        .collect();
    let old_counter = f32::from_bits(read_u32(old_dest_list, SCORE_COUNTER_OFFSET)?);
    let old_action = read_u64(old_dest_list, ACTION_COUNT_OFFSET)?;
    let decayed = decay_and_add_scores(
        old_counter,
        1.0,
        old_action,
        &score_inputs,
        &pinned,
        &hidden,
    );
    let mut removed_flags = vec![false; entries.len()];
    for &usage_position in &decayed.removed {
        removed_flags[usage_indices[usage_position]] = true;
    }
    if removed_flags[target_index] {
        return Err(WincentError::DestListParse(
            "folder usage target was selected for overflow pruning".to_string(),
        ));
    }
    let mut updated_scores = vec![0.0; entries.len()];
    for (usage_position, &index) in usage_indices.iter().enumerate() {
        if removed_flags[index] {
            continue;
        }
        let score = decayed.scores[usage_position];
        updated_scores[index] = score;
        write_u32(&mut raw_entries[index], 0x60, score.to_bits())?;
    }
    let target_count = existing
        .count()
        .checked_add(1)
        .ok_or_else(|| WincentError::DestListParse("folder access count overflow".to_string()))?;
    let target_raw = raw_entries.get_mut(target_index).ok_or_else(|| {
        WincentError::DestListParse("updated folder usage entry is missing".to_string())
    })?;
    write_u64(target_raw, 0x64, now)?;
    write_u32(target_raw, 0x74, target_count)?;

    let ordered_indices: Vec<_> = usage_indices
        .iter()
        .copied()
        .filter(|&index| !removed_flags[index])
        .collect();
    let rank_inputs: Vec<_> = ordered_indices
        .iter()
        .enumerate()
        .map(|(position, &index)| {
            (
                updated_scores[index],
                entries[index].is_pinned(),
                entries[index].rank(),
                position,
            )
        })
        .collect();
    let final_order = folder_usage_order(&rank_inputs);
    for (rank, rank_index) in final_order.into_iter().enumerate() {
        let rank = i32::try_from(rank).map_err(|_| {
            WincentError::DestListParse("Frequent Folder rank overflow".to_string())
        })?;
        let index = ordered_indices[rank_index];
        let raw = raw_entries.get_mut(index).ok_or_else(|| {
            WincentError::DestListParse("missing Frequent Folder entry".to_string())
        })?;
        write_i32(raw, 0x70, rank)?;
    }
    for &index in &ordered_indices {
        let raw = raw_entries.get_mut(index).ok_or_else(|| {
            WincentError::DestListParse("missing Frequent Folder entry".to_string())
        })?;
        let crc = entry_crc64(raw)?;
        write_u64(raw, 0, crc)?;
    }

    let mut dest_list_bytes = Vec::with_capacity(old_dest_list.len());
    dest_list_bytes.extend_from_slice(&old_dest_list[..DEST_LIST_HEADER_LEN]);
    for &index in &ordered_indices {
        dest_list_bytes.extend_from_slice(raw_entries.get(index).ok_or_else(|| {
            WincentError::DestListParse("missing Frequent Folder entry".to_string())
        })?);
    }
    write_u32(
        &mut dest_list_bytes,
        ENTRY_COUNT_OFFSET,
        u32::try_from(ordered_indices.len())
            .map_err(|_| WincentError::DestListParse("entry count overflow".to_string()))?,
    )?;
    write_u32(
        &mut dest_list_bytes,
        SCORE_COUNTER_OFFSET,
        decayed.counter.to_bits(),
    )?;
    let removed_count = u64::try_from(decayed.removed.len())
        .map_err(|_| WincentError::DestListParse("removal count overflow".to_string()))?;
    let action = old_action
        .checked_add(1)
        .and_then(|value| value.checked_add(removed_count))
        .ok_or_else(|| WincentError::DestListParse("action count overflow".to_string()))?;
    write_u64(&mut dest_list_bytes, ACTION_COUNT_OFFSET, action)?;
    let removed_streams: Vec<_> = removed_flags
        .iter()
        .enumerate()
        .filter(|(_, removed)| **removed)
        .map(|(index, _)| entries[index].stream_name().to_string())
        .collect();
    let rewritten = super::cfb::replace_stream_and_remove_streams(
        original,
        "/DestList",
        &dest_list_bytes,
        &unique_stream_names(&removed_streams),
    )?;
    let checked = parse_bytes_with_kind(rewritten.clone(), kind)?;
    super::validation::validate_writer_input(&checked, kind)?;
    Ok(rewritten)
}

/// Returns whether `now` is outside the folder-usage coalescing window.
fn should_record_folder_usage(last_visit: Option<u64>, now: u64) -> bool {
    last_visit.is_none_or(|last| now.saturating_sub(last) >= FOLDER_USAGE_COALESCE_WINDOW)
}

/// Result of Explorer's `_DecayAndAddPoints` score loop.
#[derive(Debug)]
struct UsageDecayOutcome {
    counter: f32,
    scores: Vec<f32>,
    removed: Vec<usize>,
}

/// Updates scores in native raw order with the visited entry first and applies
/// `_DecayAndAddPoints` low-score pruning.
///
/// The native loop prunes unpinned, visible (`reserved_78` low byte zero)
/// entries with scores below 0.1 after the first 20 candidates when the action
/// counter is a multiple of 20. Each `RemoveMatchingEntry` removal advances the
/// action counter, so subsequent candidates in the same loop no longer match
/// the modulus until another operation starts at the stride boundary.
fn decay_and_add_scores(
    old_counter: f32,
    point: f32,
    action_count: u64,
    scores: &[f32],
    pinned: &[bool],
    hidden: &[bool],
) -> UsageDecayOutcome {
    debug_assert_eq!(scores.len(), pinned.len());
    debug_assert_eq!(scores.len(), hidden.len());
    let decay = old_counter + point > FOLDER_USAGE_DECAY_THRESHOLD;
    let factor = if old_counter > FOLDER_USAGE_DECAY_THRESHOLD - point {
        (FOLDER_USAGE_DECAY_THRESHOLD - point) / old_counter
    } else {
        1.0
    };
    let mut result_scores = scores.to_vec();
    let mut removed = Vec::new();
    let mut counter = 0.0_f32;
    let mut low_score_count = 0_usize;
    let mut action = action_count as u32;
    for index in 0..result_scores.len() {
        let low_score =
            !pinned[index] && !hidden[index] && result_scores[index] < LOW_SCORE_PRUNE_THRESHOLD;
        if low_score && u64::from(action) % LOW_SCORE_PRUNE_ACTION_STRIDE == 0 {
            low_score_count += 1;
            if low_score_count > LOW_SCORE_PRUNE_KEEP {
                removed.push(index);
                action = action.wrapping_add(1);
                continue;
            }
        }
        if decay {
            result_scores[index] *= factor;
        }
        counter += result_scores[index];
    }
    if let Some(target) = result_scores.first_mut() {
        *target += point;
    }
    counter += point;
    UsageDecayOutcome {
        counter,
        scores: result_scores,
        removed,
    }
}

/// Updates scores in native raw order with the visited entry first.
/// New entries participate with an initial score of zero. The native writer
/// recomputes the counter even when no scaling is required.
#[cfg(test)]
fn add_folder_usage_point(old_counter: f32, scores: &mut [f32]) -> f32 {
    let pinned = vec![false; scores.len()];
    let hidden = vec![false; scores.len()];
    let outcome = decay_and_add_scores(old_counter, 1.0, 1, scores, &pinned, &hidden);
    scores.copy_from_slice(&outcome.scores);
    outcome.counter
}

/// Creates or updates the standalone Recent `.lnk` shortcuts for `target_path`.
///
/// Recent Files additions also ensure a link to the parent directory, matching
/// Explorer's paired frequent-folder record. Frequent Folders additions create
/// a directory link; pinned entries skip link creation during commit.
#[cfg(test)]
pub(crate) fn create_recent_links(
    target_path: &str,
    kind: DestListKind,
    timeout: std::time::Duration,
) -> WincentResult<()> {
    prepare_recent_links(target_path, kind, timeout)?.write()
}

/// Serialized shortcuts prepared before replacing a backing file.
pub(super) struct RecentLinkPlan {
    folder: PathBuf,
    links: Vec<(String, String, Vec<u8>)>,
}

impl RecentLinkPlan {
    /// Writes links under the caller's direct-write guard.
    pub(super) fn write(self) -> WincentResult<()> {
        for (stem, target, bytes) in self.links {
            // Resolve names after each write, so equal stems receive (2), (3), etc.
            let path = choose_link_path(&self.folder, &stem, &target)?;
            std::fs::write(path, bytes)?;
        }
        Ok(())
    }
}

/// Validates and serializes all link effects without changing live shortcuts.
///
/// A timed-out STA worker can finish serialization later, but cannot write or
/// overwrite a link after the committing caller releases its guard.
pub(super) fn prepare_recent_links(
    target_path: &str,
    kind: DestListKind,
    timeout: std::time::Duration,
) -> WincentResult<RecentLinkPlan> {
    let target_path = prepare_add_path(Path::new(target_path), kind)?;
    let target_path = target_path.as_str();
    let target = Path::new(target_path);
    let mut plan = RecentLinkPlan {
        folder: PathBuf::from(get_windows_recent_folder()?),
        links: Vec::new(),
    };
    if kind == DestListKind::RecentFiles {
        let file_name = target
            .file_stem()
            .ok_or_else(|| WincentError::InvalidArgument("target has no file stem".to_string()))?;
        let parent = target.parent().ok_or_else(|| {
            WincentError::InvalidArgument("target has no parent directory".to_string())
        })?;
        let parent_name = parent.file_name().ok_or_else(|| {
            WincentError::InvalidArgument("target parent has no name".to_string())
        })?;
        plan.links.push((
            file_name.to_string_lossy().into_owned(),
            target_path.to_string(),
            serialize_recent_link(target_path, parent.to_string_lossy().as_ref(), timeout)?,
        ));
        plan.links.push((
            parent_name.to_string_lossy().into_owned(),
            parent.to_string_lossy().into_owned(),
            serialize_recent_link(parent.to_string_lossy().as_ref(), "", timeout)?,
        ));
    } else {
        let folder_name = target.file_name().ok_or_else(|| {
            WincentError::InvalidArgument("target directory has no name".to_string())
        })?;
        plan.links.push((
            folder_name.to_string_lossy().into_owned(),
            target_path.to_string(),
            serialize_recent_link(target_path, "", timeout)?,
        ));
    }
    Ok(plan)
}

/// Resolves a real add target and checks all names needed by its shortcut effects.
pub(super) fn prepare_add_path(path: &Path, kind: DestListKind) -> WincentResult<String> {
    let absolute = path_to_absolute_shell_string(path)?;
    let target = Path::new(&absolute);
    let valid_names = match kind {
        DestListKind::RecentFiles => {
            target.file_stem().is_some() && target.parent().and_then(Path::file_name).is_some()
        }
        DestListKind::FrequentFolders => target.file_name().is_some(),
        DestListKind::Unknown => false,
    };
    if !valid_names {
        return Err(WincentError::invalid_path(
            target,
            "Direct additions require a named target and a named parent for Recent files",
        ));
    }
    Ok(absolute)
}

/// Notifies Shell clients that file associations/shortcut state changed.
pub(super) fn notify_shell_change() {
    unsafe {
        // SAFETY: SHChangeNotify accepts null item pointers for ASSOCCHANGED and does not
        // retain them after the synchronous call.
        SHChangeNotify(SHCNE_ASSOCCHANGED, SHCNF_IDLIST, None, None);
    }
}

/// Chooses the first reusable or available `{stem}.lnk` name in Recent.
///
/// An existing link that already resolves to `target_path` is reused. An
/// unreadable existing candidate is an error rather than a reason to try the
/// next suffix, so creation never silently duplicates an unknown link.
fn choose_link_path(recent_folder: &Path, stem: &str, target_path: &str) -> WincentResult<PathBuf> {
    let mut path_comparisons = PathComparisonCache::default();
    for suffix in 1..=u32::MAX {
        let name = if suffix == 1 {
            format!("{stem}.lnk")
        } else {
            format!("{stem} ({suffix}).lnk")
        };
        let candidate = recent_folder.join(name);
        if !candidate.exists() {
            return Ok(candidate);
        }
        if resolve_lnk_target(&candidate)?
            .as_deref()
            .is_some_and(|existing| path_comparisons.paths_equal(existing, target_path))
        {
            return Ok(candidate);
        }
    }
    Err(WincentError::SystemError(format!(
        "could not allocate a Recent shortcut name for {target_path}"
    )))
}

/// Selects the next 64-bit entry id and matching numeric stream suffix.
///
/// V4 initialization restarts at id 1, overwriting an orphan stream named `1`
/// as observed in Explorer. Other orphan streams remain untouched.
/// The search starts above both the header's last entry id and every parsed
/// entry id for initialized lists, then skips names already present in the CFB.
fn next_entry_id(parsed: &AutomaticDestinations, writer_version: u32) -> WincentResult<u64> {
    if writer_version == 4 && parsed.dest_list().is_uninitialized() {
        return Ok(1);
    }
    let mut id = parsed
        .dest_list()
        .last_entry_id()
        .max(
            parsed
                .dest_list()
                .entries()
                .iter()
                .map(DestListEntry::entry_id)
                .max()
                .unwrap_or_default(),
        )
        .checked_add(1)
        .ok_or_else(|| WincentError::DestListParse("entry id overflow".to_string()))?;
    while parsed
        .cfb_info()
        .stream(&format!("{:x}", id as u32))
        .is_some()
    {
        id = id
            .checked_add(1)
            .ok_or_else(|| WincentError::DestListParse("entry id overflow".to_string()))?;
    }
    Ok(id)
}

/// Reparses rewritten bytes and checks writer validity plus target visibility.
fn validate_rewritten(
    rewritten: &[u8],
    kind: DestListKind,
    target_path: &str,
    stream_name: &str,
    mode: AddMode,
) -> WincentResult<()> {
    let parsed = parse_bytes_with_kind(rewritten.to_vec(), kind)?;
    super::validation::validate_writer_input(&parsed, kind)?;
    if parsed.cfb_info().stream(stream_name).is_none() {
        return Err(WincentError::DestListParse(format!(
            "rewritten CFB is missing numeric stream {stream_name}"
        )));
    }
    let candidates = if mode == AddMode::FolderUsage {
        parsed.cfb_entries().to_vec()
    } else {
        parsed.rule_entries()
    };
    let mut path_comparisons = PathComparisonCache::default();
    if !candidates.iter().any(|entry| {
        path_comparisons.paths_equal(entry.path(), target_path)
            || path_comparisons.paths_equal(entry.raw_path(), target_path)
    }) {
        return Err(WincentError::DestListParse(
            "rewritten DestList entry is not visible under the selected list rules".to_string(),
        ));
    }
    Ok(())
}

/// Returns the DestList version Explorer creates on the running Windows build.
fn default_dest_list_version() -> WincentResult<u32> {
    let build = crate::platform::windows::get_windows_version()?.build();
    Ok(dest_list_version_for_build(build))
}

/// Maps a Windows build number to Explorer's default DestList format version.
fn dest_list_version_for_build(build: u32) -> u32 {
    if build >= 22_000 { 6 } else { 4 }
}

/// Output of building a new DestList image.
struct BuiltDestList {
    dest_list_bytes: Vec<u8>,
    stream_name: String,
    removed_stream_names: Vec<String>,
}

/// Builds a new DestList stream image for production callers.
#[allow(clippy::too_many_arguments)]
fn build_dest_list_with_removed_streams(
    entries: &[DestListEntry],
    old_dest_list: &[u8],
    target: &str,
    shell_link_payload: &[u8],
    kind: DestListKind,
    version: u32,
    entry_id: u64,
    mode: AddMode,
) -> WincentResult<BuiltDestList> {
    let mut adjusted = if old_dest_list.is_empty() {
        let mut header = vec![0_u8; DEST_LIST_HEADER_LEN];
        write_u32(&mut header, 0, version)?;
        header
    } else {
        if old_dest_list.len() < DEST_LIST_HEADER_LEN {
            return Err(WincentError::DestListParse(
                "invalid DestList header".to_string(),
            ));
        }
        let persisted_version = read_u32(old_dest_list, 0)?;
        if !matches!(persisted_version, 4 | 6) {
            return Err(WincentError::DestListUnsupportedVersion(persisted_version));
        }
        old_dest_list.to_vec()
    };
    let stream_name = format!("{:x}", entry_id as u32);
    let path_bytes: Vec<u8> = target.encode_utf16().flat_map(u16::to_le_bytes).collect();
    let mut entry = vec![0u8; ENTRY_FIXED_LEN + path_bytes.len() + 4];
    let tracker = tracker_data_block_offset(shell_link_payload).ok_or_else(|| {
        WincentError::DestListParse("numeric Shell Link lacks TrackerDataBlock".to_string())
    })?;
    for (src, dst) in [
        (0x20, 0x08),
        (0x30, 0x18),
        (0x40, 0x28),
        (0x50, 0x38),
        (0x10, 0x48),
    ] {
        entry[dst..dst + 16].copy_from_slice(
            shell_link_payload
                .get(tracker + src..tracker + src + 16)
                .ok_or_else(|| {
                    WincentError::DestListParse("invalid TrackerDataBlock".to_string())
                })?,
        );
    }
    let entry_rank = match mode {
        AddMode::RecentFile | AddMode::PinnedFrequentFolder => -1,
        AddMode::FrequentFolder => 0,
        AddMode::FolderUsage => -1,
    };
    write_u64(&mut entry, 0x58, entry_id)?;
    let (initial_score, initial_count) = match mode {
        AddMode::FrequentFolder => (3.0_f32, 3),
        AddMode::PinnedFrequentFolder => (0.0_f32, 0),
        // AddItem inserts a zero-score placeholder; AddPoints immediately adds
        // one point, increments the count to one, and applies score decay and
        // low-score maintenance on both Recent and FolderUsage paths.
        AddMode::RecentFile | AddMode::FolderUsage => (0.0_f32, 0),
    };
    write_u32(&mut entry, 0x60, initial_score.to_bits())?;
    write_u64(&mut entry, 0x64, current_filetime())?;
    let pin_order = if mode == AddMode::PinnedFrequentFolder {
        Some(
            i32::try_from(read_u32(&adjusted, PINNED_COUNT_OFFSET)?).map_err(|_| {
                WincentError::DestListParse("pinned folder order overflow".to_string())
            })?,
        )
    } else {
        None
    };
    write_i32(&mut entry, 0x6c, pin_order.unwrap_or(-1))?;
    write_i32(&mut entry, 0x70, entry_rank)?;
    write_u32(&mut entry, 0x74, initial_count)?;
    write_u32(&mut entry, 0x78, 0)?;
    write_u32(&mut entry, 0x7c, 0)?;
    let path_chars = u16::try_from(path_bytes.len() / 2)
        .map_err(|_| WincentError::DestListParse("path is too long".to_string()))?;
    entry[0x80..0x82].copy_from_slice(&path_chars.to_le_bytes());
    entry[0x82..0x82 + path_bytes.len()].copy_from_slice(&path_bytes);

    let old_counter = f32::from_bits(read_u32(&adjusted, SCORE_COUNTER_OFFSET)?);
    let old_action = read_u64(&adjusted, ACTION_COUNT_OFFSET)?;
    let mut counter = old_counter + initial_score;
    let mut removed_existing = vec![false; entries.len()];
    let mut removed_stream_names = Vec::new();
    let mut removed_count = 0_u64;
    match mode {
        AddMode::FrequentFolder => {
            for existing in entries {
                // Pinned entries keep their existing rank; only unpinned ranked
                // entries are shifted to make room for the new rank-0 entry.
                if existing.is_pinned() {
                    continue;
                }
                let rank = existing.rank();
                if rank < 0 {
                    continue;
                }
                write_i32(
                    &mut adjusted,
                    existing.entry_offset() + 0x70,
                    rank.checked_add(1).ok_or_else(|| {
                        WincentError::DestListParse("Frequent Folder rank overflow".to_string())
                    })?,
                )?;
                let checksum = entry_crc64(
                    &adjusted
                        [existing.entry_offset()..existing.entry_offset() + existing.entry_len()],
                )?;
                write_u64(&mut adjusted, existing.entry_offset(), checksum)?;
            }
        }
        AddMode::FolderUsage => {
            let mut score_inputs = vec![0.0];
            score_inputs.extend(entries.iter().map(DestListEntry::score));
            let mut pinned = vec![false];
            pinned.extend(entries.iter().map(DestListEntry::is_pinned));
            let mut hidden = vec![false];
            hidden.extend(
                entries
                    .iter()
                    .map(|entry| entry.hide().unwrap_or(0) & 0xff != 0),
            );
            // EnsureItemGetIndex creates the missing entry through AddItem
            // (advancing the action counter once) before AddPoints runs.
            let decayed = decay_and_add_scores(
                old_counter,
                1.0,
                old_action.saturating_add(1),
                &score_inputs,
                &pinned,
                &hidden,
            );
            for &usage_position in &decayed.removed {
                if usage_position == 0 {
                    continue;
                }
                let index = usage_position - 1;
                removed_existing[index] = true;
                removed_stream_names.push(entries[index].stream_name().to_string());
            }
            removed_count = u64::try_from(removed_stream_names.len())
                .map_err(|_| WincentError::DestListParse("removal count overflow".to_string()))?;
            write_u32(&mut entry, 0x60, decayed.scores[0].to_bits())?;
            write_u32(&mut entry, 0x74, 1)?;
            for (index, existing) in entries.iter().enumerate() {
                if removed_existing[index] {
                    continue;
                }
                write_u32(
                    &mut adjusted,
                    existing.entry_offset() + 0x60,
                    decayed.scores[index + 1].to_bits(),
                )?;
            }
            // Explorer checks the parsed version before initializing its first
            // DestList stream. An uninitialized list keeps the initial rank -1.
            if !old_dest_list.is_empty() {
                normalize_folder_usage_ranks(
                    &mut adjusted,
                    entries,
                    &mut entry,
                    &removed_existing,
                    decayed.scores[0],
                )?;
            }
            counter = decayed.counter;
        }
        AddMode::RecentFile => {
            let mut score_inputs = vec![0.0];
            score_inputs.extend(entries.iter().map(DestListEntry::score));
            let mut pinned = vec![false];
            pinned.extend(entries.iter().map(DestListEntry::is_pinned));
            let mut hidden = vec![false];
            hidden.extend(
                entries
                    .iter()
                    .map(|entry| entry.hide().unwrap_or(0) & 0xff != 0),
            );
            let decayed = decay_and_add_scores(
                old_counter,
                1.0,
                old_action,
                &score_inputs,
                &pinned,
                &hidden,
            );
            for &usage_position in &decayed.removed {
                if usage_position == 0 {
                    continue;
                }
                let index = usage_position - 1;
                removed_existing[index] = true;
                removed_stream_names.push(entries[index].stream_name().to_string());
            }
            removed_count = u64::try_from(removed_stream_names.len())
                .map_err(|_| WincentError::DestListParse("removal count overflow".to_string()))?;
            write_u32(&mut entry, 0x60, decayed.scores[0].to_bits())?;
            write_u32(&mut entry, 0x74, 1)?;
            for (index, existing) in entries.iter().enumerate() {
                if removed_existing[index] {
                    continue;
                }
                write_u32(
                    &mut adjusted,
                    existing.entry_offset() + 0x60,
                    decayed.scores[index + 1].to_bits(),
                )?;
                let end = existing
                    .entry_offset()
                    .checked_add(existing.entry_len())
                    .ok_or_else(|| {
                        WincentError::DestListParse("Recent entry range overflow".to_string())
                    })?;
                let checksum =
                    entry_crc64(adjusted.get(existing.entry_offset()..end).ok_or_else(|| {
                        WincentError::DestListParse("Recent entry range exceeds stream".to_string())
                    })?)?;
                write_u64(&mut adjusted, existing.entry_offset(), checksum)?;
            }
            counter = decayed.counter;
        }
        AddMode::PinnedFrequentFolder => {}
    }
    let checksum = entry_crc64(&entry)?;
    write_u64(&mut entry, 0, checksum)?;

    let mut result = Vec::with_capacity(adjusted.len() + entry.len());
    result.extend_from_slice(&adjusted[..DEST_LIST_HEADER_LEN]);
    result.extend_from_slice(&entry);
    if matches!(mode, AddMode::FolderUsage | AddMode::RecentFile) {
        for (index, existing) in entries.iter().enumerate() {
            if removed_existing[index] {
                continue;
            }
            let end = existing
                .entry_offset()
                .checked_add(existing.entry_len())
                .ok_or_else(|| {
                    WincentError::DestListParse("DestList entry range overflow".to_string())
                })?;
            result.extend_from_slice(adjusted.get(existing.entry_offset()..end).ok_or_else(
                || {
                    WincentError::DestListParse(
                        "DestList entry range exceeds DestList stream".to_string(),
                    )
                },
            )?);
        }
    } else {
        result.extend_from_slice(&adjusted[DEST_LIST_HEADER_LEN..]);
    }
    let removed_count_u32 = u32::try_from(removed_count)
        .map_err(|_| WincentError::DestListParse("removal count overflow".to_string()))?;
    write_u32(
        &mut result,
        ENTRY_COUNT_OFFSET,
        read_u32(&adjusted, ENTRY_COUNT_OFFSET)?
            .checked_sub(removed_count_u32)
            .and_then(|count| count.checked_add(1))
            .ok_or_else(|| WincentError::DestListParse("entry count overflow".to_string()))?,
    )?;
    write_u32(&mut result, SCORE_COUNTER_OFFSET, counter.to_bits())?;
    write_u64(&mut result, LAST_ENTRY_ID_OFFSET, entry_id)?;
    let action_increment = match mode {
        AddMode::RecentFile | AddMode::FolderUsage => 2_u64
            .checked_add(removed_count)
            .ok_or_else(|| WincentError::DestListParse("action count overflow".to_string()))?,
        AddMode::FrequentFolder | AddMode::PinnedFrequentFolder => 1_u64,
    };
    write_u64(
        &mut result,
        ACTION_COUNT_OFFSET,
        old_action
            .checked_add(action_increment)
            .ok_or_else(|| WincentError::DestListParse("action count overflow".to_string()))?,
    )?;
    if kind == DestListKind::FrequentFolders {
        let pinned = read_u32(&adjusted, PINNED_COUNT_OFFSET)?;
        write_u32(
            &mut result,
            PINNED_COUNT_OFFSET,
            pinned
                .checked_add(u32::from(mode == AddMode::PinnedFrequentFolder))
                .ok_or_else(|| WincentError::DestListParse("pinned count overflow".to_string()))?,
        )?;
    }
    Ok(BuiltDestList {
        dest_list_bytes: result,
        stream_name,
        removed_stream_names: unique_stream_names(&removed_stream_names),
    })
}

/// Builds a new DestList stream image with one entry inserted at the front.
///
/// Test convenience wrapper; production callers use
/// [`build_dest_list_with_removed_streams`] so pruned numeric streams are
/// removed from the CFB container too.
#[cfg(test)]
#[allow(clippy::too_many_arguments)]
fn build_dest_list(
    entries: &[DestListEntry],
    old_dest_list: &[u8],
    target: &str,
    shell_link_payload: &[u8],
    kind: DestListKind,
    version: u32,
    entry_id: u64,
    mode: AddMode,
) -> WincentResult<(Vec<u8>, String)> {
    let built = build_dest_list_with_removed_streams(
        entries,
        old_dest_list,
        target,
        shell_link_payload,
        kind,
        version,
        entry_id,
        mode,
    )?;
    Ok((built.dest_list_bytes, built.stream_name))
}

/// Sorts ranks with Explorer's unsigned comparison, placing legacy negative
/// ranks after nonnegative ranks.
fn folder_usage_rank_key(rank: i32) -> u32 {
    rank as u32
}

/// Produces ExplorerSwapBuffer order from (score, pinned, rank, raw position).
/// The four highest-scoring unpinned candidates lead in unsigned rank order.
/// All remaining entries follow in descending score order, with raw-order ties.
fn folder_usage_order(entries: &[(f32, bool, i32, usize)]) -> Vec<usize> {
    let mut score_sorted: Vec<_> = (0..entries.len()).collect();
    score_sorted.sort_by(|&left, &right| {
        entries[right]
            .0
            .total_cmp(&entries[left].0)
            .then_with(|| entries[left].3.cmp(&entries[right].3))
    });
    let mut leading: Vec<_> = score_sorted
        .iter()
        .copied()
        .filter(|&index| !entries[index].1)
        .take(UNPINNED_DISPLAY_CAP_DEFAULT)
        .collect();
    leading.sort_by_key(|&index| folder_usage_rank_key(entries[index].2));
    let mut selected = vec![false; entries.len()];
    for &index in &leading {
        selected[index] = true;
    }
    leading.extend(score_sorted.into_iter().filter(|&index| !selected[index]));
    leading
}

/// Applies the same swap-buffer ordering to a new parent and existing entries.
/// A new parent starts unranked at the front of the raw list. It competes for
/// the four leading slots by score, including when more candidates already exist.
fn normalize_folder_usage_ranks(
    adjusted: &mut [u8],
    entries: &[DestListEntry],
    new_entry: &mut [u8],
    removed_existing: &[bool],
    new_score: f32,
) -> WincentResult<()> {
    const NEW_ENTRY: usize = usize::MAX;
    let mut rank_inputs = vec![(new_score, false, -1, 0)];
    let mut targets = vec![NEW_ENTRY];
    let mut raw_position = 1_usize;
    for (index, entry) in entries.iter().enumerate() {
        if removed_existing[index] {
            continue;
        }
        let score = f32::from_bits(read_u32(adjusted, entry.entry_offset() + 0x60)?);
        rank_inputs.push((score, entry.is_pinned(), entry.rank(), raw_position));
        targets.push(index);
        raw_position += 1;
    }
    for (rank, rank_index) in folder_usage_order(&rank_inputs).into_iter().enumerate() {
        let rank = i32::try_from(rank).map_err(|_| {
            WincentError::DestListParse("Frequent Folder rank overflow".to_string())
        })?;
        let target = targets[rank_index];
        if target == NEW_ENTRY {
            write_i32(new_entry, 0x70, rank)?;
            continue;
        }
        let entry = &entries[target];
        let end = entry
            .entry_offset()
            .checked_add(entry.entry_len())
            .ok_or_else(|| {
                WincentError::DestListParse("Frequent Folder entry range overflow".to_string())
            })?;
        if adjusted.get(entry.entry_offset()..end).is_none() {
            return Err(WincentError::DestListParse(
                "Frequent Folder entry range exceeds DestList stream".to_string(),
            ));
        }
        write_i32(adjusted, entry.entry_offset() + 0x70, rank)?;
        let checksum = entry_crc64(&adjusted[entry.entry_offset()..end])?;
        write_u64(adjusted, entry.entry_offset(), checksum)?;
    }
    Ok(())
}

/// Replaces `/DestList` and the numeric stream inside an existing CFB image.
///
/// Unrelated directory entries and streams are preserved. When `version` is 6
/// and the property-store stream is missing, a four-byte zero stream is added
/// as observed in Explorer's Windows 11 writer.
fn replace_cfb_streams(
    original: Vec<u8>,
    dest_list_bytes: &[u8],
    stream_name: &str,
    shell_link_payload: &[u8],
    version: u32,
    removed_stream_names: &[String],
) -> WincentResult<Vec<u8>> {
    let mut compound = ::cfb::CompoundFile::open(Cursor::new(original))
        .map_err(|e| WincentError::DestListParse(format!("failed to open CFB: {e}")))?;
    {
        let mut stream = compound
            .create_stream("/DestList")
            .map_err(|e| WincentError::DestListParse(format!("failed to replace DestList: {e}")))?;
        stream
            .write_all(dest_list_bytes)
            .map_err(WincentError::Io)?;
    }
    {
        let mut stream = compound
            .create_stream(format!("/{stream_name}"))
            .map_err(|e| {
                WincentError::DestListParse(format!("failed to create numeric stream: {e}"))
            })?;
        stream
            .write_all(shell_link_payload)
            .map_err(WincentError::Io)?;
    }
    for removed in removed_stream_names {
        if removed.eq_ignore_ascii_case(stream_name) {
            continue;
        }
        let path = format!("/{removed}");
        if compound.exists(&path) {
            compound.remove_stream(&path).map_err(|error| {
                WincentError::DestListParse(format!(
                    "failed to remove numeric stream {path}: {error}"
                ))
            })?;
        }
    }
    if version == 6 {
        let property_store = format!("/{DEST_LIST_PROPERTY_STORE_STREAM}");
        if !compound.exists(&property_store) {
            // Explorer's Windows 11 v6 writer creates this four-byte zero stream
            // next to the first DestList entry. A v6 CFB without it is parsed but
            // not displayed by the Shell.
            compound
                .create_stream(property_store)
                .map_err(|error| {
                    WincentError::DestListParse(format!(
                        "failed to create {DEST_LIST_PROPERTY_STORE_STREAM}: {error}"
                    ))
                })?
                .write_all(&[0_u8; 4])
                .map_err(WincentError::Io)?;
        }
    }
    compound.flush().map_err(WincentError::Io)?;
    Ok(compound.into_inner().into_inner())
}

/// Serializes a DestList-flavored Shell Link stream for `target`.
///
/// The link uses the observed DestList flags and
/// `PKEY_AppUserModel_IsDestListLink` property so Explorer treats the embedded
/// payload like a Jump List destination.
fn create_dest_list_shell_link(
    target: &str,
    timeout: std::time::Duration,
) -> WincentResult<Vec<u8>> {
    let target = target.to_string();
    run_on_sta_thread(
        move || {
            unsafe {
                // SAFETY: COM is initialized by run_on_sta_thread; CLSID and interface type are valid
                // Shell Link identifiers and the returned object owns its COM reference.
                let link: IShellLinkW = CoCreateInstance(&ShellLink, None, CLSCTX_INPROC_SERVER)
                    .map_err(|error| {
                        WincentError::operation_context("CoCreateInstance ShellLink failed", error)
                    })?;
                let target_wide = wide_null(&target);
                link.SetPath(PCWSTR::from_raw(target_wide.as_ptr()))
                    .map_err(|error| {
                        WincentError::operation_context("IShellLinkW::SetPath failed", error)
                    })?;
                link.SetShowCmd(SW_SHOWNORMAL).map_err(|error| {
                    WincentError::operation_context("IShellLinkW::SetShowCmd failed", error)
                })?;
                let data_list: IShellLinkDataList = link.cast().map_err(|error| {
                    WincentError::operation_context("IShellLinkDataList cast failed", error)
                })?;
                let flags = data_list.GetFlags().map_err(|error| {
                    WincentError::operation_context("IShellLinkDataList::GetFlags failed", error)
                })?;
                data_list
                    .SetFlags(flags | DESTLIST_LINK_FLAGS)
                    .map_err(|error| {
                        WincentError::operation_context(
                            "IShellLinkDataList::SetFlags failed",
                            error,
                        )
                    })?;
                let store: windows::Win32::UI::Shell::PropertiesSystem::IPropertyStore =
                    link.cast().map_err(|error| {
                        WincentError::operation_context("IPropertyStore cast failed", error)
                    })?;
                let value = PROPVARIANT {
                    Anonymous: PROPVARIANT_0 {
                        Anonymous: std::mem::ManuallyDrop::new(PROPVARIANT_0_0 {
                            vt: VT_BOOL,
                            wReserved1: 0,
                            wReserved2: 0,
                            wReserved3: 0,
                            Anonymous: PROPVARIANT_0_0_0 {
                                boolVal: VARIANT_BOOL(-1),
                            },
                        }),
                    },
                };
                store
                    .SetValue(&PKEY_APP_USER_MODEL_IS_DEST_LIST_LINK, &value)
                    .map_err(|error| {
                        WincentError::operation_context("IPropertyStore::SetValue failed", error)
                    })?;
                store.Commit().map_err(|error| {
                    WincentError::operation_context("IPropertyStore::Commit failed", error)
                })?;
                shell_link_bytes(&link)
            }
        },
        timeout,
    )
}

/// Serializes a Shell Link in the current COM apartment without touching live files.
fn shell_link_bytes(link: &IShellLinkW) -> WincentResult<Vec<u8>> {
    // SAFETY: The caller owns a live Shell Link in the initialized current COM
    // apartment. The stream owns its allocation and the read buffer has the
    // checked size passed to Read. No COM interface escapes the apartment.
    unsafe {
        let stream: IStream =
            CreateStreamOnHGlobal(windows::Win32::Foundation::HGLOBAL::default(), true).map_err(
                |error| WincentError::operation_context("CreateStreamOnHGlobal failed", error),
            )?;
        let persist: IPersistStream = link.cast().map_err(|error| {
            WincentError::operation_context("IPersistStream cast failed", error)
        })?;
        persist.Save(&stream, true).map_err(|error| {
            WincentError::operation_context("IPersistStream::Save failed", error)
        })?;
        stream
            .Seek(0, STREAM_SEEK_SET, None)
            .map_err(|error| WincentError::operation_context("IStream::Seek failed", error))?;
        let mut stat = std::mem::zeroed();
        stream
            .Stat(&mut stat, windows::Win32::System::Com::STATFLAG_NONAME)
            .map_err(|error| WincentError::operation_context("IStream::Stat failed", error))?;
        let len = u32::try_from(stat.cbSize)
            .map_err(|_| WincentError::DestListParse("Shell Link stream too large".to_string()))?;
        let mut bytes = vec![0u8; len as usize];
        let mut read = 0u32;
        let hr = stream.Read(bytes.as_mut_ptr().cast(), len, Some(&mut read));
        hr.ok()
            .map_err(|error| WincentError::operation_context("IStream::Read failed", error))?;
        if read != len {
            return Err(WincentError::DestListParse(
                "Incomplete Shell Link stream".to_string(),
            ));
        }
        Ok(bytes)
    }
}

/// Serializes a standalone Recent shortcut. The worker never writes a live link.
///
/// `working_directory` is omitted when empty; otherwise it is stored in the
/// link's working-directory field.
fn serialize_recent_link(
    target: &str,
    working_directory: &str,
    timeout: std::time::Duration,
) -> WincentResult<Vec<u8>> {
    let target = target.to_string();
    let working_directory = working_directory.to_string();
    run_on_sta_thread(
        move || unsafe {
            // SAFETY: COM is initialized by run_on_sta_thread and all PCWSTR buffers outlive calls.
            let link: IShellLinkW = CoCreateInstance(&ShellLink, None, CLSCTX_INPROC_SERVER)
                .map_err(|error| {
                    WincentError::operation_context("CoCreateInstance ShellLink failed", error)
                })?;
            let target_wide = wide_null(&target);
            link.SetPath(PCWSTR::from_raw(target_wide.as_ptr()))
                .map_err(|error| {
                    WincentError::operation_context("IShellLinkW::SetPath failed", error)
                })?;
            if !working_directory.is_empty() {
                let dir_wide = wide_null(&working_directory);
                link.SetWorkingDirectory(PCWSTR::from_raw(dir_wide.as_ptr()))
                    .map_err(|error| {
                        WincentError::operation_context(
                            "IShellLinkW::SetWorkingDirectory failed",
                            error,
                        )
                    })?;
            }
            let data_list: IShellLinkDataList = link.cast().map_err(|error| {
                WincentError::operation_context("IShellLinkDataList cast failed", error)
            })?;
            let flags = data_list.GetFlags().map_err(|error| {
                WincentError::operation_context("IShellLinkDataList::GetFlags failed", error)
            })?;
            data_list
                .SetFlags(flags | RECENT_LINK_FLAGS)
                .map_err(|error| {
                    WincentError::operation_context("IShellLinkDataList::SetFlags failed", error)
                })?;
            shell_link_bytes(&link)
        },
        timeout,
    )
}

/// Finds the byte offset of the ExtraData TrackerDataBlock (`0xA0000003`).
///
/// Returns `None` when the Shell Link header is truncated, an extra-data
/// block is malformed, or no TrackerDataBlock is present.
fn tracker_data_block_offset(data: &[u8]) -> Option<usize> {
    if data.len() < 0x4c {
        return None;
    }
    let flags = u32::from_le_bytes(data[0x14..0x18].try_into().ok()?);
    let mut offset = 0x4cusize;
    if flags & 1 != 0 {
        offset = offset.checked_add(
            2 + usize::from(u16::from_le_bytes(
                data.get(offset..offset + 2)?.try_into().ok()?,
            )),
        )?;
    }
    if flags & 2 != 0 {
        offset = offset.checked_add(
            usize::try_from(u32::from_le_bytes(
                data.get(offset..offset + 4)?.try_into().ok()?,
            ))
            .ok()?,
        )?;
    }
    for flag in [4u32, 8, 16, 32, 64] {
        if flags & flag != 0 {
            let count = usize::from(u16::from_le_bytes(
                data.get(offset..offset + 2)?.try_into().ok()?,
            ));
            offset = offset.checked_add(2 + count * if flags & 0x80 != 0 { 2 } else { 1 })?;
        }
    }
    while offset.checked_add(8)? <= data.len() {
        let size = usize::try_from(u32::from_le_bytes(
            data[offset..offset + 4].try_into().ok()?,
        ))
        .ok()?;
        if size == 0 {
            break;
        }
        if u32::from_le_bytes(data[offset + 4..offset + 8].try_into().ok()?) == 0xa000_0003 {
            return Some(offset);
        }
        offset = offset.checked_add(size)?;
    }
    None
}

/// Computes the entry CRC-64 or reports an entry shorter than the CRC span.
fn entry_crc64(entry: &[u8]) -> WincentResult<u64> {
    dest_list_entry_checksum(entry).ok_or_else(|| {
        WincentError::DestListParse("DestList entry is shorter than its CRC span".to_string())
    })
}

/// Returns the current time as a Windows FILETIME value.
fn current_filetime() -> u64 {
    const EPOCH: u64 = 116_444_736_000_000_000;
    let duration = SystemTime::now()
        .duration_since(SystemTime::UNIX_EPOCH)
        .unwrap_or_default();
    EPOCH + duration.as_secs() * 10_000_000 + u64::from(duration.subsec_nanos() / 100)
}

/// Encodes `value` as UTF-16 with a trailing NUL terminator.
fn wide_null(value: &str) -> Vec<u16> {
    value.encode_utf16().chain(Some(0)).collect()
}

fn read_u32(data: &[u8], offset: usize) -> WincentResult<u32> {
    data.get(offset..offset + 4)
        .ok_or_else(|| WincentError::DestListParse(format!("missing u32 at 0x{offset:x}")))
        .map(|b| u32::from_le_bytes(b.try_into().expect("4-byte slice")))
}
fn read_u64(data: &[u8], offset: usize) -> WincentResult<u64> {
    data.get(offset..offset + 8)
        .ok_or_else(|| WincentError::DestListParse(format!("missing u64 at 0x{offset:x}")))
        .map(|b| u64::from_le_bytes(b.try_into().expect("8-byte slice")))
}
fn write_u32(data: &mut [u8], offset: usize, value: u32) -> WincentResult<()> {
    data.get_mut(offset..offset + 4)
        .ok_or_else(|| WincentError::DestListParse(format!("missing u32 at 0x{offset:x}")))
        .map(|b| b.copy_from_slice(&value.to_le_bytes()))
}
fn write_u64(data: &mut [u8], offset: usize, value: u64) -> WincentResult<()> {
    data.get_mut(offset..offset + 8)
        .ok_or_else(|| WincentError::DestListParse(format!("missing u64 at 0x{offset:x}")))
        .map(|b| b.copy_from_slice(&value.to_le_bytes()))
}
fn write_i32(data: &mut [u8], offset: usize, value: i32) -> WincentResult<()> {
    write_u32(data, offset, value as u32)
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::io::Read;

    #[test]
    fn shortcut_plan_keeps_equal_stems_and_reuses_matching_targets() -> WincentResult<()> {
        let directory = tempfile::tempdir()?;
        let file = "C:\\Work\\Report\\Report.txt";
        let parent = "C:\\Work\\Report";
        let plan = || RecentLinkPlan {
            folder: directory.path().to_path_buf(),
            links: vec![
                ("Report".to_string(), file.to_string(), test_link(file)),
                ("Report".to_string(), parent.to_string(), test_link(parent)),
            ],
        };
        plan().write()?;
        plan().write()?;
        assert_eq!(std::fs::read_dir(directory.path())?.count(), 2);
        assert_eq!(
            resolve_lnk_target(&directory.path().join("Report.lnk"))?.as_deref(),
            Some(file)
        );
        assert_eq!(
            resolve_lnk_target(&directory.path().join("Report (2).lnk"))?.as_deref(),
            Some(parent)
        );
        Ok(())
    }

    fn test_link(target: &str) -> Vec<u8> {
        let mut bytes = vec![0; 0x4c];
        bytes[..4].copy_from_slice(&0x4c_u32.to_le_bytes());
        bytes[4..20].copy_from_slice(&[1, 0x14, 2, 0, 0, 0, 0, 0, 0xc0, 0, 0, 0, 0, 0, 0, 0x46]);
        bytes[0x14..0x18].copy_from_slice(&0x88_u32.to_le_bytes());
        let target: Vec<u16> = target.encode_utf16().collect();
        bytes.extend_from_slice(
            &u16::try_from(target.len())
                .expect("short target")
                .to_le_bytes(),
        );
        bytes.extend(target.into_iter().flat_map(u16::to_le_bytes));
        bytes
    }

    #[test]
    fn add_preflight_normalizes_relative_paths_and_rejects_roots() -> WincentResult<()> {
        let relative = prepare_add_path(Path::new(".\\sub\\file.txt"), DestListKind::RecentFiles)?;
        assert_eq!(
            Path::new(&relative),
            std::path::absolute(".\\sub\\file.txt")?
        );
        for (path, kind) in [
            ("C:\\", DestListKind::FrequentFolders),
            ("C:\\root.txt", DestListKind::RecentFiles),
            ("\\\\server\\share\\", DestListKind::FrequentFolders),
            ("\\\\server\\share\\file.txt", DestListKind::RecentFiles),
            ("", DestListKind::RecentFiles),
            ("C:\\work\\nul\0.txt", DestListKind::RecentFiles),
        ] {
            assert!(
                matches!(
                    prepare_add_path(Path::new(path), kind),
                    Err(WincentError::InvalidPath(_))
                ),
                "{path:?}"
            );
        }
        Ok(())
    }
    #[test]
    fn builds_recent_v4_entry_and_header() -> WincentResult<()> {
        let old = empty_dest_list(2.5, 7);
        let numeric = shell_link_with_tracker();

        let (dest_list, stream_name) = build_dest_list(
            &[],
            &old,
            "C:\\Work\\report.txt",
            &numeric,
            DestListKind::RecentFiles,
            4,
            4,
            AddMode::RecentFile,
        )?;

        assert_eq!(stream_name, "4");
        assert_eq!(read_u32(&dest_list, ENTRY_COUNT_OFFSET)?, 1);
        assert_eq!(
            f32::from_bits(read_u32(&dest_list, SCORE_COUNTER_OFFSET)?),
            1.0,
            "AddPoints recomputes the counter from the new entry score"
        );
        assert_eq!(read_u64(&dest_list, LAST_ENTRY_ID_OFFSET)?, 4);
        assert_eq!(read_u64(&dest_list, ACTION_COUNT_OFFSET)?, 9);
        assert_eq!(
            read_u32(&dest_list, DEST_LIST_HEADER_LEN + 0x60)?,
            1.0_f32.to_bits()
        );
        assert_eq!(read_u32(&dest_list, DEST_LIST_HEADER_LEN + 0x6c)?, u32::MAX);
        assert_eq!(read_u32(&dest_list, DEST_LIST_HEADER_LEN + 0x70)?, u32::MAX);
        assert_eq!(read_u32(&dest_list, DEST_LIST_HEADER_LEN + 0x74)?, 1);
        assert_eq!(
            read_u64(&dest_list, DEST_LIST_HEADER_LEN)?,
            entry_crc64(&dest_list[DEST_LIST_HEADER_LEN..])?
        );
        Ok(())
    }

    #[test]
    fn initializes_v4_header_from_zero_length_dest_list() -> WincentResult<()> {
        let numeric = shell_link_with_tracker();

        let (dest_list, stream_name) = build_dest_list(
            &[],
            &[],
            "C:\\Work\\first.txt",
            &numeric,
            DestListKind::RecentFiles,
            4,
            1,
            AddMode::RecentFile,
        )?;

        assert_eq!(stream_name, "1");
        assert_eq!(read_u32(&dest_list, 0)?, 4);
        assert_eq!(read_u32(&dest_list, ENTRY_COUNT_OFFSET)?, 1);
        assert_eq!(read_u64(&dest_list, LAST_ENTRY_ID_OFFSET)?, 1);
        assert_eq!(read_u64(&dest_list, ACTION_COUNT_OFFSET)?, 2);
        Ok(())
    }

    #[test]
    fn initializes_v4_by_replacing_only_the_first_orphan_numeric_stream() -> WincentResult<()> {
        let mut cfb =
            ::cfb::CompoundFile::create_with_version(::cfb::Version::V3, Cursor::new(Vec::new()))?;
        cfb.create_stream("/DestList")?;
        cfb.create_stream("/1")?.write_all(b"orphan")?;
        cfb.create_stream("/2")?.write_all(b"keep-orphan")?;
        cfb.flush()?;
        let original = cfb.into_inner().into_inner();
        let parsed = parse_bytes_with_kind(original.clone(), DestListKind::RecentFiles)?;
        super::super::validation::validate_editor_input(&parsed, DestListKind::RecentFiles)?;
        let entry_id = next_entry_id(&parsed, 4)?;
        assert_eq!(entry_id, 1);
        // The unverified v6 initialization path keeps its existing allocator.
        assert_eq!(next_entry_id(&parsed, 6)?, 3);
        let numeric = shell_link_with_tracker();
        let (dest_list, stream_name) = build_dest_list(
            &[],
            &[],
            "C:\\Work\\first.txt",
            &numeric,
            DestListKind::RecentFiles,
            4,
            entry_id,
            AddMode::RecentFile,
        )?;
        let rewritten = replace_cfb_streams(original, &dest_list, &stream_name, &numeric, 4, &[])?;
        let result = parse_bytes_with_kind(rewritten, DestListKind::RecentFiles)?;
        assert_eq!(result.dest_list().version(), 4);
        assert_eq!(result.dest_list().entries().len(), 1);
        assert_eq!(
            result.cfb_info().stream("1").map(|stream| stream.data()),
            Some(numeric.as_slice()),
        );
        assert_eq!(
            result.cfb_info().stream("2").map(|stream| stream.data()),
            Some(b"keep-orphan".as_slice()),
        );
        Ok(())
    }

    #[test]
    fn rewrite_add_writes_an_existing_v4_file() -> WincentResult<()> {
        let directory = tempfile::tempdir()?;
        let target = directory.path().join("v4-recent.txt");
        std::fs::write(&target, b"v4 direct writer test")?;
        let target_path = target.to_string_lossy().into_owned();
        let original = {
            let mut compound =
                cfb::CompoundFile::create_with_version(cfb::Version::V3, Cursor::new(Vec::new()))
                    .expect("create test CFB");
            compound
                .create_stream("/DestList")
                .expect("create DestList")
                .write_all(&empty_dest_list(0.0, 0))
                .expect("write v4 DestList");
            compound.flush().expect("flush test CFB");
            compound.into_inner().into_inner()
        };

        let rewritten = rewrite_add_entry_bytes(
            original,
            DestListKind::RecentFiles,
            QuickAccess::RecentFiles,
            &target_path,
            std::time::Duration::from_secs(10),
            AddMode::RecentFile,
        )?;
        let parsed = parse_bytes_with_kind(rewritten, DestListKind::RecentFiles)?;
        let entry =
            parsed.dest_list().entries().first().ok_or_else(|| {
                WincentError::DestListParse("v4 entry was not written".to_string())
            })?;

        assert_eq!(parsed.dest_list().version(), 4);
        assert_eq!(parsed.dest_list().declared_entry_count(), 1);
        assert_eq!(entry.raw_path(), target_path);
        assert_eq!(entry.rank(), -1);
        assert_eq!(entry.count(), 1);
        assert_eq!(entry.score(), 1.0);
        assert!(entry.checksum_valid());
        assert!(parsed.cfb_info().stream(entry.stream_name()).is_some());
        Ok(())
    }

    #[test]
    fn initializes_v6_header_from_zero_length_dest_list() -> WincentResult<()> {
        let numeric = shell_link_with_tracker();

        let (dest_list, _) = build_dest_list(
            &[],
            &[],
            "C:\\Work\\first.txt",
            &numeric,
            DestListKind::RecentFiles,
            6,
            1,
            AddMode::RecentFile,
        )?;

        assert_eq!(read_u32(&dest_list, 0)?, 6);
        assert_eq!(read_u32(&dest_list, ENTRY_COUNT_OFFSET)?, 1);
        assert_eq!(read_u64(&dest_list, LAST_ENTRY_ID_OFFSET)?, 1);
        Ok(())
    }

    #[test]
    fn selects_default_dest_list_version_at_windows_11_build_boundary() {
        assert_eq!(dest_list_version_for_build(21_999), 4);
        assert_eq!(dest_list_version_for_build(22_000), 6);
        assert_eq!(dest_list_version_for_build(26_100), 6);
    }

    #[test]
    fn high_entry_id_keeps_full_value_but_uses_low_bits_for_stream() -> WincentResult<()> {
        let entry_id = 0x0000_0001_0000_0007;
        let (dest_list, stream_name) = build_dest_list(
            &[],
            &empty_dest_list(0.0, 0),
            "C:\\Work\\report.txt",
            &shell_link_with_tracker(),
            DestListKind::RecentFiles,
            4,
            entry_id,
            AddMode::RecentFile,
        )?;

        assert_eq!(stream_name, "7");
        assert_eq!(read_u64(&dest_list, LAST_ENTRY_ID_OFFSET)?, entry_id);
        assert_eq!(read_u64(&dest_list, DEST_LIST_HEADER_LEN + 0x58)?, entry_id);
        Ok(())
    }

    #[test]
    fn builds_visible_unpinned_frequent_v4_entry() -> WincentResult<()> {
        let old = empty_dest_list(10.0, 20);
        let numeric = shell_link_with_tracker();

        let (dest_list, _) = build_dest_list(
            &[],
            &old,
            "C:\\Work\\Folder",
            &numeric,
            DestListKind::FrequentFolders,
            4,
            8,
            AddMode::FrequentFolder,
        )?;

        assert_eq!(read_u32(&dest_list, ENTRY_COUNT_OFFSET)?, 1);
        assert_eq!(read_u32(&dest_list, PINNED_COUNT_OFFSET)?, 0);
        assert_eq!(
            f32::from_bits(read_u32(&dest_list, SCORE_COUNTER_OFFSET)?),
            13.0
        );
        assert_eq!(read_u64(&dest_list, ACTION_COUNT_OFFSET)?, 21);
        assert_eq!(
            read_u32(&dest_list, DEST_LIST_HEADER_LEN + 0x60)?,
            3.0_f32.to_bits()
        );
        assert_eq!(read_u32(&dest_list, DEST_LIST_HEADER_LEN + 0x6c)?, u32::MAX);
        assert_eq!(read_u32(&dest_list, DEST_LIST_HEADER_LEN + 0x70)?, 0);
        assert_eq!(read_u32(&dest_list, DEST_LIST_HEADER_LEN + 0x74)?, 3);
        Ok(())
    }

    #[test]
    fn pinned_folder_appends_to_pin_group_without_usage_or_recent_link() -> WincentResult<()> {
        let mut old = empty_dest_list(10.0, 20);
        write_u32(&mut old, PINNED_COUNT_OFFSET, 2)?;
        let (dest_list, stream_name) = build_dest_list(
            &[],
            &old,
            "C:\\Work\\Pinned",
            &shell_link_with_tracker(),
            DestListKind::FrequentFolders,
            4,
            8,
            AddMode::PinnedFrequentFolder,
        )?;
        assert_eq!(stream_name, "8");
        assert_eq!(read_u32(&dest_list, PINNED_COUNT_OFFSET)?, 3);
        assert_eq!(read_u32(&dest_list, DEST_LIST_HEADER_LEN + 0x6c)?, 2);
        assert_eq!(read_u32(&dest_list, DEST_LIST_HEADER_LEN + 0x70)?, u32::MAX);
        assert_eq!(read_u32(&dest_list, DEST_LIST_HEADER_LEN + 0x74)?, 0);
        assert_eq!(
            read_u32(&dest_list, DEST_LIST_HEADER_LEN + 0x60)?,
            0.0_f32.to_bits()
        );
        assert_eq!(
            read_u32(&dest_list, SCORE_COUNTER_OFFSET)?,
            10.0_f32.to_bits()
        );
        assert_eq!(read_u64(&dest_list, ACTION_COUNT_OFFSET)?, 21);
        Ok(())
    }

    #[test]
    fn folder_usage_adds_invisible_unpinned_entry() -> WincentResult<()> {
        let (dest_list, _) = build_dest_list(
            &[],
            &empty_dest_list(0.0, 0),
            "C:\\Work",
            &shell_link_with_tracker(),
            DestListKind::FrequentFolders,
            4,
            1,
            AddMode::FolderUsage,
        )?;
        assert_eq!(read_u32(&dest_list, DEST_LIST_HEADER_LEN + 0x6c)?, u32::MAX);
        assert_eq!(read_u32(&dest_list, DEST_LIST_HEADER_LEN + 0x70)?, 0);
        assert_eq!(read_u32(&dest_list, DEST_LIST_HEADER_LEN + 0x74)?, 1);
        assert_eq!(
            read_u32(&dest_list, DEST_LIST_HEADER_LEN + 0x60)?,
            1.0_f32.to_bits()
        );
        assert_eq!(read_u64(&dest_list, ACTION_COUNT_OFFSET)?, 2);
        Ok(())
    }

    #[test]
    fn first_folder_usage_preserves_unranked_state_until_stream_is_initialized() -> WincentResult<()>
    {
        let (dest_list, _) = build_dest_list(
            &[],
            &[],
            "C:\\Work",
            &shell_link_with_tracker(),
            DestListKind::FrequentFolders,
            4,
            1,
            AddMode::FolderUsage,
        )?;
        assert_eq!(read_u32(&dest_list, 0)?, 4);
        assert_eq!(read_u32(&dest_list, ENTRY_COUNT_OFFSET)?, 1);
        assert_eq!(read_u32(&dest_list, DEST_LIST_HEADER_LEN + 0x70)?, u32::MAX);
        assert_eq!(read_u32(&dest_list, DEST_LIST_HEADER_LEN + 0x74)?, 1);
        assert_eq!(
            read_u32(&dest_list, SCORE_COUNTER_OFFSET)?,
            1.0_f32.to_bits()
        );
        assert_eq!(read_u64(&dest_list, ACTION_COUNT_OFFSET)?, 2);
        Ok(())
    }

    #[test]
    fn frequent_add_shifts_only_unpinned_ranks() -> WincentResult<()> {
        let (original, parsed) = frequent_cfb_with_pinned_ranks()?;
        let old_dest_list = parsed
            .cfb_info()
            .stream("DestList")
            .expect("test DestList stream")
            .data()
            .to_vec();
        let target = "C:\\Work\\New";
        let new_entry_len = ENTRY_FIXED_LEN + target.encode_utf16().count() * 2 + 4;
        let (dest_list, _) = build_dest_list(
            parsed.dest_list().entries(),
            &old_dest_list,
            target,
            &shell_link_with_tracker(),
            DestListKind::FrequentFolders,
            4,
            3,
            AddMode::FrequentFolder,
        )?;
        assert_eq!(read_u32(&dest_list, DEST_LIST_HEADER_LEN + 0x70)? as i32, 0);
        for entry in parsed.dest_list().entries() {
            let rank = read_u32(&dest_list, entry.entry_offset() + new_entry_len + 0x70)? as i32;
            let expected = if entry.is_pinned() {
                entry.rank()
            } else {
                entry.rank() + 1
            };
            assert_eq!(rank, expected, "{}", entry.path());
        }
        assert!(!original.is_empty());
        Ok(())
    }

    #[test]
    fn folder_usage_normalizes_ranks_and_advances_action_by_two() -> WincentResult<()> {
        let (original, parsed) = frequent_cfb_with_entries(&[
            (1, "C:\\Work\\PinnedLow", 0, 5),
            (2, "C:\\Work\\PinnedHigh", 1, 1),
            (3, "C:\\Work\\UnpinnedGap", -1, 5),
            (4, "C:\\Work\\UnpinnedZero", -1, 0),
            (5, "C:\\Work\\UnpinnedLegacy", -1, -1),
        ])?;
        let old_dest_list = parsed
            .cfb_info()
            .stream("DestList")
            .expect("test DestList stream")
            .data()
            .to_vec();
        let target = "C:\\Work\\NewParent";
        let new_entry_len = ENTRY_FIXED_LEN + target.encode_utf16().count() * 2 + 4;
        let (dest_list, _) = build_dest_list(
            parsed.dest_list().entries(),
            &old_dest_list,
            target,
            &shell_link_with_tracker(),
            DestListKind::FrequentFolders,
            4,
            6,
            AddMode::FolderUsage,
        )?;

        assert_eq!(read_u32(&dest_list, DEST_LIST_HEADER_LEN + 0x70)? as i32, 3);
        let expected_ranks = [
            ("C:\\Work\\PinnedLow", 4),
            ("C:\\Work\\PinnedHigh", 5),
            ("C:\\Work\\UnpinnedGap", 1),
            ("C:\\Work\\UnpinnedZero", 0),
            ("C:\\Work\\UnpinnedLegacy", 2),
        ];
        for entry in parsed.dest_list().entries() {
            let rank = read_u32(&dest_list, entry.entry_offset() + new_entry_len + 0x70)? as i32;
            let expected = expected_ranks
                .iter()
                .find(|(path, _)| *path == entry.path())
                .map(|(_, rank)| *rank)
                .expect("test entry rank");
            assert_eq!(rank, expected, "{}", entry.path());
        }
        assert_eq!(read_u64(&dest_list, ACTION_COUNT_OFFSET)?, 9);
        assert!(!original.is_empty());
        Ok(())
    }

    #[test]
    fn folder_usage_coalesces_visits_within_thirty_seconds() {
        let now = 1_000_000_000;
        assert_eq!(FOLDER_USAGE_COALESCE_WINDOW, 30 * 10_000_000);
        assert!(!should_record_folder_usage(Some(now), now));
        assert!(!should_record_folder_usage(
            Some(now - 29 * 10_000_000),
            now
        ));
        assert!(should_record_folder_usage(Some(now - 30 * 10_000_000), now));
        assert!(should_record_folder_usage(None, now));
    }

    #[test]
    fn folder_usage_decay_matches_native_float_bits() {
        // Native 19045.6466 vectors, raw pin order 0, 2, 1.
        let mut existing = [90.0, 10.0, 30.0, 20.0];
        assert_eq!(
            add_folder_usage_point(150.0, &mut existing).to_bits(),
            0x4316_0000
        );
        assert_eq!(
            existing.map(f32::to_bits),
            [0x42b4_cccd, 0x411e_eeef, 0x41ee_6666, 0x419e_eeef],
        );
        let mut new_parent = [0.0, 90.0, 10.0, 30.0, 20.0];
        assert_eq!(
            add_folder_usage_point(150.0, &mut new_parent).to_bits(),
            0x4316_0000,
        );
        assert_eq!(
            new_parent.map(f32::to_bits),
            [
                0x3f80_0000,
                0x42b2_cccd,
                0x411e_eeef,
                0x41ee_6666,
                0x419e_eeef
            ],
        );
        let mut above_threshold = [91.0, 10.0, 30.0, 20.0];
        assert_eq!(
            add_folder_usage_point(151.0, &mut above_threshold).to_bits(),
            0x4316_0000,
        );
        assert_eq!(
            above_threshold.map(f32::to_bits),
            [0x42b5_96e3, 0x411d_e17c, 0x41ec_d239, 0x419d_e17c],
        );
    }

    #[test]
    fn folder_usage_does_not_decay_at_exact_threshold() {
        let mut scores = [89.0, 10.0, 30.0, 20.0];
        assert_eq!(add_folder_usage_point(149.0, &mut scores), 150.0);
        assert_eq!(scores, [90.0, 10.0, 30.0, 20.0]);
        // The native loop recomputes the total from entries.
        let mut inconsistent = [3.0, 10.0];
        assert_eq!(add_folder_usage_point(100.0, &mut inconsistent), 14.0);
    }

    #[test]
    fn new_parent_competes_for_four_slots_and_sorts_remaining_pins_by_score() -> WincentResult<()> {
        // Win10 19045.6466 native fixture. Pin order, score order and raw
        // order disagree. Six normal candidates exceed the swap-buffer cap.
        let (_, parsed) = frequent_cfb_with_scored_entries(&[
            (9, "C:\\Work\\U5", -1, 5, 8.0, 5),
            (8, "C:\\Work\\U4", -1, 4, 7.0, 5),
            (7, "C:\\Work\\U3", -1, 3, 6.0, 5),
            (6, "C:\\Work\\U2", -1, 2, 5.0, 5),
            (5, "C:\\Work\\U1", -1, 1, 4.0, 5),
            (4, "C:\\Work\\U0", -1, 0, 3.0, 5),
            (1, "C:\\Work\\P0", 0, 20, 10.0, 0),
            (3, "C:\\Work\\P2", 2, 18, 30.0, 0),
            (2, "C:\\Work\\P1", 1, 19, 20.0, 0),
        ])?;
        let target = "C:\\Work\\NewParent";
        let new_len = ENTRY_FIXED_LEN + target.encode_utf16().count() * 2 + 4;
        let (bytes, _) = build_dest_list(
            parsed.cfb_entries(),
            parsed
                .cfb_info()
                .stream("DestList")
                .expect("fixture stream")
                .data(),
            target,
            &shell_link_with_tracker(),
            DestListKind::FrequentFolders,
            4,
            10,
            AddMode::FolderUsage,
        )?;
        assert_eq!(read_u32(&bytes, DEST_LIST_HEADER_LEN + 0x70)?, 9);
        let expected = [3, 2, 1, 0, 7, 8, 6, 4, 5];
        for (entry, rank) in parsed.cfb_entries().iter().zip(expected) {
            assert_eq!(
                read_u32(&bytes, entry.entry_offset() + new_len + 0x70)?,
                rank,
                "{}",
                entry.path(),
            );
        }
        Ok(())
    }

    #[test]
    fn existing_folder_usage_moves_to_front_and_normalizes_ranks() -> WincentResult<()> {
        let (original, parsed) = frequent_cfb_with_scored_entries(&[
            (1, "C:\\Work\\PinnedA", 0, 5, 3.0, 3),
            (2, "C:\\Work\\PinnedB", 2, 1, 20.0, 3),
            (3, "C:\\Work\\Target", -1, 1, 3.0, 3),
            (4, "C:\\Work\\Other", -1, 0, 3.0, 3),
        ])?;
        assert_eq!(parsed.dest_list().add_delete_action_count(), 7);

        let rewritten = rewrite_folder_usage_bytes(
            original,
            "C:\\Work\\Target",
            std::time::Duration::from_secs(10),
        )?;
        let parsed = parse_bytes_with_kind(rewritten, DestListKind::FrequentFolders)?;
        let entries = parsed.cfb_entries();
        let paths: Vec<_> = entries.iter().map(DestListEntry::path).collect();
        assert_eq!(
            paths,
            [
                "C:\\Work\\Target",
                "C:\\Work\\PinnedA",
                "C:\\Work\\PinnedB",
                "C:\\Work\\Other",
            ]
        );
        let rank = |path: &str| {
            entries
                .iter()
                .find(|entry| entry.path() == path)
                .map(DestListEntry::rank)
                .expect("test entry")
        };
        assert_eq!(rank("C:\\Work\\Other"), 0);
        assert_eq!(rank("C:\\Work\\Target"), 1);
        assert_eq!(rank("C:\\Work\\PinnedB"), 2);
        assert_eq!(rank("C:\\Work\\PinnedA"), 3);
        let target = entries
            .iter()
            .find(|entry| entry.path() == "C:\\Work\\Target")
            .expect("target entry");
        assert_eq!(target.count(), 4);
        assert_eq!(target.score(), 4.0);
        assert!(target.last_access_filetime().is_some_and(|time| time > 0));
        assert!(entries.iter().all(DestListEntry::checksum_valid));
        assert_eq!(parsed.dest_list().add_delete_action_count(), 8);
        let updated_stream = parsed
            .cfb_info()
            .stream("DestList")
            .expect("updated DestList stream")
            .data();
        assert_eq!(
            f32::from_bits(read_u32(updated_stream, SCORE_COUNTER_OFFSET)?),
            30.0
        );
        Ok(())
    }

    #[test]
    fn existing_folder_usage_honors_unpinned_display_cap() -> WincentResult<()> {
        let (original, _) = frequent_cfb_with_scored_entries(&[
            (1, "C:\\Work\\U0", -1, 3, 5.0, 1),
            (2, "C:\\Work\\U1", -1, 2, 4.0, 1),
            (3, "C:\\Work\\U2", -1, 1, 3.0, 1),
            (4, "C:\\Work\\Target", -1, -1, 2.0, 1),
            (5, "C:\\Work\\U4", -1, 4, 1.0, 1),
            (6, "C:\\Work\\P0", 0, -1, 10.0, 1),
            (7, "C:\\Work\\P1", 1, -1, 0.0, 1),
        ])?;

        let rewritten = rewrite_folder_usage_bytes(
            original,
            "C:\\Work\\Target",
            std::time::Duration::from_secs(10),
        )?;
        let parsed = parse_bytes_with_kind(rewritten, DestListKind::FrequentFolders)?;
        let entries = parsed.cfb_entries();
        let raw_paths: Vec<_> = entries.iter().map(DestListEntry::path).collect();
        assert_eq!(
            raw_paths,
            [
                "C:\\Work\\Target",
                "C:\\Work\\U0",
                "C:\\Work\\U1",
                "C:\\Work\\U2",
                "C:\\Work\\U4",
                "C:\\Work\\P0",
                "C:\\Work\\P1",
            ]
        );
        let expected = [
            ("C:\\Work\\U2", 0),
            ("C:\\Work\\U1", 1),
            ("C:\\Work\\U0", 2),
            ("C:\\Work\\Target", 3),
            ("C:\\Work\\P0", 4),
            ("C:\\Work\\U4", 5),
            ("C:\\Work\\P1", 6),
        ];
        for (path, rank) in expected {
            let entry = entries
                .iter()
                .find(|entry| entry.path() == path)
                .expect("test entry");
            assert_eq!(entry.rank(), rank, "{path}");
        }
        Ok(())
    }

    #[test]
    fn hidden_folder_usage_target_is_a_noop() -> WincentResult<()> {
        let (original, parsed) =
            frequent_cfb_with_config(&[(1, "C:\\Work\\Hidden", -1, 0, 3.0, 3, 1)], 7, &[1])?;
        assert_eq!(parsed.dest_list().entries()[0].hide(), Some(1));

        let rewritten = rewrite_folder_usage_bytes(
            original.clone(),
            "C:\\Work\\Hidden",
            std::time::Duration::from_secs(10),
        )?;

        assert_eq!(rewritten, original);
        Ok(())
    }

    #[test]
    fn existing_folder_usage_prunes_low_score_after_twenty_at_action_stride() -> WincentResult<()> {
        let mut entries = vec![(1, "C:\\Work\\Target".to_string(), -1, 0, 1.0, 3, 0)];
        for index in 0..21_u32 {
            entries.push((
                2 + index,
                format!("C:\\Work\\Low{index:02}"),
                -1,
                1 + index as i32,
                0.05,
                3,
                0,
            ));
        }
        let borrowed: Vec<_> = entries
            .iter()
            .map(|(id, path, pin, rank, score, count, hide)| {
                (*id, path.as_str(), *pin, *rank, *score, *count, *hide)
            })
            .collect();
        let stream_ids: Vec<u32> = entries.iter().map(|entry| entry.0).collect();
        let (original, _) = frequent_cfb_with_config(&borrowed, 20, &stream_ids)?;

        let rewritten = rewrite_folder_usage_bytes(
            original,
            "C:\\Work\\Target",
            std::time::Duration::from_secs(10),
        )?;
        let parsed = parse_bytes_with_kind(rewritten, DestListKind::FrequentFolders)?;
        let raw = parsed.cfb_entries();
        assert_eq!(raw.len(), 21);
        assert!(
            raw.iter().all(|entry| entry.path() != "C:\\Work\\Low20"),
            "the 21st low-score candidate should be physically removed"
        );
        assert!(parsed.cfb_info().stream("16").is_none());
        assert_eq!(parsed.dest_list().declared_entry_count(), 21);
        assert_eq!(parsed.dest_list().add_delete_action_count(), 22);
        let target = raw
            .iter()
            .find(|entry| entry.path() == "C:\\Work\\Target")
            .expect("target should remain first");
        assert_eq!(raw[0].path(), "C:\\Work\\Target");
        assert_eq!(target.count(), 4);
        assert_eq!(target.score(), 2.0);
        let counter = f32::from_bits(read_u32(
            parsed
                .cfb_info()
                .stream("DestList")
                .expect("DestList")
                .data(),
            SCORE_COUNTER_OFFSET,
        )?);
        assert!(
            (counter - 3.0).abs() < 1e-5,
            "unexpected score counter {counter}"
        );
        assert!(raw.iter().all(DestListEntry::checksum_valid));
        Ok(())
    }

    #[test]
    fn recent_add_applies_native_decay_and_low_score_pruning() -> WincentResult<()> {
        let mut entries = Vec::new();
        for index in 0..21_u32 {
            entries.push((
                1 + index,
                format!("C:\\Work\\RecentLow{index:02}"),
                -1,
                1 + index as i32,
                0.05,
                3,
                0,
            ));
        }
        let borrowed: Vec<_> = entries
            .iter()
            .map(|(id, path, pin, rank, score, count, hide)| {
                (*id, path.as_str(), *pin, *rank, *score, *count, *hide)
            })
            .collect();
        let (_original, parsed) = frequent_cfb_with_config(&borrowed, 20, &[])?;
        let old_dest_list = parsed
            .cfb_info()
            .stream("DestList")
            .expect("test DestList stream")
            .data();
        let built = build_dest_list_with_removed_streams(
            parsed.dest_list().entries(),
            old_dest_list,
            "C:\\Work\\RecentNew.txt",
            &shell_link_with_tracker(),
            DestListKind::RecentFiles,
            4,
            30,
            AddMode::RecentFile,
        )?;
        assert_eq!(read_u32(&built.dest_list_bytes, ENTRY_COUNT_OFFSET)?, 21);
        assert_eq!(
            read_u64(&built.dest_list_bytes, ACTION_COUNT_OFFSET)?,
            23,
            "Recent AddPoints sees the pre-add action count and adds two plus one removal"
        );
        assert_eq!(built.removed_stream_names, vec!["14".to_string()]);
        let new_entry_offset = DEST_LIST_HEADER_LEN;
        assert_eq!(
            f32::from_bits(read_u32(&built.dest_list_bytes, new_entry_offset + 0x60)?),
            1.0
        );
        assert_eq!(
            read_u32(&built.dest_list_bytes, new_entry_offset + 0x74)?,
            1
        );

        let decay_entries: Vec<_> = [
            (1, "C:\\Work\\HighA", 100.0_f32),
            (2, "C:\\Work\\HighB", 60.0),
        ]
        .into_iter()
        .map(|(id, path, score)| (id, path, -1, -1, score, 3, 0))
        .collect();
        let (_, decay_parsed) = frequent_cfb_with_config(&decay_entries, 7, &[])?;
        let decay_old = decay_parsed
            .cfb_info()
            .stream("DestList")
            .expect("test DestList stream")
            .data();
        let decay_built = build_dest_list_with_removed_streams(
            decay_parsed.dest_list().entries(),
            decay_old,
            "C:\\Work\\RecentDecay.txt",
            &shell_link_with_tracker(),
            DestListKind::RecentFiles,
            4,
            10,
            AddMode::RecentFile,
        )?;
        let factor = (FOLDER_USAGE_DECAY_THRESHOLD - 1.0) / 160.0_f32;
        let first_existing = DEST_LIST_HEADER_LEN
            + ENTRY_FIXED_LEN
            + "C:\\Work\\RecentDecay.txt".encode_utf16().count() * 2
            + 4;
        let second_offset =
            first_existing + ENTRY_FIXED_LEN + "C:\\Work\\HighA".encode_utf16().count() * 2 + 4;
        assert_eq!(
            read_u32(&decay_built.dest_list_bytes, first_existing + 0x60)?,
            (100.0_f32 * factor).to_bits()
        );
        assert_eq!(
            read_u32(&decay_built.dest_list_bytes, second_offset + 0x60)?,
            (60.0_f32 * factor).to_bits()
        );
        let counter = f32::from_bits(read_u32(
            &decay_built.dest_list_bytes,
            SCORE_COUNTER_OFFSET,
        )?);
        assert!(
            (counter - 150.0).abs() < 0.001,
            "unexpected counter {counter}"
        );
        Ok(())
    }

    #[test]
    fn decay_pruning_respects_stride_pin_and_hidden_state() {
        let scores = vec![0.05; 23];
        let pinned = vec![false; 23];
        let hidden = vec![false; 23];
        let below_stride = decay_and_add_scores(2.0, 1.0, 19, &scores, &pinned, &hidden);
        assert!(below_stride.removed.is_empty());

        let mut pinned = vec![false; 23];
        pinned[21] = true;
        let mut hidden = vec![false; 23];
        hidden[20] = true;
        // Indices 20 and 21 are protected, so index 22 is the 21st visible
        // low-score candidate and is the one removed.
        let protected = decay_and_add_scores(2.0, 1.0, 20, &scores, &pinned, &hidden);
        assert_eq!(protected.removed, vec![22]);
    }

    #[test]
    fn new_folder_usage_sees_action_advanced_by_add_item() -> WincentResult<()> {
        let mut entries = Vec::new();
        for index in 0..21_u32 {
            entries.push((
                1 + index,
                format!("C:\\Work\\Low{index:02}"),
                -1,
                1 + index as i32,
                0.05,
                3,
                0,
            ));
        }
        let borrowed: Vec<_> = entries
            .iter()
            .map(|(id, path, pin, rank, score, count, hide)| {
                (*id, path.as_str(), *pin, *rank, *score, *count, *hide)
            })
            .collect();

        // AddItem advances the action counter from 19 to 20 before the parent
        // AddPoints call, so the 20-stride prune runs and removes candidate 21.
        let stream_ids: Vec<u32> = (1..=21).collect();
        let (original, parsed) = frequent_cfb_with_config(&borrowed, 19, &stream_ids)?;
        let rewritten = build_folder_usage_cfb(&original, &parsed, "C:\\Work\\NewParent", 22)?;
        let parsed = parse_bytes_with_kind(rewritten, DestListKind::FrequentFolders)?;
        assert_eq!(parsed.cfb_entries().len(), 21);
        assert!(
            parsed
                .cfb_entries()
                .iter()
                .all(|entry| entry.path() != "C:\\Work\\Low19")
        );
        assert!(
            parsed
                .cfb_entries()
                .iter()
                .any(|entry| entry.path() == "C:\\Work\\Low20")
        );
        assert!(parsed.cfb_info().stream("14").is_none());
        assert_eq!(parsed.dest_list().add_delete_action_count(), 22);

        // At action 20 AddItem advances to 21, so the stride gate stays off
        // and all 21 low-score entries survive.
        let (original, parsed) = frequent_cfb_with_config(&borrowed, 20, &[])?;
        let rewritten =
            build_folder_usage_cfb(&original, &parsed, "C:\\Work\\NewParentTwenty", 22)?;
        let parsed = parse_bytes_with_kind(rewritten, DestListKind::FrequentFolders)?;
        assert_eq!(parsed.cfb_entries().len(), 22);
        assert_eq!(parsed.dest_list().add_delete_action_count(), 22);
        Ok(())
    }

    fn build_folder_usage_cfb(
        original: &[u8],
        parsed: &AutomaticDestinations,
        target: &str,
        entry_id: u64,
    ) -> WincentResult<Vec<u8>> {
        let old_dest_list = parsed
            .cfb_info()
            .stream("DestList")
            .expect("test DestList stream")
            .data();
        let numeric = shell_link_with_tracker();
        let built = build_dest_list_with_removed_streams(
            parsed.dest_list().entries(),
            old_dest_list,
            target,
            &numeric,
            DestListKind::FrequentFolders,
            4,
            entry_id,
            AddMode::FolderUsage,
        )?;
        replace_cfb_streams(
            original.to_vec(),
            &built.dest_list_bytes,
            &built.stream_name,
            &numeric,
            4,
            &built.removed_stream_names,
        )
    }

    #[test]
    fn add_item_overflow_prunes_unpinned_visible_entries_above_index_1000() -> WincentResult<()> {
        let entries: Vec<_> = (1..=2000_u32)
            .map(|id| (id, format!("C:\\Work\\Entry{id:04}"), -1, 0, 1.0, 3, 0))
            .collect();
        let borrowed: Vec<_> = entries
            .iter()
            .map(|(id, path, pin, rank, score, count, hide)| {
                (*id, path.as_str(), *pin, *rank, *score, *count, *hide)
            })
            .collect();
        let (original, parsed) = frequent_cfb_with_config(&borrowed, 7, &[1, 1002, 2000])?;

        let (pruned, parsed) =
            prune_add_item_overflow(original, parsed, DestListKind::FrequentFolders)?;
        let entries = parsed.cfb_entries();
        assert_eq!(entries.len(), 1001);
        assert_eq!(parsed.dest_list().declared_entry_count(), 1001);
        assert_eq!(parsed.dest_list().add_delete_action_count(), 1006);
        assert_eq!(
            f32::from_bits(read_u32(
                parsed
                    .cfb_info()
                    .stream("DestList")
                    .expect("DestList")
                    .data(),
                SCORE_COUNTER_OFFSET
            )?),
            1001.0
        );
        assert!(entries.iter().all(|entry| entry.entry_id() <= 1001));
        let parsed_pruned = parse_bytes_with_kind(pruned, DestListKind::FrequentFolders)?;
        assert!(parsed_pruned.cfb_info().stream("3ea").is_none());
        assert!(parsed_pruned.cfb_info().stream("7d0").is_none());
        assert!(parsed_pruned.cfb_info().stream("1").is_some());
        Ok(())
    }

    #[test]
    fn add_item_overflow_fails_when_no_tail_entry_can_be_pruned() -> WincentResult<()> {
        let directory = tempfile::tempdir()?;
        let target = directory.path().join("OverflowTarget");
        std::fs::create_dir(&target)?;
        let target_path = target.to_string_lossy().into_owned();
        let entries: Vec<_> = (1..=2000_u32)
            .map(|id| {
                let pin_status = if id > 1001 { 0 } else { -1 };
                (
                    id,
                    format!("C:\\Work\\Entry{id:04}"),
                    pin_status,
                    0,
                    1.0,
                    3,
                    0,
                )
            })
            .collect();
        let borrowed: Vec<_> = entries
            .iter()
            .map(|(id, path, pin, rank, score, count, hide)| {
                (*id, path.as_str(), *pin, *rank, *score, *count, *hide)
            })
            .collect();
        let (original, _) = frequent_cfb_with_config(&borrowed, 7, &[])?;

        let error = rewrite_add_entry_bytes(
            original,
            DestListKind::FrequentFolders,
            QuickAccess::FrequentFolders,
            &target_path,
            std::time::Duration::from_secs(10),
            AddMode::FolderUsage,
        )
        .unwrap_err();

        assert!(
            matches!(&error, WincentError::DestListParse(message) if message.contains("2000")),
            "unexpected error: {error:?}"
        );
        Ok(())
    }

    #[test]
    fn rejects_shell_link_without_tracker_block() {
        let error = build_dest_list(
            &[],
            &empty_dest_list(0.0, 0),
            "C:\\Work\\report.txt",
            &[0; 0x4c],
            DestListKind::RecentFiles,
            4,
            1,
            AddMode::RecentFile,
        )
        .unwrap_err();

        assert!(
            matches!(error, WincentError::DestListParse(message) if message.contains("TrackerDataBlock"))
        );
    }

    #[test]
    fn v6_initialization_creates_four_byte_property_store() -> WincentResult<()> {
        let original = {
            let mut compound =
                cfb::CompoundFile::create_with_version(cfb::Version::V3, Cursor::new(Vec::new()))
                    .expect("create test CFB");
            compound.create_stream("/DestList").expect("DestList");
            compound.flush().expect("flush test CFB");
            compound.into_inner().into_inner()
        };
        let (dest_list, stream_name) = build_dest_list(
            &[],
            &[],
            "C:\\Work\\first.txt",
            &shell_link_with_tracker(),
            DestListKind::RecentFiles,
            6,
            1,
            AddMode::RecentFile,
        )?;
        let rewritten = replace_cfb_streams(
            original,
            &dest_list,
            &stream_name,
            &shell_link_with_tracker(),
            6,
            &[],
        )?;
        let mut compound = cfb::CompoundFile::open(Cursor::new(rewritten))?;
        let mut property_store = Vec::new();
        compound
            .open_stream(format!("/{DEST_LIST_PROPERTY_STORE_STREAM}"))?
            .read_to_end(&mut property_store)?;
        assert_eq!(property_store, [0_u8; 4]);
        Ok(())
    }

    #[test]
    fn v6_append_preserves_an_existing_property_store() -> WincentResult<()> {
        let property_store_data = [1_u8, 2, 3, 4];
        let original = {
            let mut compound =
                cfb::CompoundFile::create_with_version(cfb::Version::V3, Cursor::new(Vec::new()))
                    .expect("create test CFB");
            compound.create_stream("/DestList").expect("DestList");
            compound
                .create_stream(format!("/{DEST_LIST_PROPERTY_STORE_STREAM}"))
                .expect("DestListPropertyStore")
                .write_all(&property_store_data)
                .expect("write property store");
            compound.flush().expect("flush test CFB");
            compound.into_inner().into_inner()
        };
        let numeric = shell_link_with_tracker();
        let (dest_list, stream_name) = build_dest_list(
            &[],
            &[],
            "C:\\Work\\first.txt",
            &numeric,
            DestListKind::RecentFiles,
            6,
            1,
            AddMode::RecentFile,
        )?;
        let rewritten = replace_cfb_streams(original, &dest_list, &stream_name, &numeric, 6, &[])?;
        let parsed = parse_bytes_with_kind(rewritten.clone(), DestListKind::RecentFiles)?;
        assert_eq!(parsed.dest_list().version(), 6);
        assert!(parsed.dest_list().entries()[0].checksum_valid());
        assert_eq!(
            parsed
                .cfb_info()
                .stream(DEST_LIST_PROPERTY_STORE_STREAM)
                .map(|stream| stream.data()),
            Some(property_store_data.as_slice())
        );
        Ok(())
    }

    #[test]
    fn complete_rewrite_contains_all_streams_before_commit() -> WincentResult<()> {
        let old_dest_list = empty_dest_list(2.0, 4);
        let new_dest_list = empty_dest_list(3.0, 6);
        let numeric = b"numeric-stream";
        let original = {
            let cursor = Cursor::new(Vec::new());
            let mut compound = cfb::CompoundFile::create_with_version(cfb::Version::V3, cursor)
                .expect("create test CFB");
            compound
                .create_stream("/DestList")
                .expect("create DestList")
                .write_all(&old_dest_list)
                .expect("write old DestList");
            compound
                .create_stream("/Keep")
                .expect("create unrelated stream")
                .write_all(b"keep")
                .expect("write unrelated stream");
            compound.flush().expect("flush test CFB");
            compound.into_inner().into_inner()
        };
        let rewritten = replace_cfb_streams(original, &new_dest_list, "4", numeric, 4, &[])?;

        let mut compound =
            cfb::CompoundFile::open(Cursor::new(rewritten)).expect("open rewritten test CFB");
        let mut actual_dest_list = Vec::new();
        compound
            .open_stream("/DestList")
            .expect("open DestList")
            .read_to_end(&mut actual_dest_list)
            .expect("read DestList");
        let mut actual_numeric = Vec::new();
        compound
            .open_stream("/4")
            .expect("open numeric stream")
            .read_to_end(&mut actual_numeric)
            .expect("read numeric stream");
        let mut unrelated = Vec::new();
        compound
            .open_stream("/Keep")
            .expect("open unrelated stream")
            .read_to_end(&mut unrelated)
            .expect("read unrelated stream");

        assert_eq!(actual_dest_list, new_dest_list);
        assert_eq!(actual_numeric, numeric);
        assert_eq!(unrelated, b"keep");
        Ok(())
    }

    fn frequent_cfb_with_pinned_ranks() -> WincentResult<(Vec<u8>, AutomaticDestinations)> {
        frequent_cfb_with_entries(&[
            (1, "C:\\Work\\Pinned", 0, 4),
            (2, "C:\\Work\\Frequent", -1, 0),
            (3, "C:\\Work\\Later", -1, 1),
        ])
    }

    fn frequent_cfb_with_entries(
        entries: &[(u32, &str, i32, i32)],
    ) -> WincentResult<(Vec<u8>, AutomaticDestinations)> {
        let scored: Vec<_> = entries
            .iter()
            .map(|(id, path, pin_status, rank)| (*id, *path, *pin_status, *rank, 3.0, 3))
            .collect();
        frequent_cfb_with_scored_entries(&scored)
    }

    fn frequent_cfb_with_scored_entries(
        entries: &[(u32, &str, i32, i32, f32, u32)],
    ) -> WincentResult<(Vec<u8>, AutomaticDestinations)> {
        let expanded: Vec<_> = entries
            .iter()
            .map(|(id, path, pin, rank, score, count)| {
                (*id, *path, *pin, *rank, *score, *count, 0_u32)
            })
            .collect();
        frequent_cfb_with_config(&expanded, 7, &[])
    }

    fn frequent_cfb_with_config(
        entries: &[(u32, &str, i32, i32, f32, u32, u32)],
        action_count: u64,
        stream_ids: &[u32],
    ) -> WincentResult<(Vec<u8>, AutomaticDestinations)> {
        let mut dest_list = vec![0u8; DEST_LIST_HEADER_LEN];
        write_u32(&mut dest_list, 0, 4)?;
        write_u32(&mut dest_list, ENTRY_COUNT_OFFSET, entries.len() as u32)?;
        write_u32(
            &mut dest_list,
            PINNED_COUNT_OFFSET,
            entries
                .iter()
                .filter(|(_, _, pin, _, _, _, _)| *pin >= 0)
                .count() as u32,
        )?;
        write_u32(
            &mut dest_list,
            SCORE_COUNTER_OFFSET,
            entries
                .iter()
                .map(|(_, _, _, _, score, _, _)| *score)
                .sum::<f32>()
                .to_bits(),
        )?;
        write_u64(
            &mut dest_list,
            LAST_ENTRY_ID_OFFSET,
            entries
                .iter()
                .map(|(id, _, _, _, _, _, _)| u64::from(*id))
                .max()
                .unwrap_or(0),
        )?;
        write_u64(&mut dest_list, ACTION_COUNT_OFFSET, action_count)?;
        for (id, path, pin_status, rank, score, count, hide) in entries {
            dest_list.extend_from_slice(&test_frequent_entry_with_hide(
                *id,
                path,
                *pin_status,
                *rank,
                *score,
                *count,
                *hide,
            )?);
        }

        let mut compound =
            cfb::CompoundFile::create_with_version(cfb::Version::V3, Cursor::new(Vec::new()))
                .map_err(WincentError::Io)?;
        compound
            .create_stream("/DestList")?
            .write_all(&dest_list)
            .map_err(WincentError::Io)?;
        for id in stream_ids {
            compound
                .create_stream(format!("/{id:x}"))?
                .write_all(b"test shell link")
                .map_err(WincentError::Io)?;
        }
        compound.flush().map_err(WincentError::Io)?;
        let original = compound.into_inner().into_inner();
        let parsed = parse_bytes_with_kind(original.clone(), DestListKind::FrequentFolders)?;
        Ok((original, parsed))
    }

    #[allow(clippy::too_many_arguments)]
    fn test_frequent_entry_with_hide(
        id: u32,
        path: &str,
        pin_status: i32,
        rank: i32,
        score: f32,
        count: u32,
        hide: u32,
    ) -> WincentResult<Vec<u8>> {
        let path_bytes: Vec<u8> = path.encode_utf16().flat_map(u16::to_le_bytes).collect();
        let mut entry = vec![0u8; ENTRY_FIXED_LEN + path_bytes.len() + 4];
        write_u64(&mut entry, 0x58, u64::from(id))?;
        write_u32(&mut entry, 0x60, score.to_bits())?;
        write_i32(&mut entry, 0x6c, pin_status)?;
        write_i32(&mut entry, 0x70, rank)?;
        write_u32(&mut entry, 0x74, count)?;
        write_u32(&mut entry, 0x78, hide)?;
        let path_chars = u16::try_from(path.encode_utf16().count())
            .map_err(|_| WincentError::DestListParse("test path is too long".to_string()))?;
        entry[0x80..0x82].copy_from_slice(&path_chars.to_le_bytes());
        entry[0x82..0x82 + path_bytes.len()].copy_from_slice(&path_bytes);
        let checksum = entry_crc64(&entry)?;
        write_u64(&mut entry, 0, checksum)?;
        Ok(entry)
    }

    fn empty_dest_list(counter: f32, action_count: u64) -> Vec<u8> {
        let mut dest_list = vec![0u8; DEST_LIST_HEADER_LEN];
        write_u32(&mut dest_list, 0, 4).expect("version field");
        write_u32(&mut dest_list, SCORE_COUNTER_OFFSET, counter.to_bits()).expect("counter field");
        write_u64(&mut dest_list, ACTION_COUNT_OFFSET, action_count).expect("action field");
        dest_list
    }

    fn shell_link_with_tracker() -> Vec<u8> {
        let mut link = vec![0u8; 0x4c + 0x60];
        link[0..4].copy_from_slice(&0x4c_u32.to_le_bytes());
        link[0x4c..0x50].copy_from_slice(&0x60_u32.to_le_bytes());
        link[0x50..0x54].copy_from_slice(&0xa000_0003_u32.to_le_bytes());
        for (index, byte) in link[0x5c..0xac].iter_mut().enumerate() {
            *byte = u8::try_from(index + 1).expect("test tracker byte");
        }
        link
    }
}
