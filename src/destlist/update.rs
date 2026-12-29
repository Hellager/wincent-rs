//! Direct DestList v4/v6 entry visibility, pin-state, and ordering updates.
//!
//! [`rewrite_update_entry_bytes`] selects one staged entry by normalized path
//! and [`rewrite_update_entry_by_id_bytes`] selects it by DestList entry id.
//! Both accept the editor states permitted by
//! `destlist::validation::validate_editor_input`, apply the requested
//! [`DestListItemUpdate`] fields, rebuild the `/DestList` stream, and reparse
//! the result to confirm the changes persisted.
//!
//! Updates rewrite only score, pin status, rank, access count, the raw
//! `reserved_78` field, and optional ordering. Last-access timestamps and
//! numeric Shell Link streams are left untouched, while each entry CRC-64 and
//! the header pinned-count/score-counter fields are recomputed. Position moves
//! operate within one order group: the full list for Recent Files, pinned
//! order for pinned Frequent Folders, and ranked/unranked slots for unpinned
//! Frequent Folders without disturbing pinned or unrelated ranks.

use crate::destlist::parser::{
    DestListEntry, DestListKind, dest_list_entry_checksum, parse_bytes_with_kind,
};
use crate::destlist::{DestListItemUpdate, DestListPosition};
use crate::error::WincentError;
use crate::platform::path::PathComparisonCache;
use crate::{QuickAccess, WincentResult};

const DEST_LIST_HEADER_LEN: usize = 0x20;
const PINNED_COUNT_OFFSET: usize = 0x08;
const SCORE_COUNTER_OFFSET: usize = 0x0c;
const SCORE_OFFSET: usize = 0x60;
const PIN_STATUS_OFFSET: usize = 0x6c;
const RANK_OFFSET: usize = 0x70;
const ACCESS_COUNT_OFFSET: usize = 0x74;
const RESERVED_78_OFFSET: usize = 0x78;

/// Mutable working copy of one DestList entry plus its raw byte range.
#[derive(Clone)]
struct MutableEntry {
    entry_id: u64,
    path: String,
    raw_path: String,
    score: f32,
    pin_status: i32,
    rank: i32,
    access_count: u32,
    raw_bytes: Vec<u8>,
}

/// Updates the staged entry selected by normalized path.
pub(super) fn rewrite_update_entry_bytes(
    original: Vec<u8>,
    kind: DestListKind,
    qa_type: QuickAccess,
    target_path: &str,
    update: DestListItemUpdate,
) -> WincentResult<Vec<u8>> {
    rewrite_selected(
        original,
        kind,
        UpdateSelector::Path {
            qa_type,
            target_path,
        },
        update,
    )
}

/// Updates the staged entry selected by exact DestList entry id.
pub(super) fn rewrite_update_entry_by_id_bytes(
    original: Vec<u8>,
    kind: DestListKind,
    entry_id: u64,
    update: DestListItemUpdate,
) -> WincentResult<Vec<u8>> {
    rewrite_selected(original, kind, UpdateSelector::EntryId(entry_id), update)
}

/// Selector identifying the single DestList entry to update.
#[derive(Clone, Copy)]
enum UpdateSelector<'a> {
    Path {
        qa_type: QuickAccess,
        target_path: &'a str,
    },
    EntryId(u64),
}

/// Applies one selector-driven update and validates the rewritten image.
fn rewrite_selected(
    original: Vec<u8>,
    kind: DestListKind,
    selector: UpdateSelector<'_>,
    update: DestListItemUpdate,
) -> WincentResult<Vec<u8>> {
    let parsed = parse_bytes_with_kind(original.clone(), kind)?;
    super::validation::validate_editor_input(&parsed, kind)?;

    let old_dest_list = parsed
        .cfb_info()
        .stream("DestList")
        .ok_or_else(|| WincentError::DestListParse("missing DestList stream".to_string()))?
        .data();
    let mut entries = mutable_entries(parsed.dest_list().entries(), old_dest_list)?;
    let target_id = select_target_entry_id(&entries, selector)?;
    let target_index = entry_index_by_id(&entries, target_id)?;
    if let Some(score) = update.score() {
        entries[target_index].score = score;
    }
    if let Some(pin_status) = update.pin_status() {
        entries[target_index].pin_status = pin_status;
    }
    if let Some(rank) = update.rank() {
        entries[target_index].rank = rank;
    }
    if let Some(access_count) = update.access_count() {
        entries[target_index].access_count = access_count;
    }
    if let Some(reserved_78) = update.reserved_78() {
        write_u32(
            &mut entries[target_index].raw_bytes,
            RESERVED_78_OFFSET,
            reserved_78,
        )?;
    }
    if let Some(position) = update.position() {
        set_position(&mut entries, target_id, kind, position)?;
    }

    let dest_list_bytes = build_dest_list(old_dest_list, &mut entries)?;
    let rewritten = super::cfb::replace_stream(
        original,
        "/DestList",
        &dest_list_bytes,
        "failed to open writable CFB image",
        Some("failed to replace DestList stream"),
    )?;
    validate_rewritten(
        &rewritten,
        kind,
        parsed.dest_list().entries(),
        target_id,
        update,
    )?;
    Ok(rewritten)
}

/// Resolves `selector` to one unique entry id or reports missing/ambiguous matches.
fn select_target_entry_id(
    entries: &[MutableEntry],
    selector: UpdateSelector<'_>,
) -> WincentResult<u64> {
    let matches: Vec<_> = match selector {
        UpdateSelector::Path {
            qa_type,
            target_path,
        } => {
            let mut path_comparisons = PathComparisonCache::default();
            let matches: Vec<_> = entries
                .iter()
                .filter(|entry| {
                    path_comparisons.paths_equal(&entry.path, target_path)
                        || path_comparisons.paths_equal(&entry.raw_path, target_path)
                })
                .map(|entry| entry.entry_id)
                .collect();
            if matches.is_empty() {
                return Err(WincentError::not_in_quick_access(target_path, qa_type));
            }
            matches
        }
        UpdateSelector::EntryId(entry_id) => entries
            .iter()
            .filter(|entry| entry.entry_id == entry_id)
            .map(|entry| entry.entry_id)
            .collect(),
    };
    match matches.as_slice() {
        [entry_id] => Ok(*entry_id),
        [] => match selector {
            UpdateSelector::EntryId(entry_id) => Err(WincentError::DestListParse(format!(
                "DestList entry id {entry_id} was not found"
            ))),
            UpdateSelector::Path { .. } => unreachable!("path absence handled above"),
        },
        _ => Err(WincentError::DestListParse(
            "multiple raw DestList entries match the update selector".to_string(),
        )),
    }
}

/// Copies parsed entries plus their raw bytes from `dest_list_bytes`.
fn mutable_entries(
    entries: &[DestListEntry],
    dest_list_bytes: &[u8],
) -> WincentResult<Vec<MutableEntry>> {
    entries
        .iter()
        .map(|entry| {
            let end = entry
                .entry_offset()
                .checked_add(entry.entry_len())
                .ok_or_else(|| {
                    WincentError::DestListParse("DestList entry range overflow".to_string())
                })?;
            let raw_bytes = dest_list_bytes
                .get(entry.entry_offset()..end)
                .ok_or_else(|| {
                    WincentError::DestListParse(format!(
                        "invalid DestList entry range 0x{:x}..0x{end:x}",
                        entry.entry_offset()
                    ))
                })?
                .to_vec();
            Ok(MutableEntry {
                entry_id: entry.entry_id(),
                path: entry.path().to_string(),
                raw_path: entry.raw_path().to_string(),
                score: entry.score(),
                pin_status: entry.pin_status(),
                rank: entry.rank(),
                access_count: entry.count(),
                raw_bytes,
            })
        })
        .collect()
}

/// Moves one entry using the list-kind-specific order group semantics.
fn set_position(
    entries: &mut Vec<MutableEntry>,
    target_id: u64,
    kind: DestListKind,
    position: DestListPosition,
) -> WincentResult<()> {
    match kind {
        DestListKind::RecentFiles => move_recent_entry(entries, target_id, position),
        DestListKind::FrequentFolders => {
            let target_index = entry_index_by_id(entries, target_id)?;
            if entries[target_index].pin_status >= 0 {
                move_pinned_entry(entries, target_id, position)
            } else {
                move_unpinned_entry(entries, target_id, position)
            }
        }
        DestListKind::Unknown => Err(WincentError::UnsupportedOperation(
            "unknown DestList kind cannot be reordered".to_string(),
        )),
    }
}

/// Moves a Recent Files entry within the full raw MRU list.
fn move_recent_entry(
    entries: &mut Vec<MutableEntry>,
    target_id: u64,
    position: DestListPosition,
) -> WincentResult<()> {
    let target_index = entry_index_by_id(entries, target_id)?;
    let destination = position_index(position, entries.len())?;
    let target = entries.remove(target_index);
    entries.insert(destination, target);
    Ok(())
}

/// Reorders pinned Frequent Folders and reassigns contiguous pin order.
fn move_pinned_entry(
    entries: &mut [MutableEntry],
    target_id: u64,
    position: DestListPosition,
) -> WincentResult<()> {
    let mut ids = pinned_entry_ids(entries, None);
    move_id(&mut ids, target_id, position)?;
    assign_pin_order(entries, &ids)
}

/// Reorders ranked/unranked unpinned slots and reassigns contiguous ranks.
fn move_unpinned_entry(
    entries: &mut [MutableEntry],
    target_id: u64,
    position: DestListPosition,
) -> WincentResult<()> {
    let mut slots: Vec<_> = entries
        .iter()
        .enumerate()
        .filter(|(_, entry)| {
            entry.pin_status < 0 && (entry.rank >= 0 || entry.entry_id == target_id)
        })
        .map(|(index, _)| index)
        .collect();
    slots.sort_unstable();

    let mut group: Vec<_> = slots.iter().map(|index| entries[*index].clone()).collect();
    group.sort_by(|left, right| {
        rank_sort_key(left)
            .cmp(&rank_sort_key(right))
            .then_with(|| left.entry_id.cmp(&right.entry_id))
    });
    let mut ids: Vec<_> = group.iter().map(|entry| entry.entry_id).collect();
    move_id(&mut ids, target_id, position)?;

    group.sort_by_key(|entry| {
        ids.iter()
            .position(|entry_id| *entry_id == entry.entry_id)
            .unwrap_or(usize::MAX)
    });
    for (rank, entry) in group.iter_mut().enumerate() {
        entry.rank = i32::try_from(rank).map_err(|_| {
            WincentError::DestListParse("Frequent Folder rank overflow".to_string())
        })?;
    }
    for (slot, entry) in slots.into_iter().zip(group) {
        entries[slot] = entry;
    }
    Ok(())
}

/// Returns pinned entry ids ordered by pin status, skipping `excluded`.
fn pinned_entry_ids(entries: &[MutableEntry], excluded: Option<u64>) -> Vec<u64> {
    let mut indexed: Vec<_> = entries
        .iter()
        .enumerate()
        .filter(|(_, entry)| entry.pin_status >= 0 && Some(entry.entry_id) != excluded)
        .collect();
    indexed.sort_by(|(left_index, left), (right_index, right)| {
        left.pin_status
            .cmp(&right.pin_status)
            .then_with(|| left_index.cmp(right_index))
    });
    indexed
        .into_iter()
        .map(|(_, entry)| entry.entry_id)
        .collect()
}

/// Assigns zero-based pin order values to `ids` in sequence.
fn assign_pin_order(entries: &mut [MutableEntry], ids: &[u64]) -> WincentResult<()> {
    for (order, entry_id) in ids.iter().copied().enumerate() {
        let index = entry_index_by_id(entries, entry_id)?;
        entries[index].pin_status = i32::try_from(order).map_err(|_| {
            WincentError::DestListParse("Frequent Folder pin order overflow".to_string())
        })?;
    }
    Ok(())
}

/// Sorts unranked (`rank < 0`) entries after ranked ones.
fn rank_sort_key(entry: &MutableEntry) -> i32 {
    if entry.rank < 0 { i32::MAX } else { entry.rank }
}

/// Moves `target_id` within an ordered id sequence to `position`.
fn move_id(ids: &mut Vec<u64>, target_id: u64, position: DestListPosition) -> WincentResult<()> {
    let current = ids
        .iter()
        .position(|entry_id| *entry_id == target_id)
        .ok_or_else(|| {
            WincentError::DestListParse("target entry is not in its order group".to_string())
        })?;
    let destination = position_index(position, ids.len())?;
    let entry_id = ids.remove(current);
    ids.insert(destination, entry_id);
    Ok(())
}

/// Converts `position` to a validated zero-based index within `len` entries.
fn position_index(position: DestListPosition, len: usize) -> WincentResult<usize> {
    if len == 0 {
        return Err(WincentError::DestListParse(
            "cannot position an entry in an empty list".to_string(),
        ));
    }
    match position {
        DestListPosition::First => Ok(0),
        DestListPosition::Last => Ok(len - 1),
        DestListPosition::Index(index) if index < len => Ok(index),
        DestListPosition::Index(index) => Err(WincentError::InvalidArgument(format!(
            "DestList position {index} is outside the {len}-entry group"
        ))),
    }
}

/// Returns the index of the entry with `target_id`.
fn entry_index_by_id(entries: &[MutableEntry], target_id: u64) -> WincentResult<usize> {
    entries
        .iter()
        .position(|entry| entry.entry_id == target_id)
        .ok_or_else(|| {
            WincentError::DestListParse("target entry disappeared during update".to_string())
        })
}

/// Rebuilds the DestList stream with updated fields, checksums, and header counts.
fn build_dest_list(old_dest_list: &[u8], entries: &mut [MutableEntry]) -> WincentResult<Vec<u8>> {
    if old_dest_list.len() < DEST_LIST_HEADER_LEN {
        return Err(WincentError::DestListParse(
            "DestList stream is shorter than its header".to_string(),
        ));
    }
    let mut result = old_dest_list[..DEST_LIST_HEADER_LEN].to_vec();
    for entry in entries.iter_mut() {
        write_u32(&mut entry.raw_bytes, SCORE_OFFSET, entry.score.to_bits())?;
        write_i32(&mut entry.raw_bytes, PIN_STATUS_OFFSET, entry.pin_status)?;
        write_i32(&mut entry.raw_bytes, RANK_OFFSET, entry.rank)?;
        write_u32(
            &mut entry.raw_bytes,
            ACCESS_COUNT_OFFSET,
            entry.access_count,
        )?;
        let checksum = entry_crc64(&entry.raw_bytes)?;
        write_u64(&mut entry.raw_bytes, 0, checksum)?;
        result.extend_from_slice(&entry.raw_bytes);
    }
    let pinned_count = u32::try_from(entries.iter().filter(|entry| entry.pin_status >= 0).count())
        .map_err(|_| WincentError::DestListParse("pinned entry count overflow".to_string()))?;
    write_u32(&mut result, PINNED_COUNT_OFFSET, pinned_count)?;
    let score_counter = entries.iter().map(|entry| entry.score).sum::<f32>();
    write_u32(&mut result, SCORE_COUNTER_OFFSET, score_counter.to_bits())?;
    Ok(result)
}

/// Reparses rewritten bytes and verifies the requested updates persisted.
fn validate_rewritten(
    rewritten: &[u8],
    kind: DestListKind,
    original_entries: &[DestListEntry],
    target_id: u64,
    update: DestListItemUpdate,
) -> WincentResult<()> {
    let parsed = parse_bytes_with_kind(rewritten.to_vec(), kind)?;
    let entries = parsed.dest_list().entries();
    super::validation::validate_writer_input(&parsed, kind)?;
    if entries.len() != original_entries.len() {
        return Err(WincentError::DestListParse(
            "direct update changed the DestList entry count".to_string(),
        ));
    }
    for original in original_entries {
        let current = entries
            .iter()
            .find(|entry| entry.entry_id() == original.entry_id())
            .ok_or_else(|| {
                WincentError::DestListParse(format!(
                    "direct update lost entry {}",
                    original.entry_id()
                ))
            })?;
        if current.last_access_filetime() != original.last_access_filetime() {
            return Err(WincentError::DestListParse(
                "direct update changed last-interaction time".to_string(),
            ));
        }
    }
    let target = entries
        .iter()
        .find(|entry| entry.entry_id() == target_id)
        .ok_or_else(|| {
            WincentError::DestListParse("updated target entry is missing".to_string())
        })?;
    if let Some(score) = update.score() {
        if target.score().to_bits() != score.to_bits() {
            return Err(WincentError::DestListParse(
                "updated target score did not persist".to_string(),
            ));
        }
    }
    if let Some(pin_status) = update.pin_status() {
        if target.pin_status() != pin_status {
            return Err(WincentError::DestListParse(
                "updated target pin status did not persist".to_string(),
            ));
        }
    }
    if let Some(rank) = update.rank() {
        if target.rank() != rank {
            return Err(WincentError::DestListParse(
                "updated target rank did not persist".to_string(),
            ));
        }
    }
    if let Some(access_count) = update.access_count() {
        if target.count() != access_count {
            return Err(WincentError::DestListParse(
                "updated target access count did not persist".to_string(),
            ));
        }
    }
    if let Some(reserved_78) = update.reserved_78() {
        if target.hide() != Some(reserved_78) {
            return Err(WincentError::DestListParse(
                "updated target reserved_78 did not persist".to_string(),
            ));
        }
    }
    Ok(())
}

/// Computes an entry CRC-64 or reports an entry shorter than its CRC span.
fn entry_crc64(entry: &[u8]) -> WincentResult<u64> {
    dest_list_entry_checksum(entry).ok_or_else(|| {
        WincentError::DestListParse("DestList entry is shorter than its CRC span".to_string())
    })
}

/// Writes a little-endian `i32` field into an entry byte slice.
fn write_i32(data: &mut [u8], offset: usize, value: i32) -> WincentResult<()> {
    write_bytes(data, offset, &value.to_le_bytes(), "i32")
}

/// Writes a little-endian `u32` field into an entry byte slice.
fn write_u32(data: &mut [u8], offset: usize, value: u32) -> WincentResult<()> {
    write_bytes(data, offset, &value.to_le_bytes(), "u32")
}

/// Writes a little-endian `u64` field into an entry byte slice.
fn write_u64(data: &mut [u8], offset: usize, value: u64) -> WincentResult<()> {
    write_bytes(data, offset, &value.to_le_bytes(), "u64")
}

/// Writes `value` at `offset` with a checked range and field-name diagnostic.
fn write_bytes(data: &mut [u8], offset: usize, value: &[u8], name: &str) -> WincentResult<()> {
    let end = offset
        .checked_add(value.len())
        .ok_or_else(|| WincentError::DestListParse(format!("{name} offset overflow")))?;
    let bytes = data.get_mut(offset..end).ok_or_else(|| {
        WincentError::DestListParse(format!("missing {name} at DestList offset 0x{offset:x}"))
    })?;
    bytes.copy_from_slice(value);
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::io::{Cursor, Write};

    #[derive(Clone, Copy)]
    struct TestEntry<'a> {
        id: u64,
        path: &'a str,
        score: f32,
        last_access_filetime: u64,
        pin_status: i32,
        rank: i32,
        access_count: u32,
        reserved_78: u32,
    }

    #[test]
    fn recent_update_hides_and_moves_entry_without_changing_score_or_time() -> WincentResult<()> {
        let source = build_test_cfb(&[
            test_entry(1, "C:\\Work\\a.txt", 1.0, 100, -1, -1, 1),
            test_entry(2, "C:\\Work\\b.txt", 2.0, 200, -1, -1, 2),
        ]);
        let update = DestListItemUpdate::new()
            .with_ordinary_candidate_hidden(true)
            .with_position(DestListPosition::First);

        let rewritten = rewrite_update_entry_bytes(
            source,
            DestListKind::RecentFiles,
            QuickAccess::RecentFiles,
            "c:/work/b.txt",
            update,
        )?;
        let parsed = parse_bytes_with_kind(rewritten, DestListKind::RecentFiles)?;
        let entries = parsed.dest_list().entries();

        assert_eq!(entries[0].entry_id(), 2);
        assert_eq!(entries[0].hide(), Some(1));
        assert_eq!(entries[0].score(), 2.0);
        assert_eq!(entries[0].last_access_filetime(), Some(200));
        assert!(parsed.cfb_info().stream("2").is_some());
        Ok(())
    }

    #[test]
    fn frequent_update_writes_pin_status_without_normalizing_it() -> WincentResult<()> {
        let source = build_test_cfb(&[
            test_entry(1, "C:\\Pinned", 5.0, 100, 0, 1, 4),
            test_entry(2, "C:\\Frequent", 3.0, 200, -1, 0, 3),
        ]);

        let rewritten = rewrite_update_entry_bytes(
            source,
            DestListKind::FrequentFolders,
            QuickAccess::FrequentFolders,
            "C:\\Frequent",
            DestListItemUpdate::new().with_pin_status(0),
        )?;
        let parsed = parse_bytes_with_kind(rewritten, DestListKind::FrequentFolders)?;
        let target = entry_by_id(parsed.dest_list().entries(), 2);

        assert_eq!(parsed.dest_list().pinned_entry_count(), 2);
        assert_eq!(target.pin_order(), Some(0));
        assert_eq!(target.score(), 3.0);
        assert_eq!(target.last_access_filetime(), Some(200));
        assert_eq!(target.count(), 3);
        Ok(())
    }

    #[test]
    fn frequent_update_unpins_without_deleting_entry_or_stream() -> WincentResult<()> {
        let source = build_test_cfb(&[
            test_entry(1, "C:\\Pinned", 0.0, 0, 0, 1, 0),
            test_entry(2, "C:\\Frequent", 3.0, 200, -1, 0, 3),
        ]);

        let rewritten = rewrite_update_entry_bytes(
            source,
            DestListKind::FrequentFolders,
            QuickAccess::FrequentFolders,
            "C:\\Pinned",
            DestListItemUpdate::new().with_pin_status(-1),
        )?;
        let parsed = parse_bytes_with_kind(rewritten, DestListKind::FrequentFolders)?;
        let target = entry_by_id(parsed.dest_list().entries(), 1);

        assert_eq!(parsed.dest_list().declared_entry_count(), 2);
        assert_eq!(parsed.dest_list().pinned_entry_count(), 0);
        assert!(!target.is_pinned());
        assert_eq!(target.rank(), 1);
        assert_eq!(target.count(), 0);
        assert_eq!(target.score(), 0.0);
        assert_eq!(target.last_access_filetime(), Some(0));
        assert!(parsed.cfb_info().stream("1").is_some());
        Ok(())
    }

    #[test]
    fn frequent_unpinned_position_update_preserves_pinned_ranks() -> WincentResult<()> {
        let source = build_test_cfb(&[
            test_entry(1, "C:\\Pinned0", 0.0, 100, 0, 4, 3),
            test_entry(2, "C:\\Pinned1", 0.0, 100, 1, 5, 3),
            test_entry(3, "C:\\First", 3.0, 100, -1, 0, 3),
            test_entry(4, "C:\\Second", 3.0, 200, -1, 1, 3),
            test_entry(5, "C:\\Third", 3.0, 300, -1, 2, 3),
        ]);

        let rewritten = rewrite_update_entry_bytes(
            source,
            DestListKind::FrequentFolders,
            QuickAccess::FrequentFolders,
            "C:\\Third",
            DestListItemUpdate::new().with_position(DestListPosition::First),
        )?;
        let parsed = parse_bytes_with_kind(rewritten, DestListKind::FrequentFolders)?;
        let entries = parsed.dest_list().entries();

        assert_eq!(entry_by_id(entries, 1).rank(), 4);
        assert_eq!(entry_by_id(entries, 2).rank(), 5);
        assert_eq!(entry_by_id(entries, 5).rank(), 0);
        assert_eq!(entry_by_id(entries, 3).rank(), 1);
        assert_eq!(entry_by_id(entries, 4).rank(), 2);
        Ok(())
    }

    #[test]
    fn frequent_pinned_position_update_preserves_all_ranks() -> WincentResult<()> {
        let source = build_test_cfb(&[
            test_entry(1, "C:\\Pinned0", 0.0, 100, 0, 4, 3),
            test_entry(2, "C:\\Pinned1", 0.0, 100, 1, 5, 3),
            test_entry(3, "C:\\First", 3.0, 100, -1, 0, 3),
            test_entry(4, "C:\\Second", 3.0, 200, -1, 1, 3),
        ]);

        let rewritten = rewrite_update_entry_bytes(
            source,
            DestListKind::FrequentFolders,
            QuickAccess::FrequentFolders,
            "C:\\Pinned1",
            DestListItemUpdate::new().with_position(DestListPosition::First),
        )?;
        let parsed = parse_bytes_with_kind(rewritten, DestListKind::FrequentFolders)?;
        let entries = parsed.dest_list().entries();

        assert_eq!(entry_by_id(entries, 2).pin_order(), Some(0));
        assert_eq!(entry_by_id(entries, 1).pin_order(), Some(1));
        assert_eq!(entry_by_id(entries, 1).rank(), 4);
        assert_eq!(entry_by_id(entries, 2).rank(), 5);
        assert_eq!(entry_by_id(entries, 3).rank(), 0);
        assert_eq!(entry_by_id(entries, 4).rank(), 1);
        Ok(())
    }

    #[test]
    fn frequent_update_allows_reserved_78_on_pinned_entry() -> WincentResult<()> {
        let source = build_test_cfb(&[
            test_entry(1, "C:\\Pinned", 5.0, 100, 0, 1, 4),
            test_entry(2, "C:\\Frequent", 3.0, 200, -1, 0, 3),
        ]);

        let rewritten = rewrite_update_entry_bytes(
            source,
            DestListKind::FrequentFolders,
            QuickAccess::FrequentFolders,
            "C:\\Pinned",
            DestListItemUpdate::new().with_reserved_78(7),
        )?;
        let parsed = parse_bytes_with_kind(rewritten, DestListKind::FrequentFolders)?;
        let target = entry_by_id(parsed.dest_list().entries(), 1);

        assert_eq!(target.hide(), Some(7));
        Ok(())
    }

    #[test]
    fn frequent_update_can_unpin_and_hide_without_deleting() -> WincentResult<()> {
        let source = build_test_cfb(&[
            test_entry(1, "C:\\Pinned", 5.0, 100, 0, 1, 4),
            test_entry(2, "C:\\Frequent", 3.0, 200, -1, 0, 3),
        ]);

        let rewritten = rewrite_update_entry_bytes(
            source,
            DestListKind::FrequentFolders,
            QuickAccess::FrequentFolders,
            "C:\\Pinned",
            DestListItemUpdate::new()
                .with_pin_status(-1)
                .with_ordinary_candidate_hidden(true),
        )?;
        let parsed = parse_bytes_with_kind(rewritten, DestListKind::FrequentFolders)?;
        let target = entry_by_id(parsed.dest_list().entries(), 1);

        assert!(!target.is_pinned());
        assert_eq!(target.hide(), Some(1));
        assert!(parsed.cfb_info().stream("1").is_some());
        Ok(())
    }

    #[test]
    fn frequent_unpinned_move_updates_rank_and_candidate_sequence() -> WincentResult<()> {
        let source = build_test_cfb(&[
            test_entry(1, "C:\\Pinned", 5.0, 100, 0, 2, 4),
            test_entry(2, "C:\\First", 3.0, 200, -1, 0, 3),
            test_entry(3, "C:\\Second", 3.0, 300, -1, 1, 3),
        ]);

        let rewritten = rewrite_update_entry_bytes(
            source,
            DestListKind::FrequentFolders,
            QuickAccess::FrequentFolders,
            "C:\\Second",
            DestListItemUpdate::new().with_position(DestListPosition::First),
        )?;
        let parsed = parse_bytes_with_kind(rewritten, DestListKind::FrequentFolders)?;
        let entries = parsed.dest_list().entries();

        assert_eq!(entries[1].entry_id(), 3);
        assert_eq!(entries[1].rank(), 0);
        assert_eq!(entries[2].entry_id(), 2);
        assert_eq!(entries[2].rank(), 1);
        assert_eq!(entries[1].score(), 3.0);
        assert_eq!(entries[1].last_access_filetime(), Some(300));
        Ok(())
    }

    #[test]
    fn v6_update_preserves_version_and_reorders_unpinned_entries() -> WincentResult<()> {
        let source = build_test_cfb_with_version(
            &[
                test_entry(1, "C:\\First", 3.0, 100, -1, 0, 3),
                test_entry(2, "C:\\Second", 4.0, 200, -1, 1, 3),
            ],
            6,
        );

        let rewritten = rewrite_update_entry_bytes(
            source,
            DestListKind::FrequentFolders,
            QuickAccess::FrequentFolders,
            "C:\\Second",
            DestListItemUpdate::new()
                .with_score(7.5)
                .with_access_count(9)
                .with_ordinary_candidate_hidden(true)
                .with_position(DestListPosition::First),
        )?;
        let parsed = parse_bytes_with_kind(rewritten, DestListKind::FrequentFolders)?;
        let entries = parsed.dest_list().entries();
        let target = entry_by_id(entries, 2);

        assert_eq!(parsed.dest_list().version(), 6);
        assert_eq!(entries[0].entry_id(), 2);
        assert_eq!(target.rank(), 0);
        assert_eq!(target.score(), 7.5);
        assert_eq!(target.count(), 9);
        assert_eq!(target.hide(), Some(1));
        assert!(target.checksum_valid());
        assert!(parsed.cfb_info().stream(target.stream_name()).is_some());
        Ok(())
    }

    #[test]
    fn duplicate_paths_are_rejected_as_ambiguous() {
        let source = build_test_cfb(&[
            test_entry(1, "C:\\Work", 3.0, 100, -1, 0, 3),
            test_entry(2, "c:/work/", 3.0, 200, -1, 1, 3),
        ]);

        let error = rewrite_update_entry_bytes(
            source,
            DestListKind::FrequentFolders,
            QuickAccess::FrequentFolders,
            "C:\\Work",
            DestListItemUpdate::new().with_ordinary_candidate_hidden(true),
        )
        .unwrap_err();

        assert!(
            matches!(error, WincentError::DestListParse(message) if message.contains("multiple"))
        );
    }

    #[test]
    fn entry_id_selector_updates_one_duplicate_path() -> WincentResult<()> {
        let source = build_test_cfb(&[
            test_entry(1, "C:\\Work", 3.0, 100, -1, 0, 3),
            test_entry(2, "c:/work/", 4.0, 200, -1, 1, 3),
        ]);

        let rewritten = rewrite_update_entry_by_id_bytes(
            source,
            DestListKind::FrequentFolders,
            2,
            DestListItemUpdate::new().with_score(9.0),
        )?;
        let parsed = parse_bytes_with_kind(rewritten, DestListKind::FrequentFolders)?;

        assert_eq!(entry_by_id(parsed.dest_list().entries(), 1).score(), 3.0);
        assert_eq!(entry_by_id(parsed.dest_list().entries(), 2).score(), 9.0);
        Ok(())
    }

    fn test_entry<'a>(
        id: u64,
        path: &'a str,
        score: f32,
        last_access_filetime: u64,
        pin_status: i32,
        rank: i32,
        access_count: u32,
    ) -> TestEntry<'a> {
        TestEntry {
            id,
            path,
            score,
            last_access_filetime,
            pin_status,
            rank,
            access_count,
            reserved_78: 0,
        }
    }

    fn entry_by_id(entries: &[DestListEntry], entry_id: u64) -> &DestListEntry {
        entries
            .iter()
            .find(|entry| entry.entry_id() == entry_id)
            .expect("test entry should exist")
    }

    fn build_test_cfb(entries: &[TestEntry<'_>]) -> Vec<u8> {
        build_test_cfb_with_version(entries, 4)
    }

    fn build_test_cfb_with_version(entries: &[TestEntry<'_>], version: u32) -> Vec<u8> {
        let mut dest_list = vec![0_u8; DEST_LIST_HEADER_LEN];
        write_test_u32(&mut dest_list, 0, version);
        write_test_u32(&mut dest_list, 0x04, entries.len() as u32);
        write_test_u32(
            &mut dest_list,
            PINNED_COUNT_OFFSET,
            entries.iter().filter(|entry| entry.pin_status >= 0).count() as u32,
        );
        write_test_u32(
            &mut dest_list,
            0x0c,
            entries
                .iter()
                .map(|entry| entry.score)
                .sum::<f32>()
                .to_bits(),
        );
        write_test_u64(
            &mut dest_list,
            0x10,
            entries.last().map_or(0, |entry| entry.id),
        );
        write_test_u64(&mut dest_list, 0x18, 7);
        for entry in entries {
            dest_list.extend_from_slice(&build_test_entry(*entry));
        }

        let cursor = Cursor::new(Vec::new());
        let mut compound = ::cfb::CompoundFile::create_with_version(::cfb::Version::V3, cursor)
            .expect("create test CFB");
        compound
            .create_stream("/DestList")
            .expect("create DestList")
            .write_all(&dest_list)
            .expect("write DestList");
        for entry in entries {
            compound
                .create_stream(format!("/{:x}", entry.id))
                .expect("create numeric stream")
                .write_all(b"test shell link")
                .expect("write numeric stream");
        }
        compound.flush().expect("flush test CFB");
        compound.into_inner().into_inner()
    }

    fn build_test_entry(entry: TestEntry<'_>) -> Vec<u8> {
        let path_bytes: Vec<u8> = entry
            .path
            .encode_utf16()
            .flat_map(u16::to_le_bytes)
            .collect();
        let mut bytes = vec![0_u8; 0x82 + path_bytes.len() + 4];
        write_test_u64(&mut bytes, 0x58, entry.id);
        write_test_u32(&mut bytes, 0x60, entry.score.to_bits());
        write_test_u64(&mut bytes, 0x64, entry.last_access_filetime);
        write_test_u32(&mut bytes, PIN_STATUS_OFFSET, entry.pin_status as u32);
        write_test_u32(&mut bytes, RANK_OFFSET, entry.rank as u32);
        write_test_u32(&mut bytes, ACCESS_COUNT_OFFSET, entry.access_count);
        write_test_u32(&mut bytes, RESERVED_78_OFFSET, entry.reserved_78);
        let path_chars =
            u16::try_from(entry.path.encode_utf16().count()).expect("test path should fit in u16");
        bytes[0x80..0x82].copy_from_slice(&path_chars.to_le_bytes());
        bytes[0x82..0x82 + path_bytes.len()].copy_from_slice(&path_bytes);
        let checksum = entry_crc64(&bytes).expect("test entry should have CRC span");
        write_test_u64(&mut bytes, 0, checksum);
        bytes
    }

    fn write_test_u32(data: &mut [u8], offset: usize, value: u32) {
        data[offset..offset + 4].copy_from_slice(&value.to_le_bytes());
    }

    fn write_test_u64(data: &mut [u8], offset: usize, value: u64) {
        data[offset..offset + 8].copy_from_slice(&value.to_le_bytes());
    }
}
