//! Direct removal from Explorer automatic destination CFB files.
//!
//! [`rewrite_remove_entry_bytes`] is the byte-level staging operation behind
//! `DestListEditSession::remove_entry` in `destlist/edit.rs`. It accepts the
//! editor states permitted by `destlist::validation::validate_editor_input`,
//! removes every DestList entry whose resolved or raw path matches the target,
//! updates the header counters, compacts Frequent Folders rank and pin order,
//! deletes the matching numeric Shell Link streams, and returns a rewritten
//! CFB image. Recent removal leaves retained entries untouched; Frequent
//! removal shifts retained rank/pin-order fields and recomputes their CRC-64
//! checksums.
//!
//! DestList v4 and v6 share the entry layout and removal bookkeeping validated
//! against the project's Windows 10 and Windows 11 experiments. Recent removal
//! leaves the action counter unchanged, while Frequent removal advances it
//! once per removed entry.
//!
//! [`replace_file_atomically`] commits staged bytes by writing a same-directory
//! temporary file, re-verifying the original snapshot under the direct-write
//! guard, and replacing the backing file with `ReplaceFileW`.

use std::fs::{self, OpenOptions};
use std::io::{Cursor, Write};
use std::os::windows::ffi::OsStrExt;
use std::path::Path;

use windows::Win32::Storage::FileSystem::{REPLACEFILE_WRITE_THROUGH, ReplaceFileW};
use windows::core::PCWSTR;

use crate::error::WincentError;
use crate::platform::path::PathComparisonCache;
use crate::{QuickAccess, WincentResult};

use super::parser::{DestListEntry, DestListKind, dest_list_entry_checksum, parse_bytes_with_kind};

const DEST_LIST_HEADER_LEN: usize = 0x20;
const ENTRY_COUNT_OFFSET: usize = 0x04;
const PINNED_COUNT_OFFSET: usize = 0x08;
const SCORE_COUNTER_OFFSET: usize = 0x0c;
const ACTION_COUNT_OFFSET: usize = 0x18;

/// Snapshot of one matching entry needed for header and ordering updates.
#[derive(Debug, Clone)]
struct RemovedEntry {
    offset: usize,
    len: usize,
    stream_name: String,
    pinned: bool,
    pin_order: Option<i32>,
    rank: i32,
    score: f32,
}

/// Removes matching DestList entries and numeric streams from staged CFB bytes.
///
/// Returns [`WincentError::NotInQuickAccess`] when no entry matches
/// `target_path`, and rejects shared numeric streams referenced by both a
/// removed and a retained entry.
pub(super) fn rewrite_remove_entry_bytes(
    original: Vec<u8>,
    kind: DestListKind,
    qa_type: QuickAccess,
    target_path: &str,
) -> WincentResult<Vec<u8>> {
    let parsed = parse_bytes_with_kind(original.clone(), kind)?;
    super::validation::validate_editor_input(&parsed, kind)?;
    let dest_list = parsed.dest_list();

    let mut path_comparisons = PathComparisonCache::default();
    let removed: Vec<RemovedEntry> = dest_list
        .entries()
        .iter()
        .filter(|entry| entry_matches_path(entry, target_path, &mut path_comparisons))
        .map(|entry| RemovedEntry {
            offset: entry.entry_offset(),
            len: entry.entry_len(),
            stream_name: entry.stream_name().to_string(),
            pinned: entry.is_pinned(),
            pin_order: entry.pin_order(),
            rank: entry.rank(),
            score: entry.score(),
        })
        .collect();
    if removed.is_empty() {
        return Err(WincentError::not_in_quick_access(target_path, qa_type));
    }

    for entry in dest_list.entries() {
        if !entry_matches_path(entry, target_path, &mut path_comparisons)
            && removed.iter().any(|removed| {
                removed
                    .stream_name
                    .eq_ignore_ascii_case(entry.stream_name())
            })
        {
            return Err(WincentError::DestListParse(format!(
                "numeric stream {} is referenced by both removed and retained entries",
                entry.stream_name()
            )));
        }
    }

    let mut dest_list_bytes = parsed
        .cfb_info()
        .stream("DestList")
        .ok_or_else(|| WincentError::DestListParse("missing DestList stream".to_string()))?
        .data()
        .to_vec();
    update_header(&mut dest_list_bytes, dest_list.entries(), &removed, kind)?;
    if kind == DestListKind::FrequentFolders {
        compact_frequent_ordering(&mut dest_list_bytes, dest_list.entries(), &removed)?;
    }
    for entry in removed.iter().rev() {
        let end = entry.offset.checked_add(entry.len).ok_or_else(|| {
            WincentError::DestListParse("DestList entry range overflow".to_string())
        })?;
        if entry.offset < DEST_LIST_HEADER_LEN || end > dest_list_bytes.len() {
            return Err(WincentError::DestListParse(format!(
                "invalid DestList entry range 0x{:x}..0x{end:x}",
                entry.offset
            )));
        }
        dest_list_bytes.drain(entry.offset..end);
    }

    let mut compound = ::cfb::CompoundFile::open(Cursor::new(original)).map_err(|error| {
        WincentError::DestListParse(format!("failed to open writable CFB image: {error}"))
    })?;
    {
        let mut stream = compound.create_stream("/DestList").map_err(|error| {
            WincentError::DestListParse(format!("failed to replace DestList stream: {error}"))
        })?;
        stream
            .write_all(&dest_list_bytes)
            .map_err(WincentError::Io)?;
    }
    for stream_name in unique_removed_stream_names(&removed) {
        if parsed.cfb_info().stream(&stream_name).is_some() {
            compound
                .remove_stream(format!("/{stream_name}"))
                .map_err(|error| {
                    WincentError::DestListParse(format!(
                        "failed to remove numeric stream {stream_name}: {error}"
                    ))
                })?;
        }
    }
    compound.flush().map_err(WincentError::Io)?;
    let rewritten = compound.into_inner().into_inner();
    validate_rewritten(
        &rewritten,
        kind,
        target_path,
        &removed,
        &mut path_comparisons,
    )?;
    Ok(rewritten)
}

/// Returns whether `entry` resolves to `target_path` by either path field.
fn entry_matches_path(
    entry: &DestListEntry,
    target_path: &str,
    path_comparisons: &mut PathComparisonCache,
) -> bool {
    path_comparisons.paths_equal(entry.path(), target_path)
        || path_comparisons.paths_equal(entry.raw_path(), target_path)
}

/// Returns removed stream names de-duplicated using ASCII case-insensitive rules.
fn unique_removed_stream_names(entries: &[RemovedEntry]) -> Vec<String> {
    let mut names = Vec::new();
    for entry in entries {
        if !names
            .iter()
            .any(|name: &String| name.eq_ignore_ascii_case(&entry.stream_name))
        {
            names.push(entry.stream_name.clone());
        }
    }
    names
}

/// Updates entry/pinned counts, score counter, and action count for removals.
fn update_header(
    dest_list_bytes: &mut [u8],
    entries: &[DestListEntry],
    removed: &[RemovedEntry],
    kind: DestListKind,
) -> WincentResult<()> {
    if dest_list_bytes.len() < DEST_LIST_HEADER_LEN {
        return Err(WincentError::DestListParse(
            "DestList stream is shorter than its header".to_string(),
        ));
    }

    let entry_count = read_u32_at(dest_list_bytes, ENTRY_COUNT_OFFSET)?;
    let removed_count = u32::try_from(removed.len()).map_err(|_| {
        WincentError::DestListParse("too many entries selected for removal".to_string())
    })?;
    write_u32_at(
        dest_list_bytes,
        ENTRY_COUNT_OFFSET,
        entry_count.checked_sub(removed_count).ok_or_else(|| {
            WincentError::DestListParse("DestList entry count underflow".to_string())
        })?,
    )?;

    let pinned_count = read_u32_at(dest_list_bytes, PINNED_COUNT_OFFSET)?;
    let removed_pinned = u32::try_from(removed.iter().filter(|entry| entry.pinned).count())
        .map_err(|_| WincentError::DestListParse("pinned entry count overflow".to_string()))?;
    write_u32_at(
        dest_list_bytes,
        PINNED_COUNT_OFFSET,
        pinned_count.checked_sub(removed_pinned).ok_or_else(|| {
            WincentError::DestListParse("DestList pinned count underflow".to_string())
        })?,
    )?;

    let current_counter = f32::from_bits(read_u32_at(dest_list_bytes, SCORE_COUNTER_OFFSET)?);
    let removed_score: f32 = removed.iter().map(|entry| entry.score).sum();
    let mut new_counter = current_counter - removed_score;
    if new_counter.is_nan() {
        new_counter = entries
            .iter()
            .filter(|entry| {
                !removed.iter().any(|removed| {
                    removed.offset == entry.entry_offset() && removed.len == entry.entry_len()
                })
            })
            .map(DestListEntry::score)
            .sum();
    }
    if new_counter < 0.0 {
        new_counter = 0.0;
    }
    write_u32_at(dest_list_bytes, SCORE_COUNTER_OFFSET, new_counter.to_bits())?;

    // Observed v4 Recent physical deletion keeps this counter unchanged, while
    // Frequent pinned-entry deletion advances it once per removed entry.
    if kind == DestListKind::FrequentFolders {
        let action_count = read_u64_at(dest_list_bytes, ACTION_COUNT_OFFSET)?;
        write_u64_at(
            dest_list_bytes,
            ACTION_COUNT_OFFSET,
            action_count
                .checked_add(u64::from(removed_count))
                .ok_or_else(|| {
                    WincentError::DestListParse("DestList action count overflow".to_string())
                })?,
        )?;
    }
    Ok(())
}

/// Shifts retained Frequent rank/pin-order values and recomputes checksums.
fn compact_frequent_ordering(
    dest_list_bytes: &mut [u8],
    entries: &[DestListEntry],
    removed: &[RemovedEntry],
) -> WincentResult<()> {
    for entry in entries.iter().filter(|entry| {
        !removed.iter().any(|removed| {
            removed.offset == entry.entry_offset() && removed.len == entry.entry_len()
        })
    }) {
        let rank_shift = removed
            .iter()
            .filter(|removed| removed.rank >= 0 && removed.rank < entry.rank())
            .count();
        let rank_shift = i32::try_from(rank_shift)
            .map_err(|_| WincentError::DestListParse("rank shift overflow".to_string()))?;
        write_i32_at(
            dest_list_bytes,
            entry.entry_offset() + 0x70,
            entry.rank() - rank_shift,
        )?;

        if let Some(pin_order) = entry.pin_order() {
            let pin_shift = removed
                .iter()
                .filter_map(|removed| removed.pin_order)
                .filter(|removed_order| *removed_order < pin_order)
                .count();
            let pin_shift = i32::try_from(pin_shift)
                .map_err(|_| WincentError::DestListParse("pin order shift overflow".to_string()))?;
            write_i32_at(
                dest_list_bytes,
                entry.entry_offset() + 0x6c,
                pin_order - pin_shift,
            )?;
        }

        let end = entry
            .entry_offset()
            .checked_add(entry.entry_len())
            .ok_or_else(|| WincentError::DestListParse("entry range overflow".to_string()))?;
        let checksum = entry_crc64(dest_list_bytes.get(entry.entry_offset()..end).ok_or_else(
            || WincentError::DestListParse("entry range exceeds DestList stream".to_string()),
        )?)?;
        write_u64_at(dest_list_bytes, entry.entry_offset(), checksum)?;
    }
    Ok(())
}

/// Computes an entry CRC-64 or reports an entry shorter than its CRC span.
fn entry_crc64(entry: &[u8]) -> WincentResult<u64> {
    dest_list_entry_checksum(entry).ok_or_else(|| {
        WincentError::DestListParse("DestList entry is shorter than CRC span".to_string())
    })
}

/// Reparses rewritten bytes and verifies removal plus stream cleanup.
fn validate_rewritten(
    rewritten: &[u8],
    kind: DestListKind,
    target_path: &str,
    removed: &[RemovedEntry],
    path_comparisons: &mut PathComparisonCache,
) -> WincentResult<()> {
    let parsed = parse_bytes_with_kind(rewritten.to_vec(), kind)?;
    super::validation::validate_writer_input(&parsed, kind)?;
    if parsed
        .dest_list()
        .entries()
        .iter()
        .any(|entry| entry_matches_path(entry, target_path, path_comparisons))
    {
        return Err(WincentError::DestListParse(
            "rewritten DestList still contains the requested path".to_string(),
        ));
    }
    for stream_name in unique_removed_stream_names(removed) {
        if parsed.cfb_info().stream(&stream_name).is_some() {
            return Err(WincentError::DestListParse(format!(
                "rewritten CFB still contains numeric stream {stream_name}"
            )));
        }
    }
    Ok(())
}

/// Atomically replaces `path` with `data` after snapshot verification.
///
/// Writes and flushes a same-directory temporary file, verifies that `path`
/// still matches `snapshot` while holding `write_guard`, then uses
/// `ReplaceFileW` with write-through semantics. The temporary file is removed
/// when any step fails.
pub(super) fn replace_file_atomically(
    path: &Path,
    data: &[u8],
    write_guard: &super::transaction::DirectWriteGuard,
    snapshot: &super::transaction::BackingFileSnapshot,
) -> WincentResult<()> {
    let temp_path = super::transaction::temporary_replacement_path(path)?;
    let result = (|| {
        let mut temp = OpenOptions::new()
            .create_new(true)
            .write(true)
            .open(&temp_path)
            .map_err(WincentError::Io)?;
        temp.write_all(data).map_err(WincentError::Io)?;
        temp.sync_all().map_err(WincentError::Io)?;
        drop(temp);

        let _verification = write_guard.verify_unchanged(path, snapshot)?;

        let path_wide = wide_null(path);
        let temp_wide = wide_null(&temp_path);
        // SAFETY: Both paths are valid, null-terminated UTF-16 buffers that remain alive for
        // the call. The replacement is on the same volume and was fully flushed above.
        unsafe {
            ReplaceFileW(
                PCWSTR::from_raw(path_wide.as_ptr()),
                PCWSTR::from_raw(temp_wide.as_ptr()),
                PCWSTR::null(),
                REPLACEFILE_WRITE_THROUGH,
                None,
                None,
            )
        }
        .map_err(|error| {
            WincentError::operation_context(
                format!("failed to atomically replace {}", path.display()),
                error,
            )
        })
    })();

    if result.is_err() {
        let _ = fs::remove_file(&temp_path);
    }
    result
}

/// Encodes a path as UTF-16 with a trailing NUL terminator.
fn wide_null(path: &Path) -> Vec<u16> {
    path.as_os_str().encode_wide().chain(Some(0)).collect()
}

fn read_u32_at(data: &[u8], offset: usize) -> WincentResult<u32> {
    let bytes = data.get(offset..offset + 4).ok_or_else(|| {
        WincentError::DestListParse(format!("missing u32 at DestList offset 0x{offset:x}"))
    })?;
    Ok(u32::from_le_bytes(bytes.try_into().expect("4-byte slice")))
}

fn read_u64_at(data: &[u8], offset: usize) -> WincentResult<u64> {
    let bytes = data.get(offset..offset + 8).ok_or_else(|| {
        WincentError::DestListParse(format!("missing u64 at DestList offset 0x{offset:x}"))
    })?;
    Ok(u64::from_le_bytes(bytes.try_into().expect("8-byte slice")))
}

fn write_u32_at(data: &mut [u8], offset: usize, value: u32) -> WincentResult<()> {
    let bytes = data.get_mut(offset..offset + 4).ok_or_else(|| {
        WincentError::DestListParse(format!("missing u32 at DestList offset 0x{offset:x}"))
    })?;
    bytes.copy_from_slice(&value.to_le_bytes());
    Ok(())
}

fn write_u64_at(data: &mut [u8], offset: usize, value: u64) -> WincentResult<()> {
    let bytes = data.get_mut(offset..offset + 8).ok_or_else(|| {
        WincentError::DestListParse(format!("missing u64 at DestList offset 0x{offset:x}"))
    })?;
    bytes.copy_from_slice(&value.to_le_bytes());
    Ok(())
}

fn write_i32_at(data: &mut [u8], offset: usize, value: i32) -> WincentResult<()> {
    write_u32_at(data, offset, value as u32)
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::io::{Read, Write};

    #[test]
    fn removes_entry_stream_and_updates_v4_header() -> WincentResult<()> {
        let source = build_test_cfb(&[
            (1, "C:\\Work\\keep.txt", 2.0, -1, -1),
            (2, "C:\\Work\\remove.txt", 3.0, -1, -1),
        ]);

        let rewritten = rewrite_remove_entry_bytes(
            source,
            DestListKind::RecentFiles,
            QuickAccess::RecentFiles,
            "c:/work/remove.txt",
        )?;
        let parsed = parse_bytes_with_kind(rewritten, DestListKind::RecentFiles)?;

        assert_eq!(parsed.dest_list().declared_entry_count(), 1);
        assert_eq!(parsed.dest_list().pinned_entry_count(), 0);
        assert_eq!(parsed.dest_list().header_counter_f32(), 2.0);
        assert_eq!(parsed.dest_list().add_delete_action_count(), 7);
        assert_eq!(parsed.dest_list().entries()[0].path(), "C:\\Work\\keep.txt");
        assert!(parsed.cfb_info().stream("1").is_some());
        assert!(parsed.cfb_info().stream("2").is_none());
        Ok(())
    }

    #[test]
    fn frequent_removal_increments_action_counter() -> WincentResult<()> {
        let source = build_test_cfb(&[(1, "C:\\Work", 0.0, 0, 0)]);

        let rewritten = rewrite_remove_entry_bytes(
            source,
            DestListKind::FrequentFolders,
            QuickAccess::FrequentFolders,
            "c:/work",
        )?;
        let parsed = parse_bytes_with_kind(rewritten, DestListKind::FrequentFolders)?;

        assert_eq!(parsed.dest_list().declared_entry_count(), 0);
        assert_eq!(parsed.dest_list().pinned_entry_count(), 0);
        assert_eq!(parsed.dest_list().add_delete_action_count(), 8);
        Ok(())
    }

    #[test]
    fn missing_path_does_not_modify_image() {
        let source = build_test_cfb(&[(1, "C:\\Work\\keep.txt", 1.0, -1, -1)]);
        let error = rewrite_remove_entry_bytes(
            source,
            DestListKind::RecentFiles,
            QuickAccess::RecentFiles,
            "C:\\Work\\missing.txt",
        )
        .unwrap_err();

        assert!(matches!(error, WincentError::NotInQuickAccess { .. }));
    }

    #[test]
    fn accepts_v6_and_rejects_other_dest_list_versions() -> WincentResult<()> {
        let source = build_test_cfb(&[(1, "C:\\Work\\keep.txt", 1.0, -1, -1)]);
        let rewritten = rewrite_remove_entry_bytes(
            source,
            DestListKind::RecentFiles,
            QuickAccess::RecentFiles,
            "C:\\Work\\keep.txt",
        )?;
        let parsed = parse_bytes_with_kind(rewritten, DestListKind::RecentFiles)?;
        assert_eq!(parsed.dest_list().entries().len(), 0);

        let mut source = build_test_cfb(&[(1, "C:\\Work\\keep.txt", 1.0, -1, -1)]);
        let mut compound =
            ::cfb::CompoundFile::open(Cursor::new(source.clone())).expect("open test CFB");
        let mut dest_list = Vec::new();
        compound
            .open_stream("/DestList")
            .expect("open DestList")
            .read_to_end(&mut dest_list)
            .expect("read DestList");
        dest_list[0..4].copy_from_slice(&6_u32.to_le_bytes());
        compound
            .create_stream("/DestList")
            .expect("replace DestList")
            .write_all(&dest_list)
            .expect("write DestList");
        compound.flush().expect("flush CFB");
        source = compound.into_inner().into_inner();

        let rewritten = rewrite_remove_entry_bytes(
            source.clone(),
            DestListKind::RecentFiles,
            QuickAccess::RecentFiles,
            "C:\\Work\\keep.txt",
        )?;
        let parsed = parse_bytes_with_kind(rewritten, DestListKind::RecentFiles)?;
        assert_eq!(parsed.dest_list().version(), 6);
        assert_eq!(parsed.dest_list().entries().len(), 0);

        let mut compound = ::cfb::CompoundFile::open(Cursor::new(source)).expect("open test CFB");
        let mut dest_list = Vec::new();
        compound
            .open_stream("/DestList")
            .expect("open DestList")
            .read_to_end(&mut dest_list)
            .expect("read DestList");
        dest_list[0..4].copy_from_slice(&5_u32.to_le_bytes());
        compound
            .create_stream("/DestList")
            .expect("replace DestList")
            .write_all(&dest_list)
            .expect("write DestList");
        compound.flush().expect("flush CFB");
        let error = rewrite_remove_entry_bytes(
            compound.into_inner().into_inner(),
            DestListKind::RecentFiles,
            QuickAccess::RecentFiles,
            "C:\\Work\\keep.txt",
        )
        .unwrap_err();
        assert!(matches!(error, WincentError::DestListUnsupportedVersion(5)));
        Ok(())
    }

    #[test]
    fn v6_removal_of_unranked_pinned_entry_keeps_other_ranks() -> WincentResult<()> {
        let source = build_test_cfb(&[
            (1, "C:\\PinnedUnranked", 0.0, 6, -1),
            (2, "C:\\Pinned0", 0.0, 0, 0),
            (3, "C:\\Frequent", 3.0, -1, 1),
        ]);
        let mut compound = ::cfb::CompoundFile::open(Cursor::new(source)).expect("open test CFB");
        let mut dest_list = Vec::new();
        compound
            .open_stream("/DestList")
            .expect("open DestList")
            .read_to_end(&mut dest_list)
            .expect("read DestList");
        dest_list[0..4].copy_from_slice(&6_u32.to_le_bytes());
        compound
            .create_stream("/DestList")
            .expect("replace DestList")
            .write_all(&dest_list)
            .expect("write DestList");
        compound.flush().expect("flush CFB");

        let rewritten = rewrite_remove_entry_bytes(
            compound.into_inner().into_inner(),
            DestListKind::FrequentFolders,
            QuickAccess::FrequentFolders,
            "C:\\PinnedUnranked",
        )?;
        let parsed = parse_bytes_with_kind(rewritten, DestListKind::FrequentFolders)?;
        let entries = parsed.dest_list().entries();

        assert_eq!(entries.len(), 2);
        assert_eq!(entry_rank(entries, "C:\\Pinned0"), 0);
        assert_eq!(entry_rank(entries, "C:\\Frequent"), 1);
        Ok(())
    }

    fn entry_rank(entries: &[DestListEntry], path: &str) -> i32 {
        entries
            .iter()
            .find(|entry| entry.path() == path)
            .expect("test entry should exist")
            .rank()
    }

    fn build_test_cfb(entries: &[(u32, &str, f32, i32, i32)]) -> Vec<u8> {
        let mut dest_list = vec![0_u8; DEST_LIST_HEADER_LEN];
        write_test_u32(&mut dest_list, 0, 4);
        write_test_u32(&mut dest_list, ENTRY_COUNT_OFFSET, entries.len() as u32);
        write_test_u32(
            &mut dest_list,
            PINNED_COUNT_OFFSET,
            entries.iter().filter(|entry| entry.3 >= 0).count() as u32,
        );
        write_test_u32(
            &mut dest_list,
            SCORE_COUNTER_OFFSET,
            entries.iter().map(|entry| entry.2).sum::<f32>().to_bits(),
        );
        let last_id = entries.last().map_or(0, |entry| u64::from(entry.0));
        write_test_u64(&mut dest_list, 0x10, last_id);
        write_test_u64(&mut dest_list, ACTION_COUNT_OFFSET, 7);

        for (id, path, score, pin_status, rank) in entries {
            dest_list.extend_from_slice(&build_test_entry(*id, path, *score, *pin_status, *rank));
        }

        let cursor = Cursor::new(Vec::new());
        let mut compound = ::cfb::CompoundFile::create_with_version(::cfb::Version::V3, cursor)
            .expect("create test CFB");
        compound
            .create_stream("/DestList")
            .expect("create DestList")
            .write_all(&dest_list)
            .expect("write DestList");
        for (id, _, _, _, _) in entries {
            compound
                .create_stream(format!("/{id:x}"))
                .expect("create numeric stream")
                .write_all(b"test shell link")
                .expect("write numeric stream");
        }
        compound.flush().expect("flush test CFB");
        compound.into_inner().into_inner()
    }

    fn build_test_entry(id: u32, path: &str, score: f32, pin_status: i32, rank: i32) -> Vec<u8> {
        let path_bytes: Vec<u8> = path.encode_utf16().flat_map(u16::to_le_bytes).collect();
        let mut entry = vec![0_u8; 0x82 + path_bytes.len() + 4];
        write_test_u64(&mut entry, 0x58, u64::from(id));
        write_test_u32(&mut entry, 0x60, score.to_bits());
        write_test_u32(&mut entry, 0x6c, pin_status as u32);
        write_test_u32(&mut entry, 0x70, rank as u32);
        write_test_u32(&mut entry, 0x74, 3);
        let path_chars = u16::try_from(path.encode_utf16().count()).expect("test path length");
        entry[0x80..0x82].copy_from_slice(&path_chars.to_le_bytes());
        entry[0x82..0x82 + path_bytes.len()].copy_from_slice(&path_bytes);
        let checksum = test_entry_checksum(&entry);
        write_test_u64(&mut entry, 0, checksum);
        entry
    }

    fn test_entry_checksum(entry: &[u8]) -> u64 {
        dest_list_entry_checksum(entry).expect("test entry should have CRC span")
    }

    fn write_test_u32(data: &mut [u8], offset: usize, value: u32) {
        data[offset..offset + 4].copy_from_slice(&value.to_le_bytes());
    }

    fn write_test_u64(data: &mut [u8], offset: usize, value: u64) {
        data[offset..offset + 8].copy_from_slice(&value.to_le_bytes());
    }
}
