//! Validation matching Explorer's observed v4/v6 DestList acceptance boundary.
//!
//! [`validate_writer_input`] enforces the whole-table conditions checked by the
//! observed Windows parser: a known list kind, a persisted v4/v6 version, a
//! complete entry table with at most 2000 entries (matching `_IsValidHeader`
//! in Windows 10 and Windows 11 25H2), valid CRC-64 for every entry, and
//! non-negative, non-NaN score values. Per-candidate concerns (missing numeric streams,
//! orphan streams, rank/pin/count, and `reserved_78`) are intentionally left to
//! `super::parser` rule filtering because Explorer rejects only the affected
//! candidate for those cases.
//!
//! [`validate_editor_input`] additionally accepts Explorer's uninitialized
//! state (a stream-free CFB or a zero-length `DestList` stream without entries)
//! so edit sessions can initialize a backing file from scratch. Writers in
//! `super::{add, remove, update, empty}` and `super::edit` call these checks
//! before and after rewriting bytes. Both validators reject
//! [`DestListKind::Unknown`] because an unknown list kind cannot be rewritten.

use crate::WincentResult;
use crate::destlist::parser::{AutomaticDestinations, DestListKind, MAX_DEST_LIST_ENTRY_COUNT};
use crate::error::WincentError;

/// Validates the table-level conditions checked by the observed Windows parser.
///
/// DestList versions 4 and 6 share the persisted entry layout and CRC-64
/// algorithm validated by the project's Windows 10 and Windows 11 experiments.
/// The check intentionally does not require a numeric stream for every entry and
/// does not reject orphan numeric streams. Explorer accepts the table in those
/// cases and filters only the affected candidate during `_GetEntryStream` or
/// Shell Link loading. Rank, pin status, access count, and `reserved_78` are also
/// not table-validity gates in the recorded experiments.
pub(super) fn validate_writer_input(
    parsed: &AutomaticDestinations,
    kind: DestListKind,
) -> WincentResult<()> {
    if kind == DestListKind::Unknown {
        return Err(WincentError::UnsupportedOperation(
            "unknown DestList kind cannot be rewritten".to_string(),
        ));
    }

    let dest_list = parsed.dest_list();
    if !matches!(dest_list.version(), 4 | 6) {
        return Err(WincentError::DestListUnsupportedVersion(
            dest_list.version(),
        ));
    }
    if dest_list.declared_entry_count() != dest_list.entries().len() {
        return Err(WincentError::DestListParse(format!(
            "cannot rewrite a partial DestList: declared {}, parsed {}",
            dest_list.declared_entry_count(),
            dest_list.entries().len()
        )));
    }
    if dest_list.declared_entry_count() > MAX_DEST_LIST_ENTRY_COUNT {
        return Err(WincentError::DestListParse(format!(
            "cannot rewrite a DestList with {} entries; Explorer accepts at most {MAX_DEST_LIST_ENTRY_COUNT}",
            dest_list.declared_entry_count()
        )));
    }

    for entry in dest_list.entries() {
        if !entry.checksum_valid() {
            return Err(WincentError::DestListParse(format!(
                "DestList entry {} has an invalid checksum",
                entry.entry_id()
            )));
        }
        let score = entry.score();
        if score.is_nan() || score < 0.0 {
            return Err(WincentError::DestListParse(format!(
                "DestList entry {} has a system-rejected score",
                entry.entry_id()
            )));
        }
    }

    Ok(())
}

/// Accepts a persisted v4/v6 table, a zero-length DestList, or a stream-free CFB.
///
/// A version-0 result may have only an absent/zero-length `DestList` stream
/// and no parsed entries; any other version-0 state is rejected so writers do
/// not silently initialize a malformed container.
pub(super) fn validate_editor_input(
    parsed: &AutomaticDestinations,
    kind: DestListKind,
) -> WincentResult<()> {
    if parsed.dest_list().version() != 0 {
        return validate_writer_input(parsed, kind);
    }
    if kind == DestListKind::Unknown {
        return Err(WincentError::UnsupportedOperation(
            "unknown DestList kind cannot be rewritten".to_string(),
        ));
    }
    let streams = parsed.cfb_info().streams();
    let uninitialized = streams.is_empty()
        || parsed
            .cfb_info()
            .stream("DestList")
            .is_some_and(|stream| stream.is_empty());
    if !uninitialized || !parsed.dest_list().entries().is_empty() {
        return Err(WincentError::DestListParse(
            "invalid uninitialized DestList state".to_string(),
        ));
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use std::io::{Cursor, Read, Write};

    use super::*;
    use crate::destlist::parser::{dest_list_entry_checksum, parse_bytes_with_kind};

    #[test]
    fn accepts_system_filtered_stream_and_metadata_states() -> WincentResult<()> {
        for (kind, streams, pin_status, rank, reserved_78) in [
            (DestListKind::RecentFiles, vec![], 0, 100, 1),
            (
                DestListKind::FrequentFolders,
                vec!["1", "deadbeef"],
                0,
                7,
                1,
            ),
        ] {
            let bytes = build_test_cfb(1.0, pin_status, rank, reserved_78, &streams);
            let parsed = parse_bytes_with_kind(bytes, kind)?;
            validate_writer_input(&parsed, kind)?;
        }
        Ok(())
    }

    #[test]
    fn accepts_positive_infinity_and_zero() -> WincentResult<()> {
        for score in [0.0, -0.0, f32::INFINITY] {
            let parsed = parse_bytes_with_kind(
                build_test_cfb(score, -1, -1, 0, &["1"]),
                DestListKind::RecentFiles,
            )?;
            validate_writer_input(&parsed, DestListKind::RecentFiles)?;
        }
        Ok(())
    }

    #[test]
    fn accepts_zero_length_dest_list_with_orphan_streams() -> WincentResult<()> {
        let mut cfb =
            ::cfb::CompoundFile::create_with_version(::cfb::Version::V3, Cursor::new(Vec::new()))?;
        cfb.create_stream("/DestList")?;
        cfb.create_stream("/1")?.write_all(b"orphan")?;
        cfb.create_storage("/nested")?;
        cfb.create_stream("/nested/2")?.write_all(b"orphan")?;
        cfb.flush()?;
        let parsed =
            parse_bytes_with_kind(cfb.into_inner().into_inner(), DestListKind::RecentFiles)?;
        assert_eq!(parsed.dest_list().version(), 0);
        validate_editor_input(&parsed, DestListKind::RecentFiles)
    }

    #[test]
    fn rejects_negative_nan_and_invalid_checksum() {
        for score in [-1.0, f32::NEG_INFINITY, f32::NAN] {
            let parsed = parse_bytes_with_kind(
                build_test_cfb(score, -1, -1, 0, &["1"]),
                DestListKind::RecentFiles,
            )
            .expect("test CFB should parse");
            assert!(validate_writer_input(&parsed, DestListKind::RecentFiles).is_err());
        }

        let bytes = build_test_cfb(1.0, -1, -1, 0, &["1"]);
        let mut compound =
            ::cfb::CompoundFile::open(Cursor::new(bytes)).expect("test CFB should open");
        let mut dest = Vec::new();
        compound
            .open_stream("/DestList")
            .expect("DestList should open")
            .read_to_end(&mut dest)
            .expect("DestList should read");
        dest[0x20] ^= 1;
        compound
            .create_stream("/DestList")
            .expect("DestList should replace")
            .write_all(&dest)
            .expect("DestList should write");
        compound.flush().expect("test CFB should flush");
        let parsed = parse_bytes_with_kind(
            compound.into_inner().into_inner(),
            DestListKind::RecentFiles,
        )
        .expect("bad checksum is a parsed diagnostic state");
        assert!(validate_writer_input(&parsed, DestListKind::RecentFiles).is_err());
    }

    fn build_test_cfb(
        score: f32,
        pin_status: i32,
        rank: i32,
        reserved_78: u32,
        streams: &[&str],
    ) -> Vec<u8> {
        let path = "C:\\Test\\entry.txt";
        let path_bytes: Vec<u8> = path.encode_utf16().flat_map(u16::to_le_bytes).collect();
        let mut entry = vec![0_u8; 0x82 + path_bytes.len() + 4];
        write_u64(&mut entry, 0x58, 1);
        write_u32(&mut entry, 0x60, score.to_bits());
        write_u32(&mut entry, 0x6c, pin_status as u32);
        write_u32(&mut entry, 0x70, rank as u32);
        write_u32(&mut entry, 0x74, 3);
        write_u32(&mut entry, 0x78, reserved_78);
        entry[0x80..0x82].copy_from_slice(&(path.encode_utf16().count() as u16).to_le_bytes());
        entry[0x82..0x82 + path_bytes.len()].copy_from_slice(&path_bytes);
        let entry_checksum = checksum(&entry);
        write_u64(&mut entry, 0, entry_checksum);

        let mut dest = vec![0_u8; 0x20];
        write_u32(&mut dest, 0, 4);
        write_u32(&mut dest, 4, 1);
        write_u32(&mut dest, 8, u32::from(pin_status >= 0));
        write_u64(&mut dest, 0x10, 1);
        dest.extend_from_slice(&entry);

        let mut compound =
            ::cfb::CompoundFile::create_with_version(::cfb::Version::V3, Cursor::new(Vec::new()))
                .expect("test CFB should create");
        compound
            .create_stream("/DestList")
            .expect("DestList should create")
            .write_all(&dest)
            .expect("DestList should write");
        for stream in streams {
            compound
                .create_stream(format!("/{stream}"))
                .expect("numeric stream should create")
                .write_all(b"payload")
                .expect("numeric stream should write");
        }
        compound.flush().expect("test CFB should flush");
        compound.into_inner().into_inner()
    }

    fn checksum(entry: &[u8]) -> u64 {
        dest_list_entry_checksum(entry).expect("test entry should have CRC span")
    }

    fn write_u32(data: &mut [u8], offset: usize, value: u32) {
        data[offset..offset + 4].copy_from_slice(&value.to_le_bytes());
    }

    fn write_u64(data: &mut [u8], offset: usize, value: u64) {
        data[offset..offset + 8].copy_from_slice(&value.to_le_bytes());
    }
}
