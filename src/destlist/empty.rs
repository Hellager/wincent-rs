//! Rebuild an empty, valid DestList CFB container.
//!
//! [`rewrite_empty_bytes`] is the byte-level staging operation behind
//! [`crate::destlist::DestListEditSession::empty_items`] and
//! [`crate::destlist::DestListEditSession::empty_items_with_broad_link_cleanup`]
//! in `destlist/edit.rs`. It accepts the editor states permitted by
//! `destlist::validation::validate_editor_input` (a persisted v4/v6 table or an
//! uninitialized/stream-free container) and returns a newly created CFB with
//! the same major version (V3 or V4) containing only the root directory entry.
//!
//! Rebuilding the container, rather than removing streams in place, also drops
//! storages, nested streams, numeric Shell Link payloads,
//! `DestListPropertyStore`, and leftover sectors. The result reparses as an
//! uninitialized DestList version 0; containers that are already root-only are
//! returned byte-for-byte unchanged so repeated clears are idempotent.

use std::io::Cursor;

use crate::WincentResult;
use crate::error::WincentError;

use super::parser::{CfbInfo, DestListKind, parse_bytes_with_kind};

/// CFB directory entry object type for the root storage.
const CFB_ROOT_OBJECT_TYPE: u8 = 5;

/// Rewrites a valid editor input image into an empty root-only CFB.
///
/// Returns `original` unchanged when it is already root-only, preserving
/// byte-for-byte idempotency. Otherwise the replacement CFB keeps the original
/// major version (V3 or V4) and is reparsed before being returned.
pub(super) fn rewrite_empty_bytes(original: Vec<u8>, kind: DestListKind) -> WincentResult<Vec<u8>> {
    let parsed = parse_bytes_with_kind(original.clone(), kind)?;
    super::validation::validate_editor_input(&parsed, kind)?;
    let cfb_info = parsed.cfb_info();
    if is_root_only_cfb(cfb_info) {
        return Ok(original);
    }

    let cfb_version = match cfb_info.major_version() {
        3 => ::cfb::Version::V3,
        4 => ::cfb::Version::V4,
        other => {
            return Err(WincentError::DestListParse(format!(
                "unsupported CFB version: {other}"
            )));
        }
    };
    // Removing streams in place can leave storage entries and allocated sectors behind.
    let mut compound =
        ::cfb::CompoundFile::create_with_version(cfb_version, Cursor::new(Vec::new()))
            .map_err(WincentError::Io)?;
    compound.flush().map_err(WincentError::Io)?;
    let rewritten = compound.into_inner().into_inner();
    let reparsed = parse_bytes_with_kind(rewritten.clone(), kind)?;
    super::validation::validate_editor_input(&reparsed, kind)?;
    if !reparsed.dest_list().entries().is_empty() || !is_root_only_cfb(reparsed.cfb_info()) {
        return Err(WincentError::DestListParse(
            "rewritten CFB is not an empty root-only container".to_string(),
        ));
    }
    Ok(rewritten)
}

/// Returns whether `info` describes a CFB containing only the root entry.
fn is_root_only_cfb(info: &CfbInfo) -> bool {
    info.streams().is_empty()
        && matches!(
            info.directory_entries(),
            [entry] if entry.object_type() == CFB_ROOT_OBJECT_TYPE
        )
}

#[cfg(test)]
mod tests {
    use std::io::{Cursor, Write};

    use super::*;

    const DEST_LIST_HEADER_LEN: usize = 0x20;

    #[test]
    fn clears_all_streams_including_nested_and_pinned_folder_streams() -> WincentResult<()> {
        for kind in [DestListKind::RecentFiles, DestListKind::FrequentFolders] {
            let mut cfb = create_cfb(::cfb::Version::V3)?;
            cfb.create_stream("/DestList")?
                .write_all(&empty_dest_list_header(4))?;
            cfb.create_stream("/1")?
                .write_all(b"pinned folder payload")?;
            cfb.create_stream("/DestListPropertyStore")?
                .write_all(b"extra payload")?;
            cfb.create_storage("/nested")?;
            cfb.create_stream("/nested/other")?
                .write_all(b"nested payload")?;
            cfb.flush()?;
            let original = cfb.into_inner().into_inner();
            let rewritten = rewrite_empty_bytes(original.clone(), kind)?;
            assert_eq!(&rewritten[..8], &original[..8]);
            let parsed = parse_bytes_with_kind(rewritten.clone(), kind)?;
            assert_eq!(parsed.dest_list().version(), 0);
            assert!(parsed.dest_list().entries().is_empty());
            assert!(parsed.cfb_info().streams().is_empty());
            assert_eq!(parsed.cfb_info().directory_entries().len(), 1);
            assert_eq!(
                parsed.cfb_info().directory_entries()[0].object_type(),
                CFB_ROOT_OBJECT_TYPE
            );
            assert!(rewritten.len() < original.len());
            assert_eq!(rewrite_empty_bytes(rewritten.clone(), kind)?, rewritten);
        }
        Ok(())
    }

    #[test]
    fn clears_zero_length_dest_list_and_orphan_storage() -> WincentResult<()> {
        let mut cfb = create_cfb(::cfb::Version::V3)?;
        cfb.create_stream("/DestList")?;
        cfb.create_storage("/orphan")?;
        let rewritten =
            rewrite_empty_bytes(cfb.into_inner().into_inner(), DestListKind::RecentFiles)?;
        let parsed = parse_bytes_with_kind(rewritten, DestListKind::RecentFiles)?;
        assert_eq!(parsed.cfb_info().directory_entries().len(), 1);
        assert_eq!(
            parsed.cfb_info().directory_entries()[0].object_type(),
            CFB_ROOT_OBJECT_TYPE
        );
        assert!(parsed.cfb_info().streams().is_empty());
        Ok(())
    }

    #[test]
    fn clears_zero_length_dest_list_with_orphan_streams() -> WincentResult<()> {
        let mut cfb = create_cfb(::cfb::Version::V3)?;
        cfb.create_stream("/DestList")?;
        cfb.create_stream("/1")?.write_all(b"orphan")?;
        cfb.flush()?;
        let rewritten =
            rewrite_empty_bytes(cfb.into_inner().into_inner(), DestListKind::RecentFiles)?;
        let parsed = parse_bytes_with_kind(rewritten, DestListKind::RecentFiles)?;
        assert!(parsed.cfb_info().streams().is_empty());
        assert_eq!(parsed.cfb_info().directory_entries().len(), 1);
        Ok(())
    }

    #[test]
    fn stream_free_cfb_with_orphan_storage_is_rebuilt() -> WincentResult<()> {
        let mut cfb = create_cfb(::cfb::Version::V3)?;
        cfb.create_storage("/orphan")?;
        cfb.flush()?;
        let rewritten =
            rewrite_empty_bytes(cfb.into_inner().into_inner(), DestListKind::RecentFiles)?;
        let parsed = parse_bytes_with_kind(rewritten, DestListKind::RecentFiles)?;
        assert_eq!(parsed.cfb_info().directory_entries().len(), 1);
        assert!(parsed.cfb_info().streams().is_empty());
        Ok(())
    }

    #[test]
    fn retains_v4_cfb_version_when_clearing() -> WincentResult<()> {
        let mut cfb = create_cfb(::cfb::Version::V4)?;
        cfb.create_stream("/DestList")?;
        let rewritten =
            rewrite_empty_bytes(cfb.into_inner().into_inner(), DestListKind::RecentFiles)?;
        let parsed = parse_bytes_with_kind(rewritten, DestListKind::RecentFiles)?;
        assert_eq!(parsed.cfb_info().major_version(), 4);
        assert_eq!(parsed.cfb_info().directory_entries().len(), 1);
        assert!(parsed.cfb_info().streams().is_empty());
        Ok(())
    }

    #[test]
    fn clears_v6_dest_list_and_property_store() -> WincentResult<()> {
        let mut cfb = create_cfb(::cfb::Version::V3)?;
        cfb.create_stream("/DestList")?
            .write_all(&empty_dest_list_header(6))?;
        cfb.create_stream("/DestListPropertyStore")?
            .write_all(&[0_u8; 4])?;

        let rewritten =
            rewrite_empty_bytes(cfb.into_inner().into_inner(), DestListKind::RecentFiles)?;
        let parsed = parse_bytes_with_kind(rewritten, DestListKind::RecentFiles)?;

        assert_eq!(parsed.dest_list().version(), 0);
        assert!(parsed.cfb_info().streams().is_empty());
        assert_eq!(parsed.cfb_info().directory_entries().len(), 1);
        assert_eq!(
            parsed.cfb_info().directory_entries()[0].object_type(),
            CFB_ROOT_OBJECT_TYPE
        );
        Ok(())
    }

    fn create_cfb(version: ::cfb::Version) -> WincentResult<::cfb::CompoundFile<Cursor<Vec<u8>>>> {
        ::cfb::CompoundFile::create_with_version(version, Cursor::new(Vec::new()))
            .map_err(WincentError::Io)
    }

    fn empty_dest_list_header(dest_list_version: u32) -> Vec<u8> {
        let mut header = vec![0_u8; DEST_LIST_HEADER_LEN];
        header[..4].copy_from_slice(&dest_list_version.to_le_bytes());
        header
    }
}
