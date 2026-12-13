//! Rebuild an empty, valid DestList CFB container.

use std::io::Cursor;

use crate::WincentResult;
use crate::error::WincentError;

use super::parser::{DestListKind, parse_bytes_with_kind};

pub(super) fn rewrite_empty(original: Vec<u8>, kind: DestListKind) -> WincentResult<Vec<u8>> {
    let parsed = parse_bytes_with_kind(original.clone(), kind)?;
    super::validation::validate_editor_input(&parsed, kind)?;
    let info = parsed.cfb_info();
    if info.streams().is_empty()
        && info.directory_entries().len() == 1
        && info.directory_entries()[0].object_type() == 5
    {
        return Ok(original);
    }

    let version = match info.major_version() {
        3 => ::cfb::Version::V3,
        4 => ::cfb::Version::V4,
        other => {
            return Err(WincentError::DestListParse(format!(
                "unsupported CFB version: {other}"
            )));
        }
    };
    // Removing streams in place can leave storage entries and allocated sectors behind.
    let mut compound = ::cfb::CompoundFile::create_with_version(version, Cursor::new(Vec::new()))
        .map_err(WincentError::Io)?;
    compound.flush().map_err(WincentError::Io)?;
    let rewritten = compound.into_inner().into_inner();
    let reparsed = parse_bytes_with_kind(rewritten.clone(), kind)?;
    super::validation::validate_editor_input(&reparsed, kind)?;
    if !reparsed.dest_list().entries().is_empty()
        || !reparsed.cfb_info().streams().is_empty()
        || reparsed.cfb_info().directory_entries().len() != 1
        || reparsed.cfb_info().directory_entries()[0].object_type() != 5
    {
        return Err(WincentError::DestListParse(
            "rewritten CFB still contains non-root directory entries".to_string(),
        ));
    }
    Ok(rewritten)
}

#[cfg(test)]
mod tests {
    use std::io::{Cursor, Write};

    use super::*;

    #[test]
    fn clears_all_streams_including_nested_and_pinned_folder_streams() -> WincentResult<()> {
        for kind in [DestListKind::RecentFiles, DestListKind::FrequentFolders] {
            let mut cfb = ::cfb::CompoundFile::create_with_version(
                ::cfb::Version::V3,
                Cursor::new(Vec::new()),
            )
            .map_err(WincentError::Io)?;
            let mut dest = vec![0_u8; 0x20];
            dest[..4].copy_from_slice(&4_u32.to_le_bytes());
            cfb.create_stream("/DestList")
                .map_err(WincentError::Io)?
                .write_all(&dest)
                .map_err(WincentError::Io)?;
            cfb.create_stream("/1")
                .map_err(WincentError::Io)?
                .write_all(b"pinned folder payload")
                .map_err(WincentError::Io)?;
            cfb.create_stream("/DestListPropertyStore")
                .map_err(WincentError::Io)?
                .write_all(b"extra payload")
                .map_err(WincentError::Io)?;
            cfb.create_storage("/nested").map_err(WincentError::Io)?;
            cfb.create_stream("/nested/other")
                .map_err(WincentError::Io)?
                .write_all(b"nested payload")
                .map_err(WincentError::Io)?;
            cfb.flush().map_err(WincentError::Io)?;
            let original = cfb.into_inner().into_inner();
            let rewritten = rewrite_empty(original.clone(), kind)?;
            assert_eq!(&rewritten[..8], &original[..8]);
            let parsed = parse_bytes_with_kind(rewritten.clone(), kind)?;
            assert_eq!(parsed.dest_list().version(), 0);
            assert!(parsed.dest_list().entries().is_empty());
            assert!(parsed.cfb_info().streams().is_empty());
            assert_eq!(parsed.cfb_info().directory_entries().len(), 1);
            assert_eq!(parsed.cfb_info().directory_entries()[0].object_type(), 5);
            assert!(rewritten.len() < original.len());
            assert_eq!(rewrite_empty(rewritten.clone(), kind)?, rewritten);
        }
        Ok(())
    }

    #[test]
    fn clears_zero_length_dest_list_and_orphan_storage() -> WincentResult<()> {
        let mut cfb =
            ::cfb::CompoundFile::create_with_version(::cfb::Version::V3, Cursor::new(Vec::new()))
                .map_err(WincentError::Io)?;
        cfb.create_stream("/DestList").map_err(WincentError::Io)?;
        cfb.create_storage("/orphan").map_err(WincentError::Io)?;
        let rewritten = rewrite_empty(cfb.into_inner().into_inner(), DestListKind::RecentFiles)?;
        let parsed = parse_bytes_with_kind(rewritten, DestListKind::RecentFiles)?;
        assert_eq!(parsed.cfb_info().directory_entries().len(), 1);
        assert_eq!(parsed.cfb_info().directory_entries()[0].object_type(), 5);
        assert!(parsed.cfb_info().streams().is_empty());
        Ok(())
    }

    #[test]
    fn clears_zero_length_destlist_with_orphan_streams() -> WincentResult<()> {
        let mut cfb =
            ::cfb::CompoundFile::create_with_version(::cfb::Version::V3, Cursor::new(Vec::new()))?;
        cfb.create_stream("/DestList")?;
        cfb.create_stream("/1")?.write_all(b"orphan")?;
        cfb.flush()?;
        let rewritten = rewrite_empty(cfb.into_inner().into_inner(), DestListKind::RecentFiles)?;
        let parsed = parse_bytes_with_kind(rewritten, DestListKind::RecentFiles)?;
        assert!(parsed.cfb_info().streams().is_empty());
        assert_eq!(parsed.cfb_info().directory_entries().len(), 1);
        Ok(())
    }

    #[test]
    fn stream_free_cfb_with_orphan_storage_is_rebuilt() -> WincentResult<()> {
        let mut cfb =
            ::cfb::CompoundFile::create_with_version(::cfb::Version::V3, Cursor::new(Vec::new()))?;
        cfb.create_storage("/orphan")?;
        cfb.flush()?;
        let rewritten = rewrite_empty(cfb.into_inner().into_inner(), DestListKind::RecentFiles)?;
        let parsed = parse_bytes_with_kind(rewritten, DestListKind::RecentFiles)?;
        assert_eq!(parsed.cfb_info().directory_entries().len(), 1);
        assert!(parsed.cfb_info().streams().is_empty());
        Ok(())
    }

    #[test]
    fn retains_v4_cfb_version_when_clearing() -> WincentResult<()> {
        let mut cfb =
            ::cfb::CompoundFile::create_with_version(::cfb::Version::V4, Cursor::new(Vec::new()))
                .map_err(WincentError::Io)?;
        cfb.create_stream("/DestList").map_err(WincentError::Io)?;
        let rewritten = rewrite_empty(cfb.into_inner().into_inner(), DestListKind::RecentFiles)?;
        let parsed = parse_bytes_with_kind(rewritten, DestListKind::RecentFiles)?;
        assert_eq!(parsed.cfb_info().major_version(), 4);
        assert_eq!(parsed.cfb_info().directory_entries().len(), 1);
        assert!(parsed.cfb_info().streams().is_empty());
        Ok(())
    }

    #[test]
    fn clears_v6_destlist_and_property_store() -> WincentResult<()> {
        let mut cfb =
            ::cfb::CompoundFile::create_with_version(::cfb::Version::V3, Cursor::new(Vec::new()))?;
        let mut dest = vec![0_u8; 0x20];
        dest[..4].copy_from_slice(&6_u32.to_le_bytes());
        cfb.create_stream("/DestList")?.write_all(&dest)?;
        cfb.create_stream("/DestListPropertyStore")?
            .write_all(&[0_u8; 4])?;

        let rewritten = rewrite_empty(cfb.into_inner().into_inner(), DestListKind::RecentFiles)?;
        let parsed = parse_bytes_with_kind(rewritten, DestListKind::RecentFiles)?;

        assert_eq!(parsed.dest_list().version(), 0);
        assert!(parsed.cfb_info().streams().is_empty());
        assert_eq!(parsed.cfb_info().directory_entries().len(), 1);
        assert_eq!(parsed.cfb_info().directory_entries()[0].object_type(), 5);
        Ok(())
    }
}
