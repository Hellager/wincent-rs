//! Direct clearing of DestList entries and numeric streams.

use std::collections::BTreeSet;
use std::io::{Cursor, Write};
use std::path::Path;

use crate::error::WincentError;
use crate::WincentResult;

use super::parser::{parse_bytes_with_kind, DestListKind};

const DEST_LIST_HEADER_LEN: usize = 0x20;

pub(super) fn rewrite_empty(original: Vec<u8>, kind: DestListKind) -> WincentResult<Vec<u8>> {
    let parsed = parse_bytes_with_kind(original.clone(), kind)?;
    super::validation::validate_editor_input(&parsed, kind)?;
    let old_dest = parsed
        .cfb_info()
        .stream("DestList")
        .ok_or_else(|| WincentError::DestListParse("missing DestList stream".to_string()))?
        .data();
    if old_dest.is_empty() {
        return Ok(original);
    }
    if old_dest.len() < DEST_LIST_HEADER_LEN {
        return Err(WincentError::DestListParse(
            "DestList stream is shorter than its v4 header".to_string(),
        ));
    }

    let mut header = old_dest[..DEST_LIST_HEADER_LEN].to_vec();
    write_u32(&mut header, 0x04, 0)?;
    write_u32(&mut header, 0x08, 0)?;
    write_u32(&mut header, 0x0c, 0)?;

    let numeric_streams: BTreeSet<_> = parsed
        .cfb_info()
        .streams()
        .iter()
        .filter(|stream| stream.path().parent() == Some(Path::new("/")))
        .filter_map(|stream| canonical_numeric_name(stream.name()))
        .collect();

    let mut compound = ::cfb::CompoundFile::open(Cursor::new(original)).map_err(|error| {
        WincentError::DestListParse(format!("failed to open writable CFB image: {error}"))
    })?;
    {
        let mut stream = compound.create_stream("/DestList").map_err(|error| {
            WincentError::DestListParse(format!("failed to replace DestList stream: {error}"))
        })?;
        stream.write_all(&header).map_err(WincentError::Io)?;
    }
    for stream_name in numeric_streams {
        compound
            .remove_stream(format!("/{stream_name}"))
            .map_err(|error| {
                WincentError::DestListParse(format!(
                    "failed to remove numeric stream {stream_name}: {error}"
                ))
            })?;
    }
    compound.flush().map_err(WincentError::Io)?;
    let rewritten = compound.into_inner().into_inner();
    let reparsed = parse_bytes_with_kind(rewritten.clone(), kind)?;
    super::validation::validate_writer_input(&reparsed, kind)?;
    if !reparsed.dest_list().entries().is_empty() {
        return Err(WincentError::DestListParse(
            "rewritten DestList is not empty".to_string(),
        ));
    }
    Ok(rewritten)
}

fn canonical_numeric_name(name: &str) -> Option<String> {
    let lower = name.to_ascii_lowercase();
    let value = u32::from_str_radix(&lower, 16).ok()?;
    (format!("{value:x}") == lower).then_some(lower)
}

fn write_u32(data: &mut [u8], offset: usize, value: u32) -> WincentResult<()> {
    let bytes = data.get_mut(offset..offset + 4).ok_or_else(|| {
        WincentError::DestListParse(format!("missing u32 at DestList offset 0x{offset:x}"))
    })?;
    bytes.copy_from_slice(&value.to_le_bytes());
    Ok(())
}
