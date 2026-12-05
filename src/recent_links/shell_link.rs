//! Minimal read-only Shell Link (`.lnk`) parsing used by Recent cleanup.
//!
//! Only the fields needed to identify a link target are decoded: the header
//! flags and attributes, `LinkInfo` local and network paths, and the relative
//! path from `StringData`. `LinkTargetIDList` is skipped rather than
//! interpreted, so links whose target exists only in that list are reported as
//! unresolved.
//!
//! ANSI `LinkInfo` and `StringData` values are decoded with the system ANSI code
//! page; Unicode values are preferred when present. Link files larger than
//! 4 MiB are not read for target resolution and are treated as unresolved;
//! files that do not begin with a valid Shell Link header are unrecognized by
//! both resolution and by-kind classification. Returned paths are not checked
//! against the filesystem.

use crate::WincentResult;
use crate::error::WincentError;
use std::fs;
use std::io::Read;
use std::path::Path;
use windows::Win32::Globalization::{CP_ACP, MULTI_BYTE_TO_WIDE_CHAR_FLAGS, MultiByteToWideChar};

pub(super) const SHELL_LINK_HEADER_SIZE: u32 = 0x4c;
/// Upper bound for a link file read during target resolution.
///
/// Recent shortcuts are expected to be small; the limit prevents an unexpected
/// large file from being loaded into memory during cleanup.
pub(super) const MAX_SHELL_LINK_BYTES: u64 = 4 * 1024 * 1024;
pub(super) const LINK_CLSID: [u8; 16] = [
    0x01, 0x14, 0x02, 0x00, 0x00, 0x00, 0x00, 0x00, 0xC0, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x46,
];
pub(super) const HAS_LINK_TARGET_ID_LIST: u32 = 0x0000_0001;
pub(super) const HAS_LINK_INFO: u32 = 0x0000_0002;
const FORCE_NO_LINK_INFO: u32 = 0x0000_0200;
const FILE_ATTRIBUTE_DIRECTORY: u32 = 0x0000_0010;
pub(super) const HAS_NAME: u32 = 0x0000_0004;
pub(super) const HAS_RELATIVE_PATH: u32 = 0x0000_0008;
const HAS_WORKING_DIR: u32 = 0x0000_0010;
const HAS_ARGUMENTS: u32 = 0x0000_0020;
const HAS_ICON_LOCATION: u32 = 0x0000_0040;
pub(super) const IS_UNICODE: u32 = 0x0000_0080;
pub(super) const VOLUME_ID_AND_LOCAL_BASE_PATH: u32 = 0x0000_0001;
pub(super) const COMMON_NETWORK_RELATIVE_LINK_AND_PATH_SUFFIX: u32 = 0x0000_0002;

#[derive(Debug, Clone, PartialEq, Eq)]
pub(super) struct ShellLinkSummary {
    pub(super) target_path: Option<String>,
    pub(super) file_attributes: u32,
    pub(super) relative_path: Option<String>,
}

#[derive(Debug, Clone, PartialEq, Eq)]
struct LinkInfoSummary {
    size: usize,
    local_base_path: Option<String>,
    common_path_suffix: Option<String>,
    network_path: Option<String>,
    resolved_path: Option<String>,
}

#[derive(Debug, Clone, PartialEq, Eq)]
struct NetworkLinkSummary {
    net_name: Option<String>,
}

/// Resolves the target path recorded in a Shell Link.
///
/// Relative paths are resolved against the shortcut's parent directory. The
/// returned path is not checked for existence.
///
/// Returns `Ok(None)` when the link is missing, malformed, larger than the
/// supported limit, or does not contain a usable full target path.
///
/// # Errors
///
/// Returns I/O errors other than `NotFound` when the link cannot be read.
pub(crate) fn resolve_lnk_target(lnk_path: &Path) -> WincentResult<Option<String>> {
    let Some(summary) = read_shell_link_summary(lnk_path)? else {
        return Ok(None);
    };

    if let Some(target_path) = summary.target_path {
        return Ok(Some(target_path));
    }

    let Some(relative_path) = summary.relative_path else {
        return Ok(None);
    };
    let Some(parent) = lnk_path
        .parent()
        .filter(|parent| !parent.as_os_str().is_empty())
    else {
        return Ok(None);
    };

    Ok(Some(
        parent.join(relative_path).to_string_lossy().into_owned(),
    ))
}

/// Classifies a Shell Link from its header directory attribute.
///
/// Returns `Ok(None)` when the file is too short or does not begin with a valid
/// Shell Link header. Broad by-kind cleanup skips these unrecognized links.
///
/// # Errors
///
/// Returns I/O errors when the link cannot be read.
pub(super) fn link_targets_directory(lnk_path: &Path) -> WincentResult<Option<bool>> {
    let mut file = fs::File::open(lnk_path).map_err(WincentError::Io)?;
    let mut header = [0_u8; SHELL_LINK_HEADER_SIZE as usize];
    if let Err(error) = file.read_exact(&mut header) {
        return if error.kind() == std::io::ErrorKind::UnexpectedEof {
            Ok(None)
        } else {
            Err(WincentError::Io(error))
        };
    }
    Ok(looks_like_lnk(&header).then(|| {
        read_u32(&header, 0x18).expect("validated Shell Link header") & FILE_ATTRIBUTE_DIRECTORY
            != 0
    }))
}

fn read_shell_link_summary(lnk_path: &Path) -> WincentResult<Option<ShellLinkSummary>> {
    let file = match fs::File::open(lnk_path) {
        Ok(file) => file,
        Err(error) if error.kind() == std::io::ErrorKind::NotFound => return Ok(None),
        Err(error) => return Err(WincentError::Io(error)),
    };

    let mut data = Vec::new();
    file.take(MAX_SHELL_LINK_BYTES + 1)
        .read_to_end(&mut data)
        .map_err(WincentError::Io)?;
    if data.len() as u64 > MAX_SHELL_LINK_BYTES {
        return Ok(None);
    }

    Ok(parse_shell_link_summary(&data))
}

pub(super) fn parse_shell_link_summary(data: &[u8]) -> Option<ShellLinkSummary> {
    if !looks_like_lnk(data) {
        return None;
    }

    let flags = read_u32(data, 0x14).ok()?;
    let file_attributes = read_u32(data, 0x18).unwrap_or_default();
    let mut offset = SHELL_LINK_HEADER_SIZE as usize;

    if flags & HAS_LINK_TARGET_ID_LIST != 0 {
        if let Some(next) = read_u16(data, offset).ok().and_then(|id_list_size| {
            offset
                .checked_add(2)
                .and_then(|value| value.checked_add(id_list_size as usize))
        }) {
            if next <= data.len() {
                offset = next;
            }
        }
    }

    let mut link_info = None;
    if flags & HAS_LINK_INFO != 0
        && flags & FORCE_NO_LINK_INFO == 0
        && offset.checked_add(28).is_some_and(|end| end <= data.len())
    {
        link_info = parse_link_info(data, offset);
        if let Some(info) = &link_info {
            offset = offset.saturating_add(info.size).min(data.len());
        }
    }

    let mut relative_path = None;
    if flags & HAS_NAME != 0 {
        let (_, next) = read_lnk_string(data, offset, flags);
        offset = next;
    }
    if flags & HAS_RELATIVE_PATH != 0 {
        let (value, next) = read_lnk_string(data, offset, flags);
        relative_path = value;
        offset = next;
    }
    if flags & HAS_WORKING_DIR != 0 {
        let (_, next) = read_lnk_string(data, offset, flags);
        offset = next;
    }
    if flags & HAS_ARGUMENTS != 0 {
        let (_, next) = read_lnk_string(data, offset, flags);
        offset = next;
    }
    if flags & HAS_ICON_LOCATION != 0 {
        let (_, _next) = read_lnk_string(data, offset, flags);
    }

    // `common_path_suffix` alone is a relative fragment, not a full target.
    // Only use it when `parse_link_info` combined it with a base path.
    let target_path = link_info
        .as_ref()
        .and_then(|info| {
            info.resolved_path
                .clone()
                .or_else(|| info.local_base_path.clone())
                .or_else(|| info.network_path.clone())
        })
        .filter(|path| !path.is_empty());
    let relative_path = relative_path.filter(|path| !path.is_empty());

    Some(ShellLinkSummary {
        target_path,
        file_attributes,
        relative_path,
    })
}

fn looks_like_lnk(data: &[u8]) -> bool {
    data.len() >= SHELL_LINK_HEADER_SIZE as usize
        && read_u32(data, 0).ok() == Some(SHELL_LINK_HEADER_SIZE)
        && data.get(4..20) == Some(&LINK_CLSID)
}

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

    let local_base_path = if link_info_flags & VOLUME_ID_AND_LOCAL_BASE_PATH != 0 {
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
    let common_path_suffix = read_utf16_z_string_in_link_info(
        data,
        link_info_start,
        link_info_size,
        common_suffix_unicode_offset,
    )
    .or_else(|| {
        read_c_string_in_link_info(data, link_info_start, link_info_size, common_suffix_offset)
    });
    let network = if link_info_flags & COMMON_NETWORK_RELATIVE_LINK_AND_PATH_SUFFIX != 0 {
        parse_common_network_relative_link(data, link_info_start, link_info_size, network_offset)
    } else {
        None
    };
    let network_path = network.and_then(|network| network.net_name);

    let local_resolved_path = match (&local_base_path, &common_path_suffix) {
        (Some(base), Some(suffix)) if !base.is_empty() && !suffix.is_empty() => {
            Some(join_windows_path(base, suffix))
        }
        (Some(base), _) if looks_like_windows_path(base) => Some(base.clone()),
        (_, Some(suffix)) if looks_like_windows_path(suffix) => Some(suffix.clone()),
        _ => None,
    };
    let network_resolved_path = match (&network_path, &common_path_suffix) {
        (Some(base), Some(suffix)) if !base.is_empty() && !suffix.is_empty() => {
            Some(join_windows_path(base, suffix))
        }
        (Some(base), _) if looks_like_unc_path(base) => Some(base.clone()),
        _ => None,
    };
    let resolved_path = local_resolved_path.or(network_resolved_path);

    Some(LinkInfoSummary {
        size: link_info_size,
        local_base_path,
        common_path_suffix,
        network_path,
        resolved_path,
    })
}

fn parse_common_network_relative_link(
    data: &[u8],
    link_info_start: usize,
    link_info_size: usize,
    relative_offset: usize,
) -> Option<NetworkLinkSummary> {
    if relative_offset == 0 || relative_offset.checked_add(20)? > link_info_size {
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

fn read_lnk_string(data: &[u8], offset: usize, flags: u32) -> (Option<String>, usize) {
    let Some(length_end) = offset.checked_add(2) else {
        return (None, offset);
    };
    let Some(length_bytes) = data.get(offset..length_end) else {
        return (None, offset);
    };
    let chars = u16::from_le_bytes(length_bytes.try_into().expect("2-byte chunk")) as usize;
    let string_start = length_end;
    if flags & IS_UNICODE != 0 {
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

fn read_c_string(data: &[u8], offset: usize) -> Option<String> {
    if offset >= data.len() {
        return None;
    }
    let end = data[offset..].iter().position(|byte| *byte == 0)? + offset;
    Some(decode_system_ansi(&data[offset..end]))
}

fn decode_system_ansi(bytes: &[u8]) -> String {
    if bytes.is_empty() {
        return String::new();
    }
    if bytes.len() > i32::MAX as usize {
        return String::from_utf8_lossy(bytes).into_owned();
    }

    // SAFETY: `bytes` is a valid slice and passing no output buffer asks for the
    // required UTF-16 length.
    let wide_len =
        unsafe { MultiByteToWideChar(CP_ACP, MULTI_BYTE_TO_WIDE_CHAR_FLAGS(0), bytes, None) };
    if wide_len <= 0 {
        return String::from_utf8_lossy(bytes).into_owned();
    }

    let mut wide = vec![0_u16; wide_len as usize];
    // SAFETY: `wide` is writable and exactly as long as the length requested
    // by the preceding call.
    let written = unsafe {
        MultiByteToWideChar(
            CP_ACP,
            MULTI_BYTE_TO_WIDE_CHAR_FLAGS(0),
            bytes,
            Some(&mut wide),
        )
    };
    if written <= 0 {
        return String::from_utf8_lossy(bytes).into_owned();
    }
    wide.truncate(written as usize);
    String::from_utf16_lossy(&wide)
}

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

    if end + 1 >= data.len() {
        return None;
    }

    Some(decode_utf16_lossy(&data[offset..end]))
}

fn decode_utf16_lossy(bytes: &[u8]) -> String {
    let words: Vec<u16> = bytes
        .chunks_exact(2)
        .map(|chunk| u16::from_le_bytes(chunk.try_into().expect("2-byte chunk")))
        .collect();
    String::from_utf16_lossy(&words)
}

fn read_u16(data: &[u8], offset: usize) -> Result<u16, String> {
    let bytes = data
        .get(offset..offset + 2)
        .ok_or_else(|| format!("unexpected end of data at offset {offset}"))?;
    Ok(u16::from_le_bytes(bytes.try_into().expect("2-byte chunk")))
}

fn read_u32(data: &[u8], offset: usize) -> Result<u32, String> {
    let bytes = data
        .get(offset..offset + 4)
        .ok_or_else(|| format!("unexpected end of data at offset {offset}"))?;
    Ok(u32::from_le_bytes(bytes.try_into().expect("4-byte chunk")))
}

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

fn looks_like_windows_path(value: &str) -> bool {
    let bytes = value.as_bytes();
    bytes.len() >= 3 && bytes[1] == b':' && (bytes[2] == b'\\' || bytes[2] == b'/')
}

fn looks_like_unc_path(value: &str) -> bool {
    value.starts_with("\\\\") || value.starts_with("//")
}

/// Returns whether `path` has a `.lnk` extension, ignoring ASCII case.
pub(crate) fn is_lnk_file(path: &Path) -> bool {
    path.extension()
        .and_then(|extension| extension.to_str())
        .is_some_and(|extension| extension.eq_ignore_ascii_case("lnk"))
}
