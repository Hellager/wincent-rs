//! Compound File Binary (CFB) container access for DestList parsing.
//!
//! [`CompoundFile`] wraps the `cfb` crate to read V3 (512-byte sectors) and V4
//! (4096-byte sectors) containers, enumerate every directory entry, and read all
//! streams into memory. `super::parser` converts this representation into the
//! public container metadata and uses the stream map for `DestList` and numeric
//! Shell Link lookup. `super::add` (folder-usage updates) and `super::update`
//! use [`replace_stream`] to rewrite `/DestList` inside a staged CFB image
//! before an edit session is committed.
//!
//! Parsing errors are returned as [`CfbResult`] strings for
//! `super::parser` to wrap in [`WincentError::DestListParse`]. Stream-name
//! lookup follows CFB's ASCII case-insensitive directory rule, while
//! [`replace_stream`] preserves unrelated directory entries and streams.
//!
//! The adapter exposes logical streams only: [`DirectoryEntry::start_sector`]
//! is always `None`, and DestList entry offsets are logical stream offsets
//! rather than physical container offsets. Mini sectors are 64 bytes with a
//! 4096-byte mini-stream cutoff, as defined for CFB V3 and V4.

use std::io::{Cursor, Read, Write};
use std::path::PathBuf;

#[cfg(test)]
use std::path::Path;

use crate::WincentResult;
use crate::error::WincentError;

pub(super) type CfbResult<T> = Result<T, String>;

const V3_SECTOR_SIZE: usize = 512;
const V4_SECTOR_SIZE: usize = 4096;
const MINI_SECTOR_SIZE: usize = 64;
const MINI_STREAM_CUTOFF_SIZE: u32 = 4096;

/// Raw CFB directory entry metadata exposed to the DestList parser.
#[derive(Debug, Clone)]
pub(super) struct DirectoryEntry {
    /// Entry name without its parent path.
    pub(super) name: String,
    /// Full logical path inside the container.
    pub(super) path: PathBuf,
    /// CFB object type: `5` root, `2` stream, or `1` storage.
    pub(super) object_type: u8,
    /// Allocator start sector, always `None` with the logical `cfb` backend.
    pub(super) start_sector: Option<u32>,
    /// Logical stream size in bytes.
    pub(super) stream_size: u64,
}

/// Complete contents of one CFB stream read into memory.
#[derive(Debug, Clone)]
pub(super) struct StreamData {
    /// Stream entry name without its parent path.
    pub(super) name: String,
    /// Full logical path inside the container.
    pub(super) path: PathBuf,
    /// Stream bytes validated against the declared directory size.
    pub(super) data: Vec<u8>,
}

/// Parsed logical view of a Compound File Binary container.
#[derive(Debug)]
pub(super) struct CompoundFile {
    /// CFB major version (`3` or `4`).
    pub(super) major_version: u16,
    /// Regular sector size in bytes.
    pub(super) sector_size: usize,
    /// Mini-sector size in bytes.
    pub(super) mini_sector_size: usize,
    /// Stream-size cutoff below which mini streams are used.
    pub(super) mini_cutoff_size: u32,
    /// Every directory entry in walk order.
    pub(super) directory: Vec<DirectoryEntry>,
    /// Every stream with its complete bytes.
    pub(super) streams: Vec<StreamData>,
}

impl CompoundFile {
    /// Parses container metadata and reads every directory stream into memory.
    pub(super) fn parse(data: Vec<u8>) -> CfbResult<Self> {
        let mut compound = ::cfb::CompoundFile::open(Cursor::new(data)).map_err(|error| {
            format!("failed to parse OLE Compound File Binary container: {error}")
        })?;

        let (major_version, sector_size) = match compound.version() {
            ::cfb::Version::V3 => (3, V3_SECTOR_SIZE),
            ::cfb::Version::V4 => (4, V4_SECTOR_SIZE),
        };

        let entries: Vec<_> = compound.walk().collect();
        let directory = entries
            .iter()
            .map(|entry| DirectoryEntry {
                name: entry.name().to_string(),
                path: entry.path().to_path_buf(),
                object_type: cfb_object_type(entry),
                // rust-cfb exposes logical objects, not allocator-specific sectors.
                start_sector: None,
                stream_size: entry.len(),
            })
            .collect();

        let mut streams = Vec::new();
        for entry in entries.iter().filter(|entry| entry.is_stream()) {
            streams.push(read_stream(&mut compound, entry)?);
        }

        Ok(Self {
            major_version,
            sector_size,
            mini_sector_size: MINI_SECTOR_SIZE,
            mini_cutoff_size: MINI_STREAM_CUTOFF_SIZE,
            directory,
            streams,
        })
    }

    /// Finds a stream by entry name using ASCII case-insensitive matching.
    pub(super) fn stream(&self, name: &str) -> Option<&[u8]> {
        self.streams
            .iter()
            .find(|stream| stream.name.eq_ignore_ascii_case(name))
            .map(|stream| stream.data.as_slice())
    }

    /// Finds a stream by exact logical path (used by parser tests).
    #[cfg(test)]
    pub(super) fn stream_at(&self, path: &Path) -> Option<&[u8]> {
        self.streams
            .iter()
            .find(|stream| stream.path == path)
            .map(|stream| stream.data.as_slice())
    }
}

/// Rewrites one stream in an existing CFB image and returns the full bytes.
///
/// Context strings distinguish container-open errors from stream-creation
/// errors so callers can report whether the original file was malformed or the
/// replacement stream could not be written.
pub(super) fn replace_stream(
    original: Vec<u8>,
    stream_path: &str,
    contents: &[u8],
    open_error_context: &str,
    create_error_context: Option<&str>,
) -> WincentResult<Vec<u8>> {
    let mut compound = ::cfb::CompoundFile::open(Cursor::new(original))
        .map_err(|error| WincentError::DestListParse(format!("{open_error_context}: {error}")))?;
    let mut stream =
        compound
            .create_stream(stream_path)
            .map_err(|error| match create_error_context {
                Some(context) => WincentError::DestListParse(format!("{context}: {error}")),
                None => WincentError::Io(error),
            })?;
    stream.write_all(contents).map_err(WincentError::Io)?;
    drop(stream);
    compound.flush().map_err(WincentError::Io)?;
    Ok(compound.into_inner().into_inner())
}

/// Rewrites one stream and removes optional numeric streams from a CFB image.
///
/// Explorer's `_DecayAndAddPoints` maintenance and `AddItem` overflow cleanup
/// remove entries together with their numeric Shell Link streams.
pub(super) fn replace_stream_and_remove_streams(
    original: Vec<u8>,
    stream_path: &str,
    contents: &[u8],
    remove_streams: &[String],
) -> WincentResult<Vec<u8>> {
    let mut compound = ::cfb::CompoundFile::open(Cursor::new(original))
        .map_err(|error| WincentError::DestListParse(format!("failed to open CFB: {error}")))?;
    {
        let mut stream = compound.create_stream(stream_path).map_err(|error| {
            WincentError::DestListParse(format!("failed to replace {stream_path}: {error}"))
        })?;
        stream.write_all(contents).map_err(WincentError::Io)?;
    }
    for name in remove_streams {
        let path = if name.starts_with('/') {
            name.clone()
        } else {
            format!("/{name}")
        };
        if compound.exists(&path) {
            compound.remove_stream(&path).map_err(|error| {
                WincentError::DestListParse(format!(
                    "failed to remove numeric stream {path}: {error}"
                ))
            })?;
        }
    }
    compound.flush().map_err(WincentError::Io)?;
    Ok(compound.into_inner().into_inner())
}

/// Maps a `cfb` entry to the raw CFB directory object type.
fn cfb_object_type(entry: &::cfb::Entry) -> u8 {
    if entry.is_root() {
        5
    } else if entry.is_stream() {
        2
    } else {
        1
    }
}

/// Reads one stream and verifies its length matches the directory size.
fn read_stream(
    compound: &mut ::cfb::CompoundFile<Cursor<Vec<u8>>>,
    entry: &::cfb::Entry,
) -> CfbResult<StreamData> {
    let expected_len = usize::try_from(entry.len()).map_err(|_| {
        format!(
            "CFB stream `{}` is too large to fit in memory: {} bytes",
            entry.path().display(),
            entry.len()
        )
    })?;
    let mut stream = compound.open_stream(entry.path()).map_err(|error| {
        format!(
            "failed to open CFB stream `{}`: {error}",
            entry.path().display()
        )
    })?;
    let mut data = Vec::with_capacity(expected_len);
    stream.read_to_end(&mut data).map_err(|error| {
        format!(
            "failed to read CFB stream `{}`: {error}",
            entry.path().display()
        )
    })?;
    if data.len() != expected_len {
        return Err(format!(
            "CFB stream `{}` declared {expected_len} bytes but yielded {} bytes",
            entry.path().display(),
            data.len()
        ));
    }

    Ok(StreamData {
        name: entry.name().to_string(),
        path: entry.path().to_path_buf(),
        data,
    })
}

/// Decodes little-endian UTF-16 bytes, replacing trailing odd bytes and
/// unpaired surrogates lossily.
pub(super) fn decode_utf16_lossy(bytes: &[u8]) -> String {
    let units: Vec<u16> = bytes
        .chunks_exact(2)
        .map(|chunk| u16::from_le_bytes(chunk.try_into().expect("2-byte chunk")))
        .collect();
    String::from_utf16_lossy(&units)
}

/// Reads a little-endian `u16` at `offset` or reports a bounds error.
pub(super) fn read_u16(data: &[u8], offset: usize) -> CfbResult<u16> {
    let bytes = data
        .get(offset..offset + 2)
        .ok_or_else(|| format!("unexpected end of data at offset {offset}"))?;
    Ok(u16::from_le_bytes(bytes.try_into().expect("2-byte chunk")))
}

/// Reads a little-endian `u32` at `offset` or reports a bounds error.
pub(super) fn read_u32(data: &[u8], offset: usize) -> CfbResult<u32> {
    let bytes = data
        .get(offset..offset + 4)
        .ok_or_else(|| format!("unexpected end of data at offset {offset}"))?;
    Ok(u32::from_le_bytes(bytes.try_into().expect("4-byte chunk")))
}

/// Reads a little-endian `i32` at `offset` or reports a bounds error.
pub(super) fn read_i32(data: &[u8], offset: usize) -> CfbResult<i32> {
    let bytes = data
        .get(offset..offset + 4)
        .ok_or_else(|| format!("unexpected end of data at offset {offset}"))?;
    Ok(i32::from_le_bytes(bytes.try_into().expect("4-byte chunk")))
}

/// Reads a little-endian `u64` at `offset` or reports a bounds error.
pub(super) fn read_u64(data: &[u8], offset: usize) -> CfbResult<u64> {
    let bytes = data
        .get(offset..offset + 8)
        .ok_or_else(|| format!("unexpected end of data at offset {offset}"))?;
    Ok(u64::from_le_bytes(bytes.try_into().expect("8-byte chunk")))
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::io::Write;

    #[test]
    fn rejects_wrong_magic() {
        let data = vec![0u8; 512];
        let result = CompoundFile::parse(data);
        assert!(result.is_err());
        assert!(result.unwrap_err().contains("OLE Compound File Binary"));
    }

    #[test]
    fn rejects_too_small() {
        let data = vec![0u8; 100];
        let result = CompoundFile::parse(data);
        assert!(result.is_err());
        assert!(result.unwrap_err().contains("OLE Compound File Binary"));
    }

    #[test]
    fn reads_every_stream_from_v3_container() {
        let cursor = Cursor::new(Vec::new());
        let mut writer = ::cfb::CompoundFile::create_with_version(::cfb::Version::V3, cursor)
            .expect("failed to create test CFB");

        writer
            .create_stream("/DestList")
            .expect("failed to create DestList")
            .write_all(b"dest-list")
            .expect("failed to write DestList");
        writer
            .create_stream("/1")
            .expect("failed to create numeric stream")
            .write_all(b"shell-link")
            .expect("failed to write numeric stream");
        writer.flush().expect("failed to flush test CFB");

        let parsed = CompoundFile::parse(writer.into_inner().into_inner())
            .expect("failed to parse test CFB");

        assert_eq!(parsed.major_version, 3);
        assert_eq!(parsed.streams.len(), 2);
        assert_eq!(parsed.stream("DestList"), Some(b"dest-list".as_slice()));
        assert_eq!(parsed.stream("1"), Some(b"shell-link".as_slice()));
        assert_eq!(
            parsed.stream_at(Path::new("/DestList")),
            Some(b"dest-list".as_slice())
        );
    }
}
