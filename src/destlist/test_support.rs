//! Shared in-memory fixtures for DestList-related tests.
//!
//! This test-only module (declared under `#[cfg(test)]` in `destlist/mod.rs`)
//! builds values from `destlist::parser` directly, without creating a Compound
//! File or touching the filesystem. Tests can then adjust individual fields
//! such as `checksum_valid`, `score`, or `hide` to reach parser and visibility
//! branches that are awkward to encode through CFB bytes.
//!
//! Helpers are shared across test modules:
//! - `destlist::parser` tests use all three constructors to exercise rule,
//!   visibility, deduplication, and Shell Link stream checks.
//! - `manager` tests use [`dest_list_entry_for_test`] to feed synthetic entries
//!   through `ItemSource` and `QuickAccessManager` scenarios.
//! - `shell::clear` tests use [`dest_list_entry_for_test`] to verify unpinned
//!   Frequent Folder target filtering.
//!
//! The [`AutomaticDestinations`] fixture carries synthetic CFB metadata and
//! minimal valid Shell Link stream headers so stream validation accepts them.
//! It always embeds a version 4 [`DestList`]; version-specific rule tests build
//! their [`DestList`] directly with [`dest_list_for_test`]. Byte-level CFB
//! builders for serialization tests stay local to the modules they test.

use std::path::PathBuf;

use crate::destlist::parser::{
    AutomaticDestinations, CfbDirectoryEntry, CfbInfo, CfbStream, DestList, DestListEntry,
    DestListKind, PathSource,
};

/// Minimum Shell Link header length validated by parser stream checks.
const SHELL_LINK_HEADER_LEN: usize = 0x4c;
/// Shell Link CLSID (`00021401-0000-0000-C000-000000000046`).
const SHELL_LINK_CLSID: [u8; 16] = [
    0x01, 0x14, 0x02, 0x00, 0x00, 0x00, 0x00, 0x00, 0xC0, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x46,
];

/// Builds a parser [`DestList`] from synthetic entries.
///
/// Header counts and last-entry fields are derived from `entries`; score
/// counters, reserved header fields, and diagnostics are left empty.
pub(crate) fn dest_list_for_test(version: u32, entries: Vec<DestListEntry>) -> DestList {
    DestList {
        version,
        declared_entry_count: entries.len(),
        pinned_entry_count: entries.iter().filter(|entry| entry.is_pinned()).count() as u32,
        header_counter_raw: 0,
        header_counter_f32: 0.0,
        last_entry_id: entries.last().map(DestListEntry::entry_id).unwrap_or(0),
        last_entry_number: entries
            .last()
            .map(|entry| entry.entry_id() as u32)
            .unwrap_or(0),
        add_delete_action_count: 0,
        entries,
        diagnostics: Vec::new(),
    }
}

/// Builds an [`AutomaticDestinations`] with a version 4 [`DestList`] and
/// synthetic CFB metadata.
///
/// Each name in `stream_names` becomes both a directory entry and a stream
/// containing a minimal valid Shell Link header.
pub(crate) fn automatic_destinations_for_test(
    kind: DestListKind,
    entries: Vec<DestListEntry>,
    stream_names: &[String],
) -> AutomaticDestinations {
    AutomaticDestinations {
        kind,
        cfb_info: CfbInfo {
            major_version: 3,
            sector_size: 512,
            mini_sector_size: 64,
            mini_cutoff_size: 4096,
            directory_entries: stream_names
                .iter()
                .map(|stream_name| CfbDirectoryEntry {
                    name: stream_name.clone(),
                    path: PathBuf::from(format!("/{stream_name}")),
                    object_type: 2,
                    start_sector: None,
                    stream_size: 1,
                })
                .collect(),
            streams: stream_names
                .iter()
                .map(|stream_name| CfbStream {
                    name: stream_name.clone(),
                    path: PathBuf::from(format!("/{stream_name}")),
                    data: {
                        let mut link_data = vec![0_u8; SHELL_LINK_HEADER_LEN];
                        link_data[0..4]
                            .copy_from_slice(&(SHELL_LINK_HEADER_LEN as u32).to_le_bytes());
                        link_data[4..20].copy_from_slice(&SHELL_LINK_CLSID);
                        link_data
                    },
                })
                .collect(),
        },
        dest_list: dest_list_for_test(4, entries),
    }
}

/// Builds a synthetic [`DestListEntry`] for `path`.
///
/// `entry_id_low` forms the low 32 bits of the entry id and the hexadecimal
/// numeric stream name; `entry_id_high` supplies the high 32 bits. `rank` is
/// stored directly, and `pin_order` sets both the raw pin status (`-1` when
/// `None`) and the parsed pin order. The score defaults to `1.0` so entries
/// pass the default Frequent Folders nonzero-score threshold unless a test
/// overrides it.
pub(crate) fn dest_list_entry_for_test(
    path: &str,
    entry_id_low: u32,
    entry_id_high: u32,
    rank: i32,
    access_count: u32,
    pin_order: Option<i32>,
) -> DestListEntry {
    let entry_id = (u64::from(entry_id_high) << 32) | u64::from(entry_id_low);
    DestListEntry {
        entry_offset: 0,
        entry_len: 0,
        mru_position: 0,
        checksum: 0,
        checksum_valid: true,
        entry_id,
        hostname: String::new(),
        volume_droid: String::new(),
        file_droid: String::new(),
        volume_birth_droid: String::new(),
        file_birth_droid: String::new(),
        file_droid_mac: String::new(),
        stream_name: format!("{entry_id_low:x}"),
        raw_path: path.to_string(),
        path: path.to_string(),
        pin_status: pin_order.unwrap_or(-1),
        pin_order,
        rank,
        count: access_count,
        score: 1.0,
        last_access_filetime: Some(100 + u64::from(entry_id_low)),
        sps_size: None,
        hide: None,
        reserved_7c: None,
        path_sources: vec![PathSource::new("test", path)],
        warnings: Vec::new(),
    }
}
