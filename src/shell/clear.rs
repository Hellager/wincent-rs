//! Native Quick Access clear operations.

use super::SHARD_PATHW;
use crate::{
    WincentResult,
    destlist::{DestListEntry, frequent_folders_dest_path, parse_file_if_exists},
    error::WincentError,
    lock::{MutationPermit, MutationPermits},
    platform::path::{
        normalize_path_for_comparison_with, normalize_path_lightweight, normalized_paths_equal,
    },
    recent_links,
};
use std::collections::HashSet;
use std::time::Duration;
use windows::Win32::System::Com::{CLSCTX_INPROC_SERVER, CoCreateInstance};
use windows::Win32::UI::Shell::{
    ApplicationDestinations, IApplicationDestinations, SHAddToRecentDocs,
};
use windows::core::w;

/// Clears Recent Files and Recent shortcuts through the Shell API.
pub(crate) fn clear_recent_files(timeout: Duration, permit: MutationPermit) -> WincentResult<()> {
    super::thread::run_on_sta_thread_with_permit(
        || {
            // SAFETY: A null data pointer clears recent documents for SHARD_PATHW.
            unsafe { SHAddToRecentDocs(SHARD_PATHW, None) };
            Ok(())
        },
        timeout,
        permit,
    )
}

/// Clears Explorer's unpinned Frequent destinations, retaining pinned entries.
///
/// The operation also removes matching Recent shortcuts, so the caller must
/// supply admission for the Recent Files category as well as Frequent Folders.
pub(crate) fn clear_frequent_folders(
    timeout: Duration,
    permits: MutationPermits,
) -> WincentResult<()> {
    super::thread::run_on_sta_thread_with_permits(
        || {
            let paths = snapshot_frequent_unpinned_paths()?;
            // SAFETY: COM is initialized on this STA worker; the object stays on
            // this thread and the AppID string is statically terminated.
            let destinations: IApplicationDestinations =
                unsafe { CoCreateInstance(&ApplicationDestinations, None, CLSCTX_INPROC_SERVER)? };
            // SAFETY: Both calls use a live interface on its owning STA.
            unsafe {
                destinations.SetAppID(w!("Microsoft.Windows.Explorer"))?;
                destinations.RemoveAllDestinations()?;
            }
            cleanup_links(&paths)
        },
        timeout,
        permits,
    )
}

fn snapshot_frequent_unpinned_paths() -> WincentResult<Vec<String>> {
    let Some(parsed) = parse_file_if_exists(frequent_folders_dest_path()?)? else {
        return Ok(Vec::new());
    };
    Ok(unpinned_paths_except_pinned(parsed.dest_list().entries()))
}

fn unpinned_paths_except_pinned(entries: &[DestListEntry]) -> Vec<String> {
    let pinned = unique_paths(
        entries
            .iter()
            .filter(|entry| entry.is_pinned())
            .map(DestListEntry::path),
    );
    unique_paths(
        entries
            .iter()
            .filter(|entry| !entry.is_pinned())
            .map(DestListEntry::path),
    )
    .into_iter()
    .filter(|path| !pinned.iter().any(|pin| paths_equal(path, pin)))
    .collect()
}

fn paths_equal(left: &str, right: &str) -> bool {
    let left = normalize_path_lightweight(left);
    let right = normalize_path_lightweight(right);
    normalized_paths_equal(&left, &right)
        || normalized_paths_equal(
            &normalize_path_for_comparison_with(&left, |path| path.canonicalize()),
            &normalize_path_for_comparison_with(&right, |path| path.canonicalize()),
        )
}

fn unique_paths<'a>(paths: impl IntoIterator<Item = &'a str>) -> Vec<String> {
    let mut result = Vec::new();
    let mut seen = HashSet::new();
    for path in paths {
        if !path.is_empty() && seen.insert(normalize_path_lightweight(path)) {
            result.push(path.to_owned());
        }
    }
    result
}

fn cleanup_links(paths: &[String]) -> WincentResult<()> {
    recent_links::delete_recent_links_for_targets(paths)
        .map(|_| ())
        .map_err(|source| WincentError::PostClearLinkCleanup {
            source: Box::new(source),
        })
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::destlist::test_support::dest_list_entry_for_test;

    #[test]
    fn unique_paths_ignores_empty_and_equivalent_paths() {
        assert_eq!(
            unique_paths(["", "C:\\Work", "c:/work/", "C:\\Other"]),
            ["C:\\Work", "C:\\Other"]
        );
    }

    #[test]
    fn frequent_targets_exclude_pinned_and_duplicate_aliases() {
        let entries = vec![
            dest_list_entry_for_test("C:\\Pinned", 1, 0, -1, 0, Some(0)),
            dest_list_entry_for_test("c:/pinned/", 2, 0, 0, 3, None),
            dest_list_entry_for_test("C:\\Dynamic", 3, 0, 0, 3, None),
            dest_list_entry_for_test("c:/dynamic/", 4, 0, 1, 3, None),
            dest_list_entry_for_test("C:\\Hidden", 5, 0, 100, 0, None),
        ];
        assert_eq!(
            unpinned_paths_except_pinned(&entries),
            ["C:\\Dynamic", "C:\\Hidden"]
        );
    }
}
