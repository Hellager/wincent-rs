//! Native Quick Access clearing primitives.
//!
//! Recent Files are cleared through `SHAddToRecentDocs(SHARD_PATHW, NULL)` on
//! an STA worker. Frequent Folders cleanup is synchronous filesystem work: it
//! deletes matching Recent shortcuts first, then removes the Frequent Folders
//! backing file. Partial cleanup is possible if a later step fails.
//!
//! The filesystem cleanup has no timeout boundary and does not cancel an
//! in-flight Explorer write.

use super::SHARD_PATHW;
use crate::{
    WincentResult,
    destlist::{frequent_folders_dest_path, parse_file_if_exists},
    error::WincentError,
    lock::MutationPermit,
    platform::path::normalize_path_for_comparison_with,
    recent_links,
};
use std::{collections::HashSet, io::ErrorKind, path::Path, time::Duration};
use windows::Win32::UI::Shell::SHAddToRecentDocs;

/// Clears the Windows Recent Files list via a dedicated STA worker.
///
/// # Errors
///
/// Returns timeout, worker-capacity, or COM setup errors from
/// [`super::thread::run_on_sta_thread_with_permit`].
pub(crate) fn clear_recent_files(timeout: Duration, permit: MutationPermit) -> WincentResult<()> {
    super::thread::run_on_sta_thread_with_permit(
        || {
            // SAFETY: SHARD_PATHW with a null data pointer is a documented
            // Windows API pattern for clearing the recent documents list.
            unsafe { SHAddToRecentDocs(SHARD_PATHW, None) };
            Ok(())
        },
        timeout,
        permit,
    )
}

/// Clears Frequent Folders backing data and matching Recent shortcuts.
///
/// Matching Recent shortcuts are removed before the jumplist file. If a later
/// step fails, shortcuts already removed stay removed and the jumplist may
/// remain. This is synchronous filesystem cleanup and has no timeout boundary.
pub(crate) fn clear_frequent_folders_filesystem() -> WincentResult<()> {
    let jumplist_file = frequent_folders_dest_path()?;
    clear_frequent_folders_filesystem_at(&jumplist_file, |targets| {
        recent_links::delete_recent_links_for_targets(targets).map(|_| ())
    })
}

fn clear_frequent_folders_filesystem_at<F>(
    jumplist_file: &Path,
    delete_links: F,
) -> WincentResult<()>
where
    F: FnOnce(&[String]) -> WincentResult<()>,
{
    let Some(parsed) = parse_file_if_exists(jumplist_file)? else {
        return Ok(());
    };
    let paths = unique_paths(
        parsed
            .dest_list()
            .entries()
            .iter()
            .map(crate::destlist::DestListEntry::path),
    );

    clear_frequent_folders_data(&paths, delete_links, || {
        remove_file_if_present(jumplist_file)
    })
}

fn unique_paths<'path>(paths: impl IntoIterator<Item = &'path str>) -> Vec<String> {
    let mut unique = Vec::new();
    let mut seen = HashSet::new();

    for path in paths {
        if path.is_empty() {
            continue;
        }
        let key = normalize_path_for_comparison_with(path, |value| value.canonicalize());
        if seen.insert(key) {
            unique.push(path.to_owned());
        }
    }

    unique
}

fn clear_frequent_folders_data<FDeleteLinks, FDeleteDestList>(
    paths: &[String],
    delete_links: FDeleteLinks,
    delete_dest_list: FDeleteDestList,
) -> WincentResult<()>
where
    FDeleteLinks: FnOnce(&[String]) -> WincentResult<()>,
    FDeleteDestList: FnOnce() -> WincentResult<()>,
{
    delete_links(paths)?;
    delete_dest_list()
}

fn remove_file_if_present(path: &Path) -> WincentResult<()> {
    match std::fs::remove_file(path) {
        Ok(()) => Ok(()),
        Err(error) if error.kind() == ErrorKind::NotFound => Ok(()),
        Err(error) => Err(WincentError::Io(error)),
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::cell::RefCell;

    #[test]
    fn unique_paths_ignores_empty_and_equivalent_paths() {
        let paths = ["", "C:\\Work", "c:/work/", "C:\\Other"];

        assert_eq!(unique_paths(paths), vec!["C:\\Work", "C:\\Other"]);
    }

    #[test]
    fn missing_frequent_backing_file_is_already_clear() -> WincentResult<()> {
        let directory = tempfile::tempdir()?;
        let missing = directory.path().join("missing.automaticDestinations-ms");

        clear_frequent_folders_filesystem_at(&missing, |_| {
            panic!("missing backing file must not trigger link cleanup")
        })?;
        Ok(())
    }

    #[test]
    fn frequent_clear_deletes_shortcuts_before_destlist() -> WincentResult<()> {
        let calls = RefCell::new(Vec::new());
        let paths = vec!["C:\\Work".to_string()];

        clear_frequent_folders_data(
            &paths,
            |targets| {
                assert_eq!(targets, paths);
                calls.borrow_mut().push("shortcuts");
                Ok(())
            },
            || {
                calls.borrow_mut().push("destlist");
                Ok(())
            },
        )?;

        assert_eq!(*calls.borrow(), ["shortcuts", "destlist"]);
        Ok(())
    }

    #[test]
    fn frequent_clear_preserves_destlist_when_shortcut_cleanup_fails() {
        let destlist_deleted = RefCell::new(false);
        let error = clear_frequent_folders_data(
            &["C:\\Work".to_string()],
            |_| Err(WincentError::SystemError("cleanup failed".to_string())),
            || {
                *destlist_deleted.borrow_mut() = true;
                Ok(())
            },
        )
        .unwrap_err();

        assert!(matches!(error, WincentError::SystemError(message) if message == "cleanup failed"));
        assert!(!*destlist_deleted.borrow());
    }
}
