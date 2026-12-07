//! Native Shell COM enumeration shared by Quick Access operations.
//!
//! All functions in this module require COM to be initialized on the current
//! thread and must run on one of the STA workers in [`super::thread`].

use crate::platform::path::PathComparisonCache;
use crate::{WincentResult, error::WincentError};
use windows::Win32::System::Com::{CLSCTX_INPROC_SERVER, CLSCTX_LOCAL_SERVER, CoCreateInstance};
use windows::Win32::System::Variant::VARIANT;
use windows::Win32::UI::Shell::{Folder, FolderItem, FolderItems, IShellDispatch, Shell};

/// Shell namespace GUID for the combined Quick Access/Home view.
pub(crate) const QUICK_ACCESS_GUID: &str = "679f85cb-0220-4080-b29b-5540cc05aab6";
/// Shell namespace GUID for the Home view.
pub(crate) const HOME_GUID: &str = "f874310e-b6b7-47dc-bc84-b9e6b38f5903";
/// Shell namespace for the combined Quick Access/Home view.
pub(crate) const QUICK_ACCESS_NAMESPACE: &str = "shell:::{679f85cb-0220-4080-b29b-5540cc05aab6}";
/// Shell namespace GUID for frequent folders in Windows Quick Access.
pub(crate) const FREQUENT_FOLDERS_NAMESPACE: &str =
    "shell:::{3936E9E4-D92C-4EEE-A85A-BC16D5EA0819}";

/// Extracts a non-empty file-system path from a Shell folder item.
///
/// `Ok(None)` means the item has no file-system path (for example a virtual
/// item). A failing `FolderItem::Path` call is returned as an error so callers
/// can distinguish an unreadable item from a non-matching one.
fn item_path(item: &FolderItem) -> WincentResult<Option<String>> {
    // SAFETY: Callers pass a live FolderItem interface obtained from Shell COM;
    // Path returns a COM BSTR copied into an owned Rust String before returning.
    let path = unsafe { item.Path() }.map_err(|error| {
        WincentError::SystemError(format!("Failed to read Shell item path: {error}"))
    })?;
    let value = path.to_string();
    if value.trim().is_empty() {
        Ok(None)
    } else {
        Ok(Some(value))
    }
}

/// Retrieves the item collection from a Shell folder.
fn folder_items(folder: &Folder) -> WincentResult<FolderItems> {
    // SAFETY: `folder` is a live Shell Folder interface and COM is initialized
    // by the caller's STA worker.
    unsafe {
        folder.Items().map_err(|error| {
            WincentError::SystemError(format!("Failed to enumerate Quick Access items: {error}"))
        })
    }
}

fn items_count(items: &FolderItems) -> WincentResult<i32> {
    // SAFETY: `items` is a live FolderItems collection on the current STA thread.
    unsafe {
        items.Count().map_err(|error| {
            WincentError::SystemError(format!("Failed to get item count: {error}"))
        })
    }
}

fn item_at(items: &FolderItems, index: i32) -> WincentResult<FolderItem> {
    let index_variant = VARIANT::from(index);
    // SAFETY: The collection is live for the loop and the index VARIANT lives
    // until Item returns.
    unsafe {
        items.Item(&index_variant).map_err(|error| {
            WincentError::SystemError(format!("Failed to read Shell item {index}: {error}"))
        })
    }
}

/// Finds the first Shell item whose path matches `target`.
///
/// `accept` filters items before their path is read. Per-item failures are
/// remembered and returned only when no matching item is found; this avoids
/// converting a COM/path failure into a misleading `NotInQuickAccess`.
pub(crate) fn find_item_by_path<F>(
    folder: &Folder,
    target: &str,
    mut accept: F,
) -> WincentResult<Option<FolderItem>>
where
    F: FnMut(&FolderItem) -> WincentResult<bool>,
{
    let items = folder_items(folder)?;
    let count = items_count(&items)?;
    let mut path_comparisons = PathComparisonCache::default();
    let mut first_error = None;

    for index in 0..count {
        let item = match item_at(&items, index) {
            Ok(item) => item,
            Err(error) => {
                first_error.get_or_insert(error);
                continue;
            }
        };
        match accept(&item) {
            Ok(true) => {}
            Ok(false) => continue,
            Err(error) => {
                first_error.get_or_insert(error);
                continue;
            }
        }

        match item_path(&item) {
            Ok(Some(item_path)) => {
                if path_comparisons.paths_equal(&item_path, target) {
                    return Ok(Some(item));
                }
            }
            Ok(None) => {}
            Err(error) => {
                first_error.get_or_insert(error);
            }
        }
    }

    if let Some(error) = first_error {
        Err(error)
    } else {
        Ok(None)
    }
}

fn shell_dispatch() -> WincentResult<IShellDispatch> {
    // SAFETY: Called only after COM initialization. CoCreateInstance returns an
    // interface pointer managed by the windows crate wrapper.
    unsafe {
        CoCreateInstance(&Shell, None, CLSCTX_INPROC_SERVER | CLSCTX_LOCAL_SERVER).map_err(
            |error| {
                WincentError::SystemError(format!("Failed to create Shell COM object: {error}"))
            },
        )
    }
}

/// Opens a Shell namespace by path or GUID.
pub(crate) fn shell_folder(namespace: &str) -> WincentResult<Folder> {
    let shell = shell_dispatch()?;
    let variant = VARIANT::from(namespace);

    // SAFETY: `shell` is a live IShellDispatch interface and `variant`
    // contains a namespace string that lives until NameSpace returns.
    unsafe {
        shell.NameSpace(&variant).map_err(|error| {
            WincentError::SystemError(format!(
                "Failed to open shell namespace {namespace}: {error}"
            ))
        })
    }
}
