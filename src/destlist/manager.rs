//! Direct manager for Explorer Quick Access DestList files.

use std::collections::HashSet;
use std::path::{Path, PathBuf};
use std::time::Duration;

use crate::error::WincentError;
use crate::platform::path::{
    PathComparisonCache, normalize_path_for_ui_dedupe, path_to_shell_string,
};
use crate::{QuickAccess, WincentResult};

use super::parser::{
    AutomaticDestinations, DEFAULT_RECENT_FILES_RESULT_LIMIT, DestListEntry, DestListKind,
    frequent_folders_dest_path, parse_bytes_with_kind, parse_file, recent_files_dest_path,
};
use super::{DestListEditSession, DestListItemUpdate};

/// Direct reader and writer for Explorer's Quick Access DestList files.
#[derive(Debug, Clone, Copy)]
pub struct DestListManager {
    timeout: Duration,
}

impl Default for DestListManager {
    fn default() -> Self {
        Self {
            timeout: Duration::from_secs(10),
        }
    }
}

impl DestListManager {
    /// Creates a manager with a ten-second Shell Link serialization timeout.
    #[must_use]
    pub fn new() -> Self {
        Self::default()
    }

    /// Returns the Recent Files DestList backing-file path.
    pub fn recent_files_dest_path() -> WincentResult<PathBuf> {
        recent_files_dest_path()
    }

    /// Returns the Frequent Folders DestList backing-file path.
    pub fn frequent_folders_dest_path() -> WincentResult<PathBuf> {
        frequent_folders_dest_path()
    }

    /// Parses a backing file for raw CFB and DestList diagnostics.
    ///
    /// # Errors
    ///
    /// Returns file I/O or DestList parsing errors.
    pub(crate) fn parse_file(path: impl AsRef<Path>) -> WincentResult<AutomaticDestinations> {
        parse_file(path)
    }

    /// Parses a renamed backing file with an explicit logical list kind.
    ///
    /// # Errors
    ///
    /// Returns file I/O or DestList parsing errors.
    pub(crate) fn parse_file_with_kind(
        path: impl AsRef<Path>,
        kind: DestListKind,
    ) -> WincentResult<AutomaticDestinations> {
        let data = std::fs::read(path).map_err(WincentError::Io)?;
        parse_bytes_with_kind(data, kind)
    }

    /// Parses an in-memory backing file without a known list kind.
    ///
    /// # Errors
    ///
    /// Returns DestList parsing errors.
    pub(crate) fn parse_bytes(data: Vec<u8>) -> WincentResult<AutomaticDestinations> {
        parse_bytes_with_kind(data, DestListKind::Unknown)
    }

    /// Parses an in-memory backing file with an explicit logical list kind.
    ///
    /// # Errors
    ///
    /// Returns DestList parsing errors.
    pub(crate) fn parse_bytes_with_kind(
        data: Vec<u8>,
        kind: DestListKind,
    ) -> WincentResult<AutomaticDestinations> {
        parse_bytes_with_kind(data, kind)
    }

    /// Creates a manager with the specified nonzero Shell Link timeout.
    ///
    /// # Errors
    ///
    /// Returns [`WincentError::InvalidArgument`] when `timeout` is zero.
    pub fn with_timeout(timeout: Duration) -> WincentResult<Self> {
        if timeout.is_zero() {
            return Err(WincentError::InvalidArgument(
                "DestList timeout must be greater than zero".to_string(),
            ));
        }
        Ok(Self { timeout })
    }

    /// Returns the configured Shell Link timeout.
    #[must_use]
    pub const fn timeout(&self) -> Duration {
        self.timeout
    }

    /// Starts a staged edit for one backing file.
    ///
    /// `QuickAccess::All` is rejected because Windows provides no atomic
    /// transaction spanning the Recent Files and Frequent Folders files.
    pub(crate) fn edit(&self, qa_type: QuickAccess) -> WincentResult<DestListEditSession> {
        DestListEditSession::open(self, qa_type)
    }

    /// Returns every raw DestList entry without UI filtering or result limits.
    ///
    /// Unlike [`crate::destlist::DestList::entries`], which returns the entries
    /// of one already-parsed DestList, this reads the selected Quick Access
    /// category's backing file and returns all persisted entries.
    ///
    /// # Errors
    ///
    /// Returns file I/O or DestList parsing errors.
    pub fn entries(&self, qa_type: QuickAccess) -> WincentResult<Vec<DestListEntry>> {
        match qa_type {
            QuickAccess::RecentFiles => Ok(parse_recent()?.cfb_entries().to_vec()),
            QuickAccess::FrequentFolders => Ok(parse_frequent()?.cfb_entries().to_vec()),
            QuickAccess::All => {
                let mut entries = parse_recent()?.cfb_entries().to_vec();
                entries.extend_from_slice(parse_frequent()?.cfb_entries());
                Ok(entries)
            }
        }
    }

    /// Returns entries predicted to be displayed in the Quick Access UI.
    ///
    /// This applies checksum, score, ordinary-candidate hidden, Shell Link,
    /// ordering, deduplication, Frequent slot, Recent result-window, and
    /// Folder Options hidden/protected-item rules. Hidden state comes from the
    /// attributes serialized in each numeric Shell Link stream, not from the
    /// target's current filesystem attributes. This models the Quick Access UI,
    /// not an independent Shell query; Shell results may differ on some builds.
    /// Section visibility flags such as `ShowRecent` and `ShowFrequent` are not
    /// applied here.
    ///
    /// # Errors
    ///
    /// Returns file I/O, registry, or DestList parsing errors.
    pub fn ui_entries(&self, qa_type: QuickAccess) -> WincentResult<Vec<DestListEntry>> {
        match qa_type {
            QuickAccess::RecentFiles => ui_entries(parse_recent()?, true),
            QuickAccess::FrequentFolders => ui_entries(parse_frequent()?, false),
            QuickAccess::All => {
                let mut entries = self.ui_entries(QuickAccess::RecentFiles)?;
                let mut seen: HashSet<String> = entries
                    .iter()
                    .map(|entry| normalize_path_for_ui_dedupe(entry.path()))
                    .collect();
                for entry in self.ui_entries(QuickAccess::FrequentFolders)? {
                    if seen.insert(normalize_path_for_ui_dedupe(entry.path())) {
                        entries.push(entry);
                    }
                }
                Ok(entries)
            }
        }
    }

    /// Returns whether a raw entry matches `path`.
    ///
    /// Matching normalizes separators and `.` components, compares case using
    /// Windows ordinal rules, and canonicalizes paths when possible, consistent with
    /// [`crate::manager::QuickAccessManager::contains_path`].
    ///
    /// # Errors
    ///
    /// Returns [`WincentError::InvalidPath`] when `path` is empty or is not
    /// representable as UTF-8, or the same errors as [`Self::entries`].
    pub fn contains_path<P: AsRef<Path>>(
        &self,
        path: P,
        qa_type: QuickAccess,
    ) -> WincentResult<bool> {
        let path = path_to_shell_string(path.as_ref())?;
        let mut path_comparisons = PathComparisonCache::default();
        Ok(self
            .entries(qa_type)?
            .iter()
            .any(|entry| path_comparisons.paths_equal(entry.path(), &path)))
    }

    /// Returns raw entries whose resolved or stored path contains `keyword`.
    ///
    /// # Errors
    ///
    /// Returns the same errors as [`Self::entries`].
    pub fn find_entries_containing(
        &self,
        keyword: &str,
        qa_type: QuickAccess,
    ) -> WincentResult<Vec<DestListEntry>> {
        let keyword = keyword.to_lowercase();
        Ok(self
            .entries(qa_type)?
            .into_iter()
            .filter(|entry| {
                entry.path().to_lowercase().contains(&keyword)
                    || entry.raw_path().to_lowercase().contains(&keyword)
            })
            .collect())
    }

    /// Returns whether any raw entry contains `keyword`.
    ///
    /// # Errors
    ///
    /// Returns the same errors as [`Self::find_entries_containing`].
    pub fn contains_keyword(&self, keyword: &str, qa_type: QuickAccess) -> WincentResult<bool> {
        Ok(!self.find_entries_containing(keyword, qa_type)?.is_empty())
    }

    /// Adds a Recent file at the front of the Recent Files DestList.
    ///
    /// Also records parent-folder usage in Frequent Folders, coalescing visits
    /// within one minute as observed for `SHAddToRecentDocs`. The two files cannot be
    /// committed atomically; a failure in the second commit leaves Recent added.
    ///
    /// # Errors
    ///
    /// Returns [`WincentError::InvalidPath`] for an empty or non-Unicode path,
    /// validation, Shell Link serialization, concurrency, or I/O errors.
    /// After the Recent Files commit succeeds, a Frequent Folders commit failure
    /// is reported as [`WincentError::DestListPostCommit`].
    pub fn add_recent_file<P: AsRef<Path>>(&self, path: P) -> WincentResult<DestListEntry> {
        let path = path_to_shell_string(path.as_ref())?;
        let mut edit = self.edit(QuickAccess::RecentFiles)?;
        let added = edit.add_recent_file(&path)?;
        let parent = Path::new(&path).parent().ok_or_else(|| {
            WincentError::InvalidArgument("Recent file has no parent directory".to_string())
        })?;
        let mut frequent = self.edit(QuickAccess::FrequentFolders)?;
        frequent.record_folder_usage(parent)?;
        edit.commit()?;
        frequent
            .commit()
            .map_err(|source| WincentError::DestListPostCommit {
                step: "record_parent_folder_usage",
                source: Box::new(source),
            })?;
        Ok(added)
    }

    /// Adds a visible unpinned folder at the front of Frequent Folders.
    ///
    /// # Errors
    ///
    /// Returns [`WincentError::InvalidPath`] for an empty or non-Unicode path,
    /// or validation, serialization, concurrency, or I/O errors.
    pub fn add_frequent_folder<P: AsRef<Path>>(&self, path: P) -> WincentResult<DestListEntry> {
        let mut edit = self.edit(QuickAccess::FrequentFolders)?;
        let added = edit.add_frequent_folder(path)?;
        edit.commit()?;
        Ok(added)
    }

    /// Adds a folder to the end of the pinned Frequent Folders group.
    ///
    /// # Errors
    ///
    /// Returns [`WincentError::InvalidPath`] for an empty or non-Unicode path,
    /// or validation, serialization, concurrency, or I/O errors.
    pub fn add_pinned_frequent_folder<P: AsRef<Path>>(
        &self,
        path: P,
    ) -> WincentResult<DestListEntry> {
        let mut edit = self.edit(QuickAccess::FrequentFolders)?;
        let added = edit.add_pinned_frequent_folder(path)?;
        edit.commit()?;
        Ok(added)
    }

    /// Physically removes matching entries and streams, then deletes Recent links.
    ///
    /// # Errors
    ///
    /// Returns [`WincentError::InvalidPath`] for an empty or non-Unicode path,
    /// or validation, concurrency, link-cleanup, or I/O errors.
    pub fn remove_entry<P: AsRef<Path>>(
        &self,
        path: P,
        qa_type: QuickAccess,
    ) -> WincentResult<DestListEntry> {
        let path = path_to_shell_string(path.as_ref())?;
        let mut edit = self.edit(qa_type)?;
        let removed = edit.remove_entry(&path)?;
        edit.commit()?;
        Ok(removed)
    }

    /// Updates the supported system-mutated fields of one raw entry.
    ///
    /// # Errors
    ///
    /// Returns [`WincentError::InvalidPath`] for an empty or non-Unicode path,
    /// or validation, concurrency, or I/O errors.
    pub(crate) fn update_item<P: AsRef<Path>>(
        &self,
        path: P,
        qa_type: QuickAccess,
        update: DestListItemUpdate,
    ) -> WincentResult<DestListEntry> {
        let path = path_to_shell_string(path.as_ref())?;
        let mut edit = self.edit(qa_type)?;
        let updated = edit.update_item(&path, update)?;
        edit.commit()?;
        Ok(updated)
    }

    /// Updates one entry selected by its exact DestList entry id.
    pub(crate) fn update_entry(
        &self,
        entry_id: u64,
        qa_type: QuickAccess,
        update: DestListItemUpdate,
    ) -> WincentResult<DestListEntry> {
        let mut edit = self.edit(qa_type)?;
        let updated = edit.update_entry(entry_id, update)?;
        edit.commit()?;
        Ok(updated)
    }

    /// Rebuilds a CFB with only its root entry, removing all streams and pinned folders.
    ///
    /// Only Recent shortcuts whose targets match removed DestList entry paths are removed.
    /// Numeric stream Shell Link targets are not consulted.
    /// Orphan and unrelated shortcuts, including parent-directory links, are retained.
    /// `All` clears Recent Files first, then Frequent Folders.
    ///
    /// # Errors
    ///
    /// Returns validation, concurrency, link-cleanup, or I/O errors. A
    /// post-commit side effect or verification failure is reported as
    /// [`WincentError::DestListPostCommit`].
    pub fn empty_entries(&self, qa_type: QuickAccess) -> WincentResult<Vec<DestListEntry>> {
        self.empty_items_with_cleanup(qa_type, false)
    }

    /// Rebuilds an empty CFB and deletes all recognizable Recent shortcuts of its type.
    ///
    /// Unlike [`Self::empty_entries`], this can delete unrelated applications' links,
    /// user-created links, or orphan/parent-directory links. It classifies `.lnk`
    /// files using the Shell Link header's directory attribute, which may be wrong
    /// or missing in links made by third-party tools. Unreadable or unrecognized
    /// links are skipped. `All` runs Recent first.
    ///
    /// # Errors
    ///
    /// Returns validation, concurrency, link-cleanup, or I/O errors. A
    /// post-commit side effect or verification failure is reported as
    /// [`WincentError::DestListPostCommit`].
    pub fn empty_entries_with_broad_link_cleanup(
        &self,
        qa_type: QuickAccess,
    ) -> WincentResult<Vec<DestListEntry>> {
        self.empty_items_with_cleanup(qa_type, true)
    }

    fn empty_items_with_cleanup(
        &self,
        qa_type: QuickAccess,
        broad_link_cleanup: bool,
    ) -> WincentResult<Vec<DestListEntry>> {
        match qa_type {
            QuickAccess::RecentFiles | QuickAccess::FrequentFolders => {
                let mut edit = self.edit(qa_type)?;
                let removed = if broad_link_cleanup {
                    edit.empty_items_with_broad_link_cleanup()?
                } else {
                    edit.empty_items()?
                };
                edit.commit()?;
                Ok(removed)
            }
            QuickAccess::All => {
                let mut removed =
                    self.empty_items_with_cleanup(QuickAccess::RecentFiles, broad_link_cleanup)?;
                match self
                    .empty_items_with_cleanup(QuickAccess::FrequentFolders, broad_link_cleanup)
                {
                    Ok(frequent) => removed.extend(frequent),
                    Err(source) => {
                        return Err(WincentError::PartialEmpty {
                            recent_files_cleared: true,
                            frequent_folders_cleared: false,
                            source: Box::new(source),
                        });
                    }
                }
                Ok(removed)
            }
        }
    }

    pub(super) fn target(
        &self,
        qa_type: QuickAccess,
    ) -> WincentResult<(std::path::PathBuf, DestListKind)> {
        match qa_type {
            QuickAccess::RecentFiles => Ok((recent_files_dest_path()?, DestListKind::RecentFiles)),
            QuickAccess::FrequentFolders => {
                Ok((frequent_folders_dest_path()?, DestListKind::FrequentFolders))
            }
            QuickAccess::All => Err(WincentError::UnsupportedOperation(
                "QuickAccess::All is not valid for a single DestList edit".to_string(),
            )),
        }
    }
}

fn parse_recent() -> WincentResult<AutomaticDestinations> {
    parse_file(recent_files_dest_path()?)
}

fn parse_frequent() -> WincentResult<AutomaticDestinations> {
    parse_file(frequent_folders_dest_path()?)
}

fn ui_entries(
    parsed: AutomaticDestinations,
    apply_recent_limit: bool,
) -> WincentResult<Vec<DestListEntry>> {
    let show_hidden_items = crate::visible::explorer_shows_hidden_items()?;
    let show_super_hidden_items = crate::visible::explorer_shows_super_hidden_items()?;
    let mut entries = parsed.ui_entries(show_hidden_items, show_super_hidden_items);
    if apply_recent_limit {
        entries.truncate(DEFAULT_RECENT_FILES_RESULT_LIMIT);
    }
    Ok(entries)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn rejects_zero_timeout() {
        assert!(matches!(
            DestListManager::with_timeout(Duration::ZERO),
            Err(WincentError::InvalidArgument(_))
        ));
    }
}
