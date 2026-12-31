//! Public manager and query API for Explorer Quick Access DestList files.
//!
//! [`DestListManager`] resolves the Recent Files and Frequent Folders backing
//! files, exposes raw and UI-filtered entry views, and drives direct edit
//! sessions through [`DestListEditSession`]. Queries treat a missing backing
//! file as an empty category; `QuickAccess::All` concatenates Recent Files
//! before Frequent Folders, and [`DestListManager::ui_entries`] additionally
//! deduplicates overlapping paths across the two categories.
//!
//! Direct mutations stage one backing file at a time because Windows has no
//! transaction spanning both files. [`DestListManager::empty_entries`] clears
//! Recent Files before Frequent Folders and reports failures after progress
//! as [`WincentError::PartialClear`]; [`DestListManager::add_recent_file`]
//! commits Recent Files first and reports parent-folder usage failures as
//! [`WincentError::DestListPostCommit`].

use std::collections::HashSet;
use std::path::{Path, PathBuf};
use std::time::Duration;

use crate::error::WincentError;
use crate::platform::path::{
    PathComparisonCache, normalize_path_for_ui_dedupe, path_to_shell_string,
};
use crate::{QuickAccess, WincentResult};

use super::DestListEditSession;
#[cfg(test)]
use super::DestListItemUpdate;
#[cfg(test)]
use super::parser::parse_file;
use super::parser::{
    AutomaticDestinations, DEFAULT_RECENT_FILES_RESULT_LIMIT, DestListEntry, DestListKind,
    frequent_folders_dest_path, parse_file_if_exists, recent_files_dest_path,
};

/// Direct reader and writer for Explorer's Quick Access DestList files.
///
/// Queries treat a missing backing file as empty. Writes require an existing
/// container and return [`WincentError::DestListMissingBackingFile`] if absent.
/// An empty root-only CFB or zero-length `DestList` stream can be initialized.
/// Additions resolve relative paths against the current working directory.
/// A root directory or a file directly beneath a root has no usable directory
/// name for a Recent shortcut and is rejected before any replacement.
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
    ///
    /// # Errors
    ///
    /// Returns an error if the current user's Windows Recent folder cannot be
    /// resolved.
    pub fn recent_files_dest_path() -> WincentResult<PathBuf> {
        recent_files_dest_path()
    }

    /// Returns the Frequent Folders DestList backing-file path.
    ///
    /// # Errors
    ///
    /// Returns an error if the current user's Windows Recent folder cannot be
    /// resolved.
    pub fn frequent_folders_dest_path() -> WincentResult<PathBuf> {
        frequent_folders_dest_path()
    }

    /// Parses a backing file for raw CFB and DestList diagnostics.
    ///
    /// # Errors
    ///
    /// Returns file I/O or DestList parsing errors.
    #[cfg(test)]
    pub(crate) fn parse_file(path: impl AsRef<Path>) -> WincentResult<AutomaticDestinations> {
        parse_file(path)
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
    /// category's backing file and returns all persisted entries. A missing
    /// backing file yields an empty list. `QuickAccess::All` returns Recent
    /// Files entries followed by Frequent Folders entries.
    ///
    /// # Errors
    ///
    /// Returns file I/O or DestList parsing errors.
    pub fn entries(&self, qa_type: QuickAccess) -> WincentResult<Vec<DestListEntry>> {
        match qa_type {
            QuickAccess::RecentFiles => entries_if_exists(recent_files_dest_path()?),
            QuickAccess::FrequentFolders => entries_if_exists(frequent_folders_dest_path()?),
            QuickAccess::All => {
                let mut entries = entries_if_exists(recent_files_dest_path()?)?;
                entries.extend(entries_if_exists(frequent_folders_dest_path()?)?);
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
    /// applied here. `QuickAccess::All` returns Recent Files entries first and
    /// omits later Frequent Folders entries whose normalized path is already
    /// present.
    ///
    /// # Errors
    ///
    /// Returns file I/O, registry, or DestList parsing errors.
    pub fn ui_entries(&self, qa_type: QuickAccess) -> WincentResult<Vec<DestListEntry>> {
        match qa_type {
            QuickAccess::RecentFiles => ui_entries_if_exists(recent_files_dest_path()?, true),
            QuickAccess::FrequentFolders => {
                ui_entries_if_exists(frequent_folders_dest_path()?, false)
            }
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
    /// Windows ordinal rules, and canonicalizes paths when possible, consistent
    /// with [`crate::manager::QuickAccessManager`] path membership checks.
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
    /// Matching lowercases both sides and checks substring containment, so the
    /// comparison is Unicode-aware rather than ASCII-only.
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
    /// within 30 seconds as observed for `SHAddToRecentDocs`. Existing parent
    /// entries are moved to the front of the raw stream and ranks are rewritten
    /// with Explorer's `ExplorerSwapBuffer` layout. The four highest-scoring
    /// unpinned candidates lead in unsigned rank order, followed by remaining
    /// entries in descending score order. Missing parents participate in this
    /// selection with score one and an initial unranked position. The first
    /// parent in an uninitialized list retains rank -1 until a later update.
    /// V4 initialization starts at entry id 1 and replaces an orphan numeric
    /// stream with that name. Other orphan streams are retained.
    /// With the observed default total-score threshold of 150, an added usage point
    /// triggers proportional score decay when the total would exceed it.
    /// Pinned scores participate in decay. Creating a parent advances the
    /// Frequent action counter by two. The two files cannot
    /// be committed atomically. A failure in the second commit leaves Recent added.
    ///
    /// Unlike the Shell-backed
    /// [`QuickAccessManager::add_item`](crate::QuickAccessManager::add_item),
    /// this direct writer rejects a path that already has a raw DestList entry
    /// with [`WincentError::AlreadyExists`] and never revives a blocked
    /// tombstone left by Shell removal.
    ///
    /// # Errors
    ///
    /// Returns [`WincentError::InvalidPath`] for invalid paths, including files
    /// without a named parent. Validation, serialization, concurrency and I/O
    /// errors can also occur. After the Recent Files replacement, inspect
    /// [`WincentError::DestListPostCommit`]'s `progress` before retrying:
    /// the parent record may not have committed even if both links exist.
    pub fn add_recent_file<P: AsRef<Path>>(&self, path: P) -> WincentResult<DestListEntry> {
        let path = super::add::prepare_add_path(path.as_ref(), DestListKind::RecentFiles)?;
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
            .map_err(WincentError::after_recent_commit)?;
        Ok(added)
    }

    /// Adds a visible unpinned folder at the front of Frequent Folders.
    ///
    /// # Errors
    ///
    /// Returns [`WincentError::InvalidPath`] for an empty, non-Unicode or root path,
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
    /// Returns [`WincentError::InvalidPath`] for an empty, non-Unicode or root path,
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
    /// This is deliberately different from the Shell-backed logical block used
    /// by [`QuickAccessManager::remove_item`](crate::QuickAccessManager::remove_item)
    /// for Recent Files on observed Windows 10 builds: the entry and numeric
    /// stream are deleted here, while Shell removal keeps a hidden tombstone
    /// entry, stream, and shortcut. Re-adding a directly removed path creates a
    /// new entry id and stream and is immediately visible.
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
    #[cfg(test)]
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

    /// Rebuilds a CFB with only its root entry, removing all streams and pinned folders.
    ///
    /// Only Recent shortcuts whose targets match removed DestList entry paths are removed.
    /// Numeric stream Shell Link targets are not consulted.
    /// Orphan and unrelated shortcuts, including parent-directory links, are retained.
    /// `All` clears Recent Files first and stops on the first failure.
    ///
    /// # Errors
    ///
    /// Returns validation, concurrency, link-cleanup, or I/O errors. A
    /// post-commit side effect or verification failure is reported as
    /// [`WincentError::DestListPostCommit`]. For `All`, failures after progress
    /// return [`WincentError::PartialClear`]; its flags describe the CFB clears
    /// even if shortcut cleanup failed.
    pub fn empty_entries(&self, qa_type: QuickAccess) -> WincentResult<Vec<DestListEntry>> {
        self.empty_entries_with_cleanup(qa_type, false)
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
    /// [`WincentError::DestListPostCommit`]. `All` reports progress through
    /// [`WincentError::PartialClear`] as in [`Self::empty_entries`].
    pub fn empty_entries_with_broad_link_cleanup(
        &self,
        qa_type: QuickAccess,
    ) -> WincentResult<Vec<DestListEntry>> {
        self.empty_entries_with_cleanup(qa_type, true)
    }

    /// Clears one category or both (Recent first) with the selected cleanup.
    fn empty_entries_with_cleanup(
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
                let mut removed = self
                    .empty_entries_with_cleanup(QuickAccess::RecentFiles, broad_link_cleanup)
                    .map_err(|source| {
                        if matches!(source, WincentError::DestListPostCommit { .. }) {
                            WincentError::PartialClear {
                                recent_files_cleared: true,
                                frequent_folders_cleared: false,
                                source: Box::new(source),
                            }
                        } else {
                            source
                        }
                    })?;
                match self
                    .empty_entries_with_cleanup(QuickAccess::FrequentFolders, broad_link_cleanup)
                {
                    Ok(frequent) => removed.extend(frequent),
                    Err(mut source) => {
                        let frequent_folders_cleared = if let WincentError::DestListPostCommit {
                            progress,
                            ..
                        } = &mut source
                        {
                            progress.recent_files = crate::error::DestListWriteState::Complete;
                            true
                        } else {
                            false
                        };
                        return Err(WincentError::PartialClear {
                            recent_files_cleared: true,
                            frequent_folders_cleared,
                            source: Box::new(source),
                        });
                    }
                }
                Ok(removed)
            }
        }
    }

    /// Resolves the backing-file path and DestList kind for one category.
    ///
    /// `QuickAccess::All` is rejected because one edit session targets a single
    /// backing file.
    pub(super) fn target(&self, qa_type: QuickAccess) -> WincentResult<(PathBuf, DestListKind)> {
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

/// Reads and filters UI-visible entries, treating a missing file as empty.
fn ui_entries_if_exists(
    path: PathBuf,
    apply_recent_limit: bool,
) -> WincentResult<Vec<DestListEntry>> {
    let Some(parsed) = parse_file_if_exists(path)? else {
        return Ok(Vec::new());
    };
    ui_entries(parsed, apply_recent_limit)
}

/// Reads raw entries, treating a missing backing file as empty.
fn entries_if_exists(path: PathBuf) -> WincentResult<Vec<DestListEntry>> {
    let Some(parsed) = parse_file_if_exists(path)? else {
        return Ok(Vec::new());
    };
    Ok(parsed.cfb_entries().to_vec())
}

/// Applies Quick Access UI rules and the optional Recent result-window limit.
pub(super) fn ui_entries(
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
    fn missing_backing_file_has_no_ui_entries() -> WincentResult<()> {
        static TEST_ID: std::sync::atomic::AtomicU64 = std::sync::atomic::AtomicU64::new(0);
        let path = std::env::temp_dir().join(format!(
            "wincent-missing-ui-{}-{}.automaticDestinations-ms",
            std::process::id(),
            TEST_ID.fetch_add(1, std::sync::atomic::Ordering::Relaxed)
        ));
        assert!(ui_entries_if_exists(path, true)?.is_empty());
        Ok(())
    }

    #[test]
    fn missing_backing_file_has_no_raw_entries() -> WincentResult<()> {
        static TEST_ID: std::sync::atomic::AtomicU64 = std::sync::atomic::AtomicU64::new(0);
        let path = std::env::temp_dir().join(format!(
            "wincent-missing-raw-{}-{}.automaticDestinations-ms",
            std::process::id(),
            TEST_ID.fetch_add(1, std::sync::atomic::Ordering::Relaxed)
        ));
        assert!(entries_if_exists(path)?.is_empty());
        Ok(())
    }

    #[test]
    fn rejects_zero_timeout() {
        assert!(matches!(
            DestListManager::with_timeout(Duration::ZERO),
            Err(WincentError::InvalidArgument(_))
        ));
    }
}
