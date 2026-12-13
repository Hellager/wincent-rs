//! Staged, single-backing-file DestList edits.

use std::collections::{BTreeMap, HashSet};
use std::fs;
use std::path::{Path, PathBuf};
use std::time::Duration;

use crate::error::WincentError;
use crate::platform::path::{
    PathComparisonCache, normalize_path_for_ui_dedupe, normalize_path_lightweight,
    path_to_shell_string,
};
use crate::recent_links::{delete_recent_links_by_kind, delete_recent_links_for_targets};
use crate::{QuickAccess, WincentResult};

use super::add::AddMode;
use super::parser::{
    AutomaticDestinations, DEFAULT_RECENT_FILES_RESULT_LIMIT, DestListEntry, DestListKind,
    parse_bytes_with_kind,
};
use super::{DestListItemUpdate, DestListManager};

/// Result returned after an edit session is committed.
#[derive(Debug, Clone, PartialEq)]
pub struct DestListCommitResult {
    qa_type: QuickAccess,
    items: Vec<DestListEntry>,
    ui_items: Vec<DestListEntry>,
}

impl DestListCommitResult {
    /// Category written by the session.
    #[must_use]
    pub const fn qa_type(&self) -> QuickAccess {
        self.qa_type
    }

    /// Complete raw DestList entries after the commit.
    #[must_use]
    pub fn items(&self) -> &[DestListEntry] {
        &self.items
    }

    /// Entries predicted to be shown by the Quick Access UI after the commit.
    #[must_use]
    pub fn ui_items(&self) -> &[DestListEntry] {
        &self.ui_items
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum LinkCleanup {
    None,
    Exact,
    ByKind,
}

/// In-memory multi-step editor for one Quick Access backing file.
///
/// Operations update only staged bytes. [`Self::commit`] rechecks the original
/// file snapshot, validates the final v4/v6 or uninitialized state, replaces the backing
/// file, and then applies the matching Recent-directory shortcut changes.
/// Path-accepting methods reject empty or non-Unicode paths with
/// [`WincentError::InvalidPath`].
pub struct DestListEditSession {
    path: PathBuf,
    kind: DestListKind,
    qa_type: QuickAccess,
    timeout: Duration,
    snapshot: super::transaction::BackingFileSnapshot,
    staged: Vec<u8>,
    dirty: bool,
    link_cleanup: LinkCleanup,
    linkless_adds: HashSet<String>,
}

impl std::fmt::Debug for DestListEditSession {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        formatter
            .debug_struct("DestListEditSession")
            .field("path", &self.path)
            .field("kind", &self.kind)
            .field("qa_type", &self.qa_type)
            .field("timeout", &self.timeout)
            .field("dirty", &self.dirty)
            .finish_non_exhaustive()
    }
}

impl DestListEditSession {
    pub(super) fn open(manager: &DestListManager, qa_type: QuickAccess) -> WincentResult<Self> {
        let (path, kind) = manager.target(qa_type)?;
        Self::open_at(manager, path, kind, qa_type)
    }

    fn open_at(
        manager: &DestListManager,
        path: PathBuf,
        kind: DestListKind,
        qa_type: QuickAccess,
    ) -> WincentResult<Self> {
        let guard = super::transaction::DirectWriteGuard::acquire(&path)?;
        let snapshot = guard.read_snapshot(&path)?;
        let staged = snapshot.bytes().to_vec();
        let parsed = parse_bytes_with_kind(staged.clone(), kind)?;
        super::validation::validate_editor_input(&parsed, kind)?;
        drop(guard);

        Ok(Self {
            path,
            kind,
            qa_type,
            timeout: manager.timeout(),
            snapshot,
            staged,
            dirty: false,
            link_cleanup: LinkCleanup::None,
            linkless_adds: HashSet::new(),
        })
    }

    /// Category edited by this session.
    #[must_use]
    pub const fn qa_type(&self) -> QuickAccess {
        self.qa_type
    }

    /// Returns every staged raw entry without modifying the live file.
    pub fn items(&self) -> WincentResult<Vec<DestListEntry>> {
        Ok(self.parsed()?.cfb_entries().to_vec())
    }

    /// Returns the staged entries predicted to appear in the Quick Access UI.
    pub fn ui_items(&self) -> WincentResult<Vec<DestListEntry>> {
        ui_items(self.parsed()?, self.kind)
    }

    /// Adds a Recent file to the staged document.
    pub fn add_recent_file<P: AsRef<Path>>(&mut self, path: P) -> WincentResult<DestListEntry> {
        self.add_entry(path, AddMode::RecentFile)
    }

    /// Adds a visible unpinned Frequent folder to the staged document.
    pub fn add_frequent_folder<P: AsRef<Path>>(&mut self, path: P) -> WincentResult<DestListEntry> {
        self.add_entry(path, AddMode::FrequentFolder)
    }

    /// Adds a pinned Frequent folder to the staged document.
    pub fn add_pinned_frequent_folder<P: AsRef<Path>>(
        &mut self,
        path: P,
    ) -> WincentResult<DestListEntry> {
        if self.kind != DestListKind::FrequentFolders {
            return Err(WincentError::InvalidArgument(
                "pinned folder requires a Frequent Folders edit".to_string(),
            ));
        }
        let path = path_to_shell_string(path.as_ref())?;
        let entries = self.items()?;
        let mut path_comparisons = PathComparisonCache::default();
        if let Some(existing) = entries
            .iter()
            .find(|entry| path_comparisons.paths_equal(entry.path(), &path))
        {
            if existing.is_pinned() {
                return Err(WincentError::already_exists(path, self.qa_type));
            }
            let order = i32::try_from(entries.iter().filter(|entry| entry.is_pinned()).count())
                .map_err(|_| WincentError::DestListParse("pin order overflow".to_string()))?;
            return self.update_item(
                &path,
                DestListItemUpdate::new()
                    .with_pin_status(order)
                    .with_rank(-1),
            );
        }
        self.add_entry(&path, AddMode::PinnedFrequentFolder)
    }

    fn add_entry<P: AsRef<Path>>(
        &mut self,
        path: P,
        mode: AddMode,
    ) -> WincentResult<DestListEntry> {
        if self.kind != mode.kind() {
            return Err(WincentError::InvalidArgument(
                "add mode does not match the edit session category".to_string(),
            ));
        }
        let path = path_to_shell_string(path.as_ref())?;
        let rewritten = super::add::rewrite_add_bytes(
            self.staged.clone(),
            self.kind,
            self.qa_type,
            &path,
            self.timeout,
            mode,
        )?;
        self.dirty |= rewritten != self.staged;
        self.staged = rewritten;
        let key = normalize_path_lightweight(&path);
        if mode == AddMode::PinnedFrequentFolder {
            self.linkless_adds.insert(key);
        } else {
            self.linkless_adds.remove(&key);
        }
        self.unique_entry(&path)
    }

    pub(super) fn record_folder_usage<P: AsRef<Path>>(&mut self, path: P) -> WincentResult<()> {
        if self.kind != DestListKind::FrequentFolders {
            return Err(WincentError::InvalidArgument(
                "folder usage requires a Frequent Folders edit".to_string(),
            ));
        }
        let path = path_to_shell_string(path.as_ref())?;
        let mut path_comparisons = PathComparisonCache::default();
        let existed = self
            .items()?
            .iter()
            .any(|entry| path_comparisons.paths_equal(entry.path(), &path));
        let rewritten =
            super::add::rewrite_folder_usage_bytes(self.staged.clone(), &path, self.timeout)?;
        self.dirty |= rewritten != self.staged;
        self.staged = rewritten;
        if !existed {
            self.linkless_adds.insert(normalize_path_lightweight(&path));
        }
        Ok(())
    }

    /// Physically removes the matching staged entry and numeric stream.
    pub fn remove_entry<P: AsRef<Path>>(&mut self, path: P) -> WincentResult<DestListEntry> {
        let path = path_to_shell_string(path.as_ref())?;
        let removed = self.unique_entry(&path)?;
        let rewritten =
            super::remove::rewrite_cfb_bytes(self.staged.clone(), self.kind, self.qa_type, &path)?;
        self.dirty |= rewritten != self.staged;
        self.staged = rewritten;
        Ok(removed)
    }

    /// Updates the supported raw fields of one staged entry.
    pub fn update_item<P: AsRef<Path>>(
        &mut self,
        path: P,
        update: DestListItemUpdate,
    ) -> WincentResult<DestListEntry> {
        if update.is_empty() {
            return Err(WincentError::InvalidArgument(
                "direct DestList update must request at least one change".to_string(),
            ));
        }
        let path = path_to_shell_string(path.as_ref())?;
        let rewritten = super::update::rewrite_cfb_bytes(
            self.staged.clone(),
            self.kind,
            self.qa_type,
            &path,
            update,
        )?;
        self.dirty |= rewritten != self.staged;
        self.staged = rewritten;
        self.unique_entry(&path)
    }

    /// Updates one staged entry selected by its exact DestList entry id.
    pub fn update_entry(
        &mut self,
        entry_id: u64,
        update: DestListItemUpdate,
    ) -> WincentResult<DestListEntry> {
        if update.is_empty() {
            return Err(WincentError::InvalidArgument(
                "direct DestList update must request at least one change".to_string(),
            ));
        }
        let rewritten = super::update::rewrite_cfb_entry_id_bytes(
            self.staged.clone(),
            self.kind,
            entry_id,
            update,
        )?;
        self.dirty |= rewritten != self.staged;
        self.staged = rewritten;
        self.entry_by_id(entry_id)
    }

    /// Rebuilds an empty CFB and removes shortcuts matching the original entries.
    pub fn empty_items(&mut self) -> WincentResult<Vec<DestListEntry>> {
        self.clear_items(LinkCleanup::Exact)
    }

    /// Rebuilds an empty CFB and broadly deletes Recent shortcuts of this type.
    ///
    /// This includes shortcuts unrelated to this DestList, such as orphan and
    /// user-created links. Classification relies on the Shell Link header;
    /// unreadable or unrecognized links are skipped.
    pub fn empty_items_with_broad_link_cleanup(&mut self) -> WincentResult<Vec<DestListEntry>> {
        self.clear_items(LinkCleanup::ByKind)
    }

    fn clear_items(&mut self, cleanup: LinkCleanup) -> WincentResult<Vec<DestListEntry>> {
        let removed = self.items()?;
        let rewritten = super::empty::rewrite_empty(self.staged.clone(), self.kind)?;
        self.dirty |= rewritten != self.staged;
        self.staged = rewritten;
        if cleanup == LinkCleanup::ByKind || self.link_cleanup == LinkCleanup::None {
            self.link_cleanup = cleanup;
        }
        Ok(removed)
    }

    /// Runs the same table-level acceptance check used immediately before commit.
    pub fn validate(&self) -> WincentResult<()> {
        let parsed = self.parsed()?;
        super::validation::validate_editor_input(&parsed, self.kind)
    }

    /// Applies the staged backing-file bytes, then applies Recent-link effects.
    ///
    /// The backing-file replacement is atomic, but link deletion and creation
    /// are separate post-commit steps. If one of those steps fails, the backing
    /// file stays committed and the failure is reported as
    /// [`WincentError::DestListPostCommit`].
    pub fn commit(self) -> WincentResult<DestListCommitResult> {
        self.validate()?;
        if !self.dirty && self.link_cleanup == LinkCleanup::None {
            return self.result();
        }
        let result = self.result()?;

        let original_paths = entry_paths(parse_bytes_with_kind(
            self.snapshot.bytes().to_vec(),
            self.kind,
        )?);
        let final_paths = entry_paths(self.parsed()?);
        let deletes = removed_link_targets(&original_paths, &final_paths);
        let creates = new_link_targets(
            &original_paths,
            &final_paths,
            self.link_cleanup == LinkCleanup::ByKind,
        );

        if self.dirty {
            let guard = super::transaction::DirectWriteGuard::acquire(&self.path)?;
            super::remove::replace_file_atomically(
                &self.path,
                &self.staged,
                &guard,
                &self.snapshot,
            )?;
            drop(guard);
        }

        let live = fs::read(&self.path).map_err(|error| WincentError::DestListPostCommit {
            step: "read_live_destlist",
            source: Box::new(WincentError::Io(error)),
        })?;
        if live != self.staged {
            return Err(WincentError::DestListPostCommit {
                step: "compare_live_destlist",
                source: Box::new(WincentError::DestListParse(
                    "live DestList bytes differ from the committed image".to_string(),
                )),
            });
        }
        let parsed = parse_bytes_with_kind(live, self.kind).map_err(|source| {
            WincentError::DestListPostCommit {
                step: "parse_live_destlist",
                source: Box::new(source),
            }
        })?;
        super::validation::validate_editor_input(&parsed, self.kind).map_err(|source| {
            WincentError::DestListPostCommit {
                step: "validate_live_destlist",
                source: Box::new(source),
            }
        })?;

        if self.link_cleanup == LinkCleanup::ByKind {
            delete_recent_links_by_kind(self.kind).map_err(|source| {
                WincentError::DestListPostCommit {
                    step: "delete_recent_links_by_kind",
                    source: Box::new(source),
                }
            })?;
        } else if !deletes.is_empty() {
            delete_recent_links_for_targets(&deletes).map_err(|source| {
                WincentError::DestListPostCommit {
                    step: "delete_recent_links",
                    source: Box::new(source),
                }
            })?;
        }
        for path in creates {
            if self
                .linkless_adds
                .contains(&normalize_path_lightweight(&path))
            {
                continue;
            }
            super::add::create_recent_links(&path, self.kind, self.timeout).map_err(|source| {
                WincentError::DestListPostCommit {
                    step: "create_recent_links",
                    source: Box::new(source),
                }
            })?;
        }
        super::add::notify_shell_change();

        Ok(result)
    }

    /// Drops the staged changes without touching the live file.
    pub fn discard(self) {}

    fn parsed(&self) -> WincentResult<AutomaticDestinations> {
        parse_bytes_with_kind(self.staged.clone(), self.kind)
    }

    fn unique_entry(&self, path: &str) -> WincentResult<DestListEntry> {
        let mut path_comparisons = PathComparisonCache::default();
        let mut matches = self.items()?.into_iter().filter(|entry| {
            path_comparisons.paths_equal(entry.path(), path)
                || path_comparisons.paths_equal(entry.raw_path(), path)
        });
        let entry = matches
            .next()
            .ok_or_else(|| WincentError::not_in_quick_access(path, self.qa_type))?;
        if matches.next().is_some() {
            return Err(WincentError::DestListParse(format!(
                "multiple raw DestList entries match {path}"
            )));
        }
        Ok(entry)
    }

    fn entry_by_id(&self, entry_id: u64) -> WincentResult<DestListEntry> {
        self.items()?
            .into_iter()
            .find(|entry| entry.entry_id() == entry_id)
            .ok_or_else(|| {
                WincentError::DestListParse(format!("DestList entry id {entry_id} was not found"))
            })
    }

    fn result(&self) -> WincentResult<DestListCommitResult> {
        result_from_parsed(self.qa_type, self.kind, self.parsed()?)
    }
}

fn entry_paths(parsed: AutomaticDestinations) -> BTreeMap<String, String> {
    let mut paths = BTreeMap::new();
    for entry in parsed.cfb_entries() {
        paths
            .entry(normalize_path_lightweight(entry.path()))
            .or_insert_with(|| entry.path().to_string());
    }
    paths
}

fn new_link_targets(
    original: &BTreeMap<String, String>,
    final_paths: &BTreeMap<String, String>,
    links_cleared: bool,
) -> Vec<String> {
    final_paths
        .iter()
        .filter(|(key, _)| links_cleared || !original.contains_key(*key))
        .map(|(_, path)| path.clone())
        .collect()
}

fn removed_link_targets(
    original: &BTreeMap<String, String>,
    final_paths: &BTreeMap<String, String>,
) -> Vec<String> {
    original
        .iter()
        .filter(|(key, _)| !final_paths.contains_key(*key))
        .map(|(_, path)| path.clone())
        .collect()
}

fn result_from_parsed(
    qa_type: QuickAccess,
    kind: DestListKind,
    parsed: AutomaticDestinations,
) -> WincentResult<DestListCommitResult> {
    let items = parsed.cfb_entries().to_vec();
    let ui_items = ui_items(parsed, kind)?;
    Ok(DestListCommitResult {
        qa_type,
        items,
        ui_items,
    })
}

fn ui_items(
    parsed: AutomaticDestinations,
    kind: DestListKind,
) -> WincentResult<Vec<DestListEntry>> {
    let show_hidden_items = crate::visible::explorer_shows_hidden_items()?;
    let show_super_hidden_items = crate::visible::explorer_shows_super_hidden_items()?;
    let mut entries = parsed.ui_entries(show_hidden_items, show_super_hidden_items);
    if kind == DestListKind::RecentFiles {
        entries.truncate(DEFAULT_RECENT_FILES_RESULT_LIMIT);
    }
    deduplicate_paths(&mut entries);
    Ok(entries)
}

fn deduplicate_paths(entries: &mut Vec<DestListEntry>) {
    let mut seen = HashSet::with_capacity(entries.len());
    entries.retain(|entry| seen.insert(normalize_path_for_ui_dedupe(entry.path())));
}

#[cfg(test)]
mod tests {
    use std::io::{Cursor, Write};

    use super::*;

    #[test]
    fn remove_missing_entry_with_non_ascii_case_variant() -> WincentResult<()> {
        let directory = tempfile::tempdir()?;
        let backing = directory.path().join("recent.automaticDestinations-ms");
        let stored = "Z:\\WincentMissing\\CAF\u{00c9}.txt";
        fs::write(&backing, build_test_cfb_with_paths(&[stored]))?;

        let manager = DestListManager::new();
        let mut edit = DestListEditSession::open_at(
            &manager,
            backing,
            DestListKind::RecentFiles,
            QuickAccess::RecentFiles,
        )?;
        let removed = edit.remove_entry("z:/wincentmissing/caf\u{00e9}.txt")?;

        assert_eq!(removed.path(), stored);
        assert!(edit.items()?.is_empty());
        Ok(())
    }

    #[test]
    fn add_recent_file_detects_canonical_duplicate_alias() -> WincentResult<()> {
        let directory = tempfile::tempdir()?;
        let nested = directory.path().join("nested");
        fs::create_dir(&nested)?;
        let file = directory.path().join("report.txt");
        fs::write(&file, b"report")?;
        let entry_path = file.to_string_lossy().into_owned();
        let backing = directory.path().join("recent.automaticDestinations-ms");
        fs::write(&backing, build_test_cfb_with_paths(&[&entry_path]))?;

        let manager = DestListManager::new();
        let mut edit = DestListEditSession::open_at(
            &manager,
            backing,
            DestListKind::RecentFiles,
            QuickAccess::RecentFiles,
        )?;
        let alias = nested.join("..").join("report.txt");

        assert!(matches!(
            edit.add_recent_file(alias),
            Err(WincentError::AlreadyExists { .. })
        ));
        Ok(())
    }

    #[test]
    fn update_item_accepts_canonical_duplicate_alias() -> WincentResult<()> {
        let directory = tempfile::tempdir()?;
        let nested = directory.path().join("nested");
        fs::create_dir(&nested)?;
        let file = directory.path().join("report.txt");
        fs::write(&file, b"report")?;
        let entry_path = file.to_string_lossy().into_owned();
        let backing = directory.path().join("recent.automaticDestinations-ms");
        fs::write(&backing, build_test_cfb_with_paths(&[&entry_path]))?;

        let manager = DestListManager::new();
        let mut edit = DestListEditSession::open_at(
            &manager,
            backing,
            DestListKind::RecentFiles,
            QuickAccess::RecentFiles,
        )?;
        let alias = nested.join("..").join("report.txt");
        let updated = edit.update_item(alias, DestListItemUpdate::new().with_score(9.0))?;

        assert_eq!(updated.score(), 9.0);
        Ok(())
    }

    #[test]
    fn remove_entry_accepts_canonical_duplicate_alias() -> WincentResult<()> {
        let directory = tempfile::tempdir()?;
        let nested = directory.path().join("nested");
        fs::create_dir(&nested)?;
        let file = directory.path().join("report.txt");
        fs::write(&file, b"report")?;
        let entry_path = file.to_string_lossy().into_owned();
        let backing = directory.path().join("recent.automaticDestinations-ms");
        fs::write(&backing, build_test_cfb_with_paths(&[&entry_path]))?;

        let manager = DestListManager::new();
        let mut edit = DestListEditSession::open_at(
            &manager,
            backing,
            DestListKind::RecentFiles,
            QuickAccess::RecentFiles,
        )?;
        let alias = nested.join("..").join("report.txt");
        let removed = edit.remove_entry(alias)?;

        assert_eq!(removed.path(), entry_path.as_str());
        assert!(edit.items()?.is_empty());
        Ok(())
    }

    #[test]
    fn staged_operations_preview_without_touching_backing_file() -> WincentResult<()> {
        let directory = tempfile::tempdir().map_err(WincentError::Io)?;
        let path = directory.path().join("recent.automaticDestinations-ms");
        let original = build_test_cfb();
        fs::write(&path, &original).map_err(WincentError::Io)?;
        let manager = DestListManager::new();
        let mut edit = DestListEditSession::open_at(
            &manager,
            path.clone(),
            DestListKind::RecentFiles,
            QuickAccess::RecentFiles,
        )?;

        edit.update_item(
            "C:\\Work\\a.txt",
            DestListItemUpdate::new()
                .with_score(9.0)
                .with_reserved_78(7),
        )?;
        edit.remove_entry("C:\\Work\\b.txt")?;
        let staged = edit.items()?;

        assert_eq!(staged.len(), 1);
        assert_eq!(staged[0].score(), 9.0);
        assert_eq!(staged[0].hide(), Some(7));
        assert_eq!(fs::read(path).map_err(WincentError::Io)?, original);
        edit.discard();
        Ok(())
    }

    #[test]
    fn commit_rejects_backing_file_changed_after_session_open() -> WincentResult<()> {
        let directory = tempfile::tempdir().map_err(WincentError::Io)?;
        let path = directory.path().join("recent.automaticDestinations-ms");
        fs::write(&path, build_test_cfb()).map_err(WincentError::Io)?;
        let manager = DestListManager::new();
        let mut edit = DestListEditSession::open_at(
            &manager,
            path.clone(),
            DestListKind::RecentFiles,
            QuickAccess::RecentFiles,
        )?;
        edit.update_item(
            "C:\\Work\\a.txt",
            DestListItemUpdate::new().with_access_count(10),
        )?;

        fs::write(&path, b"external replacement").map_err(WincentError::Io)?;
        assert!(matches!(
            edit.commit(),
            Err(WincentError::DestListConcurrentModification(changed)) if changed == path
        ));
        Ok(())
    }

    #[test]
    fn clear_then_add_recreates_even_preexisting_link_targets() {
        let original = BTreeMap::from([("a".to_string(), "C:\\Work\\a.txt".to_string())]);
        let final_paths = BTreeMap::from([
            ("a".to_string(), "C:\\Work\\a.txt".to_string()),
            ("b".to_string(), "C:\\Work\\b.txt".to_string()),
        ]);
        assert_eq!(
            new_link_targets(&original, &final_paths, false),
            ["C:\\Work\\b.txt"]
        );
        assert_eq!(
            new_link_targets(&original, &final_paths, true),
            ["C:\\Work\\a.txt", "C:\\Work\\b.txt"]
        );
        assert!(removed_link_targets(&original, &final_paths).is_empty());
    }

    #[test]
    fn precise_clear_then_readd_keeps_existing_shortcut_untouched() -> WincentResult<()> {
        let directory = tempfile::tempdir()?;
        let path = directory.path().join("recent.automaticDestinations-ms");
        fs::write(&path, build_test_cfb())?;
        let manager = DestListManager::new();
        let mut edit = DestListEditSession::open_at(
            &manager,
            path,
            DestListKind::RecentFiles,
            QuickAccess::RecentFiles,
        )?;
        edit.empty_items()?;
        assert_eq!(edit.link_cleanup, LinkCleanup::Exact);
        let original = entry_paths(parse_bytes_with_kind(
            edit.snapshot.bytes().to_vec(),
            edit.kind,
        )?);
        let final_paths = BTreeMap::from([(
            normalize_path_lightweight("C:\\Work\\a.txt"),
            "C:\\Work\\a.txt".to_string(),
        )]);
        assert_eq!(
            removed_link_targets(&original, &final_paths),
            ["C:\\Work\\b.txt"]
        );
        assert!(new_link_targets(&original, &final_paths, false).is_empty());
        Ok(())
    }

    #[test]
    fn clear_modes_keep_the_stronger_cleanup_request() -> WincentResult<()> {
        let directory = tempfile::tempdir()?;
        let path = directory.path().join("recent.automaticDestinations-ms");
        fs::write(&path, build_test_cfb())?;
        let manager = DestListManager::new();
        let mut edit = DestListEditSession::open_at(
            &manager,
            path,
            DestListKind::RecentFiles,
            QuickAccess::RecentFiles,
        )?;
        assert_eq!(edit.empty_items()?.len(), 2);
        assert_eq!(edit.link_cleanup, LinkCleanup::Exact);
        assert!(edit.empty_items_with_broad_link_cleanup()?.is_empty());
        assert_eq!(edit.link_cleanup, LinkCleanup::ByKind);
        assert!(edit.empty_items()?.is_empty());
        assert_eq!(edit.link_cleanup, LinkCleanup::ByKind);
        edit.discard();
        Ok(())
    }

    fn build_test_cfb() -> Vec<u8> {
        build_test_cfb_with_paths(&["C:\\Work\\a.txt", "C:\\Work\\b.txt"])
    }

    fn build_test_cfb_with_paths(paths: &[&str]) -> Vec<u8> {
        let entries: Vec<_> = paths
            .iter()
            .enumerate()
            .map(|(index, path)| {
                test_entry(
                    index as u64 + 1,
                    path,
                    index as f32 + 1.0,
                    u32::try_from(index + 1).expect("test entry index"),
                )
            })
            .collect();
        let mut dest = vec![0_u8; 0x20];
        write_u32(&mut dest, 0, 4);
        write_u32(&mut dest, 4, entries.len() as u32);
        write_u32(&mut dest, 0x0c, ((entries.len() as f32) + 1.0).to_bits());
        write_u64(&mut dest, 0x10, entries.len() as u64);
        for entry in entries {
            dest.extend_from_slice(&entry);
        }

        let mut compound =
            ::cfb::CompoundFile::create_with_version(::cfb::Version::V3, Cursor::new(Vec::new()))
                .expect("test CFB should create");
        compound
            .create_stream("/DestList")
            .expect("DestList should create")
            .write_all(&dest)
            .expect("DestList should write");
        for index in 1..=paths.len() {
            compound
                .create_stream(format!("/{index}"))
                .expect("numeric stream should create")
                .write_all(b"payload")
                .expect("numeric stream should write");
        }
        compound.flush().expect("test CFB should flush");
        compound.into_inner().into_inner()
    }

    fn test_entry(id: u64, path: &str, score: f32, access_count: u32) -> Vec<u8> {
        let path_bytes: Vec<_> = path.encode_utf16().flat_map(u16::to_le_bytes).collect();
        let mut entry = vec![0_u8; 0x82 + path_bytes.len() + 4];
        write_u64(&mut entry, 0x58, id);
        write_u32(&mut entry, 0x60, score.to_bits());
        write_u32(&mut entry, 0x6c, u32::MAX);
        write_u32(&mut entry, 0x70, u32::MAX);
        write_u32(&mut entry, 0x74, access_count);
        entry[0x80..0x82].copy_from_slice(&(path.encode_utf16().count() as u16).to_le_bytes());
        entry[0x82..0x82 + path_bytes.len()].copy_from_slice(&path_bytes);
        let checksum = checksum(&entry);
        write_u64(&mut entry, 0, checksum);
        entry
    }

    fn checksum(entry: &[u8]) -> u64 {
        const POLYNOMIAL: u64 = 0x92c6_4265_d321_39a4;
        let mut crc = u64::MAX;
        for (index, byte) in entry[..0x70].iter().copied().enumerate() {
            crc ^= u64::from(if index < 8 { 0 } else { byte });
            for _ in 0..8 {
                crc = if crc & 1 == 0 {
                    crc >> 1
                } else {
                    (crc >> 1) ^ POLYNOMIAL
                };
            }
        }
        crc
    }

    fn write_u32(data: &mut [u8], offset: usize, value: u32) {
        data[offset..offset + 4].copy_from_slice(&value.to_le_bytes());
    }

    fn write_u64(data: &mut [u8], offset: usize, value: u64) {
        data[offset..offset + 8].copy_from_slice(&value.to_le_bytes());
    }
}
