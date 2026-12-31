//! Destructive, VM-only internal tests for the manager APIs.
//!
//! Run through run_quick_access_manager_vm.ps1, never cargo test -- --ignored
//! on a workstation. The guest harness owns backup, restoration and JSON reports.

#![cfg(windows)]

#[path = "../clear/clear_stress.rs"]
mod clear_stress;
mod metadata;
mod shell;
mod usage_boundaries;

use std::collections::{HashMap, HashSet};
use std::env;
use std::fs::{self, File, OpenOptions};
use std::io::{Cursor, Write};
use std::os::windows::fs::OpenOptionsExt;
use std::path::{Path, PathBuf};
use std::process::{Command, Stdio};
use std::time::{Duration, Instant, SystemTime, UNIX_EPOCH};

use crate::destlist::{
    DEFAULT_RECENT_FILES_RESULT_LIMIT, DestListEntry, DestListItemUpdate, DestListKind,
    DestListManager, DestListPosition, create_recent_links,
};
use crate::recent_links::{find_windows_recent_links_for_target, resolve_lnk_target};
use wincent::prelude::*;
use windows::Win32::Storage::FileSystem::{FILE_SHARE_DELETE, FILE_SHARE_READ, FILE_SHARE_WRITE};

type TestResult<T = ()> = Result<T, Box<dyn std::error::Error>>;

const WAIT: Duration = Duration::from_secs(30);
const CATEGORIES: [QuickAccess; 3] = [
    QuickAccess::RecentFiles,
    QuickAccess::FrequentFolders,
    QuickAccess::All,
];

fn category_items(
    manager: &QuickAccessManager,
    category: QuickAccess,
) -> WincentResult<Vec<QuickAccessItem>> {
    match category {
        QuickAccess::RecentFiles => manager.recent_files(),
        QuickAccess::FrequentFolders => manager.frequent_folders(),
        QuickAccess::All => {
            let mut items = manager.recent_files()?;
            items.extend(manager.frequent_folders()?);
            Ok(items)
        }
    }
}

// The VM oracle retains its old check shape while obtaining every value from
// the new category-specific public queries.
trait QueryChecks {
    fn item_paths(&self, category: QuickAccess) -> WincentResult<Vec<PathBuf>>;
    fn contains_path(&self, path: impl AsRef<Path>, category: QuickAccess) -> WincentResult<bool>;
    fn find_items_containing(
        &self,
        keyword: &str,
        category: QuickAccess,
    ) -> WincentResult<Vec<PathBuf>>;
    fn contains_keyword(&self, keyword: &str, category: QuickAccess) -> WincentResult<bool>;
    fn item_status(&self, path: impl AsRef<Path>) -> WincentResult<QuickAccessStatus>;
}

#[derive(Debug, Default, PartialEq, Eq)]
struct QuickAccessStatus {
    recent: Option<usize>,
    frequent: Option<FrequentFolderSlot>,
}

#[derive(Debug, PartialEq, Eq)]
struct FrequentFolderSlot {
    position: usize,
    pinned: bool,
}

impl QuickAccessStatus {
    fn recent_file(&self) -> Option<usize> {
        self.recent
    }

    fn frequent_folder(&self) -> Option<&FrequentFolderSlot> {
        self.frequent.as_ref()
    }

    fn lists(&self) -> Option<QuickAccess> {
        match (self.recent.is_some(), self.frequent.is_some()) {
            (true, true) => Some(QuickAccess::All),
            (true, false) => Some(QuickAccess::RecentFiles),
            (false, true) => Some(QuickAccess::FrequentFolders),
            (false, false) => None,
        }
    }
}

impl FrequentFolderSlot {
    fn position(&self) -> usize {
        self.position
    }

    fn is_pinned(&self) -> bool {
        self.pinned
    }
}

impl QueryChecks for QuickAccessManager {
    fn item_paths(&self, category: QuickAccess) -> WincentResult<Vec<PathBuf>> {
        Ok(category_items(self, category)?
            .into_iter()
            .map(|item| item.path().to_path_buf())
            .collect())
    }

    fn contains_path(&self, path: impl AsRef<Path>, category: QuickAccess) -> WincentResult<bool> {
        let path = crate::platform::path::path_to_shell_string(path.as_ref())?;
        let mut comparisons = crate::platform::path::PathComparisonCache::default();
        Ok(category_items(self, category)?
            .iter()
            .any(|item| comparisons.paths_equal(&item.path().to_string_lossy(), &path)))
    }

    fn find_items_containing(
        &self,
        keyword: &str,
        category: QuickAccess,
    ) -> WincentResult<Vec<PathBuf>> {
        let keyword = keyword.to_lowercase();
        Ok(self
            .item_paths(category)?
            .into_iter()
            .filter(|path| path.to_string_lossy().to_lowercase().contains(&keyword))
            .collect())
    }

    fn contains_keyword(&self, keyword: &str, category: QuickAccess) -> WincentResult<bool> {
        Ok(!self.find_items_containing(keyword, category)?.is_empty())
    }

    fn item_status(&self, path: impl AsRef<Path>) -> WincentResult<QuickAccessStatus> {
        let path = crate::platform::path::path_to_shell_string(path.as_ref())?;
        let mut comparisons = crate::platform::path::PathComparisonCache::default();
        let recent = self
            .recent_files()?
            .iter()
            .find(|item| comparisons.paths_equal(&item.path().to_string_lossy(), &path))
            .map(QuickAccessItem::index);
        let frequent = self
            .frequent_folders()?
            .iter()
            .find(|item| comparisons.paths_equal(&item.path().to_string_lossy(), &path))
            .map(|item| FrequentFolderSlot {
                position: item.index(),
                pinned: item.is_pinned(),
            });
        Ok(QuickAccessStatus { recent, frequent })
    }
}

struct Checks {
    output: File,
    failures: usize,
    count: usize,
}

impl Checks {
    fn new(root: &Path) -> TestResult<Self> {
        let mut output = File::create(root.join("checks.tsv"))?;
        writeln!(output, "id\tok\tdetail")?;
        Ok(Self {
            output,
            failures: 0,
            count: 0,
        })
    }

    fn check(&mut self, id: &str, ok: bool, detail: impl std::fmt::Debug) -> TestResult {
        let detail = format!("{detail:?}").replace(['\t', '\r', '\n'], " ");
        writeln!(
            self.output,
            "{id}\t{ok}\t\"{}\"",
            detail.replace('"', "\"\"")
        )?;
        self.output.flush()?;
        self.count += 1;
        self.failures += usize::from(!ok);
        println!("{} {id}: {detail}", if ok { "PASS" } else { "FAIL" });
        Ok(())
    }

    fn require(&mut self, id: &str, ok: bool, detail: impl std::fmt::Debug) -> TestResult {
        self.check(id, ok, detail)?;
        if !ok {
            return Err(format!("prerequisite failed: {id}; dependent phases not run").into());
        }
        Ok(())
    }
}

fn guarded_root() -> TestResult<PathBuf> {
    let run_id = env::var("WINCENT_QAM_RUN_ID")?;
    let guest = env::var("WINCENT_QAM_GUEST")?;
    if run_id.is_empty()
        || env::var("WINCENT_QAM_VM_ACK")? != run_id
        || env::var("COMPUTERNAME")? != guest
    {
        return Err("refusing to run without the guest harness acknowledgement".into());
    }
    let root = PathBuf::from(env::var("WINCENT_QAM_ROOT")?);
    let expected = Path::new(r"C:\WincentTrack").join(format!("qam-{run_id}"));
    if root != expected || !root.join("backup-ready.txt").is_file() {
        return Err("VM run directory or backup-ready marker is invalid".into());
    }
    Ok(root)
}

#[test]
#[ignore = "destructive large Quick Access fixture; guest VM harness only"]
fn clear_stress_vm() -> TestResult {
    let root = guarded_root()?;
    let mut checks = Checks::new(&root)?;
    clear_stress::run(&root, &mut checks)?;
    checks.check("suite.completed", true, "large clear comparison complete")?;
    Ok(())
}

#[test]
#[ignore = "VM-only direct-add and Explorer UI validation"]
fn add_entries_vm() -> TestResult {
    let root = guarded_root()?;
    let mut checks = Checks::new(&root)?;
    let targets = root.join("targets");
    fs::create_dir_all(&targets)?;
    let direct = DestListManager::with_timeout(Duration::from_secs(60))?;
    let native = QuickAccessManager::builder()
        .timeout(Duration::from_secs(60))
        .build();
    let native_parent = targets.join("native-parent");
    let direct_parent = targets.join("direct-parent");
    fs::create_dir(&native_parent)?;
    fs::create_dir(&direct_parent)?;
    let native_file = native_parent.join("native-reference.txt");
    let recent_file = direct_parent.join("01 DIRECT RECENT.txt");
    fs::write(&native_file, b"native reference")?;
    fs::write(&recent_file, b"direct recent")?;

    // Verify the observed rank -1 legacy/default Frequent behavior against the
    // live 1809 Shell oracle: unranked unpinned system folders remain visible.
    let unranked_fixture: Vec<_> = direct
        .entries(QuickAccess::FrequentFolders)?
        .into_iter()
        .filter(|entry| !entry.is_pinned() && entry.count() >= 3 && entry.score() > 0.0)
        .collect();
    checks.require(
        "rank_minus_one.fixture",
        unranked_fixture.len() >= 2,
        unranked_fixture.len(),
    )?;
    let original_unranked: Vec<_> = unranked_fixture
        .iter()
        .map(|entry| (entry.entry_id(), entry.path().to_string(), entry.rank()))
        .collect();
    for entry in &unranked_fixture {
        let updated = direct.update_item(
            entry.path(),
            QuickAccess::FrequentFolders,
            DestListItemUpdate::new().with_rank(-1),
        )?;
        checks.check(
            &format!("rank_minus_one.updated.{}", entry.entry_id()),
            updated.rank() == -1,
            updated.rank(),
        )?;
    }
    let marked_entries = direct.entries(QuickAccess::FrequentFolders)?;
    let marked_ok = unranked_fixture.iter().all(|original| {
        marked_entries
            .iter()
            .any(|entry| entry.entry_id() == original.entry_id() && entry.rank() == -1)
    });
    checks.require("rank_minus_one.rank_persisted", marked_ok, &marked_entries)?;
    native.refresh()?;
    let after_refresh_entries = direct.entries(QuickAccess::FrequentFolders)?;
    let remains_unranked = unranked_fixture.iter().all(|original| {
        after_refresh_entries
            .iter()
            .any(|entry| entry.entry_id() == original.entry_id() && entry.rank() == -1)
    });
    checks.require(
        "rank_minus_one.remains_unranked_after_refresh",
        remains_unranked,
        &after_refresh_entries,
    )?;
    let shell_unranked = shell::query(QuickAccess::FrequentFolders)?;
    let ui_unranked = direct.ui_entries(QuickAccess::FrequentFolders)?;
    let unranked_shell_visible = unranked_fixture.iter().all(|entry| {
        shell_unranked
            .iter()
            .any(|path| normalized(path) == normalized(entry.path()))
    });
    let unranked_ui_visible = unranked_fixture.iter().all(|entry| {
        ui_unranked
            .iter()
            .any(|visible| normalized(visible.path()) == normalized(entry.path()))
    });
    checks.require(
        "rank_minus_one.shell_visible",
        unranked_shell_visible,
        (&unranked_fixture, &shell_unranked),
    )?;
    checks.require(
        "rank_minus_one.ui_visible",
        unranked_ui_visible,
        (
            &unranked_fixture,
            ui_unranked
                .iter()
                .map(|entry| entry.path().to_string())
                .collect::<Vec<_>>(),
        ),
    )?;
    for (_, path, rank) in original_unranked {
        direct.update_item(
            &path,
            QuickAccess::FrequentFolders,
            DestListItemUpdate::new().with_rank(rank),
        )?;
    }

    native.add_item(&native_file)?;
    checks.require(
        "add.native_reference",
        wait_for(|| direct.contains_path(&native_file, QuickAccess::RecentFiles)).is_ok(),
        &native_file,
    )?;
    checks.require(
        "add.native_parent_usage",
        wait_for(|| direct.contains_path(&native_parent, QuickAccess::FrequentFolders)).is_ok(),
        &native_parent,
    )?;
    let native_parent_entry = direct
        .entries(QuickAccess::FrequentFolders)?
        .into_iter()
        .find(|entry| normalized(entry.path()) == normalized(&native_parent))
        .ok_or("missing native parent usage")?;

    let added = direct.add_recent_file(&recent_file)?;
    let recent = DestListManager::parse_file(DestListManager::recent_files_dest_path()?)?;
    let frequent = DestListManager::parse_file(DestListManager::frequent_folders_dest_path()?)?;
    let parent = frequent
        .cfb_entries()
        .iter()
        .find(|entry| normalized(entry.path()) == normalized(&direct_parent))
        .ok_or("missing direct parent usage")?;
    checks.require(
        "add.recent.entry_stream",
        recent
            .cfb_entries()
            .first()
            .is_some_and(|entry| entry.entry_id() == added.entry_id())
            && recent.cfb_info().stream(added.stream_name()).is_some()
            && added.checksum_valid(),
        added.stream_name(),
    )?;
    checks.require(
        "add.recent.parent_usage",
        parent.count() == native_parent_entry.count()
            && parent.score() == native_parent_entry.score()
            && !parent.is_pinned()
            && frequent.cfb_info().stream(parent.stream_name()).is_some(),
        (parent.count(), parent.score(), native_parent_entry.count()),
    )?;
    native.refresh()?;
    let recent_shell = shell::query(QuickAccess::RecentFiles)?;
    fs::write(root.join("add-recent-shell.txt"), recent_shell.join("\n"))?;
    checks.require(
        "add.recent.shell_first",
        recent_shell
            .first()
            .is_some_and(|item| normalized(item) == normalized(&recent_file)),
        recent_shell.iter().take(3).collect::<Vec<_>>(),
    )?;
    fs::write(
        root.join("add-recent.cfb"),
        fs::read(DestListManager::recent_files_dest_path()?)?,
    )?;
    fs::write(
        root.join("add-recent-parent.cfb"),
        fs::read(DestListManager::frequent_folders_dest_path()?)?,
    )?;
    ui_capture(&root, "recent")?;

    let folder = targets.join("02 DIRECT FREQUENT");
    fs::create_dir(&folder)?;
    let before_frequent_add: HashMap<u64, (bool, i32)> = frequent
        .cfb_entries()
        .iter()
        .map(|entry| (entry.entry_id(), (entry.is_pinned(), entry.rank())))
        .collect();
    let unpinned = direct.add_frequent_folder(&folder)?;
    let frequent = DestListManager::parse_file(DestListManager::frequent_folders_dest_path()?)?;
    checks.require(
        "add.frequent.entry_stream",
        !unpinned.is_pinned()
            && unpinned.count() >= 3
            && unpinned.score() > 0.0
            && frequent.cfb_info().stream(unpinned.stream_name()).is_some()
            && frequent
                .rule_entries()
                .iter()
                .any(|item| item.entry_id() == unpinned.entry_id()),
        (unpinned.rank(), unpinned.count(), unpinned.score()),
    )?;
    checks.require(
        "add.frequent.pinned_ranks_unchanged",
        frequent.cfb_entries().iter().all(|entry| {
            let Some((was_pinned, previous_rank)) = before_frequent_add.get(&entry.entry_id())
            else {
                return entry.entry_id() == unpinned.entry_id() && entry.rank() == 0;
            };
            if *was_pinned || *previous_rank < 0 {
                entry.rank() == *previous_rank
            } else {
                entry.rank() == previous_rank + 1
            }
        }),
        frequent
            .cfb_entries()
            .iter()
            .filter(|entry| entry.is_pinned() || entry.rank() < 0)
            .map(|entry| (entry.entry_id(), entry.is_pinned(), entry.rank()))
            .collect::<Vec<_>>(),
    )?;
    native.refresh()?;
    let frequent_shell = shell::query(QuickAccess::FrequentFolders)?;
    fs::write(
        root.join("add-frequent-shell.txt"),
        frequent_shell.join("\n"),
    )?;
    checks.require(
        "add.frequent.shell_visible",
        frequent_shell
            .iter()
            .any(|item| normalized(item) == normalized(&folder)),
        &frequent_shell,
    )?;
    fs::write(
        root.join("add-frequent.cfb"),
        fs::read(DestListManager::frequent_folders_dest_path()?)?,
    )?;
    ui_capture(&root, "frequent")?;

    let pinned_folder = targets.join("03 DIRECT PINNED");
    fs::create_dir(&pinned_folder)?;
    let before_pin = frequent.dest_list().pinned_entry_count();
    let pinned = direct.add_pinned_frequent_folder(&pinned_folder)?;
    let frequent = DestListManager::parse_file(DestListManager::frequent_folders_dest_path()?)?;
    checks.require(
        "add.pinned.entry_stream",
        pinned.is_pinned()
            && pinned.pin_order() == i32::try_from(before_pin).ok()
            && pinned.count() == 0
            && pinned.score() == 0.0
            && pinned.rank() == -1
            && frequent.dest_list().pinned_entry_count() == before_pin + 1
            && frequent.cfb_info().stream(pinned.stream_name()).is_some(),
        (
            pinned.pin_order(),
            pinned.count(),
            pinned.score(),
            before_pin,
        ),
    )?;
    checks.require(
        "add.pinned.no_recent_link",
        find_windows_recent_links_for_target(&pinned_folder.to_string_lossy())?.is_empty(),
        &pinned_folder,
    )?;
    native.refresh()?;
    let pinned_shell = shell::query(QuickAccess::FrequentFolders)?;
    fs::write(root.join("add-pinned-shell.txt"), pinned_shell.join("\n"))?;
    let pinned_pos = pinned_shell
        .iter()
        .position(|item| normalized(item) == normalized(&pinned_folder));
    let normal_pos = pinned_shell
        .iter()
        .position(|item| normalized(item) == normalized(&folder));
    checks.require(
        "add.pinned.shell_before_unpinned",
        pinned_pos.is_some() && normal_pos.is_some() && pinned_pos < normal_pos,
        (
            pinned_pos,
            normal_pos,
            pinned_shell.iter().take(8).collect::<Vec<_>>(),
        ),
    )?;
    fs::write(
        root.join("add-pinned.cfb"),
        fs::read(DestListManager::frequent_folders_dest_path()?)?,
    )?;
    ui_capture(&root, "pinned")?;
    let native_pinned_path = targets.join("04 NATIVE PINNED");
    fs::create_dir(&native_pinned_path)?;
    native.add_item(&native_pinned_path)?;
    let native_frequent =
        DestListManager::parse_file(DestListManager::frequent_folders_dest_path()?)?;
    fs::write(
        root.join("add-native-pinned.cfb"),
        fs::read(DestListManager::frequent_folders_dest_path()?)?,
    )?;
    let native_pinned = native_frequent
        .cfb_entries()
        .iter()
        .find(|entry| normalized(entry.path()) == normalized(&native_pinned_path))
        .ok_or("native pin did not persist")?;
    checks.require(
        "add.pinned.native_fields",
        native_pinned.is_pinned()
            && native_pinned.pin_order() == pinned.pin_order().map(|order| order + 1)
            && native_pinned.count() == pinned.count()
            && native_pinned.score() == pinned.score()
            && native_pinned.rank() == pinned.rank()
            && find_windows_recent_links_for_target(&native_pinned_path.to_string_lossy())?
                .is_empty(),
        (
            pinned.pin_order(),
            native_pinned.pin_order(),
            pinned.rank(),
            native_pinned.rank(),
        ),
    )?;
    checks.require(
        "add.pinned.native_header",
        native_frequent.dest_list().pinned_entry_count()
            == frequent.dest_list().pinned_entry_count() + 1
            && native_frequent.dest_list().header_counter_raw()
                == frequent.dest_list().header_counter_raw()
            && native_frequent.dest_list().add_delete_action_count()
                == frequent.dest_list().add_delete_action_count() + 1,
        (
            frequent.dest_list().add_delete_action_count(),
            native_frequent.dest_list().add_delete_action_count(),
        ),
    )?;

    let ranks_before_unpinned_move: HashMap<u64, (bool, i32)> = native_frequent
        .cfb_entries()
        .iter()
        .map(|entry| (entry.entry_id(), (entry.is_pinned(), entry.rank())))
        .collect();
    direct.update_item(
        &folder,
        QuickAccess::FrequentFolders,
        DestListItemUpdate::new().with_position(DestListPosition::Last),
    )?;
    let after_unpinned_move =
        DestListManager::parse_file(DestListManager::frequent_folders_dest_path()?)?;
    checks.require(
        "update.unpinned_position_preserves_pinned_ranks",
        after_unpinned_move.cfb_entries().iter().all(|entry| {
            let Some((was_pinned, previous_rank)) =
                ranks_before_unpinned_move.get(&entry.entry_id())
            else {
                return false;
            };
            !*was_pinned || entry.rank() == *previous_rank
        }),
        after_unpinned_move
            .cfb_entries()
            .iter()
            .filter(|entry| entry.is_pinned())
            .map(|entry| (entry.entry_id(), entry.rank()))
            .collect::<Vec<_>>(),
    )?;

    let ranks_before_pinned_move: HashMap<u64, i32> = after_unpinned_move
        .cfb_entries()
        .iter()
        .map(|entry| (entry.entry_id(), entry.rank()))
        .collect();
    direct.update_item(
        &native_pinned_path,
        QuickAccess::FrequentFolders,
        DestListItemUpdate::new().with_position(DestListPosition::First),
    )?;
    let after_pinned_move =
        DestListManager::parse_file(DestListManager::frequent_folders_dest_path()?)?;
    let moved_pinned = after_pinned_move
        .cfb_entries()
        .iter()
        .find(|entry| normalized(entry.path()) == normalized(&native_pinned_path))
        .ok_or("moved pinned entry missing")?;
    checks.require(
        "update.pinned_position_preserves_ranks",
        moved_pinned.pin_order() == Some(0)
            && after_pinned_move.cfb_entries().iter().all(|entry| {
                ranks_before_pinned_move.get(&entry.entry_id()) == Some(&entry.rank())
            }),
        (
            moved_pinned.pin_order(),
            after_pinned_move
                .cfb_entries()
                .iter()
                .map(|entry| (entry.entry_id(), entry.rank()))
                .collect::<Vec<_>>(),
        ),
    )?;

    let native_second = native_parent.join("native-second.txt");
    let direct_second = direct_parent.join("direct-second.txt");
    fs::write(&native_second, b"native second visit")?;
    fs::write(&direct_second, b"direct second visit")?;
    native.add_item(&native_second)?;
    wait_for(|| direct.contains_path(&native_second, QuickAccess::RecentFiles))?;
    direct.add_recent_file(&direct_second)?;
    let after_revisit = direct.entries(QuickAccess::FrequentFolders)?;
    let native_parent_after = after_revisit
        .iter()
        .find(|entry| normalized(entry.path()) == normalized(&native_parent))
        .ok_or("native parent disappeared")?;
    let direct_parent_after = after_revisit
        .iter()
        .find(|entry| normalized(entry.path()) == normalized(&direct_parent))
        .ok_or("direct parent disappeared")?;
    checks.require(
        "add.recent.parent_revisit_matches_native",
        native_parent_after.count() == direct_parent_after.count()
            && native_parent_after.score() == direct_parent_after.score(),
        (
            native_parent_entry.count(),
            native_parent_after.count(),
            parent.count(),
            direct_parent_after.count(),
            native_parent_after.score(),
            direct_parent_after.score(),
        ),
    )?;
    let before_promotion = direct.entries(QuickAccess::FrequentFolders)?;
    let promoted = direct.add_pinned_frequent_folder(&folder)?;
    let after_promotion =
        DestListManager::parse_file(DestListManager::frequent_folders_dest_path()?)?;
    checks.require(
        "add.pinned.promotes_existing",
        promoted.entry_id() == unpinned.entry_id()
            && promoted.stream_name() == unpinned.stream_name()
            && promoted.is_pinned()
            && promoted.rank() == -1
            && promoted.count() == unpinned.count()
            && promoted.score() == unpinned.score()
            && after_promotion.cfb_entries().len() == before_promotion.len()
            && after_promotion
                .cfb_info()
                .stream(promoted.stream_name())
                .is_some(),
        (promoted.pin_order(), promoted.rank(), promoted.count()),
    )?;
    checks.require(
        "suite.completed",
        true,
        "all three direct additions verified",
    )
}

#[test]
#[ignore = "VM-only DestListEditSession atomic replacement and occupancy boundary experiment"]
fn edit_boundaries_vm() -> TestResult {
    let root = guarded_root()?;
    let mut checks = Checks::new(&root)?;
    let direct = DestListManager::with_timeout(Duration::from_secs(60))?;
    let targets = root.join("targets");
    fs::create_dir(&targets)?;
    let frequent_path = DestListManager::frequent_folders_dest_path()?;
    let recent_path = DestListManager::recent_files_dest_path()?;
    let baseline_frequent = fs::read(&frequent_path)?;
    let baseline_recent = fs::read(&recent_path)?;
    fs::write(root.join("edit-baseline-frequent.cfb"), &baseline_frequent)?;
    fs::write(root.join("edit-baseline-recent.cfb"), &baseline_recent)?;

    let stage_a = targets.join("edit-stage-a");
    let stage_b = targets.join("edit-stage-b");
    fs::create_dir(&stage_a)?;
    fs::create_dir(&stage_b)?;

    // Staged edits remain memory-only until commit; discard leaves the live CFB unchanged.
    let mut session = direct.edit(QuickAccess::FrequentFolders)?;
    session.add_frequent_folder(&stage_a)?;
    session.add_pinned_frequent_folder(&stage_b)?;
    let staged_items = session.items()?;
    let staged_has_a = staged_items
        .iter()
        .any(|entry| normalized(entry.path()) == normalized(&stage_a));
    let staged_has_b = staged_items
        .iter()
        .any(|entry| normalized(entry.path()) == normalized(&stage_b) && entry.is_pinned());
    let live_unchanged = fs::read(&frequent_path)? == baseline_frequent;
    let links_absent = find_windows_recent_links_for_target(&stage_a.to_string_lossy())?.is_empty()
        && find_windows_recent_links_for_target(&stage_b.to_string_lossy())?.is_empty();
    checks.require(
        "edit.stage.preview_without_live_change",
        staged_has_a && staged_has_b && live_unchanged && links_absent,
        (staged_items.len(), live_unchanged, links_absent),
    )?;
    session.discard();
    checks.require(
        "edit.stage.discard_keeps_live_file",
        fs::read(&frequent_path)? == baseline_frequent && links_absent,
        "discarded edit must not modify live CFB or shortcuts",
    )?;

    // Multi-step staged commit replaces the complete CFB atomically and then applies links.
    let mut session = direct.edit(QuickAccess::FrequentFolders)?;
    session.add_frequent_folder(&stage_a)?;
    session.add_pinned_frequent_folder(&stage_b)?;
    session.update_item(
        &stage_a,
        DestListItemUpdate::new()
            .with_score(4.5)
            .with_access_count(5),
    )?;
    let preview_items = session.items()?;
    let preview_ui_items = session.ui_items()?;
    let preview_entry = preview_items
        .iter()
        .find(|entry| normalized(entry.path()) == normalized(&stage_a));
    let preview_ui_has_a = preview_ui_items
        .iter()
        .any(|entry| normalized(entry.path()) == normalized(&stage_a));
    let preview_ui_has_b = preview_ui_items
        .iter()
        .any(|entry| normalized(entry.path()) == normalized(&stage_b));
    let preview_links_absent = find_windows_recent_links_for_target(&stage_a.to_string_lossy())?
        .is_empty()
        && find_windows_recent_links_for_target(&stage_b.to_string_lossy())?.is_empty();
    checks.require(
        "edit.stage.multi_step_preview_is_memory_only",
        preview_entry.is_some_and(|entry| entry.score() == 4.5 && entry.count() == 5)
            && preview_ui_has_a
            && preview_ui_has_b
            && preview_links_absent
            && fs::read(&frequent_path)? == baseline_frequent,
        (
            preview_items.len(),
            preview_ui_items.len(),
            preview_entry.map(|entry| (entry.score(), entry.count())),
            preview_links_absent,
        ),
    )?;
    let commit_result = session.commit()?;
    let committed_frequent = fs::read(&frequent_path)?;
    fs::write(
        root.join("edit-after-commit-frequent.cfb"),
        &committed_frequent,
    )?;
    let parsed_committed = DestListManager::parse_file(&frequent_path)?;
    let ui_committed = direct.ui_entries(QuickAccess::FrequentFolders)?;
    let committed_a = parsed_committed
        .cfb_entries()
        .iter()
        .find(|entry| normalized(entry.path()) == normalized(&stage_a));
    let committed_b = parsed_committed
        .cfb_entries()
        .iter()
        .find(|entry| normalized(entry.path()) == normalized(&stage_b));
    let stage_a_links = find_windows_recent_links_for_target(&stage_a.to_string_lossy())?;
    let stage_b_links = find_windows_recent_links_for_target(&stage_b.to_string_lossy())?;
    let stage_a_ui = ui_committed
        .iter()
        .any(|entry| normalized(entry.path()) == normalized(&stage_a));
    let stage_b_ui = ui_committed
        .iter()
        .any(|entry| normalized(entry.path()) == normalized(&stage_b));
    let commit_ui_ids_match_preview: Vec<u64> = commit_result
        .ui_items()
        .iter()
        .map(DestListEntry::entry_id)
        .collect();
    let preview_ui_ids: Vec<u64> = preview_ui_items
        .iter()
        .map(DestListEntry::entry_id)
        .collect();
    let temps = replacement_temp_files(&frequent_path)?;
    checks.require(
        "edit.stage.commit_applies_all_steps",
        committed_frequent != baseline_frequent
            && preview_items.len() == commit_result.items().len()
            && commit_result.items().len() == parsed_committed.cfb_entries().len()
            && commit_ui_ids_match_preview == preview_ui_ids
            && committed_a.is_some_and(|entry| entry.score() == 4.5 && entry.count() == 5)
            && committed_b.is_some_and(DestListEntry::is_pinned)
            && stage_a_ui
            && stage_b_ui
            && !stage_a_links.is_empty()
            && stage_b_links.is_empty()
            && temps.is_empty(),
        (
            committed_frequent.len(),
            parsed_committed.cfb_entries().len(),
            committed_a.map(|entry| (entry.score(), entry.count())),
            committed_b.map(DestListEntry::is_pinned),
            stage_a_links.len(),
            stage_b_links.len(),
            temps,
        ),
    )?;

    // Held before session open: exclusive and read-write holders deny snapshot open.
    for (mode, label) in [
        ("exclusive", "exclusive_before_open"),
        ("read_write_no_delete", "read_write_before_open"),
    ] {
        let before = fs::read(&frequent_path)?;
        let hold = HeldFile::start(&root, &frequent_path, mode, label)?;
        let open_result = direct.edit(QuickAccess::FrequentFolders);
        let error_text = format!("{open_result:?}");
        let rejected = match &open_result {
            Err(WincentError::Io(error)) => matches!(error.raw_os_error(), Some(32 | 33)),
            _ => false,
        };
        drop(open_result);
        hold.release()?;
        let unchanged = fs::read(&frequent_path)? == before;
        let temps = replacement_temp_files(&frequent_path)?;
        checks.require(
            &format!("edit.occupied.{label}"),
            rejected && unchanged && temps.is_empty(),
            error_text,
        )?;
    }

    // Held after snapshot opened: commit must fail without modifying the original file.
    for (mode, label, expected_concurrent) in [
        ("exclusive", "exclusive_after_open", true),
        ("read_write_no_delete", "read_write_after_open", true),
    ] {
        let target = targets.join(format!("edit-{label}"));
        fs::create_dir(&target)?;
        let before = fs::read(&frequent_path)?;
        let mut session = direct.edit(QuickAccess::FrequentFolders)?;
        session.add_frequent_folder(&target)?;
        let hold = HeldFile::start(&root, &frequent_path, mode, label)?;
        let commit_result = session.commit();
        let error_text = format!("{commit_result:?}");
        let rejected = matches!(
            &commit_result,
            Err(WincentError::DestListConcurrentModification(path)) if path == &frequent_path
        ) || (!expected_concurrent && commit_result.is_err());
        hold.release()?;
        let unchanged = fs::read(&frequent_path)? == before;
        let present = direct.contains_path(&target, QuickAccess::FrequentFolders)?;
        let links = find_windows_recent_links_for_target(&target.to_string_lossy())?;
        let temps = replacement_temp_files(&frequent_path)?;
        checks.require(
            &format!("edit.occupied.{label}_rejected"),
            rejected && unchanged && !present && links.is_empty() && temps.is_empty(),
            error_text,
        )?;
    }

    // Reader without FILE_SHARE_DELETE permits snapshot verification but blocks ReplaceFileW.
    let reader_target = targets.join("edit-reader-no-delete");
    fs::create_dir(&reader_target)?;
    let before = fs::read(&frequent_path)?;
    let mut session = direct.edit(QuickAccess::FrequentFolders)?;
    session.add_frequent_folder(&reader_target)?;
    let hold = HeldFile::start(&root, &frequent_path, "read_no_delete", "reader_no_delete")?;
    let commit_result = session.commit();
    let error_text = format!("{commit_result:?}");
    let rejected = matches!(&commit_result, Err(WincentError::OperationContext { .. }));
    hold.release()?;
    let unchanged = fs::read(&frequent_path)? == before;
    let present = direct.contains_path(&reader_target, QuickAccess::FrequentFolders)?;
    let links = find_windows_recent_links_for_target(&reader_target.to_string_lossy())?;
    let temps = replacement_temp_files(&frequent_path)?;
    checks.require(
        "edit.occupied.reader_without_delete_rejected",
        rejected && unchanged && !present && links.is_empty() && temps.is_empty(),
        error_text,
    )?;

    // Reader sharing delete may allow ReplaceFileW; verify old-or-new atomic outcome.
    let share_delete_target = targets.join("edit-reader-share-delete");
    fs::create_dir(&share_delete_target)?;
    let before = fs::read(&frequent_path)?;
    let mut session = direct.edit(QuickAccess::FrequentFolders)?;
    session.add_frequent_folder(&share_delete_target)?;
    let hold = HeldFile::start(&root, &frequent_path, "read_delete", "reader_share_delete")?;
    let commit_result = session.commit();
    let error_text = commit_result
        .as_ref()
        .err()
        .map(|error| format!("{error:?}"))
        .unwrap_or_else(|| "Ok".to_string());
    hold.release()?;
    let live = fs::read(&frequent_path)?;
    let present = direct.contains_path(&share_delete_target, QuickAccess::FrequentFolders)?;
    let links = find_windows_recent_links_for_target(&share_delete_target.to_string_lossy())?;
    let temps = replacement_temp_files(&frequent_path)?;
    let success = commit_result.is_ok()
        && live != before
        && present
        && !links.is_empty()
        && temps.is_empty()
        && metadata::verify(&frequent_path).is_ok();
    let failed_safely = commit_result.is_err()
        && live == before
        && !present
        && links.is_empty()
        && temps.is_empty()
        && metadata::verify(&frequent_path).is_ok();
    checks.require(
        "edit.occupied.reader_with_delete_share_old_or_new",
        success || failed_safely,
        (success, failed_safely, error_text),
    )?;

    // Read-only attribute: replacement must be old-or-new and never leave a temp file.
    let readonly_target = targets.join("edit-readonly-target");
    fs::create_dir(&readonly_target)?;
    let before = fs::read(&frequent_path)?;
    let mut session = direct.edit(QuickAccess::FrequentFolders)?;
    session.add_frequent_folder(&readonly_target)?;
    let readonly_guard = ReadonlyGuard::set(&frequent_path)?;
    let commit_result = session.commit();
    let error_text = commit_result
        .as_ref()
        .err()
        .map(|error| format!("{error:?}"))
        .unwrap_or_else(|| "Ok".to_string());
    drop(readonly_guard);
    let live = fs::read(&frequent_path)?;
    let present = direct.contains_path(&readonly_target, QuickAccess::FrequentFolders)?;
    let links = find_windows_recent_links_for_target(&readonly_target.to_string_lossy())?;
    let temps = replacement_temp_files(&frequent_path)?;
    let readonly_after = fs::metadata(&frequent_path)?.permissions().readonly();
    let success = commit_result.is_ok()
        && live != before
        && present
        && !links.is_empty()
        && temps.is_empty()
        && metadata::verify(&frequent_path).is_ok();
    let failed_safely = commit_result.is_err()
        && live == before
        && !present
        && links.is_empty()
        && temps.is_empty()
        && metadata::verify(&frequent_path).is_ok();
    checks.require(
        "edit.occupied.readonly_backing_old_or_new",
        (success || failed_safely) && !readonly_after,
        (success, failed_safely, readonly_after, error_text),
    )?;

    // External commit after session open: stale session must fail, external change stays.
    let stale_target = targets.join("edit-stale-target");
    fs::create_dir(&stale_target)?;
    let mut session = direct.edit(QuickAccess::FrequentFolders)?;
    session.add_frequent_folder(&stale_target)?;
    let external_target = targets.join("edit-external-change");
    fs::create_dir(&external_target)?;
    direct.add_frequent_folder(&external_target)?;
    let external_bytes = fs::read(&frequent_path)?;
    fs::write(root.join("edit-after-external-change.cfb"), &external_bytes)?;
    let commit_result = session.commit();
    let error_text = format!("{commit_result:?}");
    let rejected = matches!(
        &commit_result,
        Err(WincentError::DestListConcurrentModification(path)) if path == &frequent_path
    );
    let live_external = fs::read(&frequent_path)? == external_bytes;
    let stale_present = direct.contains_path(&stale_target, QuickAccess::FrequentFolders)?;
    let external_present = direct.contains_path(&external_target, QuickAccess::FrequentFolders)?;
    let stale_links = find_windows_recent_links_for_target(&stale_target.to_string_lossy())?;
    let temps = replacement_temp_files(&frequent_path)?;
    checks.require(
        "edit.stale_session_external_change_rejected",
        rejected
            && live_external
            && !stale_present
            && external_present
            && stale_links.is_empty()
            && temps.is_empty(),
        (error_text, live_external, external_present, temps),
    )?;

    // Two sessions opened from the same snapshot: first wins, second fails stale.
    let concurrent_a = targets.join("edit-concurrent-a");
    let concurrent_b = targets.join("edit-concurrent-b");
    fs::create_dir(&concurrent_a)?;
    fs::create_dir(&concurrent_b)?;
    let mut first = direct.edit(QuickAccess::FrequentFolders)?;
    let mut second = direct.edit(QuickAccess::FrequentFolders)?;
    first.add_frequent_folder(&concurrent_a)?;
    second.add_frequent_folder(&concurrent_b)?;
    let first_result = first.commit()?;
    let after_first = fs::read(&frequent_path)?;
    fs::write(root.join("edit-after-concurrent-first.cfb"), &after_first)?;
    let parsed_after_first = DestListManager::parse_file(&frequent_path)?;
    let second_result = second.commit();
    let error_text = format!("{second_result:?}");
    let rejected = matches!(
        &second_result,
        Err(WincentError::DestListConcurrentModification(path)) if path == &frequent_path
    );
    let live_after_first = fs::read(&frequent_path)? == after_first;
    let first_present = direct.contains_path(&concurrent_a, QuickAccess::FrequentFolders)?;
    let second_present = direct.contains_path(&concurrent_b, QuickAccess::FrequentFolders)?;
    let first_links = find_windows_recent_links_for_target(&concurrent_a.to_string_lossy())?;
    let second_links = find_windows_recent_links_for_target(&concurrent_b.to_string_lossy())?;
    let temps = replacement_temp_files(&frequent_path)?;
    checks.require(
        "edit.concurrent_sessions_first_wins_second_stale",
        rejected
            && first_result.items().len() == parsed_after_first.cfb_entries().len()
            && live_after_first
            && first_present
            && !second_present
            && !first_links.is_empty()
            && second_links.is_empty()
            && temps.is_empty(),
        (error_text, live_after_first, first_links.len(), temps),
    )?;

    // Recent backing file occupied without share-delete blocks commit before link creation.
    let recent_target = targets.join("edit-recent-locked.txt");
    fs::write(&recent_target, b"recent edit lock fixture")?;
    let before_recent = fs::read(&recent_path)?;
    let mut recent_session = direct.edit(QuickAccess::RecentFiles)?;
    recent_session.add_recent_file(&recent_target)?;
    let hold = HeldFile::start(&root, &recent_path, "read_no_delete", "recent_reader")?;
    let recent_result = recent_session.commit();
    let error_text = format!("{recent_result:?}");
    let rejected = matches!(&recent_result, Err(WincentError::OperationContext { .. }));
    hold.release()?;
    let unchanged_recent = fs::read(&recent_path)? == before_recent;
    let recent_present = direct.contains_path(&recent_target, QuickAccess::RecentFiles)?;
    let recent_links = find_windows_recent_links_for_target(&recent_target.to_string_lossy())?;
    let parent_links = find_windows_recent_links_for_target(&targets.to_string_lossy())?;
    let temps = replacement_temp_files(&recent_path)?;
    checks.require(
        "edit.occupied.recent_reader_without_delete_rejected",
        rejected
            && unchanged_recent
            && !recent_present
            && recent_links.is_empty()
            && parent_links.is_empty()
            && temps.is_empty(),
        error_text,
    )?;
    let mut recent_retry = direct.edit(QuickAccess::RecentFiles)?;
    recent_retry.add_recent_file(&recent_target)?;
    recent_retry.commit()?;
    let retry_present = direct.contains_path(&recent_target, QuickAccess::RecentFiles)?;
    let retry_links = find_windows_recent_links_for_target(&recent_target.to_string_lossy())?;
    let temps = replacement_temp_files(&recent_path)?;
    checks.require(
        "edit.occupied.recent_retry_after_release",
        retry_present && !retry_links.is_empty() && temps.is_empty(),
        (retry_present, retry_links.len(), temps),
    )?;

    // Recovery: a fresh session after all failed cases commits normally.
    let recovery_target = targets.join("edit-recovery-target");
    fs::create_dir(&recovery_target)?;
    let mut recovery = direct.edit(QuickAccess::FrequentFolders)?;
    recovery.add_frequent_folder(&recovery_target)?;
    let recovery_result = recovery.commit()?;
    let recovery_present = direct.contains_path(&recovery_target, QuickAccess::FrequentFolders)?;
    let recovery_links = find_windows_recent_links_for_target(&recovery_target.to_string_lossy())?;
    let temps = replacement_temp_files(&frequent_path)?;
    checks.require(
        "edit.recovery.commit_after_failures",
        recovery_result
            .items()
            .iter()
            .any(|entry| normalized(entry.path()) == normalized(&recovery_target))
            && recovery_present
            && !recovery_links.is_empty()
            && temps.is_empty()
            && metadata::verify(&frequent_path).is_ok(),
        (recovery_present, recovery_links.len(), temps),
    )?;
    checks.check(
        "suite.completed",
        true,
        "edit atomic replacement boundary checks complete",
    )?;
    Ok(())
}

struct HeldFile {
    child: std::process::Child,
    ready_path: PathBuf,
    release_path: PathBuf,
    label: String,
    released: bool,
}

impl HeldFile {
    fn start(root: &Path, target: &Path, mode: &str, label: &str) -> TestResult<Self> {
        let ready_path = root.join(format!("hold-{label}-{mode}.ready"));
        let release_path = root.join(format!("hold-{label}-{mode}.release"));
        let _ = fs::remove_file(&ready_path);
        let _ = fs::remove_file(&release_path);
        let mut child = Command::new(env::current_exe()?)
            .args([
                "--ignored",
                "--exact",
                "quick_access_manager_diagnostics::file_hold_probe",
                "--nocapture",
            ])
            .env("WINCENT_QAM_HOLD_PATH", target)
            .env("WINCENT_QAM_HOLD_MODE", mode)
            .env("WINCENT_QAM_HOLD_READY", &ready_path)
            .env("WINCENT_QAM_HOLD_RELEASE", &release_path)
            .stdout(Stdio::null())
            .stderr(Stdio::null())
            .spawn()?;
        let deadline = Instant::now() + Duration::from_secs(15);
        loop {
            if ready_path.exists() {
                break;
            }
            if let Some(status) = child.try_wait()? {
                return Err(
                    format!("hold helper {label}/{mode} exited before ready: {status}").into(),
                );
            }
            if Instant::now() >= deadline {
                let _ = child.kill();
                let _ = child.wait();
                return Err(format!("hold helper {label}/{mode} did not become ready").into());
            }
            std::thread::sleep(Duration::from_millis(25));
        }
        Ok(Self {
            child,
            ready_path,
            release_path,
            label: format!("{label}/{mode}"),
            released: false,
        })
    }

    fn release(mut self) -> TestResult<()> {
        fs::write(&self.release_path, b"release")?;
        let deadline = Instant::now() + Duration::from_secs(15);
        loop {
            if let Some(status) = self.child.try_wait()? {
                if !status.success() {
                    return Err(format!("hold helper {} exited with {status}", self.label).into());
                }
                break;
            }
            if Instant::now() >= deadline {
                let _ = self.child.kill();
                let _ = self.child.wait();
                return Err(format!("hold helper {} did not exit", self.label).into());
            }
            std::thread::sleep(Duration::from_millis(25));
        }
        self.released = true;
        let _ = fs::remove_file(&self.ready_path);
        let _ = fs::remove_file(&self.release_path);
        Ok(())
    }
}

impl Drop for HeldFile {
    fn drop(&mut self) {
        if !self.released {
            let _ = fs::write(&self.release_path, b"release");
            let _ = self.child.kill();
            let _ = self.child.wait();
        }
    }
}

struct ReadonlyGuard {
    path: PathBuf,
}

impl ReadonlyGuard {
    fn set(path: &Path) -> TestResult<Self> {
        let mut permissions = fs::metadata(path)?.permissions();
        permissions.set_readonly(true);
        fs::set_permissions(path, permissions)?;
        Ok(Self {
            path: path.to_path_buf(),
        })
    }
}

impl Drop for ReadonlyGuard {
    // This suite is Windows-only (`#![cfg(windows)]`); clearing READONLY only
    // removes FILE_ATTRIBUTE_READONLY and does not touch ACLs.
    #[allow(clippy::permissions_set_readonly_false)]
    fn drop(&mut self) {
        if let Ok(metadata) = fs::metadata(&self.path) {
            let mut permissions = metadata.permissions();
            permissions.set_readonly(false);
            let _ = fs::set_permissions(&self.path, permissions);
        }
    }
}

fn replacement_temp_files(backing: &Path) -> TestResult<Vec<String>> {
    let parent = backing.parent().ok_or("backing file has no parent")?;
    let name = backing
        .file_name()
        .ok_or("backing file has no name")?
        .to_string_lossy();
    let prefix = format!(".{name}.wincent-");
    let mut files = Vec::new();
    for entry in fs::read_dir(parent)? {
        let entry = entry?;
        let candidate = entry.file_name().to_string_lossy().into_owned();
        if candidate.starts_with(&prefix) && candidate.ends_with(".tmp") {
            files.push(candidate);
        }
    }
    files.sort();
    Ok(files)
}

#[test]
#[ignore = "VM-only child process used by edit boundary experiments"]
fn file_hold_probe() -> TestResult {
    let path = PathBuf::from(env::var("WINCENT_QAM_HOLD_PATH")?);
    let mode = env::var("WINCENT_QAM_HOLD_MODE")?;
    let ready = PathBuf::from(env::var("WINCENT_QAM_HOLD_READY")?);
    let release = PathBuf::from(env::var("WINCENT_QAM_HOLD_RELEASE")?);
    let mut options = OpenOptions::new();
    match mode.as_str() {
        "exclusive" => {
            options.read(true).write(true).share_mode(0);
        }
        "read_no_delete" => {
            options.read(true).share_mode(FILE_SHARE_READ.0);
        }
        "read_delete" => {
            options
                .read(true)
                .share_mode(FILE_SHARE_READ.0 | FILE_SHARE_DELETE.0);
        }
        "read_write_no_delete" => {
            options
                .read(true)
                .write(true)
                .share_mode(FILE_SHARE_READ.0 | FILE_SHARE_WRITE.0);
        }
        other => return Err(format!("unknown hold mode: {other}").into()),
    }
    let _file = options.open(&path)?;
    fs::write(&ready, b"ready")?;
    let deadline = Instant::now() + Duration::from_secs(120);
    while !release.exists() {
        if Instant::now() >= deadline {
            break;
        }
        std::thread::sleep(Duration::from_millis(25));
    }
    Ok(())
}

fn ui_capture(root: &Path, stage: &str) -> TestResult {
    fs::write(root.join(format!("ui-{stage}.ready")), b"ready")?;
    let marker = root.join(format!("ui-{stage}.captured"));
    let start = Instant::now();
    while !marker.exists() {
        if start.elapsed() > Duration::from_secs(45) {
            return Err(format!("UI screenshot was not captured for {stage}").into());
        }
        std::thread::sleep(Duration::from_millis(250));
    }
    Ok(())
}

#[test]
#[ignore = "VM-only destructive direct-removal stress test"]
fn remove_items_stress() -> TestResult {
    const RECENT_COUNT: usize = 52;
    const PINNED_COUNT: usize = 90;
    const UNPINNED_COUNT: usize = 16;

    let root = guarded_root()?;
    let mut checks = Checks::new(&root)?;
    let native = QuickAccessManager::builder()
        .timeout(Duration::from_secs(90))
        .build();
    let direct = DestListManager::new();
    native.clear(QuickAccess::All)?;
    let targets = root.join("targets");
    fs::create_dir(&targets)?;
    let mut fixture_log = File::create(root.join("remove-fixture.tsv"))?;
    writeln!(fixture_log, "category\tindex\tpath\tstatus")?;
    let mut recent = Vec::new();
    for index in 0..RECENT_COUNT {
        let path = targets.join(format!("remove-file-{index:03}.txt"));
        fs::write(&path, b"direct removal fixture")?;
        writeln!(
            fixture_log,
            "RecentFiles\t{index}\t{}\tstarting",
            path.display()
        )?;
        fixture_log.flush()?;
        native.add_item(&path)?;
        writeln!(
            fixture_log,
            "RecentFiles\t{index}\t{}\tadded",
            path.display()
        )?;
        fixture_log.flush()?;
        recent.push(path);
    }
    let mut frequent = Vec::new();
    for index in 0..PINNED_COUNT {
        let path = targets.join(format!("remove-folder-{index:03}"));
        fs::create_dir(&path)?;
        writeln!(
            fixture_log,
            "FrequentFolders\t{index}\t{}\tstarting",
            path.display()
        )?;
        fixture_log.flush()?;
        native.add_item(&path)?;
        writeln!(
            fixture_log,
            "FrequentFolders\t{index}\t{}\tadded",
            path.display()
        )?;
        fixture_log.flush()?;
        frequent.push(path);
    }
    for index in 0..UNPINNED_COUNT {
        let path = targets.join(format!("remove-usage-{index:03}"));
        fs::create_dir(&path)?;
        frequent.push(path);
    }
    for visit in 0..3 {
        if visit != 0 {
            std::thread::sleep(Duration::from_secs(66));
        }
        for (index, folder) in frequent.iter().skip(PINNED_COUNT).enumerate() {
            let path = folder.join(format!("visit-{visit}.txt"));
            fs::write(&path, b"native frequent usage fixture")?;
            writeln!(
                fixture_log,
                "RecentFiles\tusage-{visit}-{index}\t{}\tstarting",
                path.display()
            )?;
            fixture_log.flush()?;
            native.add_item(&path)?;
            writeln!(
                fixture_log,
                "RecentFiles\tusage-{visit}-{index}\t{}\tadded",
                path.display()
            )?;
            fixture_log.flush()?;
            recent.push(path);
        }
    }
    let recent_file = DestListManager::recent_files_dest_path()?;
    let frequent_file = DestListManager::frequent_folders_dest_path()?;
    for (category, backing) in [
        (QuickAccess::RecentFiles, &recent_file),
        (QuickAccess::FrequentFolders, &frequent_file),
    ] {
        let deadline = Instant::now() + Duration::from_secs(90);
        loop {
            shell::query(category)?;
            let before = fs::read(backing)?;
            std::thread::sleep(Duration::from_secs(3));
            if fs::read(backing)? == before {
                break;
            }
            if Instant::now() >= deadline {
                return Err(format!("{category:?} fixture did not settle").into());
            }
        }
    }
    snapshot(&root, "remove-before", &native)?;
    let mut rows = File::create(root.join("remove-steps.tsv"))?;
    writeln!(
        rows,
        "category\tindex\tentry_id\tstream\tbefore_entries\tafter_entries\
         \tbefore_streams\tafter_streams\tchecksum_valid\tshell_absent\tbytes_stable\
         \tnative_links\tlinks_before\tlinks_after\tparent_links_preserved"
    )?;
    let parent_target = targets.to_string_lossy().into_owned();

    for (category, backing, paths, minimum) in [
        (QuickAccess::RecentFiles, &recent_file, &recent, 51),
        (QuickAccess::FrequentFolders, &frequent_file, &frequent, 101),
    ] {
        let _ = shell::query(category)?;
        std::thread::sleep(Duration::from_secs(3));
        let baseline = DestListManager::parse_file(backing)?;
        let persisted: Vec<_> = paths
            .iter()
            .filter(|path| {
                baseline
                    .cfb_entries()
                    .iter()
                    .any(|entry| normalized(entry.path()) == normalized(path))
            })
            .collect();
        fs::write(
            root.join(format!("remove-persisted-{category:?}.txt")),
            persisted
                .iter()
                .map(|path| path.to_string_lossy())
                .collect::<Vec<_>>()
                .join("\n"),
        )?;
        let mut expected_ids: HashSet<_> = baseline
            .cfb_entries()
            .iter()
            .map(DestListEntry::entry_id)
            .collect();
        let mut expected_streams: HashSet<_> = baseline
            .cfb_info()
            .streams()
            .iter()
            .map(|stream| stream.name().to_ascii_lowercase())
            .collect();
        checks.require(
            &format!("remove.fixture.{category:?}"),
            persisted.len() >= minimum,
            (paths.len(), persisted.len(), baseline.cfb_entries().len()),
        )?;
        if category == QuickAccess::FrequentFolders {
            checks.require(
                "remove.fixture.unpinned",
                paths
                    .iter()
                    .skip(PINNED_COUNT)
                    .filter(|path| {
                        baseline.cfb_entries().iter().any(|entry| {
                            normalized(entry.path()) == normalized(path) && !entry.is_pinned()
                        })
                    })
                    .count()
                    >= 11,
                (persisted.len(), baseline.cfb_entries().len()),
            )?;
        }
        for (index, path) in persisted.iter().enumerate() {
            let before = DestListManager::parse_file(backing)?;
            let entry = before
                .cfb_entries()
                .iter()
                .find(|entry| normalized(entry.path()) == normalized(path))
                .ok_or_else(|| format!("missing fixture before remove: {}", path.display()))?;
            let id = entry.entry_id();
            let stream = entry.stream_name().to_string();
            let was_pinned = entry.is_pinned();
            if before.cfb_info().stream(&stream).is_none() {
                return Err(format!("missing numeric stream before remove: {stream}").into());
            }
            let target = path.to_string_lossy().into_owned();
            let native_links = find_windows_recent_links_for_target(&target)?;
            if native_links.is_empty() {
                let kind = if category == QuickAccess::RecentFiles {
                    DestListKind::RecentFiles
                } else {
                    DestListKind::FrequentFolders
                };
                create_recent_links(&target, kind, WAIT)?;
            }
            let links_before = find_windows_recent_links_for_target(&target)?;
            let parent_links = find_windows_recent_links_for_target(&parent_target)?;
            let removed = direct.remove_entry(path, category)?;
            let links_after = find_windows_recent_links_for_target(&target)?;
            let parent_links_preserved = parent_links.iter().all(|link| link.is_file());
            let after = DestListManager::parse_file(backing)?;
            expected_ids.remove(&id);
            expected_streams.remove(&stream.to_ascii_lowercase());
            let actual_ids: HashSet<_> = after
                .cfb_entries()
                .iter()
                .map(DestListEntry::entry_id)
                .collect();
            let actual_streams: HashSet<_> = after
                .cfb_info()
                .streams()
                .iter()
                .map(|item| item.name().to_ascii_lowercase())
                .collect();
            let valid = removed.entry_id() == id
                && after.dest_list().declared_entry_count() == expected_ids.len()
                && actual_ids == expected_ids
                && actual_streams == expected_streams
                && after.cfb_info().stream(&stream).is_none()
                && after.dest_list().pinned_entry_count()
                    == before.dest_list().pinned_entry_count() - u32::from(was_pinned)
                && after
                    .cfb_entries()
                    .iter()
                    .all(DestListEntry::checksum_valid);
            let committed = fs::read(backing)?;
            let shell = shell::query(category)?;
            let shell_absent = shell
                .iter()
                .all(|item| normalized(item) != normalized(path));
            let after_shell_bytes = fs::read(backing)?;
            let stable = after_shell_bytes == committed;
            if !stable {
                let prefix = format!("remove-changed-{category:?}-{index}");
                fs::write(root.join(format!("{prefix}-immediate.cfb")), &committed)?;
                fs::write(
                    root.join(format!("{prefix}-after-shell.cfb")),
                    &after_shell_bytes,
                )?;
                let after_shell = DestListManager::parse_file(backing)?;
                fs::write(
                    root.join(format!("{prefix}.txt")),
                    format!(
                        "removed_id={id}, stream={stream}\n\
                         immediate={:#?}\nafter_shell={:#?}\n\
                         immediate_streams={:#?}\nafter_shell_streams={:#?}\n",
                        after.dest_list(),
                        after_shell.dest_list(),
                        after.cfb_info().streams(),
                        after_shell.cfb_info().streams(),
                    ),
                )?;
            }
            writeln!(
                rows,
                concat!(
                    "{:?}\t{}\t{}\t{}\t{}\t{}\t{}\t{}\t",
                    "{}\t{}\t{}\t{}\t{}\t{}\t{}"
                ),
                category,
                index,
                id,
                stream,
                before.cfb_entries().len(),
                after.cfb_entries().len(),
                before.cfb_info().streams().len(),
                after.cfb_info().streams().len(),
                valid,
                shell_absent,
                stable,
                native_links.len(),
                links_before.len(),
                links_after.len(),
                parent_links_preserved,
            )?;
            rows.flush()?;
            checks.require(
                &format!("remove.{category:?}.{index}"),
                valid
                    && shell_absent
                    && stable
                    && !links_before.is_empty()
                    && links_after.is_empty()
                    && parent_links_preserved,
                (
                    id,
                    stream,
                    valid,
                    shell_absent,
                    stable,
                    native_links.len(),
                    links_before,
                    links_after,
                    parent_links_preserved,
                ),
            )?;
        }
        let final_parsed = DestListManager::parse_file(backing)?;
        checks.require(
            &format!("remove.final.{category:?}"),
            final_parsed.cfb_entries().iter().all(|entry| {
                persisted
                    .iter()
                    .all(|path| normalized(entry.path()) != normalized(path))
            }),
            final_parsed.cfb_entries().len(),
        )?;
    }
    snapshot(&root, "remove-after", &native)?;
    checks.check("suite.completed", true, "direct removal complete")?;
    Ok(())
}

#[test]
#[ignore = "VM-only destructive stress test"]
fn empty_items_stress() -> TestResult {
    let root = guarded_root()?;
    let mut checks = Checks::new(&root)?;
    let manager = DestListManager::new();
    manager.empty_entries_with_broad_link_cleanup(QuickAccess::All)?;
    let targets = root.join("targets");
    fs::create_dir(&targets)?;
    let mut files = Vec::new();
    let mut folders = Vec::new();
    for index in 0..210 {
        let path = targets.join(format!("stress-file-{index:03}.txt"));
        fs::write(&path, b"recent fixture")?;
        files.push(path);
    }
    for index in 0..510 {
        let path = targets.join(format!("stress-folder-{index:03}"));
        fs::create_dir(&path)?;
        folders.push(path);
    }
    let recent_path = DestListManager::recent_files_dest_path()?;
    let frequent_path = DestListManager::frequent_folders_dest_path()?;
    let recent_dir = recent_path
        .parent()
        .and_then(Path::parent)
        .ok_or("backing file is not under Recent/AutomaticDestinations")?;
    let link_counts = || -> TestResult<(usize, usize)> {
        let mut counts = (0, 0);
        for entry in fs::read_dir(recent_dir)? {
            let entry = entry?;
            if !entry.file_type()?.is_file()
                || !entry
                    .path()
                    .extension()
                    .is_some_and(|ext| ext.eq_ignore_ascii_case("lnk"))
            {
                continue;
            }
            let data = fs::read(entry.path())?;
            if data.len() >= 0x4c
                && data[..4] == 0x4c_u32.to_le_bytes()
                && data[4..20] == [1, 20, 2, 0, 0, 0, 0, 0, 0xc0, 0, 0, 0, 0, 0, 0, 0x46]
            {
                if u32::from_le_bytes(data[0x18..0x1c].try_into()?) & 0x10 != 0 {
                    counts.1 += 1;
                } else {
                    counts.0 += 1;
                }
            }
        }
        Ok(counts)
    };
    let populate = |paths: &[PathBuf], category: QuickAccess| -> TestResult {
        let mut edit = manager.edit(category)?;
        for path in paths {
            match category {
                QuickAccess::RecentFiles => {
                    edit.add_recent_file(path)?;
                }
                QuickAccess::FrequentFolders => {
                    edit.add_frequent_folder(path)?;
                }
                QuickAccess::All => unreachable!(),
            }
        }
        edit.commit()?;
        Ok(())
    };
    let contains_fixture = |entries: &[DestListEntry], expected: &[PathBuf]| {
        let actual: HashSet<_> = entries
            .iter()
            .map(|entry| normalized(entry.path()))
            .collect();
        expected
            .iter()
            .all(|path| actual.contains(&normalized(path)))
    };
    let same_entry_set = |left: &[DestListEntry], right: &[DestListEntry]| {
        let mut left_paths: Vec<_> = left.iter().map(|item| normalized(item.path())).collect();
        let mut right_paths: Vec<_> = right.iter().map(|item| normalized(item.path())).collect();
        left_paths.sort_unstable();
        right_paths.sort_unstable();
        left_paths == right_paths
    };
    populate(&files, QuickAccess::RecentFiles)?;
    populate(&folders, QuickAccess::FrequentFolders)?;
    let pinned = &folders[0];
    manager.update_item(
        pinned,
        QuickAccess::FrequentFolders,
        DestListItemUpdate::new().with_pin_status(0),
    )?;
    checks.require(
        "fixture.recent_over_200",
        manager.entries(QuickAccess::RecentFiles)?.len() > 200
            && contains_fixture(&manager.entries(QuickAccess::RecentFiles)?, &files),
        manager.entries(QuickAccess::RecentFiles)?.len(),
    )?;
    checks.require(
        "fixture.frequent_over_500",
        manager.entries(QuickAccess::FrequentFolders)?.len() > 500
            && contains_fixture(&manager.entries(QuickAccess::FrequentFolders)?, &folders),
        manager.entries(QuickAccess::FrequentFolders)?.len(),
    )?;
    checks.require(
        "fixture.pinned",
        manager
            .entries(QuickAccess::FrequentFolders)?
            .iter()
            .any(|item| item.is_pinned() && item.path() == pinned.to_string_lossy()),
        true,
    )?;
    let (file_links, folder_links) = link_counts()?;
    checks.require("fixture.file_links", file_links >= files.len(), file_links)?;
    checks.require(
        "fixture.folder_links",
        folder_links >= folders.len(),
        folder_links,
    )?;
    fs::write(
        root.join("stress-files.txt"),
        files
            .iter()
            .map(|p| p.to_string_lossy())
            .collect::<Vec<_>>()
            .join("\n"),
    )?;
    fs::write(
        root.join("stress-folders.txt"),
        folders
            .iter()
            .map(|p| p.to_string_lossy())
            .collect::<Vec<_>>()
            .join("\n"),
    )?;
    snapshot(&root, "stress-before", &QuickAccessManager::new())?;

    let unit = root.join("library-unit-tests.exe");
    let output = Command::new(unit)
        .args([
            "recent_links::tests::compare_clear_strategies_vm",
            "--exact",
            "--ignored",
            "--nocapture",
        ])
        .env("WINCENT_QAM_ROOT", &root)
        .env("WINCENT_QAM_RUN_ID", env::var("WINCENT_QAM_RUN_ID")?)
        .env("WINCENT_QAM_VM_ACK", env::var("WINCENT_QAM_VM_ACK")?)
        .output()?;
    fs::write(
        root.join("benchmark.log"),
        [&output.stdout[..], &output.stderr[..]].concat(),
    )?;
    checks.require(
        "benchmark.completed",
        output.status.success(),
        output.status,
    )?;

    let mut times = String::from("category\titems\telapsed_us\n");
    let mut probe = String::from("category\tstage\tbytes\tmodified_ns\tstreams\tentries\n");
    for (category, file, fixture_paths) in [
        (QuickAccess::RecentFiles, &recent_path, &files),
        (QuickAccess::FrequentFolders, &frequent_path, &folders),
    ] {
        let before = manager.entries(category)?;
        let start = Instant::now();
        let removed = manager.empty_entries(category)?;
        let us = start.elapsed().as_micros();
        times.push_str(&format!("{category:?}\t{}\t{us}\n", removed.len()));
        let parsed = DestListManager::parse_file(file)?;
        checks.require(
            &format!("empty.{category:?}.count"),
            removed.len() >= fixture_paths.len()
                && contains_fixture(&removed, fixture_paths)
                && same_entry_set(&removed, &before),
            removed.len(),
        )?;
        checks.require(
            &format!("empty.{category:?}.streams"),
            parsed.cfb_info().streams().is_empty(),
            parsed.cfb_info().streams().len(),
        )?;
        checks.require(
            &format!("empty.{category:?}.directory"),
            parsed.cfb_info().directory_entries().len() == 1
                && parsed.cfb_info().directory_entries()[0].object_type() == 5,
            parsed.cfb_info().directory_entries().len(),
        )?;
        checks.require(
            &format!("empty.{category:?}.magic"),
            fs::read(file)?.starts_with(&[0xd0, 0xcf, 0x11, 0xe0]),
            file,
        )?;
        let empty_bytes = fs::read(file)?;
        capture_empty_probe(&root, category, file, "immediate", &mut probe)?;
        std::thread::sleep(Duration::from_secs(3));
        capture_empty_probe(&root, category, file, "idle", &mut probe)?;
        let shell_items = shell::query(category)?;
        fs::write(
            root.join(format!("probe-{category:?}-shell.txt")),
            shell_items.join("\n"),
        )?;
        capture_empty_probe(&root, category, file, "shell", &mut probe)?;
        std::thread::sleep(Duration::from_secs(3));
        capture_empty_probe(&root, category, file, "shell-idle", &mut probe)?;
        fs::write(root.join("empty-rebuild-probe.tsv"), &probe)?;
        let current_bytes = fs::read(file)?;
        let current = DestListManager::parse_file(file)?;
        checks.require(
            &format!("empty.{category:?}.stable_after_shell"),
            current_bytes == empty_bytes,
            (
                current_bytes.len(),
                current.cfb_info().streams().len(),
                current.cfb_info().directory_entries().len(),
                file,
            ),
        )?;
        let remaining = link_counts()?;
        let expected_links = if category == QuickAccess::RecentFiles {
            (0, folder_links)
        } else {
            (0, folder_links - folders.len())
        };
        checks.require(
            &format!("empty.{category:?}.links"),
            remaining == expected_links,
            remaining,
        )?;
        let repeated = manager.empty_entries(category)?;
        checks.require(
            &format!("empty.{category:?}.repeat"),
            repeated.is_empty() && link_counts()? == expected_links,
            repeated.len(),
        )?;
    }
    populate(&files, QuickAccess::RecentFiles)?;
    capture_empty_probe(
        &root,
        QuickAccess::RecentFiles,
        &recent_path,
        "direct-add",
        &mut probe,
    )?;
    populate(&folders, QuickAccess::FrequentFolders)?;
    capture_empty_probe(
        &root,
        QuickAccess::FrequentFolders,
        &frequent_path,
        "direct-add",
        &mut probe,
    )?;
    let recent_before = manager.entries(QuickAccess::RecentFiles)?;
    let frequent_before = manager.entries(QuickAccess::FrequentFolders)?;
    let start = Instant::now();
    let removed = manager.empty_entries(QuickAccess::All)?;
    times.push_str(&format!(
        "All\t{}\t{}\n",
        removed.len(),
        start.elapsed().as_micros()
    ));
    checks.require(
        "empty.All.count",
        removed.len() >= files.len() + folders.len()
            && contains_fixture(&removed, &files)
            && contains_fixture(&removed, &folders)
            && same_entry_set(
                &removed,
                &[recent_before.as_slice(), frequent_before.as_slice()].concat(),
            ),
        removed.len(),
    )?;
    checks.require(
        "empty.All.order",
        same_paths(
            &removed
                .iter()
                .map(|item| item.path().to_string())
                .collect::<Vec<_>>(),
            &recent_before
                .iter()
                .chain(&frequent_before)
                .map(|item| item.path().to_string())
                .collect::<Vec<_>>(),
        ),
        true,
    )?;
    for (category, file) in [
        (QuickAccess::RecentFiles, &recent_path),
        (QuickAccess::FrequentFolders, &frequent_path),
    ] {
        let parsed = DestListManager::parse_file(file)?;
        checks.require(
            &format!("empty.All.{category:?}.streams"),
            parsed.cfb_info().streams().is_empty(),
            file,
        )?;
        checks.require(
            &format!("empty.All.{category:?}.directory"),
            parsed.cfb_info().directory_entries().len() == 1
                && parsed.cfb_info().directory_entries()[0].object_type() == 5,
            file,
        )?;
    }
    checks.require(
        "empty.All.links",
        link_counts()? == (0, folder_links - folders.len()),
        link_counts()?,
    )?;
    for (category, file) in [
        (QuickAccess::RecentFiles, &recent_path),
        (QuickAccess::FrequentFolders, &frequent_path),
    ] {
        capture_empty_probe(&root, category, file, "direct-final", &mut probe)?;
    }
    let start = Instant::now();
    let removed = manager.empty_entries_with_broad_link_cleanup(QuickAccess::All)?;
    times.push_str(&format!(
        "All-broad-link-cleanup\t{}\t{}\n",
        removed.len(),
        start.elapsed().as_micros()
    ));
    checks.require(
        "empty.All.broad_link_cleanup.orphan_links",
        removed.is_empty() && link_counts()? == (0, 0),
        link_counts()?,
    )?;
    let native = QuickAccessManager::new();
    for (category, file) in [
        (QuickAccess::RecentFiles, &recent_path),
        (QuickAccess::FrequentFolders, &frequent_path),
    ] {
        native.clear(category)?;
        // Frequent Folders deletes its backing file before Explorer recreates it.
        let recreated = wait_for(|| Ok(file.is_file()));
        checks.require(
            &format!("native_rebuild.{category:?}.file_exists"),
            recreated.is_ok(),
            recreated,
        )?;
        capture_empty_probe(&root, category, file, "native-immediate", &mut probe)?;
        std::thread::sleep(Duration::from_secs(3));
        capture_empty_probe(&root, category, file, "native-idle", &mut probe)?;
    }
    fs::write(root.join("empty-timings.tsv"), times)?;
    fs::write(root.join("empty-rebuild-probe.tsv"), probe)?;
    checks.check("suite.completed", true, "stress checks completed")?;
    Ok(())
}

fn capture_empty_probe(
    root: &Path,
    category: QuickAccess,
    source: &Path,
    stage: &str,
    report: &mut String,
) -> TestResult {
    let data = fs::read(source)?;
    let metadata = fs::metadata(source)?;
    let modified_ns = metadata
        .modified()?
        .duration_since(std::time::UNIX_EPOCH)?
        .as_nanos();
    fs::write(root.join(format!("probe-{category:?}-{stage}.cfb")), &data)?;
    let parsed = DestListManager::parse_file(source)?;
    report.push_str(&format!(
        "{category:?}\t{stage}\t{}\t{modified_ns}\t{}\t{}\n",
        data.len(),
        parsed.cfb_info().streams().len(),
        parsed.cfb_info().directory_entries().len(),
    ));
    Ok(())
}

fn normalized(path: impl AsRef<Path>) -> String {
    path.as_ref()
        .to_string_lossy()
        .replace('/', "\\")
        .trim_end_matches('\\')
        .to_lowercase()
}

fn same_paths<L: AsRef<Path>, R: AsRef<Path>>(left: &[L], right: &[R]) -> bool {
    left.len() == right.len()
        && left
            .iter()
            .zip(right)
            .all(|(a, b)| normalized(a) == normalized(b))
}

fn wait_for(mut predicate: impl FnMut() -> WincentResult<bool>) -> TestResult<String> {
    let started = Instant::now();
    loop {
        let observation = predicate();
        if matches!(observation, Ok(true)) {
            return Ok(format!(
                "converged after {} ms",
                started.elapsed().as_millis()
            ));
        }
        if started.elapsed() >= WAIT {
            return Err(format!("did not converge within {WAIT:?}; last={observation:?}").into());
        }
        std::thread::sleep(Duration::from_millis(250));
    }
}

fn membership(
    checks: &mut Checks,
    manager: &QuickAccessManager,
    id: &str,
    path: &Path,
    category: QuickAccess,
    expected: bool,
) -> TestResult {
    let result = wait_for(|| Ok(manager.contains_path(path, category)? == expected));
    checks.require(id, result.is_ok(), &result)
}

fn snapshot(root: &Path, name: &str, manager: &QuickAccessManager) -> TestResult {
    let directory = root.join(name);
    fs::create_dir(&directory)?;
    for (label, path) in [
        ("recent", DestListManager::recent_files_dest_path()?),
        ("frequent", DestListManager::frequent_folders_dest_path()?),
    ] {
        if path.exists() {
            metadata::verify(&path)?;
            fs::copy(&path, directory.join(format!("{label}.cfb")))?;
        }
    }
    for category in CATEGORIES {
        fs::write(
            directory.join(format!("{category:?}.txt")),
            format!("{:#?}", manager.item_paths(category)),
        )?;
    }
    Ok(())
}

fn constructors(checks: &mut Checks) -> TestResult {
    let default_timeout = Duration::from_secs(10);
    for (id, manager) in [
        ("new", QuickAccessManager::new()),
        ("default", QuickAccessManager::default()),
        ("builder", QuickAccessManager::builder().build()),
        (
            "builder_default",
            QuickAccessManagerBuilder::default().build(),
        ),
    ] {
        checks.check(
            &format!("constructor.{id}"),
            manager.timeout() == default_timeout,
            manager,
        )?;
    }
    let builder = QuickAccessManager::builder().timeout(WAIT);
    let manager = builder.clone().try_timeout(WAIT)?.build();
    checks.check("constructor.timeout", manager.timeout() == WAIT, &manager)?;
    checks.check(
        "constructor.clone",
        manager.clone().timeout() == WAIT,
        &builder,
    )?;
    let zero = QuickAccessManager::builder().try_timeout(Duration::ZERO);
    checks.check(
        "constructor.try_zero",
        matches!(zero, Err(WincentError::InvalidArgument(_))),
        zero,
    )?;
    let panic = std::panic::catch_unwind(|| {
        let _ = QuickAccessManager::builder().timeout(Duration::ZERO);
    });
    checks.check(
        "constructor.zero_panics",
        panic.is_err(),
        "documented panic",
    )?;
    Ok(())
}

fn visibility(checks: &mut Checks, manager: &QuickAccessManager) -> TestResult {
    for target in [
        VisibilityTarget::RecentFiles,
        VisibilityTarget::FrequentFolders,
        VisibilityTarget::StartRecommended,
    ] {
        for visible in [false, true] {
            manager.set_visible(target, visible)?;
            checks.check(
                &format!("visibility.{target:?}.{visible}"),
                manager.is_visible(target)? == visible,
                "configured registry visibility, not rendered UI",
            )?;
        }
    }
    manager.set_visible(VisibilityTarget::StartRecommended, true)?;
    manager.set_visible(VisibilityTarget::RecentFiles, true)?;
    manager.set_visible(VisibilityTarget::FrequentFolders, true)?;
    Ok(())
}

fn invalid_inputs(checks: &mut Checks, manager: &QuickAccessManager, targets: &Path) -> TestResult {
    let missing = targets.join("does-not-exist.txt");
    for (name, path) in [("empty", Path::new("")), ("missing", missing.as_path())] {
        let add = manager.add_item(path);
        let remove = manager.remove_item(path);
        checks.check(
            &format!("errors.add_{name}"),
            matches!(add, Err(WincentError::InvalidPath(_))),
            add,
        )?;
        checks.check(
            &format!("errors.remove_{name}"),
            matches!(remove, Err(WincentError::InvalidPath(_))),
            remove,
        )?;
    }
    for category in CATEGORIES {
        let result = manager.contains_path("", category);
        checks.check(
            &format!("errors.contains_empty.{category:?}"),
            matches!(result, Err(WincentError::InvalidPath(_))),
            result,
        )?;
        checks.check(
            &format!("errors.contains_missing.{category:?}"),
            !manager.contains_path(&missing, category)?,
            &missing,
        )?;
    }
    let status = manager.item_status("");
    checks.check(
        "errors.status_empty",
        matches!(status, Err(WincentError::InvalidPath(_))),
        status,
    )?;
    checks.check(
        "errors.status_missing",
        manager.item_status(&missing)? == QuickAccessStatus::default(),
        &missing,
    )?;
    for (name, directory, category) in [
        ("absent.txt", false, QuickAccess::RecentFiles),
        ("absent-folder", true, QuickAccess::FrequentFolders),
    ] {
        let path = targets.join(name);
        if directory {
            fs::create_dir(&path)?;
        } else {
            fs::write(&path, b"not in Quick Access")?;
        }
        let result = manager.remove_item(&path);
        let correct = matches!(
            &result,
            Err(WincentError::NotInQuickAccess { path: actual, qa_type, .. })
                if Path::new(actual) == path && *qa_type == category
        );
        checks.check(&format!("errors.remove_absent.{name}"), correct, result)?;
    }
    Ok(())
}

fn fixture(
    checks: &mut Checks,
    manager: &QuickAccessManager,
    targets: &Path,
    root: &Path,
    probe: &mut String,
) -> TestResult<(Vec<PathBuf>, Vec<PathBuf>)> {
    let recent_directory = targets.join("Recent fixture");
    fs::create_dir(&recent_directory)?;
    let mut files = Vec::new();
    for index in 0..25 {
        if index == 1 || index == 2 {
            // Native Frequent usage coalesces nearby visits within 30 seconds.
            // See EMPTY_ITEMS_VM_VALIDATION_20261029_CN.md: three distinct files,
            // more than 30 seconds apart, create a visible unpinned parent without CFB edits.
            println!("fixture: waiting 66 seconds for native Frequent usage visit {index}");
            std::thread::sleep(Duration::from_secs(66));
        }
        let path = recent_directory.join(format!("QAM-\u{4e2d}\u{6587}-{index:02}.txt"));
        fs::write(&path, b"native QuickAccessManager fixture")?;
        manager.add_item(&path)?;
        if index == 0 {
            capture_empty_probe(
                root,
                QuickAccess::RecentFiles,
                &DestListManager::recent_files_dest_path()?,
                "first-add",
                probe,
            )?;
        }
        files.push(path);
    }
    let persisted = wait_for(|| {
        let parsed = DestListManager::parse_file(DestListManager::recent_files_dest_path()?)?;
        Ok(files.iter().all(|path| {
            parsed
                .cfb_entries()
                .iter()
                .any(|entry| normalized(entry.path()) == normalized(path))
        }))
    });
    checks.require("fixture.recent_25_persisted", persisted.is_ok(), persisted)?;
    let mut folders = Vec::new();
    for name in ["Pinned folder A", "Pinned \u{4e2d}\u{6587} B"] {
        let path = targets.join(name);
        fs::create_dir(&path)?;
        manager.add_item(&path)?;
        if folders.is_empty() {
            capture_empty_probe(
                root,
                QuickAccess::FrequentFolders,
                &DestListManager::frequent_folders_dest_path()?,
                "first-add",
                probe,
            )?;
        }
        membership(
            checks,
            manager,
            &format!("fixture.{name}"),
            &path,
            QuickAccess::FrequentFolders,
            true,
        )?;
        checks.require(
            &format!("fixture.pinned.{name}"),
            manager
                .item_status(&path)?
                .frequent_folder()
                .is_some_and(|slot| slot.is_pinned()),
            &path,
        )?;
        folders.push(path);
    }
    Ok((files, folders))
}

fn queries(checks: &mut Checks, manager: &QuickAccessManager, root: &Path) -> TestResult {
    let recent = manager.item_paths(QuickAccess::RecentFiles)?;
    let frequent = manager.item_paths(QuickAccess::FrequentFolders)?;
    checks.check(
        "query.category_indexes",
        manager
            .recent_files()?
            .iter()
            .enumerate()
            .all(|(index, item)| item.index() == index)
            && manager
                .frequent_folders()?
                .iter()
                .enumerate()
                .all(|(index, item)| item.index() == index),
        "each category starts at index zero",
    )?;
    checks.check(
        "query.recent_items_not_pinned",
        manager.recent_files()?.iter().all(|item| !item.is_pinned()),
        "Recent Files items never report pinned",
    )?;
    for category in [QuickAccess::RecentFiles, QuickAccess::FrequentFolders] {
        let items = manager.item_paths(category)?;
        for keyword in ["QaM", "", "no-such-wincent-keyword-999999"] {
            let expected: Vec<_> = items
                .iter()
                .filter(|item| {
                    item.to_string_lossy()
                        .to_lowercase()
                        .contains(&keyword.to_lowercase())
                })
                .cloned()
                .collect();
            checks.check(
                &format!("query.find.{category:?}.{keyword}"),
                manager.find_items_containing(keyword, category)? == expected,
                &expected,
            )?;
            checks.check(
                &format!("query.keyword.{category:?}.{keyword}"),
                manager.contains_keyword(keyword, category)? == !expected.is_empty(),
                &expected,
            )?;
        }
    }
    for (category, actual) in [
        (QuickAccess::RecentFiles, &recent),
        (QuickAccess::FrequentFolders, &frequent),
    ] {
        // This is an independent live COM enumeration, not another DestList query.
        let mut last = String::new();
        let oracle = wait_for(|| {
            let items = shell::query(category)?;
            last = items.join("\n");
            Ok(same_paths(actual, &items))
        });
        fs::write(root.join(format!("shell-{category:?}.txt")), &last)?;
        checks.require(
            &format!("query.shell_order.{category:?}"),
            oracle.is_ok(),
            (oracle, actual, last),
        )?;
    }
    for (category, file, visible) in [
        (
            QuickAccess::RecentFiles,
            DestListManager::recent_files_dest_path()?,
            &recent,
        ),
        (
            QuickAccess::FrequentFolders,
            DestListManager::frequent_folders_dest_path()?,
            &frequent,
        ),
    ] {
        let parsed = DestListManager::parse_file(file)?;
        fs::write(
            root.join(format!("raw-{category:?}.txt")),
            format!("{:#?}", parsed.dest_list()),
        )?;
        for (index, entry) in parsed.cfb_entries().iter().enumerate() {
            let expected = visible
                .iter()
                .position(|item| normalized(item) == normalized(entry.path()));
            let status = manager.item_status(entry.path())?;
            let (position, pinned) = if category == QuickAccess::RecentFiles {
                (status.recent_file(), true)
            } else {
                (
                    status.frequent_folder().map(|slot| slot.position()),
                    status
                        .frequent_folder()
                        .is_none_or(|slot| slot.is_pinned() == entry.is_pinned()),
                )
            };
            checks.check(
                &format!("status.raw.{category:?}.{index}"),
                position == expected && pinned,
                (entry.path(), expected, status),
            )?;
        }
    }
    checks.check(
        "query.recent_window",
        recent.len() == DEFAULT_RECENT_FILES_RESULT_LIMIT,
        (
            "25 native fixtures; validate current library window against live Shell",
            recent.len(),
        ),
    )?;
    Ok(())
}

fn path_and_duplicate_checks(
    checks: &mut Checks,
    manager: &QuickAccessManager,
    path: &Path,
    category: QuickAccess,
) -> TestResult {
    let text = path.to_string_lossy();
    let status = manager.item_status(path)?;
    let mut variants = vec![
        text.to_uppercase(),
        text.replace('\\', "/"),
        path.canonicalize()?.to_string_lossy().into_owned(),
    ];
    if path.is_dir() {
        variants.push(format!("{text}\\"));
        variants.push(format!("{text}\\."));
    }
    for (index, variant) in variants.iter().enumerate() {
        checks.check(
            &format!("path.variant.{category:?}.{index}"),
            manager.contains_path(variant, category)? && manager.item_status(variant)? == status,
            variant,
        )?;
    }
    checks.check(
        &format!("path.not_substring.{category:?}"),
        !manager.contains_path("QAM", category)?,
        "exact membership is not keyword matching",
    )?;
    let duplicate = manager.add_item(&variants[0]);
    checks.check(
        &format!("errors.duplicate.{category:?}"),
        matches!(&duplicate, Err(WincentError::AlreadyExists { qa_type, .. })
            if *qa_type == category),
        duplicate,
    )?;
    checks.check(
        &format!("status.lists.{category:?}"),
        status.lists() == Some(category),
        status,
    )?;
    Ok(())
}

fn lock_checks(
    checks: &mut Checks,
    manager: &QuickAccessManager,
    root: &Path,
    file: &Path,
    folder: &Path,
) -> TestResult {
    let probe_file = root.join("targets").join("lock-probe.txt");
    let probe_folder = root.join("targets").join("lock-probe-folder");
    fs::write(&probe_file, b"blocked add")?;
    fs::create_dir(&probe_folder)?;
    for category in CATEGORIES {
        manager.lock(category)?;
        let clone = manager.clone();
        let repeated = clone.lock(QuickAccess::All);
        checks.check(
            &format!("lock.clone_already_locked.{category:?}"),
            matches!(repeated, Err(WincentError::ManagerAlreadyLocked)),
            repeated,
        )?;
        checks.check(
            &format!("lock.query_allowed.{category:?}"),
            manager.contains_path(file, QuickAccess::RecentFiles)?
                && clone.contains_path(folder, QuickAccess::FrequentFolders)?,
            "queries remain available while locked",
        )?;
        let other = QuickAccessManager::new();
        let add = other.add_item(&probe_file);
        checks.check(
            &format!("lock.add_file.{category:?}"),
            matches!(add, Err(WincentError::QuickAccessLocked { .. })),
            add,
        )?;
        let target = if category == QuickAccess::FrequentFolders {
            folder
        } else {
            file
        };
        let remove = other.remove_item(target);
        checks.check(
            &format!("lock.remove.{category:?}"),
            matches!(remove, Err(WincentError::QuickAccessLocked { .. })),
            remove,
        )?;
        if category != QuickAccess::All {
            let item = category_items(manager, category)?
                .into_iter()
                .find(|item| normalized(item.path()) == normalized(target))
                .ok_or("locked target missing from category query")?;
            let item_remove = item.remove();
            checks.check(
                &format!("lock.item_remove.{category:?}"),
                matches!(item_remove, Err(WincentError::QuickAccessLocked { .. })),
                item_remove,
            )?;
        }
        for clear in CATEGORIES
            .into_iter()
            .filter(|clear| *clear == category || *clear == QuickAccess::All)
        {
            let result = other.clear(clear);
            checks.check(
                &format!("lock.clear.{category:?}.{clear:?}"),
                matches!(result, Err(WincentError::QuickAccessLocked { .. })),
                result,
            )?;
        }
        if category == QuickAccess::RecentFiles {
            // Frequent clearing also removes Recent shortcuts, so a Recent
            // lock must block it before any category is cleared.
            let result = other.clear(QuickAccess::FrequentFolders);
            checks.check(
                "lock.clear_cross.RecentFiles_blocks_FrequentFolders",
                matches!(result, Err(WincentError::QuickAccessLocked { .. })),
                result,
            )?;
        }
        if category != QuickAccess::RecentFiles {
            let add = other.add_item(&probe_folder);
            checks.check(
                &format!("lock.add_folder.{category:?}"),
                matches!(add, Err(WincentError::QuickAccessLocked { .. })),
                add,
            )?;
        }
        let backing = if category == QuickAccess::FrequentFolders {
            DestListManager::frequent_folders_dest_path()?
        } else {
            DestListManager::recent_files_dest_path()?
        };
        let write = OpenOptions::new().write(true).open(backing);
        checks.check(
            &format!("lock.backing_write_denied.{category:?}"),
            write.as_ref().err().and_then(std::io::Error::raw_os_error) == Some(32),
            write,
        )?;
        let log = File::create(root.join(format!("lock-child-{category:?}.log")))?;
        let mut child = Command::new(env::current_exe()?)
            .args([
                "--ignored",
                "--exact",
                "quick_access_manager_diagnostics::lock_probe",
                "--nocapture",
            ])
            .env("WINCENT_QAM_LOCK", format!("{category:?}"))
            .stdout(Stdio::from(log.try_clone()?))
            .stderr(Stdio::from(log))
            .spawn()?;
        let start = Instant::now();
        let child_ok = loop {
            if let Some(status) = child.try_wait()? {
                break status.success();
            }
            if start.elapsed() >= WAIT {
                child.kill()?;
                child.wait()?;
                break false;
            }
            std::thread::sleep(Duration::from_millis(100));
        };
        checks.require(
            &format!("lock.cross_process.{category:?}"),
            child_ok,
            "separate process must reject overlapping mutation",
        )?;
        let unlocked = clone.unlock_and_cleanup()?;
        checks.check(
            &format!("lock.unlock.{category:?}"),
            unlocked
                .cleaned_shortcuts()
                .iter()
                .all(|path| !path.exists())
                && unlocked.is_complete(),
            unlocked,
        )?;
        let again = manager.unlock();
        checks.check(
            &format!("lock.double_unlock.{category:?}"),
            matches!(again, Err(WincentError::ManagerNotLocked)),
            again,
        )?;
    }
    let owner = QuickAccessManager::new();
    owner.lock(QuickAccess::RecentFiles)?;
    let survivor = owner.clone();
    drop(owner);
    let blocked = manager.add_item(&probe_file);
    checks.check(
        "lock.clone_retains_lock",
        matches!(blocked, Err(WincentError::QuickAccessLocked { .. })),
        blocked,
    )?;
    let separate = QuickAccessManager::new();
    separate.lock(QuickAccess::FrequentFolders)?;
    checks.check("lock.disjoint_categories", true, "independent managers")?;
    separate.unlock()?;
    drop(survivor);
    manager.lock(QuickAccess::All)?;
    let recent = DestListManager::recent_files_dest_path()?;
    let recent_dir = recent
        .parent()
        .and_then(Path::parent)
        .ok_or("Recent parent")?;
    let link = recent_dir.join(format!("wincent-qam-{}.lnk", std::process::id()));
    // A new shortcut need not be a valid Shell link: unlock tracks new .lnk paths.
    fs::write(&link, b"VM-only unlock path tracking fixture")?;
    let links = manager.unlock_and_cleanup()?;
    checks.check(
        "lock.last_clone_drop_releases_and_unlock_reports_links",
        links.cleaned_shortcuts().iter().any(|value| value == &link)
            && links.is_complete()
            && !link.exists(),
        links,
    )?;
    Ok(())
}

fn mutations_and_clear(
    checks: &mut Checks,
    manager: &QuickAccessManager,
    root: &Path,
) -> TestResult {
    manager.clear(QuickAccess::All)?;
    let targets = root.join("targets");
    let file = targets.join("mutation \u{6587}\u{4ef6}.txt");
    let folder = targets.join("mutation \u{76ee}\u{5f55}");
    fs::write(&file, b"native mutation round trip")?;
    fs::create_dir(&folder)?;
    for (path, category) in [
        (&file, QuickAccess::RecentFiles),
        (&folder, QuickAccess::FrequentFolders),
    ] {
        manager.add_item(path)?;
        membership(
            checks,
            manager,
            &format!("mutation.add.{category:?}"),
            path,
            category,
            true,
        )?;
        manager.refresh()?;
        checks.check(
            &format!("refresh.populated.{category:?}"),
            true,
            "API returned Ok",
        )?;
        let item = category_items(manager, category)?
            .into_iter()
            .find(|item| normalized(item.path()) == normalized(path))
            .ok_or("new item missing from category query")?;
        item.remove()?;
        membership(
            checks,
            manager,
            &format!("mutation.remove.{category:?}"),
            path,
            category,
            false,
        )?;
        let status = manager.item_status(path)?;
        checks.check(
            &format!("mutation.status_removed.{category:?}"),
            status.lists().is_none(),
            status,
        )?;
        let repeated = manager.remove_item(path);
        checks.check(
            &format!("mutation.remove_again.{category:?}"),
            matches!(repeated, Err(WincentError::NotInQuickAccess { .. })),
            repeated,
        )?;
    }
    // Each clear category starts with populated file AND folder fixtures.
    for clear in CATEGORIES {
        // A removed Recent path may remain blocked in Shell's cached state.
        // Independent cases must not reuse that path, even after clearing history.
        let file = targets.join(format!("clear-{clear:?}.txt"));
        let folder = targets.join(format!("clear-{clear:?}-folder"));
        fs::write(&file, b"fresh clear fixture")?;
        fs::create_dir(&folder)?;
        manager.clear(QuickAccess::All)?;
        manager.add_item(&file)?;
        manager.add_item(&folder)?;
        membership(
            checks,
            manager,
            &format!("clear.seed_file.{clear:?}"),
            &file,
            QuickAccess::RecentFiles,
            true,
        )?;
        membership(
            checks,
            manager,
            &format!("clear.seed_folder.{clear:?}"),
            &folder,
            QuickAccess::FrequentFolders,
            true,
        )?;
        checks.require(
            &format!("clear.seed_folder_pinned.{clear:?}"),
            manager
                .item_status(&folder)?
                .frequent_folder()
                .is_some_and(FrequentFolderSlot::is_pinned),
            &folder,
        )?;
        std::thread::sleep(Duration::from_secs(1));
        manager.clear(clear)?;
        let mut last_status = (false, false);
        let cleared = wait_for(|| {
            let file_visible = manager.item_status(&file)?.recent_file().is_some();
            let folder_visible = manager.item_status(&folder)?.frequent_folder().is_some();
            last_status = (file_visible, folder_visible);
            Ok(file_visible == (clear == QuickAccess::FrequentFolders) && folder_visible)
        });
        checks.require(
            &format!("clear.scoped_status.{clear:?}"),
            cleared.is_ok(),
            (cleared, last_status),
        )?;
        for (path, category, expected) in [
            (
                &file,
                QuickAccess::RecentFiles,
                clear == QuickAccess::FrequentFolders,
            ),
            (&folder, QuickAccess::FrequentFolders, true),
        ] {
            let oracle = wait_for(|| {
                let items = shell::query(category)?;
                Ok(items
                    .iter()
                    .any(|item| normalized(item) == normalized(path))
                    == expected)
            });
            checks.require(
                &format!("clear.shell.{clear:?}.{category:?}"),
                oracle.is_ok(),
                oracle,
            )?;
        }
        manager.clear(clear)?;
        checks.check(
            &format!("clear.repeat.{clear:?}"),
            true,
            "idempotent API result",
        )?;
    }
    manager.refresh()?;
    checks.check(
        "refresh.empty",
        true,
        "API returned Ok, not pixel-level proof",
    )?;
    snapshot(root, "after-clear", manager)?;
    Ok(())
}

fn explorer_process_ids() -> TestResult<String> {
    let output = Command::new("powershell.exe")
        .args([
            "-NoProfile",
            "-Command",
            "(Get-Process explorer -ErrorAction SilentlyContinue | Sort-Object Id | ForEach-Object { $_.Id }) -join ','",
        ])
        .output()?;
    Ok(String::from_utf8_lossy(&output.stdout).trim().to_string())
}

fn restart_explorer() -> TestResult {
    let before = explorer_process_ids()?;
    let status = Command::new("taskkill")
        .args(["/F", "/IM", "explorer.exe"])
        .stdout(Stdio::null())
        .stderr(Stdio::null())
        .status()?;
    std::thread::sleep(Duration::from_secs(2));
    let mut after_kill = explorer_process_ids()?;
    for _ in 0..20 {
        if after_kill.is_empty() {
            break;
        }
        std::thread::sleep(Duration::from_millis(500));
        after_kill = explorer_process_ids()?;
    }
    let explorer = PathBuf::from(env::var("WINDIR")?).join("explorer.exe");
    Command::new(explorer).spawn()?;
    std::thread::sleep(Duration::from_secs(5));
    let after_start = explorer_process_ids()?;
    eprintln!(
        "parser restart explorer: before={before:?} taskkill={status:?} after_kill={after_kill:?} after_start={after_start:?}"
    );
    if !after_kill.is_empty() || after_start.is_empty() || after_start == before {
        return Err(format!(
            "Explorer restart did not replace the shell process: before={before}, after_kill={after_kill}, after_start={after_start}"
        )
        .into());
    }
    Ok(())
}

fn destlist_parser_checks(
    checks: &mut Checks,
    manager: &QuickAccessManager,
    root: &Path,
) -> TestResult {
    let direct = DestListManager::new();
    let mut fixture_folders = Vec::new();
    for index in 0..4 {
        let extra = root
            .join("targets")
            .join(format!("parser-zero-score-extra-{index}"));
        fs::create_dir(&extra)?;
        direct.add_frequent_folder(&extra)?;
        fixture_folders.push(extra);
    }
    let folder = root.join("targets").join("parser-zero-score");
    fs::create_dir(&folder)?;
    fixture_folders.push(folder.clone());

    let added = direct.add_frequent_folder(&folder)?;
    manager.refresh()?;
    checks.require(
        "parser.fixture.add_frequent",
        !added.is_pinned()
            && added.rank() == 0
            && added.count() == 3
            && added.score() == 3.0
            && added.checksum_valid(),
        (
            added.rank(),
            added.count(),
            added.score(),
            added.checksum_valid(),
        ),
    )?;
    let folder_normalized = normalized(&folder);
    let baseline_visible = wait_for(|| {
        let shell_paths = shell::query(QuickAccess::FrequentFolders)?;
        let ui_entries = direct.ui_entries(QuickAccess::FrequentFolders)?;
        Ok(shell_paths
            .iter()
            .any(|path| normalized(path) == folder_normalized)
            && ui_entries
                .iter()
                .any(|entry| normalized(entry.path()) == folder_normalized))
    });
    checks.require(
        "parser.zero_score.baseline_visible",
        baseline_visible.is_ok(),
        baseline_visible,
    )?;
    let frequent_path = DestListManager::frequent_folders_dest_path()?;
    let parsed_visible = DestListManager::parse_file(&frequent_path)?;
    checks.require(
        "parser.raw.integrity",
        parsed_visible.dest_list().declared_entry_count() == parsed_visible.cfb_entries().len()
            && parsed_visible
                .cfb_entries()
                .iter()
                .all(DestListEntry::checksum_valid),
        (
            parsed_visible.dest_list().declared_entry_count(),
            parsed_visible.cfb_entries().len(),
        ),
    )?;
    fs::copy(&frequent_path, root.join("parser-zero-score-visible.cfb"))?;

    let zeroed = direct.update_item(
        &folder,
        QuickAccess::FrequentFolders,
        DestListItemUpdate::new().with_score(0.0),
    )?;
    restart_explorer()?;
    checks.require(
        "parser.zero_score.update",
        zeroed.score() == 0.0 && zeroed.checksum_valid(),
        (zeroed.score(), zeroed.checksum_valid()),
    )?;
    let parsed_zero = DestListManager::parse_file(&frequent_path)?;
    let raw_zero = parsed_zero
        .cfb_entries()
        .iter()
        .find(|entry| normalized(entry.path()) == folder_normalized);
    checks.require(
        "parser.zero_score.raw_entry_present",
        raw_zero.is_some_and(|entry| {
            entry.score() == 0.0 && entry.count() == 3 && entry.checksum_valid()
        }),
        raw_zero.map(|entry| (entry.score(), entry.count(), entry.checksum_valid())),
    )?;
    checks.require(
        "parser.zero_score.rule_filtered",
        !parsed_zero
            .rule_entries()
            .iter()
            .any(|entry| normalized(entry.path()) == folder_normalized),
        parsed_zero
            .rule_entries()
            .iter()
            .map(|entry| entry.path().to_string())
            .collect::<Vec<_>>(),
    )?;
    checks.require(
        "parser.zero_score.ui_filtered",
        !direct
            .ui_entries(QuickAccess::FrequentFolders)?
            .iter()
            .any(|entry| normalized(entry.path()) == folder_normalized),
        "ui entries must exclude zero-score unpinned Frequent entry",
    )?;
    fs::copy(&frequent_path, root.join("parser-zero-score-zero.cfb"))?;
    let shell_hidden = wait_for(|| {
        let shell_paths = shell::query(QuickAccess::FrequentFolders)?;
        Ok(!shell_paths
            .iter()
            .any(|path| normalized(path) == folder_normalized))
    });
    checks.require(
        "parser.zero_score.shell_filtered",
        shell_hidden.is_ok(),
        shell_hidden,
    )?;

    // Free one normal slot: the zero-score entry must reappear and fill the
    // remaining slot in both the parser projection and the Shell oracle.
    direct.remove_entry(&fixture_folders[0], QuickAccess::FrequentFolders)?;
    restart_explorer()?;
    let parsed_refill = DestListManager::parse_file(&frequent_path)?;
    checks.require(
        "parser.zero_score.refill_rule",
        parsed_refill
            .rule_entries()
            .iter()
            .any(|entry| normalized(entry.path()) == folder_normalized),
        parsed_refill
            .rule_entries()
            .iter()
            .map(|entry| entry.path().to_string())
            .collect::<Vec<_>>(),
    )?;
    checks.require(
        "parser.zero_score.refill_ui",
        direct
            .ui_entries(QuickAccess::FrequentFolders)?
            .iter()
            .any(|entry| normalized(entry.path()) == folder_normalized),
        "zero-score entry must fill an unfilled Frequent slot",
    )?;
    let shell_refilled = wait_for(|| {
        let shell_paths = shell::query(QuickAccess::FrequentFolders)?;
        Ok(shell_paths
            .iter()
            .any(|path| normalized(path) == folder_normalized))
    });
    checks.require(
        "parser.zero_score.refill_shell",
        shell_refilled.is_ok(),
        shell_refilled,
    )?;
    fs::copy(&frequent_path, root.join("parser-zero-score-refill.cfb"))?;

    let restored = direct.update_item(
        &folder,
        QuickAccess::FrequentFolders,
        DestListItemUpdate::new().with_score(3.0),
    )?;
    restart_explorer()?;
    checks.require(
        "parser.zero_score.restore_update",
        restored.score() == 3.0,
        restored.score(),
    )?;
    let restored_visible = wait_for(|| {
        let shell_paths = shell::query(QuickAccess::FrequentFolders)?;
        let ui_entries = direct.ui_entries(QuickAccess::FrequentFolders)?;
        Ok(shell_paths
            .iter()
            .any(|path| normalized(path) == folder_normalized)
            && ui_entries
                .iter()
                .any(|entry| normalized(entry.path()) == folder_normalized))
    });
    checks.require(
        "parser.zero_score.restored_visible",
        restored_visible.is_ok(),
        restored_visible,
    )?;
    fs::copy(&frequent_path, root.join("parser-zero-score-restored.cfb"))?;
    Ok(())
}

fn smoke_suite(checks: &mut Checks, root: &Path) -> TestResult {
    constructors(checks)?;
    let manager = QuickAccessManager::builder().try_timeout(WAIT)?.build();
    visibility(checks, &manager)?;

    let targets = root.join("targets");
    fs::create_dir(&targets)?;
    invalid_inputs(checks, &manager, &targets)?;

    let recent = manager.recent_files()?;
    checks.check(
        "smoke.recent_indexes",
        recent
            .iter()
            .enumerate()
            .all(|(index, item)| item.index() == index),
        recent.len(),
    )?;
    checks.check(
        "smoke.recent_not_pinned",
        recent.iter().all(|item| !item.is_pinned()),
        "Recent Files items never report pinned",
    )?;
    let frequent = manager.frequent_folders()?;
    checks.check(
        "smoke.frequent_indexes",
        frequent
            .iter()
            .enumerate()
            .all(|(index, item)| item.index() == index),
        frequent.len(),
    )?;

    let destlist = DestListManager::new();
    for category in [QuickAccess::RecentFiles, QuickAccess::FrequentFolders] {
        let backing = match category {
            QuickAccess::RecentFiles => DestListManager::recent_files_dest_path()?,
            QuickAccess::FrequentFolders => DestListManager::frequent_folders_dest_path()?,
            QuickAccess::All => unreachable!(),
        };
        if backing.exists() {
            let integrity = metadata::verify(&backing);
            checks.require(
                &format!("smoke.destlist_integrity.{category:?}"),
                integrity.is_ok(),
                integrity,
            )?;
        }
        let entries = destlist.ui_entries(category)?;
        checks.check(
            &format!("smoke.destlist_read.{category:?}"),
            entries.iter().all(DestListEntry::checksum_valid),
            entries.len(),
        )?;
    }
    Ok(())
}

fn recent_remove_readd_semantics(
    checks: &mut Checks,
    manager: &QuickAccessManager,
    root: &Path,
) -> TestResult {
    let path = root.join("targets").join("api-recent-remove-readd.txt");
    fs::write(&path, b"native logical remove/readd probe")?;
    let path_string = path.to_string_lossy().into_owned();
    manager.add_item(&path)?;
    let added = wait_for(|| {
        Ok(manager
            .recent_files()?
            .iter()
            .any(|item| normalized(item.path()) == normalized(&path)))
    });
    checks.require("recent_readd.added_visible", added.is_ok(), &added)?;
    let added_fields = recent_entry_summary(&path_string)?;

    manager.remove_item(&path)?;
    let removed_ui = wait_for(|| {
        Ok(!manager
            .recent_files()?
            .iter()
            .any(|item| normalized(item.path()) == normalized(&path)))
    });
    checks.require(
        "recent_readd.removed_from_ui",
        removed_ui.is_ok(),
        &removed_ui,
    )?;
    let tombstone = wait_until(
        || {
            Ok(recent_entry_summary(&path_string)?.is_some_and(|fields| {
                fields.contains("count=0")
                    && fields.contains("score=00000000")
                    && fields.contains("hide=Some(1)")
            }))
        },
        Duration::from_secs(WAIT.as_secs()),
    )?;
    let removed_fields = recent_entry_summary(&path_string)?;
    checks.require(
        "recent_readd.remove_is_logical_tombstone",
        tombstone && removed_fields.is_some(),
        &removed_fields,
    )?;

    manager.add_item(&path)?;
    std::thread::sleep(Duration::from_secs(2));
    let readded_fields = recent_entry_summary(&path_string)?;
    let visible_after_readd = manager
        .recent_files()?
        .iter()
        .any(|item| normalized(item.path()) == normalized(&path));
    checks.check(
        "recent_readd.readd_keeps_tombstone_and_hidden",
        readded_fields == removed_fields && !visible_after_readd,
        (
            added_fields,
            removed_fields,
            readded_fields,
            visible_after_readd,
        ),
    )?;
    Ok(())
}

fn api_suite(checks: &mut Checks, root: &Path) -> TestResult {
    constructors(checks)?;
    let manager = QuickAccessManager::builder().try_timeout(WAIT)?.build();
    visibility(checks, &manager)?;

    let targets = root.join("targets");
    fs::create_dir(&targets)?;
    invalid_inputs(checks, &manager, &targets)?;
    mutations_and_clear(checks, &manager, root)?;
    recent_remove_readd_semantics(checks, &manager, root)?;
    Ok(())
}

fn run_guarded_suite<F>(body: F) -> TestResult
where
    F: FnOnce(&mut Checks, &Path) -> TestResult,
{
    let root = guarded_root()?;
    let mut checks = Checks::new(&root)?;
    let result =
        std::panic::catch_unwind(std::panic::AssertUnwindSafe(|| body(&mut checks, &root)));
    let completed = matches!(&result, Ok(Ok(())));
    checks.check("suite.completed", completed, &result)?;
    if checks.failures != 0 {
        return Err(format!("{} / {} checks failed", checks.failures, checks.count).into());
    }
    Ok(())
}

fn suite(checks: &mut Checks, root: &Path) -> TestResult {
    constructors(checks)?;
    let manager = QuickAccessManager::builder().try_timeout(WAIT)?.build();
    visibility(checks, &manager)?;
    manager.clear(QuickAccess::All)?;
    let mut probe = String::from("category\tstage\tbytes\tmodified_ns\tstreams\tentries\n");
    let files = [
        (
            QuickAccess::RecentFiles,
            DestListManager::recent_files_dest_path()?,
        ),
        (
            QuickAccess::FrequentFolders,
            DestListManager::frequent_folders_dest_path()?,
        ),
    ];
    for stage in ["immediate", "idle", "shell", "shell-idle"] {
        if stage == "idle" || stage == "shell-idle" {
            std::thread::sleep(Duration::from_secs(3));
        }
        if stage == "shell" {
            for (category, _) in &files {
                fs::write(
                    root.join(format!("probe-suite-{category:?}-shell.txt")),
                    shell::query(*category)?.join("\n"),
                )?;
            }
        }
        for (category, file) in &files {
            capture_empty_probe(root, *category, file, stage, &mut probe)?;
        }
    }
    let targets = root.join("targets");
    fs::create_dir(&targets)?;
    let (files, folders) = fixture(checks, &manager, &targets, root, &mut probe)?;
    fs::write(root.join("empty-suite-probe.tsv"), probe)?;
    invalid_inputs(checks, &manager, &targets)?;
    queries(checks, &manager, root)?;
    snapshot(root, "fixture", &manager)?;
    let visible_file = files.last().ok_or("no fixture files")?;
    path_and_duplicate_checks(checks, &manager, visible_file, QuickAccess::RecentFiles)?;
    path_and_duplicate_checks(checks, &manager, &folders[0], QuickAccess::FrequentFolders)?;
    lock_checks(checks, &manager, root, visible_file, &folders[0])?;
    // Native file visits also exercise the unpinned parent-folder remove path.
    let parent = visible_file.parent().ok_or("fixture parent")?;
    let unpinned = wait_for(|| {
        Ok(manager
            .item_status(parent)?
            .frequent_folder()
            .is_some_and(|slot| !slot.is_pinned()))
    });
    checks.require("fixture.native_unpinned_parent", unpinned.is_ok(), unpinned)?;
    manager.remove_item(parent)?;
    membership(
        checks,
        &manager,
        "mutation.remove_unpinned",
        parent,
        QuickAccess::FrequentFolders,
        false,
    )?;
    mutations_and_clear(checks, &manager, root)?;
    destlist_parser_checks(checks, &manager, root)?;
    Ok(())
}

#[test]
#[ignore = "VM-only non-destructive smoke suite; use the dedicated PowerShell VM runner"]
fn quick_access_manager_smoke() -> TestResult {
    run_guarded_suite(smoke_suite)
}

#[test]
#[ignore = "VM-only API subset suite; use the dedicated PowerShell VM runner"]
fn quick_access_manager_api() -> TestResult {
    run_guarded_suite(api_suite)
}

#[test]
#[ignore = "destructive VM-only suite; use the dedicated PowerShell VM runner"]
fn quick_access_manager() -> TestResult {
    run_guarded_suite(suite)
}

#[test]
#[ignore = "VM-only child process used by quick_access_manager"]
fn lock_probe() -> TestResult {
    let root = guarded_root()?;
    let category = match env::var("WINCENT_QAM_LOCK")?.as_str() {
        "RecentFiles" => QuickAccess::RecentFiles,
        "FrequentFolders" => QuickAccess::FrequentFolders,
        "All" => QuickAccess::All,
        other => return Err(format!("unknown lock probe category: {other}").into()),
    };
    let manager = QuickAccessManager::new();
    for result in [
        manager.add_item(root.join("targets").join("lock-probe.txt")),
        manager.clear(category),
        manager.clear(QuickAccess::All),
    ] {
        if !matches!(result, Err(WincentError::QuickAccessLocked { .. })) {
            return Err(format!("cross-process lock not enforced: {result:?}").into());
        }
    }
    Ok(())
}

#[derive(Debug, Clone)]
struct ExperimentEntrySnapshot {
    normalized_path: String,
    path: String,
    raw_path: String,
    entry_id: u64,
    stream_name: String,
    pin_status: i32,
    pin_order: Option<i32>,
    rank: i32,
    count: u32,
    score_bits: u32,
    last_access_filetime: Option<u64>,
    checksum_valid: bool,
    hide: Option<u32>,
    sps_size: Option<u32>,
    stream_present: bool,
    stream_len: Option<usize>,
    stream_md5: Option<String>,
}

#[derive(Debug, Clone, PartialEq, Eq)]
struct ExperimentHeaderSnapshot {
    version: u32,
    declared_entry_count: usize,
    pinned_entry_count: u32,
    header_counter_raw: u32,
    last_entry_id: u64,
    last_entry_number: u32,
    add_delete_action_count: u64,
    diagnostic_count: usize,
}

#[derive(Debug, Clone, PartialEq, Eq)]
struct ExperimentStreamSnapshot {
    name: String,
    len: usize,
    md5: String,
}

#[derive(Debug, Clone, PartialEq, Eq)]
struct ExperimentUiSnapshot {
    normalized_path: String,
    pinned: bool,
}

#[derive(Debug, Clone, PartialEq, Eq)]
struct ExperimentLinkSnapshot {
    relative: String,
    len: u64,
    md5: String,
}

#[derive(Debug, Clone)]
struct ExperimentCategorySnapshot {
    file_len: usize,
    file_md5: String,
    directory_types: Vec<u8>,
    header: ExperimentHeaderSnapshot,
    entries: Vec<ExperimentEntrySnapshot>,
    streams: Vec<ExperimentStreamSnapshot>,
    dlm_ui: Vec<ExperimentUiSnapshot>,
    qam_ui: Vec<ExperimentUiSnapshot>,
}

#[derive(Debug, Clone)]
struct ExperimentStepSnapshot {
    recent: ExperimentCategorySnapshot,
    frequent: ExperimentCategorySnapshot,
    links: Vec<ExperimentLinkSnapshot>,
}

#[derive(Debug, Clone)]
struct ExperimentOperationRecord {
    step: String,
    operation: String,
    target: String,
    ok: bool,
    outcome: String,
    detail: String,
}

struct ExperimentFiles {
    snapshot_files: File,
    snapshot_headers: File,
    snapshot_entries: File,
    snapshot_streams: File,
    snapshot_ui: File,
    snapshot_links: File,
}

fn write_tsv_row(file: &mut File, fields: &[String]) -> TestResult<()> {
    let cleaned: Vec<String> = fields
        .iter()
        .map(|field| field.replace(['\t', '\r', '\n'], " "))
        .collect();
    writeln!(file, "{}", cleaned.join("\t"))?;
    Ok(())
}

impl ExperimentFiles {
    fn new(root: &Path) -> TestResult<Self> {
        let directory = root.join("comparison");
        fs::create_dir_all(&directory)?;
        let mut snapshot_files = File::create(directory.join("snapshot-files.tsv"))?;
        writeln!(
            snapshot_files,
            "manager\tstep\tcategory\tfile_len\tfile_md5\tstream_count\tdir_entries\tdir_types"
        )?;
        let mut snapshot_headers = File::create(directory.join("snapshot-headers.tsv"))?;
        writeln!(
            snapshot_headers,
            "manager\tstep\tcategory\tversion\tdeclared\tpinned\tcounter_raw\tlast_entry_id\tlast_entry_number\taction_count\tdiagnostics"
        )?;
        let mut snapshot_entries = File::create(directory.join("snapshot-entries.tsv"))?;
        writeln!(
            snapshot_entries,
            "manager\tstep\tcategory\tindex\tentry_id\tstream_name\tnormalized_path\tpath\traw_path\tpin_status\tpin_order\trank\tcount\tscore_bits\tlast_access_filetime\tchecksum_valid\thide\tsps_size\tstream_present\tstream_len\tstream_md5"
        )?;
        let mut snapshot_streams = File::create(directory.join("snapshot-streams.tsv"))?;
        writeln!(
            snapshot_streams,
            "manager\tstep\tcategory\tstream_name\tstream_len\tstream_md5"
        )?;
        let mut snapshot_ui = File::create(directory.join("snapshot-ui.tsv"))?;
        writeln!(
            snapshot_ui,
            "manager\tstep\tcategory\tsource\tindex\tnormalized_path\tpinned"
        )?;
        let mut snapshot_links = File::create(directory.join("snapshot-links.tsv"))?;
        writeln!(snapshot_links, "manager\tstep\trelative_path\tlen\tmd5")?;
        Ok(Self {
            snapshot_files,
            snapshot_headers,
            snapshot_entries,
            snapshot_streams,
            snapshot_ui,
            snapshot_links,
        })
    }
}

fn explorer_process_count() -> TestResult<usize> {
    let output = Command::new("powershell.exe")
        .args([
            "-NoProfile",
            "-Command",
            "(Get-Process explorer -ErrorAction SilentlyContinue | Measure-Object).Count",
        ])
        .output()?;
    Ok(String::from_utf8_lossy(&output.stdout)
        .trim()
        .parse()
        .unwrap_or(0))
}

fn stop_explorer_processes() -> TestResult<()> {
    // Windows may auto-restart the shell immediately after a forced kill, so do
    // not require the process count to remain zero; kill twice with a short
    // dwell and let callers retry file operations if a new shell is starting.
    for _ in 0..2 {
        let _ = Command::new("powershell.exe")
            .args([
                "-NoProfile",
                "-Command",
                "Get-Process explorer -ErrorAction SilentlyContinue | Stop-Process -Force",
            ])
            .stdout(Stdio::null())
            .stderr(Stdio::null())
            .status();
        let _ = Command::new("taskkill")
            .args(["/F", "/IM", "explorer.exe"])
            .stdout(Stdio::null())
            .stderr(Stdio::null())
            .status();
        std::thread::sleep(Duration::from_millis(700));
    }
    Ok(())
}

fn start_explorer_process() -> TestResult<()> {
    let explorer = PathBuf::from(env::var("WINDIR")?).join("explorer.exe");
    // Explorer outlives this test. Do not let it keep the runner's log open.
    Command::new(explorer)
        .stdin(Stdio::null())
        .stdout(Stdio::null())
        .stderr(Stdio::null())
        .spawn()?;
    let deadline = Instant::now() + Duration::from_secs(60);
    loop {
        if explorer_process_count()? > 0
            && shell::query(QuickAccess::RecentFiles).is_ok()
            && shell::query(QuickAccess::FrequentFolders).is_ok()
        {
            std::thread::sleep(Duration::from_secs(1));
            return Ok(());
        }
        if Instant::now() >= deadline {
            return Err("Explorer/Shell oracle did not become ready within 60s".into());
        }
        std::thread::sleep(Duration::from_millis(500));
    }
}

fn copy_directory_contents(source: &Path, destination: &Path) -> TestResult<()> {
    fs::create_dir_all(destination)?;
    for entry in fs::read_dir(source)? {
        let entry = entry?;
        let file_type = entry.file_type()?;
        if file_type.is_symlink() {
            return Err(format!(
                "refusing to copy reparse point from baseline: {}",
                entry.path().display()
            )
            .into());
        }
        let target = destination.join(entry.file_name());
        if file_type.is_dir() {
            copy_directory_contents(&entry.path(), &target)?;
        } else {
            fs::copy(entry.path(), target)?;
        }
    }
    Ok(())
}

#[allow(clippy::permissions_set_readonly_false)]
fn set_tree_writable(path: &Path) -> TestResult<()> {
    let metadata = fs::symlink_metadata(path)?;
    let file_type = metadata.file_type();
    if file_type.is_symlink() {
        return Err(format!("refusing to modify reparse point: {}", path.display()).into());
    }
    if file_type.is_dir() {
        for entry in fs::read_dir(path)? {
            set_tree_writable(&entry?.path())?;
        }
    }
    let mut permissions = metadata.permissions();
    if permissions.readonly() {
        permissions.set_readonly(false);
        fs::set_permissions(path, permissions)?;
    }
    Ok(())
}

fn remove_path_retry(path: &Path) -> TestResult<()> {
    let mut last_error = None;
    for attempt in 0..8 {
        let result = if path.is_dir() {
            fs::remove_dir_all(path)
        } else {
            let _ = set_tree_writable(path);
            fs::remove_file(path)
        };
        match result {
            Ok(()) => return Ok(()),
            Err(error) if error.kind() == std::io::ErrorKind::NotFound => return Ok(()),
            Err(error) => {
                last_error = Some(error);
                if attempt < 7 {
                    std::thread::sleep(Duration::from_millis(250));
                }
            }
        }
    }
    Err(format!(
        "failed to remove {}: {}",
        path.display(),
        last_error
            .map(|error| error.to_string())
            .unwrap_or_else(|| "unknown error".to_string())
    )
    .into())
}

fn restore_recent_from_baseline(baseline: &Path) -> TestResult<()> {
    stop_explorer_processes()?;
    std::thread::sleep(Duration::from_millis(400));
    let recent = PathBuf::from(env::var("APPDATA")?).join("Microsoft\\Windows\\Recent");
    let expected = PathBuf::from(env::var("APPDATA")?).join("Microsoft\\Windows\\Recent");
    if recent != expected {
        return Err("Recent path mismatch".into());
    }
    if recent.exists() {
        let _ = set_tree_writable(&recent);
        let entries: Vec<_> = fs::read_dir(&recent)?.collect::<Result<Vec<_>, _>>()?;
        for entry in entries {
            let file_type = entry.file_type()?;
            if file_type.is_symlink() {
                return Err(format!(
                    "refusing to delete reparse point from Recent: {}",
                    entry.path().display()
                )
                .into());
            }
            remove_path_retry(&entry.path())?;
        }
    } else {
        fs::create_dir_all(&recent)?;
    }
    copy_directory_contents(baseline, &recent)?;
    start_explorer_process()?;
    Ok(())
}

fn recent_links_manifest() -> TestResult<Vec<ExperimentLinkSnapshot>> {
    fn collect(
        base: &Path,
        directory: &Path,
        output: &mut Vec<ExperimentLinkSnapshot>,
    ) -> TestResult<()> {
        if !directory.exists() {
            return Ok(());
        }
        for entry in fs::read_dir(directory)? {
            let entry = entry?;
            let file_type = entry.file_type()?;
            if file_type.is_symlink() {
                continue;
            }
            let path = entry.path();
            if file_type.is_dir() {
                collect(base, &path, output)?;
            } else if path
                .extension()
                .is_some_and(|extension| extension.eq_ignore_ascii_case("lnk"))
            {
                let data = fs::read(&path)?;
                let relative = path
                    .strip_prefix(base)?
                    .to_string_lossy()
                    .replace('/', "\\");
                output.push(ExperimentLinkSnapshot {
                    relative,
                    len: data.len() as u64,
                    md5: format!("{:x}", md5::compute(&data)),
                });
            }
        }
        Ok(())
    }

    let recent = PathBuf::from(env::var("APPDATA")?).join("Microsoft\\Windows\\Recent");
    let mut links = Vec::new();
    collect(&recent, &recent, &mut links)?;
    links.sort_by(|left, right| left.relative.cmp(&right.relative));
    Ok(links)
}

#[allow(clippy::too_many_arguments)]
fn capture_category_snapshot(
    root: &Path,
    manager_label: &str,
    step: &str,
    category: QuickAccess,
    category_label: &str,
    direct: &DestListManager,
    native: &QuickAccessManager,
    files: &mut ExperimentFiles,
) -> TestResult<ExperimentCategorySnapshot> {
    let path = match category {
        QuickAccess::RecentFiles => DestListManager::recent_files_dest_path()?,
        QuickAccess::FrequentFolders => DestListManager::frequent_folders_dest_path()?,
        QuickAccess::All => unreachable!(),
    };
    let bytes = fs::read(&path)?;
    let md5 = format!("{:x}", md5::compute(&bytes));
    let snapshot_dir = root
        .join("comparison")
        .join("snapshots")
        .join(manager_label);
    fs::create_dir_all(&snapshot_dir)?;
    fs::write(
        snapshot_dir.join(format!("{step}-{category_label}.cfb")),
        &bytes,
    )?;

    let parsed = DestListManager::parse_file(&path)?;
    metadata::verify(&path)?;
    let cfb = parsed.cfb_info();
    let directory_types: Vec<u8> = cfb
        .directory_entries()
        .iter()
        .map(|entry| entry.object_type())
        .collect();
    write_tsv_row(
        &mut files.snapshot_files,
        &[
            manager_label.to_string(),
            step.to_string(),
            category_label.to_string(),
            bytes.len().to_string(),
            md5.clone(),
            cfb.streams().len().to_string(),
            cfb.directory_entries().len().to_string(),
            directory_types
                .iter()
                .map(u8::to_string)
                .collect::<Vec<_>>()
                .join(","),
        ],
    )?;

    let dest_list = parsed.dest_list();
    let header = ExperimentHeaderSnapshot {
        version: dest_list.version(),
        declared_entry_count: dest_list.declared_entry_count(),
        pinned_entry_count: dest_list.pinned_entry_count(),
        header_counter_raw: dest_list.header_counter_raw(),
        last_entry_id: dest_list.last_entry_id(),
        last_entry_number: dest_list.last_entry_number(),
        add_delete_action_count: dest_list.add_delete_action_count(),
        diagnostic_count: dest_list.diagnostics().len(),
    };
    write_tsv_row(
        &mut files.snapshot_headers,
        &[
            manager_label.to_string(),
            step.to_string(),
            category_label.to_string(),
            header.version.to_string(),
            header.declared_entry_count.to_string(),
            header.pinned_entry_count.to_string(),
            header.header_counter_raw.to_string(),
            header.last_entry_id.to_string(),
            header.last_entry_number.to_string(),
            header.add_delete_action_count.to_string(),
            header.diagnostic_count.to_string(),
        ],
    )?;

    let mut entries = Vec::new();
    for (index, entry) in parsed.cfb_entries().iter().enumerate() {
        let stream = cfb.stream(entry.stream_name());
        let stream_len = stream.map(|stream| stream.len());
        let stream_md5 = stream.map(|stream| format!("{:x}", md5::compute(stream.data())));
        let snapshot = ExperimentEntrySnapshot {
            normalized_path: normalized(entry.path()),
            path: entry.path().to_string(),
            raw_path: entry.raw_path().to_string(),
            entry_id: entry.entry_id(),
            stream_name: entry.stream_name().to_string(),
            pin_status: entry.pin_status(),
            pin_order: entry.pin_order(),
            rank: entry.rank(),
            count: entry.count(),
            score_bits: entry.score().to_bits(),
            last_access_filetime: entry.last_access_filetime(),
            checksum_valid: entry.checksum_valid(),
            hide: entry.hide(),
            sps_size: entry.sps_size(),
            stream_present: stream.is_some(),
            stream_len,
            stream_md5: stream_md5.clone(),
        };
        write_tsv_row(
            &mut files.snapshot_entries,
            &[
                manager_label.to_string(),
                step.to_string(),
                category_label.to_string(),
                index.to_string(),
                snapshot.entry_id.to_string(),
                snapshot.stream_name.clone(),
                snapshot.normalized_path.clone(),
                snapshot.path.clone(),
                snapshot.raw_path.clone(),
                snapshot.pin_status.to_string(),
                format!("{:?}", snapshot.pin_order),
                snapshot.rank.to_string(),
                snapshot.count.to_string(),
                format!("{:08x}", snapshot.score_bits),
                format!("{:?}", snapshot.last_access_filetime),
                snapshot.checksum_valid.to_string(),
                format!("{:?}", snapshot.hide),
                format!("{:?}", snapshot.sps_size),
                snapshot.stream_present.to_string(),
                format!("{:?}", snapshot.stream_len),
                format!("{:?}", snapshot.stream_md5),
            ],
        )?;
        entries.push(snapshot);
    }

    let mut streams = Vec::new();
    for stream in cfb.streams() {
        let stream_md5 = format!("{:x}", md5::compute(stream.data()));
        write_tsv_row(
            &mut files.snapshot_streams,
            &[
                manager_label.to_string(),
                step.to_string(),
                category_label.to_string(),
                stream.name().to_string(),
                stream.len().to_string(),
                stream_md5.clone(),
            ],
        )?;
        streams.push(ExperimentStreamSnapshot {
            name: stream.name().to_string(),
            len: stream.len(),
            md5: stream_md5,
        });
    }

    let dlm_ui_entries = direct.ui_entries(category)?;
    let mut dlm_ui = Vec::new();
    for (index, entry) in dlm_ui_entries.iter().enumerate() {
        let snapshot = ExperimentUiSnapshot {
            normalized_path: normalized(entry.path()),
            pinned: entry.is_pinned(),
        };
        write_tsv_row(
            &mut files.snapshot_ui,
            &[
                manager_label.to_string(),
                step.to_string(),
                category_label.to_string(),
                "dlm".to_string(),
                index.to_string(),
                snapshot.normalized_path.clone(),
                snapshot.pinned.to_string(),
            ],
        )?;
        dlm_ui.push(snapshot);
    }

    let qam_items = match category {
        QuickAccess::RecentFiles => native.recent_files()?,
        QuickAccess::FrequentFolders => native.frequent_folders()?,
        QuickAccess::All => unreachable!(),
    };
    let mut qam_ui = Vec::new();
    for (index, item) in qam_items.iter().enumerate() {
        let snapshot = ExperimentUiSnapshot {
            normalized_path: normalized(item.path()),
            pinned: item.is_pinned(),
        };
        write_tsv_row(
            &mut files.snapshot_ui,
            &[
                manager_label.to_string(),
                step.to_string(),
                category_label.to_string(),
                "qam".to_string(),
                index.to_string(),
                snapshot.normalized_path.clone(),
                snapshot.pinned.to_string(),
            ],
        )?;
        qam_ui.push(snapshot);
    }

    Ok(ExperimentCategorySnapshot {
        file_len: bytes.len(),
        file_md5: md5,
        directory_types,
        header,
        entries,
        streams,
        dlm_ui,
        qam_ui,
    })
}

fn capture_manager_snapshot(
    root: &Path,
    manager_label: &str,
    step: &str,
    direct: &DestListManager,
    native: &QuickAccessManager,
    files: &mut ExperimentFiles,
) -> TestResult<ExperimentStepSnapshot> {
    let recent = capture_category_snapshot(
        root,
        manager_label,
        step,
        QuickAccess::RecentFiles,
        "recent",
        direct,
        native,
        files,
    )?;
    let frequent = capture_category_snapshot(
        root,
        manager_label,
        step,
        QuickAccess::FrequentFolders,
        "frequent",
        direct,
        native,
        files,
    )?;
    let links = recent_links_manifest()?;
    for link in &links {
        write_tsv_row(
            &mut files.snapshot_links,
            &[
                manager_label.to_string(),
                step.to_string(),
                link.relative.clone(),
                link.len.to_string(),
                link.md5.clone(),
            ],
        )?;
    }
    Ok(ExperimentStepSnapshot {
        recent,
        frequent,
        links,
    })
}

fn wait_backing_stable() -> TestResult<()> {
    let recent = DestListManager::recent_files_dest_path()?;
    let frequent = DestListManager::frequent_folders_dest_path()?;
    let read = || -> TestResult<(Vec<u8>, Vec<u8>)> {
        Ok((
            if recent.exists() {
                fs::read(&recent)?
            } else {
                Vec::new()
            },
            if frequent.exists() {
                fs::read(&frequent)?
            } else {
                Vec::new()
            },
        ))
    };
    let mut previous = read()?;
    let deadline = Instant::now() + Duration::from_secs(10);
    loop {
        std::thread::sleep(Duration::from_millis(300));
        let current = read()?;
        if current == previous {
            return Ok(());
        }
        if Instant::now() >= deadline {
            return Ok(());
        }
        previous = current;
    }
}

fn outcome_variant(error: &WincentError) -> String {
    let debug = format!("{error:?}");
    debug
        .split(['(', '{', ' '])
        .next()
        .unwrap_or("Error")
        .to_string()
}

fn wait_until(
    mut predicate: impl FnMut() -> TestResult<bool>,
    timeout: Duration,
) -> TestResult<bool> {
    let started = Instant::now();
    loop {
        if predicate()? {
            return Ok(true);
        }
        if started.elapsed() >= timeout {
            return Ok(false);
        }
        std::thread::sleep(Duration::from_millis(250));
    }
}

fn current_filetime() -> u64 {
    const EPOCH: u64 = 116_444_736_000_000_000;
    let duration = SystemTime::now()
        .duration_since(UNIX_EPOCH)
        .unwrap_or_default();
    EPOCH + duration.as_secs() * 10_000_000 + u64::from(duration.subsec_nanos() / 100)
}

fn wait_past_folder_usage_coalesce(target: &Path) -> TestResult<()> {
    let parent = target.parent().ok_or("comparison target has no parent")?;
    let direct = DestListManager::new();
    let Some(last_access) = direct
        .entries(QuickAccess::FrequentFolders)?
        .iter()
        .find(|entry| normalized(entry.path()) == normalized(parent))
        .and_then(DestListEntry::last_access_filetime)
    else {
        return Err(format!("missing comparison parent usage: {}", parent.display()).into());
    };
    const WAIT_TICKS: u64 = 31 * 10_000_000;
    let deadline = Instant::now() + Duration::from_secs(40);
    loop {
        let elapsed = current_filetime().saturating_sub(last_access);
        if elapsed >= WAIT_TICKS {
            return Ok(());
        }
        if Instant::now() >= deadline {
            return Err(format!("parent visit timestamp did not age: {}", parent.display()).into());
        }
        // FILETIME ticks are 100 ns. Bound the wait even if the wall clock moves back.
        let remaining = Duration::from_nanos((WAIT_TICKS - elapsed) * 100);
        std::thread::sleep(remaining.min(Duration::from_millis(500)));
    }
}

fn wait_native_operation(
    step_action: &ComparisonAction,
    native: &QuickAccessManager,
) -> TestResult<()> {
    let direct = DestListManager::new();
    match step_action {
        ComparisonAction::AddRecent(path) => {
            let _ = wait_until(
                || {
                    Ok(native
                        .recent_files()?
                        .iter()
                        .any(|item| normalized(item.path()) == normalized(path)))
                },
                Duration::from_secs(10),
            )?;
        }
        ComparisonAction::AddPinned(path) => {
            let _ = wait_until(
                || {
                    Ok(direct
                        .entries(QuickAccess::FrequentFolders)?
                        .iter()
                        .any(|entry| {
                            normalized(entry.path()) == normalized(path) && entry.is_pinned()
                        }))
                },
                Duration::from_secs(10),
            )?;
        }
        ComparisonAction::RemoveRecent(path) => {
            let _ = wait_until(
                || {
                    Ok(!native
                        .recent_files()?
                        .iter()
                        .any(|item| normalized(item.path()) == normalized(path)))
                },
                Duration::from_secs(10),
            )?;
        }
        ComparisonAction::RemovePinned(path) => {
            let _ = wait_until(
                || {
                    Ok(!native
                        .frequent_folders()?
                        .iter()
                        .any(|item| normalized(item.path()) == normalized(path)))
                },
                Duration::from_secs(10),
            )?;
        }
    }
    wait_backing_stable()?;
    Ok(())
}

#[derive(Debug, Clone)]
enum ComparisonAction {
    AddRecent(PathBuf),
    AddPinned(PathBuf),
    RemoveRecent(PathBuf),
    RemovePinned(PathBuf),
}

impl ComparisonAction {
    fn operation(&self) -> &'static str {
        match self {
            Self::AddRecent(_) => "add_recent",
            Self::AddPinned(_) => "add_pinned",
            Self::RemoveRecent(_) => "remove_recent",
            Self::RemovePinned(_) => "remove_pinned",
        }
    }

    fn target(&self) -> &Path {
        match self {
            Self::AddRecent(path)
            | Self::AddPinned(path)
            | Self::RemoveRecent(path)
            | Self::RemovePinned(path) => path,
        }
    }
}

#[derive(Debug, Clone)]
struct ComparisonTargets {
    alpha_one: PathBuf,
    alpha_two: PathBuf,
    beta_three: PathBuf,
    beta_four: PathBuf,
    folder_a: PathBuf,
    folder_b: PathBuf,
}

impl ComparisonTargets {
    fn create(root: &Path) -> TestResult<Self> {
        let base = root.join("targets").join("compare");
        let alpha = base.join("work").join("alpha");
        let beta = base.join("work").join("beta");
        let pins = base.join("pins");
        fs::create_dir_all(&alpha)?;
        fs::create_dir_all(&beta)?;
        fs::create_dir_all(&pins)?;
        let alpha_one = alpha.join("one.txt");
        let alpha_two = alpha.join("two.txt");
        let beta_three = beta.join("three.txt");
        let beta_four = beta.join("four.txt");
        for file in [&alpha_one, &alpha_two, &beta_three, &beta_four] {
            fs::write(file, b"manager comparison fixture")?;
        }
        let folder_a = pins.join("FolderA");
        let folder_b = pins.join("FolderB");
        fs::create_dir_all(&folder_a)?;
        fs::create_dir_all(&folder_b)?;
        Ok(Self {
            alpha_one,
            alpha_two,
            beta_three,
            beta_four,
            folder_a,
            folder_b,
        })
    }

    fn actions(&self) -> Vec<(&'static str, ComparisonAction)> {
        vec![
            (
                "01-add-recent-one",
                ComparisonAction::AddRecent(self.alpha_one.clone()),
            ),
            (
                "02-add-recent-two",
                ComparisonAction::AddRecent(self.alpha_two.clone()),
            ),
            (
                "03-add-recent-three",
                ComparisonAction::AddRecent(self.beta_three.clone()),
            ),
            (
                "04-add-recent-four",
                ComparisonAction::AddRecent(self.beta_four.clone()),
            ),
            (
                "05-add-pinned-a",
                ComparisonAction::AddPinned(self.folder_a.clone()),
            ),
            (
                "06-add-pinned-b",
                ComparisonAction::AddPinned(self.folder_b.clone()),
            ),
            (
                "07-duplicate-recent-one",
                ComparisonAction::AddRecent(self.alpha_one.clone()),
            ),
            (
                "08-duplicate-pinned-a",
                ComparisonAction::AddPinned(self.folder_a.clone()),
            ),
            (
                "09-remove-recent-two",
                ComparisonAction::RemoveRecent(self.alpha_two.clone()),
            ),
            (
                "10-readd-recent-two",
                ComparisonAction::AddRecent(self.alpha_two.clone()),
            ),
            (
                "11-remove-pinned-a",
                ComparisonAction::RemovePinned(self.folder_a.clone()),
            ),
            (
                "12-readd-pinned-a",
                ComparisonAction::AddPinned(self.folder_a.clone()),
            ),
            (
                "13-remove-recent-four",
                ComparisonAction::RemoveRecent(self.beta_four.clone()),
            ),
            (
                "14-readd-recent-four",
                ComparisonAction::AddRecent(self.beta_four.clone()),
            ),
            (
                "15-remove-pinned-b",
                ComparisonAction::RemovePinned(self.folder_b.clone()),
            ),
        ]
    }
}

fn execute_comparison_action(
    native_run: bool,
    step: &str,
    action: &ComparisonAction,
    native: &QuickAccessManager,
    direct: &DestListManager,
) -> ExperimentOperationRecord {
    let target = action.target().to_string_lossy().into_owned();
    let (ok, outcome, detail) = if native_run {
        let result = match action {
            ComparisonAction::AddRecent(path) | ComparisonAction::AddPinned(path) => {
                native.add_item(path)
            }
            ComparisonAction::RemoveRecent(path) | ComparisonAction::RemovePinned(path) => {
                native.remove_item(path)
            }
        };
        match result {
            Ok(()) => (true, "Ok".to_string(), "native Ok(())".to_string()),
            Err(error) => {
                let variant = outcome_variant(&error);
                (false, variant, format!("{error}"))
            }
        }
    } else {
        let result = match action {
            ComparisonAction::AddRecent(path) => direct.add_recent_file(path).map(|entry| {
                format!(
                    "id={} stream={} path={} count={} score={} rank={} pinned={}",
                    entry.entry_id(),
                    entry.stream_name(),
                    entry.path(),
                    entry.count(),
                    entry.score(),
                    entry.rank(),
                    entry.is_pinned()
                )
            }),
            ComparisonAction::AddPinned(path) => {
                direct.add_pinned_frequent_folder(path).map(|entry| {
                    format!(
                        "id={} stream={} path={} count={} score={} rank={} pin={:?}",
                        entry.entry_id(),
                        entry.stream_name(),
                        entry.path(),
                        entry.count(),
                        entry.score(),
                        entry.rank(),
                        entry.pin_order()
                    )
                })
            }
            ComparisonAction::RemoveRecent(path) => direct
                .remove_entry(path, QuickAccess::RecentFiles)
                .map(|entry| {
                    format!(
                        "id={} stream={} path={}",
                        entry.entry_id(),
                        entry.stream_name(),
                        entry.path()
                    )
                }),
            ComparisonAction::RemovePinned(path) => direct
                .remove_entry(path, QuickAccess::FrequentFolders)
                .map(|entry| {
                    format!(
                        "id={} stream={} path={} pin={:?}",
                        entry.entry_id(),
                        entry.stream_name(),
                        entry.path(),
                        entry.pin_order()
                    )
                }),
        };
        match result {
            Ok(detail) => (true, "Ok".to_string(), detail),
            Err(error) => {
                let variant = outcome_variant(&error);
                (false, variant, format!("{error}"))
            }
        }
    };
    ExperimentOperationRecord {
        step: step.to_string(),
        operation: action.operation().to_string(),
        target,
        ok,
        outcome,
        detail,
    }
}

type ComparisonSnapshots = Vec<(String, ExperimentStepSnapshot)>;

fn run_comparison_sequence(
    root: &Path,
    manager_label: &str,
    native_run: bool,
    native: &QuickAccessManager,
    direct: &DestListManager,
    targets: &ComparisonTargets,
    files: &mut ExperimentFiles,
) -> TestResult<(Vec<ExperimentOperationRecord>, ComparisonSnapshots)> {
    let mut records = Vec::new();
    let mut snapshots = Vec::new();
    let baseline =
        capture_manager_snapshot(root, manager_label, "00-baseline", direct, native, files)?;
    snapshots.push(("00-baseline".to_string(), baseline));
    for (step, action) in targets.actions() {
        if step == "14-readd-recent-four" {
            wait_past_folder_usage_coalesce(action.target())?;
        }
        let record = execute_comparison_action(native_run, step, &action, native, direct);
        if native_run && record.ok {
            wait_native_operation(&action, native)?;
        }
        if native_run && !record.ok {
            std::thread::sleep(Duration::from_millis(300));
        }
        records.push(record);
        let snapshot = capture_manager_snapshot(root, manager_label, step, direct, native, files)?;
        snapshots.push((step.to_string(), snapshot));
    }
    Ok((records, snapshots))
}

fn run_destlist_manager_self_test(
    checks: &mut Checks,
    root: &Path,
    baseline_recent: &Path,
) -> TestResult<()> {
    let direct = DestListManager::with_timeout(Duration::from_secs(60))?;
    checks.check(
        "dlm.constructor.with_timeout",
        direct.timeout() == Duration::from_secs(60),
        direct.timeout(),
    )?;
    checks.check(
        "dlm.constructor.new",
        DestListManager::new().timeout() == Duration::from_secs(10),
        DestListManager::new().timeout(),
    )?;
    checks.check(
        "dlm.constructor.default",
        DestListManager::default().timeout() == Duration::from_secs(10),
        DestListManager::default().timeout(),
    )?;
    let zero = DestListManager::with_timeout(Duration::ZERO);
    checks.check(
        "dlm.constructor.zero_rejected",
        matches!(zero, Err(WincentError::InvalidArgument(_))),
        zero,
    )?;

    restore_recent_from_baseline(baseline_recent)?;
    let recent_path = DestListManager::recent_files_dest_path()?;
    let frequent_path = DestListManager::frequent_folders_dest_path()?;
    let baseline_recent_bytes = fs::read(&recent_path)?;
    let baseline_frequent_bytes = fs::read(&frequent_path)?;
    checks.check(
        "dlm.paths.recent_exists",
        recent_path.is_file(),
        &recent_path,
    )?;
    checks.check(
        "dlm.paths.frequent_exists",
        frequent_path.is_file(),
        &frequent_path,
    )?;
    let verify_recent = metadata::verify(&recent_path);
    checks.check(
        "dlm.baseline.integrity.recent",
        verify_recent.is_ok(),
        &verify_recent,
    )?;
    let verify_frequent = metadata::verify(&frequent_path);
    checks.check(
        "dlm.baseline.integrity.frequent",
        verify_frequent.is_ok(),
        &verify_frequent,
    )?;

    let raw_recent = direct.entries(QuickAccess::RecentFiles)?;
    let raw_frequent = direct.entries(QuickAccess::FrequentFolders)?;
    let raw_all = direct.entries(QuickAccess::All)?;
    checks.check(
        "dlm.query.entries_all_concat",
        raw_all.len() == raw_recent.len() + raw_frequent.len()
            && raw_all[..raw_recent.len()]
                .iter()
                .zip(&raw_recent)
                .all(|(all, recent)| all.entry_id() == recent.entry_id())
            && raw_all[raw_recent.len()..]
                .iter()
                .zip(&raw_frequent)
                .all(|(all, frequent)| all.entry_id() == frequent.entry_id()),
        (raw_recent.len(), raw_frequent.len(), raw_all.len()),
    )?;
    let checksum_valid = raw_recent
        .iter()
        .chain(&raw_frequent)
        .all(DestListEntry::checksum_valid);
    checks.check(
        "dlm.query.raw_checksums_valid",
        checksum_valid,
        checksum_valid,
    )?;
    let ui_recent = direct.ui_entries(QuickAccess::RecentFiles)?;
    let ui_frequent = direct.ui_entries(QuickAccess::FrequentFolders)?;
    let ui_all = direct.ui_entries(QuickAccess::All)?;
    let mut ui_all_paths = HashSet::new();
    let ui_all_unique = ui_all
        .iter()
        .all(|entry| ui_all_paths.insert(normalized(entry.path())));
    checks.check(
        "dlm.query.ui_all_unique_paths",
        ui_all_unique,
        (ui_recent.len(), ui_frequent.len(), ui_all.len()),
    )?;
    checks.check(
        "dlm.query.ui_checksums_valid",
        ui_recent
            .iter()
            .chain(&ui_frequent)
            .all(DestListEntry::checksum_valid),
        (ui_recent.len(), ui_frequent.len()),
    )?;
    if let Some(first) = ui_frequent.first() {
        let upper = first.path().to_uppercase();
        checks.check(
            "dlm.query.contains_path_case_variant",
            direct.contains_path(&upper, QuickAccess::FrequentFolders)?,
            (&upper, first.path()),
        )?;
    }
    let unique_keyword = "wincent-dlm-self";
    checks.check(
        "dlm.query.find_empty_result",
        direct
            .find_entries_containing(unique_keyword, QuickAccess::All)?
            .is_empty(),
        unique_keyword,
    )?;
    checks.check(
        "dlm.query.contains_keyword_absent",
        !direct.contains_keyword(unique_keyword, QuickAccess::All)?,
        unique_keyword,
    )?;

    let self_dir = root.join("targets").join("dlm-self");
    fs::create_dir_all(&self_dir)?;
    let file = self_dir.join(format!("recent-{unique_keyword}.txt"));
    fs::write(&file, b"dlm self fixture")?;
    let folder = self_dir.join("frequent-folder");
    fs::create_dir(&folder)?;
    let missing = self_dir.join("missing.txt");

    checks.check(
        "dlm.errors.contains_empty",
        matches!(
            direct.contains_path("", QuickAccess::RecentFiles),
            Err(WincentError::InvalidPath(_))
        ),
        "empty path rejected",
    )?;
    checks.check(
        "dlm.errors.add_recent_empty",
        matches!(
            direct.add_recent_file(""),
            Err(WincentError::InvalidPath(_))
        ),
        "empty path rejected",
    )?;
    checks.check(
        "dlm.errors.add_recent_missing",
        matches!(
            direct.add_recent_file(&missing),
            Err(WincentError::InvalidPath(_))
        ),
        &missing,
    )?;
    checks.check(
        "dlm.errors.add_recent_directory",
        matches!(
            direct.add_recent_file(&folder),
            Err(WincentError::InvalidPath(_))
        ),
        &folder,
    )?;
    checks.check(
        "dlm.errors.add_frequent_file",
        matches!(
            direct.add_frequent_folder(&file),
            Err(WincentError::InvalidPath(_))
        ),
        &file,
    )?;
    checks.check(
        "dlm.errors.add_pinned_file",
        matches!(
            direct.add_pinned_frequent_folder(&file),
            Err(WincentError::InvalidPath(_))
        ),
        &file,
    )?;
    checks.check(
        "dlm.errors.remove_missing",
        matches!(
            direct.remove_entry(&missing, QuickAccess::RecentFiles),
            Err(WincentError::NotInQuickAccess { .. })
        ),
        &missing,
    )?;

    let preview_file = self_dir.join("staged-preview.txt");
    fs::write(&preview_file, b"staged preview")?;
    {
        let mut edit = direct.edit(QuickAccess::RecentFiles)?;
        edit.add_recent_file(&preview_file)?;
        let preview_items = edit.items()?;
        checks.check(
            "dlm.edit.preview_contains_entry",
            preview_items
                .iter()
                .any(|entry| normalized(entry.path()) == normalized(&preview_file)),
            preview_items.len(),
        )?;
        checks.check(
            "dlm.edit.preview_leaves_live_bytes_unchanged",
            fs::read(&recent_path)? == baseline_recent_bytes,
            "preview must not modify live CFB",
        )?;
        edit.discard();
    }
    checks.check(
        "dlm.edit.discard_leaves_live_bytes_unchanged",
        fs::read(&recent_path)? == baseline_recent_bytes,
        "discard must not modify live CFB",
    )?;

    let added = direct.add_recent_file(&file)?;
    let parsed_after_add = DestListManager::parse_file(&recent_path)?;
    let added_raw = parsed_after_add
        .cfb_entries()
        .iter()
        .find(|entry| normalized(entry.path()) == normalized(&file))
        .cloned();
    let parent = self_dir.to_string_lossy().into_owned();
    let parent_entry = direct
        .entries(QuickAccess::FrequentFolders)?
        .into_iter()
        .find(|entry| normalized(entry.path()) == normalized(&parent));
    checks.check(
        "dlm.add_recent.entry_fields",
        added_raw.as_ref().is_some_and(|entry| {
            entry.entry_id() == added.entry_id()
                && entry.count() == 1
                && entry.score() == 1.0
                && entry.rank() == -1
                && !entry.is_pinned()
                && entry.checksum_valid()
        }),
        added_raw
            .as_ref()
            .map(|entry| (entry.entry_id(), entry.count(), entry.score(), entry.rank())),
    )?;
    checks.check(
        "dlm.add_recent.numeric_stream",
        parsed_after_add
            .cfb_info()
            .stream(added.stream_name())
            .is_some(),
        added.stream_name(),
    )?;
    checks.check(
        "dlm.add_recent.parent_usage",
        parent_entry
            .as_ref()
            .is_some_and(|entry| entry.count() == 1 && entry.score() == 1.0 && !entry.is_pinned()),
        parent_entry
            .as_ref()
            .map(|entry| (entry.count(), entry.score())),
    )?;
    let added_links = find_windows_recent_links_for_target(&file.to_string_lossy())?;
    checks.check(
        "dlm.add_recent.recent_link_created",
        !added_links.is_empty(),
        &added_links,
    )?;
    let duplicate = direct.add_recent_file(&file);
    checks.check(
        "dlm.add_recent.duplicate_rejected",
        matches!(duplicate, Err(WincentError::AlreadyExists { .. })),
        duplicate,
    )?;

    let committed_file = self_dir.join("staged-commit.txt");
    fs::write(&committed_file, b"staged commit")?;
    let committed = {
        let mut edit = direct.edit(QuickAccess::RecentFiles)?;
        edit.add_recent_file(&committed_file)?;
        edit.commit()?
    };
    checks.check(
        "dlm.edit.commit_result",
        committed.qa_type() == QuickAccess::RecentFiles
            && committed
                .items()
                .iter()
                .any(|entry| normalized(entry.path()) == normalized(&committed_file))
            && committed
                .ui_items()
                .iter()
                .any(|entry| normalized(entry.path()) == normalized(&committed_file)),
        (committed.items().len(), committed.ui_items().len()),
    )?;
    checks.check(
        "dlm.edit.commit_updates_live_file",
        fs::read(&recent_path)? != baseline_recent_bytes
            && direct
                .entries(QuickAccess::RecentFiles)?
                .iter()
                .any(|entry| normalized(entry.path()) == normalized(&committed_file)),
        "committed entry is persisted",
    )?;

    let added_frequent = direct.add_frequent_folder(&folder)?;
    let parsed_frequent = DestListManager::parse_file(&frequent_path)?;
    checks.check(
        "dlm.add_frequent.entry_fields",
        added_frequent.count() == 3
            && added_frequent.score() == 3.0
            && added_frequent.rank() == 0
            && !added_frequent.is_pinned()
            && added_frequent.checksum_valid()
            && parsed_frequent
                .cfb_info()
                .stream(added_frequent.stream_name())
                .is_some(),
        (
            added_frequent.count(),
            added_frequent.score(),
            added_frequent.rank(),
        ),
    )?;
    checks.check(
        "dlm.add_frequent.visible",
        direct
            .ui_entries(QuickAccess::FrequentFolders)?
            .iter()
            .any(|entry| normalized(entry.path()) == normalized(&folder)),
        &folder,
    )?;
    let duplicate_folder = direct.add_frequent_folder(&folder);
    checks.check(
        "dlm.add_frequent.duplicate_rejected",
        matches!(duplicate_folder, Err(WincentError::AlreadyExists { .. })),
        duplicate_folder,
    )?;

    let updated = direct.update_item(
        &folder,
        QuickAccess::FrequentFolders,
        DestListItemUpdate::new()
            .with_score(7.0)
            .with_access_count(5)
            .with_rank(0),
    )?;
    checks.check(
        "dlm.update_item.fields",
        updated.score() == 7.0
            && updated.count() == 5
            && updated.rank() == 0
            && updated.checksum_valid(),
        (updated.score(), updated.count(), updated.rank()),
    )?;
    let hidden = direct.update_item(
        &folder,
        QuickAccess::FrequentFolders,
        DestListItemUpdate::new().with_ordinary_candidate_hidden(true),
    )?;
    checks.check(
        "dlm.update_item.hidden_state",
        hidden.hide() == Some(1) && hidden.ordinary_candidate_hidden() == Some(true),
        hidden.hide(),
    )?;
    checks.check(
        "dlm.update_item.hidden_excluded_from_ui",
        !direct
            .ui_entries(QuickAccess::FrequentFolders)?
            .iter()
            .any(|entry| normalized(entry.path()) == normalized(&folder)),
        "reserved_78 nonzero filters unpinned entry",
    )?;
    let shown = direct.update_item(
        &folder,
        QuickAccess::FrequentFolders,
        DestListItemUpdate::new().with_ordinary_candidate_hidden(false),
    )?;
    checks.check(
        "dlm.update_item.shown_state",
        shown.hide() == Some(0) && shown.ordinary_candidate_hidden() == Some(false),
        shown.hide(),
    )?;
    checks.check(
        "dlm.update_item.shown_visible_in_ui",
        direct
            .ui_entries(QuickAccess::FrequentFolders)?
            .iter()
            .any(|entry| normalized(entry.path()) == normalized(&folder)),
        &folder,
    )?;
    let moved = direct.update_item(
        &folder,
        QuickAccess::FrequentFolders,
        DestListItemUpdate::new().with_position(DestListPosition::First),
    )?;
    checks.check(
        "dlm.update_item.position",
        moved.rank() == 0 && moved.score() == 7.0 && moved.count() == 5,
        (moved.rank(), moved.score(), moved.count()),
    )?;

    let pinned_folder = self_dir.join("pinned-folder");
    fs::create_dir(&pinned_folder)?;
    let pinned_before = DestListManager::parse_file(&frequent_path)?
        .dest_list()
        .pinned_entry_count();
    let pinned = direct.add_pinned_frequent_folder(&pinned_folder)?;
    let pinned_after = DestListManager::parse_file(&frequent_path)?;
    checks.check(
        "dlm.add_pinned.entry_fields",
        pinned.is_pinned()
            && pinned.pin_order() == i32::try_from(pinned_before).ok()
            && pinned.count() == 0
            && pinned.score() == 0.0
            && pinned.rank() == -1
            && pinned.checksum_valid()
            && pinned_after.dest_list().pinned_entry_count() == pinned_before + 1,
        (
            pinned.pin_order(),
            pinned.count(),
            pinned.score(),
            pinned_before,
            pinned_after.dest_list().pinned_entry_count(),
        ),
    )?;

    let removed_recent = direct.remove_entry(&file, QuickAccess::RecentFiles)?;
    let parsed_removed_recent = DestListManager::parse_file(&recent_path)?;
    checks.check(
        "dlm.remove_recent.entry_and_stream_removed",
        removed_recent.entry_id() == added.entry_id()
            && !parsed_removed_recent
                .cfb_entries()
                .iter()
                .any(|entry| normalized(entry.path()) == normalized(&file))
            && parsed_removed_recent
                .cfb_info()
                .stream(added.stream_name())
                .is_none(),
        added.stream_name(),
    )?;
    let file_links_after_remove = find_windows_recent_links_for_target(&file.to_string_lossy())?;
    checks.check(
        "dlm.remove_recent.link_cleanup",
        file_links_after_remove.is_empty(),
        &file_links_after_remove,
    )?;
    checks.check(
        "dlm.remove_recent.repeat_rejected",
        matches!(
            direct.remove_entry(&file, QuickAccess::RecentFiles),
            Err(WincentError::NotInQuickAccess { .. })
        ),
        &file,
    )?;
    let removed_frequent = direct.remove_entry(&folder, QuickAccess::FrequentFolders)?;
    checks.check(
        "dlm.remove_frequent.entry_and_stream_removed",
        removed_frequent.entry_id() == added_frequent.entry_id()
            && !direct
                .entries(QuickAccess::FrequentFolders)?
                .iter()
                .any(|entry| normalized(entry.path()) == normalized(&folder)),
        added_frequent.stream_name(),
    )?;
    let removed_pinned = direct.remove_entry(&pinned_folder, QuickAccess::FrequentFolders)?;
    let pinned_count_after_remove = DestListManager::parse_file(&frequent_path)?
        .dest_list()
        .pinned_entry_count();
    checks.check(
        "dlm.remove_pinned.entry_and_count_removed",
        removed_pinned.entry_id() == pinned.entry_id()
            && pinned_count_after_remove == pinned_before,
        pinned_count_after_remove,
    )?;

    let frequent_before_clear = direct.entries(QuickAccess::FrequentFolders)?.len();
    let removed_list = direct.empty_entries(QuickAccess::RecentFiles)?;
    let cleared_recent = DestListManager::parse_file(&recent_path)?;
    checks.check(
        "dlm.empty_recent.removes_all",
        !removed_list.is_empty()
            && cleared_recent.cfb_entries().is_empty()
            && cleared_recent.cfb_info().streams().is_empty()
            && cleared_recent.cfb_info().directory_entries().len() == 1
            && cleared_recent.cfb_info().directory_entries()[0].object_type() == 5,
        (
            removed_list.len(),
            cleared_recent.cfb_info().streams().len(),
        ),
    )?;
    checks.check(
        "dlm.empty_recent.keeps_frequent",
        direct.entries(QuickAccess::FrequentFolders)?.len() == frequent_before_clear,
        frequent_before_clear,
    )?;
    let frequent_removed =
        direct.empty_entries_with_broad_link_cleanup(QuickAccess::FrequentFolders)?;
    let cleared_frequent = DestListManager::parse_file(&frequent_path)?;
    checks.check(
        "dlm.empty_frequent.removes_all",
        !frequent_removed.is_empty()
            && cleared_frequent.cfb_entries().is_empty()
            && cleared_frequent.cfb_info().streams().is_empty()
            && cleared_frequent.cfb_info().directory_entries().len() == 1
            && cleared_frequent.cfb_info().directory_entries()[0].object_type() == 5,
        (
            frequent_removed.len(),
            cleared_frequent.cfb_info().streams().len(),
        ),
    )?;
    checks.check(
        "dlm.empty_all.visible_empty",
        direct.ui_entries(QuickAccess::All)?.is_empty(),
        direct.ui_entries(QuickAccess::All)?.len(),
    )?;

    restore_recent_from_baseline(baseline_recent)?;
    checks.check(
        "dlm.restore.after_self_test",
        fs::read(&recent_path)? == baseline_recent_bytes
            && fs::read(&frequent_path)? == baseline_frequent_bytes,
        "live CFB bytes match pre-self-test baseline",
    )?;
    Ok(())
}

#[derive(Debug, Clone)]
struct ExperimentMetricDiff {
    metric: String,
    native_value: String,
    direct_value: String,
    equal: bool,
}

fn header_signature(snapshot: &ExperimentCategorySnapshot) -> Vec<(String, String)> {
    let h = &snapshot.header;
    vec![
        ("header.version".to_string(), h.version.to_string()),
        (
            "header.declared_entry_count".to_string(),
            h.declared_entry_count.to_string(),
        ),
        (
            "header.pinned_entry_count".to_string(),
            h.pinned_entry_count.to_string(),
        ),
        (
            "header.header_counter_raw".to_string(),
            format!(
                "{} ({:.6})",
                h.header_counter_raw,
                f32::from_bits(h.header_counter_raw)
            ),
        ),
        (
            "header.last_entry_id".to_string(),
            format!("{} ({})", h.last_entry_id, h.last_entry_number),
        ),
        (
            "header.add_delete_action_count".to_string(),
            h.add_delete_action_count.to_string(),
        ),
        (
            "header.diagnostics".to_string(),
            h.diagnostic_count.to_string(),
        ),
    ]
}

fn entry_field_signature(entries: &[ExperimentEntrySnapshot]) -> String {
    entries
        .iter()
        .map(|entry| {
            format!(
                "{}|pin={:?}/{}|order={:?}|rank={}|count={}|score={:08x}|hide={:?}|sps={:?}|crc={}|stream_present={}",
                entry.normalized_path,
                entry.pin_status,
                entry.pin_order.unwrap_or(-99),
                entry.pin_order,
                entry.rank,
                entry.count,
                entry.score_bits,
                entry.hide,
                entry.sps_size,
                entry.checksum_valid,
                entry.stream_present
            )
        })
        .collect::<Vec<_>>()
        .join(";")
}

fn ui_signature(ui: &[ExperimentUiSnapshot]) -> String {
    ui.iter()
        .map(|item| format!("{}:{}", item.normalized_path, item.pinned))
        .collect::<Vec<_>>()
        .join("|")
}

fn links_signature(links: &[ExperimentLinkSnapshot]) -> String {
    links
        .iter()
        .map(|link| format!("{}|{}|{}", link.relative, link.len, link.md5))
        .collect::<Vec<_>>()
        .join(";")
}

fn compare_category(
    step: &str,
    category: &str,
    native: &ExperimentCategorySnapshot,
    direct: &ExperimentCategorySnapshot,
    metrics: &mut Vec<(String, String, ExperimentMetricDiff)>,
) {
    let mut push = |metric: &str, native_value: String, direct_value: String| {
        let equal = native_value == direct_value;
        metrics.push((
            step.to_string(),
            category.to_string(),
            ExperimentMetricDiff {
                metric: metric.to_string(),
                native_value,
                direct_value,
                equal,
            },
        ));
    };
    push(
        "file_bytes",
        format!("len={} md5={}", native.file_len, native.file_md5),
        format!("len={} md5={}", direct.file_len, direct.file_md5),
    );
    push(
        "cfb_dir_types",
        native
            .directory_types
            .iter()
            .map(u8::to_string)
            .collect::<Vec<_>>()
            .join(","),
        direct
            .directory_types
            .iter()
            .map(u8::to_string)
            .collect::<Vec<_>>()
            .join(","),
    );
    let native_header = header_signature(native);
    let direct_header = header_signature(direct);
    for ((name, native_value), (_, direct_value)) in native_header.into_iter().zip(direct_header) {
        push(&name, native_value, direct_value);
    }
    push(
        "raw_entry_count",
        native.entries.len().to_string(),
        direct.entries.len().to_string(),
    );
    push(
        "raw_entry_paths_order",
        native
            .entries
            .iter()
            .map(|entry| entry.normalized_path.clone())
            .collect::<Vec<_>>()
            .join("|"),
        direct
            .entries
            .iter()
            .map(|entry| entry.normalized_path.clone())
            .collect::<Vec<_>>()
            .join("|"),
    );
    push(
        "raw_entry_fields",
        entry_field_signature(&native.entries),
        entry_field_signature(&direct.entries),
    );
    push(
        "raw_entry_ids",
        native
            .entries
            .iter()
            .map(|entry| entry.entry_id.to_string())
            .collect::<Vec<_>>()
            .join("|"),
        direct
            .entries
            .iter()
            .map(|entry| entry.entry_id.to_string())
            .collect::<Vec<_>>()
            .join("|"),
    );
    push(
        "raw_entry_stream_names",
        native
            .entries
            .iter()
            .map(|entry| entry.stream_name.clone())
            .collect::<Vec<_>>()
            .join("|"),
        direct
            .entries
            .iter()
            .map(|entry| entry.stream_name.clone())
            .collect::<Vec<_>>()
            .join("|"),
    );
    push(
        "raw_entry_timestamps",
        native
            .entries
            .iter()
            .map(|entry| format!("{:?}", entry.last_access_filetime))
            .collect::<Vec<_>>()
            .join("|"),
        direct
            .entries
            .iter()
            .map(|entry| format!("{:?}", entry.last_access_filetime))
            .collect::<Vec<_>>()
            .join("|"),
    );
    push(
        "numeric_stream_presence",
        native
            .entries
            .iter()
            .map(|entry| {
                format!(
                    "{}:{:?}:{:?}",
                    entry.stream_name, entry.stream_present, entry.stream_len
                )
            })
            .collect::<Vec<_>>()
            .join("|"),
        direct
            .entries
            .iter()
            .map(|entry| {
                format!(
                    "{}:{:?}:{:?}",
                    entry.stream_name, entry.stream_present, entry.stream_len
                )
            })
            .collect::<Vec<_>>()
            .join("|"),
    );
    push(
        "stream_names_sorted",
        {
            let mut names: Vec<String> = native
                .streams
                .iter()
                .map(|stream| stream.name.to_ascii_lowercase())
                .collect();
            names.sort();
            names.join("|")
        },
        {
            let mut names: Vec<String> = direct
                .streams
                .iter()
                .map(|stream| stream.name.to_ascii_lowercase())
                .collect();
            names.sort();
            names.join("|")
        },
    );
    push(
        "stream_contents",
        {
            let mut streams = native.streams.clone();
            streams.sort_by(|left, right| left.name.cmp(&right.name));
            streams
                .iter()
                .map(|stream| format!("{}:{}:{}", stream.name, stream.len, stream.md5))
                .collect::<Vec<_>>()
                .join("|")
        },
        {
            let mut streams = direct.streams.clone();
            streams.sort_by(|left, right| left.name.cmp(&right.name));
            streams
                .iter()
                .map(|stream| format!("{}:{}:{}", stream.name, stream.len, stream.md5))
                .collect::<Vec<_>>()
                .join("|")
        },
    );
    push(
        "dlm_ui",
        ui_signature(&native.dlm_ui),
        ui_signature(&direct.dlm_ui),
    );
    push(
        "qam_ui",
        ui_signature(&native.qam_ui),
        ui_signature(&direct.qam_ui),
    );
    let native_consistent = ui_signature(&native.dlm_ui) == ui_signature(&native.qam_ui);
    let direct_consistent = ui_signature(&direct.dlm_ui) == ui_signature(&direct.qam_ui);
    push(
        "within_run_dlm_qam_ui_consistency",
        native_consistent.to_string(),
        direct_consistent.to_string(),
    );
}

fn check_recent_transitions(
    checks: &mut Checks,
    snapshots: &ComparisonSnapshots,
    targets: &ComparisonTargets,
    native: bool,
) -> TestResult {
    let manager = if native { "native" } else { "direct" };
    for (index, path) in [(9, &targets.alpha_two), (13, &targets.beta_four)] {
        // Snapshot zero is the baseline. Each removal is followed by a re-add.
        let target = normalized(path);
        let before = &snapshots[index - 1].1.recent;
        let original = before
            .entries
            .iter()
            .find(|entry| entry.normalized_path == target)
            .ok_or_else(|| format!("{manager}: missing entry before removal: {target}"))?;
        for (step, snapshot) in &snapshots[index..=index + 1] {
            let recent = &snapshot.recent;
            let entry = recent.entries.iter().find(|e| e.normalized_path == target);
            let visible = recent
                .dlm_ui
                .iter()
                .any(|item| item.normalized_path == target);
            let old_stream = recent
                .streams
                .iter()
                .any(|s| s.name == original.stream_name);
            let ok = if native {
                !visible
                    && old_stream
                    && entry.is_some_and(|e| {
                        e.entry_id == original.entry_id
                            && e.stream_name == original.stream_name
                            && e.count == 0
                            && e.score_bits == 0
                            && e.hide == Some(1)
                            && e.stream_present
                            && e.checksum_valid
                    })
            } else if step.contains("-remove-") {
                !visible && !old_stream && entry.is_none()
            } else {
                visible
                    && !old_stream
                    && entry.is_some_and(|e| {
                        e.entry_id != original.entry_id
                            && e.stream_name != original.stream_name
                            && e.count == 1
                            && e.score_bits == 1.0_f32.to_bits()
                            && e.hide == Some(0)
                            && e.stream_present
                            && e.checksum_valid
                    })
            };
            checks.check(
                &format!("compare.recent.{manager}.{step}"),
                ok,
                (original.entry_id, entry, visible, old_stream),
            )?;
        }
    }
    Ok(())
}

fn run_manager_comparison(
    checks: &mut Checks,
    root: &Path,
    baseline_recent: &Path,
) -> TestResult<()> {
    restore_recent_from_baseline(baseline_recent)?;
    let native = QuickAccessManager::builder()
        .try_timeout(Duration::from_secs(60))?
        .build();
    let direct = DestListManager::with_timeout(Duration::from_secs(60))?;
    let targets = ComparisonTargets::create(root)?;
    let mut files = ExperimentFiles::new(root)?;

    let (native_records, native_snapshots) =
        run_comparison_sequence(root, "native", true, &native, &direct, &targets, &mut files)?;
    restore_recent_from_baseline(baseline_recent)?;
    let (direct_records, direct_snapshots) = run_comparison_sequence(
        root, "direct", false, &native, &direct, &targets, &mut files,
    )?;

    checks.require(
        "compare.sequence_completed",
        native_records.len() == targets.actions().len()
            && direct_records.len() == targets.actions().len()
            && native_snapshots.len() == native_records.len() + 1
            && native_snapshots.len() == direct_snapshots.len(),
        (
            native_records.len(),
            direct_records.len(),
            native_snapshots.len(),
            direct_snapshots.len(),
        ),
    )?;

    let mut operations_file = File::create(root.join("comparison").join("operations.tsv"))?;
    writeln!(
        operations_file,
        "manager\tstep\toperation\ttarget\tok\toutcome\tdetail"
    )?;
    for (manager, records) in [("native", &native_records), ("direct", &direct_records)] {
        for record in records {
            write_tsv_row(
                &mut operations_file,
                &[
                    manager.to_string(),
                    record.step.clone(),
                    record.operation.clone(),
                    record.target.clone(),
                    record.ok.to_string(),
                    record.outcome.clone(),
                    record.detail.clone(),
                ],
            )?;
        }
    }
    let mut comparison_ops =
        File::create(root.join("comparison").join("comparison-operations.tsv"))?;
    writeln!(
        comparison_ops,
        "step\toperation\ttarget\tnative_ok\tnative_outcome\tdirect_ok\tdirect_outcome\toutcome_equal"
    )?;
    let mut operation_mismatches = 0usize;
    for (native_record, direct_record) in native_records.iter().zip(&direct_records) {
        let outcome_equal =
            native_record.ok == direct_record.ok && native_record.outcome == direct_record.outcome;
        if !outcome_equal {
            operation_mismatches += 1;
        }
        write_tsv_row(
            &mut comparison_ops,
            &[
                native_record.step.clone(),
                native_record.operation.clone(),
                native_record.target.clone(),
                native_record.ok.to_string(),
                native_record.outcome.clone(),
                direct_record.ok.to_string(),
                direct_record.outcome.clone(),
                outcome_equal.to_string(),
            ],
        )?;
        let duplicate = native_record.step.contains("-duplicate-");
        let expected = if duplicate { "AlreadyExists" } else { "Ok" };
        checks.check(
            &format!("compare.op.{}", native_record.step),
            outcome_equal && native_record.ok != duplicate && native_record.outcome == expected,
            (
                &native_record.ok,
                &native_record.outcome,
                &direct_record.ok,
                &direct_record.outcome,
                &native_record.detail,
                &direct_record.detail,
            ),
        )?;
    }

    let mut metrics_file = File::create(root.join("comparison").join("comparison-metrics.tsv"))?;
    writeln!(
        metrics_file,
        "step\tcategory\tmetric\tnative_value\tdirect_value\tequal"
    )?;
    let mut all_metrics = Vec::new();
    for ((native_step, native_snapshot), (direct_step, direct_snapshot)) in
        native_snapshots.iter().zip(&direct_snapshots)
    {
        if native_step != direct_step {
            return Err(format!(
                "snapshot step mismatch: native={native_step} direct={direct_step}"
            )
            .into());
        }
        compare_category(
            native_step,
            "recent",
            &native_snapshot.recent,
            &direct_snapshot.recent,
            &mut all_metrics,
        );
        compare_category(
            native_step,
            "frequent",
            &native_snapshot.frequent,
            &direct_snapshot.frequent,
            &mut all_metrics,
        );
        let native_links = links_signature(&native_snapshot.links);
        let direct_links = links_signature(&direct_snapshot.links);
        all_metrics.push((
            native_step.clone(),
            "links".to_string(),
            ExperimentMetricDiff {
                metric: "recent_links_manifest".to_string(),
                native_value: native_links.clone(),
                direct_value: direct_links.clone(),
                equal: native_links == direct_links,
            },
        ));
    }
    for (step, category, diff) in &all_metrics {
        write_tsv_row(
            &mut metrics_file,
            &[
                step.clone(),
                category.clone(),
                diff.metric.clone(),
                diff.native_value.clone(),
                diff.direct_value.clone(),
                diff.equal.to_string(),
            ],
        )?;
    }

    let mut summary: std::collections::BTreeMap<String, (usize, usize, String)> =
        std::collections::BTreeMap::new();
    for (step, category, diff) in &all_metrics {
        let entry = summary
            .entry(diff.metric.clone())
            .or_insert_with(|| (0, 0, String::new()));
        entry.1 += 1;
        if diff.equal {
            entry.0 += 1;
        } else if entry.2.is_empty() {
            entry.2 = format!("{step}/{category}");
        }
    }
    let mut summary_file = File::create(root.join("comparison").join("comparison-summary.tsv"))?;
    writeln!(
        summary_file,
        "metric\tequal_count\ttotal\tfirst_diff_step_category"
    )?;
    for (metric, (equal, total, first_diff)) in &summary {
        write_tsv_row(
            &mut summary_file,
            &[
                metric.clone(),
                equal.to_string(),
                total.to_string(),
                first_diff.clone(),
            ],
        )?;
    }
    let summarize_metrics = |category: &str, names: &[&str]| {
        let mut equal = 0usize;
        let mut total = 0usize;
        let mut diffs = Vec::new();
        for (step, metric_category, diff) in &all_metrics {
            if metric_category == category && names.contains(&diff.metric.as_str()) {
                total += 1;
                if diff.equal {
                    equal += 1;
                } else {
                    diffs.push(format!("{step}/{}", diff.metric));
                }
            }
        }
        (equal, total, diffs)
    };
    checks.check(
        "compare.operations_outcome_match",
        operation_mismatches == 0,
        operation_mismatches,
    )?;
    let frequent_entries = summarize_metrics(
        "frequent",
        &[
            "raw_entry_fields",
            "raw_entry_paths_order",
            "raw_entry_ids",
            "raw_entry_stream_names",
            "numeric_stream_presence",
        ],
    );
    checks.check(
        "compare.frequent.entries_equal_all_steps",
        frequent_entries.1 > 0 && frequent_entries.0 == frequent_entries.1,
        &frequent_entries,
    )?;
    let frequent_header = summarize_metrics(
        "frequent",
        &[
            "header.version",
            "header.declared_entry_count",
            "header.pinned_entry_count",
            "header.header_counter_raw",
            "header.last_entry_id",
            "header.add_delete_action_count",
            "header.diagnostics",
        ],
    );
    checks.check(
        "compare.frequent.header_equal_all_steps",
        frequent_header.1 > 0 && frequent_header.0 == frequent_header.1,
        &frequent_header,
    )?;
    let frequent_ui = summarize_metrics("frequent", &["dlm_ui", "qam_ui"]);
    checks.check(
        "compare.frequent.ui_equal_all_steps",
        frequent_ui.1 > 0 && frequent_ui.0 == frequent_ui.1,
        &frequent_ui,
    )?;
    // Before the first logical vs physical removal, only timestamps and
    // serialization details are allowed to differ in the Recent model.
    let early_diffs: Vec<_> = all_metrics
        .iter()
        .filter(|(step, category, diff)| {
            category == "recent"
                && step.as_str() < "09-"
                && !diff.equal
                && !matches!(
                    diff.metric.as_str(),
                    "file_bytes" | "stream_contents" | "raw_entry_timestamps"
                )
        })
        .map(|(step, _, diff)| (step, &diff.metric))
        .collect();
    checks.check(
        "compare.recent.before_remove",
        early_diffs.is_empty(),
        early_diffs,
    )?;
    check_recent_transitions(checks, &native_snapshots, &targets, true)?;
    check_recent_transitions(checks, &direct_snapshots, &targets, false)?;
    let recent_remove_count_diffs: Vec<_> = all_metrics
        .iter()
        .filter(|(step, category, diff)| {
            category == "recent"
                && diff.metric == "raw_entry_count"
                && (step.starts_with("09-") || step.starts_with("13-"))
        })
        .collect();
    checks.check(
        "compare.recent.remove_semantics_differ_as_expected",
        recent_remove_count_diffs.len() == 2
            && recent_remove_count_diffs
                .iter()
                .all(|(_, _, diff)| !diff.equal),
        (
            recent_remove_count_diffs.len(),
            recent_remove_count_diffs
                .iter()
                .map(|(step, _, diff)| {
                    format!(
                        "{step}:native={}:direct={}",
                        diff.native_value, diff.direct_value
                    )
                })
                .collect::<Vec<_>>(),
        ),
    )?;
    checks.check(
        "compare.observation.within_run_ui_consistency",
        summary
            .get("within_run_dlm_qam_ui_consistency")
            .is_some_and(|(equal, total, _)| equal == total),
        summary.get("within_run_dlm_qam_ui_consistency").cloned(),
    )?;

    restore_recent_from_baseline(baseline_recent)?;
    let restored_recent = DestListManager::parse_file(DestListManager::recent_files_dest_path()?);
    let restored_frequent =
        DestListManager::parse_file(DestListManager::frequent_folders_dest_path()?);
    checks.check(
        "compare.restore.final",
        restored_recent.is_ok() && restored_frequent.is_ok(),
        "restored baseline after comparison",
    )?;
    Ok(())
}

fn open_quick_access_view() -> TestResult<()> {
    let explorer = PathBuf::from(env::var("WINDIR")?).join("explorer.exe");
    Command::new(explorer)
        .arg("shell:::{679f85cb-0220-4080-b29b-5540cc05aab6}")
        .stdin(Stdio::null())
        .stdout(Stdio::null())
        .stderr(Stdio::null())
        .spawn()?;
    std::thread::sleep(Duration::from_secs(3));
    Ok(())
}

fn restart_explorer_with_quick_access_view() -> TestResult<()> {
    stop_explorer_processes()?;
    start_explorer_process()?;
    open_quick_access_view()?;
    std::thread::sleep(Duration::from_secs(2));
    Ok(())
}

fn short_path_name(path: &str) -> String {
    normalized(path)
        .rsplit('\\')
        .next()
        .unwrap_or_default()
        .to_string()
}

fn recent_entry_summary(target: &str) -> TestResult<Option<String>> {
    let recent_path = DestListManager::recent_files_dest_path()?;
    let parsed = DestListManager::parse_file(&recent_path)?;
    let Some(entry) = parsed
        .cfb_entries()
        .iter()
        .find(|entry| normalized(entry.path()) == normalized(target))
    else {
        return Ok(None);
    };
    let stream = parsed.cfb_info().stream(entry.stream_name());
    Ok(Some(format!(
        "id={} stream={} count={} score={:08x} rank={} pin_status={} pin_order={:?} hide={:?} time={:?} checksum_valid={} sps_size={:?} stream_len={:?} stream_md5={:?}",
        entry.entry_id(),
        entry.stream_name(),
        entry.count(),
        entry.score().to_bits(),
        entry.rank(),
        entry.pin_status(),
        entry.pin_order(),
        entry.hide(),
        entry.last_access_filetime(),
        entry.checksum_valid(),
        entry.sps_size(),
        stream.map(|stream| stream.len()),
        stream.map(|stream| format!("{:x}", md5::compute(stream.data()))),
    )))
}

fn shell_has_path(category: QuickAccess, path: &str) -> TestResult<bool> {
    Ok(shell::query(category)?
        .iter()
        .any(|item| normalized(item) == normalized(path)))
}

fn wait_for_shell_state(
    category: QuickAccess,
    path: &str,
    expected: bool,
    timeout: Duration,
) -> TestResult<bool> {
    let _ = wait_until(|| Ok(shell_has_path(category, path)? == expected), timeout)?;
    shell_has_path(category, path)
}

#[test]
#[ignore = "VM-only Recent remove/re-add visibility and Frequent parent-usage display regression"]
fn visibility_verify_vm() -> TestResult {
    let root = guarded_root()?;
    let mut checks = Checks::new(&root)?;
    let verify_dir = root.join("verify");
    fs::create_dir_all(&verify_dir)?;
    let baseline_recent = verify_dir.join("baseline-recent");
    if baseline_recent.exists() {
        fs::remove_dir_all(&baseline_recent)?;
    }
    let original_recent = root.join("original").join("Recent");
    if !original_recent.exists() {
        return Err(format!(
            "missing guest baseline backup: {}",
            original_recent.display()
        )
        .into());
    }
    copy_directory_contents(&original_recent, &baseline_recent)?;

    let native = QuickAccessManager::builder()
        .try_timeout(Duration::from_secs(60))?
        .build();
    let direct = DestListManager::with_timeout(Duration::from_secs(60))?;
    let mut recent_report = File::create(verify_dir.join("recent-remove-readd.tsv"))?;
    writeln!(
        recent_report,
        "manager\tstage\trecent_fields\tshell_visible\tshell_visible_after_delay\tui_visible\tlinks_count"
    )?;

    let recent_parent = root.join("targets").join("verify").join("recent");
    fs::create_dir_all(&recent_parent)?;
    let native_file = recent_parent.join("native-item.txt");
    let direct_file = recent_parent.join("direct-item.txt");
    fs::write(&native_file, b"verify recent native")?;
    fs::write(&direct_file, b"verify recent direct")?;
    let native_target = native_file.to_string_lossy().into_owned();
    let direct_target = direct_file.to_string_lossy().into_owned();

    // Native remove is a logical block. Re-adding the same path must not clear
    // it. Shell enumeration and screenshots are taken after restarting Explorer
    // so the visible UI is loaded from persisted state rather than waiting on a
    // live view refresh.
    restore_recent_from_baseline(&baseline_recent)?;
    open_quick_access_view()?;
    native.add_item(&native_file)?;
    let native_added = wait_until(
        || {
            Ok(native
                .recent_files()?
                .iter()
                .any(|item| normalized(item.path()) == normalized(&native_file)))
        },
        Duration::from_secs(10),
    )?;
    wait_backing_stable()?;
    let added_fields = recent_entry_summary(&native_target)?;
    let added_links = find_windows_recent_links_for_target(&native_target)?.len();
    checks.check(
        "verify.recent.native.added_visible",
        native_added && added_fields.is_some() && added_links > 0,
        (native_added, added_fields, added_links),
    )?;

    native.remove_item(&native_file)?;
    let native_removed = wait_until(
        || {
            Ok(!native
                .recent_files()?
                .iter()
                .any(|item| normalized(item.path()) == normalized(&native_file)))
        },
        Duration::from_secs(10),
    )?;
    wait_backing_stable()?;
    restart_explorer_with_quick_access_view()?;
    let shell_removed = wait_for_shell_state(
        QuickAccess::RecentFiles,
        &native_target,
        false,
        Duration::from_secs(5),
    )?;
    let removed_fields = recent_entry_summary(&native_target)?;
    let removed_links = find_windows_recent_links_for_target(&native_target)?.len();
    let removed_ui = direct
        .ui_entries(QuickAccess::RecentFiles)?
        .iter()
        .any(|entry| normalized(entry.path()) == normalized(&native_file));
    ui_capture(&root, "recent-native-removed")?;
    write_tsv_row(
        &mut recent_report,
        &[
            "native".to_string(),
            "after-remove".to_string(),
            removed_fields
                .clone()
                .unwrap_or_else(|| "<none>".to_string()),
            shell_removed.to_string(),
            shell_removed.to_string(),
            removed_ui.to_string(),
            removed_links.to_string(),
        ],
    )?;
    checks.check(
        "verify.recent.native.remove_is_logical",
        native_removed
            && !shell_removed
            && removed_fields.as_deref().is_some_and(|fields| {
                fields.contains("count=0")
                    && fields.contains("score=00000000")
                    && fields.contains("hide=Some(1)")
            })
            && !removed_ui
            && removed_links > 0,
        (
            removed_fields.clone(),
            shell_removed,
            removed_ui,
            removed_links,
        ),
    )?;

    native.add_item(&native_file)?;
    let native_readd_visible = wait_until(
        || {
            Ok(native
                .recent_files()?
                .iter()
                .any(|item| normalized(item.path()) == normalized(&native_file)))
        },
        Duration::from_secs(5),
    )?;
    wait_backing_stable()?;
    restart_explorer_with_quick_access_view()?;
    let shell_readded = wait_for_shell_state(
        QuickAccess::RecentFiles,
        &native_target,
        true,
        Duration::from_secs(3),
    )?;
    std::thread::sleep(Duration::from_secs(2));
    let shell_readded_after_delay = wait_for_shell_state(
        QuickAccess::RecentFiles,
        &native_target,
        true,
        Duration::from_secs(3),
    )?;
    let readded_fields = recent_entry_summary(&native_target)?;
    let readded_links = find_windows_recent_links_for_target(&native_target)?.len();
    let readded_ui = direct
        .ui_entries(QuickAccess::RecentFiles)?
        .iter()
        .any(|entry| normalized(entry.path()) == normalized(&native_file));
    ui_capture(&root, "recent-native-readded")?;
    write_tsv_row(
        &mut recent_report,
        &[
            "native".to_string(),
            "after-readd".to_string(),
            readded_fields
                .clone()
                .unwrap_or_else(|| "<none>".to_string()),
            shell_readded.to_string(),
            shell_readded_after_delay.to_string(),
            readded_ui.to_string(),
            readded_links.to_string(),
        ],
    )?;
    checks.check(
        "verify.recent.native.readd_keeps_parameters_and_hidden",
        !native_readd_visible
            && !shell_readded
            && !shell_readded_after_delay
            && !readded_ui
            && readded_fields == removed_fields
            && readded_links == removed_links,
        (
            removed_fields,
            readded_fields,
            native_readd_visible,
            shell_readded,
            shell_readded_after_delay,
            readded_ui,
            readded_links,
        ),
    )?;

    // Direct remove is physical. Re-adding the same path creates a new entry id
    // and stream, and the item is visible in Shell and UI again.
    restore_recent_from_baseline(&baseline_recent)?;
    open_quick_access_view()?;
    direct.add_recent_file(&direct_file)?;
    wait_backing_stable()?;
    let direct_added_fields = recent_entry_summary(&direct_target)?;
    let direct_added_links = find_windows_recent_links_for_target(&direct_target)?.len();
    checks.check(
        "verify.recent.direct.added",
        direct_added_fields.is_some() && direct_added_links > 0,
        (direct_added_fields.clone(), direct_added_links),
    )?;

    direct.remove_entry(&direct_file, QuickAccess::RecentFiles)?;
    wait_backing_stable()?;
    restart_explorer_with_quick_access_view()?;
    let shell_direct_removed = wait_for_shell_state(
        QuickAccess::RecentFiles,
        &direct_target,
        false,
        Duration::from_secs(5),
    )?;
    let direct_removed_fields = recent_entry_summary(&direct_target)?;
    let direct_removed_links = find_windows_recent_links_for_target(&direct_target)?.len();
    ui_capture(&root, "recent-direct-removed")?;
    write_tsv_row(
        &mut recent_report,
        &[
            "direct".to_string(),
            "after-remove".to_string(),
            direct_removed_fields
                .clone()
                .unwrap_or_else(|| "<none>".to_string()),
            shell_direct_removed.to_string(),
            shell_direct_removed.to_string(),
            "false".to_string(),
            direct_removed_links.to_string(),
        ],
    )?;
    checks.check(
        "verify.recent.direct.remove_is_physical",
        direct_removed_fields.is_none() && !shell_direct_removed && direct_removed_links == 0,
        (
            direct_removed_fields,
            shell_direct_removed,
            direct_removed_links,
        ),
    )?;

    direct.add_recent_file(&direct_file)?;
    wait_backing_stable()?;
    restart_explorer_with_quick_access_view()?;
    let shell_direct_readded = wait_for_shell_state(
        QuickAccess::RecentFiles,
        &direct_target,
        true,
        Duration::from_secs(5),
    )?;
    let direct_readded_fields = recent_entry_summary(&direct_target)?;
    let direct_readded_links = find_windows_recent_links_for_target(&direct_target)?.len();
    let direct_readded_ui = direct
        .ui_entries(QuickAccess::RecentFiles)?
        .iter()
        .any(|entry| normalized(entry.path()) == normalized(&direct_file));
    ui_capture(&root, "recent-direct-readded")?;
    write_tsv_row(
        &mut recent_report,
        &[
            "direct".to_string(),
            "after-readd".to_string(),
            direct_readded_fields
                .clone()
                .unwrap_or_else(|| "<none>".to_string()),
            shell_direct_readded.to_string(),
            shell_direct_readded.to_string(),
            direct_readded_ui.to_string(),
            direct_readded_links.to_string(),
        ],
    )?;
    checks.check(
        "verify.recent.direct.readd_is_new_visible_entry",
        direct_readded_fields.is_some()
            && shell_direct_readded
            && direct_readded_ui
            && direct_readded_links > 0
            && direct_readded_fields != direct_added_fields,
        (
            direct_added_fields,
            direct_readded_fields,
            shell_direct_readded,
            direct_readded_ui,
            direct_readded_links,
        ),
    )?;

    // Parent-folder usage from both paths on one baseline Frequent table. After
    // both entries exist their ranks must differ only by insertion order, and
    // the visible Shell/DLM orders must agree with the normalized rank order.
    restore_recent_from_baseline(&baseline_recent)?;
    open_quick_access_view()?;
    let baseline_frequent =
        DestListManager::parse_file(DestListManager::frequent_folders_dest_path()?)?;
    let baseline_unpinned = baseline_frequent
        .cfb_entries()
        .iter()
        .filter(|entry| !entry.is_pinned())
        .count();
    let baseline_pinned = baseline_frequent
        .cfb_entries()
        .iter()
        .filter(|entry| entry.is_pinned())
        .count();
    let display_dir = root.join("targets").join("verify").join("display");
    let native_parent = display_dir.join("native-display-parent");
    let direct_parent = display_dir.join("direct-display-parent");
    fs::create_dir_all(&native_parent)?;
    fs::create_dir_all(&direct_parent)?;
    let native_display_file = native_parent.join("file.txt");
    let direct_display_file = direct_parent.join("file.txt");
    fs::write(&native_display_file, b"display native")?;
    fs::write(&direct_display_file, b"display direct")?;
    let native_parent_string = native_parent.to_string_lossy().into_owned();
    let direct_parent_string = direct_parent.to_string_lossy().into_owned();

    native.add_item(&native_display_file)?;
    let native_parent_created = wait_until(
        || {
            Ok(direct
                .entries(QuickAccess::FrequentFolders)?
                .iter()
                .any(|entry| normalized(entry.path()) == normalized(&native_parent_string)))
        },
        Duration::from_secs(10),
    )?;
    checks.require(
        "verify.frequent.native_parent_created",
        native_parent_created,
        &native_parent,
    )?;
    wait_backing_stable()?;
    let native_parent_entry = direct
        .entries(QuickAccess::FrequentFolders)?
        .into_iter()
        .find(|entry| normalized(entry.path()) == normalized(&native_parent_string))
        .ok_or("missing native display parent")?;
    let native_parent_rank = native_parent_entry.rank();
    let action_before_direct =
        DestListManager::parse_file(DestListManager::frequent_folders_dest_path()?)?
            .dest_list()
            .add_delete_action_count();

    direct.add_recent_file(&direct_display_file)?;
    wait_backing_stable()?;
    let frequent_parsed =
        DestListManager::parse_file(DestListManager::frequent_folders_dest_path()?)?;
    let direct_parent_entry = frequent_parsed
        .cfb_entries()
        .iter()
        .find(|entry| normalized(entry.path()) == normalized(&direct_parent_string))
        .ok_or("missing direct display parent")?;
    let direct_parent_rank = direct_parent_entry.rank();
    let action_after_direct = frequent_parsed.dest_list().add_delete_action_count();
    let mut pinned_ranks: Vec<i32> = frequent_parsed
        .cfb_entries()
        .iter()
        .filter(|entry| entry.is_pinned())
        .map(|entry| entry.rank())
        .collect();
    pinned_ranks.sort_unstable();
    let expected_pinned_ranks: Vec<i32> = (0..baseline_pinned)
        .map(|offset| i32::try_from(baseline_unpinned + 2 + offset).unwrap_or(i32::MAX))
        .collect();
    checks.check(
        "verify.frequent.parent_usage_rank_and_action_match_native",
        native_parent_rank == i32::try_from(baseline_unpinned).unwrap_or(i32::MAX)
            && direct_parent_rank == i32::try_from(baseline_unpinned + 1).unwrap_or(i32::MAX)
            && action_after_direct == action_before_direct + 2
            && pinned_ranks == expected_pinned_ranks,
        (
            native_parent_rank,
            direct_parent_rank,
            action_before_direct,
            action_after_direct,
            pinned_ranks,
            expected_pinned_ranks,
        ),
    )?;

    for parent in [&native_parent, &direct_parent] {
        direct.update_item(
            parent.as_path(),
            QuickAccess::FrequentFolders,
            DestListItemUpdate::new()
                .with_access_count(3)
                .with_score(3.0),
        )?;
    }
    wait_backing_stable()?;
    restart_explorer_with_quick_access_view()?;
    let shell_native_visible = wait_for_shell_state(
        QuickAccess::FrequentFolders,
        &native_parent_string,
        true,
        Duration::from_secs(15),
    )?;
    let shell_direct_visible = wait_for_shell_state(
        QuickAccess::FrequentFolders,
        &direct_parent_string,
        true,
        Duration::from_secs(15),
    )?;
    std::thread::sleep(Duration::from_secs(2));
    let shell_frequent = shell::query(QuickAccess::FrequentFolders)?;
    let dlm_ui = direct.ui_entries(QuickAccess::FrequentFolders)?;
    let qam_items = native.frequent_folders()?;
    let mut expected_baseline_unpinned: Vec<_> = baseline_frequent
        .cfb_entries()
        .iter()
        .filter(|entry| !entry.is_pinned() && entry.score() > 0.0)
        .collect();
    expected_baseline_unpinned.sort_by_key(|entry| entry.rank() as u32);
    let mut expected_unpinned: Vec<String> = expected_baseline_unpinned
        .iter()
        .map(|entry| short_path_name(entry.path()))
        .collect();
    expected_unpinned.push("native-display-parent".to_string());
    expected_unpinned.push("direct-display-parent".to_string());
    let visible_unpinned: Vec<String> = shell_frequent
        .iter()
        .map(|path| short_path_name(path))
        .filter(|name| expected_unpinned.contains(name))
        .collect();
    let dlm_visible_unpinned: Vec<String> = dlm_ui
        .iter()
        .map(|entry| short_path_name(entry.path()))
        .filter(|name| expected_unpinned.contains(name))
        .collect();
    let qam_order: Vec<String> = qam_items
        .iter()
        .map(|item| short_path_name(&item.path().to_string_lossy()))
        .filter(|name| expected_unpinned.contains(name))
        .collect();
    let mut display_report = File::create(verify_dir.join("frequent-display-order.tsv"))?;
    writeln!(
        display_report,
        "source\torder\tnative_parent_rank\tdirect_parent_rank"
    )?;
    for (source, order) in [
        ("shell", &visible_unpinned),
        ("dlm_ui", &dlm_visible_unpinned),
        ("qam_ui", &qam_order),
    ] {
        write_tsv_row(
            &mut display_report,
            &[
                source.to_string(),
                order.join("|"),
                native_parent_rank.to_string(),
                direct_parent_rank.to_string(),
            ],
        )?;
    }
    checks.check(
        "verify.frequent.visible_order",
        shell_native_visible
            && shell_direct_visible
            && visible_unpinned == expected_unpinned
            && dlm_visible_unpinned == expected_unpinned
            && qam_order == expected_unpinned,
        (
            &visible_unpinned,
            &dlm_visible_unpinned,
            &qam_order,
            &expected_unpinned,
        ),
    )?;
    ui_capture(&root, "frequent-visible")?;
    checks.check("suite.completed", true, "visibility verification complete")?;
    if checks.failures != 0 {
        return Err(format!("{} / {} checks failed", checks.failures, checks.count).into());
    }
    Ok(())
}

#[test]
#[ignore = "VM-only existing folder usage coalescing and display parity regression"]
fn existing_usage_display_vm() -> TestResult {
    let root = guarded_root()?;
    let mut checks = Checks::new(&root)?;
    let verify_dir = root.join("verify");
    fs::create_dir_all(&verify_dir)?;
    let baseline_recent = verify_dir.join("baseline-recent");
    if baseline_recent.exists() {
        fs::remove_dir_all(&baseline_recent)?;
    }
    copy_directory_contents(&root.join("original").join("Recent"), &baseline_recent)?;
    let native = QuickAccessManager::builder()
        .try_timeout(Duration::from_secs(60))?
        .build();
    let direct = DestListManager::with_timeout(Duration::from_secs(60))?;
    restore_recent_from_baseline(&baseline_recent)?;
    open_quick_access_view()?;
    wait_backing_stable()?;

    let targets = root.join("targets").join("existing-usage");
    let native_parent = targets.join("existing-native-parent");
    let direct_parent = targets.join("existing-direct-parent");
    fs::create_dir_all(&native_parent)?;
    fs::create_dir_all(&direct_parent)?;
    let native_first = native_parent.join("first.txt");
    let native_second = native_parent.join("second.txt");
    let direct_first = direct_parent.join("first.txt");
    let direct_second = direct_parent.join("second.txt");
    fs::write(&native_first, b"native first")?;
    fs::write(&native_second, b"native second")?;
    fs::write(&direct_first, b"direct first")?;
    fs::write(&direct_second, b"direct second")?;
    let native_parent_string = native_parent.to_string_lossy().into_owned();
    let direct_parent_string = direct_parent.to_string_lossy().into_owned();

    native.add_item(&native_first)?;
    wait_until(
        || {
            Ok(direct
                .entries(QuickAccess::FrequentFolders)?
                .iter()
                .any(|entry| normalized(entry.path()) == normalized(&native_parent_string)))
        },
        Duration::from_secs(10),
    )?;
    wait_backing_stable()?;
    direct.add_recent_file(&direct_first)?;
    wait_until(
        || {
            Ok(direct
                .entries(QuickAccess::FrequentFolders)?
                .iter()
                .any(|entry| normalized(entry.path()) == normalized(&direct_parent_string)))
        },
        Duration::from_secs(10),
    )?;
    wait_backing_stable()?;
    for parent in [&native_parent, &direct_parent] {
        direct.update_item(
            parent.as_path(),
            QuickAccess::FrequentFolders,
            DestListItemUpdate::new()
                .with_access_count(2)
                .with_score(2.0),
        )?;
    }
    wait_backing_stable()?;
    std::thread::sleep(Duration::from_secs(32));
    native.add_item(&native_second)?;
    let native_updated = wait_until(
        || {
            Ok(direct
                .entries(QuickAccess::FrequentFolders)?
                .iter()
                .find(|entry| normalized(entry.path()) == normalized(&native_parent_string))
                .is_some_and(|entry| entry.count() == 3 && entry.score() == 3.0))
        },
        Duration::from_secs(5),
    )?;
    wait_backing_stable()?;
    direct.add_recent_file(&direct_second)?;
    wait_backing_stable()?;
    let entries = direct.entries(QuickAccess::FrequentFolders)?;
    let native_entry = entries
        .iter()
        .find(|entry| normalized(entry.path()) == normalized(&native_parent_string));
    let direct_entry = entries
        .iter()
        .find(|entry| normalized(entry.path()) == normalized(&direct_parent_string));
    let native_summary = native_entry
        .map(|entry| format!("count={} score={}", entry.count(), entry.score()))
        .unwrap_or_else(|| "<missing>".to_string());
    let direct_summary = direct_entry
        .map(|entry| format!("count={} score={}", entry.count(), entry.score()))
        .unwrap_or_else(|| "<missing>".to_string());
    let direct_updated =
        direct_entry.is_some_and(|entry| entry.count() == 3 && entry.score() == 3.0);
    let raw_order = entries
        .iter()
        .map(|entry| short_path_name(entry.path()))
        .collect::<Vec<_>>()
        .join("|");
    let ui = direct.ui_entries(QuickAccess::FrequentFolders)?;
    let ui_native = ui
        .iter()
        .any(|entry| normalized(entry.path()) == normalized(&native_parent));
    let ui_direct = ui
        .iter()
        .any(|entry| normalized(entry.path()) == normalized(&direct_parent));
    restart_explorer_with_quick_access_view()?;
    let shell_native = wait_for_shell_state(
        QuickAccess::FrequentFolders,
        &native_parent_string,
        true,
        Duration::from_secs(5),
    )?;
    let shell_direct = shell_has_path(QuickAccess::FrequentFolders, &direct_parent_string)?;
    let report = format!(
        "native_summary={native_summary}\ndirect_summary={direct_summary}\nraw_order={raw_order}\nui_native={ui_native}\nui_direct={ui_direct}\nshell_native={shell_native}\nshell_direct={shell_direct}\n"
    );
    fs::write(verify_dir.join("existing-usage-display.txt"), &report)?;
    checks.check(
        "existing_usage.update_and_display_parity",
        native_updated && direct_updated && ui_native && ui_direct && shell_native && shell_direct,
        (
            &native_summary,
            &direct_summary,
            &raw_order,
            ui_native,
            ui_direct,
            shell_native,
            shell_direct,
        ),
    )?;
    restore_recent_from_baseline(&baseline_recent)?;
    checks.check("suite.completed", true, report)?;
    if checks.failures != 0 {
        return Err(format!("{} / {} checks failed", checks.failures, checks.count).into());
    }
    Ok(())
}

#[test]
#[ignore = "VM-only QuickAccessManager vs DestListManager self-test and replication experiment"]
fn manager_comparison_vm() -> TestResult {
    let root = guarded_root()?;
    let mut checks = Checks::new(&root)?;
    let baseline_recent = root.join("comparison").join("baseline-recent");
    if baseline_recent.exists() {
        fs::remove_dir_all(&baseline_recent)?;
    }
    let original_recent = root.join("original").join("Recent");
    if !original_recent.exists() {
        return Err(format!(
            "missing guest baseline backup: {}",
            original_recent.display()
        )
        .into());
    }
    copy_directory_contents(&original_recent, &baseline_recent)?;

    run_destlist_manager_self_test(&mut checks, &root, &baseline_recent)?;
    checks.check(
        "dlm.self_test.completed",
        true,
        "DestListManager self checks complete",
    )?;
    run_manager_comparison(&mut checks, &root, &baseline_recent)?;
    checks.check(
        "suite.completed",
        true,
        "DestListManager self-test and manager comparison complete",
    )?;
    if checks.failures != 0 {
        return Err(format!("{} / {} checks failed", checks.failures, checks.count).into());
    }
    Ok(())
}

fn p0_link_inventory() -> TestResult<Vec<(String, Option<String>)>> {
    let recent = PathBuf::from(env::var("APPDATA")?).join("Microsoft\\Windows\\Recent");
    let mut links = Vec::new();
    if !recent.exists() {
        return Ok(links);
    }
    for entry in fs::read_dir(&recent)? {
        let entry = entry?;
        let path = entry.path();
        if !entry.file_type()?.is_file() {
            continue;
        }
        if !path
            .extension()
            .is_some_and(|extension| extension.eq_ignore_ascii_case("lnk"))
        {
            continue;
        }
        let name = entry.file_name().to_string_lossy().into_owned();
        let target = resolve_lnk_target(&path)?;
        links.push((name, target));
    }
    links.sort_by(|left, right| left.0.cmp(&right.0));
    Ok(links)
}

fn p0_inventory_text(links: &[(String, Option<String>)]) -> String {
    links
        .iter()
        .map(|(name, target)| format!("{name}->{}", target.as_deref().unwrap_or("<unresolved>")))
        .collect::<Vec<_>>()
        .join("; ")
}

fn p0_write_inventory(
    directory: &Path,
    name: &str,
    links: &[(String, Option<String>)],
) -> TestResult<()> {
    let mut text = String::from("name\ttarget\n");
    for (link, target) in links {
        text.push_str(link);
        text.push('\t');
        text.push_str(target.as_deref().unwrap_or("<unresolved>"));
        text.push('\n');
    }
    fs::write(directory.join(name), text)?;
    Ok(())
}

fn p0_record(
    report: &mut File,
    text: &mut File,
    case: &str,
    stage: &str,
    result: &str,
    variant: &str,
    detail: &str,
) -> TestResult<()> {
    write_tsv_row(
        report,
        &[
            case.to_string(),
            stage.to_string(),
            result.to_string(),
            variant.to_string(),
            detail.to_string(),
        ],
    )?;
    writeln!(
        text,
        "[{case}/{stage}] result={result} variant={variant} {detail}"
    )?;
    report.flush()?;
    text.flush()?;
    Ok(())
}

fn p0_error_variant<T>(result: &WincentResult<T>) -> String {
    match result {
        Ok(_) => "Ok".to_string(),
        Err(error) => outcome_variant(error),
    }
}

#[test]
#[ignore = "VM-only P0 write correctness and data consistency boundary experiment"]
fn p0_boundaries_vm() -> TestResult {
    let root = guarded_root()?;
    let mut checks = Checks::new(&root)?;
    let p0 = root.join("p0");
    fs::create_dir_all(&p0)?;
    let baseline_recent = p0.join("baseline-recent");
    if baseline_recent.exists() {
        fs::remove_dir_all(&baseline_recent)?;
    }
    copy_directory_contents(&root.join("original").join("Recent"), &baseline_recent)?;

    let recent_path = DestListManager::recent_files_dest_path()?;
    let frequent_path = DestListManager::frequent_folders_dest_path()?;
    let direct = DestListManager::with_timeout(Duration::from_secs(60))?;
    let native = QuickAccessManager::builder()
        .try_timeout(Duration::from_secs(60))?
        .build();
    let mut report = File::create(root.join("p0-boundaries.tsv"))?;
    writeln!(report, "case\tstage\tresult\tvariant\tdetail")?;
    let mut story = File::create(root.join("p0-boundaries.txt"))?;
    writeln!(
        story,
        "P0 write correctness and data consistency VM experiment"
    )?;

    let targets = p0.join("targets");
    fs::create_dir_all(&targets)?;

    // 1. File and parent directory share the same shortcut candidate name.
    let same_parent = targets.join("same").join("Report");
    fs::create_dir_all(&same_parent)?;
    let same_file = same_parent.join("Report.txt");
    fs::write(&same_file, b"p0 same name fixture")?;

    restore_recent_from_baseline(&baseline_recent)?;
    let native_same_result = native.add_item(&same_file);
    let native_same_seen = wait_until(
        || Ok(direct.contains_path(&same_file, QuickAccess::RecentFiles)?),
        Duration::from_secs(10),
    )?;
    wait_backing_stable()?;
    let native_same_links = p0_link_inventory()?;
    p0_write_inventory(&p0, "same-native-links.tsv", &native_same_links)?;
    fs::write(p0.join("same-native-recent.cfb"), fs::read(&recent_path)?)?;
    fs::write(
        p0.join("same-native-frequent.cfb"),
        fs::read(&frequent_path)?,
    )?;
    let native_file_links = find_windows_recent_links_for_target(&same_file.to_string_lossy())?;
    let native_parent_links = find_windows_recent_links_for_target(&same_parent.to_string_lossy())?;
    p0_record(
        &mut report,
        &mut story,
        "same-name",
        "native",
        if native_same_result.is_ok() {
            "ok"
        } else {
            "error"
        },
        &p0_error_variant(&native_same_result),
        &format!(
            "seen={native_same_seen} file_links={:?} parent_links={:?} inventory={}",
            native_file_links,
            native_parent_links,
            p0_inventory_text(&native_same_links)
        ),
    )?;
    checks.require(
        "p0.same_name.native_creates_both_links",
        native_same_seen
            && !native_file_links.is_empty()
            && !native_parent_links.is_empty()
            && native_file_links
                .iter()
                .all(|link| native_parent_links.iter().all(|parent| parent != link)),
        (&native_file_links, &native_parent_links, &native_same_links),
    )?;

    restore_recent_from_baseline(&baseline_recent)?;
    let direct_same_result = direct.add_recent_file(&same_file);
    wait_backing_stable()?;
    let direct_same_links = p0_link_inventory()?;
    p0_write_inventory(&p0, "same-direct-links.tsv", &direct_same_links)?;
    fs::write(p0.join("same-direct-recent.cfb"), fs::read(&recent_path)?)?;
    fs::write(
        p0.join("same-direct-frequent.cfb"),
        fs::read(&frequent_path)?,
    )?;
    let direct_file_links = find_windows_recent_links_for_target(&same_file.to_string_lossy())?;
    let direct_parent_links = find_windows_recent_links_for_target(&same_parent.to_string_lossy())?;
    let direct_same_recent_entries = direct.entries(QuickAccess::RecentFiles)?;
    let direct_same_frequent_entries = direct.entries(QuickAccess::FrequentFolders)?;
    let direct_same_file_entry = direct_same_recent_entries.iter().any(|entry| {
        entry.path() == same_file.to_string_lossy()
            || entry.raw_path() == same_file.to_string_lossy()
    });
    let direct_same_parent_entry = direct_same_frequent_entries.iter().any(|entry| {
        entry.path() == same_parent.to_string_lossy()
            || entry.raw_path() == same_parent.to_string_lossy()
    });
    let direct_report_name_count = direct_same_links
        .iter()
        .filter(|(name, _)| name.eq_ignore_ascii_case("Report.lnk"))
        .count();
    p0_record(
        &mut report,
        &mut story,
        "same-name",
        "direct",
        if direct_same_result.is_ok() {
            "ok"
        } else {
            "error"
        },
        &p0_error_variant(&direct_same_result),
        &format!(
            "file_links={:?} parent_links={:?} report_lnk_count={} file_entry={} parent_entry={} inventory={}",
            direct_file_links,
            direct_parent_links,
            direct_report_name_count,
            direct_same_file_entry,
            direct_same_parent_entry,
            p0_inventory_text(&direct_same_links)
        ),
    )?;
    checks.check(
        "p0.same_name.direct_preserves_file_and_parent_links",
        direct_same_result.is_ok()
            && direct_same_file_entry
            && direct_same_parent_entry
            && direct_file_links.len() == 1
            && direct_parent_links.len() == 1
            && direct_file_links[0] != direct_parent_links[0]
            && direct_report_name_count == 1,
        (
            &direct_same_result,
            &direct_file_links,
            &direct_parent_links,
            direct_report_name_count,
            &direct_same_links,
        ),
    )?;

    // 2. Relative paths are absolute on disk; unsupported roots fail before commit.
    let rel_cwd = targets.join("relative").join("cwd");
    let rel_sub = rel_cwd.join("sub");
    fs::create_dir_all(&rel_sub)?;
    let rel_dot_file = rel_cwd.join("rel-file.txt");
    let rel_file = rel_sub.join("rel-file.txt");
    fs::write(&rel_dot_file, b"p0 relative dot fixture")?;
    fs::write(&rel_file, b"p0 relative subdir fixture")?;

    restore_recent_from_baseline(&baseline_recent)?;
    let rel_dot_recent_before = fs::read(&recent_path)?;
    let rel_dot_frequent_before = fs::read(&frequent_path)?;
    let saved_cwd = env::current_dir()?;
    env::set_current_dir(&rel_cwd)?;
    let rel_dot_result = direct.add_recent_file(Path::new(".\\rel-file.txt"));
    env::set_current_dir(&saved_cwd)?;
    wait_backing_stable()?;
    let rel_dot_recent_after = fs::read(&recent_path)?;
    let rel_dot_frequent_after = fs::read(&frequent_path)?;
    let rel_dot_entries = direct.entries(QuickAccess::RecentFiles)?;
    let rel_dot_entry = rel_dot_entries
        .iter()
        .find(|entry| entry.raw_path().contains("rel-file.txt"))
        .map(|entry| format!("raw_path={} path={}", entry.raw_path(), entry.path()));
    let rel_dot_links = find_windows_recent_links_for_target(&rel_dot_file.to_string_lossy())?;
    let (rel_dot_step, rel_dot_source) = match &rel_dot_result {
        Err(WincentError::DestListPostCommit { step, source, .. }) => {
            (*step, outcome_variant(source))
        }
        _ => ("", p0_error_variant(&rel_dot_result)),
    };
    p0_record(
        &mut report,
        &mut story,
        "relative-path",
        "direct-dot",
        if rel_dot_result.is_ok() {
            "ok"
        } else {
            "error"
        },
        &p0_error_variant(&rel_dot_result),
        &format!(
            "step={rel_dot_step} source={rel_dot_source} recent_changed={} frequent_changed={} entry={rel_dot_entry:?} file_links={:?}",
            rel_dot_recent_after != rel_dot_recent_before,
            rel_dot_frequent_after != rel_dot_frequent_before,
            rel_dot_links
        ),
    )?;
    checks.check(
        "p0.relative_path.dot_is_absolute_and_has_links",
        rel_dot_result.is_ok()
            && rel_dot_recent_after != rel_dot_recent_before
            && rel_dot_frequent_after != rel_dot_frequent_before
            && rel_dot_entries.iter().any(|entry| {
                entry.raw_path() == rel_dot_file.to_string_lossy()
                    && Path::new(entry.raw_path()).is_absolute()
            })
            && rel_dot_links.len() == 1,
        (
            &rel_dot_result,
            &rel_dot_entry,
            &rel_dot_links,
            rel_dot_recent_after == rel_dot_recent_before,
            rel_dot_frequent_after == rel_dot_frequent_before,
        ),
    )?;

    restore_recent_from_baseline(&baseline_recent)?;
    let rel_sub_recent_before = fs::read(&recent_path)?;
    let rel_sub_frequent_before = fs::read(&frequent_path)?;
    let saved_cwd = env::current_dir()?;
    env::set_current_dir(&rel_cwd)?;
    let rel_sub_result = direct.add_recent_file(Path::new("sub\\rel-file.txt"));
    env::set_current_dir(&saved_cwd)?;
    wait_backing_stable()?;
    let rel_sub_recent_after = fs::read(&recent_path)?;
    let rel_sub_frequent_after = fs::read(&frequent_path)?;
    let rel_sub_entries = direct.entries(QuickAccess::RecentFiles)?;
    let rel_sub_entry = rel_sub_entries
        .iter()
        .find(|entry| entry.raw_path().contains("rel-file.txt"))
        .map(|entry| (entry.raw_path().to_string(), entry.path().to_string()));
    let rel_sub_links = p0_link_inventory()?;
    p0_write_inventory(&p0, "relative-direct-links.tsv", &rel_sub_links)?;
    fs::write(
        p0.join("relative-direct-recent.cfb"),
        fs::read(&recent_path)?,
    )?;
    p0_record(
        &mut report,
        &mut story,
        "relative-path",
        "direct-subdir",
        if rel_sub_result.is_ok() {
            "ok"
        } else {
            "error"
        },
        &p0_error_variant(&rel_sub_result),
        &format!(
            "entry={rel_sub_entry:?} relative_raw_persisted={} inventory={}",
            rel_sub_entry
                .as_ref()
                .is_some_and(|(raw, _)| !Path::new(raw).is_absolute()),
            p0_inventory_text(&rel_sub_links)
        ),
    )?;
    let rel_sub_consistent = rel_sub_result.is_ok()
        && rel_sub_entry.as_ref().is_some_and(|(raw, _)| {
            raw == rel_file.to_string_lossy().as_ref() && Path::new(raw).is_absolute()
        })
        && find_windows_recent_links_for_target(&rel_file.to_string_lossy())?.len() == 1;
    checks.check(
        "p0.relative_path.subdir_result_consistent",
        rel_sub_consistent,
        (
            &rel_sub_result,
            &rel_sub_entry,
            &rel_sub_links,
            rel_sub_recent_after == rel_sub_recent_before,
            rel_sub_frequent_after == rel_sub_frequent_before,
        ),
    )?;

    restore_recent_from_baseline(&baseline_recent)?;
    let saved_cwd = env::current_dir()?;
    env::set_current_dir(&rel_cwd)?;
    let native_rel_result = native.add_item(Path::new(".\\rel-file.txt"));
    env::set_current_dir(&saved_cwd)?;
    let native_rel_seen = wait_until(
        || Ok(direct.contains_path(&rel_dot_file, QuickAccess::RecentFiles)?),
        Duration::from_secs(10),
    )?;
    wait_backing_stable()?;
    let native_rel_entries = direct.entries(QuickAccess::RecentFiles)?;
    let native_rel_entry = native_rel_entries
        .iter()
        .find(|entry| normalized(entry.path()) == normalized(&rel_dot_file))
        .map(|entry| (entry.raw_path().to_string(), entry.path().to_string()));
    let native_rel_links = p0_link_inventory()?;
    p0_write_inventory(&p0, "relative-native-links.tsv", &native_rel_links)?;
    p0_record(
        &mut report,
        &mut story,
        "relative-path",
        "native",
        if native_rel_result.is_ok() {
            "ok"
        } else {
            "error"
        },
        &p0_error_variant(&native_rel_result),
        &format!(
            "seen={native_rel_seen} entry={native_rel_entry:?} absolute_raw={} inventory={}",
            native_rel_entry
                .as_ref()
                .is_some_and(|(raw, _)| Path::new(raw).is_absolute()),
            p0_inventory_text(&native_rel_links)
        ),
    )?;
    checks.check(
        "p0.relative_path.native_resolves_value_to_absolute",
        native_rel_result.is_ok()
            && native_rel_seen
            && native_rel_entry
                .as_ref()
                .is_some_and(|(raw, _)| Path::new(raw).is_absolute())
            && !find_windows_recent_links_for_target(&rel_dot_file.to_string_lossy())?.is_empty(),
        (&native_rel_result, &native_rel_entry),
    )?;

    restore_recent_from_baseline(&baseline_recent)?;
    let root_folder_frequent_before = fs::read(&frequent_path)?;
    let root_folder_result = direct.add_frequent_folder(Path::new("C:\\"));
    wait_backing_stable()?;
    let root_folder_frequent_after = fs::read(&frequent_path)?;
    let root_folder_entries = direct.entries(QuickAccess::FrequentFolders)?;
    let root_folder_entry = root_folder_entries
        .iter()
        .find(|entry| entry.raw_path() == "C:\\" || entry.path() == "C:\\")
        .map(|entry| format!("raw_path={} path={}", entry.raw_path(), entry.path()));
    p0_record(
        &mut report,
        &mut story,
        "drive-root",
        "direct-folder",
        if root_folder_result.is_ok() {
            "ok"
        } else {
            "error"
        },
        &p0_error_variant(&root_folder_result),
        &format!(
            "frequent_changed={} entry={root_folder_entry:?}",
            root_folder_frequent_after != root_folder_frequent_before
        ),
    )?;
    checks.check(
        "p0.drive_root.folder_rejected_before_commit",
        matches!(&root_folder_result, Err(WincentError::InvalidPath(_)))
            && root_folder_frequent_after == root_folder_frequent_before
            && root_folder_entry.is_none(),
        (&root_folder_result, &root_folder_entry),
    )?;

    let root_file = fs::read_dir("C:\\")?
        .filter_map(Result::ok)
        .map(|entry| entry.path())
        .find(|path| path.is_file())
        .ok_or("no existing drive-root file available for the P0 experiment")?;
    restore_recent_from_baseline(&baseline_recent)?;
    let root_file_recent_before = fs::read(&recent_path)?;
    let root_file_frequent_before = fs::read(&frequent_path)?;
    let root_file_result = direct.add_recent_file(&root_file);
    wait_backing_stable()?;
    let root_file_recent_after = fs::read(&recent_path)?;
    let root_file_frequent_after = fs::read(&frequent_path)?;
    let root_file_links = find_windows_recent_links_for_target(&root_file.to_string_lossy())?;
    let root_file_entry = direct
        .entries(QuickAccess::RecentFiles)?
        .iter()
        .find(|entry| entry.raw_path() == root_file.to_string_lossy())
        .map(|entry| format!("raw_path={} path={}", entry.raw_path(), entry.path()));
    p0_record(
        &mut report,
        &mut story,
        "drive-root",
        "direct-file",
        if root_file_result.is_ok() {
            "ok"
        } else {
            "error"
        },
        &p0_error_variant(&root_file_result),
        &format!(
            "recent_changed={} frequent_changed={} entry={root_file_entry:?} links={:?}",
            root_file_recent_after != root_file_recent_before,
            root_file_frequent_after != root_file_frequent_before,
            root_file_links
        ),
    )?;
    checks.check(
        "p0.drive_root.file_rejected_without_cfb_change_or_partial_links",
        matches!(&root_file_result, Err(WincentError::InvalidPath(_)))
            && root_file_recent_after == root_file_recent_before
            && root_file_frequent_after == root_file_frequent_before
            && root_file_entry.is_none()
            && root_file_links.is_empty(),
        (
            &root_file_result,
            &root_file_entry,
            &root_file_links,
            root_file_recent_after == root_file_recent_before,
            root_file_frequent_after == root_file_frequent_before,
        ),
    )?;

    // 3. Dual-table add: Recent commit succeeds, Frequent commit fails.
    let dual_parent = targets.join("dual").join("dual-parent");
    fs::create_dir_all(&dual_parent)?;
    let dual_file = dual_parent.join("dual-file.txt");
    fs::write(&dual_file, b"p0 dual table fixture")?;
    restore_recent_from_baseline(&baseline_recent)?;
    let dual_recent_before = fs::read(&recent_path)?;
    let dual_frequent_before = fs::read(&frequent_path)?;
    let hold = HeldFile::start(&p0, &frequent_path, "read_no_delete", "p0-dual-frequent")?;
    let dual_result = direct.add_recent_file(&dual_file);
    hold.release()?;
    wait_backing_stable()?;
    let dual_recent_after = fs::read(&recent_path)?;
    let dual_frequent_after = fs::read(&frequent_path)?;
    let dual_recent_present = direct
        .entries(QuickAccess::RecentFiles)?
        .iter()
        .any(|entry| normalized(entry.path()) == normalized(&dual_file));
    let dual_frequent_present = direct
        .entries(QuickAccess::FrequentFolders)?
        .iter()
        .any(|entry| normalized(entry.path()) == normalized(&dual_parent));
    let dual_file_links = find_windows_recent_links_for_target(&dual_file.to_string_lossy())?;
    let dual_step = match &dual_result {
        Err(WincentError::DestListPostCommit { step, .. }) => *step,
        _ => "",
    };
    p0_record(
        &mut report,
        &mut story,
        "dual-table",
        "direct",
        if dual_result.is_ok() { "ok" } else { "error" },
        &p0_error_variant(&dual_result),
        &format!(
            "step={dual_step} recent_changed={} recent_committed={dual_recent_present} recent_links={} frequent_changed={} frequent_committed={dual_frequent_present}",
            dual_recent_after != dual_recent_before,
            dual_file_links.len(),
            dual_frequent_after != dual_frequent_before
        ),
    )?;
    fs::write(p0.join("dual-frequent-unchanged.cfb"), &dual_frequent_after)?;
    checks.check(
        "p0.dual_table.recent_committed_frequent_not_updated",
        matches!(&dual_result, Err(WincentError::DestListPostCommit { progress, .. })
            if progress.recent_files == crate::error::DestListWriteState::Complete
                && progress.frequent_folders == crate::error::DestListWriteState::NotCommitted)
            && dual_recent_after != dual_recent_before
            && dual_recent_present
            && !dual_file_links.is_empty()
            && dual_frequent_after == dual_frequent_before
            && !dual_frequent_present,
        (
            &dual_result,
            dual_step,
            dual_recent_present,
            !dual_file_links.is_empty(),
            dual_frequent_present,
            dual_frequent_after == dual_frequent_before,
        ),
    )?;

    // 4. Clear commits bytes, then link cleanup failure misreports state.
    let clear_dir = targets.join("clear");
    fs::create_dir_all(&clear_dir)?;
    let clear_file = clear_dir.join("recent-clear.txt");
    fs::write(&clear_file, b"p0 clear recent fixture")?;
    restore_recent_from_baseline(&baseline_recent)?;
    direct.add_recent_file(&clear_file)?;
    wait_backing_stable()?;
    let clear_file_links = find_windows_recent_links_for_target(&clear_file.to_string_lossy())?;
    let held_clear_link = clear_file_links
        .first()
        .ok_or("direct recent add did not create a shortcut for clear fixture")?
        .clone();
    let hold = HeldFile::start(
        &p0,
        &held_clear_link,
        "read_no_delete",
        "p0-clear-recent-link",
    )?;
    let clear_recent_result = direct.empty_entries(QuickAccess::RecentFiles);
    hold.release()?;
    let clear_recent_parsed = DestListManager::parse_file(&recent_path)?;
    let clear_recent_empty = clear_recent_parsed.cfb_entries().is_empty()
        && clear_recent_parsed.cfb_info().streams().is_empty();
    let clear_recent_step = match &clear_recent_result {
        Err(WincentError::DestListPostCommit { step, .. }) => *step,
        _ => "",
    };
    p0_record(
        &mut report,
        &mut story,
        "clear",
        "direct-recent-link-failure",
        if clear_recent_result.is_ok() {
            "ok"
        } else {
            "error"
        },
        &p0_error_variant(&clear_recent_result),
        &format!(
            "step={clear_recent_step} cfb_empty={clear_recent_empty} held_link_exists_after={}",
            held_clear_link.exists()
        ),
    )?;
    checks.check(
        "p0.clear.recent_reports_postcommit_with_cfb_cleared",
        matches!(&clear_recent_result, Err(WincentError::DestListPostCommit { progress, .. })
            if progress.recent_files == crate::error::DestListWriteState::Committed
                && progress.frequent_folders == crate::error::DestListWriteState::NotCommitted)
            && clear_recent_empty
            && held_clear_link.exists(),
        (&clear_recent_result, clear_recent_empty, &held_clear_link),
    )?;

    restore_recent_from_baseline(&baseline_recent)?;
    let all_file = clear_dir.join("all-clear.txt");
    let all_folder = clear_dir.join("all-clear-folder");
    fs::write(&all_file, b"p0 clear all recent fixture")?;
    fs::create_dir_all(&all_folder)?;
    direct.add_recent_file(&all_file)?;
    direct.add_frequent_folder(&all_folder)?;
    wait_backing_stable()?;
    let all_folder_links = find_windows_recent_links_for_target(&all_folder.to_string_lossy())?;
    let held_all_folder_link = all_folder_links
        .first()
        .ok_or("direct frequent add did not create a shortcut for clear-all fixture")?
        .clone();
    let hold = HeldFile::start(
        &p0,
        &held_all_folder_link,
        "read_no_delete",
        "p0-clear-all-folder-link",
    )?;
    let clear_all_result = direct.empty_entries(QuickAccess::All);
    hold.release()?;
    let clear_all_recent = DestListManager::parse_file(&recent_path)?;
    let clear_all_frequent = DestListManager::parse_file(&frequent_path)?;
    let clear_all_recent_empty = clear_all_recent.cfb_entries().is_empty()
        && clear_all_recent.cfb_info().streams().is_empty();
    let clear_all_frequent_empty = clear_all_frequent.cfb_entries().is_empty()
        && clear_all_frequent.cfb_info().streams().is_empty();
    let (clear_all_recent_flag, clear_all_frequent_flag, clear_all_source) = match &clear_all_result
    {
        Err(WincentError::PartialClear {
            recent_files_cleared,
            frequent_folders_cleared,
            source,
        }) => (
            Some(*recent_files_cleared),
            Some(*frequent_folders_cleared),
            outcome_variant(source),
        ),
        _ => (None, None, p0_error_variant(&clear_all_result)),
    };
    let clear_all_source_step = match &clear_all_result {
        Err(WincentError::PartialClear { source, .. }) => match source.as_ref() {
            WincentError::DestListPostCommit { step, .. } => *step,
            _ => "",
        },
        _ => "",
    };
    p0_record(
        &mut report,
        &mut story,
        "clear",
        "direct-all-frequent-link-failure",
        if clear_all_result.is_ok() {
            "ok"
        } else {
            "error"
        },
        &p0_error_variant(&clear_all_result),
        &format!(
            "recent_flag={clear_all_recent_flag:?} frequent_flag={clear_all_frequent_flag:?} source={clear_all_source} source_step={clear_all_source_step} recent_cfb_empty={clear_all_recent_empty} frequent_cfb_empty={clear_all_frequent_empty} held_link_exists={}",
            held_all_folder_link.exists()
        ),
    )?;
    fs::write(
        p0.join("clear-all-frequent-cleared.cfb"),
        fs::read(&frequent_path)?,
    )?;
    checks.check(
        "p0.clear.all_reports_both_committed_after_link_failure",
        matches!(
            &clear_all_result,
            Err(WincentError::PartialClear {
                recent_files_cleared: true,
                frequent_folders_cleared: true,
                source,
            }) if matches!(source.as_ref(), WincentError::DestListPostCommit { progress, .. }
                if progress.recent_files == crate::error::DestListWriteState::Complete
                    && progress.frequent_folders == crate::error::DestListWriteState::Committed)
        ) && clear_all_recent_empty
            && clear_all_frequent_empty
            && held_all_folder_link.exists(),
        (
            &clear_all_result,
            clear_all_recent_empty,
            clear_all_frequent_empty,
        ),
    )?;

    restore_recent_from_baseline(&baseline_recent)?;
    let qam_folder = clear_dir.join("qam-clear-folder");
    fs::create_dir_all(&qam_folder)?;
    let qam_file = qam_folder.join("qam-clear.txt");
    fs::write(&qam_file, b"p0 qam clear fixture")?;
    native.add_item(&qam_file)?;
    wait_until(
        || {
            Ok(direct
                .entries(QuickAccess::FrequentFolders)?
                .iter()
                .any(|entry| normalized(entry.path()) == normalized(&qam_folder)))
        },
        Duration::from_secs(10),
    )?;
    wait_backing_stable()?;
    let qam_folder_links = find_windows_recent_links_for_target(&qam_folder.to_string_lossy())?;
    let held_qam_folder_link = qam_folder_links
        .first()
        .ok_or("direct frequent add did not create a shortcut for QAM clear fixture")?
        .clone();
    let hold = HeldFile::start(
        &p0,
        &held_qam_folder_link,
        "read_no_delete",
        "p0-qam-clear-folder-link",
    )?;
    let qam_clear_result = native.clear(QuickAccess::All);
    hold.release()?;
    let _ = wait_until(
        || {
            Ok(!direct
                .entries(QuickAccess::RecentFiles)?
                .iter()
                .any(|entry| normalized(entry.path()) == normalized(&qam_file)))
        },
        Duration::from_secs(2),
    )?;
    let qam_frequent_present = direct
        .entries(QuickAccess::FrequentFolders)?
        .iter()
        .any(|entry| normalized(entry.path()) == normalized(&qam_folder));
    let qam_recent_present = direct
        .entries(QuickAccess::RecentFiles)?
        .iter()
        .any(|entry| normalized(entry.path()) == normalized(&qam_file));
    let (qam_recent_flag, qam_frequent_flag, qam_source) = match &qam_clear_result {
        Err(WincentError::PartialClear {
            recent_files_cleared,
            frequent_folders_cleared,
            source,
        }) => (
            Some(*recent_files_cleared),
            Some(*frequent_folders_cleared),
            outcome_variant(source),
        ),
        _ => (None, None, p0_error_variant(&qam_clear_result)),
    };
    p0_record(
        &mut report,
        &mut story,
        "clear",
        "qam-all-reference",
        if qam_clear_result.is_ok() {
            "ok"
        } else {
            "error"
        },
        &p0_error_variant(&qam_clear_result),
        &format!(
            "recent_flag={qam_recent_flag:?} frequent_flag={qam_frequent_flag:?} source={qam_source} recent_present={qam_recent_present} frequent_present={qam_frequent_present} held_link_exists={}",
            held_qam_folder_link.exists()
        ),
    )?;
    checks.check(
        "p0.clear.qam_reports_cleared_category_true_on_link_failure",
        matches!(
            &qam_clear_result,
            Err(WincentError::PartialClear {
                recent_files_cleared: true,
                frequent_folders_cleared: true,
                source,
            }) if matches!(source.as_ref(), WincentError::PostClearLinkCleanup { .. })
        ) && !qam_frequent_present,
        (&qam_clear_result, qam_recent_present, qam_frequent_present),
    )?;

    // 5. Write serialization covers post-commit link side effects.
    let race_parent = targets.join("lock").join("race");
    fs::create_dir_all(&race_parent)?;
    let race_file = race_parent.join("zz-p0-race.txt");
    fs::write(&race_file, b"p0 lock release fixture")?;
    restore_recent_from_baseline(&baseline_recent)?;
    stop_explorer_processes()?;
    std::thread::sleep(Duration::from_millis(500));
    direct.add_recent_file(&race_file)?;
    let recent_dir = PathBuf::from(env::var("APPDATA")?).join("Microsoft\\Windows\\Recent");
    let dummy_payload = vec![0_u8; 131072];
    for index in 0..6000 {
        fs::write(
            recent_dir.join(format!("a-p0-dummy-{index:05}.lnk")),
            &dummy_payload,
        )?;
    }
    let race_links_before = find_windows_recent_links_for_target(&race_file.to_string_lossy())?;
    let race_recent_before = fs::read(&recent_path)?;
    let mut race_session = direct.edit(QuickAccess::RecentFiles)?;
    race_session.remove_entry(&race_file)?;
    let removal_thread = std::thread::spawn(move || {
        let started = Instant::now();
        let result = race_session.commit();
        (started.elapsed(), result.is_ok(), format!("{result:?}"))
    });
    let changed_deadline = Instant::now() + Duration::from_secs(5);
    let mut replacement_observed = false;
    while Instant::now() < changed_deadline {
        if let Ok(bytes) = fs::read(&recent_path) {
            if bytes != race_recent_before {
                replacement_observed = true;
                break;
            }
        }
        if removal_thread.is_finished() {
            break;
        }
        std::thread::sleep(Duration::from_millis(1));
    }
    let before_b_readd_finished = removal_thread.is_finished();
    let b_started = Instant::now();
    let race_readd_result = direct.add_recent_file(&race_file);
    let b_elapsed = b_started.elapsed();
    let after_b_readd_finished = removal_thread.is_finished();
    let (removal_elapsed, removal_ok, removal_detail) = removal_thread
        .join()
        .map_err(|_| "race removal thread panicked")?;
    wait_backing_stable()?;
    let race_entry_present = direct
        .entries(QuickAccess::RecentFiles)?
        .iter()
        .any(|entry| normalized(entry.path()) == normalized(&race_file));
    let race_links_after = find_windows_recent_links_for_target(&race_file.to_string_lossy())?;
    let race_variant = p0_error_variant(&race_readd_result);
    p0_record(
        &mut report,
        &mut story,
        "lock-release",
        "remove-vs-readd",
        if removal_ok && race_readd_result.is_ok() {
            "ok"
        } else {
            "error"
        },
        &race_variant,
        &format!(
            "replacement_observed={replacement_observed} before_b_finished={before_b_readd_finished} after_b_finished={after_b_readd_finished} removal_elapsed_ms={} b_elapsed_ms={} removal_ok={removal_ok} removal_detail={removal_detail} entry_present={race_entry_present} links_before={} links_after={}",
            removal_elapsed.as_millis(),
            b_elapsed.as_millis(),
            race_links_before.len(),
            race_links_after.len()
        ),
    )?;
    checks.check(
        "p0.lock_release.postcommit_link_phase_is_serialized",
        replacement_observed
            && !before_b_readd_finished
            && removal_ok
            && race_readd_result.is_ok()
            && race_links_before.len() == 1
            && race_entry_present
            && race_links_after.len() == 1
            && after_b_readd_finished,
        (
            replacement_observed,
            before_b_readd_finished,
            after_b_readd_finished,
            removal_ok,
            removal_elapsed.as_millis(),
            b_elapsed.as_millis(),
            race_entry_present,
            race_links_after.len(),
            removal_detail,
        ),
    )?;

    // 6. Missing, empty-container and corrupt backing files have different contracts.
    let contract_file = targets.join("contract").join("contract.txt");
    fs::create_dir_all(contract_file.parent().ok_or("contract parent")?)?;
    fs::write(&contract_file, b"p0 contract fixture")?;
    restore_recent_from_baseline(&baseline_recent)?;
    stop_explorer_processes()?;
    std::thread::sleep(Duration::from_millis(400));
    let missing_saved = p0.join("contract-recent-before-missing.cfb");
    fs::copy(&recent_path, &missing_saved)?;
    fs::remove_file(&recent_path)?;
    let missing_entries = direct.entries(QuickAccess::RecentFiles);
    let missing_ui = direct.ui_entries(QuickAccess::RecentFiles);
    let missing_contains = direct.contains_path(&contract_file, QuickAccess::RecentFiles);
    let missing_edit = direct.edit(QuickAccess::RecentFiles);
    let missing_edit_variant = p0_error_variant(&missing_edit);
    p0_record(
        &mut report,
        &mut story,
        "backing-file",
        "missing",
        if missing_edit.is_ok() { "ok" } else { "error" },
        &missing_edit_variant,
        &format!(
            "entries_ok_empty={} ui_ok_empty={} contains_ok_false={} edit={missing_edit_variant}",
            matches!(&missing_entries, Ok(entries) if entries.is_empty()),
            matches!(&missing_ui, Ok(entries) if entries.is_empty()),
            matches!(missing_contains, Ok(false))
        ),
    )?;
    drop(missing_entries);
    drop(missing_ui);
    drop(missing_contains);
    checks.check(
        "p0.backing_file.missing_query_empty_and_edit_explicit",
        matches!(direct.entries(QuickAccess::RecentFiles), Ok(entries) if entries.is_empty())
            && matches!(direct.ui_entries(QuickAccess::RecentFiles), Ok(entries) if entries.is_empty())
            && matches!(missing_edit, Err(WincentError::DestListMissingBackingFile(path)) if path == recent_path),
        missing_edit_variant,
    )?;

    restore_recent_from_baseline(&baseline_recent)?;
    stop_explorer_processes()?;
    std::thread::sleep(Duration::from_millis(400));
    let root_only_cfb = {
        let mut compound =
            cfb::CompoundFile::create_with_version(cfb::Version::V3, Cursor::new(Vec::new()))?;
        compound.flush()?;
        compound.into_inner().into_inner()
    };
    fs::write(&recent_path, &root_only_cfb)?;
    let empty_entries = direct.entries(QuickAccess::RecentFiles);
    let empty_ui = direct.ui_entries(QuickAccess::RecentFiles);
    let empty_edit_open = direct.edit(QuickAccess::RecentFiles);
    let empty_edit_open_ok = empty_edit_open.is_ok();
    let empty_edit_commit = match empty_edit_open {
        Ok(mut edit) => match edit.add_recent_file(&contract_file) {
            Ok(_) => edit.commit().map(|_| ()),
            Err(error) => Err(error),
        },
        Err(error) => Err(error),
    };
    let empty_parsed = DestListManager::parse_file(&recent_path);
    let empty_version = empty_parsed
        .as_ref()
        .ok()
        .map(|parsed| parsed.dest_list().version());
    let empty_has_entry = empty_parsed.as_ref().ok().is_some_and(|parsed| {
        parsed
            .cfb_entries()
            .iter()
            .any(|entry| normalized(entry.path()) == normalized(&contract_file))
    });
    p0_record(
        &mut report,
        &mut story,
        "backing-file",
        "root-only-empty-container",
        if empty_edit_commit.is_ok() {
            "ok"
        } else {
            "error"
        },
        &p0_error_variant(&empty_edit_commit),
        &format!(
            "entries_ok_empty={} ui_ok_empty={} edit_ok={} commit_ok={} version={empty_version:?} entry_present={empty_has_entry}",
            matches!(&empty_entries, Ok(entries) if entries.is_empty()),
            matches!(&empty_ui, Ok(entries) if entries.is_empty()),
            empty_edit_open_ok,
            empty_edit_commit.is_ok()
        ),
    )?;
    checks.check(
        "p0.backing_file.empty_container_editable",
        matches!(empty_entries, Ok(ref entries) if entries.is_empty())
            && matches!(empty_ui, Ok(ref entries) if entries.is_empty())
            && empty_edit_open_ok
            && empty_edit_commit.is_ok()
            && empty_version == Some(4)
            && empty_has_entry,
        (&empty_edit_commit, empty_version, empty_has_entry),
    )?;

    restore_recent_from_baseline(&baseline_recent)?;
    stop_explorer_processes()?;
    std::thread::sleep(Duration::from_millis(400));
    let zero_destlist_cfb = {
        let mut compound =
            cfb::CompoundFile::create_with_version(cfb::Version::V3, Cursor::new(Vec::new()))?;
        compound.create_stream("/DestList")?;
        compound.flush()?;
        compound.into_inner().into_inner()
    };
    fs::write(&recent_path, &zero_destlist_cfb)?;
    let zero_entries = direct.entries(QuickAccess::RecentFiles);
    let zero_ui = direct.ui_entries(QuickAccess::RecentFiles);
    let zero_edit_commit = match direct.edit(QuickAccess::RecentFiles) {
        Ok(mut edit) => match edit.add_recent_file(&contract_file) {
            Ok(_) => edit.commit().map(|_| ()),
            Err(error) => Err(error),
        },
        Err(error) => Err(error),
    };
    let zero_parsed = DestListManager::parse_file(&recent_path);
    let zero_version = zero_parsed
        .as_ref()
        .ok()
        .map(|parsed| parsed.dest_list().version());
    let zero_has_entry = zero_parsed.as_ref().ok().is_some_and(|parsed| {
        parsed
            .cfb_entries()
            .iter()
            .any(|entry| normalized(entry.path()) == normalized(&contract_file))
    });
    p0_record(
        &mut report,
        &mut story,
        "backing-file",
        "zero-length-destlist-container",
        if zero_edit_commit.is_ok() {
            "ok"
        } else {
            "error"
        },
        &p0_error_variant(&zero_edit_commit),
        &format!(
            "entries_ok_empty={} ui_ok_empty={} commit_ok={} version={zero_version:?} entry_present={zero_has_entry}",
            matches!(&zero_entries, Ok(entries) if entries.is_empty()),
            matches!(&zero_ui, Ok(entries) if entries.is_empty()),
            zero_edit_commit.is_ok()
        ),
    )?;
    checks.check(
        "p0.backing_file.zero_length_destlist_editable",
        matches!(zero_entries, Ok(ref entries) if entries.is_empty())
            && matches!(zero_ui, Ok(ref entries) if entries.is_empty())
            && zero_edit_commit.is_ok()
            && zero_version == Some(4)
            && zero_has_entry,
        (&zero_edit_commit, zero_version, zero_has_entry),
    )?;

    restore_recent_from_baseline(&baseline_recent)?;
    stop_explorer_processes()?;
    std::thread::sleep(Duration::from_millis(400));
    let corrupt_bytes = b"p0 corrupt backing file: not a compound file".to_vec();
    fs::write(&recent_path, &corrupt_bytes)?;
    let corrupt_entries = direct.entries(QuickAccess::RecentFiles);
    let corrupt_ui = direct.ui_entries(QuickAccess::RecentFiles);
    let corrupt_edit = direct.edit(QuickAccess::RecentFiles);
    let corrupt_after = fs::read(&recent_path)?;
    let corrupt_entries_variant = p0_error_variant(&corrupt_entries);
    let corrupt_ui_variant = p0_error_variant(&corrupt_ui);
    let corrupt_edit_variant = p0_error_variant(&corrupt_edit);
    p0_record(
        &mut report,
        &mut story,
        "backing-file",
        "corrupt",
        if corrupt_edit.is_ok() { "ok" } else { "error" },
        &corrupt_edit_variant,
        &format!(
            "entries={corrupt_entries_variant} ui={corrupt_ui_variant} edit={corrupt_edit_variant} bytes_unchanged={}",
            corrupt_after == corrupt_bytes
        ),
    )?;
    checks.check(
        "p0.backing_file.corrupt_query_and_edit_error_without_write",
        matches!(corrupt_entries, Err(WincentError::DestListParse(_)))
            && matches!(corrupt_ui, Err(WincentError::DestListParse(_)))
            && matches!(corrupt_edit, Err(WincentError::DestListParse(_)))
            && corrupt_after == corrupt_bytes,
        (
            corrupt_entries_variant,
            corrupt_ui_variant,
            corrupt_edit_variant,
        ),
    )?;

    restore_recent_from_baseline(&baseline_recent)?;
    checks.check("suite.completed", true, "P0 boundary checks complete")?;
    if checks.failures != 0 {
        return Err(format!("{} / {} checks failed", checks.failures, checks.count).into());
    }
    Ok(())
}
