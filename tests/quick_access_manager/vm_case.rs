//! Destructive, VM-only internal tests for the manager APIs.
//!
//! Run through run_quick_access_manager_vm.ps1, never cargo test -- --ignored
//! on a workstation. The guest harness owns backup, restoration and JSON reports.

#![cfg(windows)]

#[path = "../clear/clear_stress.rs"]
mod clear_stress;
mod metadata;
mod shell;

use std::collections::{HashMap, HashSet};
use std::env;
use std::fs::{self, File, OpenOptions};
use std::io::Write;
use std::os::windows::fs::OpenOptionsExt;
use std::path::{Path, PathBuf};
use std::process::{Command, Stdio};
use std::time::{Duration, Instant};

use crate::destlist::{
    DEFAULT_RECENT_FILES_RESULT_LIMIT, DestListEntry, DestListItemUpdate, DestListKind,
    DestListManager, DestListPosition, create_recent_links,
};
use crate::recent_links::find_windows_recent_links_for_target;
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
            // Native Frequent usage coalesces visits within roughly one minute.
            // See EMPTY_ITEMS_VM_VALIDATION_20261029_CN.md: three distinct files,
            // 66 seconds apart, create a visible unpinned parent without CFB edits.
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

fn api_suite(checks: &mut Checks, root: &Path) -> TestResult {
    constructors(checks)?;
    let manager = QuickAccessManager::builder().try_timeout(WAIT)?.build();
    visibility(checks, &manager)?;

    let targets = root.join("targets");
    fs::create_dir(&targets)?;
    invalid_inputs(checks, &manager, &targets)?;
    mutations_and_clear(checks, &manager, root)?;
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
