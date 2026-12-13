//! VM-only Windows 11 v6 DestList direct-write validation.
//!
//! Run through the guarded guest harness in `tests/v6_destlist`. Never run the
//! ignored test directly on a workstation.

#![cfg(windows)]

use std::env;
use std::fs::{self, File};
use std::io::Write;
use std::path::{Path, PathBuf};
use std::sync::mpsc;
use std::time::{Duration, Instant};

use crate::destlist::parser::parse_file;
use crate::destlist::{DestListItemUpdate, DestListManager, DestListPosition};
use crate::platform::path::{normalize_path_for_ui_dedupe, path_to_shell_string};
use crate::recent_links::find_windows_recent_links_for_target;
use wincent::prelude::*;
use windows::Win32::System::Com::{
    CLSCTX_INPROC_SERVER, CLSCTX_LOCAL_SERVER, COINIT_APARTMENTTHREADED, CoCreateInstance,
    CoInitializeEx, CoUninitialize,
};
use windows::Win32::System::Variant::VARIANT;
use windows::Win32::UI::Shell::{IShellDispatch, Shell};

type TestResult<T = ()> = Result<T, Box<dyn std::error::Error>>;

const WAIT: Duration = Duration::from_secs(30);

struct Checks {
    output: File,
    failures: usize,
}

impl Checks {
    fn new(root: &Path) -> TestResult<Self> {
        let mut output = File::create(root.join("checks.tsv"))?;
        writeln!(output, "id\tok\tdetail")?;
        Ok(Self {
            output,
            failures: 0,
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
    let run_id = env::var("WINCENT_V6_RUN_ID")?;
    let guest = env::var("WINCENT_V6_GUEST")?;
    if run_id.is_empty()
        || env::var("WINCENT_V6_VM_ACK")? != run_id
        || env::var("COMPUTERNAME")? != guest
    {
        return Err("refusing to run without the guest harness acknowledgement".into());
    }
    let root = PathBuf::from(env::var("WINCENT_V6_ROOT")?);
    let expected = Path::new(r"C:\WincentTrack").join(format!("v6-{run_id}"));
    if root != expected || !root.join("backup-ready.txt").is_file() {
        return Err("VM run directory or backup-ready marker is invalid".into());
    }
    Ok(root)
}

fn normalized(path: impl AsRef<Path>) -> String {
    normalize_path_for_ui_dedupe(&path.as_ref().to_string_lossy())
}

fn wait_for<F>(mut condition: F) -> TestResult
where
    F: FnMut() -> WincentResult<bool>,
{
    let deadline = Instant::now() + WAIT;
    loop {
        match condition() {
            Ok(true) => return Ok(()),
            Ok(false) => {}
            Err(WincentError::Io(error)) if error.kind() == std::io::ErrorKind::NotFound => {}
            Err(error) => return Err(error.into()),
        }
        if Instant::now() >= deadline {
            return Err("condition timed out".into());
        }
        std::thread::sleep(Duration::from_millis(250));
    }
}

#[test]
fn wait_for_retries_until_a_missing_destlist_is_initialized() -> TestResult {
    let mut attempts = 0;
    wait_for(|| {
        attempts += 1;
        if attempts == 1 {
            Err(WincentError::Io(std::io::Error::from(
                std::io::ErrorKind::NotFound,
            )))
        } else {
            Ok(true)
        }
    })?;
    assert_eq!(attempts, 2);
    Ok(())
}

fn refresh(native: &QuickAccessManager) -> TestResult {
    let mut last = None;
    for attempt in 0..3 {
        match native.refresh() {
            Ok(()) => return Ok(()),
            Err(error) => {
                last = Some(error);
                if attempt < 2 {
                    std::thread::sleep(Duration::from_secs(2));
                }
            }
        }
    }
    Err(last.expect("refresh error").into())
}

fn settle_backing(path: &Path) -> TestResult<Vec<u8>> {
    let deadline = Instant::now() + WAIT;
    let mut previous = fs::read(path)?;
    loop {
        std::thread::sleep(Duration::from_secs(2));
        let current = fs::read(path)?;
        if current == previous {
            return Ok(current);
        }
        if Instant::now() >= deadline {
            return Err(format!("{} did not settle", path.display()).into());
        }
        previous = current;
    }
}

fn snapshot(root: &Path, stage: &str, category: QuickAccess) -> TestResult {
    let path = match category {
        QuickAccess::RecentFiles => DestListManager::recent_files_dest_path()?,
        QuickAccess::FrequentFolders => DestListManager::frequent_folders_dest_path()?,
        QuickAccess::All => return Err("snapshot requires one category".into()),
    };
    fs::write(root.join(format!("{stage}.cfb")), fs::read(&path)?)?;
    let parsed = parse_file(path)?;
    let mut lines = vec![
        format!("cfb_major_version\t{}", parsed.cfb_info().major_version()),
        format!("destlist_version\t{}", parsed.dest_list().version()),
        format!(
            "declared_entries\t{}",
            parsed.dest_list().declared_entry_count()
        ),
        format!(
            "pinned_entries\t{}",
            parsed.dest_list().pinned_entry_count()
        ),
        format!("score_counter\t{}", parsed.dest_list().header_counter_f32()),
        format!(
            "action_count\t{}",
            parsed.dest_list().add_delete_action_count()
        ),
    ];
    for stream in parsed.cfb_info().streams() {
        lines.push(format!(
            "stream\t{:?}\t{}",
            stream.path(),
            stream.data().len()
        ));
    }
    for entry in parsed.cfb_entries() {
        lines.push(format!(
            "entry\t{}\t{}\trank={}\tpin={:?}\tcount={}\tscore={}\thide={:?}\tcrc_valid={}\tpath={:?}\traw_path={:?}",
            entry.entry_id(),
            entry.stream_name(),
            entry.rank(),
            entry.pin_order(),
            entry.count(),
            entry.score(),
            entry.hide(),
            entry.checksum_valid(),
            entry.path(),
            entry.raw_path(),
        ));
    }
    fs::write(root.join(format!("{stage}.txt")), lines.join("\n"))?;
    Ok(())
}

fn checkpoint(root: &Path, stage: &str) -> TestResult {
    fs::write(root.join(format!("{stage}.ready")), b"ready")?;
    let captured = root.join(format!("{stage}.captured"));
    let deadline = Instant::now() + Duration::from_secs(60);
    while !captured.is_file() {
        if Instant::now() >= deadline {
            return Err(format!("host did not capture the {stage} UI stage").into());
        }
        std::thread::sleep(Duration::from_millis(100));
    }
    Ok(())
}

fn shell_query(category: QuickAccess) -> WincentResult<Vec<String>> {
    let (send, receive) = mpsc::channel();
    std::thread::spawn(move || {
        let _ = send.send(query_sta(category));
    });
    receive
        .recv_timeout(Duration::from_secs(20))
        .map_err(|error| WincentError::Timeout(format!("independent Shell oracle: {error}")))?
}

fn query_sta(category: QuickAccess) -> WincentResult<Vec<String>> {
    // SAFETY: This is a fresh dedicated thread with no previous COM apartment.
    unsafe { CoInitializeEx(None, COINIT_APARTMENTTHREADED).ok()? };
    let result = (|| -> WincentResult<Vec<String>> {
        // SAFETY: COM is initialized on this thread; interfaces stay on this thread
        // and are released before CoUninitialize. All VARIANTs outlive their calls.
        unsafe {
            let shell: IShellDispatch =
                CoCreateInstance(&Shell, None, CLSCTX_INPROC_SERVER | CLSCTX_LOCAL_SERVER)?;
            let namespace = if category == QuickAccess::FrequentFolders {
                "shell:::{3936E9E4-D92C-4EEE-A85A-BC16D5EA0819}"
            } else {
                "shell:::{679f85cb-0220-4080-b29b-5540cc05aab6}"
            };
            let folder = shell.NameSpace(&VARIANT::from(namespace))?;
            let items = folder.Items()?;
            let mut paths = Vec::new();
            for index in 0..items.Count()? {
                let item = items.Item(&VARIANT::from(index))?;
                if category == QuickAccess::RecentFiles && item.IsFolder()?.as_bool() {
                    continue;
                }
                let path = item.Path()?.to_string();
                if !path.is_empty() {
                    paths.push(path);
                }
            }
            Ok(paths)
        }
    })();
    // SAFETY: Balances successful CoInitializeEx; all COM interfaces are dropped.
    unsafe { CoUninitialize() };
    result
}

fn entry_paths(category: QuickAccess) -> WincentResult<Vec<String>> {
    Ok(DestListManager::new()
        .entries(category)?
        .into_iter()
        .map(|entry| entry.path().to_string())
        .collect())
}

fn contains(category: QuickAccess, path: &Path) -> WincentResult<bool> {
    let target = path_to_shell_string(path)?;
    let mut comparisons = crate::platform::path::PathComparisonCache::default();
    Ok(entry_paths(category)?
        .iter()
        .any(|entry| comparisons.paths_equal(entry, &target)))
}

fn find_entry(category: QuickAccess, path: &Path) -> WincentResult<crate::destlist::DestListEntry> {
    let target = path_to_shell_string(path)?;
    let mut comparisons = crate::platform::path::PathComparisonCache::default();
    DestListManager::new()
        .entries(category)?
        .into_iter()
        .find(|entry| comparisons.paths_equal(entry.path(), &target))
        .ok_or_else(|| WincentError::not_in_quick_access(&target, category))
}

fn version_of(category: QuickAccess) -> TestResult<u32> {
    let path = match category {
        QuickAccess::RecentFiles => DestListManager::recent_files_dest_path()?,
        QuickAccess::FrequentFolders => DestListManager::frequent_folders_dest_path()?,
        QuickAccess::All => return Err("version requires one category".into()),
    };
    Ok(parse_file(path)?.dest_list().version())
}

#[test]
#[ignore = "VM-only Windows 11 v6 direct DestList write validation"]
fn v6_destlist_direct_write_vm() -> TestResult {
    let root = guarded_root()?;
    let mut checks = Checks::new(&root)?;
    let targets = root.join("targets");
    fs::create_dir_all(&targets)?;
    let direct = DestListManager::new();
    let native = QuickAccessManager::builder()
        .timeout(Duration::from_secs(60))
        .build();

    // ---- Baseline: initialize Recent Files through the native Shell path. ----
    let native_parent = targets.join("native-parent");
    fs::create_dir(&native_parent)?;
    let native_file = native_parent.join("native-reference.txt");
    fs::write(&native_file, b"native reference")?;
    native.add_item(&native_file)?;
    wait_for(|| contains(QuickAccess::RecentFiles, &native_file))?;
    wait_for(|| contains(QuickAccess::FrequentFolders, &native_parent))?;
    let recent_version = version_of(QuickAccess::RecentFiles)?;
    let frequent_version = version_of(QuickAccess::FrequentFolders)?;
    checks.require(
        "baseline.v6_versions",
        recent_version == 6 && frequent_version == 6,
        (recent_version, frequent_version),
    )?;
    let baseline_frequent = parse_file(DestListManager::frequent_folders_dest_path()?)?;
    let baseline_pinned = baseline_frequent.dest_list().pinned_entry_count();
    let baseline_has_property_store = baseline_frequent
        .cfb_info()
        .stream(crate::destlist::DEST_LIST_PROPERTY_STORE_STREAM)
        .is_some();
    checks.check(
        "baseline.property_store_present",
        baseline_has_property_store,
        baseline_has_property_store,
    )?;
    refresh(&native)?;
    let baseline_recent_shell = shell_query(QuickAccess::RecentFiles)?;
    let baseline_frequent_shell = shell_query(QuickAccess::FrequentFolders)?;
    fs::write(
        root.join("00-baseline-recent-shell.txt"),
        baseline_recent_shell.join("\n"),
    )?;
    fs::write(
        root.join("00-baseline-frequent-shell.txt"),
        baseline_frequent_shell.join("\n"),
    )?;
    snapshot(&root, "00-baseline-recent", QuickAccess::RecentFiles)?;
    snapshot(&root, "00-baseline-frequent", QuickAccess::FrequentFolders)?;
    checkpoint(&root, "00-baseline")?;

    // ---- Direct Recent add: create v6 entry, stream and shortcuts. ----
    let direct_parent = targets.join("direct-parent");
    fs::create_dir(&direct_parent)?;
    let recent_file = direct_parent.join("01 DIRECT RECENT.txt");
    fs::write(&recent_file, b"direct recent")?;
    let added_recent = direct.add_recent_file(&recent_file)?;
    let recent_shortcuts = find_windows_recent_links_for_target(&recent_file.to_string_lossy())?;
    checks.require(
        "direct.recent.shortcut_created",
        !recent_shortcuts.is_empty(),
        &recent_shortcuts,
    )?;
    let recent_parsed = parse_file(DestListManager::recent_files_dest_path()?)?;
    let direct_parent_entry = find_entry(QuickAccess::FrequentFolders, &direct_parent).ok();
    checks.require(
        "direct.recent.entry",
        added_recent.entry_id() != 0
            && added_recent.rank() == -1
            && !added_recent.is_pinned()
            && added_recent.score() == 1.0
            && added_recent.count() == 1
            && added_recent.checksum_valid()
            && recent_parsed
                .cfb_info()
                .stream(added_recent.stream_name())
                .is_some(),
        (
            added_recent.entry_id(),
            added_recent.rank(),
            added_recent.score(),
            added_recent.count(),
        ),
    )?;
    checks.check(
        "direct.recent.version6",
        recent_parsed.dest_list().version() == 6,
        recent_parsed.dest_list().version(),
    )?;
    checks.check(
        "direct.recent.parent_usage",
        direct_parent_entry.is_some(),
        direct_parent_entry
            .as_ref()
            .map(|entry| (entry.rank(), entry.count())),
    )?;
    refresh(&native)?;
    let recent_shell = shell_query(QuickAccess::RecentFiles)?;
    fs::write(
        root.join("01-direct-recent-shell.txt"),
        recent_shell.join("\n"),
    )?;
    checks.check(
        "direct.recent.shell_visible",
        recent_shell
            .iter()
            .any(|item| normalized(item) == normalized(&recent_file)),
        recent_shell.iter().take(5).collect::<Vec<_>>(),
    )?;
    settle_backing(&DestListManager::recent_files_dest_path()?)?;
    snapshot(&root, "01-direct-recent", QuickAccess::RecentFiles)?;
    snapshot(
        &root,
        "01-direct-recent-parent",
        QuickAccess::FrequentFolders,
    )?;
    checkpoint(&root, "01-direct-recent")?;

    // ---- Direct Frequent add: unpinned usage entry with rank 0. ----
    let frequent_folder = targets.join("02 DIRECT FREQUENT");
    fs::create_dir(&frequent_folder)?;
    let before_ranks: std::collections::HashMap<u64, i32> = direct
        .entries(QuickAccess::FrequentFolders)?
        .into_iter()
        .map(|entry| (entry.entry_id(), entry.rank()))
        .collect();
    let added_unpinned = direct.add_frequent_folder(&frequent_folder)?;
    let after_unpinned = parse_file(DestListManager::frequent_folders_dest_path()?)?;
    let frequent_shortcuts =
        find_windows_recent_links_for_target(&frequent_folder.to_string_lossy())?;
    let shifted = after_unpinned.cfb_entries().iter().all(|entry| {
        if entry.entry_id() == added_unpinned.entry_id() {
            true
        } else {
            before_ranks.get(&entry.entry_id()).is_none_or(|prior| {
                if *prior < 0 {
                    entry.rank() == *prior
                } else {
                    entry.rank() == prior + 1
                }
            })
        }
    });
    checks.check(
        "direct.frequent.entry",
        !added_unpinned.is_pinned()
            && added_unpinned.rank() == 0
            && added_unpinned.score() == 3.0
            && added_unpinned.count() == 3
            && added_unpinned.checksum_valid()
            && after_unpinned
                .cfb_info()
                .stream(added_unpinned.stream_name())
                .is_some(),
        (
            added_unpinned.rank(),
            added_unpinned.score(),
            added_unpinned.count(),
        ),
    )?;
    checks.require(
        "direct.frequent.shortcut_created",
        !frequent_shortcuts.is_empty(),
        &frequent_shortcuts,
    )?;
    checks.check(
        "direct.frequent.rank_shift",
        shifted,
        (
            before_ranks,
            after_unpinned
                .cfb_entries()
                .iter()
                .map(|entry| (entry.path().to_string(), entry.rank()))
                .collect::<Vec<_>>(),
        ),
    )?;
    refresh(&native)?;
    let frequent_shell = shell_query(QuickAccess::FrequentFolders)?;
    fs::write(
        root.join("02-direct-frequent-shell.txt"),
        frequent_shell.join("\n"),
    )?;
    checks.check(
        "direct.frequent.shell_visible",
        frequent_shell
            .iter()
            .any(|item| normalized(item) == normalized(&frequent_folder)),
        frequent_shell.iter().take(10).collect::<Vec<_>>(),
    )?;

    // Probe the v6 unpinned display order with two visible unpinned entries.
    let frequent_folder_b = targets.join("02b DIRECT FREQUENT B");
    fs::create_dir(&frequent_folder_b)?;
    let added_unpinned_b = direct.add_frequent_folder(&frequent_folder_b)?;
    refresh(&native)?;
    let order_shell = shell_query(QuickAccess::FrequentFolders)?;
    let order_raw: Vec<_> = direct
        .entries(QuickAccess::FrequentFolders)?
        .iter()
        .filter(|entry| !entry.is_pinned())
        .map(|entry| (entry.path().to_string(), entry.rank()))
        .collect();
    let order_ui: Vec<_> = DestListManager::new()
        .ui_entries(QuickAccess::FrequentFolders)?
        .into_iter()
        .map(|entry| entry.path().to_string())
        .collect();
    checks.check(
        "direct.frequent.newest_first",
        order_shell
            .iter()
            .position(|item| normalized(item) == normalized(&frequent_folder_b))
            .zip(
                order_shell
                    .iter()
                    .position(|item| normalized(item) == normalized(&frequent_folder)),
            )
            .is_some_and(|(new_pos, old_pos)| new_pos < old_pos)
            && order_ui
                .iter()
                .position(|item| normalized(item) == normalized(&frequent_folder_b))
                .zip(
                    order_ui
                        .iter()
                        .position(|item| normalized(item) == normalized(&frequent_folder)),
                )
                .is_some_and(|(new_pos, old_pos)| new_pos < old_pos)
            && added_unpinned_b.rank() == 0,
        (
            order_shell.iter().take(12).collect::<Vec<_>>(),
            order_raw,
            order_ui,
            added_unpinned_b.rank(),
        ),
    )?;
    settle_backing(&DestListManager::frequent_folders_dest_path()?)?;
    snapshot(&root, "02-direct-frequent", QuickAccess::FrequentFolders)?;
    checkpoint(&root, "02-direct-frequent")?;

    // ---- Direct pinned add and native parity. ----
    let pinned_folder = targets.join("03 DIRECT PINNED");
    fs::create_dir(&pinned_folder)?;
    let added_pinned = direct.add_pinned_frequent_folder(&pinned_folder)?;
    let native_pinned_folder = targets.join("04 NATIVE PINNED");
    fs::create_dir(&native_pinned_folder)?;
    native.add_item(&native_pinned_folder)?;
    wait_for(|| contains(QuickAccess::FrequentFolders, &native_pinned_folder))?;
    let after_pin = parse_file(DestListManager::frequent_folders_dest_path()?)?;
    let native_pinned_entry = after_pin
        .cfb_entries()
        .iter()
        .find(|entry| normalized(entry.path()) == normalized(&native_pinned_folder))
        .ok_or("native pinned entry missing")?
        .clone();
    checks.check(
        "direct.pinned.entry",
        added_pinned.is_pinned()
            && added_pinned.pin_order() == i32::try_from(baseline_pinned).ok()
            && added_pinned.rank() == -1
            && added_pinned.score() == 0.0
            && added_pinned.count() == 0
            && after_pin.dest_list().pinned_entry_count() == baseline_pinned + 2,
        (
            added_pinned.pin_order(),
            added_pinned.rank(),
            added_pinned.score(),
            added_pinned.count(),
            after_pin.dest_list().pinned_entry_count(),
        ),
    )?;
    let pinned_shortcuts = find_windows_recent_links_for_target(&pinned_folder.to_string_lossy())?;
    checks.check(
        "direct.pinned.no_recent_shortcut",
        pinned_shortcuts.is_empty(),
        pinned_shortcuts,
    )?;
    checks.check(
        "direct.pinned.native_parity",
        native_pinned_entry.is_pinned()
            && native_pinned_entry.rank() == added_pinned.rank()
            && native_pinned_entry.score() == added_pinned.score()
            && native_pinned_entry.count() == added_pinned.count()
            && native_pinned_entry.pin_order() == added_pinned.pin_order().map(|order| order + 1),
        (
            added_pinned.pin_order(),
            native_pinned_entry.pin_order(),
            added_pinned.rank(),
            native_pinned_entry.rank(),
        ),
    )?;
    refresh(&native)?;
    let pinned_shell = shell_query(QuickAccess::FrequentFolders)?;
    fs::write(
        root.join("03-direct-pinned-shell.txt"),
        pinned_shell.join("\n"),
    )?;
    let direct_pinned_pos = pinned_shell
        .iter()
        .position(|item| normalized(item) == normalized(&pinned_folder));
    checks.check(
        "direct.pinned.shell_visible",
        direct_pinned_pos.is_some(),
        (
            direct_pinned_pos,
            pinned_shell.iter().take(12).collect::<Vec<_>>(),
        ),
    )?;

    let promoted_folder = targets.join("03b DIRECT PROMOTED");
    fs::create_dir(&promoted_folder)?;
    let before_promotion = direct.entries(QuickAccess::FrequentFolders)?;
    let added_unpinned_for_promotion = direct.add_frequent_folder(&promoted_folder)?;
    let entries_before_pin = direct.entries(QuickAccess::FrequentFolders)?;
    let promoted = direct.add_pinned_frequent_folder(&promoted_folder)?;
    let after_promotion = parse_file(DestListManager::frequent_folders_dest_path()?)?;
    checks.check(
        "direct.pinned.promotes_existing",
        promoted.entry_id() == added_unpinned_for_promotion.entry_id()
            && promoted.is_pinned()
            && promoted.rank() == -1
            && promoted.count() == added_unpinned_for_promotion.count()
            && promoted.score() == added_unpinned_for_promotion.score()
            && after_promotion.cfb_entries().len() == entries_before_pin.len()
            && after_promotion
                .cfb_info()
                .stream(promoted.stream_name())
                .is_some(),
        (
            promoted.entry_id(),
            promoted.pin_order(),
            promoted.rank(),
            promoted.count(),
            promoted.score(),
            before_promotion.len(),
            entries_before_pin.len(),
            after_promotion.cfb_entries().len(),
        ),
    )?;
    refresh(&native)?;
    let promoted_shell = shell_query(QuickAccess::FrequentFolders)?;
    checks.check(
        "direct.pinned.promoted_visible",
        promoted_shell
            .iter()
            .any(|item| normalized(item) == normalized(&promoted_folder)),
        promoted_shell.iter().take(12).collect::<Vec<_>>(),
    )?;

    direct.update_item(
        &pinned_folder,
        QuickAccess::FrequentFolders,
        DestListItemUpdate::new().with_position(DestListPosition::First),
    )?;
    refresh(&native)?;
    let pin_reordered_shell = shell_query(QuickAccess::FrequentFolders)?;
    let pin_reordered_ui = direct.ui_entries(QuickAccess::FrequentFolders)?;
    let pin_reordered_entry = find_entry(QuickAccess::FrequentFolders, &pinned_folder)?;
    let pinned_after_reorder: Vec<String> = direct
        .entries(QuickAccess::FrequentFolders)?
        .into_iter()
        .filter(|entry| entry.is_pinned())
        .map(|entry| entry.path().to_string())
        .collect();
    let first_pinned_shell = pin_reordered_shell.iter().find(|item| {
        pinned_after_reorder
            .iter()
            .any(|path| normalized(path) == normalized(item))
    });
    let first_pinned_ui = pin_reordered_ui.iter().find(|entry| entry.is_pinned());
    checks.check(
        "direct.pinned.position_first",
        pin_reordered_entry.pin_order() == Some(0)
            && first_pinned_shell
                .is_some_and(|item| normalized(item) == normalized(&pinned_folder))
            && first_pinned_ui
                .is_some_and(|entry| normalized(entry.path()) == normalized(&pinned_folder))
            && pin_reordered_shell
                .iter()
                .any(|item| normalized(item) == normalized(&promoted_folder)),
        (
            pin_reordered_entry.pin_order(),
            first_pinned_shell.cloned(),
            first_pinned_ui.map(|entry| entry.path()),
        ),
    )?;

    let unpinned_again = direct.update_item(
        &promoted_folder,
        QuickAccess::FrequentFolders,
        DestListItemUpdate::new()
            .with_pin_status(-1)
            .with_rank(0)
            .with_position(DestListPosition::First),
    )?;
    refresh(&native)?;
    let after_unpin_shell = shell_query(QuickAccess::FrequentFolders)?;
    let after_unpin_ui = direct.ui_entries(QuickAccess::FrequentFolders)?;
    checks.check(
        "direct.pinned.unpin_existing",
        !unpinned_again.is_pinned()
            && unpinned_again.count() == promoted.count()
            && unpinned_again.score() == promoted.score()
            && after_unpin_shell
                .iter()
                .any(|item| normalized(item) == normalized(&promoted_folder))
            && after_unpin_ui.iter().any(|entry| {
                normalized(entry.path()) == normalized(&promoted_folder) && !entry.is_pinned()
            }),
        (
            unpinned_again.is_pinned(),
            unpinned_again.rank(),
            unpinned_again.count(),
            unpinned_again.score(),
        ),
    )?;
    settle_backing(&DestListManager::frequent_folders_dest_path()?)?;
    snapshot(&root, "03-direct-pinned", QuickAccess::FrequentFolders)?;
    checkpoint(&root, "03-direct-pinned")?;

    // ---- Direct update: metadata, visibility and v6 ordering. ----
    let updated = direct.update_item(
        &frequent_folder,
        QuickAccess::FrequentFolders,
        DestListItemUpdate::new()
            .with_score(7.5)
            .with_access_count(9),
    )?;
    checks.check(
        "direct.update.fields",
        updated.score() == 7.5 && updated.count() == 9,
        (updated.score(), updated.count()),
    )?;
    direct.update_item(
        &frequent_folder,
        QuickAccess::FrequentFolders,
        DestListItemUpdate::new().with_ordinary_candidate_hidden(true),
    )?;
    refresh(&native)?;
    let hidden_shell = shell_query(QuickAccess::FrequentFolders)?;
    let hidden_ui = DestListManager::new().ui_entries(QuickAccess::FrequentFolders)?;
    checks.check(
        "direct.update.hidden_invisible",
        !hidden_shell
            .iter()
            .any(|item| normalized(item) == normalized(&frequent_folder))
            && !hidden_ui
                .iter()
                .any(|entry| normalized(entry.path()) == normalized(&frequent_folder)),
        (
            hidden_shell.iter().take(10).collect::<Vec<_>>(),
            hidden_ui
                .iter()
                .map(|entry| entry.path().to_string())
                .collect::<Vec<_>>(),
        ),
    )?;
    direct.update_item(
        &frequent_folder,
        QuickAccess::FrequentFolders,
        DestListItemUpdate::new().with_ordinary_candidate_hidden(false),
    )?;
    refresh(&native)?;
    let visible_shell = shell_query(QuickAccess::FrequentFolders)?;
    let visible_ui = DestListManager::new().ui_entries(QuickAccess::FrequentFolders)?;
    checks.check(
        "direct.update.unhidden_visible",
        visible_shell
            .iter()
            .any(|item| normalized(item) == normalized(&frequent_folder))
            && visible_ui
                .iter()
                .any(|entry| normalized(entry.path()) == normalized(&frequent_folder)),
        (
            visible_shell.iter().take(10).collect::<Vec<_>>(),
            visible_ui
                .iter()
                .map(|entry| entry.path().to_string())
                .collect::<Vec<_>>(),
        ),
    )?;
    direct.update_item(
        &frequent_folder,
        QuickAccess::FrequentFolders,
        DestListItemUpdate::new().with_position(DestListPosition::First),
    )?;
    refresh(&native)?;
    let reordered_shell = shell_query(QuickAccess::FrequentFolders)?;
    let pinned_paths: Vec<String> = direct
        .entries(QuickAccess::FrequentFolders)?
        .iter()
        .filter(|entry| entry.is_pinned())
        .map(|entry| entry.path().to_string())
        .collect();
    let first_unpinned = reordered_shell.iter().find(|item| {
        let item_path = Path::new(item);
        !pinned_paths
            .iter()
            .any(|pinned| normalized(pinned) == normalized(item_path))
    });
    let reordered_entry = find_entry(QuickAccess::FrequentFolders, &frequent_folder)?;
    checks.check(
        "direct.update.position_first",
        reordered_entry.rank() == 0
            && first_unpinned.is_some_and(|item| normalized(item) == normalized(&frequent_folder)),
        (
            reordered_entry.rank(),
            first_unpinned.cloned(),
            reordered_shell.iter().take(10).collect::<Vec<_>>(),
        ),
    )?;
    settle_backing(&DestListManager::frequent_folders_dest_path()?)?;
    snapshot(&root, "04-direct-updated", QuickAccess::FrequentFolders)?;
    checkpoint(&root, "04-direct-updated")?;

    // ---- Direct removal: entry and numeric stream must disappear. ----
    let removed_unpinned = direct.remove_entry(&frequent_folder, QuickAccess::FrequentFolders)?;
    let frequent_shortcuts_after_remove =
        find_windows_recent_links_for_target(&frequent_folder.to_string_lossy())?;
    let after_remove = parse_file(DestListManager::frequent_folders_dest_path()?)?;
    checks.check(
        "direct.remove.frequent",
        !after_remove
            .cfb_entries()
            .iter()
            .any(|entry| entry.entry_id() == removed_unpinned.entry_id())
            && after_remove
                .cfb_info()
                .stream(removed_unpinned.stream_name())
                .is_none()
            && after_remove.dest_list().version() == 6,
        after_remove.cfb_entries().len(),
    )?;
    checks.check(
        "direct.remove.frequent_shortcut_absent",
        frequent_shortcuts_after_remove.is_empty(),
        frequent_shortcuts_after_remove,
    )?;
    refresh(&native)?;
    let removed_shell = shell_query(QuickAccess::FrequentFolders)?;
    checks.check(
        "direct.remove.frequent_shell_absent",
        !removed_shell
            .iter()
            .any(|item| normalized(item) == normalized(&frequent_folder)),
        removed_shell.iter().take(10).collect::<Vec<_>>(),
    )?;

    let removed_pinned = direct.remove_entry(&pinned_folder, QuickAccess::FrequentFolders)?;
    let after_pinned_remove = parse_file(DestListManager::frequent_folders_dest_path()?)?;
    checks.check(
        "direct.remove.pinned_frequent",
        !after_pinned_remove
            .cfb_entries()
            .iter()
            .any(|entry| entry.entry_id() == removed_pinned.entry_id())
            && after_pinned_remove
                .cfb_info()
                .stream(removed_pinned.stream_name())
                .is_none()
            && after_pinned_remove.dest_list().version() == 6
            && after_pinned_remove
                .dest_list()
                .entries()
                .iter()
                .filter(|entry| entry.is_pinned())
                .count()
                == usize::try_from(after_pinned_remove.dest_list().pinned_entry_count())
                    .unwrap_or_default(),
        (
            after_pinned_remove.cfb_entries().len(),
            after_pinned_remove.dest_list().pinned_entry_count(),
        ),
    )?;
    refresh(&native)?;
    let pinned_removed_shell = shell_query(QuickAccess::FrequentFolders)?;
    checks.check(
        "direct.remove.pinned_shell_absent",
        !pinned_removed_shell
            .iter()
            .any(|item| normalized(item) == normalized(&pinned_folder)),
        pinned_removed_shell.iter().take(10).collect::<Vec<_>>(),
    )?;

    let removed_recent = direct.remove_entry(&recent_file, QuickAccess::RecentFiles)?;
    let recent_shortcuts_after_remove =
        find_windows_recent_links_for_target(&recent_file.to_string_lossy())?;
    let after_recent_remove = parse_file(DestListManager::recent_files_dest_path()?)?;
    checks.check(
        "direct.remove.recent",
        !after_recent_remove
            .cfb_entries()
            .iter()
            .any(|entry| entry.entry_id() == removed_recent.entry_id())
            && after_recent_remove
                .cfb_info()
                .stream(removed_recent.stream_name())
                .is_none()
            && after_recent_remove.dest_list().version() == 6,
        after_recent_remove.cfb_entries().len(),
    )?;
    checks.check(
        "direct.remove.recent_shortcut_absent",
        recent_shortcuts_after_remove.is_empty(),
        recent_shortcuts_after_remove,
    )?;
    refresh(&native)?;
    let removed_recent_shell = shell_query(QuickAccess::RecentFiles)?;
    checks.check(
        "direct.remove.recent_shell_absent",
        !removed_recent_shell
            .iter()
            .any(|item| normalized(item) == normalized(&recent_file)),
        removed_recent_shell.iter().take(10).collect::<Vec<_>>(),
    )?;
    settle_backing(&DestListManager::frequent_folders_dest_path()?)?;
    snapshot(&root, "05-direct-removed", QuickAccess::FrequentFolders)?;
    snapshot(&root, "05-direct-removed-recent", QuickAccess::RecentFiles)?;
    checkpoint(&root, "05-direct-removed")?;

    // ---- Direct clear: root-only CFB for the selected category. ----
    let removed_entries = direct.empty_entries(QuickAccess::FrequentFolders)?;
    let cleared = parse_file(DestListManager::frequent_folders_dest_path()?)?;
    checks.check(
        "direct.empty.frequent",
        !removed_entries.is_empty()
            && cleared.cfb_info().streams().is_empty()
            && cleared.cfb_info().directory_entries().len() == 1,
        (
            removed_entries.len(),
            cleared.cfb_info().streams().len(),
            cleared.cfb_info().directory_entries().len(),
        ),
    )?;
    refresh(&native)?;
    let cleared_shell = shell_query(QuickAccess::FrequentFolders)?;
    checks.check(
        "direct.empty.frequent_shell",
        cleared_shell.len() <= 1,
        cleared_shell.iter().take(10).collect::<Vec<_>>(),
    )?;
    snapshot(&root, "06-direct-cleared", QuickAccess::FrequentFolders)?;
    checkpoint(&root, "06-direct-cleared")?;

    let frequent_reinit_folder = targets.join("06b DIRECT FREQUENT REINIT");
    fs::create_dir(&frequent_reinit_folder)?;
    let frequent_reinit = direct.add_frequent_folder(&frequent_reinit_folder)?;
    let frequent_reinit_parsed = parse_file(DestListManager::frequent_folders_dest_path()?)?;
    refresh(&native)?;
    let frequent_reinit_shell = shell_query(QuickAccess::FrequentFolders)?;
    let frequent_reinit_shortcuts =
        find_windows_recent_links_for_target(&frequent_reinit_folder.to_string_lossy())?;
    checks.check(
        "direct.reinit.frequent_entry",
        frequent_reinit_parsed.dest_list().version() == 6
            && frequent_reinit.rank() == 0
            && frequent_reinit.checksum_valid()
            && frequent_reinit_parsed
                .cfb_info()
                .stream(frequent_reinit.stream_name())
                .is_some()
            && frequent_reinit_parsed
                .cfb_info()
                .stream(crate::destlist::DEST_LIST_PROPERTY_STORE_STREAM)
                .is_some_and(|stream| stream.data() == [0_u8; 4]),
        (
            frequent_reinit_parsed.dest_list().version(),
            frequent_reinit.rank(),
            frequent_reinit.entry_id(),
        ),
    )?;
    checks.check(
        "direct.reinit.frequent_shell_visible",
        frequent_reinit_shell
            .iter()
            .any(|item| normalized(item) == normalized(&frequent_reinit_folder)),
        frequent_reinit_shell.iter().take(10).collect::<Vec<_>>(),
    )?;
    checks.check(
        "direct.reinit.frequent_shortcut_created",
        !frequent_reinit_shortcuts.is_empty(),
        frequent_reinit_shortcuts,
    )?;
    snapshot(
        &root,
        "06b-direct-frequent-reinit",
        QuickAccess::FrequentFolders,
    )?;
    checkpoint(&root, "06b-direct-frequent-reinit")?;

    // ---- Direct initialization from an uninitialized v6 backing file. ----
    let cleared_recent = direct.empty_entries(QuickAccess::RecentFiles)?;
    let cleared_recent_cfb = parse_file(DestListManager::recent_files_dest_path()?)?;
    checks.check(
        "direct.empty.recent",
        !cleared_recent.is_empty()
            && cleared_recent_cfb.cfb_info().streams().is_empty()
            && cleared_recent_cfb.cfb_info().directory_entries().len() == 1,
        (
            cleared_recent.len(),
            cleared_recent_cfb.cfb_info().streams().len(),
        ),
    )?;
    let reinit_parent = targets.join("07 DIRECT REINIT");
    fs::create_dir(&reinit_parent)?;
    let reinit_file = reinit_parent.join("reinitialized.txt");
    fs::write(&reinit_file, b"direct v6 reinit")?;
    let reinit_added = direct.add_recent_file(&reinit_file)?;
    let reinit_parsed = parse_file(DestListManager::recent_files_dest_path()?)?;
    let reinit_shortcuts = find_windows_recent_links_for_target(&reinit_file.to_string_lossy())?;
    checks.check(
        "direct.reinit.entry",
        reinit_parsed.dest_list().version() == 6
            && reinit_added.rank() == -1
            && reinit_added.checksum_valid()
            && reinit_parsed
                .cfb_info()
                .stream(reinit_added.stream_name())
                .is_some()
            && reinit_parsed
                .cfb_info()
                .stream(crate::destlist::DEST_LIST_PROPERTY_STORE_STREAM)
                .is_some_and(|stream| stream.data() == [0_u8; 4]),
        (
            reinit_parsed.dest_list().version(),
            reinit_added.rank(),
            reinit_added.entry_id(),
            reinit_parsed
                .cfb_info()
                .stream(crate::destlist::DEST_LIST_PROPERTY_STORE_STREAM)
                .map(|stream| stream.data().len()),
        ),
    )?;
    checks.check(
        "direct.reinit.shortcut_created",
        !reinit_shortcuts.is_empty(),
        reinit_shortcuts,
    )?;
    refresh(&native)?;
    let reinit_shell = shell_query(QuickAccess::RecentFiles)?;
    checks.check(
        "direct.reinit.shell_visible",
        reinit_shell
            .iter()
            .any(|item| normalized(item) == normalized(&reinit_file)),
        reinit_shell.iter().take(5).collect::<Vec<_>>(),
    )?;
    snapshot(&root, "07-direct-reinit", QuickAccess::RecentFiles)?;
    snapshot(
        &root,
        "07-direct-reinit-parent",
        QuickAccess::FrequentFolders,
    )?;
    checkpoint(&root, "07-direct-reinit")?;

    checks.check(
        "suite.completed",
        true,
        format!("failures={}", checks.failures),
    )?;
    if checks.failures > 0 {
        return Err(format!("{} v6 checks failed", checks.failures).into());
    }
    Ok(())
}
