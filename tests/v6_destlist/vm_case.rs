//! VM-only Windows 11 v6 DestList direct-write validation.
//!
//! Run through the guarded guest harness in `tests/v6_destlist`. Never run the
//! ignored test directly on a workstation.

#![cfg(windows)]

use std::collections::HashSet;
use std::env;
use std::fs::{self, File};
use std::io::{Cursor, Write};
use std::path::{Path, PathBuf};
use std::process::{Command, Stdio};
use std::sync::mpsc;
use std::time::{Duration, Instant};

use crate::backend::{QuickAccessBackend, SystemQuickAccessBackend};
use crate::destlist::parser::parse_file;
use crate::destlist::{DestListEntry, DestListItemUpdate, DestListManager, DestListPosition};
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

struct CompatFixture {
    directory: PathBuf,
    parent: PathBuf,
    visit_file: PathBuf,
    low_paths: Vec<PathBuf>,
    pinned_paths: Vec<PathBuf>,
    entries_before: Vec<DestListEntry>,
}

fn compat_recent_directory() -> TestResult<PathBuf> {
    Ok(PathBuf::from(env::var("APPDATA")?).join("Microsoft\\Windows\\Recent"))
}

fn compat_stop_explorer() -> TestResult<()> {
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
        std::thread::sleep(Duration::from_millis(800));
    }
    std::thread::sleep(Duration::from_secs(1));
    Ok(())
}

fn compat_start_explorer() -> TestResult<()> {
    let explorer = PathBuf::from(env::var("WINDIR")?).join("explorer.exe");
    Command::new(explorer)
        .stdin(Stdio::null())
        .stdout(Stdio::null())
        .stderr(Stdio::null())
        .spawn()?;
    let deadline = Instant::now() + Duration::from_secs(30);
    loop {
        if shell_query(QuickAccess::RecentFiles).is_ok()
            && shell_query(QuickAccess::FrequentFolders).is_ok()
        {
            return Ok(());
        }
        if Instant::now() >= deadline {
            return Err("Explorer did not recover after compatibility restart".into());
        }
        std::thread::sleep(Duration::from_millis(500));
    }
}

fn compat_remove_path(path: &Path) -> TestResult<()> {
    let mut last_error = None;
    for attempt in 0..15 {
        match fs::symlink_metadata(path) {
            Ok(metadata) => {
                let result = if metadata.is_dir() {
                    fs::remove_dir_all(path)
                } else {
                    fs::remove_file(path)
                };
                match result {
                    Ok(()) => return Ok(()),
                    Err(error) if error.kind() == std::io::ErrorKind::NotFound => return Ok(()),
                    Err(error) => last_error = Some(error),
                }
            }
            Err(error) if error.kind() == std::io::ErrorKind::NotFound => return Ok(()),
            Err(error) => last_error = Some(error),
        }
        if attempt % 3 == 2 {
            compat_stop_explorer()?;
        } else {
            std::thread::sleep(Duration::from_millis(250));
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

fn compat_copy_directory(source: &Path, destination: &Path) -> TestResult<()> {
    fs::create_dir_all(destination)?;
    for entry in fs::read_dir(source)? {
        let entry = entry?;
        let file_type = entry.file_type()?;
        if file_type.is_symlink() {
            return Err(
                format!("refusing to copy reparse point: {}", entry.path().display()).into(),
            );
        }
        let target = destination.join(entry.file_name());
        if file_type.is_dir() {
            compat_copy_directory(&entry.path(), &target)?;
        } else {
            fs::copy(entry.path(), target)?;
        }
    }
    Ok(())
}

fn compat_save_recent_fixture(root: &Path, name: &str) -> TestResult<PathBuf> {
    let fixture = root.join(format!("compat-fixture-{name}"));
    if fixture.exists() {
        fs::remove_dir_all(&fixture)?;
    }
    compat_copy_directory(&compat_recent_directory()?, &fixture)?;
    Ok(fixture)
}

fn compat_restore_recent_fixture(fixture: &Path) -> TestResult<()> {
    compat_stop_explorer()?;
    let recent = compat_recent_directory()?;
    if recent.exists() {
        for entry in fs::read_dir(&recent)? {
            compat_remove_path(&entry?.path())?;
        }
    } else {
        fs::create_dir_all(&recent)?;
    }
    compat_copy_directory(fixture, &recent)?;
    compat_start_explorer()?;
    std::thread::sleep(Duration::from_secs(2));
    Ok(())
}

fn compat_write_u32(data: &mut [u8], offset: usize, value: u32) -> TestResult<()> {
    data.get_mut(offset..offset + 4)
        .ok_or("DestList u32 write out of range")?
        .copy_from_slice(&value.to_le_bytes());
    Ok(())
}

fn compat_write_u64(data: &mut [u8], offset: usize, value: u64) -> TestResult<()> {
    data.get_mut(offset..offset + 8)
        .ok_or("DestList u64 write out of range")?
        .copy_from_slice(&value.to_le_bytes());
    Ok(())
}

fn compat_entry_crc64(entry: &[u8]) -> u64 {
    let mut crc = u64::MAX;
    for index in 0..0x70 {
        crc ^= u64::from(if index < 8 { 0 } else { entry[index] });
        for _ in 0..8 {
            crc = (crc >> 1)
                ^ if crc & 1 == 0 {
                    0
                } else {
                    0x92c6_4265_d321_39a4
                };
        }
    }
    crc
}

fn compat_write_dest_list(path: &Path, bytes: &[u8]) -> TestResult<()> {
    let mut compound = cfb::CompoundFile::open(Cursor::new(fs::read(path)?))?;
    compound.create_stream("/DestList")?.write_all(bytes)?;
    compound.flush()?;
    fs::write(path, compound.into_inner().into_inner())?;
    Ok(())
}

fn compat_signature(category: QuickAccess) -> TestResult<Vec<String>> {
    let path = match category {
        QuickAccess::RecentFiles => DestListManager::recent_files_dest_path()?,
        QuickAccess::FrequentFolders => DestListManager::frequent_folders_dest_path()?,
        QuickAccess::All => return Err("compat signature needs one category".into()),
    };
    let parsed = parse_file(path)?;
    let header = parsed.dest_list();
    let mut signature = vec![format!(
        "v={} n={} pinned={} counter={:08x} last={} actions={}",
        header.version(),
        header.declared_entry_count(),
        header.pinned_entry_count(),
        header.header_counter_raw(),
        header.last_entry_id(),
        header.add_delete_action_count(),
    )];
    for entry in parsed.cfb_entries() {
        signature.push(format!(
            "{} id={} pin={} pin_order={:?} rank={} count={} score={:08x} hide={:?} stream={} crc={}",
            normalized(entry.raw_path()),
            entry.entry_id(),
            entry.pin_status(),
            entry.pin_order(),
            entry.rank(),
            entry.count(),
            entry.score().to_bits(),
            entry.hide(),
            entry.stream_name(),
            entry.checksum_valid(),
        ));
    }
    Ok(signature)
}

fn compat_entry_fields(entry: &DestListEntry) -> (i32, i32, Option<i32>, u32, u32, u32) {
    (
        entry.rank(),
        entry.pin_status(),
        entry.pin_order(),
        entry.count(),
        entry.score().to_bits(),
        entry.hide().unwrap_or(0),
    )
}

fn compat_retained_fields_match(before: &[DestListEntry], after: &[DestListEntry]) -> bool {
    after.iter().all(|entry| {
        before
            .iter()
            .find(|old| old.entry_id() == entry.entry_id())
            .is_some_and(|old| compat_entry_fields(old) == compat_entry_fields(entry))
    })
}

fn compat_native_visit(root: &Path, target: &Path) -> TestResult<()> {
    let log_path = root.join("compat-native-visit.log");
    let log = File::create(&log_path)?;
    let status = Command::new(env::current_exe()?)
        .args([
            "--ignored",
            "--exact",
            "v6_destlist_diagnostics::v6_native_visit_probe",
            "--nocapture",
            "--test-threads=1",
        ])
        .env("WINCENT_V6_NATIVE_TARGET", target)
        .stdout(log.try_clone()?)
        .stderr(log)
        .status()?;
    if !status.success() {
        return Err(format!(
            "native compatibility child failed: {status}\n{}",
            fs::read_to_string(&log_path)?
        )
        .into());
    }
    Ok(())
}

fn compat_build_usage_fixture(
    direct: &DestListManager,
    root: &Path,
    targets: &Path,
    name: &str,
    action_count: u64,
    include_existing_parent: bool,
    include_pinned: bool,
    parent_hidden: bool,
    low_count: usize,
) -> TestResult<CompatFixture> {
    let parent = targets.join(format!("compat-{name}-parent"));
    fs::create_dir_all(&parent)?;
    let visit_file = parent.join("visit.txt");
    fs::write(&visit_file, b"compatibility visit")?;
    let mut low_paths = Vec::new();
    for index in 0..low_count {
        let path = targets.join(format!("compat-{name}-low-{index:02}"));
        fs::create_dir_all(&path)?;
        low_paths.push(path);
    }
    let mut pinned_paths = Vec::new();
    if include_pinned {
        for index in 0..2 {
            let path = targets.join(format!("compat-{name}-pin-{index}"));
            fs::create_dir_all(&path)?;
            pinned_paths.push(path);
        }
    }
    let dummy = targets.join(format!("compat-{name}-dummy.txt"));
    fs::write(&dummy, b"compatibility recent seed")?;

    compat_stop_explorer()?;
    direct.empty_entries(QuickAccess::All)?;
    let mut recent_edit = direct.edit(QuickAccess::RecentFiles)?;
    recent_edit.add_recent_file(&dummy)?;
    recent_edit.commit()?;
    let mut frequent_edit = direct.edit(QuickAccess::FrequentFolders)?;
    if include_existing_parent {
        frequent_edit.add_frequent_folder(&parent)?;
    }
    for low in &low_paths {
        frequent_edit.add_frequent_folder(low)?;
    }
    for pinned in &pinned_paths {
        frequent_edit.add_pinned_frequent_folder(pinned)?;
    }
    frequent_edit.commit()?;

    let frequent_path = DestListManager::frequent_folders_dest_path()?;
    let parsed = parse_file(&frequent_path)?;
    let entries = parsed.cfb_entries().to_vec();
    let mut dest = parsed
        .cfb_info()
        .stream("DestList")
        .ok_or("missing fixture DestList")?
        .data()
        .to_vec();
    let parent_key = normalized(&parent);
    let low_keys: HashSet<_> = low_paths.iter().map(normalized).collect();
    let pinned_keys: HashSet<_> = pinned_paths.iter().map(normalized).collect();
    let mut total = 0.0_f32;
    for entry in &entries {
        let key = normalized(entry.raw_path());
        let offset = entry.entry_offset();
        let (score, count, rank, pin, hide) = if include_existing_parent && key == parent_key {
            (1.0_f32, 3, 0, -1, u32::from(parent_hidden))
        } else if low_keys.contains(&key) {
            (0.05_f32, 3, 1, -1, 0)
        } else if pinned_keys.contains(&key) {
            (10.0_f32, 3, 10, entry.pin_status(), 0)
        } else {
            (
                entry.score(),
                entry.count(),
                entry.rank(),
                entry.pin_status(),
                entry.hide().unwrap_or(0) & 0xff,
            )
        };
        compat_write_u32(&mut dest, offset + 0x60, score.to_bits())?;
        compat_write_u64(&mut dest, offset + 0x64, 0)?;
        compat_write_u32(&mut dest, offset + 0x6c, pin as u32)?;
        compat_write_u32(&mut dest, offset + 0x70, rank as u32)?;
        compat_write_u32(&mut dest, offset + 0x74, count)?;
        compat_write_u32(&mut dest, offset + 0x78, hide)?;
        let crc = compat_entry_crc64(&dest[offset..offset + entry.entry_len()]);
        compat_write_u64(&mut dest, offset, crc)?;
        total += score;
    }
    compat_write_u32(&mut dest, 0x0c, total.to_bits())?;
    compat_write_u64(&mut dest, 0x18, action_count)?;
    compat_write_dest_list(&frequent_path, &dest)?;
    let fixture = compat_save_recent_fixture(root, name)?;
    let entries_before = parse_file(&frequent_path)?.cfb_entries().to_vec();
    Ok(CompatFixture {
        directory: fixture,
        parent,
        visit_file,
        low_paths,
        pinned_paths,
        entries_before,
    })
}

struct CompatOverflowFixture {
    directory: PathBuf,
    visit_file: PathBuf,
}

fn compat_build_overflow_fixture(
    direct: &DestListManager,
    root: &Path,
    targets: &Path,
    name: &str,
) -> TestResult<CompatOverflowFixture> {
    const ENTRY_COUNT: u32 = 2000;
    let seed = targets.join(format!("compat-{name}-seed.txt"));
    fs::write(&seed, b"compat overflow seed")?;
    let visit_parent = targets.join(format!("compat-{name}-parent"));
    fs::create_dir_all(&visit_parent)?;
    let visit_file = visit_parent.join("visit.txt");
    fs::write(&visit_file, b"compat overflow visit")?;
    let frequent_dummy = targets.join(format!("compat-{name}-frequent-dummy"));
    fs::create_dir_all(&frequent_dummy)?;

    compat_stop_explorer()?;
    direct.empty_entries(QuickAccess::All)?;
    let mut recent_edit = direct.edit(QuickAccess::RecentFiles)?;
    recent_edit.add_recent_file(&seed)?;
    recent_edit.commit()?;
    let mut frequent_edit = direct.edit(QuickAccess::FrequentFolders)?;
    frequent_edit.add_frequent_folder(&frequent_dummy)?;
    frequent_edit.commit()?;

    let recent_path = DestListManager::recent_files_dest_path()?;
    let parsed = parse_file(&recent_path)?;
    let seed_entry = parsed
        .cfb_entries()
        .iter()
        .find(|entry| normalized(entry.raw_path()) == normalized(&seed))
        .ok_or("overflow seed recent entry missing")?;
    let link_payload = parsed
        .cfb_info()
        .stream(seed_entry.stream_name())
        .ok_or("overflow seed numeric stream missing")?
        .data()
        .to_vec();

    let mut dest = vec![0_u8; 0x20];
    compat_write_u32(&mut dest, 0, 6)?;
    compat_write_u32(&mut dest, 0x04, ENTRY_COUNT)?;
    compat_write_u32(&mut dest, 0x08, 0)?;
    compat_write_u32(&mut dest, 0x0c, (ENTRY_COUNT as f32).to_bits())?;
    compat_write_u64(&mut dest, 0x10, u64::from(ENTRY_COUNT))?;
    compat_write_u64(&mut dest, 0x18, 7)?;
    let mut compound =
        cfb::CompoundFile::create_with_version(cfb::Version::V3, Cursor::new(Vec::new()))?;
    for id in 1..=ENTRY_COUNT {
        let entry_path = format!("C:\\WincentTrack\\compat-{name}-entry-{id:04}");
        let path_bytes: Vec<u8> = entry_path
            .encode_utf16()
            .flat_map(u16::to_le_bytes)
            .collect();
        let mut entry = vec![0_u8; 0x82 + path_bytes.len() + 4];
        compat_write_u64(&mut entry, 0x58, u64::from(id))?;
        compat_write_u32(&mut entry, 0x60, 1.0_f32.to_bits())?;
        compat_write_u64(&mut entry, 0x64, 0)?;
        compat_write_u32(&mut entry, 0x6c, u32::MAX)?;
        compat_write_u32(&mut entry, 0x70, u32::MAX)?;
        compat_write_u32(&mut entry, 0x74, 1)?;
        compat_write_u32(&mut entry, 0x78, 0)?;
        compat_write_u32(&mut entry, 0x7c, 0)?;
        entry[0x80..0x82]
            .copy_from_slice(&(entry_path.encode_utf16().count() as u16).to_le_bytes());
        entry[0x82..0x82 + path_bytes.len()].copy_from_slice(&path_bytes);
        let crc = compat_entry_crc64(&entry);
        compat_write_u64(&mut entry, 0, crc)?;
        dest.extend_from_slice(&entry);
        compound
            .create_stream(format!("/{id:x}"))?
            .write_all(&link_payload)?;
    }
    compound.create_stream("/DestList")?.write_all(&dest)?;
    compound
        .create_stream(format!(
            "/{}",
            crate::destlist::DEST_LIST_PROPERTY_STORE_STREAM
        ))?
        .write_all(&[0_u8; 4])?;
    compound.flush()?;
    fs::write(&recent_path, compound.into_inner().into_inner())?;
    let fixture = compat_save_recent_fixture(root, name)?;
    Ok(CompatOverflowFixture {
        directory: fixture,
        visit_file,
    })
}

fn compat_run_usage_branch(
    root: &Path,
    fixture: &CompatFixture,
    direct: &DestListManager,
    native: bool,
) -> TestResult<Vec<String>> {
    compat_restore_recent_fixture(&fixture.directory)?;
    if native {
        compat_native_visit(root, &fixture.visit_file)?;
    } else {
        direct.add_recent_file(&fixture.visit_file)?;
    }
    let frequent_path = DestListManager::frequent_folders_dest_path()?;
    let recent_path = DestListManager::recent_files_dest_path()?;
    settle_backing(&frequent_path)?;
    settle_backing(&recent_path)?;
    if !contains(QuickAccess::RecentFiles, &fixture.visit_file)? {
        return Err(format!(
            "compatibility visit did not persist recent entry {}",
            fixture.visit_file.display()
        )
        .into());
    }
    compat_signature(QuickAccess::FrequentFolders)
}

#[test]
#[ignore = "VM-only child process used to discard native Shell caches between compatibility fixtures"]
fn v6_native_visit_probe() -> TestResult {
    let root = PathBuf::from(env::var("WINCENT_V6_ROOT")?);
    let target = PathBuf::from(env::var("WINCENT_V6_NATIVE_TARGET")?);
    let root_name = root
        .file_name()
        .map(|name| name.to_string_lossy().starts_with("v6-"))
        .unwrap_or(false);
    if !root_name || !target.starts_with(&root) || !target.is_file() {
        return Err("native visit child target must be an existing file under the v6 root".into());
    }
    std::thread::sleep(Duration::from_secs(2));
    SystemQuickAccessBackend.add_recent_file(&target.to_string_lossy(), Duration::from_secs(60))?;
    wait_for(|| contains(QuickAccess::RecentFiles, &target))?;
    std::thread::sleep(Duration::from_secs(2));
    let frequent_path = DestListManager::frequent_folders_dest_path()?;
    let recent_path = DestListManager::recent_files_dest_path()?;
    if frequent_path.exists() {
        settle_backing(&frequent_path)?;
    }
    if recent_path.exists() {
        settle_backing(&recent_path)?;
    }
    Ok(())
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
                if *prior < 0 || entry.is_pinned() {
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
        DestListItemUpdate::new().with_reserved_78(0x0000_0100),
    )?;
    refresh(&native)?;
    let low_byte_shell = shell_query(QuickAccess::FrequentFolders)?;
    let low_byte_ui = DestListManager::new().ui_entries(QuickAccess::FrequentFolders)?;
    checks.check(
        "direct.update.reserved_78_low_byte",
        low_byte_shell
            .iter()
            .any(|item| normalized(item) == normalized(&frequent_folder))
            && low_byte_ui
                .iter()
                .any(|entry| normalized(entry.path()) == normalized(&frequent_folder)),
        (
            low_byte_shell.iter().take(10).collect::<Vec<_>>(),
            low_byte_ui
                .iter()
                .map(|entry| entry.path().to_string())
                .collect::<Vec<_>>(),
        ),
    )?;
    direct.update_item(
        &frequent_folder,
        QuickAccess::FrequentFolders,
        DestListItemUpdate::new().with_reserved_78(0),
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
    let frequent_path_before_remove = DestListManager::frequent_folders_dest_path()?;
    let before_frequent_remove = parse_file(&frequent_path_before_remove)?;
    let before_frequent_remove_action =
        before_frequent_remove.dest_list().add_delete_action_count();
    let removed_unpinned = direct.remove_entry(&frequent_folder, QuickAccess::FrequentFolders)?;
    let frequent_shortcuts_after_remove =
        find_windows_recent_links_for_target(&frequent_folder.to_string_lossy())?;
    let after_remove = parse_file(&frequent_path_before_remove)?;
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
        "direct.remove.frequent_action_and_fields",
        after_remove.dest_list().add_delete_action_count() == before_frequent_remove_action + 1
            && compat_retained_fields_match(
                before_frequent_remove.cfb_entries(),
                after_remove.cfb_entries(),
            )
            && after_remove
                .cfb_entries()
                .iter()
                .all(DestListEntry::checksum_valid),
        (
            before_frequent_remove_action,
            after_remove.dest_list().add_delete_action_count(),
            after_remove.cfb_entries().len(),
        ),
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

    let before_pinned_remove = parse_file(&frequent_path_before_remove)?;
    let before_pinned_remove_action = before_pinned_remove.dest_list().add_delete_action_count();
    let removed_pinned = direct.remove_entry(&pinned_folder, QuickAccess::FrequentFolders)?;
    let after_pinned_remove = parse_file(&frequent_path_before_remove)?;
    checks.check(
        "direct.remove.pinned_action_and_fields",
        after_pinned_remove.dest_list().add_delete_action_count()
            == before_pinned_remove_action + 1
            && compat_retained_fields_match(
                before_pinned_remove.cfb_entries(),
                after_pinned_remove.cfb_entries(),
            )
            && after_pinned_remove
                .cfb_entries()
                .iter()
                .all(DestListEntry::checksum_valid),
        (
            before_pinned_remove_action,
            after_pinned_remove.dest_list().add_delete_action_count(),
            after_pinned_remove.cfb_entries().len(),
        ),
    )?;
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

    let recent_path_before_remove = DestListManager::recent_files_dest_path()?;
    let before_recent_remove = parse_file(&recent_path_before_remove)?;
    let before_recent_remove_action = before_recent_remove.dest_list().add_delete_action_count();
    let removed_recent = direct.remove_entry(&recent_file, QuickAccess::RecentFiles)?;
    let recent_shortcuts_after_remove =
        find_windows_recent_links_for_target(&recent_file.to_string_lossy())?;
    let after_recent_remove = parse_file(&recent_path_before_remove)?;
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
        "direct.remove.recent_action_and_fields",
        after_recent_remove.dest_list().add_delete_action_count()
            == before_recent_remove_action + 1
            && compat_retained_fields_match(
                before_recent_remove.cfb_entries(),
                after_recent_remove.cfb_entries(),
            )
            && after_recent_remove
                .cfb_entries()
                .iter()
                .all(DestListEntry::checksum_valid),
        (
            before_recent_remove_action,
            after_recent_remove.dest_list().add_delete_action_count(),
            after_recent_remove.cfb_entries().len(),
        ),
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

    // ---- 25H2 compatibility parity for newly confirmed rules. ----
    let hidden_fixture =
        compat_build_usage_fixture(&direct, &root, &targets, "hidden", 7, true, false, true, 0)?;
    let hidden_before = compat_signature(QuickAccess::FrequentFolders)?;
    let hidden_native = compat_run_usage_branch(&root, &hidden_fixture, &direct, true)?;
    let hidden_direct = compat_run_usage_branch(&root, &hidden_fixture, &direct, false)?;
    checks.check(
        "compat.hidden_usage_parity",
        hidden_before == hidden_native && hidden_before == hidden_direct,
        (
            hidden_before.len(),
            hidden_native.len(),
            hidden_direct.len(),
        ),
    )?;

    let prune_fixture =
        compat_build_usage_fixture(&direct, &root, &targets, "prune", 20, true, true, false, 21)?;
    let prune_native = compat_run_usage_branch(&root, &prune_fixture, &direct, true)?;
    let prune_native_parsed = parse_file(DestListManager::frequent_folders_dest_path()?)?;
    let removed_from_native: Vec<_> = prune_fixture
        .entries_before
        .iter()
        .filter(|entry| {
            !prune_native_parsed
                .cfb_entries()
                .iter()
                .any(|after| after.entry_id() == entry.entry_id())
        })
        .cloned()
        .collect();
    let prune_native_effect = prune_native_parsed.cfb_entries().len() == 23
        && prune_native_parsed.dest_list().add_delete_action_count() == 22
        && removed_from_native.len() == 1
        && removed_from_native[0].score() == 0.05
        && !removed_from_native[0].is_pinned()
        && prune_native_parsed
            .cfb_info()
            .stream(removed_from_native[0].stream_name())
            .is_none()
        && prune_fixture.pinned_paths.iter().all(|pinned| {
            prune_native_parsed.cfb_entries().iter().any(|entry| {
                normalized(entry.raw_path()) == normalized(pinned) && entry.is_pinned()
            })
        });
    let prune_direct = compat_run_usage_branch(&root, &prune_fixture, &direct, false)?;
    let prune_direct_parsed = parse_file(DestListManager::frequent_folders_dest_path()?)?;
    let prune_direct_effect = prune_direct_parsed.cfb_entries().len() == 23
        && prune_direct_parsed.dest_list().add_delete_action_count() == 22
        && removed_from_native.iter().all(|removed| {
            !prune_direct_parsed
                .cfb_entries()
                .iter()
                .any(|entry| entry.entry_id() == removed.entry_id())
                && prune_direct_parsed
                    .cfb_info()
                    .stream(removed.stream_name())
                    .is_none()
        })
        && prune_fixture.pinned_paths.iter().all(|pinned| {
            prune_direct_parsed.cfb_entries().iter().any(|entry| {
                normalized(entry.raw_path()) == normalized(pinned)
                    && entry.is_pinned()
                    && prune_fixture
                        .entries_before
                        .iter()
                        .find(|old| old.entry_id() == entry.entry_id())
                        .is_some_and(|old| old.pin_order() == entry.pin_order())
            })
        });
    checks.check(
        "compat.low_score_prune_parity",
        prune_native == prune_direct,
        (prune_native.len(), prune_direct.len()),
    )?;
    checks.check(
        "compat.low_score_prune_effect",
        prune_native_effect && prune_direct_effect,
        (
            prune_native_parsed.cfb_entries().len(),
            prune_native_parsed.dest_list().add_delete_action_count(),
            removed_from_native
                .first()
                .map(|entry| entry.raw_path().to_string()),
        ),
    )?;

    for (action_before, expected_entries, expected_actions) in
        [(19_u64, 21_usize, 22_u64), (20_u64, 22_usize, 22_u64)]
    {
        let name = format!("newparent-{action_before}");
        let fixture = compat_build_usage_fixture(
            &direct,
            &root,
            &targets,
            &name,
            action_before,
            false,
            false,
            false,
            21,
        )?;
        let native_signature = compat_run_usage_branch(&root, &fixture, &direct, true)?;
        let native_parsed = parse_file(DestListManager::frequent_folders_dest_path()?)?;
        let direct_signature = compat_run_usage_branch(&root, &fixture, &direct, false)?;
        let direct_parsed = parse_file(DestListManager::frequent_folders_dest_path()?)?;
        let expected_low_visible = expected_entries - 1;
        let branch_shape = |parsed: &crate::destlist::AutomaticDestinations| -> bool {
            parsed.cfb_entries().len() == expected_entries
                && parsed.dest_list().add_delete_action_count() == expected_actions
                && parsed
                    .cfb_entries()
                    .iter()
                    .any(|entry| normalized(entry.raw_path()) == normalized(&fixture.parent))
                && fixture
                    .low_paths
                    .iter()
                    .filter(|low| {
                        parsed
                            .cfb_entries()
                            .iter()
                            .any(|entry| normalized(entry.raw_path()) == normalized(low))
                    })
                    .count()
                    == expected_low_visible
        };
        checks.check(
            &format!("compat.new_parent_stride_{action_before}.parity"),
            native_signature == direct_signature
                && branch_shape(&native_parsed)
                && branch_shape(&direct_parsed),
            (
                native_parsed.cfb_entries().len(),
                native_parsed.dest_list().add_delete_action_count(),
                direct_parsed.cfb_entries().len(),
                direct_parsed.dest_list().add_delete_action_count(),
            ),
        )?;
    }

    let overflow_fixture = compat_build_overflow_fixture(&direct, &root, &targets, "overflow")?;
    let recent_fixture_path = DestListManager::recent_files_dest_path()?;
    compat_restore_recent_fixture(&overflow_fixture.directory)?;
    compat_native_visit(&root, &overflow_fixture.visit_file)?;
    settle_backing(&recent_fixture_path)?;
    if !contains(QuickAccess::RecentFiles, &overflow_fixture.visit_file)? {
        return Err("native overflow visit did not persist".into());
    }
    let overflow_native_signature = compat_signature(QuickAccess::RecentFiles)?;
    let overflow_native_parsed = parse_file(&recent_fixture_path)?;
    let overflow_effect = |parsed: &crate::destlist::AutomaticDestinations, visit: &Path| {
        let target_entry = parsed
            .cfb_entries()
            .iter()
            .find(|entry| normalized(entry.raw_path()) == normalized(visit));
        let kept = parsed
            .cfb_entries()
            .iter()
            .filter(|entry| entry.entry_id() <= 1001)
            .count();
        let pruned_ids_absent = parsed
            .cfb_entries()
            .iter()
            .all(|entry| !(1002..=2000).contains(&entry.entry_id()));
        parsed.cfb_entries().len() == 1002
            && kept == 1001
            && pruned_ids_absent
            && parsed.cfb_info().stream("1").is_some()
            && parsed.cfb_info().stream("3ea").is_none()
            && parsed.cfb_info().stream("7d0").is_none()
            && target_entry.is_some_and(|entry| {
                entry.entry_id() == 2001
                    && !entry.is_pinned()
                    && entry.rank() == -1
                    && entry.score() == 1.0
                    && entry.count() == 1
                    && entry.checksum_valid()
                    && parsed.cfb_info().stream(entry.stream_name()).is_some()
            })
    };
    let overflow_native_effect =
        overflow_effect(&overflow_native_parsed, &overflow_fixture.visit_file);
    let overflow_native_count = overflow_native_parsed.cfb_entries().len();
    let overflow_native_action = overflow_native_parsed.dest_list().add_delete_action_count();
    compat_restore_recent_fixture(&overflow_fixture.directory)?;
    direct.add_recent_file(&overflow_fixture.visit_file)?;
    settle_backing(&recent_fixture_path)?;
    settle_backing(&DestListManager::frequent_folders_dest_path()?)?;
    let overflow_direct_signature = compat_signature(QuickAccess::RecentFiles)?;
    let overflow_direct_parsed = parse_file(&recent_fixture_path)?;
    let overflow_direct_effect =
        overflow_effect(&overflow_direct_parsed, &overflow_fixture.visit_file);
    let overflow_diff = overflow_native_signature
        .iter()
        .zip(overflow_direct_signature.iter())
        .find_map(|(native, direct)| {
            (native != direct).then(|| format!("native={native} direct={direct}"))
        })
        .or_else(|| {
            (overflow_native_signature.len() != overflow_direct_signature.len()).then(|| {
                format!(
                    "length native={} direct={}",
                    overflow_native_signature.len(),
                    overflow_direct_signature.len()
                )
            })
        });
    checks.check(
        "compat.add_item_overflow_parity",
        overflow_native_signature == overflow_direct_signature,
        (
            overflow_native_count,
            overflow_native_action,
            overflow_direct_parsed.cfb_entries().len(),
            overflow_direct_parsed.dest_list().add_delete_action_count(),
            overflow_diff,
        ),
    )?;
    checks.check(
        "compat.add_item_overflow_effect",
        overflow_native_effect && overflow_direct_effect,
        (
            overflow_native_effect,
            overflow_direct_effect,
            overflow_native_count,
            overflow_native_action,
        ),
    )?;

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
