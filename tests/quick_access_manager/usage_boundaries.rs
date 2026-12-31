//! Native differential experiments. Run only with the guarded VM runner.

use super::*;
use crate::backend::{QuickAccessBackend, SystemQuickAccessBackend};

const TICKS_PER_SECOND: u64 = 10_000_000;

fn native_visit_fresh(path: &Path) -> TestResult<(u64, u64)> {
    native_visit_fresh_with_parent_check(path, true)
}

fn native_visit_fresh_with_parent_check(
    path: &Path,
    require_parent: bool,
) -> TestResult<(u64, u64)> {
    native_visit_scheduled(path, require_parent, 0)
}

fn native_visit_scheduled(
    path: &Path,
    require_parent: bool,
    call_at: u64,
) -> TestResult<(u64, u64)> {
    let result_path = guarded_root()?.join("native-visit-result.txt");
    if result_path.exists() {
        fs::remove_file(&result_path)?;
    }
    let log_path = guarded_root()?.join("usage").join("native-visit-child.log");
    let log = fs::File::create(&log_path)?;
    let status = Command::new(env::current_exe()?)
        .args([
            "--ignored",
            "--exact",
            "quick_access_manager_diagnostics::usage_boundaries::native_visit_probe",
        ])
        .env("WINCENT_USAGE_NATIVE_TARGET", path)
        .env("WINCENT_USAGE_CALL_AT", call_at.to_string())
        .env(
            "WINCENT_USAGE_WAIT_PARENT",
            if require_parent { "1" } else { "0" },
        )
        .stdout(log.try_clone()?)
        .stderr(log)
        .status()?;
    if !status.success() {
        return Err(format!(
            "native visit child failed: {status}\n{}",
            fs::read_to_string(&log_path)?,
        )
        .into());
    }
    let timing = fs::read_to_string(guarded_root()?.join("native-visit-time.txt"))?;
    let mut fields = timing.split_whitespace();
    Ok((
        fields.next().ok_or("native begin missing")?.parse()?,
        fields.next().ok_or("native end missing")?.parse()?,
    ))
}

#[test]
#[ignore = "VM-only child process used to discard native in-process caches between fixtures"]
fn native_visit_probe() -> TestResult {
    let root = guarded_root()?;
    let target = PathBuf::from(env::var("WINCENT_USAGE_NATIVE_TARGET")?);
    if !target.starts_with(&root) || !target.is_file() {
        return Err("native child target must be an existing file in the guarded root".into());
    }
    println!("native target={}", target.display());
    // Recovery probes must reach the mutation without an earlier query that
    // could itself initialize or rebuild the damaged container.
    if env::var("WINCENT_USAGE_WAIT_PARENT")?.as_str() == "1" {
        let _ = shell::query(QuickAccess::RecentFiles)?;
    }
    std::thread::sleep(Duration::from_secs(3));
    let call_at: u64 = env::var("WINCENT_USAGE_CALL_AT")?.parse()?;
    while current_filetime() < call_at {
        std::thread::sleep(Duration::from_millis(1));
    }
    let begin = current_filetime();
    let result = SystemQuickAccessBackend
        .add_recent_file(&target.to_string_lossy(), Duration::from_secs(60));
    fs::write(root.join("native-visit-result.txt"), format!("{result:?}"))?;
    result?;
    let end = current_filetime();
    fs::write(root.join("native-visit-time.txt"), format!("{begin} {end}"))?;
    let manager = DestListManager::new();
    let persisted = wait_until(
        || Ok(manager.contains_path(&target, QuickAccess::RecentFiles)?),
        Duration::from_secs(30),
    )?;
    if !persisted {
        for (name, path) in [
            ("recent", DestListManager::recent_files_dest_path()?),
            ("frequent", DestListManager::frequent_folders_dest_path()?),
        ] {
            if let Ok(bytes) = fs::read(path) {
                fs::write(
                    root.join("usage").join(format!("native-failed-{name}.cfb")),
                    bytes,
                )?;
            }
        }
        return Err("native child Recent entry did not persist".into());
    }
    if env::var("WINCENT_USAGE_WAIT_PARENT")?.as_str() == "1" {
        let parent = target.parent().ok_or("native child target has no parent")?;
        let parent_persisted = wait_until(
            || Ok(manager.contains_path(parent, QuickAccess::FrequentFolders)?),
            Duration::from_secs(10),
        )?;
        if !parent_persisted {
            return Err("native child Frequent parent did not persist".into());
        }
    }
    std::thread::sleep(Duration::from_secs(1));
    wait_backing_stable()?;
    Ok(())
}

fn recent_directory() -> TestResult<PathBuf> {
    Ok(PathBuf::from(env::var("APPDATA")?).join("Microsoft\\Windows\\Recent"))
}

fn empty_cfb() -> TestResult<Vec<u8>> {
    let mut compound =
        cfb::CompoundFile::create_with_version(cfb::Version::V3, Cursor::new(Vec::new()))?;
    compound.flush()?;
    Ok(compound.into_inner().into_inner())
}

/// Changes a fixture timestamp without extending the production editing API.
fn set_fixture_time(path: &Path, target: &Path, filetime: u64) -> TestResult {
    let original = fs::read(path)?;
    let parsed = DestListManager::parse_file(path)?;
    let entry = parsed
        .cfb_entries()
        .iter()
        .find(|entry| normalized(entry.path()) == normalized(target))
        .ok_or("fixture timestamp target missing")?;
    let mut bytes = parsed
        .cfb_info()
        .stream("DestList")
        .ok_or("fixture DestList missing")?
        .data()
        .to_vec();
    let offset = entry.entry_offset();
    bytes[offset + 0x64..offset + 0x6c].copy_from_slice(&filetime.to_le_bytes());
    // Independent reference CRC over the first 0x70 bytes, treating the CRC as zero.
    let mut crc = u64::MAX;
    for index in 0..0x70 {
        crc ^= u64::from(if index < 8 { 0 } else { bytes[offset + index] });
        for _ in 0..8 {
            crc = (crc >> 1)
                ^ if crc & 1 == 0 {
                    0
                } else {
                    0x92c6_4265_d321_39a4
                };
        }
    }
    bytes[offset..offset + 8].copy_from_slice(&crc.to_le_bytes());
    let mut compound = cfb::CompoundFile::open(Cursor::new(original))?;
    compound.create_stream("/DestList")?.write_all(&bytes)?;
    compound.flush()?;
    fs::write(path, compound.into_inner().into_inner())?;
    Ok(())
}

fn raw_signature(entries: &[DestListEntry]) -> Vec<String> {
    entries
        .iter()
        .map(|entry| {
            format!(
                "{} id={} pin={} rank={} count={} score={:08x} hide={:?}",
                normalized(entry.path()),
                entry.entry_id(),
                entry.pin_status(),
                entry.rank(),
                entry.count(),
                entry.score().to_bits(),
                entry.hide(),
            )
        })
        .collect()
}

fn capture(
    directory: &Path,
    name: &str,
    category: QuickAccess,
    direct: &DestListManager,
) -> TestResult<Vec<String>> {
    let path = match category {
        QuickAccess::RecentFiles => DestListManager::recent_files_dest_path()?,
        QuickAccess::FrequentFolders => DestListManager::frequent_folders_dest_path()?,
        QuickAccess::All => return Err("capture needs one category".into()),
    };
    let bytes = fs::read(&path)?;
    fs::write(directory.join(format!("{name}.cfb")), &bytes)?;
    let parsed = DestListManager::parse_file(&path)?;
    let signature = raw_signature(parsed.cfb_entries());
    let ui: Vec<_> = direct
        .ui_entries(category)?
        .iter()
        .map(|entry| normalized(entry.path()))
        .collect();
    let shell = shell::query(category)?;
    let header = parsed.dest_list();
    let header_signature = format!(
        "version={} entries={} pinned={} counter={:08x} last_id={} actions={}",
        header.version(),
        header.declared_entry_count(),
        header.pinned_entry_count(),
        header.header_counter_raw(),
        header.last_entry_id(),
        header.add_delete_action_count(),
    );
    let report = format!("{header_signature}\nraw={signature:#?}\nui={ui:#?}\nshell={shell:#?}\n");
    fs::write(directory.join(format!("{name}.txt")), report)?;
    metadata::verify(&path)?;
    let mut combined = vec![header_signature];
    combined.extend(signature);
    Ok(combined)
}

fn make_folder_fixture(
    root: &Path,
    directory: &Path,
    direct: &DestListManager,
    normal_count: usize,
) -> TestResult<Vec<PathBuf>> {
    stop_explorer_processes()?;
    direct.empty_entries(QuickAccess::All)?;
    // Keep ordinary ordering/timing samples independent of native recovery
    // from root-only containers. That state has its own corruption experiment.
    let recent_backing = DestListManager::recent_files_dest_path()?;
    let mut recent_cfb = cfb::CompoundFile::open(Cursor::new(fs::read(&recent_backing)?))?;
    let mut recent_header = [0_u8; 0x20];
    recent_header[..4].copy_from_slice(&4_u32.to_le_bytes());
    recent_cfb
        .create_stream("/DestList")?
        .write_all(&recent_header)?;
    recent_cfb.flush()?;
    fs::write(recent_backing, recent_cfb.into_inner().into_inner())?;
    let mut paths = Vec::new();
    let mut edit = direct.edit(QuickAccess::FrequentFolders)?;
    for index in 0..3 {
        let path = root.join("targets").join(format!("pin-{index}"));
        fs::create_dir_all(&path)?;
        edit.add_pinned_frequent_folder(&path)?;
        edit.update_item(
            &path,
            DestListItemUpdate::new()
                .with_score(10.0 * (index + 1) as f32)
                .with_rank(20 - index),
        )?;
        paths.push(path);
    }
    for index in 0..normal_count {
        let path = root.join("targets").join(format!("normal-{index}"));
        fs::create_dir_all(&path)?;
        edit.add_frequent_folder(&path)?;
        paths.push(path);
    }
    // Higher scores have larger ranks. Pin orders, scores and raw order conflict.
    for (index, path) in paths.iter().skip(3).enumerate() {
        edit.update_item(
            path,
            DestListItemUpdate::new()
                .with_score(3.0 + index as f32)
                .with_rank(index as i32)
                .with_access_count(5),
        )?;
    }
    edit.commit()?;
    // Put pins in an order distinct from both pin order and score order.
    let backing = DestListManager::frequent_folders_dest_path()?;
    let parsed = DestListManager::parse_file(&backing)?;
    let old = parsed
        .cfb_info()
        .stream("DestList")
        .ok_or("missing fixture stream")?
        .data();
    let mut reordered = old[..0x20].to_vec();
    for entry in parsed
        .cfb_entries()
        .iter()
        .filter(|entry| !entry.is_pinned())
    {
        reordered.extend_from_slice(
            &old[entry.entry_offset()..entry.entry_offset() + entry.entry_len()],
        );
    }
    for pin in [0, 2, 1] {
        let entry = parsed
            .cfb_entries()
            .iter()
            .find(|entry| entry.pin_status() == pin)
            .ok_or("missing fixture pin")?;
        reordered.extend_from_slice(
            &old[entry.entry_offset()..entry.entry_offset() + entry.entry_len()],
        );
    }
    let mut compound = cfb::CompoundFile::open(Cursor::new(fs::read(&backing)?))?;
    compound.create_stream("/DestList")?.write_all(&reordered)?;
    compound.flush()?;
    fs::write(&backing, compound.into_inner().into_inner())?;
    copy_directory_contents(&recent_directory()?, directory)?;
    start_explorer_process()?;
    Ok(paths)
}

fn folder_order(
    root: &Path,
    directory: &Path,
    checks: &mut Checks,
    _native: &QuickAccessManager,
    direct: &DestListManager,
) -> TestResult {
    for (case, normal_count, ties) in [("2", 2, false), ("6", 6, false), ("6-ties", 6, true)] {
        let fixture = directory.join(format!("folder-fixture-{case}"));
        let paths = make_folder_fixture(root, &fixture, direct, normal_count)?;
        if ties {
            let mut edit = direct.edit(QuickAccess::FrequentFolders)?;
            for (index, path) in paths.iter().enumerate() {
                edit.update_item(
                    path,
                    DestListItemUpdate::new().with_score(if index < 3 { 0.0 } else { 1.0 }),
                )?;
            }
            edit.commit()?;
            stop_explorer_processes()?;
            copy_directory_contents(&recent_directory()?, &fixture)?;
            start_explorer_process()?;
        }
        let parent = root.join("targets").join(format!("new-parent-{case}"));
        fs::create_dir_all(&parent)?;
        let file = parent.join(format!("new-{case}.txt"));
        fs::write(&file, b"new parent")?;
        let mut signatures = Vec::new();
        for (label, use_native) in [("native", true), ("direct", false)] {
            restore_recent_from_baseline(&fixture)?;
            let stage = format!("new-parent-{case}-{label}");
            capture(
                directory,
                &format!("{stage}-before"),
                QuickAccess::FrequentFolders,
                direct,
            )?;
            if use_native {
                native_visit_fresh(&file)?;
            } else {
                direct.add_recent_file(&file)?;
            }
            wait_backing_stable()?;
            signatures.push(capture(
                directory,
                &stage,
                QuickAccess::FrequentFolders,
                direct,
            )?);
        }
        checks.check(
            &format!("usage.new_parent.{case}.raw_parity"),
            signatures[0] == signatures[1],
            &signatures,
        )?;

        let existing = &paths[3 + normal_count - 1];
        let file = existing.join(format!("existing-{case}.txt"));
        fs::write(&file, b"existing parent")?;
        let mut signatures = Vec::new();
        for (label, use_native) in [("native", true), ("direct", false)] {
            restore_recent_from_baseline(&fixture)?;
            stop_explorer_processes()?;
            set_fixture_time(
                &DestListManager::frequent_folders_dest_path()?,
                existing,
                current_filetime() - 60 * TICKS_PER_SECOND,
            )?;
            start_explorer_process()?;
            if use_native {
                native_visit_fresh(&file)?;
            } else {
                direct.add_recent_file(&file)?;
            }
            wait_backing_stable()?;
            signatures.push(capture(
                directory,
                &format!("existing-{case}-{label}"),
                QuickAccess::FrequentFolders,
                direct,
            )?);
            let ui: Vec<_> = direct
                .ui_entries(QuickAccess::FrequentFolders)?
                .iter()
                .map(|entry| normalized(entry.path()))
                .collect();
            let shell: Vec<_> = shell::query(QuickAccess::FrequentFolders)?
                .iter()
                .map(normalized)
                .collect();
            checks.check(
                &format!("usage.existing.{case}.{label}.shell_order"),
                ui == shell,
                (&ui, &shell),
            )?;
        }
        checks.check(
            &format!("usage.existing.{case}.raw_parity"),
            signatures[0] == signatures[1],
            signatures,
        )?;
    }
    Ok(())
}

fn score_threshold(
    root: &Path,
    directory: &Path,
    checks: &mut Checks,
    _native: &QuickAccessManager,
    direct: &DestListManager,
) -> TestResult {
    for total in [149, 150, 151] {
        for new_parent in [false, true] {
            let fixture = directory.join(format!("score-fixture-{total}-{new_parent}"));
            let paths = make_folder_fixture(root, &fixture, direct, 1)?;
            direct.update_item(
                &paths[3],
                QuickAccess::FrequentFolders,
                DestListItemUpdate::new().with_score((total - 60) as f32),
            )?;
            stop_explorer_processes()?;
            copy_directory_contents(&recent_directory()?, &fixture)?;
            start_explorer_process()?;
            let parent = if new_parent {
                root.join("targets").join(format!("threshold-new-{total}"))
            } else {
                paths[3].clone()
            };
            fs::create_dir_all(&parent)?;
            let file = parent.join(format!("threshold-{total}-{new_parent}.txt"));
            fs::write(&file, b"score threshold")?;
            let mut signatures = Vec::new();
            for (label, use_native) in [("native", true), ("direct", false)] {
                restore_recent_from_baseline(&fixture)?;
                if !new_parent {
                    stop_explorer_processes()?;
                    set_fixture_time(
                        &DestListManager::frequent_folders_dest_path()?,
                        &parent,
                        current_filetime() - 60 * TICKS_PER_SECOND,
                    )?;
                    start_explorer_process()?;
                }
                if use_native {
                    native_visit_fresh(&file)?;
                } else {
                    direct.add_recent_file(&file)?;
                }
                wait_backing_stable()?;
                signatures.push(capture(
                    directory,
                    &format!("score-{total}-{new_parent}-{label}"),
                    QuickAccess::FrequentFolders,
                    direct,
                )?);
            }
            checks.check(
                &format!("usage.score.{total}.{new_parent}.parity"),
                signatures[0] == signatures[1],
                signatures,
            )?;
        }
    }
    Ok(())
}

fn timing_and_age(
    root: &Path,
    directory: &Path,
    checks: &mut Checks,
    _native: &QuickAccessManager,
    direct: &DestListManager,
) -> TestResult {
    let fixture = directory.join("time-fixture");
    let paths = make_folder_fixture(root, &fixture, direct, 1)?;
    let parent = &paths[3];
    let backing = DestListManager::frequent_folders_dest_path()?;
    let mut report = File::create(directory.join("timing.tsv"))?;
    writeln!(
        report,
        "age_seconds\tmanager\tcall_begin_ticks\tcall_end_ticks\tobserved_ticks\tcount\tscore_bits"
    )?;
    for seconds in [29, 30, 31, 86_400, 30 * 86_400, 365 * 86_400] {
        let file = parent.join(format!("time-{seconds}.txt"));
        fs::write(&file, b"time boundary")?;
        let mut results = Vec::new();
        for (label, use_native) in [("native", true), ("direct", false)] {
            restore_recent_from_baseline(&fixture)?;
            stop_explorer_processes()?;
            // Reserve startup time, then invoke at the scheduled age. The
            // observed interval is recorded, including asynchronous native work.
            let call_at = current_filetime() + 10 * TICKS_PER_SECOND;
            let previous = call_at - seconds * TICKS_PER_SECOND;
            set_fixture_time(&backing, parent, previous)?;
            start_explorer_process()?;
            let deadline = Instant::now() + Duration::from_secs(30);
            while !use_native && current_filetime() < call_at {
                if Instant::now() >= deadline {
                    return Err("clock scheduling deadline exceeded".into());
                }
                std::thread::sleep(Duration::from_millis(1));
            }
            let before = current_filetime();
            let (call_begin, call_end) = if use_native {
                native_visit_scheduled(&file, true, call_at)?
            } else {
                direct.add_recent_file(&file)?;
                (before, current_filetime())
            };
            if seconds >= 30 {
                let _ = wait_until(
                    || {
                        Ok(direct
                            .entries(QuickAccess::FrequentFolders)?
                            .iter()
                            .any(|entry| {
                                normalized(entry.path()) == normalized(parent) && entry.count() == 6
                            }))
                    },
                    Duration::from_secs(8),
                )?;
            }
            wait_backing_stable()?;
            let after = current_filetime();
            let entry = direct
                .entries(QuickAccess::FrequentFolders)?
                .into_iter()
                .find(|entry| normalized(entry.path()) == normalized(parent))
                .ok_or("time fixture lost parent")?;
            writeln!(
                report,
                "{seconds}\t{label}\t{}\t{}\t{}\t{}\t{:08x}",
                call_begin - previous,
                call_end - previous,
                after - previous,
                entry.count(),
                entry.score().to_bits(),
            )?;
            report.flush()?;
            let expected_count = if seconds < 30 { 5 } else { 6 };
            let interval_valid = if seconds < 30 {
                call_end - previous < 30 * TICKS_PER_SECOND
            } else {
                call_begin - previous >= 30 * TICKS_PER_SECOND
            };
            checks.check(
                &format!("usage.time.{seconds}.{label}.count"),
                interval_valid && entry.count() == expected_count,
                (
                    call_begin - previous,
                    call_end - previous,
                    after - previous,
                    entry.count(),
                    entry.score(),
                ),
            )?;
            results.push((entry.count(), entry.score().to_bits()));
            capture(
                directory,
                &format!("time-{seconds}-{label}"),
                QuickAccess::FrequentFolders,
                direct,
            )?;
        }
        checks.check(
            &format!("usage.time.{seconds}.parity"),
            results[0] == results[1],
            results,
        )?;
    }
    Ok(())
}

fn recent_window(
    root: &Path,
    directory: &Path,
    checks: &mut Checks,
    native: &QuickAccessManager,
    direct: &DestListManager,
) -> TestResult {
    let fixture = directory.join("recent-fixture");
    make_folder_fixture(root, &fixture, direct, 0)?;
    for count in [19, 20, 21] {
        let parent = root.join("targets").join(format!("window-{count}"));
        fs::create_dir_all(&parent)?;
        let mut results = Vec::new();
        for (label, use_native) in [("native", true), ("direct", false)] {
            restore_recent_from_baseline(&fixture)?;
            for index in 0..count {
                let file = parent.join(format!("file-{index:02}.txt"));
                fs::write(&file, b"recent window")?;
                if use_native {
                    native.add_item(&file)?;
                } else {
                    direct.add_recent_file(&file)?;
                }
            }
            // An unchanged file across two reads can precede native async
            // persistence. Require the expected records before sampling UI.
            let persisted = wait_until(
                || {
                    let entries = direct.entries(QuickAccess::RecentFiles)?;
                    Ok(entries.len() == count
                        && entries.iter().all(|entry| {
                            Path::new(entry.path()).parent().is_some_and(|candidate| {
                                normalized(candidate) == normalized(&parent)
                            })
                        }))
                },
                WAIT,
            )?;
            checks.require(
                &format!("usage.recent.{count}.{label}.persisted"),
                persisted,
                format!("expected {count} records under {}", parent.display()),
            )?;
            wait_backing_stable()?;
            capture(
                directory,
                &format!("recent-{count}-{label}"),
                QuickAccess::RecentFiles,
                direct,
            )?;
            let shell: Vec<_> = shell::query(QuickAccess::RecentFiles)?
                .iter()
                .map(normalized)
                .collect();
            let ui: Vec<_> = direct
                .ui_entries(QuickAccess::RecentFiles)?
                .iter()
                .map(|entry| normalized(entry.path()))
                .collect();
            let expected: Vec<_> = (0..count)
                .rev()
                .take(20)
                .map(|index| normalized(parent.join(format!("file-{index:02}.txt"))))
                .collect();
            checks.check(
                &format!("usage.recent.{count}.{label}.window"),
                ui == shell && shell == expected,
                (&ui, &shell),
            )?;
            results.push(shell);
            if count == 21 {
                let newest = parent.join("file-20.txt");
                direct.update_item(
                    &newest,
                    QuickAccess::RecentFiles,
                    DestListItemUpdate::new().with_ordinary_candidate_hidden(true),
                )?;
                restart_explorer_with_quick_access_view()?;
                capture(
                    directory,
                    &format!("recent-hidden-{label}"),
                    QuickAccess::RecentFiles,
                    direct,
                )?;
                let shell: Vec<_> = shell::query(QuickAccess::RecentFiles)?
                    .iter()
                    .map(normalized)
                    .collect();
                let ui: Vec<_> = direct
                    .ui_entries(QuickAccess::RecentFiles)?
                    .iter()
                    .map(|entry| normalized(entry.path()))
                    .collect();
                let expected: Vec<_> = (0..20)
                    .rev()
                    .map(|index| normalized(parent.join(format!("file-{index:02}.txt"))))
                    .collect();
                checks.check(
                    &format!("usage.recent.hidden.{label}.shell_parity"),
                    ui == shell && shell == expected,
                    (&ui, &shell),
                )?;
            }
        }
        checks.check(
            &format!("usage.recent.{count}.native_direct"),
            results[0] == results[1],
            results,
        )?;
    }
    Ok(())
}

fn lifecycle_and_links(
    root: &Path,
    directory: &Path,
    checks: &mut Checks,
    native: &QuickAccessManager,
    direct: &DestListManager,
) -> TestResult {
    let fixture = directory.join("lifecycle-fixture");
    let paths = make_folder_fixture(root, &fixture, direct, 1)?;
    let parent = &paths[3];
    let file = parent.join("lifecycle.txt");
    fs::write(&file, b"lifecycle")?;
    let parent_fields = || -> TestResult<_> {
        let entries = direct.entries(QuickAccess::FrequentFolders)?;
        let entry = entries
            .iter()
            .find(|entry| normalized(entry.path()) == normalized(parent))
            .ok_or("lifecycle parent missing")?;
        Ok((
            entry.pin_status(),
            entry.score(),
            entry.count(),
            entry.rank(),
        ))
    };
    restore_recent_from_baseline(&fixture)?;
    let pin_preflight = native.add_item(parent);
    fs::write(
        directory.join("lifecycle-qam-pin-preflight.txt"),
        format!("{pin_preflight:?}"),
    )?;
    checks.check(
        "usage.lifecycle.qam.visible_folder_is_duplicate",
        matches!(pin_preflight, Err(WincentError::AlreadyExists { .. })),
        &pin_preflight,
    )?;
    // The facade rejects an already visible unpinned folder as a duplicate.
    // Invoke its native backend directly to exercise the Shell pin operation.
    SystemQuickAccessBackend
        .add_frequent_folder(&parent.to_string_lossy(), Duration::from_secs(60))?;
    let _ = wait_until(
        || {
            Ok(direct
                .entries(QuickAccess::FrequentFolders)?
                .iter()
                .any(|entry| normalized(entry.path()) == normalized(parent) && entry.is_pinned()))
        },
        Duration::from_secs(10),
    )?;
    wait_backing_stable()?;
    capture(
        directory,
        "lifecycle-native-pinned",
        QuickAccess::FrequentFolders,
        direct,
    )?;
    checks.check(
        "usage.lifecycle.native.pin",
        matches!(parent_fields()?, (3, 3.0, 5, _)),
        parent_fields()?,
    )?;
    stop_explorer_processes()?;
    set_fixture_time(
        &DestListManager::frequent_folders_dest_path()?,
        parent,
        current_filetime() - 60 * TICKS_PER_SECOND,
    )?;
    start_explorer_process()?;
    native_visit_fresh(&file)?;
    wait_backing_stable()?;
    capture(
        directory,
        "lifecycle-native-visited",
        QuickAccess::FrequentFolders,
        direct,
    )?;
    checks.check(
        "usage.lifecycle.native.visit",
        parent_fields()? == (3, 4.0, 6, 3),
        parent_fields()?,
    )?;
    let visited_actions =
        DestListManager::parse_file(DestListManager::frequent_folders_dest_path()?)?
            .dest_list()
            .add_delete_action_count();
    native.remove_item(parent)?;
    let _ = wait_until(
        || {
            Ok(direct
                .entries(QuickAccess::FrequentFolders)?
                .iter()
                .any(|entry| normalized(entry.path()) == normalized(parent) && !entry.is_pinned()))
        },
        Duration::from_secs(10),
    )?;
    wait_backing_stable()?;
    capture(
        directory,
        "lifecycle-native-unpinned",
        QuickAccess::FrequentFolders,
        direct,
    )?;
    let native_unpinned = parent_fields()?;
    let unpinned_actions =
        DestListManager::parse_file(DestListManager::frequent_folders_dest_path()?)?
            .dest_list()
            .add_delete_action_count();
    checks.check(
        "usage.lifecycle.native.unpin_retains_entry_and_clears_count",
        native_unpinned == (-1, 4.0, 0, 3) && visited_actions == unpinned_actions,
        (native_unpinned, visited_actions, unpinned_actions),
    )?;
    let native_remove = native.remove_item(parent);
    wait_backing_stable()?;
    capture(
        directory,
        "lifecycle-native-removed",
        QuickAccess::FrequentFolders,
        direct,
    )?;
    fs::write(
        directory.join("lifecycle-native-remove.txt"),
        format!("{native_remove:?}"),
    )?;
    checks.check(
        "usage.lifecycle.native.hidden_folder_is_absent",
        matches!(native_remove, Err(WincentError::NotInQuickAccess { .. })),
        &native_remove,
    )?;

    // Direct field updates expose explicit editing semantics. Record the
    // complete sequence alongside the native one without assuming equivalence.
    restore_recent_from_baseline(&fixture)?;
    direct.update_item(
        parent,
        QuickAccess::FrequentFolders,
        DestListItemUpdate::new().with_pin_status(3),
    )?;
    capture(
        directory,
        "lifecycle-direct-pinned",
        QuickAccess::FrequentFolders,
        direct,
    )?;
    stop_explorer_processes()?;
    set_fixture_time(
        &DestListManager::frequent_folders_dest_path()?,
        parent,
        current_filetime() - 60 * TICKS_PER_SECOND,
    )?;
    start_explorer_process()?;
    direct.add_recent_file(&file)?;
    capture(
        directory,
        "lifecycle-direct-visited",
        QuickAccess::FrequentFolders,
        direct,
    )?;
    direct.update_item(
        parent,
        QuickAccess::FrequentFolders,
        DestListItemUpdate::new().with_pin_status(-1),
    )?;
    capture(
        directory,
        "lifecycle-direct-unpinned",
        QuickAccess::FrequentFolders,
        direct,
    )?;
    checks.check(
        "usage.lifecycle.direct.raw_unpin_preserves_count",
        parent_fields()? == (-1, 4.0, 6, 3),
        parent_fields()?,
    )?;
    direct.update_item(
        parent,
        QuickAccess::FrequentFolders,
        DestListItemUpdate::new().with_access_count(0),
    )?;
    checks.check(
        "usage.lifecycle.direct.composite_unpin_matches_native_fields",
        parent_fields()? == native_unpinned,
        (parent_fields()?, native_unpinned),
    )?;
    direct.remove_entry(parent, QuickAccess::FrequentFolders)?;
    checks.check(
        "usage.lifecycle.direct.physical_delete",
        !direct
            .entries(QuickAccess::FrequentFolders)?
            .iter()
            .any(|entry| normalized(entry.path()) == normalized(parent)),
        parent,
    )?;

    // An additional .lnk pointing at the same target must not cause a new
    // colliding filename or leave one of the matching links behind on removal.
    restore_recent_from_baseline(&fixture)?;
    direct.add_recent_file(&file)?;
    let original = find_windows_recent_links_for_target(&file.to_string_lossy())?;
    let duplicate = recent_directory()?.join("wincent-duplicate-target.lnk");
    fs::copy(
        original.first().ok_or("missing initial shortcut")?,
        &duplicate,
    )?;
    let before = find_windows_recent_links_for_target(&file.to_string_lossy())?;
    let duplicate_add = direct.add_recent_file(&file);
    let after = find_windows_recent_links_for_target(&file.to_string_lossy())?;
    checks.check(
        "usage.links.duplicate_add_preserves_links",
        matches!(duplicate_add, Err(WincentError::AlreadyExists { .. }))
            && before == after
            && after.len() == 2,
        (&duplicate_add, &before, &after),
    )?;
    direct.remove_entry(&file, QuickAccess::RecentFiles)?;
    checks.check(
        "usage.links.duplicate_remove_cleans_all",
        find_windows_recent_links_for_target(&file.to_string_lossy())?.is_empty(),
        &after,
    )?;
    Ok(())
}

fn corrupt_states(
    root: &Path,
    directory: &Path,
    checks: &mut Checks,
    _native: &QuickAccessManager,
    direct: &DestListManager,
) -> TestResult {
    let fixture = directory.join("corrupt-fixture");
    let paths = make_folder_fixture(root, &fixture, direct, 1)?;
    let seed = paths[3].join("corruption-seed.txt");
    fs::write(&seed, b"recovery baseline")?;
    direct.add_recent_file(&seed)?;
    stop_explorer_processes()?;
    copy_directory_contents(&recent_directory()?, &fixture)?;
    start_explorer_process()?;
    let mut report = File::create(directory.join("corruption.tsv"))?;
    writeln!(
        report,
        "category\tstate\tdirect_query\tdirect_edit\tnative_add\tnative_parse"
    )?;
    for (label, category, path) in [
        (
            "recent",
            QuickAccess::RecentFiles,
            DestListManager::recent_files_dest_path()?,
        ),
        (
            "frequent",
            QuickAccess::FrequentFolders,
            DestListManager::frequent_folders_dest_path()?,
        ),
    ] {
        for state in [
            "missing",
            "zero-file",
            "root-only",
            "zero-stream",
            "empty-v4",
            "bad-crc",
            "missing-link",
        ] {
            restore_recent_from_baseline(&fixture)?;
            let case = format!("{label}-{state}");
            let parent = root.join("targets").join(format!("corrupt-{case}"));
            fs::create_dir_all(&parent)?;
            let file = parent.join(format!("{case}.txt"));
            fs::write(&file, b"recovery probe")?;
            stop_explorer_processes()?;
            match state {
                "missing" => fs::remove_file(&path)?,
                "zero-file" => fs::write(&path, [])?,
                "root-only" => fs::write(&path, empty_cfb()?)?,
                "zero-stream" => {
                    let mut compound = cfb::CompoundFile::open(Cursor::new(fs::read(&path)?))?;
                    compound.create_stream("/DestList")?;
                    compound.flush()?;
                    fs::write(&path, compound.into_inner().into_inner())?;
                }
                "empty-v4" => {
                    let mut compound = cfb::CompoundFile::open(Cursor::new(empty_cfb()?))?;
                    let mut header = [0_u8; 0x20];
                    header[..4].copy_from_slice(&4_u32.to_le_bytes());
                    compound.create_stream("/DestList")?.write_all(&header)?;
                    compound.flush()?;
                    fs::write(&path, compound.into_inner().into_inner())?;
                }
                "bad-crc" => {
                    let parsed = DestListManager::parse_file(&path)?;
                    let mut bytes = parsed
                        .cfb_info()
                        .stream("DestList")
                        .ok_or("missing stream")?
                        .data()
                        .to_vec();
                    bytes[0x20] ^= 1;
                    let mut compound = cfb::CompoundFile::open(Cursor::new(fs::read(&path)?))?;
                    compound.create_stream("/DestList")?.write_all(&bytes)?;
                    compound.flush()?;
                    fs::write(&path, compound.into_inner().into_inner())?;
                }
                "missing-link" => {
                    let parsed = DestListManager::parse_file(&path)?;
                    let name = parsed
                        .cfb_entries()
                        .first()
                        .ok_or("missing entry")?
                        .stream_name();
                    let mut compound = cfb::CompoundFile::open(Cursor::new(fs::read(&path)?))?;
                    compound.remove_stream(format!("/{name}"))?;
                    compound.flush()?;
                    fs::write(&path, compound.into_inner().into_inner())?;
                }
                _ => unreachable!(),
            }
            let before = fs::read(&path).ok();
            if let Some(bytes) = &before {
                fs::write(directory.join(format!("corrupt-{case}-before.cfb")), bytes)?;
            }
            let query = direct.entries(category);
            let edit = direct.edit(category).map(|session| session.discard());
            checks.check(
                &format!("usage.corrupt.{case}.inspection_preserves_bytes"),
                before == fs::read(&path).ok(),
                (&query, &edit),
            )?;
            // Start Explorer without requiring successful queries of the damaged
            // container. Normal startup uses those queries as readiness checks.
            Command::new(PathBuf::from(env::var("WINDIR")?).join("explorer.exe"))
                .stdin(Stdio::null())
                .stdout(Stdio::null())
                .stderr(Stdio::null())
                .spawn()?;
            std::thread::sleep(Duration::from_secs(2));
            // A malformed file can fail the facade's parser preflight. Recovery
            // must reach the real system operation to serve as a native oracle.
            let native_add = native_visit_fresh_with_parent_check(&file, false);
            let native_result = fs::read_to_string(root.join("native-visit-result.txt"))?;
            let compare_initialization =
                label == "frequent" && matches!(state, "root-only" | "zero-stream" | "empty-v4");
            let parent_persisted = if compare_initialization {
                // Wait through Direct reads without a pre-operation Shell query
                // that could initialize the fixture before the native mutation.
                wait_until(
                    || Ok(direct.contains_path(&parent, QuickAccess::FrequentFolders)?),
                    WAIT,
                )?
            } else {
                false
            };
            wait_backing_stable()?;
            let after = fs::read(&path).ok();
            if let Some(bytes) = &after {
                fs::write(
                    directory.join(format!("corrupt-{case}-native-after.cfb")),
                    bytes,
                )?;
            }
            let parsed = DestListManager::parse_file(&path);
            let parsed_summary = parsed.as_ref().map(|parsed| {
                (
                    parsed.dest_list().version(),
                    raw_signature(parsed.cfb_entries()),
                )
            });
            write_tsv_row(
                &mut report,
                &[
                    label.to_string(),
                    state.to_string(),
                    format!("{query:?}"),
                    format!("{edit:?}"),
                    format!("call={native_result} child={native_add:?}"),
                    format!("{parsed_summary:?}"),
                ],
            )?;
            report.flush()?;
            if compare_initialization {
                checks.require(
                    &format!("usage.corrupt.{case}.native_parent_persisted"),
                    parent_persisted,
                    (&native_add, &native_result),
                )?;
                let native_parsed = parsed?;
                let native_signature = raw_signature(native_parsed.cfb_entries());
                let native_header = native_parsed.dest_list();
                let native_counters = (
                    native_header.version(),
                    native_header.declared_entry_count(),
                    native_header.pinned_entry_count(),
                    native_header.header_counter_raw(),
                    native_header.last_entry_id(),
                    native_header.add_delete_action_count(),
                );
                checks.check(
                    &format!("usage.corrupt.{case}.native_initial_rank"),
                    native_parsed.cfb_entries().len() == 1
                        && native_parsed.cfb_entries()[0].rank()
                            == if state == "empty-v4" { 0 } else { -1 },
                    &native_signature,
                )?;
                restore_recent_from_baseline(&fixture)?;
                stop_explorer_processes()?;
                fs::write(&path, before.as_ref().ok_or("empty fixture missing")?)?;
                direct.add_recent_file(&file)?;
                let direct_bytes = fs::read(&path)?;
                fs::write(
                    directory.join(format!("corrupt-{case}-direct-after.cfb")),
                    &direct_bytes,
                )?;
                let direct_parsed = DestListManager::parse_file(&path)?;
                let direct_signature = raw_signature(direct_parsed.cfb_entries());
                let direct_header = direct_parsed.dest_list();
                let direct_counters = (
                    direct_header.version(),
                    direct_header.declared_entry_count(),
                    direct_header.pinned_entry_count(),
                    direct_header.header_counter_raw(),
                    direct_header.last_entry_id(),
                    direct_header.add_delete_action_count(),
                );
                checks.check(
                    &format!("usage.corrupt.{case}.initial_usage_parity"),
                    native_signature == direct_signature && native_counters == direct_counters,
                    (
                        &native_signature,
                        &direct_signature,
                        native_counters,
                        direct_counters,
                    ),
                )?;
                start_explorer_process()?;
            }
        }
    }
    Ok(())
}

#[test]
#[ignore = "VM-only native differential ordering, time and result-window experiments"]
fn usage_boundaries_vm() -> TestResult {
    let root = guarded_root()?;
    let mut checks = Checks::new(&root)?;
    let directory = root.join("usage");
    fs::create_dir_all(&directory)?;
    let native = QuickAccessManager::builder()
        .try_timeout(Duration::from_secs(60))?
        .build();
    let direct = DestListManager::with_timeout(Duration::from_secs(60))?;
    let build = crate::platform::windows::get_windows_version()?.build();
    checks.require(
        "usage.environment",
        build == 19_045,
        format!("Win10 22H2 reference experiments, actual build={build}"),
    )?;
    fs::copy(
        PathBuf::from(env::var("WINDIR")?).join("System32\\windows.storage.dll"),
        directory.join("windows.storage.dll"),
    )?;
    type UsageCase =
        fn(&Path, &Path, &mut Checks, &QuickAccessManager, &DestListManager) -> TestResult;
    let cases: [(&str, UsageCase); 6] = [
        ("ordering", folder_order),
        ("timing", timing_and_age),
        ("score", score_threshold),
        ("recent", recent_window),
        ("lifecycle", lifecycle_and_links),
        ("corruption", corrupt_states),
    ];
    let selection = env::var("WINCENT_USAGE_CASES").unwrap_or_default();
    let selected: Vec<_> = if selection.is_empty() {
        cases.iter().map(|(name, _)| *name).collect()
    } else {
        selection.split(',').collect()
    };
    checks.require(
        "usage.selection",
        selected
            .iter()
            .all(|name| cases.iter().any(|(known, _)| name == known))
            && selected.iter().copied().collect::<HashSet<_>>().len() == selected.len(),
        &selected,
    )?;
    for (name, run) in cases {
        if !selected.contains(&name) {
            continue;
        }
        for artifact in [
            "native-visit-child.log",
            "native-failed-recent.cfb",
            "native-failed-frequent.cfb",
        ] {
            let path = directory.join(artifact);
            if path.exists() {
                fs::remove_file(path)?;
            }
        }
        let result = run(&root, &directory, &mut checks, &native, &direct);
        if result.is_err() {
            let log = directory.join("native-visit-child.log");
            if log.exists() {
                fs::copy(log, directory.join(format!("{name}-native-child.log")))?;
            }
            for category in ["recent", "frequent"] {
                let source = directory.join(format!("native-failed-{category}.cfb"));
                if source.exists() {
                    fs::copy(
                        source,
                        directory.join(format!("{name}-failed-{category}.cfb")),
                    )?;
                }
            }
        }
        // Each group restores its own fixture. Preserve failed groups as
        // failed checks while still collecting independent native experiments.
        checks.check(
            &format!("usage.{name}.completed"),
            result.is_ok(),
            format!("{result:?}"),
        )?;
    }
    checks.check(
        "suite.completed",
        true,
        format!("native differential groups completed: {selected:?}"),
    )?;
    if checks.failures != 0 {
        return Err(format!("{} / {} checks failed", checks.failures, checks.count).into());
    }
    Ok(())
}
