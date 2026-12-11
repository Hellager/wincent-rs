//! VM-only large DestList clear comparison, invoked by the guarded QAM suite.

use std::fs;
use std::path::Path;
use std::time::Duration;
use std::time::Instant;

use super::{Checks, TestResult};
use crate::destlist::DestListManager;
use crate::{QuickAccess, QuickAccessManager, WincentResult};

const RECENT_COUNT: usize = 205;
const PIN_COUNT: usize = 23;
const UNPINNED_COUNT: usize = 105;

fn counts() -> WincentResult<(usize, usize, usize, usize)> {
    let manager = DestListManager::new();
    let recent = manager.entries(QuickAccess::RecentFiles)?;
    let frequent = manager.entries(QuickAccess::FrequentFolders)?;
    let pinned = frequent.iter().filter(|entry| entry.is_pinned()).count();
    let recent_ui = manager.ui_entries(QuickAccess::RecentFiles)?.len();
    Ok((recent.len(), frequent.len(), pinned, recent_ui))
}

fn seed(root: &Path, phase: &str) -> WincentResult<()> {
    let targets = root.join("targets").join(phase);
    fs::create_dir_all(&targets)?;
    let manager = DestListManager::new();
    let mut recent = manager.edit(QuickAccess::RecentFiles)?;
    for index in 0..RECENT_COUNT {
        let file = targets.join(format!("recent-{index:03}.txt"));
        fs::write(&file, b"clear stress fixture")?;
        recent.add_recent_file(&file)?;
    }
    recent.commit()?;
    let mut frequent = manager.edit(QuickAccess::FrequentFolders)?;
    for index in 0..PIN_COUNT {
        let folder = targets.join(format!("pinned-{index:03}"));
        fs::create_dir_all(&folder)?;
        frequent.add_pinned_frequent_folder(&folder)?;
    }
    for index in 0..UNPINNED_COUNT {
        let folder = targets.join(format!("ordinary-{index:03}"));
        fs::create_dir_all(&folder)?;
        frequent.add_frequent_folder(&folder)?;
    }
    frequent.commit()?;
    Ok(())
}

pub(super) fn run(root: &Path, checks: &mut Checks) -> TestResult {
    let direct = DestListManager::new();
    let native = QuickAccessManager::builder()
        .try_timeout(Duration::from_secs(180))?
        .build();
    let mut report = String::from("phase\telapsed_ms\tbefore\tafter\n");
    for phase in [
        "native_recent",
        "direct_recent",
        "native_frequent",
        "direct_frequent",
    ] {
        direct.empty_entries_with_broad_link_cleanup(QuickAccess::All)?;
        seed(root, phase)?;
        let before = counts()?;
        checks.require(
            &format!("{phase}.fixture"),
            before.0 > 200 && before.2 > 20 && before.1 - before.2 > 100,
            before,
        )?;
        let category = if phase.ends_with("recent") {
            QuickAccess::RecentFiles
        } else {
            QuickAccess::FrequentFolders
        };
        let start = Instant::now();
        if phase.starts_with("native") {
            native.clear(category)?;
        } else {
            direct.empty_entries(category)?;
        }
        let elapsed_ms = start.elapsed().as_millis();
        let after = counts()?;
        let valid = match category {
            QuickAccess::RecentFiles => after.0 == 0 && (after.1, after.2) == (before.1, before.2),
            QuickAccess::FrequentFolders if phase.starts_with("native") => {
                after.0 == before.0 && after.1 == before.2 && after.2 == before.2
            }
            QuickAccess::FrequentFolders => after.0 == before.0 && after.1 == 0,
            QuickAccess::All => unreachable!(),
        };
        report.push_str(&format!("{phase}\t{elapsed_ms}\t{before:?}\t{after:?}\n"));
        fs::write(root.join("clear-stress-timings.tsv"), &report)?;
        checks.require(&format!("{phase}.result"), valid, after)?;
    }
    Ok(())
}
