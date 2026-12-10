//! VM-only large DestList clear comparison. Never run on a workstation.

use std::env;
use std::fs;
use std::path::{Path, PathBuf};
use std::time::Duration;
use std::time::Instant;

use crate::destlist::DestListManager;
use crate::{QuickAccess, QuickAccessManager, WincentResult};

const RECENT_COUNT: usize = 205;
const PIN_COUNT: usize = 23;
const UNPINNED_COUNT: usize = 105;

fn root() -> WincentResult<PathBuf> {
    let value = env::var("WINCENT_CLEAR_STRESS_ROOT")
        .map_err(|error| crate::WincentError::InvalidArgument(error.to_string()))?;
    let root = PathBuf::from(value);
    let allowed_roots = [
        Path::new(r"C:\WincentTrack\clear-stress-20261210-v1"),
        Path::new(r"C:\WincentTrack\clear-stress-20261210-v2"),
    ];
    if !allowed_roots.contains(&root.as_path())
        || env::var("WINCENT_CLEAR_STRESS_ACK").as_deref() != Ok("clear-stress-20261210")
        || env::var("WINCENT_CLEAR_STRESS_GUEST").ok() != env::var("COMPUTERNAME").ok()
        || !root.join("backup-ready.txt").exists()
    {
        return Err(crate::WincentError::InvalidArgument(
            "VM backup and guest acknowledgement required".to_string(),
        ));
    }
    Ok(root)
}

fn counts() -> WincentResult<(usize, usize, usize, usize)> {
    let manager = DestListManager::new();
    let recent = manager.entries(QuickAccess::RecentFiles)?;
    let frequent = manager.entries(QuickAccess::FrequentFolders)?;
    let pinned = frequent.iter().filter(|entry| entry.is_pinned()).count();
    let recent_ui = manager.ui_entries(QuickAccess::RecentFiles)?.len();
    Ok((recent.len(), frequent.len(), pinned, recent_ui))
}

fn seed(root: &Path) -> WincentResult<()> {
    let targets = root.join("targets");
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
    let (files, folders, pins, ui_files) = counts()?;
    assert!(files > 200 && pins > 20 && folders - pins > 100);
    println!("seed raw_recent={files} raw_frequent={folders} pins={pins} ui_recent={ui_files}");
    Ok(())
}

#[test]
#[ignore = "destructive large Quick Access fixture; guest VM harness only"]
fn clear_stress_vm() -> WincentResult<()> {
    let root = root()?;
    match env::var("WINCENT_CLEAR_STRESS_PHASE").as_deref() {
        Ok("seed") => seed(&root),
        Ok(phase @ ("native_recent" | "native_frequent" | "direct_recent" | "direct_frequent")) => {
            let category = if phase.ends_with("recent") {
                QuickAccess::RecentFiles
            } else {
                QuickAccess::FrequentFolders
            };
            let before = counts()?;
            assert!(before.0 > 200 && before.2 > 20 && before.1 - before.2 > 100);
            let start = Instant::now();
            if phase.starts_with("native") {
                QuickAccessManager::builder()
                    .try_timeout(Duration::from_secs(180))?
                    .build()
                    .clear(category)?;
            } else {
                DestListManager::new().empty_entries(category)?;
            }
            let elapsed_ms = start.elapsed().as_millis();
            let after = counts()?;
            match category {
                QuickAccess::RecentFiles => {
                    assert_eq!(after.0, 0);
                    assert_eq!((after.1, after.2), (before.1, before.2));
                }
                QuickAccess::FrequentFolders if phase.starts_with("native") => {
                    assert_eq!(after.0, before.0);
                    assert_eq!(after.1, before.2);
                    assert_eq!(after.2, before.2);
                }
                QuickAccess::FrequentFolders => {
                    assert_eq!(after.0, before.0);
                    assert_eq!(after.1, 0);
                }
                QuickAccess::All => unreachable!(),
            }
            println!(
                "RESULT phase={phase} elapsed_ms={elapsed_ms} before={before:?} after={after:?}"
            );
            Ok(())
        }
        _ => Err(crate::WincentError::InvalidArgument(
            "invalid stress phase".to_string(),
        )),
    }
}
