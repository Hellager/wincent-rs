//! VM-only probe for the public Explorer Jump List clear API.

use std::env;
use std::path::Path;

use windows::Win32::System::Com::{
    CLSCTX_INPROC_SERVER, COINIT_APARTMENTTHREADED, CoCreateInstance, CoInitializeEx,
    CoUninitialize,
};
use windows::Win32::UI::Shell::{ApplicationDestinations, IApplicationDestinations};
use windows::core::w;

use wincent::destlist::DestListManager;
use wincent::prelude::*;

fn main() -> Result<(), Box<dyn std::error::Error>> {
    let root = env::var("WINCENT_CLEAR_PROBE_ROOT")?;
    let ack = env::var("WINCENT_CLEAR_PROBE_ACK")?;
    let guest = env::var("WINCENT_CLEAR_PROBE_GUEST")?;
    if ack != "frequent-clear-20261210"
        || guest != env::var("COMPUTERNAME")?
        || !root.starts_with(r"C:\WincentTrack\frequent-clear-20261210")
        || !Path::new(&root).join("backup-ready.txt").is_file()
    {
        return Err("VM backup and guest acknowledgement required".into());
    }
    match env::args().nth(1).as_deref() {
        Some("seed") => {
            let pinned = Path::new(&root).join("user-pinned");
            let dynamic = Path::new(&root).join("dynamic");
            let recent = Path::new(&root).join("recent").join("recent.txt");
            std::fs::create_dir_all(&pinned)?;
            std::fs::create_dir_all(&dynamic)?;
            std::fs::create_dir_all(recent.parent().ok_or("missing parent")?)?;
            std::fs::write(&recent, "recent fixture")?;
            QuickAccessManager::new().add_item(&pinned)?;
            DestListManager::new().add_frequent_folder(&dynamic)?;
            QuickAccessManager::new().add_item(&recent)?;
        }
        Some("clear") => {
            // SAFETY: Initializes the current thread as STA; the successful call
            // is balanced below after all apartment-owned COM objects are dropped.
            unsafe {
                CoInitializeEx(None, COINIT_APARTMENTTHREADED).ok()?;
            }
            let result = (|| {
                // SAFETY: The registered Windows COM class and interface are
                // created in this STA; the AppID string is statically terminated.
                let destinations: IApplicationDestinations = unsafe {
                    CoCreateInstance(&ApplicationDestinations, None, CLSCTX_INPROC_SERVER)?
                };
                // SAFETY: The interface is live in the calling STA.
                unsafe {
                    destinations.SetAppID(w!("Microsoft.Windows.Explorer"))?;
                    destinations.RemoveAllDestinations()?;
                }
                Ok::<(), windows::core::Error>(())
            })();
            // SAFETY: CoInitializeEx succeeded on this same thread above.
            unsafe { CoUninitialize() };
            result?;
            QuickAccessManager::new().refresh()?;
        }
        Some("inspect") => {
            let direct = DestListManager::new();
            for (name, kind) in [
                ("recent", QuickAccess::RecentFiles),
                ("frequent", QuickAccess::FrequentFolders),
            ] {
                let entries = direct.entries(kind)?;
                println!("{name} raw_count={}", entries.len());
                for entry in entries {
                    println!(
                        "{name} id={} pinned={} count={} score={} path={}",
                        entry.entry_id(),
                        entry.is_pinned(),
                        entry.count(),
                        entry.score(),
                        entry.path()
                    );
                }
                let ui = direct.ui_entries(kind)?;
                println!("{name} rule_count={}", ui.len());
                for entry in ui {
                    println!("{name} rule_path={}", entry.path());
                }
            }
        }
        _ => return Err("expected seed, clear, or inspect".into()),
    }
    Ok(())
}
