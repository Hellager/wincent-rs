# wincent-rs

[![](https://img.shields.io/crates/v/wincent.svg)](https://crates.io/crates/wincent)
[![][img_doc]][doc]
![Crates.io Total Downloads](https://img.shields.io/crates/d/wincent)
![GitHub Actions Workflow Status](https://img.shields.io/github/actions/workflow/status/Hellager/wincent-rs/publish.yml)
![Crates.io License](https://img.shields.io/crates/l/wincent)

Read this in other languages: [English](README.md) | [中文](README.cn.md)

## Overview

Wincent is a Rust library for managing Windows Quick Access functionality. Queries parse Explorer's DestList files directly and apply rules recovered from observed Explorer behavior. Mutations use `SHAddToRecentDocs` or native Shell COM.

## Features

- Query recent files and frequent folders directly from DestList backing data
- Add and remove items with duplicate detection, including pinned and unpinned frequent folders
- Direct DestList v4/v6 add, remove, and clear with atomic CFB replacement
- Clear Recent Files, Frequent Folders, or both categories
- Query category-local positions and Frequent Folders pin state as `QuickAccessItem` values
- Remove a queried item directly with `QuickAccessItem::remove()`
- Caller-side timeout protection for native Shell mutations and refreshes
- Visibility control for Quick Access sections
- Recent files visibility control in Windows Recommended items
- DestList parsing and diagnostics

## Installation

Add the following to your `Cargo.toml`:

```toml
[dependencies]
wincent = "0.2.6"
```

## Quick Start

```rust,no_run
use wincent::prelude::*;

fn main() -> WincentResult<()> {
    let manager = QuickAccessManager::new();

    // --- Add ---
    // Add a file to Recent Files. Ok means the Shell mutation returned successfully;
    // Explorer may persist and display the change later.
    manager.add_item("C:\\Projects\\report.docx")?;

    // Pin a folder to Frequent Folders.
    manager.add_item("C:\\Projects")?;

    // --- Query ---
    // Query each UI-visible category independently.
    let recent = manager.recent_files()?;
    println!("Recent files ({}):", recent.len());
    for item in &recent {
        println!("  {}: {}", item.index(), item.path().display());
    }

    for item in manager.frequent_folders()? {
        println!(
            "  {}: pinned={} {}",
            item.index(),
            item.is_pinned(),
            item.path().display()
        );
    }

    // Notify the Shell first, then refresh matching Quick Access/Home views.
    manager.refresh()?;

    // --- Remove ---
    // Remove a file. The same eventual-consistency rules apply as for add_item.
    manager.remove_item("C:\\Projects\\report.docx")?;

    Ok(())
}
```

## System Requirements and Limitations

- **OS**: Windows 10 or Windows 11.
- **Rust**: 1.85.0 or later.
- **Query semantics**: Query APIs return the Explorer UI-visible result calculated from persisted DestList data. The recovered rules cover ordering, metadata filtering, deduplication, hidden-item Folder Options, and result limits without invoking a live Shell query.
- **UI consistency**: An already-open Explorer view may temporarily differ from the persisted UI-visible result while its UI cache refreshes. Explorer may also rebuild state asynchronously across Windows versions.
- **Mutation success**: `Ok(())` from `add_item` or `remove_item` means the selected Shell mutation returned successfully. It does not guarantee that DestList persistence, a later query, and an already-open Explorer view are immediately synchronized.
- **Timeouts**: Timeout limits how long the caller waits, not how long the underlying Shell or COM call runs. A timed-out operation has an unknown final state and may still complete later. Mutations are not retried automatically; inspect state before issuing another mutation. If the active STA worker limit is reached, a new operation is rejected before it starts with `WincentError::WorkerSaturated`. During post-mutation verification, `WorkerSaturated` means the outcome could not be confirmed and should also be inspected.
- **Automatic removal routing**: `remove_item(path)` detects files and directories. Recent files use the native `remove` Shell verb, unpinned Frequent Folders use `removefromhome`, and pinned Frequent Folders use `unpinfromhome`.
- **Direct additions**: `DestListManager` resolves relative paths before staging. Drive and UNC share roots and files directly under them return `InvalidPath` before commit. A missing backing file reads as empty but direct edits return `DestListMissingBackingFile`. Existing empty CFBs can be initialized; damaged CFBs are not silently overwritten.
- **Direct write failures**: Only a single CFB replacement is atomic. `DestListPostCommit.progress` reports `NotCommitted`, `Committed` (verification or shortcut processing failed after the commit point), or `Complete` for each category. Check state before retrying: the file entry and both shortcuts can exist even if the parent record failed to commit. Clearing `All` stops at the first failure; both `PartialClear` flags can be `true` if only shortcut cleanup failed.
- **Clear behavior**: `clear(...)` refreshes Explorer after a successful clear. `QuickAccess::All` clears both categories. Recent Files and Recent `.lnk` shortcuts are cleared by `SHAddToRecentDocs(NULL)`, which may also remove unrelated Recent shortcuts. Frequent Folders use Explorer's `IApplicationDestinations::RemoveAllDestinations`, which clears unpinned destinations and retains user and system pins (but may reset their usage data). Unpinned folder paths are captured before that API call; afterwards, matching Recent shortcuts are removed. Unresolved shortcuts are retained by this matching cleanup. A post-API Frequent link failure returns `PostClearLinkCleanup`; a refresh failure returns `PostClearRefresh`. In both cases the Shell clear has already happened.
- **Direct DestList clear**: `destlist::DestListManager::empty_entries(...)` rebuilds the selected CFB with only its root entry and deletes Recent shortcuts whose targets match removed DestList entry paths, without reading numeric stream targets. Links for entries re-added in the same edit session, unrelated links and orphan shortcuts (including parent-directory links) remain. `empty_entries_with_broad_link_cleanup(...)` instead deletes every recognizable shortcut of the selected file/folder type in the entire Recent directory, including other applications' and user-created links. Its classification uses the Shell Link header's directory attribute and can be wrong when that attribute is missing or incorrect; unreadable or unrecognized links are skipped. Both variants clear Recent Files before Frequent Folders for `All`; a link deletion error after the CFB commit is reported as a post-commit error.
- **Start menu Recommended visibility**: `VisibilityTarget::StartRecommended` targets recently used files in the Windows 11 Start menu via the current user's `Explorer\Advanced\Start_TrackDocs` value. The value can also be read and written on Windows 10, but no visible Start menu Recommended effect has been observed there; the section is currently meaningful only on Windows 11. On some Windows 11 builds, hiding Start Recommended can also make Explorer Recent Files invisible; if `ShowRecent` alone does not restore Recent Files visibility, show Start Recommended first.
- **Visibility writes**: `set_visible(target, bool)` writes exactly one current-user registry value per call; success does not guarantee an immediate UI change. `is_visible(target)` reads configured values, not the rendered UI.

## Contributing

1. Fork the repository
2. Create your feature branch (`git checkout -b wincent/amazing-feature`)
3. Commit your changes (`git commit -m 'feat: Add some amazing feature'`)
4. Push to the branch (`git push origin wincent/amazing-feature`)
5. Open a Pull Request

### Development Setup

```bash
# Clone the repository
git clone https://github.com/Hellager/wincent-rs.git
cd wincent-rs

# Build and run isolated unit tests (no Explorer session required)
cargo build
cargo test

# Run real Windows/Explorer tests only through the guarded VM runner.
pwsh -File tests/vm/run_vm_suite.ps1 -Suite smoke

# Compare native and direct writes after changing DestList writers or parsing.
pwsh -File tests/vm/run_vm_suite.ps1 -Suite parity -Profile win10-22h2 -IncludeDestListUnitTests
```

See the [VM test guide](tests/vm/README.md) for cases, expected differences and evidence.

## Disclaimer

This library interacts with system-level Quick Access functionality. Always ensure you have appropriate permissions and create backups before making significant changes.

## Support

If you encounter any issues or have questions, please file an issue on our GitHub repository.

## Thanks

- [Castorix31](https://learn.microsoft.com/en-us/answers/questions/1087928/how-to-get-recent-docs-list-and-delete-some-of-the)
- [Yohan Ney](https://stackoverflow.com/questions/30051634/is-it-possible-programmatically-add-folders-to-the-windows-10-quick-access-panel)
- [libyal](https://github.com/libyal/dtformats/blob/main/documentation/Jump%20lists%20format.asciidoc)
- [Eric Zimmerman](https://github.com/EricZimmerman/JumpList)
- [kacos2000](https://github.com/kacos2000/Jumplist-Browser)
- [Grant Funtila](https://www.ninjaone.com/blog/clear-the-recommended-section-in-the-start-menu-in-windows-11/)

## License

Distributed under the MIT License. See `LICENSE` for more information.

## Author

Developed with 🦀 by [@Hellager](https://github.com/Hellager)

[img_doc]: https://img.shields.io/badge/doc-latest-orange
[doc]: https://docs.rs/wincent/latest/wincent/
