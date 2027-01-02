## [Unreleased]

### Breaking

- Removed the public `standalone` module, its crate-root and prelude
  re-exports, and the `examples/standalone.rs` example. Use
  `QuickAccessManager` instead.
- Removed the `status` module and its `QuickAccessStatus` and
  `FrequentFolderSlot` types. Removed `QuickAccessManager::get_items`,
  `get_item_paths`, `get_item_status`, `contains_path`,
  `find_items_containing`, and `contains_keyword`. Query
  `recent_files()` / `frequent_folders()` and inspect `QuickAccessItem`
  values instead.
- Renamed `QuickAccessManager::empty_items` to `clear`.
- The `visible` module is now crate-private; use
  `QuickAccessManager::is_visible` and `set_visible`. Removed
  `VisibilityTarget::All`; use the precise `RecentFiles`,
  `FrequentFolders`, or `StartRecommended` targets instead.
- Removed the public `WindowsVersion` and `get_windows_version` exports.
- Removed `WincentError::UnknownQuickAccessType`; no public API produces a
  numeric Quick Access category.
- Renamed `WincentError::PartialEmpty` to `PartialClear` and
  `WincentError::PostEmptyRefresh` to `PostClearRefresh` to match
  `QuickAccessManager::clear`.
- `MultipleErrors` and `DestListPostCommit` are now `#[non_exhaustive]`.
- The `destlist::parser` module and its free parsing/query functions are no
  longer public. Use `DestListManager` for DestList access; `DestListEntry`
  remains the public read model.
- Renamed `DestList::is_empty_stream` to `DestList::is_uninitialized` so the
  check names the version-0 uninitialized state shared by stream-free CFBs and
  zero-length `DestList` streams.

### Added

- `WincentError::DestListPostCommit` exposes `DestListWriteProgress` with
  separate Recent and Frequent states. Direct edits of missing backing files
  return `DestListMissingBackingFile`; queries still treat them as empty.
- `QuickAccessItem` with `path()`, `index()`, `is_pinned()`, and
  `remove(self)`; `QuickAccessManager::recent_files()` and
  `frequent_folders()` return category-specific item snapshots.
- `DestListManager` provides direct DestList reads (`entries`, `ui_entries`)
  and basic create, remove, and clear operations for Recent Files and Frequent
  Folders.

### Changed
- Direct additions resolve relative paths and reject roots and files directly
  under roots before replacement. Shortcut serialization now precedes commit.
- Direct writers coordinate both categories through verification and shortcut
  changes. A file and its parent with the same stem get distinct shortcuts.
- Direct `All` clears report committed categories in `PartialClear` even if
  shortcut cleanup fails.
- Direct parent-folder usage now matches the observed Windows 10 v4 and
  Windows 11 25H2 `SHAddToRecentDocs` layout: visits coalesce within 30 seconds,
  an existing parent entry is moved to the front of the raw stream and ranks are
  rewritten with Explorer's `ExplorerSwapBuffer` layout (up to four unpinned
  entries by unsigned rank, then remaining entries by descending score). New
  parent entries participate in the same score selection and rank normalization,
  including lists with more than four ordinary candidates. Pinned ranks follow
  score order independently of their display pin order. Creating a parent
  advances the action counter by two. At the observed total-score threshold of
  150, parent usage scales existing scores, including pinned entries, before
  adding the usage point and recomputing the header total in raw entry order.
  Hidden targets (`reserved_78` low byte nonzero) are ignored before coalescing,
  and when the action counter is a multiple of 20, usage prunes visible unpinned
  low-score entries after the first 20 candidates as in 25H2
  `_DecayAndAddPoints`. Adding a new Recent file runs the same native
  `AddPoints` decay, score-counter recomputation, and low-score maintenance on
  the Recent list; a new parent's `AddPoints` call observes the action counter
  advanced by its preceding `AddItem`. `AddItem` also prunes visible unpinned
  tail entries above index 1000 when the table reaches Explorer's 2000-entry
  limit. First usage in an uninitialized list keeps rank -1, while an
  initialized empty list normalizes the first entry to rank 0. V4
  initialization restarts entry ids at 1, replacing an orphan numeric stream
  named `1` while retaining the other streams, as observed in the native
  writer.
- DestList v4/v6 compatibility was revalidated against Windows 11 25H2
  `windows.storage.dll`: headers declaring more than 2000 entries are rejected,
  `reserved_78` visibility uses its low byte, physical removal advances the
  action counter for both Recent and Frequent list kinds, and retained entries
  keep their original ranks, pin orders, and checksums.
- Documented that Shell-backed Recent Files removal is a logical block whose
  entry, numeric stream, and shortcut remain and whose re-add does not restore
  visibility, while `DestListManager::remove_entry` performs a physical removal
  whose re-add creates a new visible entry.
- Quick Access queries now read the DestList directly instead of going through
  the Shell mutation backend; a missing backing file is treated as an empty
  category.
- `QuickAccessItem::remove(self)` routes by the item's category and the current
  Frequent Folders pin state. The item position is a snapshot, not a stable
  identifier.
- `QuickAccessManager::clear` always refreshes matching Explorer views after a
  successful clear.
- `QuickAccessManager::add_item` and `remove_item` resolve relative paths
  against the current directory before validation and Shell dispatch.
- Clearing Frequent Folders now also requires Recent Files admission because it
  removes matching Recent shortcuts; a `RecentFiles` lock blocks the request.
- Shell COM initialization now uses one production RAII guard and the official
  `S_OK`/`S_FALSE`/`RPC_E_CHANGED_MODE`/`SHARD_PATHW` constants.
- Shell namespace identifiers are centralized, and Shell item enumeration is
  shared across Recent and Frequent Folder operations.
- Recent removal documents that `Ok(())` means the `remove` verb was invoked,
  not that the item is already absent from the UI or persisted data.
- Shell mutation entry points rely on the backend path-type preflight instead
  of repeating metadata validation.
- Explorer refresh matching checks both location URL and resolved path against
  known non-recent namespaces, and reports failed window refreshes in errors.
- `WincentError::WorkerSaturated` also covers post-mutation verification
  capacity failures; that case leaves the mutation outcome indeterminate.
- Path matching now normalizes separators, duplicate separators, and `.`
  components lexically, uses an ASCII case-insensitive fast path, and compares
  other case variants with Windows ordinal rules even for missing or UNC paths.
  Explorer-style UI deduplication retains full Unicode lowercase behavior.
- Direct DestList add, update, remove, and membership APIs now share the
  canonicalizing comparison cache; empty and non-Unicode paths return
  `WincentError::InvalidPath` consistently.
- Path comparison caches are reused across lock cleanup, manager membership
  preflight, DestList loops, and Shell item scans. UNC paths skip
  canonicalization to avoid blocking on unavailable network shares.
- `WincentError::WindowsApi` now preserves the failing HRESULT and its Windows
  message, displays the HRESULT in hexadecimal, and is used through the new
  `OperationContext` wrapper for Shell/COM failures instead of losing the code
  in a formatted `SystemError`.
- `InvalidPathError` now implements `std::error::Error`; `reason()` is the
  reason accessor and the reason-only constructor is `without_path()`.
- `QuickAccess` and `QuickAccessLockTarget` now implement `Display` and expose
  `as_str()`, so error messages use user-facing category names instead of
  `Debug` names.
- `PartialClear` now reports an incomplete clear rather than claiming partial
  success when both categories failed, and exposes `clear_made_progress()`.
- Direct `DestListManager::empty_entries` now rebuilds a root-only CFB and
  deletes only Recent links matching removed DestList entry paths (not numeric
  stream targets); orphan, parent, and re-added entry links remain. The broad
  variant `empty_entries_with_broad_link_cleanup` deletes all recognizable
  links of the selected type across Recent, including unrelated and
  user-created links, based on the possibly inaccurate Shell Link header
  directory attribute.
- Uninitialized zero-length DestList streams with orphan streams can be edited
  and cleared. Type-based cleanup skips individual unreadable links.
- Cached target-path matches for precise Recent link cleanup, with filesystem
  canonicalization deferred until a raw path comparison misses.

### Fixed
- Frequent Folders v4 queries retain unpinned system folders whose persisted
  `rank` is `-1`, ordering unranked entries after ranked entries instead of
  filtering them out.
- Frequent Folders direct additions and position updates no longer rewrite
  pinned or unrelated entries' ranks.
- Shell Link path resolution prefers a valid embedded local/network target for
  ordinary DestList entries, and `DestListManager::entries` treats a missing
  backing file as an empty list.
- Invalid file-name and NUL-containing paths are reported as
  `WincentError::InvalidPath` instead of `WincentError::Io`.
- Path conversion rejects non-Unicode OS paths with `WincentError::InvalidPath`
  instead of silently replacing invalid sequences.
- Frequent Folders clearing treats a backing file that disappears between the
  existence check and parsing as already cleared.
- Frequent Folder removal verification reports STA worker saturation instead of
  the misleading "still contains" error.
- Shell item path read failures are no longer collapsed into
  `NotInQuickAccess` without an underlying error.
- A successful Quick Access clear followed by a failed Explorer refresh now
  returns `WincentError::PostClearRefresh`, so callers can tell that the
  destructive cleanup already completed.

## [0.3.4-alpha.4] - 2026-11-24

### Changed
- Upgraded the crate to Rust 2024 edition while retaining the Rust 1.85 minimum.
- Centralized mutation-permit acquisition in the backend and removed duplicated
  Quick Access helpers.
- Reorganized Windows integration into focused Shell, path, platform, and Shell
  Link modules without changing the public API.
- Refocused the CLI example on `QuickAccessManager` and removed the obsolete
  standalone CFB corruption example.
- Hardened VM test isolation: filesystem, registry, and interactive Shell
  mutations now run in guarded VM suites, with identity and controlled-root
  checks plus updated benchmark guidance.

### Fixed
- Resolved relative Shell Link targets against the link's containing directory
  and recovered link data when optional fields are malformed.
- Distinguished Shell STA worker saturation from operation timeouts, avoided
  redundant Frequent Folder removal checks, and released workers during
  verification.
- Narrowed Explorer refresh location matching, skipped unreadable Recent links
  during cleanup, and clarified UTF-8 conversion errors.
- Preserved both underlying errors when clearing Recent Files and Frequent
  Folders fails, and rejected `QuickAccess::All` when acquiring a single
  mutation permit.
- Removed a misleading timeout from synchronous filesystem cleanup.

### Documentation
- Updated VM acceptance and benchmark guides to reflect guarded execution and
  current validation limits.

## [0.3.3-alpha.2] - 2026-11-11

### Changed
- **Breaking:** `QuickAccessManager::unlock` and standalone lock-guard `unlock`
  methods now only release their locks. Explicit `unlock_and_cleanup` methods
  perform destructive Recent shortcut cleanup.
- **Breaking:** `UnlockReport` now exposes `PathBuf` cleanup results through
  accessors and preserves per-shortcut deletion failures. Cleanup is
  best-effort, and an already-absent shortcut counts as successfully cleaned.
- Centralized manager path classification so add and remove operations share
  the same Quick Access category and mutation-gate routing.

### Fixed
- Treated missing Recent Files and Frequent Folders backing files as empty,
  uninitialized categories while preserving other I/O and parsing errors.
- Allowed add operations to initialize missing backing files while keeping
  absent remove and pin-status queries consistent with empty categories.

### Removed
- **Breaking:** Replaced the `unlock_recent_files` and
  `unlock_frequent_folders` free functions with methods on their typed guards.

## [0.3.1-alpha.2] - 2026-11-09

### Added
- Public `standalone` module for querying Recent Files and Frequent Folders,
  checking folder pin state, adding, pinning, removing, clearing, locking,
  unlocking, and refreshing without creating a `QuickAccessManager`.
  Functions and lock types are also re-exported from the crate root and prelude.
- Explicit, nonzero caller-supplied timeouts for standalone Shell/COM mutations
  and refreshes. Timeouts bound supported waits, do not cancel native work,
  and do not trigger automatic mutation retries.
- Owned `RecentFilesLock` and `FrequentFoldersLock` guards that share mutation
  gates with managers and other wincent processes. Explicit unlock removes and
  returns new Recent shortcut paths; dropping a guard releases it without cleanup.
- Comprehensive VM-only acceptance tests for manager and standalone APIs on
  target Windows 10 and Windows 11 builds, covering independent Shell query
  comparisons, status, native mutations, visibility, scoped clearing, lock
  lifetime, and cross-process mutation denial.
- Standalone unit tests for timeout forwarding, input and error contracts,
  pinned versus unpinned removal, and lock release after cleanup failure.
- VM runners with guest identity and binary hash checks, source and evidence
  archives, file/registry backup verification, and whole-VM snapshot rollback.
- A sequential `examples/standalone.rs` application demonstrating queries,
  additions, removals, locks, hiding, and restoration of visibility settings.

### Changed
- Standalone operations reuse the manager's backend filtering and native
  mutation paths without changing existing manager behavior. Pinning accepts
  existing unpinned folders and rejects already-pinned folders.
- Renamed the internal `quick_access_lock` module to `lock` and updated module
  references and cross-process test entry points.
- The VM acceptance runner executes standalone unit tests before integration
  checks and requires positive passing counts for both phases.

### Removed
- Public access to the `utils` module and `get_windows_recent_folder` helper.
  `WindowsVersion` and `get_windows_version` remain available through `prelude`.
- The crate-root `find_windows_recent_links_for_target` export; the helper is
  now a crate-private, test-only implementation detail.

### Documentation
- Linked both root READMEs to the standalone application example.
- Added English and Chinese VM acceptance guides describing coverage, recovery,
  evidence requirements, and build-specific validation limits.

## [0.3.0-alpha.1] - 2026-11-06

### Added
- Kind-aware DestList parsing for Recent Files and Frequent Folders, including
  stream-backed visibility candidates and bounded Shell-query results
- `QuickAccessManager::get_item_status()` for checking a path's Quick Access
  status, including Frequent Folder pin state, with `QuickAccessStatus` and
  `FrequentFolderSlot`

### Changed
- `QuickAccessManager::remove_item` accepts only a path and automatically
  selects Recent Files, unpinned Frequent Folders, or pinned Frequent Folders
  removal.
- Visible unpinned Frequent Folders now use the native `removefromhome` Shell
  verb; pinned folders use `unpinfromhome`, while Recent files continue to use
  `remove`. All three paths now match Explorer's native UI removal behavior.
- `QuickAccessManager::lock(qa_type)` and `unlock()` now own one lock per manager
  and its clones. Unlock returns paths of new Recent `.lnk` files and attempts
  to remove them; independent managers still rely on backing-file lock conflicts.
- Visibility queries and setters use `VisibilityTarget`, including
  `StartRecommended`. `VisibilityTarget::All` affects only Explorer Recent Files
  and Frequent Folders. Setters write current-user registry values without
  guaranteeing an immediate UI change.
- DestList v4 Frequent Folders now require `access_count >= 3` for unpinned
  visibility candidates, matching Windows 10 1809 and 22H2 observations
- Zero-length DestList streams are represented as an uninitialized empty state;
  non-empty streams shorter than the 32-byte header are rejected as malformed
- DestList parsing now supports only persisted versions 4 and 6; persisted
  versions below 4 return `DestListUnsupportedVersion`
- Add/remove mutations execute once without automatic retry. Their documentation
  now distinguishes successful Shell invocation, persisted DestList state, and
  the currently rendered Explorer UI. Mutation timeouts are explicitly
  documented as indeterminate outcomes.
- Recent File removal now uses only the native Shell COM `remove` verb, without
  a fallback implementation.

### Removed
- `QuickAccessManager::watch_quick_access`, the `monitor` module and its
  `QuickAccessMonitorOptions`, `QuickAccessMonitor`, and
  `QuickAccessChangeEvent` types, plus the example CLI `watch` command.
  Applications can poll `get_items` using their own scheduling and shutdown policy.
- Visibility `show`/`hide` and category-specific aliases, `VisibilityOptions`,
  `*_with_options` methods, and the visibility-only post-mutation error.
  Use `set_visible(VisibilityTarget, bool)` instead.
- The separate Start Recommended visibility methods; use
  `is_visible(VisibilityTarget::StartRecommended)` and
  `set_visible(VisibilityTarget::StartRecommended, visible)` instead.
- Category-specific manager lock methods and public `QuickAccessLock` and
  unlock report types; use the manager's `lock(qa_type)` and `unlock()` methods.
- Public `RetryPolicy` configuration, `QuickAccessManagerBuilder::retry_policy`,
  `QuickAccessManagerBuilder::try_build`, and the example CLI `retry` command
- PowerShell script generation, caching, execution, and public error types
- Legacy live Shell query helpers and the Explorer Desktop-navigation refresh
  experiment
- Production-unreachable generic Frequent Folder removal compatibility helpers

## [0.2.6] - 2026-07-09

### Added
- `QuickAccessManager::frequent_folder_pin_status()` for reading Frequent Folders pinned, unpinned, or absent state from DestList metadata
- `QuickAccessManager::find_items_containing()` for returning fuzzy Quick Access matches instead of only a boolean
- `QuickAccessManager::watch_quick_access()` with `QuickAccessMonitorOptions`, `QuickAccessMonitor`, and `QuickAccessChangeEvent`
- `QuickAccessChangeEvent::is_reorder()` for detecting order-only monitor events
- Example CLI commands for Frequent Folders pin status, fuzzy finding, and watching Quick Access changes

### Changed
- Frequent Folders removal is now state-first and verification-driven, so pinned and unpinned frequent entries are handled without relying on Windows version alone
- Fuzzy matching through `contains_item()` and `find_items_containing()` is now case-insensitive
- Quick Access monitor poll interval configuration now uses `try_poll_interval()` to return `InvalidArgument` for zero intervals instead of exposing a panic setter
- README and rustdoc now describe current monitor, fuzzy search, DestList, visibility, and Frequent Folders removal behavior more accurately

### Fixed
- Removed unpinned Frequent Folders entries through Shell verbs instead of requiring destructive DestList removal
- Preserved Frequent Folders remove correctness when `pintohome` behaves as a toggle on both Windows 10 and Windows 11
- Made reorder-only monitor events visible to callers instead of requiring them to infer from empty added/removed lists
- Avoided case-sensitive misses in fuzzy Quick Access matching

### Removed
- Removed public and example CLI access to destructive experimental DestList removal helpers; the rebuild-based helpers are now test-only internals
- Removed temporary manual Shell verb diagnostics and kept their Win10/Win11 observations in implementation rustdoc

## [0.2.5] - 2026-06-22

### Added
- Start Recommended visibility APIs for controlling whether recently used files appear in Windows Recommended items
- Example CLI commands for reading, setting, showing, and hiding the Recommended recent-files visibility setting

### Changed
- Release workflow no longer passes feature flags now that former optional features are built in
- GitHub Actions workflows now use Node 24-compatible action versions
- Example CLI DestList `remove-entries` matching now uses Windows-style lightweight path comparison

### Fixed
- Example CLI now rejects unknown `--limit` options instead of silently ignoring misspelled arguments
- Example CLI now reports a clear error when `dest remove-entries` finds no matching DestList entries

### Documentation
- Clarified that Start Recommended APIs control recently used files in Windows Recommended items
- Clarified that Quick Access locks block add/remove mutations for the locked category while held
- Fixed stale rustdoc examples and cross-references that pointed at private or removed APIs
- Corrected PowerShell execution safety notes to describe path escaping and argument passing accurately

## [0.2.4] - 2026-06-18

### Added
- `RestoreDefaultsOptions::deep_lnk_cleanup()` for opt-in deletion of unresolved or unknown-type `.lnk` files during restore cleanup
- `EmptyOptions::with_pinned_folders_timeout()` and `pinned_folders_timeout()` for explicit pinned-folder snapshot/unpin timeout control
- Example CLI support for `empty --pinned-timeout-ms N`

### Changed
- DestList visible-entry deduplication now uses Windows-style path keys, covering slash variants, trailing separators, and Unicode case folding
- Dynamic PowerShell script cache files are process-isolated with `{script}_{version}_{pid}_{hash}.ps1` names to avoid cross-process cleanup races
- `.lnk` target type resolution only timeout-protects network-target metadata probes when shell link attributes are unavailable
- PowerShell unpin scripts keep the Windows 11 `pintohome` toggle fallback while separating normalize, find, wait, and invoke helpers
- Test utilities now create process-unique temporary directories instead of relying on the cargo working directory

### Fixed
- Prevented frequent-folder pin timeout fallback from toggling a folder back off after a late native COM success
- Mapped PowerShell pin "already exists" sentinel output back to `AlreadyExists`
- Preserved existing frequent-folder pin errors for timeouts and already-existing folders without invoking unsafe fallback paths
- Avoided deleting current-process dynamic PowerShell scripts during cache cleanup while still allowing expired orphan scripts to age out
- Rejected zero pinned-folder cleanup timeouts at execution time
- Added an internal debug assertion and documentation for validating custom `RetryPolicy` values before execution

### Documentation
- Normalized repository documentation and comments to UTF-8-friendly wording
- Clarified experimental DestList remove stability expectations, including backing-file rebuilds and possible `.lnk` deletion
- Updated README files and the example CLI help to match the current built-in visibility/DestList APIs and cleanup timeout behavior

## [0.2.3] - 2026-05-27

### Added
- `RemoveOptions` for optional deep cleanup after Quick Access removals
- `QuickAccessManager::remove_item_with_options` and `remove_items_batch_with_options`
- Deep cleanup of matching Windows Recent `.lnk` shortcuts for Recent Files and Frequent Folders removals
- `QuickAccessLock` APIs for locking Recent Files, Frequent Folders, or both Explorer automatic destination backing files
- Unlock reporting for initial, current, new, deleted, and failed Recent `.lnk` cleanup paths
- Example CLI support for `--deep-clean` removal and `lock [recent|frequent|all] [--cleanup-new-links]`

### Changed
- Batch remove can now run optional deep cleanup and reports cleanup failures as per-item failures
- Shared Windows wide-string conversion helper across shortcut parsing and backing-file locking code

### Fixed
- Compared lock/unlock Recent `.lnk` snapshots with Windows path semantics instead of case-sensitive `PathBuf` equality
- Made unlock cleanup best-effort so successful and failed `.lnk` deletions are both visible in the report

## [0.2.2] - 2026-05-27

### Added
- Optional `visible` feature for reading and updating Explorer Quick Access section visibility
- Experimental `destlist` rebuild-based removal helpers for deleting matching Recent Files or Frequent Folders entries
- DestList parser support for Explorer DestList versions 1, 3, 4, and 6
- Explorer navigation refresh cycle for the Recent Files page
- Interactive CLI example replacing the previous collection of small sample programs

### Changed
- Aligned public types with Rust API Guidelines by hiding implementation fields behind accessors and marking public enums as non-exhaustive
- Made `QuickAccessManager` the primary facade for lower-level Quick Access operations and hidden implementation modules
- Updated manager APIs to accept path-like inputs and use typed options instead of boolean flags
- Moved shell timeout configuration out of `BatchOptions`; batch options now focus on batch behavior only
- Improved README and rustdoc coverage, including clearer examples, failure ordering, batch preflight behavior, and force-update semantics
- Refactored Explorer refresh logic and internal PowerShell error construction

### Fixed
- Hardened PowerShell script generation and cached script handling
- Avoided localized Explorer window title matching when refreshing windows
- Reduced partial-state risks in experimental DestList removal
- Preserved partial frequent-folder clear state in failure cases
- Hardened Recent Files handling tests and fallback behavior
- Returned `UnsupportedOperation` for unknown mutation targets such as `QuickAccess::All` removal
- Clarified COM STA timeout, cleanup, and `S_FALSE` guard behavior

### Removed
- Removed misspelled public visibility API aliases
- Removed unused internal Windows utility helpers

## [0.2.1] - 2026-05-22

### Added
- Read-only `destlist` feature for parsing `.automaticDestinations-ms` Jump List files
- Metadata access for DestList entries, including pin status, rank, access count, score, and FILETIME
- Manager helpers for reading recent-files and frequent-folders metadata from Jump List backing files

### Changed
- Updated README and examples to match the synchronous API
- Updated ignore rules for local analysis artifacts

## [0.2.0] - 2026-04-30

### Added
- Native Windows API query operations
- Batch operations API for `QuickAccessManager`
- Builder pattern for configuring `QuickAccessManager`
- Retry mechanism with exponential backoff for PowerShell operations
- Localized PowerShell error handling with state consistency protection
- Exact and fuzzy existence-check semantics

### Changed
- Migrated `QuickAccessManager` back to a synchronous API
- Migrated core Quick Access operations to native COM paths with PowerShell fallbacks
- Restructured the public API and unified function naming
- Consolidated COM integration into a unified module
- Optimized Explorer refresh behavior and expanded test coverage
- Updated documentation and examples for the redesigned API

### Fixed
- Hardened script execution against PowerShell injection and stale cached scripts
- Improved non-zero PowerShell exit retry handling
- Fixed path comparison correctness and pin idempotency
- Improved `refresh_explorer_native` robustness
- Optimized `empty_items` to avoid duplicate refreshes
- Added partial success reporting for clear operations
- Overhauled test infrastructure and corrected doc comments
- Fixed spelling errors

### Removed
- Removed the deprecated feasible module

## [0.1.2] - 2025-04-12

### Added
- Async support with tokio runtime
- Operation timeout protection
- Lazy initialization using OnceCell
- Force update option for file operations
- System default items control
- Comprehensive feasibility checking system

### Changed
- Complete API redesign with async/await
- Enhanced error handling with timeout errors
- Improved script execution caching
- Better performance with batch operations
- Updated documentation with best practices
- Restructured system requirement checks

### Fixed
- Script execution deadlock issues
- Explorer refresh reliability
- Registry operation race conditions
- PowerShell script timeout handling

### Removed
- Direct registry visibility controls
- Deprecated feasibility check methods

## [0.1.1] - 2025-01-20

### Added

- Intergration test
- Module document

### Changed

- Better module management


## [0.1.0] - 2025-01-19

### Added

- Detailed check feasible function
- Add file to recent file function
- Clear quick access items function

### Changed

- Make functions synchronous
- Better error handling
- Better test coverage
- Support chinese


### Fixed

- Fix get visibility value issue
- Fix access registry issue
- Fix query script issue

### Removed

- Replace old examples
