# Unified VM harness

`tests/vm/run_vm_suite.ps1` is the single host entry point for all Windows VM
suites. The shared implementation lives in [VmHarness.psm1](VmHarness.psm1);
suite-specific guest scripts remain next to their Rust diagnostics.

The host only builds, transfers files, controls VMware, polls markers and
collects evidence. Every Quick Access operation runs in the guest, and every
suite is wrapped in a whole-VM snapshot that is reverted before the host exits.

Ordinary unit tests stay in `src/` and use in-memory fixtures, a mock backend,
or dedicated temporary directories. VM suite sources live in `tests/`. System
DestList metadata integrity checks run during VM snapshots; the link cleanup
benchmark lives in `tests/clear/link_strategies.rs`. Some VM tests inspect private
DestList details and are included in the library test
binary under `#[cfg(test)]`, not built as standalone Cargo integration targets.
Never run `cargo test -- --ignored` on a developer workstation. Use this runner.

## Requirements

- VMware Workstation 17 with `vmrun.exe` and a dedicated Windows 10/11 guest.
- Host PowerShell 7, Rust/Cargo, and an interactive guest login with Explorer.
- Repository-root `.env` copied from `.env.example` with VMX, vmrun and guest
  credentials. `WINCENT_VM_PROFILE` is optional; otherwise the profile defaults
  to `win10-22h2` or `win11-24h2` from `WINCENT_VM_PLATFORM`.
- Guest scripts use Windows PowerShell 5.1.

## Profiles

| Profile | Platform | Build | Expected DestList |
| --- | --- | ---: | --- |
| `win10-1809` | win10 | 17763 | v4 |
| `win10-22h2` | win10 | 19045 | v4 |
| `win11-22h2` | win11 | 22621 | v6 |
| `win11-24h2` | win11 | 26100 | v6 |
| `win11-25h2` | win11 | 26200 | v6 |

Profiles are defined in `profiles/*.json`. The guest-reported platform and
build are validated after the run; a mismatched profile fails the run instead
of silently continuing. `win11-24h2` marks direct writes as supported after the
v6 direct-edit milestone; `win11-22h2` remains pending because its v6 samples
have not been re-validated. `win11-25h2` is supported for direct v6 writes after
the 42-check suite passed on build 26200.9168; snapshot-based suites still need
a snapshot-capable VM.

## Suites

| Suite | Purpose | Typical use |
| --- | --- | --- |
| `smoke` | Construction, visibility read/write, read-only item queries, DestList reads, input errors | Fast sanity check |
| `api` | Add/remove/item removal, repeated removal errors, scoped clear | Manager API acceptance |
| `full` | Full QuickAccessManager suite, 25 Recent fixtures, locks, clear, Shell oracle | Release acceptance |
| `parity` | Win10 v4 native vs direct writes, Shell visibility, existing parent usage | DestList write and parser regressions |
| `bench` | `add_item` and `get_item` latency benchmarks | Separate benchmark runs |
| `experiment` | Refresh synchronization experiment | Separate experiment runs |

The Windows 11 v6 direct-write experiment lives outside the unified runner
because the milestone VM rejects `vmrun` snapshots. Run it with:

```powershell
pwsh -File tests/v6_destlist/run_v6_destlist_vm.ps1 `
    -EvidenceDir temp/win11-24h2-tests/evidence/v6-destlist-<date>-v1
```

It backs up and restores the complete Recent tree in the guest and validates
direct add, pin, update, reorder, remove, clear, and Recent/Frequent
re-initialization against an independent Shell oracle. Stage screenshots are
host-acknowledged before the guest advances; the evidence includes raw CFB
snapshots, parsed stream/entry summaries, Recent-tree manifests, and profile
validation.

Common commands from the repository root:

```powershell
pwsh -File tests/vm/run_vm_suite.ps1 -Suite smoke -Profile win10-22h2
pwsh -File tests/vm/run_vm_suite.ps1 -Suite api -Profile win10-22h2
pwsh -File tests/vm/run_vm_suite.ps1 -Suite full -Profile win10-22h2
pwsh -File tests/vm/run_vm_suite.ps1 -Suite parity -Profile win10-22h2 -IncludeDestListUnitTests

# Both benchmarks in one run, with per-benchmark evidence subdirectories.
pwsh -File tests/vm/run_vm_suite.ps1 -Suite bench -Benchmark all -Profile win10-22h2

# One benchmark with explicit sample counts.
pwsh -File tests/vm/run_vm_suite.ps1 -Suite bench -Benchmark add -Profile win10-22h2 `
    -Series 'recent,frequent' -AddIterations 20 -AddWarmup 2

pwsh -File tests/vm/run_vm_suite.ps1 -Suite experiment -Profile win10-22h2 `
    -PhaseSleepMs 3000
```

### Native vs direct writes (`parity`)

Run the `parity` command above after changing `add.rs`, `update.rs`, `remove.rs`
or `parser.rs` under `src/destlist/`. Use a snapshot-capable Win10 v4 profile with
direct writes and native Recent tracking. Unit tests run once; add
`-IncludeDestListUnitTests` to include DestList unit tests. The following cases
then run serially, each restoring Recent from the same guest backup:

| Case | Coverage | Reports in the evidence directory |
| --- | --- | --- |
| `manager_comparison_vm` | Direct self-checks, 15 operations per manager, headers, entries, streams, ordering and visibility | `comparison-operations.tsv`, `comparison-summary.tsv`, `comparison-metrics.tsv` |
| `visibility_verify_vm` | Recent remove/re-add and parent display order, checked against Shell after restarting Explorer | `recent-remove-readd.tsv`, `frequent-display-order.tsv`, five `ui-*.png` screenshots |
| `existing_usage_display_vm` | Counts, scores and display after revisiting existing parents beyond the coalescing window | `existing-usage-display.txt` |

Native removal leaves a hidden record; direct removal deletes the entry and
numeric stream. The suite checks the expected differences on re-add. Differences
in timestamps and file bytes in `comparison-summary.tsv` are observations.
See `host-result.json` for rollback and the final verdict, `result.json` for
`cases`, and `checks.tsv` for individual checks prefixed with the case name.
`evidence.zip` contains the original case checks under `parity/` and the CFBs
under `comparison/snapshots/`. A failed or incomplete case stops the run.
The host requires all three cases, five screenshots and six reports.

`edit_boundaries_vm` and the other specialty modes remain separate on `full`:

```powershell
pwsh -File tests/vm/run_vm_suite.ps1 -Suite full -Profile win10-22h2 `
    -AddEntries -IncludeDestListUnitTests
pwsh -File tests/vm/run_vm_suite.ps1 -Suite full -Profile win10-22h2 `
    -EditBoundaries -IncludeDestListUnitTests
pwsh -File tests/vm/run_vm_suite.ps1 -Suite full -Profile win10-22h2 `
    -P0Boundaries -IncludeDestListUnitTests -TimeoutSeconds 1800
pwsh -File tests/vm/run_vm_suite.ps1 -Suite full -Profile win10-22h2 `
    -UsageBoundaries -IncludeDestListUnitTests -TimeoutSeconds 2400
pwsh -File tests/vm/run_vm_suite.ps1 -Suite full -Profile win10-22h2 `
    -RemoveItemsStress -IncludeDestListUnitTests -TimeoutSeconds 7200
pwsh -File tests/vm/run_vm_suite.ps1 -Suite full -Profile win10-22h2 `
    -EmptyItemsStress -IncludeDestListUnitTests -TimeoutSeconds 7200
pwsh -File tests/vm/run_vm_suite.ps1 -Suite full -Profile win10-22h2 `
    -ClearStress -TimeoutSeconds 7200
```

`-UsageBoundaries` runs native differential experiments on Windows 10 22H2
build 19045. Fixtures give pinned entries conflicting pin, score and raw orders.
Cases cover new and existing parents, more than four ordinary candidates,
29/30/31 seconds, older timestamps, score thresholds, Recent 19/20/21 entries,
hidden candidates, pin lifecycle, duplicate links and damaged containers.
Only fixture timestamps change. The VM clock is preserved. Native time and
score probes use fresh processes to discard caches between fixtures.
The archive's `usage/` directory contains CFB snapshots, raw fields, independent
Shell results and measured call intervals. Recovery and native lifecycle cases
also record exploratory observations without promising automatic repair.

Use `-UsageCases 'score,corruption'` to rerun specific groups. Available names
are `ordering`, `timing`, `score`, `recent`, `lifecycle` and `corruption`.
The default runs all six. The selection is recorded in `config.json` and
`usage.selection`. Passing selected groups does not certify the full matrix.

## Parameters

| Parameter | Meaning |
| --- | --- |
| `-Suite` | `smoke`, `api`, `full`, `parity`, `bench`, or `experiment` |
| `-Profile` | Profile name under `tests/vm/profiles` |
| `-Platform` | Optional `win10`/`win11` override |
| `-EvidenceDir` | New evidence directory; defaults under `WINCENT_EVIDENCE_ROOT` |
| `-EnvFile` | Alternate `.env` path |
| `-Benchmark` | `all`, `add`, or `get` for `bench` |
| `-AddIterations` / `-AddWarmup` | add_item benchmark sample counts |
| `-GetIterations` / `-GetWarmup` | get_item benchmark sample counts |
| `-PhaseSleepMs` | Refresh experiment dwell time |
| `-TimeoutSeconds` | Suite completion timeout |
| `-IncludeDestListUnitTests` | Include DestList unit tests on `full` or `parity` |
| `-AddEntries`, `-RemoveItemsStress`, `-EmptyItemsStress` | DestList specialty modes on `full` |
| `-EditBoundaries` | DestListEditSession preview/discard/commit, occupied backing file share modes, stale/concurrent sessions, and temp-file cleanup boundary experiment on `full` |
| `-P0Boundaries` | Win10 v4 regression checks for equal shortcut names, path preflight, two-file progress, clear errors, overlapping removal and re-add, and missing/empty/corrupt backing files. Exclusive with other specialty modes on `full`. |
| `-UsageBoundaries` | Windows 10 22H2 native differential ordering, timing, score, result-window and recovery experiments on `full`. Default host timeout is 2400 seconds. Exclusive with other specialty modes. |
| `-UsageCases` | Comma-separated group selection for `-UsageBoundaries`. Defaults to all groups. |
| `-ClearStress` | Large native/direct scoped clear comparison on `full`; exclusive with other specialty modes |

VM credentials can also be supplied with `-Vmx`, `-Vmrun`, `-VmPassword`,
`-GuestUser` and `-GuestPassword`.

## Evidence

Every run creates a new directory containing:

- `run.json`: suite, profile and requested capabilities.
- `profile-validation.json`: guest platform/build checked against the profile.
- `matrix.json`: one-row profile summary for the run.
- `host-result.json`: snapshot creation, rollback and final pass/fail.
- `result.json`, `final-state.json`, `environment.json`: guest results.
- `evidence.zip` or `extracted/`: raw guest evidence.
- `source.diff`, `source-status.txt`, `source-commit.txt`, `toolchain.txt`.
- `library-source/`, `harness-source/`, `suite-source/`: exact sources used.
- screenshots captured at suite-specific phases.

A failed run keeps its snapshot as a recovery aid. A successful run deletes its
own snapshot after rollback.

## Compatibility wrappers

The historical suite entry points still work and delegate to this runner:

- `tests/quick_access_manager/run_quick_access_manager_vm.ps1`
- `tests/add_item_latency/run_add_item_latency_vm.ps1`
- `tests/get_item_latency/run_get_item_latency_vm.ps1`
- `tests/refresh_sync/run_refresh_sync_vm.ps1`

New documentation and automation should use `tests/vm/run_vm_suite.ps1`.
