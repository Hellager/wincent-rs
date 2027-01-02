# Windows 11 DestList v6 direct-write experiment

This suite validates direct DestList v6 edits against an independent Shell
oracle in the Windows 11 24H2 VM configured by the repository `.env`.

It covers:

- direct Recent Files add and shortcut creation on an existing v6 file;
- direct Frequent Folders add (unpinned and pinned), promotion, pin reordering,
  and unpinning;
- pinned metadata parity with the native `pintohome` path;
- direct metadata updates, `reserved_78` hide/show, and reordering;
- direct unpinned and pinned removal;
- direct clear of both categories;
- Recent shortcut creation/removal and pinned-folder shortcut behavior;
- re-initialization of both categories from an uninitialized CFB, including the
  four-byte `DestListPropertyStore` stream required by v6;
- Windows 11 25H2 native-vs-direct raw parity for hidden folder-usage targets,
  low-score maintenance at action strides, new-parent action timing, and the
  2000-entry `AddItem` overflow cleanup, plus direct removal action/field
  preservation and low-byte `reserved_78` visibility;
- synchronized stage screenshots, raw CFB/parser summaries, independent Shell
  queries, executable/source hashes, and exact Recent-tree restoration.

Run from the repository root:

```powershell
pwsh -File tests/v6_destlist/run_v6_destlist_vm.ps1 `
    -EvidenceDir temp/win11-24h2-tests/evidence/v6-destlist-<date>-v1
```

For another Windows 11 build, select its exact VM profile and pass an alternate
environment file:

```powershell
pwsh -File tests/v6_destlist/run_v6_destlist_vm.ps1 `
    -ProfileName win11-25h2 -EnvFile temp/win11-25h2-tests/vm.env `
    -EvidenceDir temp/win11-25h2-tests/evidence/v6-destlist-<date>-v1
```

The milestone VM is encrypted and rejects `vmrun` snapshots. The guest harness
therefore backs up and restores the complete Recent tree and reports
`restored=true`/`restore_failure=null` in `final-state.json`. All test targets
live under the per-run `C:\WincentTrack\v6-<run-id>` directory and are removed
before exit. The host checks the guest against the exact Windows profile and
waits for the guest's `finished.txt` marker even after a test failure, so it
does not mistake a failure marker for completed restoration.

On 2026-12-13 the original 42-check matrix passed on Windows 11 25H2 build
26200.9168. That VM had a transient Recent backup race and a file-lock failure
during restoration on the first attempt; the retry-enabled backup/restore run
then passed with the Recent manifest identical before and after Explorer
restart. On 2027-01-02 the expanded 53-check matrix, including native-vs-direct
compatibility fixtures, passed with the same exact Recent-tree restoration. See
the run-specific evidence directory and report.

Never run the ignored `v6_destlist_direct_write_vm` test directly on a
developer workstation.
