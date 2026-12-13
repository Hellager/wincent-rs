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
- synchronized stage screenshots, raw CFB/parser summaries, independent Shell
  queries, executable/source hashes, and exact Recent-tree restoration.

Run from the repository root:

```powershell
pwsh -File tests/v6_destlist/run_v6_destlist_vm.ps1 `
    -EvidenceDir temp/win11-24h2-tests/evidence/v6-destlist-<date>-v1
```

The milestone VM is encrypted and rejects `vmrun` snapshots. The guest harness
therefore backs up and restores the complete Recent tree and reports
`restored=true`/`restore_failure=null` in `final-state.json`. All test targets
live under the per-run `C:\WincentTrack\v6-<run-id>` directory and are removed
before exit. The host checks the guest against the exact Windows profile and
waits for the guest's `finished.txt` marker even after a test failure, so it
does not mistake a failure marker for completed restoration.

Never run the ignored `v6_destlist_direct_write_vm` test directly on a
developer workstation.
