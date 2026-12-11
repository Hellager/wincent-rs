// Included inside recent_links::tests to exercise the private cleanup functions.
#[test]
#[ignore = "VM-only benchmark invoked after guarded fixture creation"]
fn compare_clear_strategies_vm() -> WincentResult<()> {
    use std::collections::HashSet;
    use std::time::Instant;

    let root = PathBuf::from(
        std::env::var("WINCENT_QAM_ROOT")
            .map_err(|error| WincentError::InvalidArgument(error.to_string()))?,
    );
    let run_id = std::env::var("WINCENT_QAM_RUN_ID")
        .map_err(|error| WincentError::InvalidArgument(error.to_string()))?;
    if root != Path::new(r"C:\WincentTrack").join(format!("qam-{run_id}"))
        || std::env::var("WINCENT_QAM_VM_ACK").ok().as_deref() != Some(&run_id)
        || std::env::var("WINCENT_QAM_GUEST").ok() != std::env::var("COMPUTERNAME").ok()
        || !root.join("backup-ready.txt").exists()
    {
        return Err(WincentError::InvalidArgument(
            "VM benchmark guard failed".to_string(),
        ));
    }
    let recent = PathBuf::from(get_windows_recent_folder()?);
    let source = recent_lnk_paths(&recent)?;
    let file_targets = fs::read_to_string(root.join("stress-files.txt"))?
        .lines()
        .map(str::to_string)
        .collect::<Vec<_>>();
    let folder_targets = fs::read_to_string(root.join("stress-folders.txt"))?
        .lines()
        .map(str::to_string)
        .collect::<Vec<_>>();
    if file_targets.len() <= 200 || folder_targets.len() <= 500 {
        return Err(WincentError::InvalidArgument(
            "stress fixture too small".to_string(),
        ));
    }
    let mut results = String::from("kind\tmethod\titeration\tlinks\tdeleted\telapsed_us\n");
    let mut extra_links = String::from("kind\titeration\tname\ttarget\n");
    for (kind, targets) in [
        (DestListKind::RecentFiles, file_targets),
        (DestListKind::FrequentFolders, folder_targets),
    ] {
        for iteration in 0..3 {
            let mut deleted_sets = Vec::new();
            for method in ["type", "target"] {
                let copy = root.join(format!("bench-{kind:?}-{iteration}-{method}"));
                fs::create_dir(&copy)?;
                for link in &source {
                    fs::copy(
                        link,
                        copy.join(link.file_name().ok_or_else(|| {
                            WincentError::InvalidArgument("invalid link name".to_string())
                        })?),
                    )?;
                }
                let start = Instant::now();
                let deleted = if method == "type" {
                    delete_recent_links_by_kind_in(&copy, kind)?
                } else {
                    delete_recent_links_for_targets_in(&copy, &targets, resolve_lnk_target)?
                };
                let elapsed = start.elapsed().as_micros();
                let names: HashSet<_> = deleted
                    .iter()
                    .filter_map(|p| p.file_name())
                    .map(|n| n.to_os_string())
                    .collect();
                results.push_str(&format!(
                    "{kind:?}\t{method}\t{iteration}\t{}\t{}\t{elapsed}\n",
                    source.len(),
                    deleted.len()
                ));
                deleted_sets.push(names);
            }
            if !deleted_sets[1].is_subset(&deleted_sets[0]) {
                return Err(WincentError::SystemError(format!(
                    "target matching removed a link outside the {kind:?} type set"
                )));
            }
            for name in deleted_sets[0].difference(&deleted_sets[1]) {
                let target = resolve_lnk_target(&recent.join(name))?.unwrap_or_default();
                extra_links.push_str(&format!(
                    "{kind:?}\t{iteration}\t{}\t{target}\n",
                    name.to_string_lossy()
                ));
            }
            results.push_str(&format!(
                "{kind:?}\textra_type_only\t{iteration}\t{}\t{}\t0\n",
                source.len(),
                deleted_sets[0].difference(&deleted_sets[1]).count()
            ));
        }
    }
    fs::write(root.join("timings.tsv"), results)?;
    fs::write(root.join("extra-links.tsv"), extra_links)?;
    Ok(())
}
