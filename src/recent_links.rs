//! Helpers for cleaning Windows Recent folder shortcuts.

mod shell_link;

use crate::WincentResult;
use crate::destlist::DestListKind;
use crate::error::WincentError;
use crate::path::normalize_path_lightweight;
use crate::windows::get_windows_recent_folder;
#[cfg(test)]
use shell_link::{
    COMMON_NETWORK_RELATIVE_LINK_AND_PATH_SUFFIX, HAS_LINK_INFO, HAS_LINK_TARGET_ID_LIST, HAS_NAME,
    HAS_RELATIVE_PATH, IS_UNICODE, LINK_CLSID, SHELL_LINK_HEADER_SIZE,
    VOLUME_ID_AND_LOCAL_BASE_PATH, parse_shell_link_summary,
};
pub(crate) use shell_link::{is_lnk_file, resolve_lnk_target};
use std::cell::OnceCell;
use std::collections::HashSet;
use std::fs;
use std::path::{Path, PathBuf};

/// Deletes Recent-folder `.lnk` files whose resolved target matches any target.
///
/// Shortcuts that cannot be resolved are skipped so one inaccessible or
/// malformed link does not block cleanup of the remaining Recent entries.
pub(crate) fn delete_recent_links_for_targets(targets: &[String]) -> WincentResult<Vec<PathBuf>> {
    let recent_folder = PathBuf::from(get_windows_recent_folder()?);
    delete_recent_links_for_targets_in(&recent_folder, targets, resolve_lnk_target)
}

/// Removes all recognizable shortcuts of one target type from Recent, including orphans.
pub(crate) fn delete_recent_links_by_kind(kind: DestListKind) -> WincentResult<Vec<PathBuf>> {
    let recent_folder = PathBuf::from(get_windows_recent_folder()?);
    delete_recent_links_by_kind_in(&recent_folder, kind)
}

fn delete_recent_links_by_kind_in(
    recent_folder: &Path,
    kind: DestListKind,
) -> WincentResult<Vec<PathBuf>> {
    let directory = match kind {
        DestListKind::RecentFiles => false,
        DestListKind::FrequentFolders => true,
        DestListKind::Unknown => {
            return Err(WincentError::InvalidArgument(
                "unknown link target kind".to_string(),
            ));
        }
    };
    delete_recent_links_by_kind_with(recent_folder, directory, shell_link::link_targets_directory)
}

fn delete_recent_links_by_kind_with<F>(
    recent_folder: &Path,
    directory: bool,
    mut classify: F,
) -> WincentResult<Vec<PathBuf>>
where
    F: FnMut(&Path) -> WincentResult<Option<bool>>,
{
    let mut deleted = Vec::new();
    for path in recent_lnk_paths(recent_folder)? {
        if matches!(classify(&path), Ok(Some(value)) if value == directory) {
            fs::remove_file(&path).map_err(WincentError::Io)?;
            deleted.push(path);
        }
    }
    Ok(deleted)
}

/// Finds shortcuts in the Windows Recent folder whose resolved target equals `target`.
///
/// The comparison uses Windows path semantics: it is case-insensitive and treats forward
/// slashes and backslashes as equivalent. Broken or unresolvable shortcuts are ignored.
/// Shortcut targets are not accessed, so offline drives and network paths cannot block lookup.
#[cfg(test)]
pub(crate) fn find_windows_recent_links_for_target(target: &str) -> WincentResult<Vec<PathBuf>> {
    let recent_folder = PathBuf::from(get_windows_recent_folder()?);
    let normalized_target = normalize_path_lightweight(target);
    let mut matches = Vec::new();

    for lnk_path in recent_lnk_paths(&recent_folder)? {
        let Some(resolved_target) = resolve_lnk_target(&lnk_path)? else {
            continue;
        };

        if normalize_path_lightweight(&resolved_target) == normalized_target {
            matches.push(lnk_path);
        }
    }

    Ok(matches)
}

fn delete_recent_links_for_targets_in<F>(
    recent_folder: &Path,
    targets: &[String],
    mut resolver: F,
) -> WincentResult<Vec<PathBuf>>
where
    F: FnMut(&Path) -> WincentResult<Option<String>>,
{
    let mut deleted = Vec::new();
    let matcher = TargetMatcher::new(targets);

    for entry in fs::read_dir(recent_folder).map_err(WincentError::Io)? {
        let entry = entry.map_err(WincentError::Io)?;
        let path = entry.path();
        let file_type = entry.file_type().map_err(WincentError::Io)?;
        if !file_type.is_file() || !is_lnk_file(&path) {
            continue;
        }

        let resolved_target = match resolver(&path) {
            Ok(Some(resolved_target)) => resolved_target,
            Ok(None) | Err(_) => continue,
        };

        if matcher.matches(&resolved_target) {
            fs::remove_file(&path).map_err(WincentError::Io)?;
            deleted.push(path);
        }
    }

    Ok(deleted)
}

struct TargetMatcher<'a> {
    targets: &'a [String],
    raw: HashSet<String>,
    canonical: OnceCell<HashSet<String>>,
}

impl<'a> TargetMatcher<'a> {
    fn new(targets: &'a [String]) -> Self {
        let raw = targets
            .iter()
            .map(|target| normalize_path_lightweight(target))
            .collect();
        Self {
            targets,
            raw,
            canonical: OnceCell::new(),
        }
    }

    fn matches(&self, target: &str) -> bool {
        self.matches_with(target, normalized_canonical_path)
    }

    fn matches_with(&self, target: &str, canonicalize: impl Fn(&str) -> String) -> bool {
        let normalized = normalize_path_lightweight(target);
        if self.raw.contains(&normalized) {
            return true;
        }
        if self.raw.is_empty() || normalized.starts_with("\\\\") {
            return false;
        }
        let canonical = self.canonical.get_or_init(|| {
            self.targets
                .iter()
                .filter(|path| !normalize_path_lightweight(path).starts_with("\\\\"))
                .map(|path| canonicalize(path))
                .collect()
        });
        !canonical.is_empty() && canonical.contains(&canonicalize(target))
    }
}

fn normalized_canonical_path(path: &str) -> String {
    let normalized = Path::new(path).canonicalize().map_or_else(
        |_| path.to_string(),
        |value| value.to_string_lossy().into_owned(),
    );
    normalize_path_lightweight(&normalized)
}

fn sorted_lnk_file_paths(entries: impl IntoIterator<Item = (PathBuf, bool)>) -> Vec<PathBuf> {
    let mut paths: Vec<_> = entries
        .into_iter()
        .filter_map(|(path, is_file)| (is_file && is_lnk_file(&path)).then_some(path))
        .collect();
    paths.sort();
    paths
}

pub(crate) fn recent_lnk_paths(recent_folder: &Path) -> WincentResult<Vec<PathBuf>> {
    let mut entries = Vec::new();

    for entry in fs::read_dir(recent_folder).map_err(WincentError::Io)? {
        let entry = entry.map_err(WincentError::Io)?;
        let path = entry.path();
        let file_type = entry.file_type().map_err(WincentError::Io)?;
        entries.push((path, file_type.is_file()));
    }

    Ok(sorted_lnk_file_paths(entries))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn lnk_extension_detection_is_case_insensitive() {
        assert!(is_lnk_file(Path::new("example.lnk")));
        assert!(is_lnk_file(Path::new("example.LNK")));
        assert!(!is_lnk_file(Path::new("example.txt")));
        assert!(!is_lnk_file(Path::new("example")));
    }

    #[test]
    fn resolved_target_matching_uses_windows_path_semantics() {
        let targets = vec!["C:\\One".to_string(), "c:/two/".to_string()];
        let matcher = TargetMatcher::new(&targets);

        assert!(matcher.matches("c:/one/"));
        assert!(matcher.matches("C:\\TWO"));
        assert!(!matcher.matches("C:\\Other"));
    }

    #[test]
    fn target_matcher_preserves_canonical_path_fallback() -> WincentResult<()> {
        let root = tempfile::tempdir()?;
        fs::create_dir(root.path().join("nested"))?;
        let targets = vec![
            root.path()
                .join("nested")
                .join("..")
                .to_string_lossy()
                .into_owned(),
        ];
        let matcher = TargetMatcher::new(&targets);
        assert!(matcher.matches(&root.path().to_string_lossy()));
        Ok(())
    }

    #[test]
    fn target_matcher_defers_canonicalization_until_raw_miss() {
        use std::cell::Cell;

        let targets = vec!["C:\\Work\\file.txt".to_string()];
        let matcher = TargetMatcher::new(&targets);
        let calls = Cell::new(0);
        let canonicalize = |path: &str| {
            calls.set(calls.get() + 1);
            normalize_path_lightweight(path)
        };
        assert!(matcher.matches_with("c:/work/file.txt", canonicalize));
        assert_eq!(calls.get(), 0);
        assert!(!matcher.matches_with("C:\\Other\\file.txt", canonicalize));
        assert_eq!(calls.get(), 2);
        assert!(!matcher.matches_with("C:\\Another\\file.txt", canonicalize));
        assert_eq!(calls.get(), 3);
    }

    #[test]
    fn target_matcher_never_canonicalizes_unc_targets() {
        let targets = vec![r"\\offline\share\file.txt".to_string()];
        let matcher = TargetMatcher::new(&targets);
        assert!(matcher.matches_with("//offline/share/file.txt", |_| {
            panic!("UNC path must not be canonicalized")
        }));
        assert!(!matcher.matches_with("C:\\Unrelated.txt", |_| {
            panic!("UNC path must not be canonicalized")
        }));
    }

    #[test]
    fn parse_shell_link_rejects_invalid_header() {
        assert_eq!(parse_shell_link_summary(b"not a link"), None);
    }

    #[test]
    fn parse_shell_link_reads_unicode_local_base_and_suffix() {
        let lnk = lnk_with_link_info(
            Some("C:\\Users\\Alice"),
            Some("Documents\\report.docx"),
            None,
            FILE_ATTRIBUTE_ARCHIVE_FOR_TEST,
        );

        let summary = parse_shell_link_summary(&lnk).unwrap();

        assert_eq!(
            summary.target_path.as_deref(),
            Some("C:\\Users\\Alice\\Documents\\report.docx")
        );
        assert_eq!(summary.file_attributes, FILE_ATTRIBUTE_ARCHIVE_FOR_TEST);
    }

    #[test]
    fn parse_shell_link_reads_unc_network_path() {
        let lnk = lnk_with_link_info(
            None,
            Some("Share\\report.docx"),
            Some("\\\\server\\team"),
            FILE_ATTRIBUTE_ARCHIVE_FOR_TEST,
        );

        let summary = parse_shell_link_summary(&lnk).unwrap();

        assert_eq!(
            summary.target_path.as_deref(),
            Some("\\\\server\\team\\Share\\report.docx")
        );
    }

    #[test]
    fn parse_shell_link_recovers_link_info_after_invalid_id_list() {
        let mut lnk = lnk_with_link_info(
            Some("C:\\Users\\Alice"),
            Some("Documents\\report.docx"),
            None,
            FILE_ATTRIBUTE_ARCHIVE_FOR_TEST,
        );
        write_u32(
            &mut lnk,
            0x14,
            HAS_LINK_TARGET_ID_LIST | HAS_LINK_INFO | IS_UNICODE,
        );

        let summary = parse_shell_link_summary(&lnk).expect("lnk should parse");

        assert_eq!(
            summary.target_path.as_deref(),
            Some("C:\\Users\\Alice\\Documents\\report.docx")
        );
    }

    #[test]
    fn parse_shell_link_recovers_relative_path_after_invalid_string_length() {
        let mut lnk = lnk_with_link_info(None, None, None, 0);
        write_u32(
            &mut lnk,
            0x14,
            HAS_LINK_INFO | HAS_NAME | HAS_RELATIVE_PATH | IS_UNICODE,
        );
        lnk.extend_from_slice(&u16::MAX.to_le_bytes());
        write_lnk_string(&mut lnk, "relative\\target");

        let summary = parse_shell_link_summary(&lnk).expect("lnk should parse");

        assert_eq!(summary.relative_path.as_deref(), Some("relative\\target"));
    }

    #[test]
    fn resolve_shell_link_relative_path_against_link_directory() -> WincentResult<()> {
        let recent_folder = tempfile::tempdir()?;
        let lnk_path = recent_folder.path().join("target.lnk");
        let mut lnk = vec![0u8; SHELL_LINK_HEADER_SIZE as usize];
        write_u32(&mut lnk, 0, SHELL_LINK_HEADER_SIZE);
        lnk[4..20].copy_from_slice(&LINK_CLSID);
        write_u32(&mut lnk, 0x14, HAS_RELATIVE_PATH | IS_UNICODE);
        write_lnk_string(&mut lnk, "target.txt");
        fs::write(&lnk_path, lnk)?;

        assert_eq!(
            resolve_lnk_target(&lnk_path)?,
            Some(
                recent_folder
                    .path()
                    .join("target.txt")
                    .to_string_lossy()
                    .into_owned()
            )
        );
        Ok(())
    }

    #[test]
    fn recent_lnk_path_filter_is_pure_and_sorted() {
        let a = PathBuf::from("a.lnk");
        let b = PathBuf::from("b.LNK");
        let txt = PathBuf::from("c.txt");
        let directory = PathBuf::from("directory.lnk");

        assert_eq!(
            sorted_lnk_file_paths([
                (b.clone(), true),
                (txt, true),
                (directory, false),
                (a.clone(), true),
            ]),
            vec![a, b]
        );
    }

    #[test]
    fn recent_link_cleanup_skips_resolver_errors_and_continues() -> WincentResult<()> {
        let recent_folder = tempfile::tempdir()?;
        let bad_link = recent_folder.path().join("bad.lnk");
        let matching_link = recent_folder.path().join("matching.lnk");
        let unrelated_link = recent_folder.path().join("unrelated.lnk");
        fs::write(&bad_link, b"unreadable shortcut")?;
        fs::write(&matching_link, b"matching shortcut")?;
        fs::write(&unrelated_link, b"unrelated shortcut")?;
        let target = "C:\\Work".to_string();

        let deleted = delete_recent_links_for_targets_in(
            recent_folder.path(),
            std::slice::from_ref(&target),
            |path| {
                if path == bad_link {
                    Err(WincentError::Io(std::io::Error::from(
                        std::io::ErrorKind::PermissionDenied,
                    )))
                } else if path == unrelated_link {
                    Ok(Some("C:\\Other".to_string()))
                } else {
                    Ok(Some(target.clone()))
                }
            },
        )?;

        assert_eq!(deleted, vec![matching_link.clone()]);
        assert!(bad_link.exists());
        assert!(unrelated_link.exists());
        assert!(!matching_link.exists());
        Ok(())
    }

    #[test]
    fn type_cleanup_keeps_other_type_and_unrecognized_shortcuts() -> WincentResult<()> {
        let recent = tempfile::tempdir()?;
        for (name, attributes) in [("file.lnk", 0x20_u32), ("folder.LNK", 0x10)] {
            let mut bytes = vec![0_u8; SHELL_LINK_HEADER_SIZE as usize];
            write_u32(&mut bytes, 0, SHELL_LINK_HEADER_SIZE);
            bytes[4..20].copy_from_slice(&LINK_CLSID);
            write_u32(&mut bytes, 0x18, attributes);
            fs::write(recent.path().join(name), bytes)?;
        }
        fs::write(recent.path().join("invalid.lnk"), b"not a link")?;
        let removed = delete_recent_links_by_kind_in(recent.path(), DestListKind::RecentFiles)?;
        assert_eq!(removed.len(), 1);
        assert!(!recent.path().join("file.lnk").exists());
        assert!(recent.path().join("folder.LNK").exists());
        assert!(recent.path().join("invalid.lnk").exists());
        let removed = delete_recent_links_by_kind_in(recent.path(), DestListKind::FrequentFolders)?;
        assert_eq!(removed.len(), 1);
        assert!(recent.path().join("invalid.lnk").exists());
        Ok(())
    }

    #[test]
    fn type_cleanup_skips_unreadable_link_and_continues() -> WincentResult<()> {
        let recent = tempfile::tempdir()?;
        let unreadable = recent.path().join("unreadable.lnk");
        let matching = recent.path().join("matching.lnk");
        fs::write(&unreadable, b"link")?;
        fs::write(&matching, b"link")?;
        let removed = delete_recent_links_by_kind_with(recent.path(), false, |path| {
            if path == unreadable {
                Err(WincentError::Io(
                    std::io::ErrorKind::PermissionDenied.into(),
                ))
            } else {
                Ok(Some(false))
            }
        })?;
        assert_eq!(removed, vec![matching.clone()]);
        assert!(unreadable.exists());
        assert!(!matching.exists());
        Ok(())
    }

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

    const FILE_ATTRIBUTE_ARCHIVE_FOR_TEST: u32 = 0x0000_0020;

    fn lnk_with_link_info(
        local_base: Option<&str>,
        common_suffix: Option<&str>,
        network_base: Option<&str>,
        attributes: u32,
    ) -> Vec<u8> {
        let mut lnk = vec![0u8; SHELL_LINK_HEADER_SIZE as usize];
        write_u32(&mut lnk, 0, SHELL_LINK_HEADER_SIZE);
        lnk[4..20].copy_from_slice(&LINK_CLSID);
        write_u32(&mut lnk, 0x14, HAS_LINK_INFO | IS_UNICODE);
        write_u32(&mut lnk, 0x18, attributes);

        let link_info_start = lnk.len();
        lnk.resize(link_info_start + 0x24, 0);
        let mut flags = 0u32;
        let mut local_base_offset = 0u32;
        let mut network_offset = 0u32;
        let mut common_suffix_offset = 0u32;

        if let Some(value) = local_base {
            flags |= VOLUME_ID_AND_LOCAL_BASE_PATH;
            local_base_offset = (lnk.len() - link_info_start) as u32;
            write_utf16_z(&mut lnk, value);
        }
        if let Some(value) = network_base {
            flags |= COMMON_NETWORK_RELATIVE_LINK_AND_PATH_SUFFIX;
            network_offset = (lnk.len() - link_info_start) as u32;
            write_network_link(&mut lnk, value);
        }
        if let Some(value) = common_suffix {
            common_suffix_offset = (lnk.len() - link_info_start) as u32;
            write_utf16_z(&mut lnk, value);
        }

        let size = (lnk.len() - link_info_start) as u32;
        write_u32(&mut lnk, link_info_start, size);
        write_u32(&mut lnk, link_info_start + 4, 0x24);
        write_u32(&mut lnk, link_info_start + 8, flags);
        write_u32(&mut lnk, link_info_start + 16, local_base_offset);
        write_u32(&mut lnk, link_info_start + 20, network_offset);
        write_u32(&mut lnk, link_info_start + 24, common_suffix_offset);
        write_u32(&mut lnk, link_info_start + 28, local_base_offset);
        write_u32(&mut lnk, link_info_start + 32, common_suffix_offset);
        lnk
    }

    fn write_network_link(data: &mut Vec<u8>, net_name: &str) {
        let start = data.len();
        data.resize(start + 0x18, 0);
        let net_name_offset = 0x18u32;
        write_utf16_z(data, net_name);
        let size = (data.len() - start) as u32;
        write_u32(data, start, size);
        write_u32(data, start + 8, net_name_offset);
        write_u32(data, start + 20, net_name_offset);
    }

    fn write_utf16_z(data: &mut Vec<u8>, value: &str) {
        for word in value.encode_utf16() {
            data.extend_from_slice(&word.to_le_bytes());
        }
        data.extend_from_slice(&0u16.to_le_bytes());
    }

    fn write_lnk_string(data: &mut Vec<u8>, value: &str) {
        let words: Vec<u16> = value.encode_utf16().collect();
        data.extend_from_slice(&(words.len() as u16).to_le_bytes());
        for word in words {
            data.extend_from_slice(&word.to_le_bytes());
        }
    }

    fn write_u32(data: &mut [u8], offset: usize, value: u32) {
        data[offset..offset + 4].copy_from_slice(&value.to_le_bytes());
    }
}
