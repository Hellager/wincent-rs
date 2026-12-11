//! Windows path conversion, validation, and comparison helpers used across the crate.
//!
//! ## Comparison semantics
//!
//! [`normalize_path_lightweight`] performs lexical normalization without file
//! system I/O: it resolves `.` components and repeated separators with
//! [`std::path::Path::components`], converts separators to `\`, and folds ASCII
//! case. It does not resolve `..` components. [`normalize_path_for_ui_dedupe`]
//! applies the same lexical normalization but uses full Unicode lowercase for
//! Explorer-style display deduplication.
//!
//! [`PathComparisonCache::paths_equal`] first compares those lightweight forms,
//! then applies Windows ordinal case-insensitive comparison. If they differ, it
//! canonicalizes both paths when possible so symlinks, junctions, and short
//! names resolve to the same path. Canonicalization failures fall back to
//! ordinal comparison. UNC paths are not canonicalized to avoid blocking on
//! unavailable network shares.
//!
//! ## Limitations
//!
//! - Paths are represented as UTF-8 strings. [`path_to_shell_string`] rejects
//!   non-Unicode OS paths instead of silently replacing them. DestList parsing
//!   still decodes stored UTF-16 paths lossily, so exact non-Unicode matching
//!   against persisted entries is not guaranteed.
//! - The lightweight matching fast path folds ASCII case only. Other case
//!   variants use Windows ordinal comparison without accessing the filesystem.
//! - UI deduplication uses full Unicode lowercase for Explorer compatibility;
//!   it is not used for destructive matching because full case folding can
//!   conflate distinct compatibility characters.
//! - Hard links are distinct paths and are not detected as the same file.
//! - Shell namespace paths such as `shell:` or `::{...}` are not validated by
//!   [`detect_path_type`].
//! - Per-directory case-sensitive Windows volumes are not modeled by the
//!   lightweight fast path.
//!
//! [`PathComparisonCache`] caches successful and failed canonicalization results
//! for one batch. Reuse one cache inside a loop rather than keeping it alive
//! across unrelated file system changes.

use crate::{WincentResult, error::WincentError};
use std::collections::HashMap;
use std::io;
use std::path::{Path, PathBuf};
use windows::Win32::Globalization::{CSTR_EQUAL, CompareStringOrdinal};

const EMPTY_PATH_REASON: &str = "Empty path provided";

/// Converts a path to the UTF-8 string representation used by Shell APIs.
///
/// This does not make relative paths absolute and does not validate existence.
///
/// # Errors
///
/// Returns [`WincentError::InvalidPath`] when `path` is empty or is not
/// representable as UTF-8.
pub(crate) fn path_to_shell_string(path: &Path) -> WincentResult<String> {
    if path.as_os_str().is_empty() {
        return Err(WincentError::invalid_path_without_path(EMPTY_PATH_REASON));
    }

    path.to_str()
        .map(str::to_owned)
        .ok_or_else(|| WincentError::invalid_path(path, "Path is not representable as UTF-8"))
}

/// Converts a path to an absolute UTF-8 string suitable for Shell APIs.
///
/// Relative paths are resolved against the current directory without accessing
/// the filesystem. Empty or non-UTF-8 paths are rejected.
pub(crate) fn path_to_absolute_shell_string(path: &Path) -> WincentResult<String> {
    let path = path_to_shell_string(path)?;
    if path.contains('\0') {
        return Err(WincentError::invalid_path(
            Path::new(&path),
            "Path contains a NUL character",
        ));
    }

    let absolute = std::path::absolute(Path::new(&path)).map_err(|error| match error.kind() {
        io::ErrorKind::InvalidFilename | io::ErrorKind::InvalidInput => {
            WincentError::invalid_path(Path::new(&path), "Path is malformed")
        }
        _ => WincentError::Io(error),
    })?;
    path_to_shell_string(&absolute)
}

fn normalize_path_lexically(path: &str) -> String {
    let with_backslashes = path.replace('/', "\\");
    Path::new(&with_backslashes)
        .components()
        .collect::<PathBuf>()
        .to_string_lossy()
        .into_owned()
}

/// Normalizes a path lexically for matching without file system I/O.
///
/// The result converts `/` to `\`, removes repeated separators and `.`
/// components, and lowercases ASCII letters. Root prefixes such as `C:\`, UNC
/// shares, and `\\?\` verbatim roots are preserved. `..` components are not
/// resolved; canonicalization handles them when the path exists. Non-ASCII
/// case variants are not folded here; use [`normalized_paths_equal`] when
/// comparing normalized paths.
#[must_use]
pub(crate) fn normalize_path_lightweight(path: &str) -> String {
    normalize_path_lexically(path).to_ascii_lowercase()
}

/// Compares lexically normalized paths using Windows' non-linguistic case rules.
pub(crate) fn normalized_paths_equal(left: &str, right: &str) -> bool {
    if left == right {
        return true;
    }
    if left.is_ascii() && right.is_ascii() {
        return false;
    }
    let left: Vec<u16> = left.encode_utf16().collect();
    let right: Vec<u16> = right.encode_utf16().collect();
    // SAFETY: Both UTF-16 slices remain valid for the synchronous comparison.
    unsafe { CompareStringOrdinal(&left, &right, true) == CSTR_EQUAL }
}

/// Normalizes a path for Explorer-style UI deduplication.
///
/// This uses full Unicode lowercase, matching the historical UI preview
/// behavior. Do not use it for destructive matching; compatibility characters
/// can fold to the same value even when they are distinct files.
#[must_use]
pub(crate) fn normalize_path_for_ui_dedupe(path: &str) -> String {
    normalize_path_lexically(path).to_lowercase()
}

fn is_network_path(normalized: &str) -> bool {
    (normalized.starts_with("\\\\")
        && !normalized.starts_with("\\\\?\\")
        && !normalized.starts_with("\\\\.\\"))
        || normalized.starts_with("\\\\?\\unc\\")
}

/// Normalizes a path for comparison, using canonicalization when available.
///
/// UNC paths are not canonicalized so an unavailable network share cannot block
/// the comparison. Canonicalization failures fall back to the lightweight form.
#[must_use]
pub(crate) fn normalize_path_for_comparison_with<F>(path: &str, canonicalize: F) -> String
where
    F: Fn(&Path) -> io::Result<PathBuf>,
{
    let lightweight = normalize_path_lightweight(path);
    if is_network_path(&lightweight) {
        return lightweight;
    }

    canonicalize(Path::new(path)).map_or(lightweight, |value| {
        normalize_path_lightweight(&value.to_string_lossy())
    })
}

/// Per-batch cache for canonicalized path comparisons.
///
/// Successful and failed canonicalization results are cached by lightweight
/// normalized path. Reuse one cache across a loop; do not keep it alive across
/// unrelated file system changes.
#[derive(Default)]
pub(crate) struct PathComparisonCache {
    normalized_paths: HashMap<String, String>,
}

impl PathComparisonCache {
    /// Compares paths while reusing canonicalization results within a batch.
    #[must_use]
    pub(crate) fn paths_equal(&mut self, left: &str, right: &str) -> bool {
        self.paths_equal_with(left, right, |value| value.canonicalize())
    }

    fn paths_equal_with<F>(&mut self, left: &str, right: &str, canonicalize: F) -> bool
    where
        F: Fn(&Path) -> io::Result<PathBuf>,
    {
        let left_key = normalize_path_lightweight(left);
        let right_key = normalize_path_lightweight(right);
        if normalized_paths_equal(&left_key, &right_key) {
            return true;
        }

        self.ensure_normalized(&left_key, left, &canonicalize);
        self.ensure_normalized(&right_key, right, &canonicalize);
        normalized_paths_equal(
            &self.normalized_paths[&left_key],
            &self.normalized_paths[&right_key],
        )
    }

    fn ensure_normalized<F>(&mut self, key: &str, path: &str, canonicalize: &F)
    where
        F: Fn(&Path) -> io::Result<PathBuf>,
    {
        if self.normalized_paths.contains_key(key) {
            return;
        }

        let normalized = normalize_path_for_comparison_with(path, canonicalize);
        self.normalized_paths.insert(key.to_owned(), normalized);
    }
}

/// Kind of existing file system entry.
#[derive(Debug, Copy, Clone, PartialEq, Eq)]
pub(crate) enum PathType {
    /// A regular file.
    File,
    /// A directory.
    Directory,
}

/// Identifies an existing path as a regular file or directory.
///
/// Symlinks and junctions are followed. Missing, malformed, or non-file entries
/// become [`WincentError::InvalidPath`]; other metadata failures are returned as
/// [`WincentError::Io`].
pub(crate) fn detect_path_type(path: &str) -> WincentResult<PathType> {
    detect_path_type_with(path, |value| {
        let metadata = std::fs::metadata(value)?;
        if metadata.is_file() {
            Ok(Some(PathType::File))
        } else if metadata.is_dir() {
            Ok(Some(PathType::Directory))
        } else {
            Ok(None)
        }
    })
}

fn detect_path_type_with<F>(path: &str, probe: F) -> WincentResult<PathType>
where
    F: FnOnce(&Path) -> io::Result<Option<PathType>>,
{
    if path.is_empty() {
        return Err(WincentError::invalid_path_without_path(EMPTY_PATH_REASON));
    }

    let path_type = probe(Path::new(path)).map_err(|error| match error.kind() {
        io::ErrorKind::NotFound => WincentError::invalid_path(path, "Path does not exist"),
        io::ErrorKind::InvalidFilename | io::ErrorKind::InvalidInput => {
            WincentError::invalid_path(path, "Path is malformed")
        }
        _ => WincentError::Io(error),
    })?;
    path_type
        .ok_or_else(|| WincentError::invalid_path(path, "Path is neither a file nor a directory"))
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::cell::Cell;
    use std::ffi::OsString;
    use std::os::windows::ffi::OsStringExt;

    #[test]
    fn detects_file_and_directory_paths_without_file_system_access() -> WincentResult<()> {
        assert_eq!(
            detect_path_type_with("C:\\fixture\\directory", |_| Ok(Some(PathType::Directory)))?,
            PathType::Directory
        );
        assert_eq!(
            detect_path_type_with("C:\\fixture\\file.txt", |_| Ok(Some(PathType::File)))?,
            PathType::File
        );
        Ok(())
    }

    #[test]
    fn rejects_empty_missing_and_malformed_paths() {
        assert!(matches!(
            detect_path_type_with("", |_| Ok(Some(PathType::File))),
            Err(WincentError::InvalidPath(_))
        ));
        assert!(matches!(
            detect_path_type_with("Z:\\WincentMissing\\item.txt", |_| {
                Err(io::Error::from(io::ErrorKind::NotFound))
            }),
            Err(WincentError::InvalidPath(_))
        ));
        assert!(matches!(
            detect_path_type_with("C:\\Bad<Name", |_| {
                Err(io::Error::from(io::ErrorKind::InvalidFilename))
            }),
            Err(WincentError::InvalidPath(_))
        ));
        assert!(matches!(
            detect_path_type_with("C:\\bad\0name", |_| {
                Err(io::Error::from(io::ErrorKind::InvalidInput))
            }),
            Err(WincentError::InvalidPath(_))
        ));
        assert!(matches!(
            detect_path_type_with("C:\\Denied", |_| {
                Err(io::Error::from(io::ErrorKind::PermissionDenied))
            }),
            Err(WincentError::Io(_))
        ));
        assert!(matches!(
            detect_path_type_with("C:\\Device", |_| Ok(None)),
            Err(WincentError::InvalidPath(_))
        ));
    }

    #[test]
    fn converts_non_empty_unicode_paths_to_shell_strings() -> WincentResult<()> {
        assert_eq!(
            path_to_shell_string(Path::new("C:\\fixture\\file.txt"))?,
            "C:\\fixture\\file.txt"
        );
        Ok(())
    }

    #[test]
    fn converts_relative_paths_to_absolute_shell_strings() -> WincentResult<()> {
        let absolute = path_to_absolute_shell_string(Path::new("fixture.txt"))?;
        let absolute = Path::new(&absolute);

        assert!(absolute.is_absolute());
        assert_eq!(
            absolute.file_name(),
            Some(std::ffi::OsStr::new("fixture.txt"))
        );
        Ok(())
    }

    #[test]
    fn rejects_empty_and_non_unicode_shell_paths() {
        assert!(matches!(
            path_to_shell_string(Path::new("")),
            Err(WincentError::InvalidPath(_))
        ));
        assert!(matches!(
            path_to_absolute_shell_string(Path::new("")),
            Err(WincentError::InvalidPath(_))
        ));
        assert!(matches!(
            path_to_absolute_shell_string(Path::new("bad\0name")),
            Err(WincentError::InvalidPath(_))
        ));

        let invalid = PathBuf::from(OsString::from_wide(&[0xD800]));
        assert!(matches!(
            path_to_shell_string(&invalid),
            Err(WincentError::InvalidPath(_))
        ));
    }

    #[test]
    fn lightweight_normalization_handles_windows_path_forms() {
        assert_eq!(normalize_path_lightweight("C:\\Windows\\\\"), "c:\\windows");
        assert_eq!(normalize_path_lightweight("C:\\a\\.\\b"), "c:\\a\\b");
        assert_eq!(normalize_path_lightweight("C:/Windows"), "c:\\windows");
        assert_eq!(
            normalize_path_lightweight("//server/share/file.txt"),
            "\\\\server\\share\\file.txt"
        );
        assert_eq!(normalize_path_lightweight("//?/C:/"), "\\\\?\\c:\\");
        assert_eq!(normalize_path_lightweight("C:\\"), "c:\\");
        assert_eq!(
            normalize_path_lightweight("\\\\server\\share"),
            "\\\\server\\share\\"
        );
        assert_eq!(
            normalize_path_lightweight("\\\\server\\share\\"),
            "\\\\server\\share\\"
        );
        assert_eq!(normalize_path_lightweight("\\\\?\\C:\\"), "\\\\?\\c:\\");
        assert_eq!(normalize_path_lightweight(""), "");
        assert_ne!(
            normalize_path_lightweight("\u{212A}.txt"),
            normalize_path_lightweight("k.txt")
        );
    }

    #[test]
    fn ui_dedupe_uses_full_unicode_case_folding() {
        assert_eq!(
            normalize_path_for_ui_dedupe("C:/Folder/\u{0130}tem.txt/"),
            normalize_path_for_ui_dedupe("c:\\folder\\i\u{307}tem.txt")
        );
    }

    #[test]
    fn nonexistent_path_comparison_uses_lightweight_fallback() {
        let mut cache = PathComparisonCache::default();
        assert!(cache.paths_equal_with(
            "Z:/NonExistent/Path/",
            "z:\\nonexistent\\path",
            |_| panic!("lightweight equality must not canonicalize"),
        ));
        assert!(!cache.paths_equal_with(
            "Z:/NonExistent/Path/one",
            "z:\\nonexistent\\path\\two",
            |_| Err(io::Error::from(io::ErrorKind::NotFound)),
        ));
    }

    #[test]
    fn canonicalized_existing_paths_compare_equal_without_file_system_access() {
        let left = normalize_path_for_comparison_with("C:\\fixture\\nested\\..\\item.txt", |_| {
            Ok(PathBuf::from("C:\\fixture\\item.txt"))
        });
        let right = normalize_path_for_comparison_with("c:/fixture/item.txt", |_| {
            Ok(PathBuf::from("C:\\fixture\\item.txt"))
        });
        assert_eq!(left, right);
    }

    #[test]
    fn comparison_cache_reuses_failed_canonicalization() {
        let mut cache = PathComparisonCache::default();
        let canonicalize_calls = Cell::new(0);
        let canonicalize = |_: &Path| {
            canonicalize_calls.set(canonicalize_calls.get() + 1);
            Err(io::Error::from(io::ErrorKind::NotFound))
        };

        assert!(!cache.paths_equal_with(
            "Z:/NonExistent/Path/one",
            "z:\\nonexistent\\path\\two",
            canonicalize,
        ));
        assert_eq!(canonicalize_calls.get(), 2);
        assert!(!cache.paths_equal_with(
            "z:\\nonexistent\\path\\ONE",
            "Z:/NonExistent/Path/two/",
            canonicalize,
        ));
        assert_eq!(canonicalize_calls.get(), 2);
    }

    #[test]
    fn comparison_cache_reuses_successful_canonicalization() {
        let mut cache = PathComparisonCache::default();
        let canonicalize_calls = Cell::new(0);
        let canonicalize = |_: &Path| {
            canonicalize_calls.set(canonicalize_calls.get() + 1);
            Ok(PathBuf::from("C:\\fixture\\item.txt"))
        };

        assert!(cache.paths_equal_with(
            "C:\\fixture\\nested\\..\\item.txt",
            "c:/fixture/item.txt",
            canonicalize,
        ));
        assert_eq!(canonicalize_calls.get(), 2);
        assert!(cache.paths_equal_with(
            "c:/fixture/nested/../item.txt",
            "C:\\fixture\\item.txt",
            canonicalize,
        ));
        assert_eq!(canonicalize_calls.get(), 2);
    }

    #[test]
    fn comparison_does_not_fold_distinct_compatibility_characters() {
        let mut cache = PathComparisonCache::default();
        assert!(
            !cache.paths_equal_with("\u{212A}.txt", "k.txt", |path| { Ok(path.to_path_buf()) })
        );
    }

    #[test]
    fn missing_non_ascii_paths_compare_without_canonicalization() {
        let mut cache = PathComparisonCache::default();
        assert!(cache.paths_equal_with(
            "Z:\\Missing\\CAF\u{00c9}.txt",
            "z:/missing/caf\u{00e9}.txt",
            |_| Err(io::Error::from(io::ErrorKind::NotFound)),
        ));
    }

    #[test]
    fn comparison_does_not_canonicalize_network_paths() {
        let mut cache = PathComparisonCache::default();
        assert!(cache.paths_equal_with(
            "\\\\offline\\share\\CAF\u{00c9}.txt",
            "//offline/share/caf\u{00e9}.txt",
            |_| panic!("UNC path must not be canonicalized"),
        ));
        assert!(!cache.paths_equal_with(
            "\\\\offline\\share\\one.txt",
            "\\\\offline\\share\\two.txt",
            |_| panic!("UNC path must not be canonicalized"),
        ));
        assert!(!cache.paths_equal_with(
            "\\\\?\\UNC\\offline\\share\\one.txt",
            "\\\\?\\UNC\\offline\\share\\two.txt",
            |_| panic!("extended UNC path must not be canonicalized"),
        ));
    }
}
