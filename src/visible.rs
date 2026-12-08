//! Quick Access and Start Recommended visibility controls backed by Explorer
//! registry settings.
//!
//! Visibility is stored in the current user's Explorer registry key:
//! `ShowRecent` and `ShowFrequent` control Explorer sections, while
//! `Start_TrackDocs` controls the Windows 11 Start menu Recommended section.
//!
//! ## Behavior notes
//!
//! This module changes only the current user's configured visibility. It does
//! not invoke the Explorer Folder Options UI, refresh open Explorer or Start
//! views, or deliberately clear Quick Access history. Changing visibility
//! through Folder Options can clear history instead, so the two paths are not
//! equivalent.
//!
//! Hiding Frequent Folders through this API hides unpinned frequent folders;
//! pinned folders remain visible. On some Windows 11 builds, hiding Start
//! Recommended can also make Explorer Recent Files invisible. Restore Start
//! Recommended before relying on `ShowRecent`.
//!
//! `Start_TrackDocs` can also be read and written on Windows 10, but no visible
//! Start Recommended effect has been observed there; the section is currently
//! meaningful only on Windows 11.
//!
//! MDM settings, policy values, Windows edition, and Explorer version may
//! override or delay the visible effect of the current-user values.

use crate::WincentResult;
use winreg::{RegKey, enums::HKEY_CURRENT_USER};

/// Visibility settings for Quick Access and Start Recommended.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum VisibilityTarget {
    /// Recently used files in Explorer.
    RecentFiles,
    /// Frequently used folders in Explorer.
    FrequentFolders,
    /// Recently used files in Windows Recommended items. Policies or Windows
    /// versions may override the visible effect of this setting.
    StartRecommended,
}

const EXPLORER_KEY: &str = "SOFTWARE\\Microsoft\\Windows\\CurrentVersion\\Explorer";
const EXPLORER_ADVANCED_KEY: &str =
    "SOFTWARE\\Microsoft\\Windows\\CurrentVersion\\Explorer\\Advanced";
const SHOW_FREQUENT_VALUE: &str = "ShowFrequent";
const SHOW_RECENT_VALUE: &str = "ShowRecent";
const START_TRACK_DOCS_VALUE: &str = "Start_TrackDocs";
const HIDDEN_ITEMS_VALUE: &str = "Hidden";
const SUPER_HIDDEN_ITEMS_VALUE: &str = "ShowSuperHidden";
const VISIBLE_DWORD: u32 = 1;
const HIDDEN_DWORD: u32 = 0;

fn open_registry_key(path: &str) -> WincentResult<Option<RegKey>> {
    let hkcu = RegKey::predef(HKEY_CURRENT_USER);

    match hkcu.open_subkey(path) {
        Ok(key) => Ok(Some(key)),
        Err(error) if error.kind() == std::io::ErrorKind::NotFound => Ok(None),
        Err(error) => Err(error.into()),
    }
}

fn create_registry_key(path: &str) -> WincentResult<RegKey> {
    let hkcu = RegKey::predef(HKEY_CURRENT_USER);
    let (key, _) = hkcu.create_subkey(path)?;
    Ok(key)
}

fn registry_key_for(target: VisibilityTarget) -> &'static str {
    match target {
        VisibilityTarget::RecentFiles | VisibilityTarget::FrequentFolders => EXPLORER_KEY,
        VisibilityTarget::StartRecommended => EXPLORER_ADVANCED_KEY,
    }
}

fn registry_value_for(target: VisibilityTarget) -> &'static str {
    match target {
        VisibilityTarget::RecentFiles => SHOW_RECENT_VALUE,
        VisibilityTarget::FrequentFolders => SHOW_FREQUENT_VALUE,
        VisibilityTarget::StartRecommended => START_TRACK_DOCS_VALUE,
    }
}

fn visibility_from_value(value: Option<u32>) -> bool {
    value != Some(HIDDEN_DWORD)
}

fn read_visibility_value(reg_key: &RegKey, value_name: &str) -> WincentResult<bool> {
    match reg_key.get_value::<u32, _>(value_name) {
        Ok(value) => Ok(visibility_from_value(Some(value))),
        Err(error) if error.kind() == std::io::ErrorKind::NotFound => {
            Ok(visibility_from_value(None))
        }
        Err(error) => Err(error.into()),
    }
}

const fn visibility_dword_for(visible: bool) -> u32 {
    if visible { VISIBLE_DWORD } else { HIDDEN_DWORD }
}

fn write_visibility_value(reg_key: &RegKey, value_name: &str, visible: bool) -> WincentResult<()> {
    reg_key.set_value(value_name, &visibility_dword_for(visible))?;
    Ok(())
}

fn explorer_advanced_flag_from_value(value: Option<u32>) -> bool {
    value == Some(VISIBLE_DWORD)
}

fn read_explorer_advanced_flag(value_name: &str) -> WincentResult<bool> {
    let Some(reg_key) = open_registry_key(EXPLORER_ADVANCED_KEY)? else {
        return Ok(false);
    };

    match reg_key.get_value::<u32, _>(value_name) {
        Ok(value) => Ok(explorer_advanced_flag_from_value(Some(value))),
        Err(error) if error.kind() == std::io::ErrorKind::NotFound => {
            Ok(explorer_advanced_flag_from_value(None))
        }
        Err(error) => Err(error.into()),
    }
}

/// Whether Explorer is configured to show hidden files and folders.
pub(crate) fn explorer_shows_hidden_items() -> WincentResult<bool> {
    read_explorer_advanced_flag(HIDDEN_ITEMS_VALUE)
}

/// Whether Explorer is configured to show protected operating-system files.
pub(crate) fn explorer_shows_super_hidden_items() -> WincentResult<bool> {
    read_explorer_advanced_flag(SUPER_HIDDEN_ITEMS_VALUE)
}

/// Checks the configured visibility of one Explorer section or Start Recommended.
///
/// Missing registry values are treated as visible.
/// This reads configured registry values, not the current rendered UI state.
///
/// # Errors
///
/// Returns registry I/O errors if the current user's visibility settings cannot
/// be read.
///
/// # Examples
///
/// ```rust,no_run
/// use wincent::prelude::*;
///
/// # fn main() -> WincentResult<()> {
/// let manager = QuickAccessManager::new();
/// let visible = manager.is_visible(VisibilityTarget::RecentFiles)?;
/// println!("Recent Files visible: {visible}");
/// # Ok(())
/// # }
/// ```
pub fn is_visible(target: VisibilityTarget) -> WincentResult<bool> {
    let Some(reg_key) = open_registry_key(registry_key_for(target))? else {
        return Ok(true);
    };
    read_visibility_value(&reg_key, registry_value_for(target))
}

/// Sets the configured visibility of one Explorer section or Start Recommended.
///
/// When hiding `VisibilityTarget::FrequentFolders` through this registry-backed API,
/// Explorer hides unpinned frequent folders, while pinned folders remain
/// visible.
///
/// This updates one current-user registry value without refreshing Explorer or
/// the Start menu. Success means the requested value was written, not that the
/// UI has already changed. On Windows 10, `StartRecommended` remains a
/// best-effort registry update with no observed Start Recommended effect. On
/// some Windows 11 builds, hiding Start Recommended can also hide Explorer
/// Recent Files; show it again before relying on the Recent Files setting.
///
/// # Errors
///
/// Returns registry I/O errors if the relevant settings key cannot be created
/// or updated.
///
/// # Examples
///
/// ```rust,no_run
/// use wincent::prelude::*;
///
/// # fn main() -> WincentResult<()> {
/// let manager = QuickAccessManager::new();
/// manager.set_visible(VisibilityTarget::FrequentFolders, false)?;
/// manager.set_visible(VisibilityTarget::RecentFiles, true)?;
/// # Ok(())
/// # }
/// ```
pub fn set_visible(target: VisibilityTarget, visible: bool) -> WincentResult<()> {
    let reg_key = create_registry_key(registry_key_for(target))?;
    write_visibility_value(&reg_key, registry_value_for(target), visible)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn registry_keys_match_visibility_sections() {
        assert_eq!(
            registry_key_for(VisibilityTarget::RecentFiles),
            EXPLORER_KEY
        );
        assert_eq!(
            registry_key_for(VisibilityTarget::FrequentFolders),
            EXPLORER_KEY
        );
        assert_eq!(
            registry_key_for(VisibilityTarget::StartRecommended),
            EXPLORER_ADVANCED_KEY
        );
    }

    #[test]
    fn registry_values_match_visibility_sections() {
        assert_eq!(
            registry_value_for(VisibilityTarget::RecentFiles),
            SHOW_RECENT_VALUE
        );
        assert_eq!(
            registry_value_for(VisibilityTarget::FrequentFolders),
            SHOW_FREQUENT_VALUE
        );
        assert_eq!(
            registry_value_for(VisibilityTarget::StartRecommended),
            START_TRACK_DOCS_VALUE
        );
    }

    #[test]
    fn start_recommended_registry_names_match_explorer_advanced_setting() {
        assert_eq!(
            EXPLORER_ADVANCED_KEY,
            "SOFTWARE\\Microsoft\\Windows\\CurrentVersion\\Explorer\\Advanced"
        );
        assert_eq!(START_TRACK_DOCS_VALUE, "Start_TrackDocs");
    }

    #[test]
    fn missing_visibility_value_is_visible() {
        assert!(visibility_from_value(None));
    }

    #[test]
    fn zero_visibility_value_is_hidden() {
        assert!(!visibility_from_value(Some(HIDDEN_DWORD)));
    }

    #[test]
    fn nonzero_visibility_value_is_visible() {
        assert!(visibility_from_value(Some(VISIBLE_DWORD)));
        assert!(visibility_from_value(Some(2)));
    }

    #[test]
    fn explorer_advanced_flags_match_folder_options() {
        assert!(explorer_advanced_flag_from_value(Some(1)));
        assert!(!explorer_advanced_flag_from_value(Some(2)));
        assert!(!explorer_advanced_flag_from_value(Some(0)));
        assert!(!explorer_advanced_flag_from_value(None));
    }

    #[test]
    fn visibility_dword_matches_visible_state() {
        assert_eq!(visibility_dword_for(true), VISIBLE_DWORD);
        assert_eq!(visibility_dword_for(false), HIDDEN_DWORD);
    }
}
