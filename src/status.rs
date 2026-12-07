//! Visibility-oriented status queries for Quick Access paths.
//!
//! These helpers answer one question: given a path, where would it appear in a
//! Quick Access UI query? The answer is derived from the persisted
//! `.automaticDestinations-ms` files with the same UI-visible rules used by
//! `AutomaticDestinations::ui_entries`
//! and [`DestListManager::ui_entries`](crate::destlist::DestListManager::ui_entries),
//! so it cannot drift from `QuickAccessManager::item_paths`.
//!
//! # Visibility model
//!
//! A path has a Recent Files position when it survives the observed Explorer
//! Recent Files rules: a valid v4/v6 checksum table, no negative or `NaN` score,
//! `reserved_78 == 0`, a loadable numeric Shell Link stream, no earlier
//! duplicate path, a position inside
//! [`DEFAULT_RECENT_FILES_RESULT_LIMIT`], and Folder Options'
//! `Hidden` / `ShowSuperHidden` filters.
//!
//! It has a Frequent Folders slot when it is pinned, or when it is an unpinned
//! entry that meets the observed access-count threshold
//! ([`FREQUENT_FOLDERS_MIN_ACCESS_COUNT`](crate::destlist::FREQUENT_FOLDERS_MIN_ACCESS_COUNT))
//! and fits inside
//! [`DEFAULT_FREQUENT_FOLDERS_NORMAL_SLOTS`](crate::destlist::DEFAULT_FREQUENT_FOLDERS_NORMAL_SLOTS)
//! after pinned entries and duplicate paths are removed, subject to the same
//! Folder Options filters.
//!
//! Everything else leaves that slot as `None`, which means the UI-visible query
//! would omit the path. It does not distinguish "absent from the backing file" from
//! "present but filtered". Use [`crate::destlist::DestListManager::entries`] to inspect
//! that distinction.
//!
//! The window, slot count, and access-count threshold are the values observed
//! on Windows 10 1809 and 22H2; they are not documented Windows contracts.
//!
//! # Freshness
//!
//! These queries read the backing files on every call. They do not inspect the
//! currently rendered Explorer window. Explorer persists Shell changes
//! asynchronously and an open window may also need a refresh, so the predicted
//! result and the visible UI can temporarily differ.

use crate::destlist::{
    AutomaticDestinations, DEFAULT_RECENT_FILES_RESULT_LIMIT, DestListEntry,
    frequent_folders_dest_path, parse_file_if_exists, recent_files_dest_path,
};
use crate::platform::path::PathComparisonCache;
use crate::{QuickAccess, WincentResult};

/// Position and pin state in a UI-visible Frequent Folders query result.
///
/// # Examples
///
/// ```rust,no_run
/// use wincent::prelude::*;
///
/// # fn main() -> WincentResult<()> {
/// let manager = QuickAccessManager::new();
/// if let Some(slot) = manager.item_status(r"C:\Work")?.frequent_folder() {
///     println!("position={} pinned={}", slot.position(), slot.is_pinned());
/// }
/// # Ok(())
/// # }
/// ```
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub struct FrequentFolderSlot {
    position: usize,
    pinned: bool,
}

impl FrequentFolderSlot {
    /// Zero-based position in the UI-visible Frequent Folders result.
    ///
    /// Pinned entries come first in pin order, followed by unpinned entries in
    /// rank order.
    #[must_use]
    pub const fn position(&self) -> usize {
        self.position
    }

    /// Whether the entry is pinned to Quick Access.
    #[must_use]
    pub const fn is_pinned(&self) -> bool {
        self.pinned
    }

    pub(crate) const fn new(position: usize, pinned: bool) -> Self {
        Self { position, pinned }
    }
}

/// Where a path appears in the UI-visible Quick Access query results.
///
/// A path omitted from both results is `Default` (both slots are `None`).
///
/// # Examples
///
/// ```rust,no_run
/// use wincent::prelude::*;
///
/// # fn main() -> WincentResult<()> {
/// let manager = QuickAccessManager::new();
/// let status = manager.item_status(r"C:\Work\report.docx")?;
/// if let Some(position) = status.recent_file() {
///     println!("recent file at position {position}");
/// }
/// if let Some(slot) = status.frequent_folder() {
///     println!("frequent folder pinned={}", slot.is_pinned());
/// }
/// # Ok(())
/// # }
/// ```
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub struct QuickAccessStatus {
    recent_file: Option<usize>,
    frequent_folder: Option<FrequentFolderSlot>,
}

impl QuickAccessStatus {
    /// Zero-based position in the UI-visible Recent Files result.
    #[must_use]
    pub const fn recent_file(&self) -> Option<usize> {
        self.recent_file
    }

    /// Position and pin state in the UI-visible Frequent Folders result.
    #[must_use]
    pub const fn frequent_folder(&self) -> Option<FrequentFolderSlot> {
        self.frequent_folder
    }

    /// Which UI-visible results contain the path.
    ///
    /// Returns `None` when both UI-visible results omit the path. This is a
    /// convenience summary of [`QuickAccessStatus::recent_file`] and
    /// [`QuickAccessStatus::frequent_folder`].
    ///
    /// # Examples
    ///
    /// ```rust,no_run
    /// use wincent::prelude::*;
    ///
    /// # fn main() -> WincentResult<()> {
    /// let manager = QuickAccessManager::new();
    /// let status = manager.item_status(r"C:\Work")?;
    /// match status.lists() {
    ///     Some(QuickAccess::All) => println!("recent and frequent"),
    ///     Some(category) => println!("{category:?}"),
    ///     None => println!("not visible"),
    /// }
    /// # Ok(())
    /// # }
    /// ```
    #[must_use]
    pub const fn lists(&self) -> Option<QuickAccess> {
        match (self.recent_file.is_some(), self.frequent_folder.is_some()) {
            (true, true) => Some(QuickAccess::All),
            (true, false) => Some(QuickAccess::RecentFiles),
            (false, true) => Some(QuickAccess::FrequentFolders),
            (false, false) => None,
        }
    }

    pub(crate) const fn new(
        recent_file: Option<usize>,
        frequent_folder: Option<FrequentFolderSlot>,
    ) -> Self {
        Self {
            recent_file,
            frequent_folder,
        }
    }
}

/// Returns the entries from a UI-visible Recent Files query.
pub(crate) fn recent_visible(
    dest: &AutomaticDestinations,
    show_hidden_items: bool,
    show_super_hidden_items: bool,
) -> Vec<DestListEntry> {
    let mut entries = dest.ui_entries(show_hidden_items, show_super_hidden_items);
    entries.truncate(DEFAULT_RECENT_FILES_RESULT_LIMIT);
    entries
}

/// Returns the entries from a UI-visible Frequent Folders query.
pub(crate) fn frequent_visible(
    dest: &AutomaticDestinations,
    show_hidden_items: bool,
    show_super_hidden_items: bool,
) -> Vec<DestListEntry> {
    dest.ui_entries(show_hidden_items, show_super_hidden_items)
}

/// Returns the position of `path` inside a visible entry list.
#[cfg(test)]
pub(crate) fn locate(entries: &[DestListEntry], path: &str) -> Option<usize> {
    locate_with(entries, path, &mut PathComparisonCache::default())
}

fn locate_with(
    entries: &[DestListEntry],
    path: &str,
    path_comparisons: &mut PathComparisonCache,
) -> Option<usize> {
    entries
        .iter()
        .position(|entry| path_comparisons.paths_equal(entry.path(), path))
}

/// Evaluates both lists from already parsed backing files.
pub(crate) fn status_for_parsed(
    recent: Option<&AutomaticDestinations>,
    frequent: Option<&AutomaticDestinations>,
    path: &str,
    show_hidden_items: bool,
    show_super_hidden_items: bool,
) -> QuickAccessStatus {
    let mut path_comparisons = PathComparisonCache::default();
    let recent_position = recent.and_then(|dest| {
        locate_with(
            &recent_visible(dest, show_hidden_items, show_super_hidden_items),
            path,
            &mut path_comparisons,
        )
    });
    let frequent_slot = frequent.and_then(|dest| {
        let visible = frequent_visible(dest, show_hidden_items, show_super_hidden_items);
        let position = locate_with(&visible, path, &mut path_comparisons)?;
        Some(FrequentFolderSlot::new(
            position,
            visible[position].is_pinned(),
        ))
    });

    QuickAccessStatus::new(recent_position, frequent_slot)
}

/// Reads both backing files and evaluates the status of `path`.
pub(crate) fn status_for_path(path: &str) -> WincentResult<QuickAccessStatus> {
    let show_hidden_items = crate::visible::explorer_shows_hidden_items()?;
    let show_super_hidden_items = crate::visible::explorer_shows_super_hidden_items()?;
    let recent = parse_file_if_exists(recent_files_dest_path()?)?;
    let frequent = parse_file_if_exists(frequent_folders_dest_path()?)?;
    Ok(status_for_parsed(
        recent.as_ref(),
        frequent.as_ref(),
        path,
        show_hidden_items,
        show_super_hidden_items,
    ))
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::destlist::DestListKind;
    use crate::destlist::test_support::{automatic_destinations_for_test, destlist_entry_for_test};

    fn parsed(kind: DestListKind, entries: Vec<DestListEntry>) -> AutomaticDestinations {
        let streams: Vec<String> = entries
            .iter()
            .map(|entry| entry.stream_name().to_string())
            .collect();
        automatic_destinations_for_test(kind, entries, &streams)
    }

    fn recent_entries(count: u32) -> Vec<DestListEntry> {
        (0..count)
            .map(|index| {
                destlist_entry_for_test(
                    &format!("C:\\Recent{index}.txt"),
                    index + 1,
                    0,
                    -1,
                    1,
                    None,
                )
            })
            .collect()
    }

    fn set_stream_attributes(parsed: &mut AutomaticDestinations, stream: &str, attributes: u32) {
        let stream = parsed
            .cfb_info
            .streams
            .iter_mut()
            .find(|entry| entry.name == stream)
            .expect("test stream");
        stream.data[0x18..0x1c].copy_from_slice(&attributes.to_le_bytes());
    }

    #[test]
    fn recent_visible_truncates_to_the_result_window() {
        let dest = parsed(DestListKind::RecentFiles, recent_entries(25));

        let visible = recent_visible(&dest, true, true);

        assert_eq!(visible.len(), DEFAULT_RECENT_FILES_RESULT_LIMIT);
        assert_eq!(locate(&visible, "C:\\Recent0.txt"), Some(0));
        assert_eq!(locate(&visible, "C:\\Recent19.txt"), Some(19));
        assert_eq!(locate(&visible, "C:\\Recent20.txt"), None);
    }

    #[test]
    fn locate_matches_windows_path_variants() {
        let dest = parsed(DestListKind::RecentFiles, recent_entries(3));
        let visible = recent_visible(&dest, true, true);

        assert_eq!(locate(&visible, "c:/recent1.txt"), Some(1));
        assert_eq!(locate(&visible, "C:\\RECENT1.TXT"), Some(1));
        assert_eq!(locate(&visible, "C:\\Recent9.txt"), None);
    }

    #[test]
    fn frequent_visible_orders_pinned_first_then_ranked_unpinned() {
        let entries = vec![
            destlist_entry_for_test("C:\\Unpinned", 1, 0, 0, 3, None),
            destlist_entry_for_test("C:\\Pinned", 2, 0, 1, 0, Some(0)),
        ];
        let dest = parsed(DestListKind::FrequentFolders, entries);

        let visible = frequent_visible(&dest, true, true);

        assert_eq!(visible.len(), 2);
        assert_eq!(visible[0].path(), "C:\\Pinned");
        assert!(visible[0].is_pinned());
        assert_eq!(visible[1].path(), "C:\\Unpinned");
        assert!(!visible[1].is_pinned());
    }

    #[test]
    fn frequent_visible_drops_unpinned_entries_below_the_access_threshold() {
        let entries = vec![
            destlist_entry_for_test("C:\\Enough", 1, 0, 0, 3, None),
            destlist_entry_for_test("C:\\TooFew", 2, 0, 1, 2, None),
        ];
        let dest = parsed(DestListKind::FrequentFolders, entries);

        let visible = frequent_visible(&dest, true, true);

        assert_eq!(locate(&visible, "C:\\Enough"), Some(0));
        assert_eq!(locate(&visible, "C:\\TooFew"), None);
    }

    #[test]
    fn frequent_visible_keeps_pinned_entries_below_the_access_threshold() {
        let entries = vec![destlist_entry_for_test("C:\\Pinned", 1, 0, 0, 0, Some(0))];
        let dest = parsed(DestListKind::FrequentFolders, entries);

        assert_eq!(
            locate(&frequent_visible(&dest, true, true), "C:\\Pinned"),
            Some(0)
        );
    }

    #[test]
    fn frequent_visible_drops_unpinned_entries_outside_the_slot_window() {
        let entries: Vec<_> = (0..6)
            .map(|index| {
                destlist_entry_for_test(
                    &format!("C:\\Slot{index}"),
                    index + 1,
                    0,
                    index as i32,
                    3,
                    None,
                )
            })
            .collect();
        let dest = parsed(DestListKind::FrequentFolders, entries);

        let visible = frequent_visible(&dest, true, true);

        assert_eq!(
            visible.len(),
            usize::try_from(crate::destlist::DEFAULT_FREQUENT_FOLDERS_NORMAL_SLOTS).unwrap()
        );
        assert_eq!(locate(&visible, "C:\\Slot3"), Some(3));
        assert_eq!(locate(&visible, "C:\\Slot4"), None);
    }

    #[test]
    fn frequent_visible_prefers_the_pinned_entry_for_duplicate_paths() {
        let entries = vec![
            destlist_entry_for_test("C:\\Dup", 1, 0, 0, 3, None),
            destlist_entry_for_test("c:/dup", 2, 0, 1, 0, Some(0)),
        ];
        let dest = parsed(DestListKind::FrequentFolders, entries);

        let visible = frequent_visible(&dest, true, true);

        assert_eq!(visible.len(), 1);
        assert!(visible[0].is_pinned());
        assert_eq!(locate(&visible, "C:\\Dup"), Some(0));
    }

    #[test]
    fn status_for_parsed_reports_both_lists() {
        let recent = parsed(DestListKind::RecentFiles, recent_entries(3));
        let frequent = parsed(
            DestListKind::FrequentFolders,
            vec![destlist_entry_for_test("C:\\Folder", 9, 0, 0, 0, Some(0))],
        );

        let mixed = status_for_parsed(Some(&recent), Some(&frequent), "c:/recent2.txt", true, true);
        assert_eq!(mixed.recent_file(), Some(2));
        assert_eq!(mixed.frequent_folder(), None);

        let folder = status_for_parsed(Some(&recent), Some(&frequent), "C:\\Folder", true, true);
        assert_eq!(folder.recent_file(), None);
        let slot = folder.frequent_folder().expect("folder should be visible");
        assert_eq!(slot.position(), 0);
        assert!(slot.is_pinned());

        let absent = status_for_parsed(Some(&recent), Some(&frequent), "C:\\Nope.txt", true, true);
        assert!(absent.lists().is_none());
    }

    #[test]
    fn status_for_parsed_honors_hidden_and_super_hidden_filters() {
        const FILE_ATTRIBUTE_HIDDEN: u32 = 0x0000_0002;
        const FILE_ATTRIBUTE_SYSTEM: u32 = 0x0000_0004;

        let mut recent = parsed(
            DestListKind::RecentFiles,
            vec![destlist_entry_for_test(
                "C:\\HiddenRecent.txt",
                1,
                0,
                -1,
                1,
                None,
            )],
        );
        set_stream_attributes(
            &mut recent,
            "1",
            FILE_ATTRIBUTE_HIDDEN | FILE_ATTRIBUTE_SYSTEM,
        );

        let mut frequent = parsed(
            DestListKind::FrequentFolders,
            vec![
                destlist_entry_for_test("C:\\HiddenPinned", 2, 0, 0, 0, Some(0)),
                destlist_entry_for_test("C:\\HiddenUnpinned", 3, 0, 1, 3, None),
            ],
        );
        set_stream_attributes(
            &mut frequent,
            "2",
            FILE_ATTRIBUTE_HIDDEN | FILE_ATTRIBUTE_SYSTEM,
        );
        set_stream_attributes(&mut frequent, "3", FILE_ATTRIBUTE_HIDDEN);

        let hidden = status_for_parsed(
            Some(&recent),
            Some(&frequent),
            "C:\\HiddenRecent.txt",
            false,
            false,
        );
        assert!(hidden.lists().is_none());

        let protected = status_for_parsed(
            Some(&recent),
            Some(&frequent),
            "C:\\HiddenRecent.txt",
            true,
            false,
        );
        assert!(protected.lists().is_none());

        let shown = status_for_parsed(
            Some(&recent),
            Some(&frequent),
            "C:\\HiddenRecent.txt",
            true,
            true,
        );
        assert_eq!(shown.recent_file(), Some(0));

        let pinned = status_for_parsed(
            Some(&recent),
            Some(&frequent),
            "C:\\HiddenPinned",
            true,
            false,
        );
        assert!(pinned.frequent_folder().is_none());

        let unpinned = status_for_parsed(
            Some(&recent),
            Some(&frequent),
            "C:\\HiddenUnpinned",
            true,
            false,
        );
        assert!(unpinned.frequent_folder().is_some());

        let pinned_shown = status_for_parsed(
            Some(&recent),
            Some(&frequent),
            "C:\\HiddenPinned",
            true,
            true,
        );
        assert!(pinned_shown.frequent_folder().is_some());
    }

    #[test]
    fn status_for_parsed_handles_missing_backing_files() {
        let status = status_for_parsed(None, None, "C:\\Anything", true, true);

        assert!(status.lists().is_none());
        assert_eq!(status, QuickAccessStatus::default());
    }

    #[test]
    fn lists_reports_the_visible_categories() {
        let recent = QuickAccessStatus::new(Some(1), None);
        let frequent = QuickAccessStatus::new(None, Some(FrequentFolderSlot::new(0, true)));
        let both = QuickAccessStatus::new(Some(0), Some(FrequentFolderSlot::new(0, false)));

        assert_eq!(recent.lists(), Some(QuickAccess::RecentFiles));
        assert_eq!(frequent.lists(), Some(QuickAccess::FrequentFolders));
        assert_eq!(both.lists(), Some(QuickAccess::All));
        assert_eq!(QuickAccessStatus::default().lists(), None);
        assert!(QuickAccessStatus::default().lists().is_none());
    }
}
