//! Explorer change notification and Quick Access/Home view refresh.
//!
//! Refresh is best-effort and heuristic:
//!
//! - A window is matched by the Quick Access/Home namespace GUIDs in its
//!   location URL or resolved path.
//! - Some Windows builds report an empty URL for Home. A non-empty display name
//!   with no known non-recent namespace is used as a fallback.
//! - Individual window enumeration/cast/refresh failures are skipped. The
//!   operation fails only when matching windows were found but none refreshed.
//!
//! The matching uses display metadata, not the backing DestList. A localized or
//! unusual virtual folder can therefore be misclassified; refresh is
//! non-destructive, but callers should not rely on it as a precise filter.

use super::query::{HOME_GUID, QUICK_ACCESS_GUID};
use crate::{WincentResult, error::WincentError};
use std::time::Duration;
use windows::Win32::System::Com::{
    CLSCTX_LOCAL_SERVER, CoCreateInstance, IDispatch, IServiceProvider,
};
use windows::Win32::UI::Shell::{
    Folder2, IShellBrowser, IShellFolderViewDual, IShellWindows, IWebBrowser2, SHCNE_ASSOCCHANGED,
    SHCNF_IDLIST, SHChangeNotify, SID_STopLevelBrowser, ShellWindows,
};
use windows::core::Interface;

// Common virtual folders that are not the Home/Quick Access target. Keep this
// list in sync with observed Explorer windows; unknown named windows with an
// empty URL fall through to the Home heuristic.
const NON_RECENT_NAMESPACE_IDS: [&str; 6] = [
    "20d04fe0-3aea-1069-a2d8-08002b30309d",
    "645ff040-5081-101b-9f08-00aa002f954e",
    "21ec2020-3aea-1069-a2dd-08002b30309d",
    "26ee0668-a00a-44d7-9371-beb064c98683",
    "208d2c60-3aea-1069-a2d7-08002b30309d",
    "f02c1a0d-be21-4350-88b0-7367fc96ef3c",
];

/// Notifies the Shell that associations changed.
pub(crate) fn notify_shell_change() {
    // SAFETY: SHCNE_ASSOCCHANGED with SHCNF_IDLIST accepts null item pointers.
    unsafe {
        SHChangeNotify(SHCNE_ASSOCCHANGED, SHCNF_IDLIST, None, None);
    }
}

/// Refreshes matching Explorer windows on an STA worker.
///
/// # Errors
///
/// Returns timeout/worker errors, or an error when matching windows exist but
/// none could be refreshed.
pub(crate) fn refresh_shell_views_with_timeout(timeout: Duration) -> WincentResult<()> {
    crate::shell::thread::run_on_sta_thread(refresh_shell_views_on_sta, timeout)
}

fn refresh_shell_views_on_sta() -> WincentResult<()> {
    let (shell_windows, count) = shell_windows_with_count()?;

    let recent_result = refresh_recent_access_shell_views(&shell_windows, count)?;
    if recent_result.matched > 0 && recent_result.refreshed == 0 {
        let detail = recent_result
            .first_error
            .as_deref()
            .unwrap_or("no window-specific error was recorded");
        return Err(WincentError::SystemError(format!(
            "Found {} Quick Access/Home Explorer windows but failed to refresh any \
             ({} failed): {detail}",
            recent_result.matched, recent_result.failed
        )));
    }

    Ok(())
}

fn shell_windows_with_count() -> WincentResult<(IShellWindows, i32)> {
    // SAFETY: Called from a COM-initialized STA worker. ShellWindows is a
    // local-server COM class and the returned interface is owned by the wrapper.
    let shell_windows: IShellWindows = unsafe {
        CoCreateInstance(&ShellWindows, None, CLSCTX_LOCAL_SERVER)
    }
    .map_err(|error| WincentError::operation_context("Failed to create ShellWindows", error))?;

    // SAFETY: `shell_windows` came from a successful CoCreateInstance call and
    // remains alive for the duration of the Count call.
    let count = unsafe { shell_windows.Count() }
        .map_err(|error| WincentError::operation_context("Failed to get window count", error))?;

    Ok((shell_windows, count))
}

#[derive(Debug, Default)]
struct RefreshResult {
    matched: usize,
    refreshed: usize,
    failed: usize,
    first_error: Option<String>,
}

impl RefreshResult {
    fn record_refresh(&mut self, result: WincentResult<()>) {
        match result {
            Ok(()) => self.refreshed += 1,
            Err(error) => {
                self.failed += 1;
                if self.first_error.is_none() {
                    self.first_error = Some(error.to_string());
                }
            }
        }
    }
}

#[derive(Debug, Clone)]
struct ExplorerLocation {
    location_name: String,
    location_url: String,
    location_path: String,
}

fn refresh_recent_access_shell_views(
    shell_windows: &IShellWindows,
    count: i32,
) -> WincentResult<RefreshResult> {
    refresh_matching_shell_views(shell_windows, count, is_recent_access_location)
}

fn refresh_matching_shell_views(
    shell_windows: &IShellWindows,
    count: i32,
    matches_location: fn(&ExplorerLocation) -> bool,
) -> WincentResult<RefreshResult> {
    let mut result = RefreshResult::default();

    for index in 0..count {
        // SAFETY: `shell_windows` is a live COM collection from ShellWindows;
        // failures for individual windows are handled by skipping them.
        let dispatch = match unsafe { shell_windows.Item(&index.into()) } {
            Ok(dispatch) => dispatch,
            Err(_) => continue,
        };

        let web_browser = match dispatch.cast::<IWebBrowser2>() {
            Ok(web_browser) => web_browser,
            Err(_) => continue,
        };

        let location = browser_location(&web_browser);
        if !matches_location(&location) {
            continue;
        }

        result.matched += 1;
        result.record_refresh(refresh_shell_view(&dispatch));
    }

    Ok(result)
}

fn browser_location(web_browser: &IWebBrowser2) -> ExplorerLocation {
    // SAFETY: `web_browser` is a live IWebBrowser2 interface obtained from
    // ShellWindows; errors are converted to empty strings for best-effort detection.
    let location_name = unsafe {
        web_browser
            .LocationName()
            .map(|value| value.to_string())
            .unwrap_or_default()
    };
    // SAFETY: Same live IWebBrowser2 interface as above; LocationURL is
    // best-effort and failures are intentionally treated as unknown.
    let location_url = unsafe {
        web_browser
            .LocationURL()
            .map(|value| value.to_string())
            .unwrap_or_default()
    };
    let location_path = browser_location_path(web_browser);

    ExplorerLocation {
        location_name,
        location_url,
        location_path,
    }
}

fn browser_location_path(web_browser: &IWebBrowser2) -> String {
    // SAFETY: These automation interfaces belong to the live Explorer window
    // and are queried synchronously on the same STA thread.
    unsafe {
        web_browser
            .Document()
            .and_then(|document| document.cast::<IShellFolderViewDual>())
            .and_then(|view| view.Folder())
            .and_then(|folder| folder.cast::<Folder2>())
            .and_then(|folder| folder.Self_())
            .and_then(|item| item.Path())
            .map(|value| value.to_string())
            .unwrap_or_default()
    }
}

fn refresh_shell_view(dispatch: &IDispatch) -> WincentResult<()> {
    let service_provider: IServiceProvider = dispatch.cast().map_err(|error| {
        WincentError::operation_context(
            "Failed to cast Explorer dispatch to IServiceProvider",
            error,
        )
    })?;
    // SAFETY: QueryService is called on the IServiceProvider interface obtained
    // from the Explorer dispatch and returns the active top-level Shell browser.
    let browser: IShellBrowser = unsafe {
        service_provider
            .QueryService(&SID_STopLevelBrowser)
            .map_err(|error| {
                WincentError::operation_context("Failed to query top-level Shell browser", error)
            })?
    };
    // SAFETY: `browser` is a live IShellBrowser returned by QueryService.
    let view = unsafe {
        browser.QueryActiveShellView().map_err(|error| {
            WincentError::operation_context("Failed to query active Shell view", error)
        })?
    };

    // SAFETY: `view` is the active Shell view returned by IShellBrowser and is
    // valid for this immediate Refresh call.
    unsafe {
        view.Refresh()
            .map_err(|error| WincentError::operation_context("Failed to refresh Shell view", error))
    }
}

/// Returns whether an Explorer window appears to show Home/Quick Access.
///
/// The display-name fallback is intentionally heuristic because Home names are
/// localized and some builds report an empty `LocationURL`.
fn is_recent_access_location(location: &ExplorerLocation) -> bool {
    // Home/Quick Access display names are localized. On some Windows builds,
    // ShellWindows also reports their LocationURL as empty, so a non-empty
    // display name with no URL remains the fallback after excluding common
    // unrelated virtual folders by their language-neutral namespace paths.
    is_home_or_recent_url(&location.location_url)
        || is_home_or_recent_url(&location.location_path)
        || location.location_url.is_empty()
            && !location.location_name.is_empty()
            && !is_known_non_recent_namespace(&location.location_url)
            && !is_known_non_recent_namespace(&location.location_path)
}

fn is_known_non_recent_namespace(path: &str) -> bool {
    let lower = path.to_ascii_lowercase();
    NON_RECENT_NAMESPACE_IDS
        .iter()
        .any(|namespace_id| lower.contains(namespace_id))
}

fn is_home_or_recent_url(url: &str) -> bool {
    let lower = url.to_ascii_lowercase();
    lower.contains(HOME_GUID) || lower.contains(QUICK_ACCESS_GUID)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn refresh_result_records_failures_and_first_error() {
        let mut result = RefreshResult::default();
        result.record_refresh(Ok(()));
        result.record_refresh(Err(WincentError::SystemError("first".to_string())));
        result.record_refresh(Err(WincentError::SystemError("second".to_string())));

        assert_eq!(result.refreshed, 1);
        assert_eq!(result.failed, 2);
        assert_eq!(result.first_error.as_deref(), Some("System error: first"));
    }

    #[test]
    fn recent_access_location_detection() {
        assert!(is_recent_access_location(&ExplorerLocation {
            location_name: String::new(),
            location_url: "shell:::{679f85cb-0220-4080-b29b-5540cc05aab6}".to_string(),
            location_path: String::new(),
        }));
        assert!(is_recent_access_location(&ExplorerLocation {
            location_name: "Quick Access".to_string(),
            location_url: String::new(),
            location_path: String::new(),
        }));
        assert!(is_recent_access_location(&ExplorerLocation {
            location_name: "\u{5feb}\u{901f}\u{8bbf}\u{95ee}".to_string(),
            location_url: String::new(),
            location_path: String::new(),
        }));
        assert!(is_recent_access_location(&ExplorerLocation {
            location_name: "Localized Home".to_string(),
            location_url: String::new(),
            location_path: "shell:::{f874310e-b6b7-47dc-bc84-b9e6b38f5903}".to_string(),
        }));
        assert!(!is_recent_access_location(&ExplorerLocation {
            location_name: String::new(),
            location_url: String::new(),
            location_path: String::new(),
        }));
        assert!(!is_recent_access_location(&ExplorerLocation {
            location_name: "Documents".to_string(),
            location_url: "file:///C:/Users/example/Documents".to_string(),
            location_path: "C:\\Users\\example\\Documents".to_string(),
        }));

        for namespace_id in NON_RECENT_NAMESPACE_IDS {
            assert!(!is_recent_access_location(&ExplorerLocation {
                location_name: "Localized virtual folder".to_string(),
                location_url: String::new(),
                location_path: format!("shell:::{{{namespace_id}}}"),
            }));
            assert!(!is_recent_access_location(&ExplorerLocation {
                location_name: "Localized virtual folder".to_string(),
                location_url: format!("shell:::{{{namespace_id}}}"),
                location_path: String::new(),
            }));
        }
    }
}
