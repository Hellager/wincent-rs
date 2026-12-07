//! COM initialization infrastructure.
//!
//! Provides one classification path for `CoInitializeEx` results and one RAII
//! guard that balances successful initialization, including `S_FALSE`.
//! Failed initialization calls are not balanced by `CoUninitialize`.

use windows::Win32::Foundation::{RPC_E_CHANGED_MODE, S_FALSE, S_OK};
use windows::Win32::System::Com::{COINIT_APARTMENTTHREADED, CoInitializeEx, CoUninitialize};
use windows::core::HRESULT;

/// Raw result classification for COM initialization.
#[derive(Copy, Clone, Debug, Eq, PartialEq)]
pub(crate) enum ComInitStatus {
    /// S_OK (0): COM initialized successfully for the first time on this thread
    Success,
    /// S_FALSE (1): COM was already initialized on the current thread
    AlreadyInitialized,
    /// RPC_E_CHANGED_MODE: thread apartment model conflicts with existing initialization
    ApartmentMismatch,
    /// Any other unexpected HRESULT
    OtherError(i32),
}

/// Classifies a `CoInitializeEx` HRESULT into a [`ComInitStatus`].
pub(crate) fn classify_coinit_result(hr: HRESULT) -> ComInitStatus {
    match hr {
        S_OK => ComInitStatus::Success,
        S_FALSE => ComInitStatus::AlreadyInitialized,
        RPC_E_CHANGED_MODE => ComInitStatus::ApartmentMismatch,
        other => ComInitStatus::OtherError(other.0),
    }
}

/// RAII guard that uninitializes COM when dropped.
#[derive(Debug)]
pub(crate) struct ComGuard {
    should_uninitialize: bool,
}

impl ComGuard {
    /// Attempts to initialize COM in STA mode on the current thread.
    ///
    /// # Errors
    ///
    /// Returns [`ComInitStatus::ApartmentMismatch`] when the thread already has
    /// an incompatible COM apartment, or [`ComInitStatus::OtherError`] for any
    /// other failing HRESULT.
    pub(crate) fn try_initialize() -> Result<Self, ComInitStatus> {
        // SAFETY: CoInitializeEx is called for the current thread with an STA
        // apartment request. Every successful HRESULT, including S_FALSE, is
        // balanced by ComGuard's Drop on the same thread.
        unsafe {
            let hr = CoInitializeEx(Some(std::ptr::null_mut()), COINIT_APARTMENTTHREADED);

            match classify_coinit_result(hr) {
                ComInitStatus::Success | ComInitStatus::AlreadyInitialized => {
                    // S_FALSE still represents a successful CoInitializeEx call.
                    // COM requires every successful call, including S_FALSE, to
                    // be balanced by CoUninitialize on the same thread.
                    Ok(Self {
                        should_uninitialize: true,
                    })
                }
                other => Err(other),
            }
        }
    }
}

impl Drop for ComGuard {
    fn drop(&mut self) {
        if self.should_uninitialize {
            // SAFETY: `should_uninitialize` is set only after a successful
            // CoInitializeEx call on this thread, so this balances that call.
            unsafe {
                CoUninitialize();
            }
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use windows::Win32::System::Com::COINIT_MULTITHREADED;

    struct TestComGuard;

    impl Drop for TestComGuard {
        fn drop(&mut self) {
            // SAFETY: TestComGuard is constructed only after a successful
            // CoInitializeEx in these tests and is dropped on the same thread.
            unsafe {
                CoUninitialize();
            }
        }
    }

    #[test]
    fn classifies_s_ok() {
        assert_eq!(classify_coinit_result(HRESULT(0)), ComInitStatus::Success);
    }

    #[test]
    fn classifies_s_false() {
        assert_eq!(
            classify_coinit_result(HRESULT(1)),
            ComInitStatus::AlreadyInitialized
        );
    }

    #[test]
    fn classifies_apartment_mismatch() {
        assert_eq!(
            classify_coinit_result(HRESULT(-2147417850_i32)),
            ComInitStatus::ApartmentMismatch
        );
    }

    #[test]
    fn classifies_other_error() {
        assert_eq!(
            classify_coinit_result(HRESULT(-2147024809_i32)),
            ComInitStatus::OtherError(-2147024809_i32)
        );
    }

    #[test]
    fn com_guard_initializes_sta() {
        let result = ComGuard::try_initialize();
        assert!(result.is_ok());
    }

    #[test]
    fn com_guard_balances_already_initialized_sta() {
        // SAFETY: The test pairs each successful CoInitializeEx with a
        // CoUninitialize via TestComGuard or explicit cleanup on the same thread.
        unsafe {
            {
                let hr = CoInitializeEx(Some(std::ptr::null_mut()), COINIT_APARTMENTTHREADED);
                if hr.0 != 0 {
                    if hr.is_ok() {
                        CoUninitialize();
                    }
                    eprintln!(
                        concat!(
                            "skipping com_guard_balances_already_initialized_sta: ",
                            "initial STA setup returned HRESULT {}"
                        ),
                        hr.0
                    );
                    return;
                }
                let _initial_guard = TestComGuard;

                {
                    let guard = ComGuard::try_initialize()
                        .expect("ComGuard should accept an already initialized STA thread");
                    assert!(guard.should_uninitialize);
                }

                let hr = CoInitializeEx(Some(std::ptr::null_mut()), COINIT_MULTITHREADED);
                assert!(
                    matches!(classify_coinit_result(hr), ComInitStatus::ApartmentMismatch),
                    "dropping the S_FALSE guard must not uninitialize the original STA reference"
                );
            }

            // If the S_FALSE guard failed to call CoUninitialize, the leaked
            // STA reference would keep this thread in STA and MTA init would fail.
            let hr = CoInitializeEx(Some(std::ptr::null_mut()), COINIT_MULTITHREADED);
            assert!(
                hr.is_ok(),
                "S_FALSE guard should balance its own COM reference; got HRESULT {}",
                hr.0
            );
            let _mta_guard = TestComGuard;
        }
    }

    #[test]
    fn com_guard_rejects_apartment_mismatch() {
        // SAFETY: The test initializes COM on the current thread and uses
        // TestComGuard to balance successful initialization before returning.
        unsafe {
            let hr = CoInitializeEx(Some(std::ptr::null_mut()), COINIT_MULTITHREADED);
            if hr.is_ok() {
                let _mta_guard = TestComGuard;
                let result = ComGuard::try_initialize();
                assert!(matches!(result, Err(ComInitStatus::ApartmentMismatch)));
            } else {
                eprintln!(
                    concat!(
                        "skipping com_guard_rejects_apartment_mismatch: ",
                        "MTA initialization failed with HRESULT {}"
                    ),
                    hr.0
                );
            }
        }
    }
}
