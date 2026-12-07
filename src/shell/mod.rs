//! Windows Shell and COM integration used by Quick Access operations.
//!
//! The module is split by responsibility:
//!
//! - [`thread`] owns dedicated STA workers, timeout waits, and the active-worker
//!   guardrail.
//! - [`com`] classifies COM initialization results and balances COM lifetime.
//! - [`query`] wraps Shell namespace/item enumeration.
//! - [`mutation`] invokes native add, pin, and removal operations.
//! - [`clear`] contains synchronous Recent/Frequent clearing primitives.
//! - [`explorer`] notifies and refreshes matching Explorer views.
//!
//! Shell COM entry points must run on the STA workers provided by [`thread`].
//! Mutations may time out without cancelling the underlying Shell operation.

/// `SHAddToRecentDocs` flags for a wide-string path. Mirrors the official
/// `windows::Win32::UI::Shell::SHARD_PATHW` value as the API takes a plain `u32`.
pub(crate) const SHARD_PATHW: u32 = windows::Win32::UI::Shell::SHARD_PATHW.0 as u32;

pub(crate) mod clear;
mod com;
pub(crate) mod explorer;
pub(crate) mod mutation;
mod query;
pub(crate) mod thread;
