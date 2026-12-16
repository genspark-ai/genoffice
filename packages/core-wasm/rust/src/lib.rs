//! The byte-level cores of `@genoffice/zip-gate` and `@genoffice/compound-file`,
//! built as two WebAssembly modules (features `zip` and `ole`).
//!
//! On wasm the crate is `no_std` with the allocator in `heap`: the host makes
//! a fresh instance for every operation, so nothing needs to outlive one call,
//! and leaving out std's allocator and panic formatting is what keeps the
//! modules about the size of the JavaScript they replace.

#![cfg_attr(target_arch = "wasm32", no_std)]

extern crate alloc;

pub mod abi;
#[cfg(feature = "hash")]
pub mod hash;
#[cfg(target_arch = "wasm32")]
mod heap;
#[cfg(feature = "jpeg")]
pub mod jpeg;
#[cfg(feature = "markup")]
pub mod markup;
#[cfg(feature = "nodezlib")]
pub mod nodezlib;
#[cfg(feature = "ole")]
pub mod ole;
#[cfg(feature = "pdf")]
pub mod pdf;
#[cfg(feature = "ppt")]
pub mod ppt;
#[cfg(feature = "zip")]
pub mod zip;

#[allow(unused_imports)]
pub(crate) mod prelude {
    pub use alloc::string::String;
    pub use alloc::vec;
    pub use alloc::vec::Vec;
}
