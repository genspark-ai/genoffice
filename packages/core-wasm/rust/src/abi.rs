//! The byte ABI. The host copies input into memory from `alloc`, calls an
//! entry point, and reads the answer from `result_ptr` / `result_len`. Every
//! entry point returns 0 for success, 1 for a refusal (its answer says why,
//! as codes the host words) or 2 for "none". The host uses a fresh instance
//! per call, so nothing here outlives one operation.

use crate::prelude::*;
use core::cell::UnsafeCell;

/// State an entry point leaves for the host. The modules are single-threaded,
/// and the entry points (the only users) are not called from native tests.
pub struct Slot<T>(UnsafeCell<T>);

unsafe impl<T> Sync for Slot<T> {}

impl<T> Slot<T> {
    pub const fn new(value: T) -> Self {
        Slot(UnsafeCell::new(value))
    }
    /// # Safety
    /// No other borrow of the slot is alive.
    #[allow(clippy::mut_from_ref)]
    pub unsafe fn get(&self) -> &mut T {
        &mut *self.0.get()
    }
}

static RESULT: Slot<Vec<u8>> = Slot::new(Vec::new());

pub fn set_result(bytes: Vec<u8>) {
    // the previous answer is dropped here, before anything else is allocated
    unsafe { *RESULT.get() = bytes }
}

/// # Safety
/// The host passes a pointer and length it got from `alloc`.
pub unsafe fn input<'a>(ptr: *const u8, len: usize) -> &'a [u8] {
    if len == 0 {
        &[]
    } else {
        core::slice::from_raw_parts(ptr, len)
    }
}

#[no_mangle]
pub extern "C" fn alloc(len: usize) -> *mut u8 {
    let mut buf = Vec::<u8>::with_capacity(len.max(1));
    let ptr = buf.as_mut_ptr();
    core::mem::forget(buf);
    ptr
}

#[no_mangle]
pub extern "C" fn result_ptr() -> *const u8 {
    unsafe { RESULT.get().as_ptr() }
}

#[no_mangle]
pub extern "C" fn result_len() -> usize {
    unsafe { RESULT.get().len() }
}

/// Appends a little-endian u32.
pub fn put_u32(out: &mut Vec<u8>, n: u32) {
    out.extend_from_slice(&n.to_le_bytes());
}

/// Appends a u32 length and the bytes.
pub fn put_bytes(out: &mut Vec<u8>, bytes: &[u8]) {
    put_u32(out, bytes.len() as u32);
    out.extend_from_slice(bytes);
}
