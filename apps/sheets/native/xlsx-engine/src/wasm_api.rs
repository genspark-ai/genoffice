//! The sidecar as a WebAssembly reactor: the page's worker hands it request
//! lines through linear memory and reads the response line back. Built with
//! `cargo rustc --lib --crate-type cdylib --target wasm32-wasip1
//! --features single-thread`; the worker gives it an in-memory file system
//! through WASI, where the workbooks it opens and writes live.

use std::cell::RefCell;

use crate::protocol::Engine;

thread_local! {
    static ENGINE: RefCell<Engine> = RefCell::new(Engine::new());
    static RESPONSE: RefCell<Vec<u8>> = const { RefCell::new(Vec::new()) };
}

/// A buffer of `len` bytes the host writes a request line into.
#[unsafe(no_mangle)]
pub extern "C" fn sidecar_alloc(len: usize) -> *mut u8 {
    let mut buffer = Vec::<u8>::with_capacity(len.max(1));
    let ptr = buffer.as_mut_ptr();
    std::mem::forget(buffer);
    ptr
}

/// Frees a buffer from `sidecar_alloc`.
///
/// # Safety
/// `ptr` and `len` must come from one `sidecar_alloc` call.
#[unsafe(no_mangle)]
pub unsafe extern "C" fn sidecar_free(ptr: *mut u8, len: usize) {
    drop(unsafe { Vec::from_raw_parts(ptr, 0, len.max(1)) });
}

/// Handles the request line in `ptr[..len]` and returns the response's length;
/// `sidecar_response_ptr` then points at its bytes until the next call.
///
/// # Safety
/// `ptr[..len]` must be readable memory the host wrote.
#[unsafe(no_mangle)]
pub unsafe extern "C" fn sidecar_handle(ptr: *const u8, len: usize) -> usize {
    let bytes = unsafe { std::slice::from_raw_parts(ptr, len) };
    let line = String::from_utf8_lossy(bytes);
    let response = ENGINE
        .with(|engine| engine.borrow_mut().handle_line(&line))
        .unwrap_or_default();
    RESPONSE.with(|out| {
        let mut out = out.borrow_mut();
        *out = response.into_bytes();
        out.len()
    })
}

#[unsafe(no_mangle)]
pub extern "C" fn sidecar_response_ptr() -> *const u8 {
    RESPONSE.with(|out| out.borrow().as_ptr())
}
