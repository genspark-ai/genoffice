//! The allocator of the wasm modules: a bump allocator over fresh pages.
//!
//! An instance serves one operation and is dropped with its memory, so the
//! only frees that matter are the ones the hot loops make in order: the last
//! block handed out grows and shrinks in place (an inflate's output buffer)
//! and freeing it gives its space back (the previous part's answer, an
//! inflate's window). Anything else freed stays used until the instance goes.

use core::alloc::{GlobalAlloc, Layout};
use core::arch::wasm32;

const PAGE: usize = 65536;

struct Bump;

// The module is single-threaded: these are only touched from the one thread.
static mut TOP: usize = 0;
static mut END: usize = 0;

unsafe fn room_to(end: usize) -> bool {
    if END == 0 {
        END = wasm32::memory_size(0) * PAGE;
        TOP = END;
    }
    if end <= END {
        return true;
    }
    let pages = (end - END).div_ceil(PAGE);
    // pdf: a page analysis allocates in many small steps, and memory.grow
    // costs time in proportion to the memory's size, so grow by half again
    #[cfg(feature = "pdf")]
    {
        let half = wasm32::memory_size(0) / 2;
        if half > pages && wasm32::memory_grow(0, half) != usize::MAX {
            END += half * PAGE;
            return true;
        }
    }
    if wasm32::memory_grow(0, pages) == usize::MAX {
        return false;
    }
    END += pages * PAGE;
    true
}

unsafe impl GlobalAlloc for Bump {
    unsafe fn alloc(&self, layout: Layout) -> *mut u8 {
        if END == 0 && !room_to(0) {
            return core::ptr::null_mut();
        }
        let Some(start) = TOP
            .checked_add(layout.align() - 1)
            .map(|t| t & !(layout.align() - 1))
        else {
            return core::ptr::null_mut();
        };
        let Some(end) = start.checked_add(layout.size()) else {
            return core::ptr::null_mut();
        };
        if !room_to(end) {
            return core::ptr::null_mut();
        }
        TOP = end;
        start as *mut u8
    }

    unsafe fn dealloc(&self, ptr: *mut u8, layout: Layout) {
        if ptr as usize + layout.size() == TOP {
            TOP = ptr as usize;
        }
    }

    unsafe fn realloc(&self, ptr: *mut u8, layout: Layout, new_size: usize) -> *mut u8 {
        let start = ptr as usize;
        if start + layout.size() == TOP {
            let Some(end) = start.checked_add(new_size) else {
                return core::ptr::null_mut();
            };
            if !room_to(end) {
                return core::ptr::null_mut();
            }
            TOP = end;
            return ptr;
        }
        let moved = self.alloc(Layout::from_size_align_unchecked(new_size, layout.align()));
        if !moved.is_null() {
            core::ptr::copy_nonoverlapping(ptr, moved, layout.size().min(new_size));
        }
        moved
    }
}

// ---- malloc / calloc / free, for zlib -------------------------------------
//
// zlib's state and window come from a fixed arena, apart from the bump heap,
// so they never sit above the buffer an inflate is growing; the arena starts
// over once everything in it is freed. What does not fit goes to the heap.

const ARENA: usize = 192 * 1024;
static mut ARENA_BYTES: [u64; ARENA / 8] = [0; ARENA / 8];
static mut ARENA_TOP: usize = 0;
static mut ARENA_LIVE: usize = 0;
const HEADER: usize = 16;

unsafe fn arena_base() -> usize {
    core::ptr::addr_of_mut!(ARENA_BYTES) as usize
}

#[no_mangle]
pub unsafe extern "C" fn malloc(size: usize) -> *mut u8 {
    let Some(total) = size.checked_add(HEADER) else {
        return core::ptr::null_mut();
    };
    let total = (total + 15) & !15;
    let ptr = if ARENA_TOP + total <= ARENA {
        let at = arena_base() + ARENA_TOP;
        ARENA_TOP += total;
        ARENA_LIVE += 1;
        at as *mut u8
    } else {
        HEAP.alloc(Layout::from_size_align_unchecked(total, 16))
    };
    if ptr.is_null() {
        return ptr;
    }
    (ptr as *mut usize).write(total);
    ptr.add(HEADER)
}

#[no_mangle]
pub unsafe extern "C" fn calloc(count: usize, size: usize) -> *mut u8 {
    let Some(bytes) = count.checked_mul(size) else {
        return core::ptr::null_mut();
    };
    let ptr = malloc(bytes);
    if !ptr.is_null() {
        core::ptr::write_bytes(ptr, 0, bytes);
    }
    ptr
}

#[no_mangle]
pub unsafe extern "C" fn free(ptr: *mut u8) {
    if ptr.is_null() {
        return;
    }
    let start = ptr.sub(HEADER);
    let base = arena_base();
    if (start as usize) >= base && (start as usize) < base + ARENA {
        ARENA_LIVE -= 1;
        if ARENA_LIVE == 0 {
            ARENA_TOP = 0;
        }
        return;
    }
    let total = (start as *const usize).read();
    HEAP.dealloc(start, Layout::from_size_align_unchecked(total, 16));
}

// ---- release, for the pdf module ------------------------------------------
//
// The pdf module serves many calls from one instance (a page analysis makes
// dozens): each call starts by handing back everything above a mark.

/// The current top of the heap (allocates the heap's first page if needed).
#[cfg(feature = "pdf")]
pub(crate) fn mark() -> usize {
    unsafe {
        if END == 0 {
            room_to(0);
        }
        TOP
    }
}

/// Forgets every block allocated since `mark` was taken.
///
/// # Safety
/// Nothing allocated since then is used again.
#[cfg(feature = "pdf")]
pub(crate) unsafe fn release_to(mark: usize) {
    TOP = mark;
}

#[global_allocator]
static HEAP: Bump = Bump;

#[panic_handler]
fn panic(_: &core::panic::PanicInfo) -> ! {
    wasm32::unreachable()
}
