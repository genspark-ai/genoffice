//! The text path of `@genoffice/pdf2docx`'s layout analysis (feature `pdf`):
//! chars → visual lines → words → spans, line units, and the double-draw /
//! font-size passes over a page's extracted chars. Every number is an f64 in
//! JavaScript's semantics (see `js`), so the answers equal the TypeScript's.
//!
//! Unlike the other modules, the host keeps one instance for many calls (a
//! page analysis makes dozens, some on a handful of chars): `pdf_begin`
//! releases everything the previous call allocated, and the host drops the
//! instance once its memory grows large.
//!
//! Status: 0 = answer ready, 2 = not handled here (NaN input, a font size
//! past 9e14); the host then runs the TypeScript, whose answer is the reference.

// the ports keep the TypeScript's comparisons verbatim (`!(a < b)`, `x >= lo && x <= hi`)
#![allow(clippy::manual_range_contains, clippy::neg_cmp_op_on_partial_ord)]

pub mod js;
pub mod prepare;
pub mod text;

use crate::prelude::*;
use text::{BoxOut, Span};

#[cfg(target_arch = "wasm32")]
mod entry {
    use super::*;
    use crate::abi::Slot;

    static RESULT: Slot<Vec<f64>> = Slot::new(Vec::new());
    static BASE: Slot<usize> = Slot::new(0);

    /// Releases everything the previous call allocated.
    #[no_mangle]
    pub extern "C" fn pdf_begin() {
        unsafe {
            *RESULT.get() = Vec::new();
            let base = BASE.get();
            if *base == 0 {
                *base = crate::heap::mark();
            } else {
                crate::heap::release_to(*base);
            }
        }
    }

    /// Room for `n` f64 (8-byte aligned) to write the input into.
    #[no_mangle]
    pub extern "C" fn pdf_input(n: usize) -> *mut f64 {
        let mut buf = Vec::<f64>::with_capacity(n.max(1));
        let ptr = buf.as_mut_ptr();
        core::mem::forget(buf);
        ptr
    }

    #[no_mangle]
    pub extern "C" fn pdf_result_ptr() -> *const f64 {
        unsafe { RESULT.get().as_ptr() }
    }

    #[no_mangle]
    pub extern "C" fn pdf_result_len() -> usize {
        unsafe { RESULT.get().len() }
    }

    fn finish(answer: Option<Vec<f64>>) -> u32 {
        match answer {
            Some(v) => {
                unsafe { *RESULT.get() = v };
                0
            }
            None => 2,
        }
    }

    /// # Safety
    /// `ptr` comes from `pdf_input` with room for `len` f64.
    unsafe fn slice<'a>(ptr: *const f64, len: usize) -> &'a [f64] {
        if len == 0 {
            &[]
        } else {
            core::slice::from_raw_parts(ptr, len)
        }
    }

    #[no_mangle]
    pub unsafe extern "C" fn pdf_prepare(ptr: *const f64, n: usize) -> u32 {
        finish(prepare::prepare(slice(ptr, n * prepare::STRIDE), n))
    }

    #[no_mangle]
    pub unsafe extern "C" fn pdf_lines(ptr: *const f64, n: usize) -> u32 {
        finish(analyze_lines(slice(ptr, n * text::STRIDE), n))
    }

    #[no_mangle]
    pub unsafe extern "C" fn pdf_units(ptr: *const f64, n: usize) -> u32 {
        finish(line_units(slice(ptr, n * text::STRIDE), n))
    }
}

fn put_box(out: &mut Vec<f64>, b: &BoxOut) {
    out.push(match b.shared {
        Some(i) => i as f64,
        None => -1.0,
    });
    out.extend_from_slice(&[b.r.x0, b.r.y0, b.r.x1, b.r.y1]);
}

/// `analyzeChars` minus the RTL steps (the host keeps RTL input in
/// TypeScript): [lines, per line: box, baseline, endsWithHyphen, spans,
/// per span: 1 idx (footnote anchor) | 0 anchor box script charScale
/// charSpacing tokens…]
pub fn analyze_lines(input: &[f64], n: usize) -> Option<Vec<f64>> {
    let chars = text::decode(input, n)?;
    let idx: Vec<u32> = (0..n as u32).collect();
    let raw_lines = text::group_into_lines(chars, &idx);
    // the answer's upper bound (every char its own span, a space token before
    // each): reserved up front so it never moves, which lets each line's
    // words and spans be handed back once the line is written
    let mut out: Vec<f64> = Vec::with_capacity(1 + n * 12 + raw_lines.len() * 8);
    out.push(0.0);
    let mut count = 0usize;
    for raw in &raw_lines {
        let capacity = out.capacity();
        let mark = heap_mark();
        let words = text::group_into_words(chars, &raw.chars, true);
        let spans = text::build_spans(chars, &words);
        if !spans.is_empty() {
            count += 1;
            put_box(&mut out, &raw.bx);
            out.push(raw.baseline);
            out.push(if raw.ends_with_hyphen { 1.0 } else { 0.0 });
            out.push(spans.len() as f64);
            for span in &spans {
                match span {
                    Span::Note(i) => {
                        out.push(1.0);
                        out.push(*i as f64);
                    }
                    Span::Text {
                        anchor,
                        tokens,
                        bx,
                        script,
                        char_scale,
                        char_spacing,
                    } => {
                        out.push(0.0);
                        out.push(*anchor as f64);
                        out.extend_from_slice(&[bx.x0, bx.y0, bx.x1, bx.y1]);
                        out.push(*script);
                        out.push(*char_scale);
                        out.push(*char_spacing);
                        out.push(tokens.len() as f64);
                        for &t in tokens {
                            out.push(if t == text::SPACE_TOKEN {
                                -1.0
                            } else {
                                t as f64
                            });
                        }
                    }
                }
            }
        }
        drop(spans);
        drop(words);
        if out.capacity() == capacity {
            heap_release(mark);
        }
    }
    out[0] = count as f64;
    Some(out)
}

#[cfg(target_arch = "wasm32")]
fn heap_mark() -> usize {
    crate::heap::mark()
}
#[cfg(target_arch = "wasm32")]
fn heap_release(mark: usize) {
    unsafe { crate::heap::release_to(mark) }
}
#[cfg(not(target_arch = "wasm32"))]
fn heap_mark() -> usize {
    0
}
#[cfg(not(target_arch = "wasm32"))]
fn heap_release(_: usize) {}

/// `splitIntoUnits(groupIntoLines(chars))`: [raw lines, per line: chars…,
/// box, baseline, endsWithHyphen] [units, per unit: lineIndex, chars…, box,
/// baseline, wordCount, fontSize]
pub fn line_units(input: &[f64], n: usize) -> Option<Vec<f64>> {
    let chars = text::decode(input, n)?;
    let idx: Vec<u32> = (0..n as u32).collect();
    let raw_lines = text::group_into_lines(chars, &idx);
    let units = text::split_into_units(chars, &raw_lines);
    let mut out: Vec<f64> = Vec::with_capacity(n * 2 + 16);
    out.push(raw_lines.len() as f64);
    for raw in &raw_lines {
        out.push(raw.chars.len() as f64);
        out.extend(raw.chars.iter().map(|&i| i as f64));
        put_box(&mut out, &raw.bx);
        out.push(raw.baseline);
        out.push(if raw.ends_with_hyphen { 1.0 } else { 0.0 });
    }
    out.push(units.len() as f64);
    for u in &units {
        out.push(u.line_index as f64);
        out.push(u.chars.len() as f64);
        out.extend(u.chars.iter().map(|&i| i as f64));
        put_box(&mut out, &u.bx);
        out.push(u.baseline);
        out.push(u.word_count as f64);
        out.push(u.font_size);
    }
    Some(out)
}
