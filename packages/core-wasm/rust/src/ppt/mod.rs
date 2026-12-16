//! The legacy PowerPoint (.ppt) → .pptx conversion of `@genoffice/ppt2pptx`:
//! the change directory, styles, masters, Escher drawings and pictures of
//! the PowerPoint Document stream, written out as an OOXML package. The
//! OLE2 container itself is opened by the host (`@genoffice/compound-file`).
//!
//! Entry points:
//! - `ppt_convert`: streams in, zipped .pptx (or the LegacyPptError) out;
//! - `ppt_parse`: streams in, the presentation model as JSON out;
//! - `ppt_picture`: one OfficeArtBlip in, its media type and bytes out.
//!
//! The two readers answer status 4 when the deck turns shapes by angles
//! whose sin and cos the host has not given yet (see `num::sin`); the host
//! runs them again with those.

mod escher;
mod flate;
mod json;
mod metro;
mod num;
mod parse;
mod patterns;
mod records;
mod style;
mod text;
mod writer;

use crate::abi::{input, put_bytes, put_u32, set_result};
use crate::prelude::*;

/// LegacyPptError codes, as indexes into `LEGACY_PPT_ERROR_CODES`.
pub mod code {
    pub const TRUNCATED: u32 = 1;
    pub const ENCRYPTED: u32 = 4;
    pub const LIMITS_EXCEEDED: u32 = 5;
    pub const CORRUPT: u32 = 6;
    pub const BAD_PERSIST: u32 = 7;
    pub const BAD_SLIDE: u32 = 8;
}

/// How deep the TypeScript's unbounded recursions went before V8's call
/// stack ran out (measured in Chromium and Node; see the differential test).
pub const MAX_JS_RECURSION: u32 = 6000;

#[derive(Debug)]
pub enum Fail {
    /// a LegacyPptError: its code and detail
    Legacy(u32, Option<Vec<u8>>),
    /// where the TypeScript ran out of call stack (a RangeError)
    StackOverflow,
}

impl Fail {
    pub fn legacy_detail(code: u32, detail: Vec<u8>) -> Fail {
        Fail::Legacy(code, Some(detail))
    }
}

/// The status a stack overflow answers with (1 is a LegacyPptError).
const STACK_OVERFLOW: u32 = 3;
/// The status of a run that needs the engine's sin or cos of more arguments
/// (its answer lists them as f64s): the host runs it again with them.
const NEEDS_TRIG: u32 = 4;

/// When the run asked for sin or cos the host did not give, the arguments
/// to ask the host for (whatever the run's outcome: none of it stands).
fn needs_trig(last_run: bool) -> Option<u32> {
    if last_run {
        return None;
    }
    num::with_trig(|t| {
        if t.missing.is_empty() {
            return None;
        }
        let mut out = Vec::with_capacity(t.missing.len() * 8);
        for x in &t.missing {
            out.extend_from_slice(&x.to_le_bytes());
        }
        set_result(out);
        Some(NEEDS_TRIG)
    })
}

fn fail(f: Fail) -> u32 {
    match f {
        Fail::Legacy(code, detail) => {
            let mut out = Vec::new();
            put_u32(&mut out, code);
            if let Some(detail) = detail {
                out.extend_from_slice(&detail);
            }
            set_result(out);
            1
        }
        Fail::StackOverflow => {
            set_result(Vec::new());
            STACK_OVERFLOW
        }
    }
}

struct Reader<'a> {
    bytes: &'a [u8],
    at: usize,
}

impl<'a> Reader<'a> {
    fn u32(&mut self) -> u32 {
        let v = records::u32_at(self.bytes, self.at);
        self.at += 4;
        v
    }
    fn f64(&mut self) -> f64 {
        let v = f64::from_bits(
            records::u32_at(self.bytes, self.at) as u64
                | (records::u32_at(self.bytes, self.at + 4) as u64) << 32,
        );
        self.at += 8;
        v
    }
    /// The engine's sin and cos the host gave (a u32 count of (x, sin x,
    /// cos x) f64 triples, then a u32 flag: 1 when this is the last run, so
    /// what is still missing is taken from `libm`).
    fn trig(&mut self) -> bool {
        let count = self.u32();
        let mut known = Vec::new();
        for _ in 0..count {
            let x = self.f64();
            let s = self.f64();
            let c = self.f64();
            known.push((x.to_bits(), s, c));
        }
        known.sort_unstable_by_key(|e| e.0);
        num::with_trig(|t| {
            t.known = known;
            t.missing.clear();
        });
        self.u32() == 1
    }
    fn field(&mut self) -> Option<&'a [u8]> {
        let n = self.u32();
        if n == u32::MAX {
            return None;
        }
        let end = (self.at + n as usize).min(self.bytes.len());
        let out = &self.bytes[self.at.min(end)..end];
        self.at = end;
        Some(out)
    }
}

/// Input: the PowerPoint Document, Current User and Pictures streams, each a
/// u32 length (0xFFFFFFFF for a missing stream) and its bytes; then the
/// field counter (two u32 halves), DOS time and date, flags (bit 0: lone
/// surrogates stay as themselves in UTF-8, else U+FFFD) and the local date
/// text; then the engine's trig values (see `Reader::trig`). Answer: the new
/// field counter, slide count, warnings, then the zip.
///
/// # Safety
/// The host passes a pointer and length it got from `alloc`.
#[no_mangle]
pub unsafe extern "C" fn ppt_convert(ptr: *const u8, len: usize) -> u32 {
    let mut r = Reader {
        bytes: input(ptr, len),
        at: 0,
    };
    let document = r.field().unwrap_or(&[]);
    let current_user = r.field();
    let pictures = r.field();
    let counter = r.u32() as u64 | ((r.u32() as u64) << 32);
    let dos_time = r.u32() as u16;
    let dos_date = r.u32() as u16;
    let flags = r.u32();
    let date = r.field().unwrap_or(&[]);
    let last_run = r.trig();

    if let Some(cu) = current_user {
        match parse::current_user_info(cu) {
            Err(f) => return fail(f),
            Ok(Some(info)) if info.header_token == parse::ENCRYPTED_CURRENT_USER_TOKEN => {
                return fail(Fail::Legacy(code::ENCRYPTED, None));
            }
            Ok(_) => {}
        }
    }
    let parsed = parse::parse_presentation(document, current_user, pictures);
    if let Some(status) = needs_trig(last_run) {
        return status;
    }
    let presentation = match parsed {
        Ok(p) => p,
        Err(f) => return fail(f),
    };
    let opts = writer::Options {
        field_counter: counter,
        lone: if flags & 1 != 0 {
            text::Lone::Keep
        } else {
            text::Lone::Replace
        },
        date,
        dos_time,
        dos_date,
    };
    let written = writer::write(&presentation, &opts);
    let slide_count = presentation.slides.len() as u32;
    drop(presentation);
    let mut out = Vec::with_capacity(written.zip.len() + 64);
    put_u32(&mut out, written.field_counter as u32);
    put_u32(&mut out, (written.field_counter >> 32) as u32);
    put_u32(&mut out, slide_count);
    put_u32(&mut out, written.warnings.len() as u32);
    for w in &written.warnings {
        put_bytes(&mut out, w);
    }
    out.extend_from_slice(&written.zip);
    set_result(out);
    0
}

/// Input: the three streams and the trig values as for `ppt_convert`. Answer: the picture
/// store's blip offsets (a u32 count, then f64s, -1 for a damaged entry),
/// then the model as JSON.
///
/// # Safety
/// The host passes a pointer and length it got from `alloc`.
#[no_mangle]
pub unsafe extern "C" fn ppt_parse(ptr: *const u8, len: usize) -> u32 {
    let mut r = Reader {
        bytes: input(ptr, len),
        at: 0,
    };
    let document = r.field().unwrap_or(&[]);
    let current_user = r.field();
    let pictures = r.field();
    let last_run = r.trig();
    let parsed = parse::parse_presentation(document, current_user, pictures);
    if let Some(status) = needs_trig(last_run) {
        return status;
    }
    let presentation = match parsed {
        Ok(p) => p,
        Err(f) => return fail(f),
    };
    let json = json::presentation(&presentation);
    let store = presentation.pictures.borrow();
    let mut out = Vec::with_capacity(json.len() + 4 + store.offsets.len() * 8);
    put_u32(&mut out, store.offsets.len() as u32);
    for &offset in &store.offsets {
        out.extend_from_slice(&(offset as f64).to_le_bytes());
    }
    out.extend_from_slice(&json);
    drop(store);
    set_result(out);
    0
}

/// Input: the bytes of one OfficeArtBlip record (to the end of its claimed
/// length or of the stream). Answer: the media type index (png, jpeg, emf,
/// wmf, bmp, tiff) and the decoded bytes; status 2 when it does not decode.
///
/// # Safety
/// The host passes a pointer and length it got from `alloc`.
#[no_mangle]
pub unsafe extern "C" fn ppt_picture(ptr: *const u8, len: usize) -> u32 {
    let bytes = input(ptr, len);
    if !escher::is_blip_record_at(bytes, 0) {
        set_result(Vec::new());
        return 2;
    }
    match escher::read_blip(bytes, 0) {
        Some(media) => {
            let data = media.bytes(bytes);
            let mut out = Vec::with_capacity(4 + data.len());
            put_u32(&mut out, media.media_type.index());
            out.extend_from_slice(data);
            set_result(out);
            0
        }
        None => {
            set_result(Vec::new());
            2
        }
    }
}
