//! The zip side of `@genoffice/zip-gate`: the central-directory reader and
//! the metered inflate, ported from the TypeScript implementation with the
//! same checks, in the same order, with the same messages.

use crate::abi::Slot;
use crate::abi::{input, put_bytes, put_u32, set_result};
use crate::prelude::*;
use zlib_rs::{Inflate, InflateFlush, Status};

const EOCD_SIG: u32 = 0x0605_4b50;
const CENTRAL_SIG: u32 = 0x0201_4b50;
const LOCAL_SIG: u32 = 0x0403_4b50;
const ZIP64_LOCATOR_SIG: u32 = 0x0706_4b50;
const FLAG_ENCRYPTED: u32 = 0x1;

/// Why the gate refused, as a code and the values its message names; the
/// host words it (the texts are the TypeScript gate's, unchanged).
#[derive(Debug, PartialEq)]
pub struct Fail {
    pub code: u32,
    pub name: Vec<u8>,
    pub detail: &'static str,
    pub values: Vec<f64>,
}

pub const NOT_FOUND: u32 = 1;
pub const ZIP64: u32 = 2;
pub const CORRUPT_DIRECTORY: u32 = 3;
pub const NO_ENTRIES: u32 = 4;
pub const ENCRYPTED: u32 = 5;
pub const CORRUPT_LOCAL: u32 = 6;
pub const OUTSIDE: u32 = 7;
pub const TOO_MANY: u32 = 8;
pub const DECLARED_OVER: u32 = 9;
pub const TOTAL_OVER: u32 = 10;
pub const METHOD: u32 = 11;
pub const UNDER_DECLARED: u32 = 12;
pub const CANNOT_INFLATE: u32 = 13;
pub const NOT_OPEN: u32 = 14;

fn fail(code: u32) -> Fail {
    Fail {
        code,
        name: Vec::new(),
        detail: "",
        values: Vec::new(),
    }
}

fn fail_part(code: u32, part: &Part, values: &[f64]) -> Fail {
    Fail {
        code,
        name: part.raw_name.clone(),
        detail: "",
        values: values.to_vec(),
    }
}

/// Status 1 with the refusal: u32 code, the part's raw name, the detail, then f64 values.
fn refuse(f: Fail) -> u32 {
    let mut out = Vec::new();
    put_u32(&mut out, f.code);
    put_bytes(&mut out, &f.name);
    put_bytes(&mut out, f.detail.as_bytes());
    put_u32(&mut out, f.values.len() as u32);
    for v in f.values {
        out.extend_from_slice(&v.to_le_bytes());
    }
    set_result(out);
    1
}

fn answer(r: Result<Vec<u8>, Fail>) -> u32 {
    match r {
        Ok(bytes) => {
            set_result(bytes);
            0
        }
        Err(f) => refuse(f),
    }
}

/// Everything the gate needs to know about one part.
#[derive(Clone, Debug)]
pub struct Part {
    /// the name's raw bytes (the host decodes them)
    pub raw_name: Vec<u8>,
    pub method: u32,
    pub csize: usize,
    pub usize: u64,
    pub data_start: usize,
}

#[derive(Clone, Copy, Debug)]
pub struct Limits {
    pub max_parts: f64,
    pub max_part_bytes: f64,
    pub max_total_bytes: f64,
}

fn at(bytes: &[u8], i: usize, width: usize) -> u32 {
    if width == 4 {
        u32::from_le_bytes([bytes[i], bytes[i + 1], bytes[i + 2], bytes[i + 3]])
    } else {
        u16::from_le_bytes([bytes[i], bytes[i + 1]]) as u32
    }
}

/// Reads the central directory, bounds-checking every offset against the file.
pub fn scan_parts(bytes: &[u8]) -> Result<Vec<Part>, Fail> {
    let len = bytes.len();
    if len < 22 {
        return Err(fail(NOT_FOUND));
    }
    let end = len - 22;
    let lowest = end.saturating_sub(0xffff);
    // the last signature is the record the readers behind this gate use
    let mut eocd = None;
    let mut i = end;
    loop {
        if at(bytes, i, 4) == EOCD_SIG {
            eocd = Some(i);
            break;
        }
        if i == lowest {
            break;
        }
        i -= 1;
    }
    let eocd = eocd.ok_or(fail(NOT_FOUND))?;
    if eocd >= 20 && at(bytes, eocd - 20, 4) == ZIP64_LOCATOR_SIG {
        return Err(fail(ZIP64));
    }
    let count = at(bytes, eocd + 10, 2);
    let cd_size = at(bytes, eocd + 12, 4);
    let cd_offset = at(bytes, eocd + 16, 4);
    if count == 0xffff || cd_size == 0xffff_ffff || cd_offset == 0xffff_ffff {
        return Err(fail(ZIP64));
    }
    let (cd_size, cd_offset) = (cd_size as usize, cd_offset as usize);
    if cd_offset > len || cd_size > len - cd_offset {
        return Err(fail(CORRUPT_DIRECTORY));
    }
    // an empty record is how a signature planted in the comment would skip every entry
    if count == 0 {
        return Err(fail(NO_ENTRIES));
    }
    let cd_end = cd_offset + cd_size;
    let mut parts = Vec::with_capacity(count as usize);
    let mut pos = cd_offset;
    for _ in 0..count {
        if pos + 46 > cd_end || at(bytes, pos, 4) != CENTRAL_SIG {
            return Err(fail(CORRUPT_DIRECTORY));
        }
        let flags = at(bytes, pos + 8, 2);
        if flags & FLAG_ENCRYPTED != 0 {
            return Err(fail(ENCRYPTED));
        }
        let name_len = at(bytes, pos + 28, 2) as usize;
        let extra_len = at(bytes, pos + 30, 2) as usize;
        let comment_len = at(bytes, pos + 32, 2) as usize;
        let name_start = pos + 46;
        if name_start + name_len > cd_end {
            return Err(fail(CORRUPT_DIRECTORY));
        }
        let raw_name = bytes[name_start..name_start + name_len].to_vec();
        parts.push(Part {
            raw_name,
            method: at(bytes, pos + 10, 2),
            csize: at(bytes, pos + 20, 4) as usize,
            usize: at(bytes, pos + 24, 4) as u64,
            data_start: at(bytes, pos + 42, 4) as usize,
        });
        pos = name_start + name_len + extra_len + comment_len;
    }
    // the local header's own lengths win: they may differ from the central copy
    for part in parts.iter_mut() {
        if part.data_start + 30 > len || at(bytes, part.data_start, 4) != LOCAL_SIG {
            return Err(fail_part(CORRUPT_LOCAL, part, &[]));
        }
        let start = part.data_start
            + 30
            + at(bytes, part.data_start + 26, 2) as usize
            + at(bytes, part.data_start + 28, 2) as usize;
        if start > len || part.csize > len - start {
            return Err(fail_part(
                OUTSIDE,
                part,
                &[part.csize as f64, start as f64, len as f64],
            ));
        }
        part.data_start = start;
    }
    // directories carry no payload and JSZip's own gate does not count them
    parts.retain(|p| p.raw_name.last() != Some(&b'/'));
    Ok(parts)
}

/// What one bounded inflate came to.
pub enum Inflated {
    /// the whole stream, at most `cap` bytes (empty when only counting)
    Done { data: Vec<u8>, len: u64 },
    /// the stream inflates past `cap`
    Over,
    /// corrupt, truncated, or followed by bytes that are not part of it
    Bad(&'static str),
}

const TRUNCATED: &str = "Compressed input was truncated.";
const JUNK: &str = "Junk found after end of compressed data.";
const INVALID: &str = "Invalid compressed data.";

/// Inflates a deflate-raw stream with zlib (what the browsers'
/// `DecompressionStream` runs, so the same streams are accepted and refused),
/// stopping one byte past `cap`. With `keep` the output is gathered, starting
/// from room for `hint` bytes (a part's declared size: honest parts never
/// grow); without it only the length is counted, through a fixed 64 KiB
/// buffer.
pub fn inflate_bounded(raw: &[u8], cap: u64, keep: bool, hint: usize) -> Inflated {
    let mut z = Inflate::new(false, 15);
    let hard = cap.saturating_add(1).min(usize::MAX as u64) as usize;
    // deflate cannot expand past 1032:1, so neither can the first guess
    let first = if keep {
        hint.saturating_add(1)
            .min(hard)
            .min(raw.len().saturating_mul(1032).saturating_add(64))
    } else {
        64 * 1024
    };
    // written by the inflater before it is read, so never zero-filled
    let mut out: Vec<u8> = Vec::with_capacity(first.max(1));
    loop {
        let in_pos = z.total_in() as usize;
        let before = z.total_out();
        let room = out.spare_capacity_mut();
        let room_len = room.len();
        let status = z.decompress_uninit(&raw[in_pos..], room, InflateFlush::NoFlush);
        let total = z.total_out();
        let wrote = (total - before) as usize;
        if keep {
            // SAFETY: the inflater initialised `wrote` bytes past the length
            unsafe { out.set_len(out.len() + wrote) };
        }
        if total > cap {
            return Inflated::Over;
        }
        let filled = wrote == room_len;
        match status {
            Ok(Status::StreamEnd) => {
                if z.total_in() as usize != raw.len() {
                    return Inflated::Bad(JUNK);
                }
                if !keep {
                    return Inflated::Done {
                        len: total,
                        data: Vec::new(),
                    };
                }
                return Inflated::Done {
                    len: total,
                    data: out,
                };
            }
            Ok(_) if filled => {
                if keep {
                    if out.len() >= hard {
                        return Inflated::Over;
                    }
                    let grown = out.len().saturating_mul(2).max(64 * 1024).min(hard);
                    out.reserve_exact(grown - out.len());
                }
            }
            // room left and nothing more to read: the stream stops short
            Ok(_)
                if z.total_in() as usize == raw.len()
                    || (wrote == 0 && z.total_in() as usize == in_pos) =>
            {
                return Inflated::Bad(TRUNCATED);
            }
            Ok(_) => {}
            Err(_) => return Inflated::Bad(INVALID),
        }
    }
}

fn under_declared(part: &Part) -> Fail {
    fail_part(UNDER_DECLARED, part, &[part.usize as f64])
}

/// A part's verified bytes (or only its verified length, when not `keep`).
fn verify_part(bytes: &[u8], part: &Part, keep: bool) -> Result<(u64, Vec<u8>), Fail> {
    let raw = &bytes[part.data_start..part.data_start + part.csize];
    if part.method == 0 {
        if raw.len() as u64 > part.usize {
            return Err(under_declared(part));
        }
        return Ok((
            raw.len() as u64,
            if keep { raw.to_vec() } else { Vec::new() },
        ));
    }
    if part.method != 8 {
        return Err(fail_part(METHOD, part, &[part.method as f64]));
    }
    match inflate_bounded(raw, part.usize, keep, part.usize as usize) {
        Inflated::Done { data, len } => Ok((len, data)),
        Inflated::Over => Err(under_declared(part)),
        Inflated::Bad(message) => Err(Fail {
            detail: message,
            ..fail_part(CANNOT_INFLATE, part, &[])
        }),
    }
}

fn check_count(parts: &[Part], limits: &Limits) -> Result<(), Fail> {
    if parts.len() as f64 > limits.max_parts {
        return Err(Fail {
            values: vec![parts.len() as f64, limits.max_parts],
            ..fail(TOO_MANY)
        });
    }
    Ok(())
}

fn check_declared(part: &Part, limits: &Limits) -> Result<(), Fail> {
    if part.usize as f64 > limits.max_part_bytes {
        return Err(fail_part(
            DECLARED_OVER,
            part,
            &[part.usize as f64, limits.max_part_bytes],
        ));
    }
    Ok(())
}

fn check_total(total: u64, limits: &Limits) -> Result<(), Fail> {
    if total as f64 > limits.max_total_bytes {
        return Err(Fail {
            values: vec![total as f64, limits.max_total_bytes],
            ..fail(TOTAL_OVER)
        });
    }
    Ok(())
}

/// `assertZipInflatesWithinLimits`: inflates every part, keeping nothing.
pub fn check_archive(bytes: &[u8], limits: &Limits) -> Result<(), Fail> {
    let parts = scan_parts(bytes)?;
    check_count(&parts, limits)?;
    let mut total: u64 = 0;
    for part in &parts {
        check_declared(part, limits)?;
        total += verify_part(bytes, part, false)?.0;
        check_total(total, limits)?;
    }
    Ok(())
}

// ---- entry points ------------------------------------------------------

fn limits(max_parts: f64, max_part_bytes: f64, max_total_bytes: f64) -> Limits {
    Limits {
        max_parts,
        max_part_bytes,
        max_total_bytes,
    }
}

/// # Safety
/// `ptr`/`len` come from `alloc`.
#[no_mangle]
pub unsafe extern "C" fn zip_check(
    ptr: *const u8,
    len: usize,
    max_parts: f64,
    max_part_bytes: f64,
    max_total_bytes: f64,
) -> u32 {
    let bytes = input(ptr, len);
    answer(
        check_archive(bytes, &limits(max_parts, max_part_bytes, max_total_bytes))
            .map(|_| Vec::new()),
    )
}

struct OpenArchive {
    bytes: &'static [u8],
    parts: Vec<Part>,
    limits: Limits,
    total: u64,
}

static OPEN: Slot<Option<OpenArchive>> = Slot::new(None);

/// `inflateZipWithinLimits`, part one: read the directory and check the
/// counts and declarations. The answer lists each part's raw name.
///
/// # Safety
/// `ptr`/`len` come from `alloc` and stay untouched until the instance is dropped.
#[no_mangle]
pub unsafe extern "C" fn zip_open(
    ptr: *const u8,
    len: usize,
    max_parts: f64,
    max_part_bytes: f64,
    max_total_bytes: f64,
) -> u32 {
    let bytes: &'static [u8] = input(ptr, len);
    let limits = limits(max_parts, max_part_bytes, max_total_bytes);
    let opened = scan_parts(bytes).and_then(|parts| {
        check_count(&parts, &limits)?;
        for part in &parts {
            check_declared(part, &limits)?;
        }
        Ok(parts)
    });
    answer(opened.map(|parts| {
        let mut out = Vec::new();
        put_u32(&mut out, parts.len() as u32);
        for part in &parts {
            put_bytes(&mut out, &part.raw_name);
        }
        // SAFETY: single-threaded, and no other borrow of the slot is alive
        unsafe {
            *OPEN.get() = Some(OpenArchive {
                bytes,
                parts,
                limits,
                total: 0,
            })
        };
        out
    }))
}

/// `inflateZipWithinLimits`, part two: one part's bytes, in directory order.
#[no_mangle]
pub extern "C" fn zip_part(index: usize) -> u32 {
    // the previous part's answer is no longer needed: freed before this one is made
    set_result(Vec::new());
    // SAFETY: single-threaded, and no other borrow of the slot is alive
    let open = unsafe { OPEN.get() };
    let answer = (|| {
        let open = open.as_mut().ok_or(fail(NOT_OPEN))?;
        let part = open.parts.get(index).ok_or(fail(NOT_OPEN))?;
        let (len, data) = verify_part(open.bytes, part, true)?;
        open.total += len;
        check_total(open.total, &open.limits)?;
        Ok(data)
    })();
    self::answer(answer)
}

/// `inflateRawWithinCap`: 0 with the bytes, 2 when over the cap or corrupt.
///
/// # Safety
/// `ptr`/`len` come from `alloc`.
#[no_mangle]
pub unsafe extern "C" fn inflate_raw_cap(ptr: *const u8, len: usize, cap: f64) -> u32 {
    let raw = input(ptr, len);
    match inflate_bounded(
        raw,
        cap as u64,
        true,
        raw.len().saturating_mul(4).max(64 * 1024),
    ) {
        Inflated::Done { data, .. } => {
            set_result(data);
            0
        }
        _ => {
            set_result(Vec::new());
            2
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    /// a stored (uncompressed) deflate block holding `data`
    fn stored(data: &[u8]) -> Vec<u8> {
        let mut out = vec![1];
        out.extend_from_slice(&(data.len() as u16).to_le_bytes());
        out.extend_from_slice(&(!(data.len() as u16)).to_le_bytes());
        out.extend_from_slice(data);
        out
    }

    #[test]
    fn inflates_within_the_cap_and_stops_past_it() {
        let raw = stored(b"hello world");
        match inflate_bounded(&raw, 11, true, 11) {
            Inflated::Done { data, len } => {
                assert_eq!(data, b"hello world");
                assert_eq!(len, 11);
            }
            _ => panic!("expected the stream"),
        }
        assert!(matches!(inflate_bounded(&raw, 10, true, 0), Inflated::Over));
        assert!(matches!(
            inflate_bounded(&raw, 10, false, 0),
            Inflated::Over
        ));
        assert!(matches!(
            inflate_bounded(&raw, 11, false, 0),
            Inflated::Done { len: 11, .. }
        ));
    }

    #[test]
    fn refuses_truncated_junk_and_invalid_streams() {
        let raw = stored(b"hello world");
        assert!(matches!(
            inflate_bounded(&raw[..raw.len() - 2], 100, true, 0),
            Inflated::Bad(TRUNCATED)
        ));
        let mut junk = raw.clone();
        junk.push(0);
        assert!(matches!(
            inflate_bounded(&junk, 100, true, 0),
            Inflated::Bad(JUNK)
        ));
        assert!(matches!(
            inflate_bounded(&[0xff, 0xff], 100, true, 0),
            Inflated::Bad(INVALID)
        ));
    }

    #[test]
    fn grows_the_output_past_its_first_guess() {
        let data: Vec<u8> = (0..200_000u32).map(|i| (i % 251) as u8).collect();
        let mut raw = Vec::new();
        for chunk in data.chunks(60_000) {
            raw.extend_from_slice(&stored(chunk)[1..]);
            raw.insert(raw.len() - chunk.len() - 4, 0);
        }
        // the last block is final
        let last = raw.len() - data.len() % 60_000 - 5;
        raw[last] = 1;
        match inflate_bounded(&raw, data.len() as u64, true, 1000) {
            Inflated::Done { data: out, .. } => assert_eq!(out, data),
            _ => panic!("expected the stream"),
        }
    }
}
