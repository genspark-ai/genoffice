//! The inflating half of the browser's `node:zlib`
//! (packages/host/src/node-shims/zlib.ts): `inflateSync`, `inflateRawSync`,
//! `gunzipSync` and `unzipSync` on zlib-rs, run the way Node's sync calls run
//! zlib, so the same streams are accepted and refused with the same messages
//! and codes. (Deflate and crc32 stay in the shim: measured, they were no
//! faster here.)
//!
//! Node feeds the whole input with `Z_FINISH` and collects output in 16 KiB
//! chunks; after each call it reports zlib's error, if any, and only then
//! counts the chunk against `maxOutputLength`. Gunzip (and unzip on a gzip
//! stream) goes on to the next member while non-zero bytes follow one.

use crate::abi::{input, put_bytes, put_u32, set_result};
use crate::prelude::*;
use core::mem::MaybeUninit;
use zlib_rs::{Inflate, InflateError, InflateFlush, Status};

/// Node's output chunk (`zlib.constants.Z_DEFAULT_CHUNK`).
const CHUNK: usize = 16 * 1024;

#[derive(Clone, Copy, PartialEq, Debug)]
pub enum Mode {
    Inflate,
    InflateRaw,
    Gunzip,
    Unzip,
}

impl Mode {
    fn from(n: u32) -> Mode {
        match n {
            0 => Mode::Inflate,
            1 => Mode::InflateRaw,
            2 => Mode::Gunzip,
            _ => Mode::Unzip,
        }
    }
}

/// Why an inflate stopped: zlib's error number and message, as Node reports
/// them, or the output passing the cap.
#[derive(Debug, PartialEq)]
pub enum Failure {
    Zlib { errno: i32, message: &'static str },
    TooLarge,
}

fn inflater(mode: Mode) -> Inflate {
    match mode {
        Mode::Inflate => Inflate::new(true, 15),
        Mode::InflateRaw => Inflate::new(false, 15),
        Mode::Gunzip => Inflate::new(true, 16 + 15),
        Mode::Unzip => Inflate::new(true, 32 + 15),
    }
}

/// zlib's return code for one call.
fn code(result: &Result<Status, InflateError>) -> i32 {
    match result {
        Ok(Status::Ok) => 0,
        Ok(Status::StreamEnd) => 1,
        Ok(Status::BufError) => -5,
        Err(InflateError::NeedDict { .. }) => 2,
        Err(InflateError::StreamError) => -2,
        Err(InflateError::DataError) => -3,
        Err(InflateError::MemError) => -4,
    }
}

/// Inflates `data` as Node's `inflateSync` / `inflateRawSync` / `gunzipSync`
/// / `unzipSync` do, failing once more than `cap` bytes come out.
pub fn inflate_node(data: &[u8], mode: Mode, cap: u64) -> Result<Vec<u8>, Failure> {
    let mut z = inflater(mode);
    // unzip turns into gunzip (members and all) when the input starts 1f 8b
    let members = mode == Mode::Gunzip
        || (mode == Mode::Unzip && data.len() >= 2 && data[0] == 0x1f && data[1] == 0x8b);
    let mut out: Vec<u8> = Vec::new();
    let mut at = 0usize;
    loop {
        // one of Node's writeSync calls: CHUNK bytes of room
        out.reserve(CHUNK);
        let start = out.len();
        let room: &mut [MaybeUninit<u8>] = &mut out.spare_capacity_mut()[..CHUNK];
        let mut filled = 0usize;
        let mut result;
        loop {
            let before_in = z.total_in();
            let before_out = z.total_out();
            result = z.decompress_uninit(&data[at..], &mut room[filled..], InflateFlush::Finish);
            at += (z.total_in() - before_in) as usize;
            filled += (z.total_out() - before_out) as usize;
            // more bytes after a gzip member: perhaps the next member
            if members
                && matches!(result, Ok(Status::StreamEnd))
                && at < data.len()
                && data[at] != 0
            {
                z = inflater(mode);
                continue;
            }
            break;
        }
        // SAFETY: the inflater initialised `filled` bytes of the spare room
        unsafe { out.set_len(start + filled) };
        let errno = code(&result);
        let room_left = CHUNK - filled;
        match errno {
            0 | -5 if room_left != 0 => {
                return Err(Failure::Zlib {
                    errno,
                    message: z.error_message().unwrap_or("unexpected end of file"),
                })
            }
            0 | -5 | 1 => {}
            2 => {
                return Err(Failure::Zlib {
                    errno,
                    message: "Missing dictionary",
                })
            }
            _ => {
                return Err(Failure::Zlib {
                    errno,
                    message: z.error_message().unwrap_or("Zlib error"),
                })
            }
        }
        if out.len() as u64 > cap {
            return Err(Failure::TooLarge);
        }
        if room_left != 0 {
            return Ok(out);
        }
    }
}

/// Status 0 with the bytes; 1 with an i32 errno and the message; 3 when the
/// output passes the cap.
///
/// # Safety
/// `ptr`/`len` come from `alloc`.
#[no_mangle]
pub unsafe extern "C" fn node_inflate(ptr: *const u8, len: usize, mode: u32, cap: f64) -> u32 {
    let data = input(ptr, len);
    match inflate_node(data, Mode::from(mode), cap as u64) {
        Ok(bytes) => {
            set_result(bytes);
            0
        }
        Err(Failure::Zlib { errno, message }) => {
            let mut out = Vec::new();
            put_u32(&mut out, errno as u32);
            put_bytes(&mut out, message.as_bytes());
            set_result(out);
            1
        }
        Err(Failure::TooLarge) => {
            set_result(Vec::new());
            3
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    /// a stream to inflate: raw deflate, zlib or gzip, as `mode` names it
    fn deflate_node(data: &[u8], mode: Mode, level: i32) -> Vec<u8> {
        let window_bits = match mode {
            Mode::InflateRaw => -15,
            Mode::Gunzip => 16 + 15,
            _ => 15,
        };
        let config = zlib_rs::DeflateConfig {
            level,
            window_bits,
            ..zlib_rs::DeflateConfig::default()
        };
        let mut out = vec![0u8; zlib_rs::compress_bound(data.len()) + 32];
        let len = zlib_rs::compress_slice(&mut out, data, config).0.len();
        out.truncate(len);
        out
    }

    #[test]
    fn round_trips_every_wrapper() {
        let text: Vec<u8> = b"hello browser zlib ".repeat(5000);
        for mode in [Mode::Inflate, Mode::InflateRaw, Mode::Gunzip] {
            let packed = deflate_node(&text, mode, 6);
            assert_eq!(inflate_node(&packed, mode, u64::MAX).unwrap(), text);
            if mode != Mode::InflateRaw {
                assert_eq!(inflate_node(&packed, Mode::Unzip, u64::MAX).unwrap(), text);
            }
        }
    }

    #[test]
    fn reports_what_node_reports() {
        let z = deflate_node(b"abc", Mode::Inflate, 6);
        assert_eq!(
            inflate_node(&z[..5], Mode::Inflate, u64::MAX),
            Err(Failure::Zlib {
                errno: -5,
                message: "unexpected end of file"
            })
        );
        assert_eq!(
            inflate_node(&[1, 2, 3, 4], Mode::Inflate, u64::MAX),
            Err(Failure::Zlib {
                errno: -3,
                message: "incorrect header check"
            })
        );
        assert_eq!(
            inflate_node(b"", Mode::InflateRaw, u64::MAX),
            Err(Failure::Zlib {
                errno: -5,
                message: "unexpected end of file"
            })
        );
        let big = deflate_node(&[97u8; 100_000], Mode::Inflate, 6);
        assert_eq!(
            inflate_node(&big, Mode::Inflate, 100_000).unwrap().len(),
            100_000
        );
        assert_eq!(
            inflate_node(&big, Mode::Inflate, 99_999),
            Err(Failure::TooLarge)
        );
    }

    #[test]
    fn gunzips_members_and_allows_zero_padding() {
        let gz = deflate_node(b"abc", Mode::Gunzip, 6);
        let mut two = gz.clone();
        two.extend_from_slice(&gz);
        assert_eq!(
            inflate_node(&two, Mode::Gunzip, u64::MAX).unwrap(),
            b"abcabc"
        );
        let mut padded = gz.clone();
        padded.extend_from_slice(&[0, 0, 0]);
        assert_eq!(
            inflate_node(&padded, Mode::Gunzip, u64::MAX).unwrap(),
            b"abc"
        );
        let mut junk = gz;
        junk.push(1);
        assert!(inflate_node(&junk, Mode::Gunzip, u64::MAX).is_err());
    }
}
