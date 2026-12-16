//! JavaScript's number semantics where the converter's output depends on
//! them: `Math.round` and `Number.prototype.toString` (the decimal form a
//! template literal writes), plus the math functions the geometry uses, all
//! on f64 as the TypeScript computed them.

use crate::prelude::*;
use core::fmt::Write;

/// `Math.round`: the nearest integer, halves toward +∞, -0 for (-0.5, 0).
pub fn round(x: f64) -> f64 {
    if !x.is_finite() || x == 0.0 {
        return x;
    }
    if x < 0.0 && x >= -0.5 {
        return -0.0;
    }
    let f = libm::floor(x);
    if x - f >= 0.5 {
        f + 1.0
    } else {
        f
    }
}

pub fn floor(x: f64) -> f64 {
    libm::floor(x)
}

/// `Math.sin` and `Math.cos` as the host's engine computes them. V8 takes
/// them from its copy of glibc's (not fdlibm's, as `libm` and V8's own
/// `atan2` are), which rounds differently now and then, so the host supplies
/// the values: an operation that needs one it was not given records the
/// argument and answers that it needs it (see `mod.rs`), and runs again with
/// it. Until then, and in native tests, `libm` stands in.
pub struct Trig {
    /// (argument bits, sin, cos), sorted by argument bits
    pub known: Vec<(u64, f64, f64)>,
    /// arguments asked for and not known, in the order asked
    pub missing: Vec<f64>,
}

#[cfg(target_arch = "wasm32")]
static TRIG: crate::abi::Slot<Trig> = crate::abi::Slot::new(Trig {
    known: Vec::new(),
    missing: Vec::new(),
});

/// Runs `f` on the operation's table (one per thread in native tests).
pub fn with_trig<R>(f: impl FnOnce(&mut Trig) -> R) -> R {
    #[cfg(target_arch = "wasm32")]
    {
        // SAFETY: the module is single-threaded and `f` does not reenter
        f(unsafe { TRIG.get() })
    }
    #[cfg(not(target_arch = "wasm32"))]
    {
        std::thread_local! {
            static TRIG: core::cell::RefCell<Trig> = const {
                core::cell::RefCell::new(Trig { known: Vec::new(), missing: Vec::new() })
            };
        }
        TRIG.with(|t| f(&mut t.borrow_mut()))
    }
}

fn engine_trig(x: f64) -> Option<(f64, f64)> {
    with_trig(
        |trig| match trig.known.binary_search_by_key(&x.to_bits(), |e| e.0) {
            Ok(at) => Some((trig.known[at].1, trig.known[at].2)),
            Err(_) => {
                if !trig.missing.iter().any(|m| m.to_bits() == x.to_bits()) {
                    trig.missing.push(x);
                }
                None
            }
        },
    )
}

pub fn sin(x: f64) -> f64 {
    engine_trig(x).map_or_else(|| libm::sin(x), |t| t.0)
}

pub fn cos(x: f64) -> f64 {
    engine_trig(x).map_or_else(|| libm::cos(x), |t| t.1)
}

pub fn atan2(y: f64, x: f64) -> f64 {
    libm::atan2(y, x)
}

/// `Math.min` / `Math.max` of two numbers (NaN wins, -0 below +0).
pub fn min(a: f64, b: f64) -> f64 {
    if a.is_nan() || b.is_nan() {
        return f64::NAN;
    }
    if a == b {
        return if a.is_sign_negative() { a } else { b };
    }
    if a < b {
        a
    } else {
        b
    }
}

pub fn max(a: f64, b: f64) -> f64 {
    if a.is_nan() || b.is_nan() {
        return f64::NAN;
    }
    if a == b {
        return if a.is_sign_positive() { a } else { b };
    }
    if a > b {
        a
    } else {
        b
    }
}

/// JavaScript's `%` on numbers (fmod: the sign of the dividend).
pub fn rem(a: f64, b: f64) -> f64 {
    libm::fmod(a, b)
}

/// `((x % 360) + 360) % 360`
pub fn wrap360(x: f64) -> f64 {
    rem(rem(x, 360.0) + 360.0, 360.0)
}

struct Sink<'a>(&'a mut Vec<u8>);

impl Write for Sink<'_> {
    fn write_str(&mut self, s: &str) -> core::fmt::Result {
        self.0.extend_from_slice(s.as_bytes());
        Ok(())
    }
}

/// `String(x)`; with `json`, a negative zero keeps its sign (`-0`), so that
/// `JSON.parse` gives back the very number.
pub fn write(out: &mut Vec<u8>, x: f64, json: bool) {
    if x.is_nan() {
        out.extend_from_slice(b"NaN");
        return;
    }
    if x.is_infinite() {
        out.extend_from_slice(if x > 0.0 { b"Infinity" } else { b"-Infinity" });
        return;
    }
    if x == 0.0 {
        out.extend_from_slice(if json && x.is_sign_negative() {
            b"-0"
        } else {
            b"0"
        });
        return;
    }
    if x.abs() < 9_007_199_254_740_992.0 && libm::trunc(x) == x {
        let _ = write!(Sink(out), "{}", x as i64);
        return;
    }
    // the shortest digits that read back as x, as Rust's `{:e}` gives them,
    // laid out the way Number::toString lays them out
    let mut sci = Vec::new();
    let _ = write!(Sink(&mut sci), "{:e}", x.abs());
    let e_at = sci.iter().position(|&c| c == b'e').unwrap_or(sci.len());
    let digits: Vec<u8> = sci[..e_at].iter().copied().filter(|&c| c != b'.').collect();
    let exp: i32 = core::str::from_utf8(&sci[e_at + 1..])
        .ok()
        .and_then(|s| s.parse().ok())
        .unwrap_or(0);
    if x < 0.0 {
        out.push(b'-');
    }
    let k = digits.len() as i32;
    let n = exp + 1;
    if k <= n && n <= 21 {
        out.extend_from_slice(&digits);
        for _ in 0..(n - k) {
            out.push(b'0');
        }
    } else if 0 < n && n <= 21 {
        out.extend_from_slice(&digits[..n as usize]);
        out.push(b'.');
        out.extend_from_slice(&digits[n as usize..]);
    } else if -6 < n && n <= 0 {
        out.extend_from_slice(b"0.");
        for _ in 0..(-n) {
            out.push(b'0');
        }
        out.extend_from_slice(&digits);
    } else {
        out.push(digits[0]);
        if k > 1 {
            out.push(b'.');
            out.extend_from_slice(&digits[1..]);
        }
        out.push(b'e');
        out.push(if n - 1 >= 0 { b'+' } else { b'-' });
        let _ = write!(Sink(out), "{}", (n - 1).abs());
    }
}

/// An unsigned integer in decimal.
pub fn write_u(out: &mut Vec<u8>, n: u64) {
    let _ = write!(Sink(out), "{}", n);
}

/// An unsigned integer in lowercase hex (`n.toString(16)`).
pub fn write_hex(out: &mut Vec<u8>, n: u64) {
    let _ = write!(Sink(out), "{:x}", n);
}

#[cfg(test)]
mod tests {
    use super::*;

    fn s(x: f64) -> String {
        let mut out = Vec::new();
        write(&mut out, x, false);
        String::from_utf8(out).unwrap()
    }

    #[test]
    fn rounds_like_math_round() {
        assert_eq!(round(2.5), 3.0);
        assert_eq!(round(-2.5), -2.0);
        assert!(round(-0.3).is_sign_negative());
        assert_eq!(round(0.49999999999999994), 0.0);
        assert_eq!(round(1.5e300), 1.5e300);
    }

    #[test]
    fn prints_like_number_to_string() {
        assert_eq!(s(0.1), "0.1");
        assert_eq!(s(1.0 / 3.0), "0.3333333333333333");
        assert_eq!(s(-0.0), "0");
        assert_eq!(s(123456.0), "123456");
        assert_eq!(s(1e21), "1e+21");
        assert_eq!(s(1.2345678901234568e20), "123456789012345680000");
        assert_eq!(s(1e-7), "1e-7");
        assert_eq!(s(0.000001), "0.000001");
        assert_eq!(s(-1.5e-10), "-1.5e-10");
        assert_eq!(s(9007199254740993.0), "9007199254740992");
        assert_eq!(s(f64::INFINITY), "Infinity");
        assert_eq!(s(57.6), "57.6");
    }
}
