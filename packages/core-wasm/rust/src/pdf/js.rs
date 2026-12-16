//! JavaScript number semantics the TypeScript analyzers rely on, reproduced
//! bit for bit: `Math.min` / `Math.max` (NaN wins, -0 < +0), V8's
//! `Math.hypot`, `Math.floor`, the geometry helpers of `src/geometry.ts`, the
//! `median` of that file (finite values only, stable sort), and
//! `Number.prototype.toFixed(1)` with its `Number()` round trip.

use crate::prelude::*;

/// `Math.max(a, b)`
#[inline]
pub fn max(a: f64, b: f64) -> f64 {
    if a.is_nan() || b.is_nan() {
        return f64::NAN;
    }
    if a == b {
        // +0 beats -0
        return if a.is_sign_negative() { b } else { a };
    }
    if a > b {
        a
    } else {
        b
    }
}

/// `Math.min(a, b)`
#[inline]
pub fn min(a: f64, b: f64) -> f64 {
    if a.is_nan() || b.is_nan() {
        return f64::NAN;
    }
    if a == b {
        // -0 beats +0
        return if a.is_sign_negative() { a } else { b };
    }
    if a < b {
        a
    } else {
        b
    }
}

#[inline]
pub fn abs(x: f64) -> f64 {
    f64::from_bits(x.to_bits() & !(1u64 << 63))
}

#[inline]
pub fn floor(x: f64) -> f64 {
    libm::floor(x)
}

#[inline]
pub fn sqrt(x: f64) -> f64 {
    // correctly rounded, like every IEEE square root
    libm::sqrt(x)
}

/// JS truthiness of a number (`x || fallback`)
#[inline]
pub fn truthy(x: f64) -> bool {
    !(x == 0.0 || x.is_nan())
}

/// V8's `Math.hypot(x, y)` (builtins/math.tq): normalised by the larger
/// magnitude, Kahan-summed, `sqrt(sum) * max`.
pub fn hypot(x: f64, y: f64) -> f64 {
    let vals = [x, y];
    let mut abs_vals = [0.0f64; 2];
    let mut nan = false;
    let mut m = 0.0f64;
    for (i, v) in vals.iter().enumerate() {
        if v.is_nan() {
            nan = true;
        } else {
            let a = abs(*v);
            abs_vals[i] = a;
            if a > m {
                m = a;
            }
        }
    }
    if m == f64::INFINITY {
        return f64::INFINITY;
    } else if nan {
        return f64::NAN;
    } else if m == 0.0 {
        return 0.0;
    }
    let mut sum = 0.0f64;
    let mut compensation = 0.0f64;
    for a in abs_vals {
        let n = a / m;
        let summand = n * n - compensation;
        let preliminary = sum + summand;
        compensation = (preliminary - sum) - summand;
        sum = preliminary;
    }
    sqrt(sum) * m
}

#[derive(Clone, Copy, Debug, PartialEq)]
pub struct Rect {
    pub x0: f64,
    pub y0: f64,
    pub x1: f64,
    pub y1: f64,
}

impl Rect {
    #[inline]
    pub fn union(&self, b: &Rect) -> Rect {
        Rect {
            x0: min(self.x0, b.x0),
            y0: min(self.y0, b.y0),
            x1: max(self.x1, b.x1),
            y1: max(self.y1, b.y1),
        }
    }
    #[inline]
    pub fn width(&self) -> f64 {
        self.x1 - self.x0
    }
    #[inline]
    pub fn height(&self) -> f64 {
        self.y1 - self.y0
    }
    #[inline]
    pub fn area(&self) -> f64 {
        max(0.0, self.width()) * max(0.0, self.height())
    }
    #[inline]
    pub fn center_x(&self) -> f64 {
        (self.x0 + self.x1) / 2.0
    }
    #[inline]
    pub fn center_y(&self) -> f64 {
        (self.y0 + self.y1) / 2.0
    }
}

/// `intersectArea(a, b)`
pub fn intersect_area(a: &Rect, b: &Rect) -> f64 {
    let w = min(a.x1, b.x1) - max(a.x0, b.x0);
    let h = min(a.y1, b.y1) - max(a.y0, b.y0);
    if w > 0.0 && h > 0.0 {
        w * h
    } else {
        0.0
    }
}

/// `overlapRatio(a, b)`
pub fn overlap_ratio(a: &Rect, b: &Rect) -> f64 {
    let area = a.area();
    if area > 0.0 {
        intersect_area(a, b) / area
    } else {
        0.0
    }
}

/// `verticalOverlapRatio(a, b)`
pub fn vertical_overlap_ratio(a: &Rect, b: &Rect) -> f64 {
    let overlap = min(a.y1, b.y1) - max(a.y0, b.y0);
    let min_h = min(a.height(), b.height());
    if min_h > 0.0 {
        max(0.0, overlap) / min_h
    } else {
        0.0
    }
}

/// `[...xs].sort((a, b) => key(a) - key(b))`: a stable sort whose comparator
/// treats a NaN difference (only ±Infinity against itself here: callers
/// refuse NaN inputs) as "not less", which is what V8 does.
pub fn sort_by_key_js<T, F: Fn(&T) -> f64>(items: &mut [T], key: F) {
    items.sort_by(|a, b| {
        let d = key(a) - key(b);
        if d < 0.0 {
            core::cmp::Ordering::Less
        } else if d > 0.0 {
            core::cmp::Ordering::Greater
        } else {
            core::cmp::Ordering::Equal
        }
    });
}

/// `median(values)` of src/geometry.ts: finite values only, 0 when none.
pub fn median(values: &mut Vec<f64>) -> f64 {
    values.retain(|v| v.is_finite());
    if values.is_empty() {
        return 0.0;
    }
    sort_by_key_js(values, |v| *v);
    let mid = values.len() / 2;
    if values.len() % 2 == 1 {
        values[mid]
    } else {
        (values[mid - 1] + values[mid]) / 2.0
    }
}

/// `median` over an iterator (allocates a scratch vector).
pub fn median_of<I: Iterator<Item = f64>>(it: I) -> f64 {
    let mut v: Vec<f64> = it.collect();
    median(&mut v)
}

/// The identity of `x.toFixed(1)` as a string, plus `Number()` of it.
#[derive(Clone, Copy, PartialEq, Eq, PartialOrd, Ord, Debug)]
pub enum Fixed1 {
    /// |x| < 1e21: sign ("-" when x < 0) and n, the string being `n/10 "." n%10`
    Num(bool, u128),
    /// |x| >= 1e21 (or infinite): `String(x)`, one string per value
    Big(u64),
}

/// `x.toFixed(1)` and `Number(x.toFixed(1))` for a non-NaN x; None where
/// the second would need a full decimal parser (|x| from 2^53/10 up to 1e21,
/// no font size a real document has: the host runs the TypeScript there).
pub fn to_fixed1(x: f64) -> Option<(Fixed1, f64)> {
    if !(abs(x) < 1e21) {
        // String(x), and Number() of it is x again
        return Some((Fixed1::Big(x.to_bits()), x));
    }
    let neg = x < 0.0;
    let bits = abs(x).to_bits();
    let exp = ((bits >> 52) & 0x7ff) as i32;
    let frac = bits & ((1u64 << 52) - 1);
    let (m, e) = if exp == 0 {
        (frac, -1074)
    } else {
        (frac | (1u64 << 52), exp - 1075)
    };
    // n = round(10 * |x|), ties to the larger n
    let num = 10u128 * m as u128;
    let n: u128 = if e >= 0 {
        num << e
    } else {
        let k = (-e) as u32;
        if k > 100 {
            0
        } else {
            let q = num >> k;
            let r = num & ((1u128 << k) - 1);
            if r * 2 >= (1u128 << k) {
                q + 1
            } else {
                q
            }
        }
    };
    if n >= 1u128 << 53 {
        return None;
    }
    // Number("…") of the decimal string is the double nearest n / 10: with n
    // exact in an f64, one correctly rounded division gives exactly that
    let magnitude = n as f64 / 10.0;
    Some((
        Fixed1::Num(neg, n),
        if neg { -magnitude } else { magnitude },
    ))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn fixed1() {
        let f = |x: f64| to_fixed1(x).unwrap();
        assert_eq!(f(12.25).1, 12.3);
        assert_eq!(f(0.25).0, Fixed1::Num(false, 3));
        assert_eq!(f(-0.01).0, Fixed1::Num(true, 0));
        assert!(f(-0.01).1.is_sign_negative());
        assert_eq!(f(-0.0).0, Fixed1::Num(false, 0));
        assert_eq!(f(10.5).1, 10.5);
        assert_eq!(f(1.05).0, Fixed1::Num(false, 11)); // 1.05 is 1.0500000000000000444
        assert!(to_fixed1(1e15).is_none());
    }

    #[test]
    fn minmax() {
        assert!(max(-0.0, 0.0).is_sign_positive());
        assert!(min(0.0, -0.0).is_sign_negative());
        assert!(max(f64::NAN, 1.0).is_nan());
    }
}

/// Checks against vectors written by V8 (`PDF_JS_VECTORS=<file>`; skipped without).
#[cfg(test)]
mod v8_vectors {
    use super::*;
    extern crate std;
    use std::string::ToString;

    #[test]
    fn matches_v8() {
        let Ok(path) = std::env::var("PDF_JS_VECTORS") else {
            return;
        };
        let text = std::fs::read_to_string(path).unwrap();
        let mut checked = 0;
        for line in text.lines() {
            let f: Vec<&str> = line.split(' ').collect();
            let num = |s: &str| f64::from_bits(u64::from_str_radix(s, 16).unwrap());
            match f[0] {
                "h" => {
                    let got = hypot(num(f[1]), num(f[2]));
                    assert_eq!(got.to_bits(), num(f[3]).to_bits(), "hypot {line}");
                }
                "t" => {
                    let x = num(f[1]);
                    let Some((key, declared)) = to_fixed1(x) else {
                        // declined: the host runs the TypeScript
                        assert!(abs(x) >= 9.0e14 && abs(x) < 1e21, "declined {line}");
                        continue;
                    };
                    let s = f[2];
                    let expect_key = if abs(x) < 1e21 {
                        let neg = s.starts_with('-');
                        let digits: std::string::String =
                            s.chars().filter(|c| c.is_ascii_digit()).collect();
                        Fixed1::Num(neg, digits.parse::<u128>().unwrap())
                    } else {
                        Fixed1::Big(x.to_bits())
                    };
                    assert_eq!(key, expect_key, "toFixed {line}");
                    assert_eq!(declared.to_bits(), num(f[3]).to_bits(), "Number {line}");
                }
                _ => {}
            }
            checked += 1;
        }
        std::println!("{} vectors", checked.to_string());
    }
}
