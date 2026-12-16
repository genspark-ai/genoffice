//! `dedupeDoubleDrawnChars` then `calibrateFontSizes` (analyze/chars.ts) over
//! a page's extracted chars. The answer is the surviving indices and, per
//! survivor whose calibration key matched, the font size to assign.

use super::js::{self, Fixed1, Rect};
use crate::prelude::*;
use alloc::collections::BTreeMap;

pub const STRIDE: usize = 11;

const F_GENERATED: u32 = 1;
const F_BLANK: u32 = 2; // text.trim() === ''
const F_OBJ: u32 = 4; // textObjId !== undefined

#[derive(Clone, Copy)]
struct PCh {
    bx: Rect,
    loose_y0: f64,
    loose_y1: f64,
    fs: f64,
    code: f64,
    flags: u32,
    obj: f64,
    fam: u32,
}

const DOUBLE_DRAW_MAX_DIST_RATIO: f64 = 0.3;
const DOUBLE_DRAW_MIN_SIZE_RATIO: f64 = 0.8;
const DOUBLE_DRAW_MAX_SIZE_RATIO: f64 = 1.25;
const DOUBLE_DRAW_MIN_BOX_OVERLAP: f64 = 0.5;
const LIGATURE_BOX_EPSILON: f64 = 0.05;
const CALIBRATE_MIN_RATIO: f64 = 0.3;
const CALIBRATE_MAX_RATIO: f64 = 0.9;

fn is_ligature_expansion_pair(ia: usize, ib: usize, a: &PCh, b: &PCh) -> bool {
    if ia.abs_diff(ib) != 1 {
        return false;
    }
    if a.flags & F_OBJ != 0 && b.flags & F_OBJ != 0 && a.obj != b.obj {
        return false;
    }
    js::abs(a.bx.x0 - b.bx.x0) <= LIGATURE_BOX_EPSILON
        && js::abs(a.bx.x1 - b.bx.x1) <= LIGATURE_BOX_EPSILON
        && js::abs(a.bx.y0 - b.bx.y0) <= LIGATURE_BOX_EPSILON
        && js::abs(a.bx.y1 - b.bx.y1) <= LIGATURE_BOX_EPSILON
}

/// The string a JS number becomes inside a template literal, as a map key:
/// equal numbers (-0 and +0 included) share it. Inputs are never NaN.
fn num_key(x: f64) -> u64 {
    if x == 0.0 {
        0
    } else {
        x.to_bits()
    }
}

/// Sorted-key identity of a JS code value (`Map` keys compare with SameValueZero).
fn code_key(x: f64) -> u64 {
    num_key(x)
}

fn dedupe(chars: &[PCh]) -> Vec<bool> {
    let n = chars.len();
    let mut dropped = vec![false; n];
    // byCode, in first-seen order
    let mut order: Vec<u64> = Vec::new();
    let mut by_code: BTreeMap<u64, Vec<usize>> = BTreeMap::new();
    for (i, c) in chars.iter().enumerate() {
        if c.flags & F_GENERATED != 0 || c.flags & F_BLANK != 0 {
            continue;
        }
        let k = code_key(c.code);
        by_code
            .entry(k)
            .or_insert_with(|| {
                order.push(k);
                Vec::new()
            })
            .push(i);
    }
    for k in order {
        let list = &by_code[&k];
        if list.len() < 2 {
            continue;
        }
        let mut max_size = 1.0f64;
        for &index in list {
            max_size = js::max(max_size, js::max(chars[index].fs, 1.0));
        }
        let cell_size = DOUBLE_DRAW_MAX_DIST_RATIO * max_size;
        let mut buckets: BTreeMap<(u64, u64), Vec<usize>> = BTreeMap::new();
        let mut centers: Vec<(f64, f64)> = Vec::with_capacity(list.len());
        for (position, &index) in list.iter().enumerate() {
            let cx = chars[index].bx.center_x();
            let cy = chars[index].bx.center_y();
            let key = (
                num_key(js::floor(cx / cell_size)),
                num_key(js::floor(cy / cell_size)),
            );
            buckets.entry(key).or_default().push(position);
            centers.push((cx, cy));
        }
        let mut candidates: Vec<usize> = Vec::new();
        for a in 0..list.len() {
            let ia = list[a];
            if dropped[ia] {
                continue;
            }
            let ca = &chars[ia];
            let (ax, ay) = centers[a];
            let cell_x = js::floor(ax / cell_size);
            let cell_y = js::floor(ay / cell_size);
            candidates.clear();
            for dx in -1i32..=1 {
                for dy in -1i32..=1 {
                    let key = (num_key(cell_x + dx as f64), num_key(cell_y + dy as f64));
                    if let Some(bucket) = buckets.get(&key) {
                        for &position in bucket {
                            if position > a {
                                candidates.push(position);
                            }
                        }
                    }
                }
            }
            candidates.sort_unstable();
            candidates.dedup();
            for &b in candidates.iter() {
                let ib = list[b];
                if dropped[ib] {
                    continue;
                }
                let cb = &chars[ib];
                let size_a = js::max(ca.fs, 1.0);
                let size_b = js::max(cb.fs, 1.0);
                let ratio = size_b / size_a;
                if ratio < DOUBLE_DRAW_MIN_SIZE_RATIO || ratio > DOUBLE_DRAW_MAX_SIZE_RATIO {
                    continue;
                }
                let ddx = ax - centers[b].0;
                let ddy = ay - centers[b].1;
                if js::hypot(ddx, ddy) >= DOUBLE_DRAW_MAX_DIST_RATIO * js::max(size_a, size_b) {
                    continue;
                }
                if js::overlap_ratio(&ca.bx, &cb.bx) < DOUBLE_DRAW_MIN_BOX_OVERLAP {
                    continue;
                }
                if is_ligature_expansion_pair(ia, ib, ca, cb) {
                    continue;
                }
                if size_a > size_b * 1.01 {
                    dropped[ib] = true;
                } else {
                    dropped[ia] = true;
                }
                if dropped[ia] {
                    break;
                }
            }
        }
    }
    dropped
}

/// per kept char: Some(size) when calibration assigns it; None (the host
/// runs the TypeScript) when a font size is out of `to_fixed1`'s range
fn calibrate(chars: &[PCh]) -> Option<Vec<Option<f64>>> {
    let mut keys: Vec<(u32, Fixed1, f64)> = Vec::with_capacity(chars.len());
    for c in chars {
        let (k, declared) = js::to_fixed1(c.fs)?;
        keys.push((c.fam, k, declared));
    }
    let mut order: Vec<(u32, Fixed1)> = Vec::new();
    let mut groups: BTreeMap<(u32, Fixed1), (f64, Vec<f64>)> = BTreeMap::new();
    for (c, key) in chars.iter().zip(keys.iter()) {
        if c.fs <= 0.0 || c.flags & F_BLANK != 0 {
            continue;
        }
        let loose_h = c.loose_y1 - c.loose_y0;
        if loose_h <= 0.0 {
            continue;
        }
        let k = (key.0, key.1);
        groups
            .entry(k)
            .or_insert_with(|| {
                order.push(k);
                (key.2, Vec::new())
            })
            .1
            .push(loose_h);
    }
    let mut corrected: BTreeMap<(u32, Fixed1), f64> = BTreeMap::new();
    for k in order {
        let (declared, heights) = groups.get_mut(&k).unwrap();
        let effective = js::median(heights);
        let ratio = effective / *declared;
        if ratio >= CALIBRATE_MIN_RATIO && ratio <= CALIBRATE_MAX_RATIO {
            corrected.insert(k, effective);
        }
    }
    if corrected.is_empty() {
        return Some(vec![None; chars.len()]);
    }
    Some(
        keys.iter()
            .map(|key| corrected.get(&(key.0, key.1)).copied())
            .collect(),
    )
}

/// Answer: [kept count, kept indices…, assignment count, (kept position, size)…]
pub fn prepare(input: &[f64], n: usize) -> Option<Vec<f64>> {
    if input.len() < n * STRIDE {
        return None;
    }
    let mut chars = Vec::with_capacity(n);
    for i in 0..n {
        let r = &input[i * STRIDE..(i + 1) * STRIDE];
        if r.iter().any(|v| v.is_nan()) {
            return None;
        }
        chars.push(PCh {
            bx: Rect {
                x0: r[0],
                y0: r[1],
                x1: r[2],
                y1: r[3],
            },
            loose_y0: r[4],
            loose_y1: r[5],
            fs: r[6],
            code: r[7],
            flags: r[8] as u32,
            obj: r[9],
            fam: r[10] as u32,
        });
    }
    let dropped = dedupe(&chars);
    let kept_idx: Vec<usize> = (0..n).filter(|&i| !dropped[i]).collect();
    let kept: Vec<PCh> = kept_idx.iter().map(|&i| chars[i]).collect();
    let sizes = calibrate(&kept)?;
    let mut out = Vec::with_capacity(kept_idx.len() * 3 + 2);
    out.push(kept_idx.len() as f64);
    for &i in &kept_idx {
        out.push(i as f64);
    }
    let at = out.len();
    out.push(0.0);
    let mut count = 0usize;
    for (pos, s) in sizes.iter().enumerate() {
        if let Some(size) = s {
            out.push(pos as f64);
            out.push(*size);
            count += 1;
        }
    }
    out[at] = count as f64;
    Some(out)
}
