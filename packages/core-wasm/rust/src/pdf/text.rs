//! The text path of `packages/pdf2docx/src/analyze`, ported line for line:
//! `groupIntoLines` / `finalizeLine` (lines.ts), `groupIntoWords` and its
//! helpers (words.ts), `buildSpans` (spans.ts) and `splitIntoUnits` /
//! `makeUnit` (units.ts). Strings never cross: chars arrive as numbers with
//! their string fields interned by the host, and the answers name chars by
//! index so the host rebuilds the same objects the TypeScript would.

use super::js::{self, Rect};
use crate::prelude::*;

/// one input char, read in place from the host's records: 23 f64, the
/// integer fields (flags, script and interned string ids) as exact integers
#[derive(Clone, Copy)]
#[repr(C)]
pub struct Ch {
    pub bx: Rect,
    pub loose: Rect,
    pub ox: f64,
    pub oy: f64,
    pub fs: f64,
    pub hscale: f64,
    pub code: f64,
    pub flags: f64,
    pub script: f64,
    pub fam: f64,
    pub color: f64,
    pub highlight: f64,
    pub href: f64,
    pub italic: f64,
    pub invisible: f64,
    pub underline: f64,
    pub strike: f64,
}

impl Ch {
    #[inline]
    pub fn has(&self, flag: u32) -> bool {
        (self.flags as u32) & flag != 0
    }
}

pub const STRIDE: usize = 23;
const _: () = assert!(core::mem::size_of::<Ch>() == STRIDE * 8);

pub const F_GENERATED: u32 = 1;
pub const F_HYPHEN: u32 = 2;
pub const F_TEXT: u32 = 4;
pub const F_NOTEREF: u32 = 8;
pub const F_BOLD: u32 = 16;

// script ids (the host maps its strings onto these; others get ids >= 8)
pub const S_COMMON: f64 = 0.0;
pub const S_CJK: f64 = 2.0;
pub const S_HANGUL: f64 = 3.0;
pub const S_KANA: f64 = 4.0;
pub const S_THAI: f64 = 5.0;

/// The records as chars, without copying; None when any number is NaN (the
/// host then runs the TypeScript, whose comparators and Math calls NaN would
/// make order-dependent).
pub fn decode(input: &[f64], n: usize) -> Option<&[Ch]> {
    if input.len() < n * STRIDE || input[..n * STRIDE].iter().any(|v| v.is_nan()) {
        return None;
    }
    // Ch is 23 f64 with C layout, and f64 alignment
    Some(unsafe { core::slice::from_raw_parts(input.as_ptr() as *const Ch, n) })
}

/// Runs `f` and hands back the heap it allocated: only for results that own
/// no heap memory, with nothing allocated by `f` used afterwards.
#[inline]
pub fn scratch<R: Copy>(f: impl FnOnce() -> R) -> R {
    #[cfg(target_arch = "wasm32")]
    {
        let mark = crate::heap::mark();
        let r = f();
        unsafe { crate::heap::release_to(mark) };
        r
    }
    #[cfg(not(target_arch = "wasm32"))]
    {
        f()
    }
}

#[inline]
pub fn is_space_code(code: f64) -> bool {
    code == 32.0 || code == 160.0 || code == 9.0 || code == 12288.0
}

#[inline]
fn is_visible(c: &Ch) -> bool {
    !is_space_code(c.code) && c.code > 31.0
}

#[inline]
fn is_no_space_script(s: f64) -> bool {
    s == S_CJK || s == S_KANA || s == S_THAI
}

#[inline]
fn is_east_asian_script(s: f64) -> bool {
    s == S_CJK || s == S_KANA || s == S_HANGUL
}

/// a box that is either one char's own box object (index) or a new one
#[derive(Clone, Copy)]
pub struct BoxOut {
    pub shared: Option<u32>,
    pub r: Rect,
}

/// `items.map(c => c.box).reduce(rectUnion)` over a non-empty list
fn union_of(chars: &[Ch], idx: &[u32]) -> BoxOut {
    let first = idx[0];
    if idx.len() == 1 {
        return BoxOut {
            shared: Some(first),
            r: chars[first as usize].bx,
        };
    }
    let mut r = chars[first as usize].bx;
    for &i in &idx[1..] {
        r = r.union(&chars[i as usize].bx);
    }
    BoxOut { shared: None, r }
}

// ── lines.ts ──

const BASELINE_TOL_RATIO: f64 = 0.45;
const X_REGRESSION_EMS: f64 = 1.5;
const HYPHEN_MARKER: f64 = 2.0;

pub struct RawLine {
    pub chars: Vec<u32>,
    pub baseline: f64,
    pub bx: BoxOut,
    pub ends_with_hyphen: bool,
}

struct OpenLine {
    chars: Vec<u32>,
    baseline: f64,
    bx: Option<Rect>,
    last_visible: Option<u32>,
}

fn finalize_line(chars: &[Ch], open: OpenLine) -> Option<RawLine> {
    let summary = scratch(|| {
        let visible: Vec<u32> = open
            .chars
            .iter()
            .copied()
            .filter(|&i| is_visible(&chars[i as usize]))
            .collect();
        if visible.is_empty() {
            return None;
        }
        let bx = union_of(chars, &visible);
        let baseline = js::median_of(visible.iter().map(|&i| chars[i as usize].oy));
        Some((bx, baseline))
    });
    let (bx, baseline) = summary?;
    let mut last: Option<&Ch> = None;
    for &i in open.chars.iter().rev() {
        let c = &chars[i as usize];
        if is_visible(c) || c.code == HYPHEN_MARKER || c.has(F_HYPHEN) {
            last = Some(c);
            break;
        }
    }
    Some(RawLine {
        chars: open.chars,
        baseline,
        bx,
        ends_with_hyphen: match last {
            Some(c) => c.has(F_HYPHEN) || c.code == HYPHEN_MARKER,
            None => false,
        },
    })
}

fn on_baseline(chars: &[Ch], open: &OpenLine, c: &Ch) -> bool {
    let Some(a) = open.last_visible else {
        return true;
    };
    let anchor = &chars[a as usize];
    let tol = BASELINE_TOL_RATIO * js::max(js::max(c.fs, anchor.fs), 1.0);
    js::abs(c.oy - anchor.oy) <= tol || js::abs(c.oy - open.baseline) <= tol
}

fn same_line(chars: &[Ch], open: &OpenLine, c: &Ch) -> bool {
    let Some(a) = open.last_visible else {
        return true;
    };
    let anchor = &chars[a as usize];
    let overlaps = match &open.bx {
        Some(b) => c.bx.area() > 0.0 && js::vertical_overlap_ratio(&c.bx, b) >= 0.5,
        None => false,
    };
    if !on_baseline(chars, open, c) && !overlaps {
        return false;
    }
    c.ox >= anchor.ox - X_REGRESSION_EMS * js::max(js::max(c.fs, anchor.fs), 1.0)
}

/// `groupIntoLines` over chars[idx] (already clustered by the host)
pub fn group_into_lines(chars: &[Ch], idx: &[u32]) -> Vec<RawLine> {
    let mut lines = Vec::new();
    let mut open: Option<OpenLine> = None;
    let mut pending_break = false;
    let mut pending_generated = false;
    for &i in idx {
        let c = &chars[i as usize];
        if c.code <= 0.0 {
            continue;
        }
        if c.code == 10.0 || c.code == 13.0 {
            if c.has(F_GENERATED) {
                pending_generated = true;
            } else {
                pending_break = true;
            }
            continue;
        }
        if open.is_none() && is_space_code(c.code) {
            continue;
        }
        let visible = is_visible(c);
        if let Some(o) = &open {
            let flush = if visible {
                let generated_holds = pending_generated && !on_baseline(chars, o, c);
                pending_break || generated_holds || !same_line(chars, o, c)
            } else {
                pending_break
            };
            if flush {
                if let Some(line) = finalize_line(chars, open.take().unwrap()) {
                    lines.push(line);
                }
            }
        }
        if visible || open.is_none() {
            pending_break = false;
            pending_generated = false;
        }
        let o = open.get_or_insert_with(|| OpenLine {
            chars: Vec::new(),
            baseline: c.oy,
            bx: None,
            last_visible: None,
        });
        o.chars.push(i);
        if visible {
            o.bx = Some(match &o.bx {
                Some(b) => b.union(&c.bx),
                None => c.bx,
            });
            o.last_visible = Some(i);
            o.baseline = (o.baseline + c.oy) / 2.0;
        }
    }
    if let Some(o) = open.take() {
        if let Some(line) = finalize_line(chars, o) {
            lines.push(line);
        }
    }
    lines
}

// ── words.ts ──

pub fn space_gap_threshold(font_size: f64, median_char_gap: f64) -> f64 {
    let base = 0.18 * font_size;
    if median_char_gap > 0.06 * font_size {
        return js::max(base, median_char_gap + 0.1 * font_size);
    }
    base
}

const TRACKING_MAX_EMS: f64 = 0.15;
const GENERATED_BOUNDARY_KEEP_EMS: f64 = 0.75;
const LETTER_SPACED_MIN_EMS: f64 = 0.5;
const LETTER_SPACED_MAX_EMS: f64 = 2.0;
const LETTER_SPACED_MIN_GAPS: usize = 4;
const LETTER_SPACED_UNIFORM_MIN: f64 = 0.75;
const LETTER_SPACED_BAND_LO: f64 = 0.55;
const LETTER_SPACED_BAND_HI: f64 = 1.6;

#[inline]
fn char_gap(prev: &Ch, cur: &Ch) -> f64 {
    cur.loose.x0 - prev.loose.x1
}

/// `[...chars].sort((a, b) => a.looseBox.x0 - b.looseBox.x0)`
fn sorted_by_loose_x0(chars: &[Ch], idx: &[u32]) -> Vec<u32> {
    let mut sorted: Vec<u32> = idx.to_vec();
    js::sort_by_key_js(&mut sorted, |&i| chars[i as usize].loose.x0);
    sorted
}

pub fn is_letter_spaced_line(chars: &[Ch], idx: &[u32]) -> bool {
    let sorted = sorted_by_loose_x0(chars, idx);
    let mut gaps: Vec<f64> = Vec::new();
    let mut sizes: Vec<f64> = Vec::new();
    let mut prev: Option<&Ch> = None;
    let mut saw_space = false;
    for &i in &sorted {
        let c = &chars[i as usize];
        if is_space_code(c.code) {
            saw_space = true;
            continue;
        }
        if c.code <= 31.0 {
            continue;
        }
        sizes.push(c.fs);
        if let Some(p) = prev {
            if !saw_space {
                gaps.push(char_gap(p, c));
            }
        }
        prev = Some(c);
        saw_space = false;
    }
    if gaps.len() < LETTER_SPACED_MIN_GAPS {
        return false;
    }
    let font_size = js::max(js::median(&mut sizes), 1.0);
    let mut sorted_gaps = gaps.clone();
    let med = js::median(&mut sorted_gaps);
    if med < LETTER_SPACED_MIN_EMS * font_size || med > LETTER_SPACED_MAX_EMS * font_size {
        return false;
    }
    let near = gaps
        .iter()
        .filter(|&&g| g >= LETTER_SPACED_BAND_LO * med && g <= LETTER_SPACED_BAND_HI * med)
        .count();
    near as f64 / gaps.len() as f64 >= LETTER_SPACED_UNIFORM_MIN
}

pub fn median_char_gap(chars: &[Ch], idx: &[u32]) -> f64 {
    let mut gaps: Vec<f64> = Vec::new();
    for k in 1..idx.len() {
        let prev = &chars[idx[k - 1] as usize];
        let cur = &chars[idx[k] as usize];
        if is_space_code(prev.code) || is_space_code(cur.code) {
            continue;
        }
        let gap = char_gap(prev, cur);
        let fs = js::max(js::min(prev.fs, cur.fs), 1.0);
        if gap > 0.0 && gap <= TRACKING_MAX_EMS * fs {
            gaps.push(gap);
        }
    }
    js::median(&mut gaps)
}

const TRACKED_PITCH_MIN_RATIO: f64 = 1.35;
const TRACKED_PITCH_UNIFORM_MIN: f64 = 0.7;
const TRACKED_PITCH_BAND: f64 = 0.25;
const TRACKED_MIN_PAIRS: usize = 6;
const TRACKED_OVERLAP_MIN_EMS: f64 = 0.05;

fn tracked_pitch_of(chars: &[Ch], idx: &[u32]) -> Option<f64> {
    let mut pitches: Vec<f64> = Vec::new();
    let mut neg_gaps = 0usize;
    let mut prev: Option<&Ch> = None;
    for &i in idx {
        let c = &chars[i as usize];
        if is_space_code(c.code) || c.code <= 31.0 {
            continue;
        }
        if let Some(p) = prev {
            if !is_no_space_script(p.script) && !is_no_space_script(c.script) {
                let m = js::min(p.fs, c.fs);
                let fs = if js::truthy(m) { m } else { 1.0 };
                if char_gap(p, c) < -TRACKED_OVERLAP_MIN_EMS * fs {
                    neg_gaps += 1;
                }
                pitches.push(c.ox - p.ox);
            }
        }
        prev = Some(c);
    }
    if pitches.len() < TRACKED_MIN_PAIRS || (neg_gaps as f64) < pitches.len() as f64 / 2.0 {
        return None;
    }
    let mut sorted = pitches.clone();
    let med = js::median(&mut sorted);
    if med <= 0.0 {
        return None;
    }
    let near = pitches
        .iter()
        .filter(|&&p| js::abs(p - med) <= TRACKED_PITCH_BAND * med)
        .count();
    if near as f64 / pitches.len() as f64 >= TRACKED_PITCH_UNIFORM_MIN {
        Some(med)
    } else {
        None
    }
}

fn should_insert_space(prev: &Ch, cur: &Ch, line_gap: f64) -> bool {
    if is_no_space_script(prev.script) || is_no_space_script(cur.script) {
        return false;
    }
    let m = js::min(prev.fs, cur.fs);
    let fs = if js::truthy(m) {
        m
    } else {
        js::max(prev.fs, cur.fs)
    };
    char_gap(prev, cur) > space_gap_threshold(js::max(fs, 1.0), line_gap)
}

const WORD_GAP_FLOOR_RATIO: f64 = 0.5;

fn real_word_gap_floor(chars: &[Ch], idx: &[u32]) -> Option<f64> {
    let mut gaps: Vec<f64> = Vec::new();
    let mut prev_visible: Option<&Ch> = None;
    let mut real_space_seen = false;
    for &i in idx {
        let c = &chars[i as usize];
        if is_space_code(c.code) {
            if !c.has(F_GENERATED) {
                real_space_seen = true;
            }
            continue;
        }
        if c.code <= 31.0 {
            continue;
        }
        if real_space_seen {
            if let Some(p) = prev_visible {
                if !is_no_space_script(c.script) && !is_no_space_script(p.script) {
                    gaps.push(char_gap(p, c));
                }
            }
        }
        real_space_seen = false;
        prev_visible = Some(c);
    }
    if gaps.is_empty() {
        None
    } else {
        Some(WORD_GAP_FLOOR_RATIO * js::median(&mut gaps))
    }
}

pub struct Word {
    pub chars: Vec<u32>,
    pub space_before: bool,
    pub space_advance: Option<f64>,
}

pub fn group_into_words(chars: &[Ch], idx: &[u32], infer_option: bool) -> Vec<Word> {
    let infer_spaces = infer_option && !is_letter_spaced_line(chars, idx);
    let line_gap = median_char_gap(chars, idx);
    let tracked_pitch = if infer_spaces {
        tracked_pitch_of(chars, idx)
    } else {
        None
    };
    let word_gap_floor = real_word_gap_floor(chars, idx);
    let mut words: Vec<Word> = Vec::new();
    let mut current: Vec<u32> = Vec::new();
    let mut pending_space = false;
    let mut pending_space_generated = true;
    let mut pending_space_char: Option<u32> = None;
    let mut pending_space_count = 0u32;
    let mut prev_visible: Option<u32> = None;
    let mut current_space_before = false;
    let mut current_space_advance: Option<f64> = None;

    fn flush(words: &mut Vec<Word>, current: &mut Vec<u32>, sb: bool, adv: Option<f64>) {
        if current.is_empty() {
            return;
        }
        words.push(Word {
            chars: core::mem::take(current),
            space_before: sb,
            space_advance: adv,
        });
    }

    for &i in idx {
        let c = &chars[i as usize];
        if c.code == HYPHEN_MARKER {
            continue;
        }
        if is_space_code(c.code) {
            if !pending_space {
                pending_space_generated = true;
                pending_space_char = None;
                pending_space_count = 0;
            }
            pending_space = true;
            pending_space_generated = pending_space_generated && c.has(F_GENERATED);
            pending_space_count += 1;
            if !c.has(F_GENERATED) && pending_space_char.is_none() {
                pending_space_char = Some(i);
            }
            continue;
        }
        let pv = prev_visible.map(|p| &chars[p as usize]);
        if pending_space
            && pending_space_generated
            && (is_no_space_script(c.script) || pv.is_some_and(|p| is_no_space_script(p.script)))
        {
            let boundary =
                pv.is_some_and(|p| is_no_space_script(p.script) != is_no_space_script(c.script));
            let font_pt = js::max(
                match pv {
                    Some(p) => js::min(p.fs, c.fs),
                    None => c.fs,
                },
                1.0,
            );
            let wide_gap =
                pv.is_some_and(|p| char_gap(p, c) >= GENERATED_BOUNDARY_KEEP_EMS * font_pt);
            if !(boundary && wide_gap) {
                pending_space = false;
            }
        }
        let under_word_gap = match (word_gap_floor, pv) {
            (Some(floor), Some(p)) => {
                !is_no_space_script(c.script)
                    && !is_no_space_script(p.script)
                    && char_gap(p, c) < floor
            }
            _ => false,
        };
        if pending_space && pending_space_generated && under_word_gap {
            pending_space = false;
        }
        let inferred_space = infer_spaces
            && match pv {
                Some(p) => {
                    !current.is_empty()
                        && ((!under_word_gap && should_insert_space(p, c, line_gap))
                            || match tracked_pitch {
                                Some(tp) => {
                                    !is_no_space_script(p.script)
                                        && !is_no_space_script(c.script)
                                        && c.ox - p.ox >= TRACKED_PITCH_MIN_RATIO * tp
                                }
                                None => false,
                            })
                }
                None => false,
            };
        let no_space_char = is_no_space_script(c.script);
        let prev_no_space = pv.is_some_and(|p| is_no_space_script(p.script));
        if pending_space || inferred_space || no_space_char || prev_no_space {
            flush(
                &mut words,
                &mut current,
                current_space_before,
                current_space_advance,
            );
            current_space_before = pending_space || inferred_space;
            current_space_advance = match pending_space_char {
                Some(sc) if pending_space && pending_space_count == 1 => {
                    Some(c.ox - chars[sc as usize].ox)
                }
                _ => None,
            };
            pending_space = false;
        }
        current.push(i);
        prev_visible = Some(i);
    }
    flush(
        &mut words,
        &mut current,
        current_space_before,
        current_space_advance,
    );
    words
}

// ── spans.ts ──

const FONT_SIZE_TOL: f64 = 0.1;
const CHAR_SCALE_TOL: f64 = 0.015;
const CHAR_SPACING_MIN_PT: f64 = 0.05;
const CHAR_SPACING_MAX_EMS: f64 = 2.0;
const SPACE_INK_HEALTHY_EMS: f64 = 0.18;
const ARTIFACT_TRACKING_MIN_EMS: f64 = 0.15;
const EA_FULLWIDTH_MIN_EMS: f64 = 0.9;

fn same_style(a: &Ch, b: &Ch) -> bool {
    a.fam == b.fam
        && js::abs(a.fs - b.fs) <= FONT_SIZE_TOL
        && a.has(F_BOLD) == b.has(F_BOLD)
        && a.italic == b.italic
        && a.color == b.color
        && a.highlight == b.highlight
        && a.underline == b.underline
        && a.strike == b.strike
        && a.invisible == b.invisible
        && a.href == b.href
}

/// text pieces of a span: a char's text or one literal space
pub const SPACE_TOKEN: u32 = u32::MAX;

pub enum Span {
    /// a footnote anchor char standing alone (box and text are the char's own)
    Note(u32),
    Text {
        anchor: u32,
        tokens: Vec<u32>,
        bx: Rect,
        script: f64,
        /// NaN when absent
        char_scale: f64,
        char_spacing: f64,
    },
}

struct OpenSpan {
    anchor: u32,
    last_char: u32,
    tokens: Vec<u32>,
    bx: Rect,
    script: f64,
    scales: Vec<f64>,
    trackings: Vec<f64>,
    ea_advances: Vec<f64>,
    space_ink_gaps: Vec<f64>,
    intra_ink_gaps: Vec<f64>,
    space_advances: Vec<f64>,
}

fn flush_span(chars: &[Ch], open: &mut Option<OpenSpan>, spans: &mut Vec<Span>) {
    let Some(mut o) = open.take() else { return };
    let anchor = &chars[o.anchor as usize];
    let scale = js::median(&mut o.scales);
    let char_scale = if scale.is_finite()
        && scale >= 0.01
        && scale <= 6.0
        && js::abs(scale - 1.0) >= CHAR_SCALE_TOL
    {
        scale
    } else {
        f64::NAN
    };
    let mut char_spacing = f64::NAN;
    if o.trackings.len() >= 2 {
        let tracking = js::median(&mut o.trackings);
        let mut metrics_artifact = false;
        if tracking < 0.0 && (!o.space_ink_gaps.is_empty() || !o.space_advances.is_empty()) {
            let em = js::max(anchor.fs, 1.0);
            let extreme = tracking <= -(ARTIFACT_TRACKING_MIN_EMS * em);
            let space_gap = if !o.space_ink_gaps.is_empty() {
                js::median(&mut o.space_ink_gaps)
            } else {
                f64::NEG_INFINITY
            };
            let overhang = if !o.intra_ink_gaps.is_empty() {
                js::min(0.0, js::median(&mut o.intra_ink_gaps))
            } else {
                0.0
            };
            let healthy_advance = !o.space_advances.is_empty()
                && js::median(&mut o.space_advances) >= SPACE_INK_HEALTHY_EMS * em;
            metrics_artifact = space_gap >= SPACE_INK_HEALTHY_EMS * em
                || (extreme
                    && (healthy_advance || space_gap - overhang >= SPACE_INK_HEALTHY_EMS * em));
        }
        if tracking < 0.0 && !metrics_artifact && o.ea_advances.len() >= 2 {
            let em = js::max(anchor.fs, 1.0);
            if js::median(&mut o.ea_advances) >= EA_FULLWIDTH_MIN_EMS * em {
                metrics_artifact = true;
            }
        }
        if !metrics_artifact
            && tracking.is_finite()
            && js::abs(tracking) >= CHAR_SPACING_MIN_PT
            && js::abs(tracking) <= 720.0
        {
            char_spacing = tracking;
        }
    }
    spans.push(Span::Text {
        anchor: o.anchor,
        tokens: o.tokens,
        bx: o.bx,
        script: o.script,
        char_scale,
        char_spacing,
    });
}

pub fn build_spans(chars: &[Ch], words: &[Word]) -> Vec<Span> {
    let mut spans: Vec<Span> = Vec::new();
    let mut open: Option<OpenSpan> = None;
    let mut prev_tracked: Option<u32> = None;
    for word in words {
        if word.space_before {
            if let Some(o) = open.as_mut() {
                o.tokens.push(SPACE_TOKEN);
                let first = word.chars.iter().find(|&&i| chars[i as usize].has(F_TEXT));
                if let Some(&f) = first {
                    o.space_ink_gaps
                        .push(chars[f as usize].bx.x0 - chars[o.last_char as usize].bx.x1);
                }
                if let Some(adv) = word.space_advance {
                    if adv > 0.0 {
                        o.space_advances.push(adv);
                    }
                }
            }
            prev_tracked = None;
        }
        for &i in &word.chars {
            let c = &chars[i as usize];
            if c.has(F_NOTEREF) {
                flush_span(chars, &mut open, &mut spans);
                spans.push(Span::Note(i));
                prev_tracked = None;
                continue;
            }
            if let Some(o) = &open {
                let style_break = !same_style(&chars[o.last_char as usize], c);
                let script_break =
                    c.script != S_COMMON && o.script != S_COMMON && c.script != o.script;
                if style_break || script_break {
                    flush_span(chars, &mut open, &mut spans);
                    prev_tracked = None;
                }
            }
            match open.as_mut() {
                None => {
                    open = Some(OpenSpan {
                        anchor: i,
                        last_char: i,
                        tokens: Vec::new(),
                        bx: c.bx,
                        script: c.script,
                        scales: Vec::new(),
                        trackings: Vec::new(),
                        ea_advances: Vec::new(),
                        space_ink_gaps: Vec::new(),
                        intra_ink_gaps: Vec::new(),
                        space_advances: Vec::new(),
                    })
                }
                Some(o) => {
                    if o.script == S_COMMON && c.script != S_COMMON {
                        o.script = c.script;
                    }
                }
            }
            let o = open.as_mut().unwrap();
            o.tokens.push(i);
            o.bx = o.bx.union(&c.bx);
            o.scales.push(c.hscale);
            if let Some(pt) = prev_tracked {
                let p = &chars[pt as usize];
                let advance = c.ox - p.ox;
                let nominal = p.loose.x1 - p.loose.x0;
                if advance > 0.0 && advance <= CHAR_SPACING_MAX_EMS * p.fs && nominal > 0.0 {
                    o.trackings.push(advance - nominal);
                    if is_east_asian_script(p.script) {
                        o.ea_advances.push(advance);
                    }
                    if c.bx.x1 > c.bx.x0 && p.bx.x1 > p.bx.x0 {
                        o.intra_ink_gaps.push(c.bx.x0 - p.bx.x1);
                    }
                }
            }
            prev_tracked = Some(i);
            o.last_char = i;
        }
    }
    flush_span(chars, &mut open, &mut spans);
    spans
}

// ── units.ts ──

const COLUMN_GAP_SPACE_MULT: f64 = 2.0;
const COLUMN_GAP_MIN_EMS: f64 = 0.9;

pub struct Unit {
    pub chars: Vec<u32>,
    pub bx: BoxOut,
    pub baseline: f64,
    pub line_index: u32,
    pub word_count: u32,
    pub font_size: f64,
}

fn or12(x: f64) -> f64 {
    if js::truthy(x) {
        x
    } else {
        12.0
    }
}

fn make_unit(chars: &[Ch], unit: Vec<u32>, line_index: u32) -> Unit {
    let (bx, baseline, word_count, font_size) = scratch(|| {
        let visible: Vec<u32> = unit
            .iter()
            .copied()
            .filter(|&i| is_visible(&chars[i as usize]))
            .collect();
        let bx = union_of(chars, &visible);
        let baseline = js::median_of(visible.iter().map(|&i| chars[i as usize].oy));
        let word_count = group_into_words(chars, &unit, true).len() as u32;
        let font_size = or12(js::median_of(visible.iter().map(|&i| chars[i as usize].fs)));
        (bx, baseline, word_count, font_size)
    });
    Unit {
        chars: unit,
        bx,
        baseline,
        line_index,
        word_count,
        font_size,
    }
}

pub fn column_gap_threshold(font_size: f64, line_gap: f64) -> f64 {
    js::max(
        COLUMN_GAP_SPACE_MULT * space_gap_threshold(font_size, line_gap),
        COLUMN_GAP_MIN_EMS * font_size,
    )
}

pub fn split_into_units(chars: &[Ch], raw_lines: &[RawLine]) -> Vec<Unit> {
    let mut units = Vec::new();
    for (line_index, raw) in raw_lines.iter().enumerate() {
        let sorted = sorted_by_loose_x0(chars, &raw.chars);
        let visible: Vec<u32> = sorted
            .iter()
            .copied()
            .filter(|&i| is_visible(&chars[i as usize]))
            .collect();
        if visible.is_empty() {
            continue;
        }
        let threshold = scratch(|| {
            let font_size = or12(js::median_of(visible.iter().map(|&i| chars[i as usize].fs)));
            if is_letter_spaced_line(chars, &sorted) {
                f64::INFINITY
            } else {
                column_gap_threshold(font_size, median_char_gap(chars, &visible))
            }
        });
        let mut current: Vec<u32> = Vec::new();
        let mut last_visible: Option<u32> = None;
        for &i in &sorted {
            let c = &chars[i as usize];
            if !is_visible(c) {
                let cx = (c.bx.x0 + c.bx.x1) / 2.0;
                if !current.is_empty()
                    && match last_visible {
                        None => true,
                        Some(l) => cx > chars[l as usize].bx.x1 - 0.1,
                    }
                {
                    current.push(i);
                }
                continue;
            }
            if let Some(l) = last_visible {
                if c.loose.x0 - chars[l as usize].loose.x1 > threshold {
                    units.push(make_unit(
                        chars,
                        core::mem::take(&mut current),
                        line_index as u32,
                    ));
                }
            }
            current.push(i);
            last_visible = Some(i);
        }
        if !current.is_empty() {
            units.push(make_unit(chars, current, line_index as u32));
        }
    }
    units
}
