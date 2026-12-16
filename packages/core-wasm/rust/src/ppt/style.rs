//! PowerPoint text formatting (text-style.ts): StyleTextPropAtom runs,
//! TxMasterStyleAtom levels, TextRulerAtom, the PP9 auto-numbering and the
//! FontCollection, and the resolution of a text over them.

use super::escher::{color_index_color, Scheme};
use super::records::{lenient_in, types, Rec};
use super::text::{decode_utf16le, Units};
use crate::prelude::*;
use alloc::rc::Rc;

#[derive(Clone, Copy, Debug, PartialEq)]
pub struct TabStop {
    pub position: i16,
    pub typ: u16,
}

pub type Tabs = Rc<Vec<TabStop>>;

/// TextPFException fields; `None` is a field the bytes did not set.
#[derive(Clone, Default, Debug)]
pub struct ParagraphProps {
    pub bullet: Option<bool>,
    pub bullet_char: Option<u16>,
    pub bullet_font_ref: Option<u16>,
    pub bullet_color: Option<u32>,
    pub bullet_size: Option<i16>,
    pub bullet_has_font: Option<bool>,
    pub bullet_has_color: Option<bool>,
    pub bullet_has_size: Option<bool>,
    pub align: Option<u16>,
    pub line_spacing: Option<i16>,
    pub space_before: Option<i16>,
    pub space_after: Option<i16>,
    pub left_margin: Option<i16>,
    pub indent: Option<i16>,
    pub tabs: Option<Tabs>,
}

macro_rules! overlay {
    ($into:expr, $over:expr, $($field:ident),*) => {
        $( if $over.$field.is_some() { $into.$field = $over.$field.clone(); } )*
    };
}

impl ParagraphProps {
    /// `{ ...self, ...stripUndefined(over) }`
    pub fn overlay(&mut self, over: &ParagraphProps) {
        overlay!(
            self,
            over,
            bullet,
            bullet_char,
            bullet_font_ref,
            bullet_color,
            bullet_size,
            bullet_has_font,
            bullet_has_color,
            bullet_has_size,
            align,
            line_spacing,
            space_before,
            space_after,
            left_margin,
            indent,
            tabs
        );
    }
}

/// TextCFException fields.
#[derive(Clone, Default, Debug)]
pub struct CharProps {
    pub bold: Option<bool>,
    pub italic: Option<bool>,
    pub underline: Option<bool>,
    pub shadow: Option<bool>,
    pub font_ref: Option<u16>,
    pub ea_font_ref: Option<u16>,
    pub size: Option<u16>,
    pub color: Option<u32>,
    pub position: Option<i16>,
}

impl CharProps {
    pub fn overlay(&mut self, over: &CharProps) {
        overlay!(
            self,
            over,
            bold,
            italic,
            underline,
            shadow,
            font_ref,
            ea_font_ref,
            size,
            color,
            position
        );
    }
}

#[derive(Clone, Debug)]
pub struct ParagraphRun {
    pub count: u32,
    pub level: u16,
    pub props: ParagraphProps,
}

#[derive(Clone, Debug)]
pub struct CharRun {
    pub count: u32,
    pub props: CharProps,
}

#[derive(Clone, Default, Debug)]
pub struct StyleRuns {
    pub paragraphs: Vec<ParagraphRun>,
    pub chars: Vec<CharRun>,
}

#[derive(Clone, Copy, Debug, PartialEq)]
pub struct AutoNumber {
    pub scheme: u16,
    pub start_at: u16,
}

pub const AUTO_NUMBER_SCHEMES: [&str; 40] = [
    "alphaLcPeriod",
    "alphaUcPeriod",
    "arabicParenR",
    "arabicPeriod",
    "romanLcParenBoth",
    "romanLcParenR",
    "romanLcPeriod",
    "romanUcPeriod",
    "alphaLcParenBoth",
    "alphaLcParenR",
    "alphaUcParenBoth",
    "alphaUcParenR",
    "arabicParenBoth",
    "arabicPlain",
    "romanUcParenBoth",
    "romanUcParenR",
    "ea1ChsPlain",
    "ea1ChsPeriod",
    "circleNumDbPlain",
    "circleNumWdWhitePlain",
    "circleNumWdBlackPlain",
    "ea1ChtPlain",
    "ea1ChtPeriod",
    "arabic1Minus",
    "arabic2Minus",
    "hebrew2Minus",
    "ea1JpnKorPlain",
    "ea1JpnKorPeriod",
    "arabicDbPlain",
    "arabicDbPeriod",
    "thaiAlphaPeriod",
    "thaiAlphaParenR",
    "thaiAlphaParenBoth",
    "thaiNumPeriod",
    "thaiNumParenR",
    "thaiNumParenBoth",
    "hindiAlphaPeriod",
    "hindiNumPeriod",
    "hindiAlpha1Period",
    "hindiNumParenR",
];

/// Reads past the end as zero and keeps counting, like the TypeScript Cursor.
struct Cursor<'a> {
    bytes: &'a [u8],
    at: u64,
}

impl<'a> Cursor<'a> {
    fn new(bytes: &'a [u8]) -> Self {
        Cursor { bytes, at: 0 }
    }
    fn len(&self) -> u64 {
        self.bytes.len() as u64
    }
    fn u16(&mut self) -> u16 {
        let v = if self.at + 2 <= self.len() {
            let a = self.at as usize;
            u16::from_le_bytes([self.bytes[a], self.bytes[a + 1]])
        } else {
            0
        };
        self.at += 2;
        v
    }
    fn i16(&mut self) -> i16 {
        self.u16() as i16
    }
    fn u32(&mut self) -> u32 {
        let v = if self.at + 4 <= self.len() {
            let a = self.at as usize;
            u32::from_le_bytes([
                self.bytes[a],
                self.bytes[a + 1],
                self.bytes[a + 2],
                self.bytes[a + 3],
            ])
        } else {
            0
        };
        self.at += 4;
        v
    }
}

fn read_tab_stops(c: &mut Cursor) -> Vec<TabStop> {
    let count = c.u16().min(0x1000);
    let mut tabs = Vec::new();
    let mut index = 0;
    while index < count && c.at + 4 <= c.len() {
        let position = c.i16();
        let typ = c.u16();
        tabs.push(TabStop { position, typ });
        index += 1;
    }
    tabs
}

fn read_paragraph_props(c: &mut Cursor, into: &mut ParagraphProps) {
    let mask = c.u32();
    if mask & 0x000f != 0 {
        let flags = c.u16();
        if mask & 0x0001 != 0 {
            into.bullet = Some(flags & 0x0001 != 0);
        }
        if mask & 0x0002 != 0 {
            into.bullet_has_font = Some(flags & 0x0002 != 0);
        }
        if mask & 0x0004 != 0 {
            into.bullet_has_color = Some(flags & 0x0004 != 0);
        }
        if mask & 0x0008 != 0 {
            into.bullet_has_size = Some(flags & 0x0008 != 0);
        }
    }
    if mask & 0x0080 != 0 {
        into.bullet_char = Some(c.u16());
    }
    if mask & 0x0010 != 0 {
        into.bullet_font_ref = Some(c.u16());
    }
    if mask & 0x0040 != 0 {
        into.bullet_size = Some(c.i16());
    }
    if mask & 0x0020 != 0 {
        into.bullet_color = Some(c.u32());
    }
    if mask & 0x0800 != 0 {
        into.align = Some(c.u16());
    }
    if mask & 0x1000 != 0 {
        into.line_spacing = Some(c.i16());
    }
    if mask & 0x2000 != 0 {
        into.space_before = Some(c.i16());
    }
    if mask & 0x4000 != 0 {
        into.space_after = Some(c.i16());
    }
    if mask & 0x0100 != 0 {
        into.left_margin = Some(c.i16());
    }
    if mask & 0x0400 != 0 {
        into.indent = Some(c.i16());
    }
    if mask & 0x8000 != 0 {
        c.u16();
    }
    if mask & 0x100000 != 0 {
        into.tabs = Some(Rc::new(read_tab_stops(c)));
    }
    if mask & 0x10000 != 0 {
        c.u16();
    }
    if mask & 0xe0000 != 0 {
        c.u16();
    }
    if mask & 0x200000 != 0 {
        c.u16();
    }
}

fn read_char_props(c: &mut Cursor, into: &mut CharProps) {
    let mask = c.u32();
    if mask & 0x3eb7 != 0 {
        let style = c.u16();
        if mask & 0x0001 != 0 {
            into.bold = Some(style & 0x0001 != 0);
        }
        if mask & 0x0002 != 0 {
            into.italic = Some(style & 0x0002 != 0);
        }
        if mask & 0x0004 != 0 {
            into.underline = Some(style & 0x0004 != 0);
        }
        if mask & 0x0010 != 0 {
            into.shadow = Some(style & 0x0010 != 0);
        }
    }
    if mask & 0x0001_0000 != 0 {
        into.font_ref = Some(c.u16());
    }
    if mask & 0x0020_0000 != 0 {
        into.ea_font_ref = Some(c.u16());
    }
    if mask & 0x0040_0000 != 0 {
        c.u16();
    }
    if mask & 0x0080_0000 != 0 {
        c.u16();
    }
    if mask & 0x0002_0000 != 0 {
        into.size = Some(c.u16());
    }
    if mask & 0x0004_0000 != 0 {
        into.color = Some(c.u32());
    }
    if mask & 0x0008_0000 != 0 {
        into.position = Some(c.i16());
    }
}

/// A StyleTextPropAtom over a text of `text_length` units.
pub fn parse_style_runs(payload: &[u8], text_length: usize) -> StyleRuns {
    let mut c = Cursor::new(payload);
    let mut out = StyleRuns::default();
    let total = text_length as u64 + 1;
    let mut covered: u64 = 0;
    while covered < total && c.at + 10 <= c.len() {
        let count = c.u32();
        let level = c.u16();
        let mut props = ParagraphProps::default();
        read_paragraph_props(&mut c, &mut props);
        out.paragraphs.push(ParagraphRun {
            count,
            level,
            props,
        });
        covered += count as u64;
        if count == 0 {
            break;
        }
    }
    covered = 0;
    while covered < total && c.at + 8 <= c.len() {
        let count = c.u32();
        let mut props = CharProps::default();
        read_char_props(&mut c, &mut props);
        out.chars.push(CharRun { count, props });
        covered += count as u64;
        if count == 0 {
            break;
        }
    }
    out
}

/// A StyleTextProp9Atom: per paragraph run, its auto-numbering (or none).
pub fn parse_style_text_prop9(payload: &[u8]) -> Vec<Option<AutoNumber>> {
    let mut c = Cursor::new(payload);
    let mut out = Vec::new();
    while c.at + 12 <= c.len() {
        let pf_mask = c.u32();
        if pf_mask & 0x800000 != 0 {
            c.u16();
        }
        let has_auto_number = if pf_mask & 0x2000000 != 0 {
            Some(c.u16())
        } else {
            None
        };
        let mut scheme = None;
        if pf_mask & 0x1000000 != 0 {
            let s = c.u16();
            let start_at = c.u16();
            scheme = Some(AutoNumber {
                scheme: s,
                start_at,
            });
        }
        let numbered = match has_auto_number {
            None => scheme.is_some(),
            Some(v) => v != 0,
        };
        out.push(if numbered {
            Some(scheme.unwrap_or(AutoNumber {
                scheme: 3,
                start_at: 1,
            }))
        } else {
            None
        });
        let cf_mask = c.u32();
        if cf_mask & 0x100000 != 0 {
            c.u32();
        }
        let si_mask = c.u32();
        if si_mask & 0x0001 != 0 {
            c.u16();
        }
        if si_mask & 0x0002 != 0 {
            c.u16();
        }
        if si_mask & 0x0004 != 0 {
            c.u16();
        }
        if si_mask & 0x0040 != 0 {
            c.u16();
        }
        if si_mask & 0x0020 != 0 {
            c.u32();
        }
        if si_mask & 0x0200 != 0 {
            let n = c.u32() as u64;
            c.at += 4 * n;
        }
    }
    out
}

#[derive(Clone, Default, Debug)]
pub struct LevelStyle {
    pub paragraph: ParagraphProps,
    pub chars: CharProps,
}

pub type Levels = Rc<Vec<LevelStyle>>;

#[derive(Clone, Copy, Default, Debug)]
pub struct RulerLevel {
    pub left_margin: Option<i16>,
    pub indent: Option<i16>,
}

#[derive(Clone, Debug)]
pub struct TextRuler {
    pub levels: [RulerLevel; 5],
    pub tabs: Tabs,
}

pub fn parse_text_ruler(payload: &[u8]) -> TextRuler {
    let mut c = Cursor::new(payload);
    let mask = c.u32();
    if mask & 0x0002 != 0 {
        c.u16();
    }
    if mask & 0x0001 != 0 {
        c.u16();
    }
    let tabs = if mask & 0x0004 != 0 {
        read_tab_stops(&mut c)
    } else {
        Vec::new()
    };
    let mut levels = [RulerLevel::default(); 5];
    for (level, entry) in levels.iter_mut().enumerate() {
        if mask & (0x0008 << level) != 0 {
            entry.left_margin = Some(c.i16());
        }
        if mask & (0x0100 << level) != 0 {
            entry.indent = Some(c.i16());
        }
    }
    TextRuler {
        levels,
        tabs: Rc::new(tabs),
    }
}

/// Instances 5-8 state only what differs from the style they refine.
fn layer_levels(base: &Levels, over: Option<&Levels>) -> Levels {
    let Some(over) = over.filter(|o| !o.is_empty()) else {
        return base.clone();
    };
    let count = base.len().max(over.len());
    let mut out = Vec::with_capacity(count);
    for level in 0..count {
        let under = base.get(level).or_else(|| base.last());
        let top = over.get(level).or_else(|| over.last());
        let mut style = under.cloned().unwrap_or_default();
        if let Some(top) = top {
            style.paragraph.overlay(&top.paragraph);
            style.chars.overlay(&top.chars);
        }
        out.push(style);
    }
    Rc::new(out)
}

/// A TxMasterStyleAtom: per indent level, the defaults of one text type.
pub fn parse_master_style(payload: &[u8], instance: u16) -> Levels {
    let mut c = Cursor::new(payload);
    let levels = c.u16().min(5);
    let mut out: Vec<LevelStyle> = Vec::new();
    let mut level = 0;
    while level < levels && c.at < c.len() {
        if instance >= 5 {
            c.u16();
        }
        let mut paragraph = ParagraphProps::default();
        read_paragraph_props(&mut c, &mut paragraph);
        let mut chars = CharProps::default();
        read_char_props(&mut c, &mut chars);
        let style = match out.last() {
            Some(above) => {
                let mut style = above.clone();
                style.paragraph.overlay(&paragraph);
                style.chars.overlay(&chars);
                style
            }
            None => LevelStyle { paragraph, chars },
        };
        out.push(style);
        level += 1;
    }
    Rc::new(out)
}

/// The FontCollection's face names, by fontRef.
pub fn parse_font_collection(stream: &[u8], collection: &Rec) -> Vec<Rc<Units>> {
    let mut names = Vec::new();
    for rec in lenient_in(stream, collection) {
        if rec.typ != types::FONT_ENTITY_ATOM {
            continue;
        }
        let payload = rec.payload(stream);
        let raw = decode_utf16le(&payload[..payload.len().min(64)]);
        let end = raw.iter().position(|&u| u == 0).unwrap_or(raw.len());
        names.push(Rc::new(raw[..end].to_vec()));
    }
    names
}

fn master_style_index(kind: i64) -> u16 {
    match kind {
        0 | 6 => 0,
        1 | 5 | 7 | 8 => 1,
        2 => 2,
        _ => 4,
    }
}

/// The levels a text resolves against and the "other" levels they fall back to.
pub fn levels_for_text(
    kind: i64,
    on_master: bool,
    master: &dyn Fn(u16) -> Option<Levels>,
    doc: &dyn Fn(u16) -> Option<Levels>,
) -> (Levels, Levels) {
    let base = doc(4)
        .or_else(|| master(4))
        .unwrap_or_else(|| Rc::new(Vec::new()));
    if kind == 4 && !on_master {
        return (base.clone(), base);
    }
    let styles = |instance: u16| master(instance).or_else(|| doc(instance));
    let under = styles(master_style_index(kind)).unwrap_or_else(|| Rc::new(Vec::new()));
    let levels = if (5..=8).contains(&kind) {
        layer_levels(&under, styles(kind as u16).as_ref())
    } else {
        under
    };
    (levels, base)
}

#[derive(Clone, Copy, Debug, PartialEq)]
pub enum Field {
    SlideNum,
    DateTime,
    Header,
    Footer,
}

impl Field {
    pub fn name(self) -> &'static str {
        match self {
            Field::SlideNum => "slidenum",
            Field::DateTime => "datetime1",
            Field::Header => "header",
            Field::Footer => "footer",
        }
    }
}

#[derive(Clone, Debug)]
pub struct ResolvedRun {
    pub text: Units,
    pub bold: bool,
    pub italic: bool,
    pub underline: bool,
    pub size: f64,
    pub color: u32,
    pub shadow: Option<u32>,
    pub font: Option<Rc<Units>>,
    pub ea_font: Option<Rc<Units>>,
    pub position: f64,
    pub field: Option<Field>,
}

impl ResolvedRun {
    fn same_props(&self, b: &ResolvedRun) -> bool {
        self.bold == b.bold
            && self.italic == b.italic
            && self.underline == b.underline
            && self.size == b.size
            && self.color == b.color
            && self.shadow == b.shadow
            && self.font == b.font
            && self.ea_font == b.ea_font
            && self.position == b.position
    }
}

#[derive(Clone, Debug)]
pub struct ResolvedParagraph {
    pub level: u16,
    pub align: u16,
    pub bullet: bool,
    pub bullet_char: u16,
    pub bullet_font: Option<Rc<Units>>,
    pub bullet_color: Option<u32>,
    pub bullet_size: Option<i16>,
    pub line_spacing: Option<i16>,
    pub space_before: Option<i16>,
    pub space_after: Option<i16>,
    pub left_margin: f64,
    pub indent: f64,
    pub tabs: Option<Tabs>,
    pub auto_number: Option<AutoNumber>,
    pub runs: Vec<ResolvedRun>,
    pub end_size: f64,
}

pub struct TextDefaults<'a> {
    pub levels: &'a [LevelStyle],
    pub base: &'a [LevelStyle],
    pub fonts: &'a [Rc<Units>],
    pub scheme: &'a Scheme,
    pub ruler: Option<&'a TextRuler>,
    pub auto_numbers: Option<&'a [Option<AutoNumber>]>,
}

const DEFAULT_SIZE: f64 = 18.0;
const INFINITE: i64 = i64::MAX;

/// `raw.split(/\r\n|\r|\n/)`
fn split_paragraphs(raw: &[u16]) -> Vec<&[u16]> {
    let mut out = Vec::new();
    let mut start = 0;
    let mut i = 0;
    while i < raw.len() {
        match raw[i] {
            0x0d => {
                out.push(&raw[start..i]);
                i += if i + 1 < raw.len() && raw[i + 1] == 0x0a {
                    2
                } else {
                    1
                };
                start = i;
            }
            0x0a => {
                out.push(&raw[start..i]);
                i += 1;
                start = i;
            }
            _ => i += 1,
        }
    }
    out.push(&raw[start..]);
    out
}

/// Lay the exception runs over the raw text.
pub fn resolve_text(
    raw: &[u16],
    runs: Option<&StyleRuns>,
    d: &TextDefaults,
) -> Vec<ResolvedParagraph> {
    let mut out = Vec::new();
    let mut paragraphs = split_paragraphs(raw);
    if paragraphs.len() > 1 && paragraphs.last().is_some_and(|p| p.is_empty()) {
        paragraphs.pop();
    }
    let para_count = |i: usize| -> i64 {
        runs.and_then(|r| r.paragraphs.get(i))
            .map_or(INFINITE, |p| p.count as i64)
    };
    let char_count = |i: usize| -> i64 {
        runs.and_then(|r| r.chars.get(i))
            .map_or(INFINITE, |c| c.count as i64)
    };
    let mut para_run_index = 0usize;
    let mut para_run_left = para_count(0);
    let mut char_run_index = 0usize;
    let mut char_run_left = char_count(0);
    for text in paragraphs {
        let para_run = runs.and_then(|r| r.paragraphs.get(para_run_index));
        let level = para_run.map_or(0, |p| p.level).min(4);
        let level_style = d.levels.get(level as usize).or_else(|| d.levels.first());
        let base_style = d.base.get(level as usize).or_else(|| d.base.first());
        let mut pp = ParagraphProps::default();
        if let Some(b) = base_style {
            pp.overlay(&b.paragraph);
        }
        if let Some(l) = level_style {
            pp.overlay(&l.paragraph);
        }
        if let Some(r) = d.ruler {
            let rl = r.levels[level as usize];
            if rl.left_margin.is_some() {
                pp.left_margin = rl.left_margin;
            }
            if rl.indent.is_some() {
                pp.indent = rl.indent;
            }
        }
        if let Some(p) = para_run {
            pp.overlay(&p.props);
        }
        let tabs = match &pp.tabs {
            Some(t) if !t.is_empty() => Some(t.clone()),
            _ => d.ruler.map(|r| r.tabs.clone()),
        };
        let mut paragraph = ResolvedParagraph {
            level,
            align: pp.align.unwrap_or(0),
            bullet: pp.bullet.unwrap_or(false),
            bullet_char: pp.bullet_char.unwrap_or(0x2022),
            bullet_font: match (pp.bullet_has_font, pp.bullet_font_ref) {
                (Some(false), _) | (_, None) => None,
                (_, Some(r)) => d.fonts.get(r as usize).cloned(),
            },
            bullet_color: match (pp.bullet_has_color, pp.bullet_color) {
                (Some(false), _) | (_, None) => None,
                (_, Some(c)) => color_index_color(c, d.scheme),
            },
            bullet_size: if pp.bullet_has_size != Some(false) {
                pp.bullet_size
            } else {
                None
            },
            line_spacing: pp.line_spacing,
            space_before: pp.space_before,
            space_after: pp.space_after,
            left_margin: pp.left_margin.unwrap_or(0) as f64,
            indent: pp.indent.unwrap_or(0) as f64,
            tabs: tabs.filter(|t| !t.is_empty()),
            auto_number: d
                .auto_numbers
                .and_then(|a| a.get(para_run_index).copied().flatten()),
            runs: Vec::new(),
            end_size: DEFAULT_SIZE,
        };
        let length = text.len() as i64 + 1;
        let mut consumed: i64 = 0;
        while consumed < length {
            let char_run = runs.and_then(|r| r.chars.get(char_run_index));
            let take = char_run_left.min(length - consumed);
            let from = consumed as usize;
            let to = ((consumed + take) as usize).min(text.len());
            let mut cp = CharProps::default();
            if let Some(b) = base_style {
                cp.overlay(&b.chars);
            }
            if let Some(l) = level_style {
                cp.overlay(&l.chars);
            }
            if let Some(c) = char_run {
                cp.overlay(&c.props);
            }
            let size = match cp.size {
                Some(s) if s > 0 => s as f64,
                _ => DEFAULT_SIZE,
            };
            if consumed + take >= length {
                paragraph.end_size = size;
            }
            if to > from {
                let run = ResolvedRun {
                    text: text[from..to].to_vec(),
                    bold: cp.bold.unwrap_or(false),
                    italic: cp.italic.unwrap_or(false),
                    underline: cp.underline.unwrap_or(false),
                    size,
                    color: cp
                        .color
                        .and_then(|c| color_index_color(c, d.scheme))
                        .unwrap_or(d.scheme.0[1]),
                    shadow: if cp.shadow == Some(true) {
                        Some(d.scheme.0[2])
                    } else {
                        None
                    },
                    font: cp.font_ref.and_then(|r| d.fonts.get(r as usize).cloned()),
                    ea_font: cp
                        .ea_font_ref
                        .and_then(|r| d.fonts.get(r as usize).cloned()),
                    position: cp.position.unwrap_or(0) as f64,
                    field: None,
                };
                match paragraph.runs.last_mut() {
                    Some(last) if last.same_props(&run) => last.text.extend_from_slice(&run.text),
                    _ => paragraph.runs.push(run),
                }
            }
            consumed += take;
            if char_run_left != INFINITE {
                char_run_left -= take;
            }
            if char_run_left <= 0 {
                char_run_index += 1;
                char_run_left = char_count(char_run_index);
            }
        }
        if para_run_left != INFINITE {
            para_run_left -= length;
        }
        if para_run_left <= 0 {
            para_run_index += 1;
            para_run_left = para_count(para_run_index);
        }
        out.push(paragraph);
    }
    out
}
