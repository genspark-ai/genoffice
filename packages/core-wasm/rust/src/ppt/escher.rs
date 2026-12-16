//! The OfficeArt (Escher) layer (escher.ts): the shape tree under every
//! PPDrawing, each shape's property table, the picture store and the colour
//! and geometry helpers.

use super::flate;
use super::num;
use super::records::{i16_at, i32_at, lenient_in, u16_at, u32_at, Rec};
use crate::prelude::*;
use alloc::rc::Rc;

pub mod ids {
    pub const DGG_CONTAINER: u16 = 0xf000;
    pub const BSTORE_CONTAINER: u16 = 0xf001;
    pub const DG_CONTAINER: u16 = 0xf002;
    pub const SPGR_CONTAINER: u16 = 0xf003;
    pub const SP_CONTAINER: u16 = 0xf004;
    pub const FBSE: u16 = 0xf007;
    pub const SPGR: u16 = 0xf009;
    pub const SP: u16 = 0xf00a;
    pub const OPT: u16 = 0xf00b;
    pub const CLIENT_TEXTBOX: u16 = 0xf00d;
    pub const CHILD_ANCHOR: u16 = 0xf00f;
    pub const CLIENT_ANCHOR: u16 = 0xf010;
    pub const CLIENT_DATA: u16 = 0xf011;
    pub const SECONDARY_OPT: u16 = 0xf121;
    pub const TERTIARY_OPT: u16 = 0xf122;
}

pub mod opt {
    pub const ROTATION: u16 = 0x0004;
    pub const DX_TEXT_LEFT: u16 = 0x0081;
    pub const DY_TEXT_TOP: u16 = 0x0082;
    pub const DX_TEXT_RIGHT: u16 = 0x0083;
    pub const DY_TEXT_BOTTOM: u16 = 0x0084;
    pub const WRAP_TEXT: u16 = 0x0085;
    pub const ANCHOR_TEXT: u16 = 0x0087;
    pub const TEXT_FLOW: u16 = 0x0088;
    pub const TEXT_BOOLEANS: u16 = 0x00bf;
    pub const CROP_FROM_TOP: u16 = 0x0100;
    pub const CROP_FROM_BOTTOM: u16 = 0x0101;
    pub const CROP_FROM_LEFT: u16 = 0x0102;
    pub const CROP_FROM_RIGHT: u16 = 0x0103;
    pub const PIB: u16 = 0x0104;
    pub const PICTURE_TRANSPARENT: u16 = 0x0107;
    pub const GEO_LEFT: u16 = 0x0140;
    pub const GEO_TOP: u16 = 0x0141;
    pub const GEO_RIGHT: u16 = 0x0142;
    pub const GEO_BOTTOM: u16 = 0x0143;
    pub const P_VERTICES: u16 = 0x0145;
    pub const P_SEGMENT_INFO: u16 = 0x0146;
    pub const FILL_TYPE: u16 = 0x0180;
    pub const FILL_COLOR: u16 = 0x0181;
    pub const FILL_OPACITY: u16 = 0x0182;
    pub const FILL_BACK_COLOR: u16 = 0x0183;
    pub const FILL_BLIP: u16 = 0x0186;
    pub const FILL_ANGLE: u16 = 0x018b;
    pub const FILL_FOCUS: u16 = 0x018c;
    pub const FILL_TO_LEFT: u16 = 0x018d;
    pub const FILL_TO_TOP: u16 = 0x018e;
    pub const FILL_TO_RIGHT: u16 = 0x018f;
    pub const FILL_TO_BOTTOM: u16 = 0x0190;
    pub const FILL_SHADE_COLORS: u16 = 0x0197;
    pub const FILL_BOOLEANS: u16 = 0x01bf;
    pub const LINE_COLOR: u16 = 0x01c0;
    pub const LINE_WIDTH: u16 = 0x01cb;
    pub const LINE_STYLE: u16 = 0x01cd;
    pub const LINE_DASHING: u16 = 0x01ce;
    pub const LINE_BOOLEANS: u16 = 0x01ff;
    pub const SHADOW_BOOLEANS: u16 = 0x023f;
    pub const METRO_BLOB: u16 = 0x03a9;
    pub const GROUP_SHAPE_BOOLEANS: u16 = 0x03bf;
}

pub mod fsp {
    pub const GROUP: u32 = 0x0001;
    pub const PATRIARCH: u32 = 0x0004;
    pub const DELETED: u32 = 0x0008;
    pub const FLIP_H: u32 = 0x0040;
    pub const FLIP_V: u32 = 0x0080;
    pub const BACKGROUND: u32 = 0x0400;
}

#[derive(Clone, Copy, Debug, PartialEq)]
pub struct Rect {
    pub left: f64,
    pub top: f64,
    pub right: f64,
    pub bottom: f64,
}

/// A property table: pid → value, set semantics (a later value replaces).
#[derive(Clone, Default, Debug)]
pub struct Props(pub Vec<(u16, u32)>);

impl Props {
    pub fn get(&self, pid: u16) -> Option<u32> {
        self.0.iter().find(|(p, _)| *p == pid).map(|&(_, v)| v)
    }
    pub fn set(&mut self, pid: u16, value: u32) {
        if let Some(slot) = self.0.iter_mut().find(|(p, _)| *p == pid) {
            slot.1 = value;
        } else {
            self.0.push((pid, value));
        }
    }
    pub fn delete(&mut self, pid: u16) {
        self.0.retain(|(p, _)| *p != pid);
    }
}

/// Complex property payloads: pid → byte range of the stream.
#[derive(Clone, Default, Debug)]
pub struct Complex(pub Vec<(u16, (usize, usize))>);

impl Complex {
    pub fn get<'a>(&self, stream: &'a [u8], pid: u16) -> Option<&'a [u8]> {
        self.0
            .iter()
            .find(|(p, _)| *p == pid)
            .map(|&(_, (a, b))| &stream[a..b])
    }
    pub fn has(&self, pid: u16) -> bool {
        self.0.iter().any(|(p, _)| *p == pid)
    }
    pub fn set(&mut self, pid: u16, range: (usize, usize)) {
        if let Some(slot) = self.0.iter_mut().find(|(p, _)| *p == pid) {
            slot.1 = range;
        } else {
            self.0.push((pid, range));
        }
    }
}

#[derive(Clone, Debug, Default)]
pub struct Shape {
    pub flags: u32,
    /// the FSP instance: the msosp shape type
    pub shape_type: u16,
    pub props: Props,
    pub complex: Complex,
    pub anchor: Option<Rect>,
    pub child_anchor: Option<Rect>,
    pub group_bounds: Option<Rect>,
    pub textbox: Option<Rec>,
    pub client_data: Option<Rec>,
    pub children: Vec<Rc<Shape>>,
}

fn read_rect32(s: &[u8], at: usize) -> Rect {
    Rect {
        left: i32_at(s, at) as f64,
        top: i32_at(s, at + 4) as f64,
        right: i32_at(s, at + 8) as f64,
        bottom: i32_at(s, at + 12) as f64,
    }
}

/// OfficeArtClientAnchor: int16 or int32 top, left, right, bottom.
fn read_client_anchor(s: &[u8], r: &Rec) -> Option<Rect> {
    let o = r.offset;
    if r.length >= 16 {
        return Some(Rect {
            top: i32_at(s, o) as f64,
            left: i32_at(s, o + 4) as f64,
            right: i32_at(s, o + 8) as f64,
            bottom: i32_at(s, o + 12) as f64,
        });
    }
    if r.length >= 8 {
        return Some(Rect {
            top: i16_at(s, o) as f64,
            left: i16_at(s, o + 2) as f64,
            right: i16_at(s, o + 4) as f64,
            bottom: i16_at(s, o + 6) as f64,
        });
    }
    None
}

/// The property table: `instance` 6-byte entries, then the complex payloads in order.
fn read_opt(s: &[u8], r: &Rec, shape: &mut Shape) {
    let end = r.end() as u64;
    let mut complex_at = r.offset as u64 + r.instance as u64 * 6;
    let mut pending: Vec<(u16, u32)> = Vec::new();
    for index in 0..r.instance as u64 {
        let at = r.offset as u64 + index * 6;
        if at + 6 > end {
            break;
        }
        let head = u16_at(s, at as usize);
        let pid = head & 0x3fff;
        let value = u32_at(s, at as usize + 2);
        if head & 0x8000 != 0 {
            pending.push((pid, value));
        } else {
            shape.props.set(pid, value);
        }
    }
    for (pid, length) in pending {
        // some arrays declare a length that leaves out their 6-byte header
        let mut take = length as u64;
        if complex_at + 6 <= end {
            let count = u16_at(s, complex_at as usize) as u64;
            let mut size = u16_at(s, complex_at as usize + 4) as u64;
            if size == 0xfff0 {
                size = 4;
            }
            if size > 0 && count * size == length as u64 && complex_at + length as u64 + 6 <= end {
                take = length as u64 + 6;
            }
        }
        if complex_at + take > end {
            break;
        }
        shape
            .complex
            .set(pid, (complex_at as usize, (complex_at + take) as usize));
        complex_at += take;
    }
}

pub fn parse_sp_container(s: &[u8], r: &Rec) -> Shape {
    let mut shape = Shape::default();
    for child in lenient_in(s, r) {
        match child.typ {
            ids::SP => {
                if child.length >= 8 {
                    shape.flags = u32_at(s, child.offset + 4);
                    shape.shape_type = child.instance;
                }
            }
            ids::SPGR => {
                if child.length >= 16 {
                    shape.group_bounds = Some(read_rect32(s, child.offset));
                }
            }
            ids::CHILD_ANCHOR => {
                if child.length >= 16 {
                    shape.child_anchor = Some(read_rect32(s, child.offset));
                }
            }
            ids::CLIENT_ANCHOR => shape.anchor = read_client_anchor(s, &child),
            ids::OPT | ids::SECONDARY_OPT | ids::TERTIARY_OPT => read_opt(s, &child, &mut shape),
            ids::CLIENT_TEXTBOX => shape.textbox = Some(child),
            ids::CLIENT_DATA => shape.client_data = Some(child),
            _ => {}
        }
    }
    shape
}

const MAX_SPGR_DEPTH: u32 = 64;

/// The shapes of an SpgrContainer; a nested group's first shape is the group itself.
pub fn parse_spgr_container(s: &[u8], r: &Rec, depth: u32) -> Vec<Shape> {
    let mut shapes = Vec::new();
    if depth >= MAX_SPGR_DEPTH {
        return shapes;
    }
    for child in lenient_in(s, r) {
        if child.typ == ids::SP_CONTAINER {
            shapes.push(parse_sp_container(s, &child));
        } else if child.typ == ids::SPGR_CONTAINER {
            let mut nested = parse_spgr_container(s, &child, depth + 1).into_iter();
            if let Some(mut own) = nested.next() {
                own.children = nested.map(Rc::new).collect();
                shapes.push(own);
            }
        }
    }
    shapes
}

/// The top-level shapes of a drawing, the patriarch unwrapped.
pub fn parse_drawing(s: &[u8], dg: &Rec) -> Vec<Rc<Shape>> {
    let mut shapes = Vec::new();
    for child in lenient_in(s, dg) {
        if child.typ == ids::SPGR_CONTAINER {
            for shape in parse_spgr_container(s, &child, 0) {
                if shape.flags & fsp::PATRIARCH != 0 {
                    shapes.extend(shape.children.iter().cloned());
                } else {
                    shapes.push(Rc::new(shape));
                }
            }
        } else if child.typ == ids::SP_CONTAINER {
            shapes.push(Rc::new(parse_sp_container(s, &child)));
        }
    }
    shapes
}

/* ---------- pictures ---------- */

#[derive(Clone, Copy, Debug, PartialEq)]
pub enum MediaType {
    Png,
    Jpeg,
    Emf,
    Wmf,
    Bmp,
    Tiff,
}

impl MediaType {
    pub fn extension(self) -> &'static str {
        match self {
            MediaType::Png => "png",
            MediaType::Jpeg => "jpeg",
            MediaType::Emf => "emf",
            MediaType::Wmf => "wmf",
            MediaType::Bmp => "bmp",
            MediaType::Tiff => "tiff",
        }
    }
    pub fn index(self) -> u32 {
        self as u32
    }
}

/// A picture's bytes: a range of the Pictures stream, or decoded bytes.
pub enum MediaBytes {
    Range(usize, usize),
    Owned(Vec<u8>),
}

pub struct Media {
    pub media_type: MediaType,
    pub bytes: MediaBytes,
}

impl Media {
    pub fn bytes<'a>(&'a self, pictures: &'a [u8]) -> &'a [u8] {
        match &self.bytes {
            MediaBytes::Range(a, b) => &pictures[*a..*b],
            MediaBytes::Owned(v) => v,
        }
    }
}

struct BlipKind {
    media_type: Option<MediaType>,
    metafile: bool,
    two_uid: &'static [u16],
}

fn blip_kind(typ: u16) -> Option<BlipKind> {
    let (media_type, metafile, two_uid): (Option<MediaType>, bool, &'static [u16]) = match typ {
        0xf01a => (Some(MediaType::Emf), true, &[0x3d5]),
        0xf01b => (Some(MediaType::Wmf), true, &[0x217]),
        0xf01c => (None, true, &[0x543]),
        0xf01d => (Some(MediaType::Jpeg), false, &[0x46b, 0x6e3]),
        0xf01e => (Some(MediaType::Png), false, &[0x6e1]),
        0xf01f => (Some(MediaType::Bmp), false, &[0x7a9]),
        0xf029 => (Some(MediaType::Tiff), false, &[0x6e5]),
        0xf02a => (Some(MediaType::Jpeg), false, &[0x46b, 0x6e3]),
        _ => return None,
    };
    Some(BlipKind {
        media_type,
        metafile,
        two_uid,
    })
}

pub fn is_blip_record_at(bytes: &[u8], offset: i64) -> bool {
    if offset < 0 || offset as u64 + 8 > bytes.len() as u64 {
        return false;
    }
    let o = offset as usize;
    blip_kind(u16_at(bytes, o + 2)).is_some() && u16_at(bytes, o) & 0xf == 0
}

/// A DIB blip plus the 14-byte file header that makes it a .bmp.
fn dib_to_bmp(dib: &[u8]) -> Option<Vec<u8>> {
    if dib.len() < 40 {
        return None;
    }
    let header_size = u32_at(dib, 0) as u64;
    let bit_count = u16_at(dib, 14) as u32;
    let compression = u32_at(dib, 16);
    let colors_used = u32_at(dib, 32) as u64;
    let mut color_table: u64 = 0;
    if bit_count <= 8 {
        let n = if colors_used != 0 {
            colors_used
        } else {
            1u64 << bit_count
        };
        color_table = n * 4;
    }
    if compression == 3 && header_size == 40 {
        color_table += 12;
    }
    let mut out = Vec::new();
    out.try_reserve_exact(14 + dib.len()).ok()?;
    out.extend_from_slice(&[0x42, 0x4d]);
    out.extend_from_slice(&((14 + dib.len()) as u32).to_le_bytes());
    out.extend_from_slice(&[0, 0, 0, 0]);
    out.extend_from_slice(&((14 + header_size + color_table) as u32).to_le_bytes());
    out.extend_from_slice(dib);
    Some(out)
}

/// `readBlip`: one OfficeArtBlip record (none for PICT or damaged data).
pub fn read_blip(bytes: &[u8], offset: usize) -> Option<Media> {
    if offset as u64 + 8 > bytes.len() as u64 {
        return None;
    }
    let head = u16_at(bytes, offset);
    let typ = u16_at(bytes, offset + 2);
    let length = u32_at(bytes, offset + 4) as u64;
    let start = offset as u64 + 8;
    let end = (start + length).min(bytes.len() as u64);
    let kind = blip_kind(typ)?;
    let media_type = kind.media_type?;
    let instance = head >> 4;
    let mut data_start = start
        + if kind.two_uid.contains(&instance) {
            32
        } else {
            16
        };
    let payload;
    if kind.metafile {
        if data_start + 34 > end {
            return None;
        }
        let cb_save = u32_at(bytes, data_start as usize + 28) as u64;
        let compression = bytes[data_start as usize + 32];
        data_start += 34;
        let raw_end = data_start + cb_save.min(end - data_start);
        let raw = &bytes[data_start as usize..raw_end as usize];
        if compression == 0 {
            payload = MediaBytes::Owned(flate::unzlib(raw).ok()?);
        } else {
            payload = MediaBytes::Range(data_start as usize, raw_end as usize);
        }
        let empty = match &payload {
            MediaBytes::Owned(v) => v.is_empty(),
            MediaBytes::Range(a, b) => a == b,
        };
        if empty {
            return None;
        }
    } else {
        data_start += 1;
        if data_start >= end {
            return None;
        }
        if media_type == MediaType::Bmp {
            payload = MediaBytes::Owned(dib_to_bmp(&bytes[data_start as usize..end as usize])?);
        } else {
            payload = MediaBytes::Range(data_start as usize, end as usize);
        }
    }
    Some(Media {
        media_type,
        bytes: payload,
    })
}

/// The picture store: FBSE foDelay offsets (1-based `pib`), or the blips in stream order.
pub struct PictureStore<'a> {
    pictures: Option<&'a [u8]>,
    pub offsets: Vec<i64>,
    cache: Vec<Option<Option<Rc<Media>>>>,
}

impl<'a> PictureStore<'a> {
    pub fn new(pictures: Option<&'a [u8]>, dgg: Option<(&[u8], Rec)>) -> Self {
        let mut offsets = Vec::new();
        if let Some((stream, rec)) = dgg {
            for child in lenient_in(stream, &rec) {
                if child.typ != ids::BSTORE_CONTAINER {
                    continue;
                }
                for entry in lenient_in(stream, &child) {
                    if entry.typ != ids::FBSE || entry.length < 36 {
                        offsets.push(-1);
                        continue;
                    }
                    offsets.push(u32_at(stream, entry.offset + 28) as i64);
                }
            }
        }
        if offsets.is_empty() {
            if let Some(p) = pictures {
                let mut at: u64 = 0;
                while at + 8 <= p.len() as u64 {
                    if !is_blip_record_at(p, at as i64) {
                        break;
                    }
                    offsets.push(at as i64);
                    at += 8 + u32_at(p, at as usize + 4) as u64;
                }
            }
        }
        let cache = (0..offsets.len()).map(|_| None).collect();
        PictureStore {
            pictures,
            offsets,
            cache,
        }
    }

    pub fn pictures(&self) -> &'a [u8] {
        self.pictures.unwrap_or(&[])
    }

    /// The picture a `pib` names, decoded once.
    pub fn get(&mut self, pib: u32) -> Option<Rc<Media>> {
        let pictures = self.pictures?;
        if pib == 0 || pib as usize > self.offsets.len() {
            return None;
        }
        let slot = pib as usize - 1;
        if let Some(cached) = &self.cache[slot] {
            return cached.clone();
        }
        let offset = self.offsets[slot];
        let media = if is_blip_record_at(pictures, offset) {
            read_blip(pictures, offset as usize).map(Rc::new)
        } else {
            None
        };
        self.cache[slot] = Some(media.clone());
        media
    }
}

/* ---------- colours ---------- */

/// 8 RRGGBB colours: background, text, shadow, title, fill, accent, hyperlink, followed.
#[derive(Clone, Copy, Debug, PartialEq)]
pub struct Scheme(pub [u32; 8]);

pub const DEFAULT_SCHEME: Scheme = Scheme([
    0xffffff, 0x000000, 0x808080, 0x000000, 0x00cc99, 0x3333cc, 0xccccff, 0xb2b2b2,
]);

impl Scheme {
    pub fn at(&self, index: u32) -> u32 {
        self.0[(index % 8) as usize]
    }
}

#[derive(Clone, Copy, Default)]
pub struct SysContext {
    pub fill: Option<u32>,
    pub back: Option<u32>,
    pub line: Option<u32>,
}

impl SysContext {
    pub fn of(props: &Props) -> Self {
        SysContext {
            fill: props.get(opt::FILL_COLOR),
            back: props.get(opt::FILL_BACK_COLOR),
            line: props.get(opt::LINE_COLOR),
        }
    }
}

fn bgr(value: u32) -> u32 {
    ((value & 0xff) << 16) | (value & 0xff00) | ((value >> 16) & 0xff)
}

/// An OfficeArt COLORREF (0xBBGGRR + flag byte) as 0xRRGGBB against a scheme.
pub fn office_art_color(value: u32, scheme: &Scheme, ctx: &SysContext, depth: u32) -> Option<u32> {
    let flags = (value >> 24) & 0xff;
    if flags & 0x08 != 0 {
        return Some(scheme.at(value & 0xff));
    }
    if flags & 0x10 != 0 {
        if depth > 2 {
            return None;
        }
        let which = value & 0xff;
        let modifier = (value >> 8) & 0xff;
        let param = (value >> 16) & 0xff;
        let (source, slot) = match which {
            0xf0 | 0xf7 | 0xf4 => (ctx.fill, 4),
            0xf5 => (ctx.back, 4),
            0xf2 | 0xf6 => (ctx.line, 1),
            0xf1 => (ctx.line.or(ctx.fill), 4),
            0xf3 => (None, 2),
            _ => return None,
        };
        let base = match source {
            None => scheme.0[slot],
            Some(v) => office_art_color(v, scheme, ctx, depth + 1)?,
        };
        return Some(modify_color(base, modifier, param));
    }
    if flags & 0x01 != 0 {
        return None;
    }
    Some(bgr(value))
}

/// The system-colour modifiers: 1 darken, 2 lighten, 3 add, 4 subtract, 5 reverse-subtract gray.
fn modify_color(rgb: u32, modifier: u32, param: u32) -> u32 {
    if !(1..=5).contains(&modifier) {
        return rgb;
    }
    let p = param as f64;
    let mut out = 0u32;
    for shift in [16, 8, 0] {
        let c = ((rgb >> shift) & 0xff) as f64;
        let v = match modifier {
            1 => (c * p) / 255.0,
            2 => 255.0 - ((255.0 - c) * p) / 255.0,
            3 => c + p,
            4 => c - p,
            _ => p - c,
        };
        let v = num::max(0.0, num::min(255.0, num::round(v)));
        out |= (v as u32) << shift;
    }
    out
}

/// A ColorIndexStruct: index 0xFE the literal RGB, 0xFF none, else a scheme slot.
pub fn color_index_color(value: u32, scheme: &Scheme) -> Option<u32> {
    let index = (value >> 24) & 0xff;
    if index == 0xfe {
        return Some(bgr(value));
    }
    if index == 0xff {
        return None;
    }
    Some(scheme.at(index))
}

/* ---------- geometry ---------- */

/// msosp shape type → DrawingML preset
pub fn preset_of(shape_type: u16) -> Option<&'static str> {
    Some(match shape_type {
        1 => "rect",
        2 => "roundRect",
        3 => "ellipse",
        4 => "diamond",
        5 => "triangle",
        6 => "rtTriangle",
        7 => "parallelogram",
        8 => "trapezoid",
        9 => "hexagon",
        10 => "octagon",
        11 => "plus",
        12 => "star5",
        13 | 14 => "rightArrow",
        15 => "homePlate",
        16 => "cube",
        17 => "wedgeRoundRectCallout",
        18 => "star16",
        19 => "arc",
        20 => "line",
        21 => "plaque",
        22 => "can",
        23 => "donut",
        32 => "straightConnector1",
        33 => "bentConnector2",
        34 => "bentConnector3",
        35 => "bentConnector4",
        36 => "bentConnector5",
        37 => "curvedConnector2",
        38 => "curvedConnector3",
        39 => "curvedConnector4",
        40 => "curvedConnector5",
        41 => "callout1",
        42 => "callout2",
        43 => "callout3",
        44 => "accentCallout1",
        45 => "accentCallout2",
        46 => "accentCallout3",
        47 => "borderCallout1",
        48 => "borderCallout2",
        49 => "borderCallout3",
        50 => "accentBorderCallout1",
        51 => "accentBorderCallout2",
        52 => "accentBorderCallout3",
        53 => "ribbon",
        54 => "ribbon2",
        55 => "chevron",
        56 => "pentagon",
        57 => "noSmoking",
        58 => "star8",
        59 => "star16",
        60 => "star32",
        61 => "wedgeRectCallout",
        62 => "wedgeRoundRectCallout",
        63 => "wedgeEllipseCallout",
        64 => "wave",
        65 => "foldedCorner",
        66 => "leftArrow",
        67 => "downArrow",
        68 => "upArrow",
        69 => "leftRightArrow",
        70 => "upDownArrow",
        71 => "irregularSeal1",
        72 => "irregularSeal2",
        73 => "lightningBolt",
        74 => "heart",
        75 => "rect",
        76 => "quadArrow",
        77 => "leftArrowCallout",
        78 => "rightArrowCallout",
        79 => "upArrowCallout",
        80 => "downArrowCallout",
        81 => "leftRightArrowCallout",
        82 => "upDownArrowCallout",
        83 => "quadArrowCallout",
        84 => "bevel",
        85 => "leftBracket",
        86 => "rightBracket",
        87 => "leftBrace",
        88 => "rightBrace",
        89 => "leftUpArrow",
        90 => "bentUpArrow",
        91 => "bentArrow",
        92 => "star24",
        93 => "stripedRightArrow",
        94 => "notchedRightArrow",
        95 => "blockArc",
        96 => "smileyFace",
        97 => "verticalScroll",
        98 => "horizontalScroll",
        99 => "circularArrow",
        101 => "uturnArrow",
        102 => "curvedRightArrow",
        103 => "curvedLeftArrow",
        104 => "curvedUpArrow",
        105 => "curvedDownArrow",
        106 => "cloudCallout",
        107 => "ellipseRibbon",
        108 => "ellipseRibbon2",
        109 => "flowChartProcess",
        110 => "flowChartDecision",
        111 => "flowChartInputOutput",
        112 => "flowChartPredefinedProcess",
        113 => "flowChartInternalStorage",
        114 => "flowChartDocument",
        115 => "flowChartMultidocument",
        116 => "flowChartTerminator",
        117 => "flowChartPreparation",
        118 => "flowChartManualInput",
        119 => "flowChartManualOperation",
        120 => "flowChartConnector",
        121 => "flowChartPunchedCard",
        122 => "flowChartPunchedTape",
        123 => "flowChartSummingJunction",
        124 => "flowChartOr",
        125 => "flowChartCollate",
        126 => "flowChartSort",
        127 => "flowChartExtract",
        128 => "flowChartMerge",
        129 => "flowChartOfflineStorage",
        130 => "flowChartOnlineStorage",
        131 => "flowChartMagneticTape",
        132 => "flowChartMagneticDisk",
        133 => "flowChartMagneticDrum",
        134 => "flowChartDisplay",
        135 => "flowChartDelay",
        176 => "flowChartAlternateProcess",
        177 => "flowChartOffpageConnector",
        178 => "callout1",
        179 => "accentCallout1",
        180 => "borderCallout1",
        181 => "accentBorderCallout1",
        182 => "leftRightUpArrow",
        183 => "sun",
        184 => "moon",
        185 => "bracketPair",
        186 => "bracePair",
        187 => "star4",
        188 => "doubleWave",
        189 => "actionButtonBlank",
        190 => "actionButtonHome",
        191 => "actionButtonHelp",
        192 => "actionButtonInformation",
        193 => "actionButtonForwardNext",
        194 => "actionButtonBackPrevious",
        195 => "actionButtonEnd",
        196 => "actionButtonBeginning",
        197 => "actionButtonReturn",
        198 => "actionButtonDocument",
        199 => "actionButtonSound",
        200 => "actionButtonMovie",
        202 => "rect",
        _ => return None,
    })
}

#[derive(Clone, Copy, Debug, PartialEq)]
pub enum CommandKind {
    Move,
    Line,
    Curve,
    Close,
}

impl CommandKind {
    pub fn name(self) -> &'static str {
        match self {
            CommandKind::Move => "move",
            CommandKind::Line => "line",
            CommandKind::Curve => "curve",
            CommandKind::Close => "close",
        }
    }
}

#[derive(Clone, Debug)]
pub struct PathCommand {
    pub kind: CommandKind,
    pub points: Vec<(f64, f64)>,
}

#[derive(Clone, Debug)]
pub struct CustomPath {
    pub width: f64,
    pub height: f64,
    pub commands: Vec<PathCommand>,
}

/// An OfficeArt array: (count, allocated, element size), then the elements.
fn read_array(bytes: &[u8]) -> Option<(usize, usize, &[u8])> {
    if bytes.len() < 6 {
        return None;
    }
    let count = u16_at(bytes, 0) as usize;
    let mut size = u16_at(bytes, 4) as usize;
    if size == 0xfff0 {
        size = 4;
    }
    if size == 0 || count * size > bytes.len() - 6 {
        return None;
    }
    Some((count, size, &bytes[6..6 + count * size]))
}

/// The two properties a shape reads its geometry from, with the stream they point into.
pub struct Geo<'a> {
    pub stream: &'a [u8],
    pub props: &'a Props,
    pub complex: &'a Complex,
}

/// A freeform's path from pVertices + pSegmentInfo.
pub fn freeform_path(g: &Geo) -> Option<CustomPath> {
    let vertex_bytes = g.complex.get(g.stream, opt::P_VERTICES)?;
    let (count, size, data) = read_array(vertex_bytes)?;
    if count == 0 {
        return None;
    }
    let mut points = Vec::with_capacity(count);
    for index in 0..count {
        let at = index * size;
        if size >= 8 {
            points.push((i32_at(data, at) as f64, i32_at(data, at + 4) as f64));
        } else {
            points.push((i16_at(data, at) as f64, i16_at(data, at + 2) as f64));
        }
    }
    let width = g.props.get(opt::GEO_RIGHT).unwrap_or(21600) as f64;
    let height = g.props.get(opt::GEO_BOTTOM).unwrap_or(21600) as f64;
    let mut commands = Vec::new();
    let segments = g
        .complex
        .get(g.stream, opt::P_SEGMENT_INFO)
        .and_then(read_array);
    let Some((seg_count, _, seg_data)) = segments else {
        commands.push(PathCommand {
            kind: CommandKind::Move,
            points: vec![points[0]],
        });
        commands.push(PathCommand {
            kind: CommandKind::Line,
            points: points[1..].to_vec(),
        });
        commands.push(PathCommand {
            kind: CommandKind::Close,
            points: Vec::new(),
        });
        return Some(CustomPath {
            width,
            height,
            commands,
        });
    };
    let mut cursor = 0usize;
    let mut open = false;
    for index in 0..seg_count {
        let word = u16_at(seg_data, index * 2);
        let kind = word >> 13;
        let n = (word & 0x1fff) as usize;
        if kind == 4 {
            break;
        }
        if kind == 2 {
            if cursor < points.len() {
                commands.push(PathCommand {
                    kind: CommandKind::Move,
                    points: vec![points[cursor]],
                });
                cursor += 1;
                open = true;
            }
            continue;
        }
        if kind == 3 {
            if open {
                commands.push(PathCommand {
                    kind: CommandKind::Close,
                    points: Vec::new(),
                });
            }
            open = false;
            continue;
        }
        if kind == 0 || kind == 1 {
            let per = if kind == 1 { 3 } else { 1 };
            let take = (n * per).min(points.len() - cursor);
            if take == 0 {
                continue;
            }
            if !open {
                commands.push(PathCommand {
                    kind: CommandKind::Move,
                    points: vec![points[cursor.saturating_sub(1)]],
                });
                open = true;
            }
            commands.push(PathCommand {
                kind: if kind == 1 {
                    CommandKind::Curve
                } else {
                    CommandKind::Line
                },
                points: points[cursor..cursor + take].to_vec(),
            });
            cursor += take;
        }
    }
    if commands.is_empty() {
        return None;
    }
    Some(CustomPath {
        width: if width == 0.0 { 21600.0 } else { width },
        height: if height == 0.0 { 21600.0 } else { height },
        commands,
    })
}

pub struct ArcGeometry {
    pub bbox: Rect,
    pub ellipse: Rect,
    pub start: (f64, f64),
    pub end: (f64, f64),
}

/// msosptArc's ellipse and sweep in its own geometry space.
pub fn arc_geometry(g: &Geo) -> ArcGeometry {
    let bbox = Rect {
        left: g.props.get(opt::GEO_LEFT).unwrap_or(0) as f64,
        top: g.props.get(opt::GEO_TOP).unwrap_or(0) as f64,
        right: g.props.get(opt::GEO_RIGHT).unwrap_or(21600) as f64,
        bottom: g.props.get(opt::GEO_BOTTOM).unwrap_or(21600) as f64,
    };
    if let Some((count, size, data)) = g
        .complex
        .get(g.stream, opt::P_VERTICES)
        .and_then(read_array)
    {
        if count >= 4 {
            let point = |index: usize| -> (f64, f64) {
                let at = index * size;
                if size >= 8 {
                    (i32_at(data, at) as f64, i32_at(data, at + 4) as f64)
                } else {
                    (u16_at(data, at) as f64, u16_at(data, at + 2) as f64)
                }
            };
            let (left, top) = point(0);
            let (right, bottom) = point(1);
            if right != left && bottom != top {
                return ArcGeometry {
                    bbox,
                    ellipse: Rect {
                        left,
                        top,
                        right,
                        bottom,
                    },
                    start: point(2),
                    end: point(3),
                };
            }
        }
    }
    ArcGeometry {
        bbox,
        ellipse: Rect {
            left: -21600.0,
            top: 0.0,
            right: 21600.0,
            bottom: 43200.0,
        },
        start: (0.0, 0.0),
        end: (21600.0, 21600.0),
    }
}

/// An OfficeArt boolean property set: the high word says which low bits are in use.
pub fn bool_prop(props: &Props, pid: u16, bit: u32) -> Option<bool> {
    let value = props.get(pid)?;
    if value & (bit << 16) == 0 {
        return None;
    }
    Some(value & bit != 0)
}

/// A 16.16 fixed-point property.
pub fn fixed_prop(value: u32) -> f64 {
    (value as i32) as f64 / 65536.0
}
