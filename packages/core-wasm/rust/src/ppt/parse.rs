//! The presentation model (ppt.ts): the change directory, the document's
//! fonts, styles, masters and picture store, and every slide's shapes, in
//! the order and with the values the TypeScript produced.

use super::code;
use super::escher::{
    arc_geometry, bool_prop, fixed_prop, freeform_path, fsp, ids, office_art_color, opt,
    parse_drawing, preset_of, Complex, CustomPath, Geo, Media, MediaType, PictureStore, Props,
    Rect, Scheme, Shape, SysContext, DEFAULT_SCHEME,
};
use super::metro;
use super::num::{self, round, wrap360};
use super::patterns;
use super::records::{
    i32_at, lenient, lenient_in, raw_text_chars, raw_text_of, record_at, text_of, types, u16_at,
    u32_at, walk, Rec,
};
use super::style::{
    levels_for_text, parse_font_collection, parse_master_style, parse_style_runs,
    parse_style_text_prop9, parse_text_ruler, resolve_text, AutoNumber, Field, Levels,
    ResolvedParagraph, ResolvedRun, StyleRuns, TextDefaults, TextRuler,
};
use super::text::{is_blank, normalize_raw, trim, units, Units};
use super::Fail;
use crate::prelude::*;
use alloc::collections::{BTreeMap, BTreeSet};
use alloc::rc::Rc;
use core::cell::RefCell;

const MAX_SLIDES: usize = 4096;
const MAX_RECORD_DEPTH: u32 = 64;
const MAX_EDIT_CHAIN: u32 = 1024;
const MAX_TEXT_SEQUENCES: usize = 100_000;
const MAX_SHAPES_PER_SLIDE: usize = 20_000;
const MAX_GROUP_DEPTH: u32 = 32;
const DEFAULT_SLIDE_WIDTH: u32 = 5760;
const DEFAULT_SLIDE_HEIGHT: u32 = 4320;
const MAX_SLIDE_MASTER_UNITS: u32 = 1_000_000;
pub const EMU_PER_MASTER_UNIT: f64 = 914400.0 / 576.0;
const CURRENT_USER_TOKEN: u32 = 0xe391c05f;
pub const ENCRYPTED_CURRENT_USER_TOKEN: u32 = 0xf3d1c4df;

/// How deep the TypeScript's unbounded recursions (a chain of title masters,
/// ProgTags nested in ProgTags) went before its call stack ran out.
pub const MAX_JS_RECURSION: u32 = super::MAX_JS_RECURSION;

/* ---------- the model ---------- */

#[derive(Clone, Debug)]
pub enum Alpha {
    /// no `alpha` key (the default slide background)
    Absent,
    /// `alpha: undefined`
    Unset,
    Value(f64),
}

#[derive(Clone, Debug)]
pub struct Radial {
    pub shape: bool,
    pub l: f64,
    pub t: f64,
    pub r: f64,
    pub b: f64,
}

#[derive(Clone, Debug)]
pub enum Fill {
    Solid {
        color: u32,
        alpha: Alpha,
    },
    Gradient {
        stops: Vec<(f64, u32)>,
        angle: f64,
        radial: Option<Radial>,
    },
    Picture {
        pib: u32,
        tile: bool,
    },
    Pattern {
        preset: &'static str,
        fg: u32,
        bg: u32,
    },
    Background,
}

#[derive(Clone, Debug)]
pub struct Line {
    pub color: u32,
    pub width: u32,
    pub dash: Option<&'static str>,
    pub compound: Option<&'static str>,
}

#[derive(Clone, Debug)]
pub struct TextBody {
    pub kind: i32,
    pub paragraphs: Vec<ResolvedParagraph>,
    pub insets: [u32; 4],
    pub anchor: &'static str,
    pub anchor_center: bool,
    pub wrap: bool,
    pub autofit: bool,
    pub vertical: Option<&'static str>,
}

#[derive(Clone, Copy, Debug)]
pub struct Geometry {
    pub x: f64,
    pub y: f64,
    pub cx: f64,
    pub cy: f64,
}

#[derive(Clone, Debug)]
pub struct Placement {
    pub geo: Geometry,
    pub rotation: f64,
    pub flip_h: bool,
    pub flip_v: bool,
}

#[derive(Clone, Debug)]
pub enum AnyShape {
    Shape {
        at: Placement,
        /// a text box made from an outline entry no shape claimed: no geometry keys
        outline: bool,
        preset: Option<&'static str>,
        path: Option<CustomPath>,
        adjust: Option<(f64, f64)>,
        fill: Option<Fill>,
        line: Option<Line>,
        text: Option<TextBody>,
    },
    Picture {
        at: Placement,
        pib: u32,
        line: Option<Line>,
        crop: Option<[f64; 4]>,
        transparent: Option<u32>,
    },
}

pub struct Slide {
    pub text_sequences: Vec<(i32, Units)>,
    pub shapes: Vec<AnyShape>,
    pub background: Fill,
}

pub struct Presentation<'a> {
    pub slides: Vec<Slide>,
    pub slide_width: u32,
    pub slide_height: u32,
    pub pictures: RefCell<PictureStore<'a>>,
}

/* ---------- the change directory ---------- */

pub struct CurrentUserInfo {
    pub header_token: u32,
    pub edit_offset: Option<u32>,
}

/// The CurrentUserAtom's headerToken and offsetToCurrentEdit.
pub fn current_user_info(current_user: &[u8]) -> Result<Option<CurrentUserInfo>, Fail> {
    for rec in walk(current_user, 0, current_user.len()) {
        let rec = rec?;
        if rec.typ != types::CURRENT_USER_ATOM {
            continue;
        }
        let payload = rec.payload(current_user);
        if payload.len() < 12 {
            return Ok(Some(CurrentUserInfo {
                header_token: 0,
                edit_offset: None,
            }));
        }
        let edit = u32_at(payload, 8);
        return Ok(Some(CurrentUserInfo {
            header_token: u32_at(payload, 4),
            edit_offset: if edit == 0 { None } else { Some(edit) },
        }));
    }
    Ok(None)
}

#[derive(Default)]
struct Directory {
    /// in insertion order (what `directory.values()` walks)
    entries: Vec<u32>,
    by_id: BTreeMap<u32, u32>,
}

impl Directory {
    fn get(&self, id: u32) -> Option<u32> {
        self.by_id.get(&id).copied()
    }
    fn insert(&mut self, id: u32, offset: u32) {
        self.by_id.insert(id, offset);
        self.entries.push(offset);
    }
}

fn build_persist_chain(
    document: &[u8],
    current_user: Option<&[u8]>,
) -> Result<(Directory, Option<u32>), Fail> {
    let mut directory = Directory::default();
    let mut doc_persist_id = None;
    let info = match current_user {
        Some(cu) => current_user_info(cu)?,
        None => None,
    };
    let Some(info) = info else {
        return Ok((directory, doc_persist_id));
    };
    if info.header_token != CURRENT_USER_TOKEN || info.edit_offset.is_none() {
        return Ok((directory, doc_persist_id));
    }
    let mut edit_offset = info.edit_offset;
    let mut edits = 0;
    while let Some(offset) = edit_offset {
        if edits >= MAX_EDIT_CHAIN {
            break;
        }
        let edit = record_at(document, offset as u64);
        let Some(edit) = edit.filter(|e| e.typ == types::USER_EDIT_ATOM && e.length >= 28) else {
            if edits == 0 {
                let mut detail = b"no UserEditAtom at ".to_vec();
                num::write_u(&mut detail, offset as u64);
                return Err(Fail::legacy_detail(code::BAD_PERSIST, detail));
            }
            break;
        };
        let p = edit.payload(document);
        if edits == 0 {
            let doc_ref = u32_at(p, 16);
            if doc_ref > 0 {
                doc_persist_id = Some(doc_ref);
            }
        }
        read_persist_directory(document, u32_at(p, 12), &mut directory)?;
        let next = u32_at(p, 8);
        edit_offset = if next == 0 { None } else { Some(next) };
        edits += 1;
    }
    Ok((directory, doc_persist_id))
}

fn read_persist_directory(
    document: &[u8],
    offset: u32,
    directory: &mut Directory,
) -> Result<(), Fail> {
    let mut at = offset as u64;
    for _ in 0..MAX_EDIT_CHAIN {
        let Some(rec) = record_at(document, at) else {
            return Ok(());
        };
        if rec.typ != types::PERSIST_PTR_INCREMENTAL_BLOCK {
            return Ok(());
        }
        let p = rec.payload(document);
        let mut cursor = 0usize;
        while cursor + 4 <= p.len() {
            let header = u32_at(p, cursor);
            cursor += 4;
            let persist_id = header & 0xfffff;
            let count = (header >> 20) as usize;
            if count == 0 || cursor + count * 4 > p.len() {
                return Err(Fail::legacy_detail(
                    code::BAD_PERSIST,
                    b"a persist directory entry runs off its block".to_vec(),
                ));
            }
            for index in 0..count {
                let stream_offset = u32_at(p, cursor);
                cursor += 4;
                let id = persist_id + index as u32;
                if (stream_offset as usize) < document.len() && directory.get(id).is_none() {
                    directory.insert(id, stream_offset);
                }
            }
        }
        at = rec.end() as u64;
    }
    Ok(())
}

/* ---------- document-wide context ---------- */

struct TextField {
    position: i32,
    field: Field,
}

struct OutlineEntry {
    kind: i32,
    raw: Units,
    styles: Option<Rc<StyleRuns>>,
    ruler: Option<Rc<TextRuler>>,
    fields: Rc<Vec<TextField>>,
    auto_numbers: Option<Rc<Vec<Option<AutoNumber>>>>,
}

fn meta_char_field(s: &[u8], rec: &Rec) -> Option<TextField> {
    let field = match rec.typ {
        0x0fd8 => Field::SlideNum,
        0x0ff7 | 0x0ff8 | 0x1015 => Field::DateTime,
        0x0ff9 => Field::Header,
        0x0ffa => Field::Footer,
        _ => return None,
    };
    if rec.length < 4 {
        return None;
    }
    Some(TextField {
        position: i32_at(s, rec.offset),
        field,
    })
}

#[derive(Clone, Copy)]
struct SlideAtomInfo {
    master_id_ref: u32,
    master_objects: bool,
    master_scheme: bool,
    master_background: bool,
}

struct MasterInfo {
    shapes: Vec<Rc<Shape>>,
    scheme: Option<Scheme>,
    styles: BTreeMap<u16, Levels>,
    placeholders: BTreeMap<u32, Rc<Shape>>,
    background: Option<Fill>,
}

struct Doc<'a> {
    stream: &'a [u8],
    fonts: Vec<Rc<Units>>,
    doc_styles: BTreeMap<u16, Levels>,
    pictures: RefCell<PictureStore<'a>>,
    masters: RefCell<BTreeMap<usize, Rc<MasterInfo>>>,
    master_persist_ids: BTreeMap<u32, u32>,
    masters_in_progress: RefCell<BTreeSet<u32>>,
    directory: Directory,
    slide_width: u32,
    slide_height: u32,
}

impl Doc<'_> {
    fn at(&self, persist_id: u32) -> Option<Rec> {
        record_at(self.stream, self.directory.get(persist_id)? as u64)
    }
}

struct ShapeContext<'a> {
    scheme: Scheme,
    master: Option<Rc<MasterInfo>>,
    outline: &'a [OutlineEntry],
    outline_used: BTreeSet<usize>,
    is_master: bool,
    stacked: u32,
}

/// The presentation: slide size, slide order, and each slide's shapes.
pub fn parse_presentation<'a>(
    document: &'a [u8],
    current_user: Option<&[u8]>,
    picture_stream: Option<&'a [u8]>,
) -> Result<Presentation<'a>, Fail> {
    let (directory, doc_persist_id) = build_persist_chain(document, current_user)?;
    let chained = !directory.entries.is_empty();

    let mut document_record = None;
    if let Some(id) = doc_persist_id {
        let rec = directory
            .get(id)
            .and_then(|o| record_at(document, o as u64));
        match rec {
            Some(r) if r.typ == types::DOCUMENT_CONTAINER => document_record = Some(r),
            _ => {
                let mut detail = b"docPersistIdRef ".to_vec();
                num::write_u(&mut detail, id as u64);
                detail.extend_from_slice(b" is not a DocumentContainer");
                return Err(Fail::legacy_detail(code::BAD_PERSIST, detail));
            }
        }
    } else if !chained {
        for rec in walk(document, 0, document.len()) {
            let rec = rec?;
            if rec.typ == types::DOCUMENT_CONTAINER {
                document_record = Some(rec);
                break;
            }
        }
    }
    let Some(document_record) = document_record else {
        return Err(Fail::legacy_detail(
            code::CORRUPT,
            b"no DocumentContainer".to_vec(),
        ));
    };

    let mut children = Vec::new();
    for rec in walk(document, document_record.offset, document_record.end()) {
        children.push(rec?);
    }

    let mut slide_width = DEFAULT_SLIDE_WIDTH;
    let mut slide_height = DEFAULT_SLIDE_HEIGHT;
    for rec in &children {
        if rec.typ != types::DOCUMENT_ATOM || rec.length < 8 {
            continue;
        }
        let cx = u32_at(document, rec.offset);
        let cy = u32_at(document, rec.offset + 4);
        if cx > 0 && cy > 0 && cx <= MAX_SLIDE_MASTER_UNITS && cy <= MAX_SLIDE_MASTER_UNITS {
            slide_width = cx;
            slide_height = cy;
        }
    }

    let mut fonts = Vec::new();
    let mut doc_styles = BTreeMap::new();
    let mut dgg = None;
    for rec in &children {
        if rec.typ == types::ENVIRONMENT {
            for inner in lenient_in(document, rec) {
                if inner.typ == types::FONT_COLLECTION {
                    fonts = parse_font_collection(document, &inner);
                } else if inner.typ == types::TX_MASTER_STYLE_ATOM {
                    doc_styles.insert(
                        inner.instance,
                        parse_master_style(inner.payload(document), inner.instance),
                    );
                }
            }
        } else if rec.typ == types::PP_DRAWING_GROUP {
            for inner in lenient_in(document, rec) {
                if inner.typ == ids::DGG_CONTAINER {
                    dgg = Some((document, inner));
                }
            }
        }
    }
    let pictures = PictureStore::new(picture_stream, dgg);

    let mut master_persist_ids = BTreeMap::new();
    for rec in &children {
        if rec.typ != types::SLIDE_LIST_WITH_TEXT || rec.instance != 1 {
            continue;
        }
        for inner in lenient_in(document, rec) {
            if inner.typ != types::SLIDE_PERSIST_ATOM || inner.length < 16 {
                continue;
            }
            master_persist_ids.insert(
                u32_at(document, inner.offset + 12),
                u32_at(document, inner.offset),
            );
        }
    }

    let mut outline_props9 = outline_text_props9_of(document, &children)?;
    struct SlideEntry {
        persist_id_ref: u32,
        outline: Vec<OutlineEntry>,
    }
    let mut slide_entries: Vec<SlideEntry> = Vec::new();
    for rec in &children {
        if rec.typ != types::SLIDE_LIST_WITH_TEXT || rec.instance != 0 {
            continue;
        }
        let mut has_entry = false;
        // the slide id whose OutlineTextProps9 list this entry takes from (the map's own list)
        let mut props9: Option<u32> = None;
        for inner in walk(document, rec.offset, rec.end()) {
            let inner = inner?;
            if inner.typ == types::SLIDE_PERSIST_ATOM {
                if inner.length < 4 {
                    continue;
                }
                slide_entries.push(SlideEntry {
                    persist_id_ref: u32_at(document, inner.offset),
                    outline: Vec::new(),
                });
                has_entry = true;
                props9 = None;
                if inner.length >= 16 {
                    let id = u32_at(document, inner.offset + 12);
                    if outline_props9.contains_key(&id) {
                        props9 = Some(id);
                    }
                }
                continue;
            }
            let entry = if has_entry {
                slide_entries.last_mut()
            } else {
                None
            };
            if inner.typ == types::TEXT_HEADER_ATOM {
                let kind = text_kind_of(document, &inner);
                if let (Some(entry), Some(kind)) = (entry, kind) {
                    let mut auto_numbers = None;
                    if let Some(list) = props9.and_then(|id| outline_props9.get_mut(&id)) {
                        if let Some(at) = list.iter().position(|p| p.0 == kind) {
                            auto_numbers = Some(list.remove(at).1);
                        }
                    }
                    entry.outline.push(OutlineEntry {
                        kind,
                        raw: Vec::new(),
                        styles: None,
                        ruler: None,
                        fields: Rc::new(Vec::new()),
                        auto_numbers,
                    });
                }
                continue;
            }
            let last = entry.and_then(|e| e.outline.last_mut());
            if inner.typ == types::STYLE_TEXT_PROP_ATOM {
                if let Some(last) = last {
                    if last.styles.is_none() && !last.raw.is_empty() {
                        last.styles = Some(Rc::new(parse_style_runs(
                            inner.payload(document),
                            last.raw.len(),
                        )));
                    }
                }
                continue;
            }
            if inner.typ == types::TEXT_RULER_ATOM {
                if let Some(last) = last {
                    last.ruler = Some(Rc::new(parse_text_ruler(inner.payload(document))));
                }
                continue;
            }
            if let Some(field) = meta_char_field(document, &inner) {
                if let Some(last) = last {
                    Rc::get_mut(&mut last.fields)
                        .expect("fields are built before they are shared")
                        .push(field);
                }
                continue;
            }
            if inner.typ != types::TEXT_CHARS_ATOM && inner.typ != types::TEXT_BYTES_ATOM {
                continue;
            }
            if let Some(last) = last {
                if last.raw.is_empty() {
                    last.raw = raw_text_of(document, &inner);
                }
            }
        }
    }
    if slide_entries.len() > MAX_SLIDES {
        return Err(too_many_slides());
    }

    let doc = Doc {
        stream: document,
        fonts,
        doc_styles,
        pictures: RefCell::new(pictures),
        masters: RefCell::new(BTreeMap::new()),
        master_persist_ids,
        masters_in_progress: RefCell::new(BTreeSet::new()),
        directory,
        slide_width,
        slide_height,
    };

    let mut master_records: Vec<Rec> = Vec::new();
    if chained {
        for &offset in &doc.directory.entries {
            if let Some(rec) = record_at(document, offset as u64) {
                if rec.typ == types::MAIN_MASTER_CONTAINER {
                    master_records.push(rec);
                }
            }
        }
    } else {
        for rec in walk(document, 0, document.len()) {
            let rec = rec?;
            if rec.typ == types::MAIN_MASTER_CONTAINER {
                master_records.push(rec);
            }
        }
    }
    master_records.sort_by_key(|r| r.offset);
    for rec in &master_records {
        let info = parse_master(&doc, rec, None)?;
        doc.masters.borrow_mut().insert(rec.offset, Rc::new(info));
    }
    let first_master = master_records
        .first()
        .and_then(|r| doc.masters.borrow().get(&r.offset).cloned());

    let mut slide_records: Vec<(Rec, Vec<OutlineEntry>)> = Vec::new();
    if chained && !slide_entries.is_empty() {
        for entry in slide_entries {
            match doc.at(entry.persist_id_ref) {
                Some(rec) if rec.typ == types::SLIDE_CONTAINER => {
                    slide_records.push((rec, entry.outline))
                }
                _ => {
                    let mut detail = b"persist id ".to_vec();
                    num::write_u(&mut detail, entry.persist_id_ref as u64);
                    return Err(Fail::legacy_detail(code::BAD_SLIDE, detail));
                }
            }
        }
    } else {
        let mut containers: Vec<Rec> = Vec::new();
        if chained {
            for &offset in &doc.directory.entries {
                if let Some(rec) = record_at(document, offset as u64) {
                    if rec.typ == types::SLIDE_CONTAINER {
                        containers.push(rec);
                    }
                }
            }
        } else {
            for rec in walk(document, 0, document.len()) {
                let rec = rec?;
                if rec.typ == types::SLIDE_CONTAINER {
                    containers.push(rec);
                }
            }
        }
        containers.sort_by_key(|r| r.offset);
        if containers.len() > MAX_SLIDES {
            return Err(too_many_slides());
        }
        let take_outlines = !chained && slide_entries.len() == containers.len();
        let mut outlines = slide_entries.into_iter();
        for rec in containers {
            let outline = if take_outlines {
                outlines.next().map(|e| e.outline).unwrap_or_default()
            } else {
                Vec::new()
            };
            slide_records.push((rec, outline));
        }
    }
    let mut slides = Vec::with_capacity(slide_records.len());
    for (rec, outline) in &slide_records {
        slides.push(parse_slide(&doc, rec, outline, first_master.clone())?);
    }
    Ok(Presentation {
        slides,
        slide_width,
        slide_height,
        pictures: doc.pictures,
    })
}

fn too_many_slides() -> Fail {
    let mut detail = b"more than ".to_vec();
    num::write_u(&mut detail, MAX_SLIDES as u64);
    detail.extend_from_slice(b" slides");
    Fail::legacy_detail(code::LIMITS_EXCEEDED, detail)
}

/* ---------- PP9 extensions ---------- */

/// the "___PPT9" binary tag extension among these records (ProgTags → ProgBinaryTag)
fn pp9_extension_of(s: &[u8], from: usize, to: usize) -> Result<Option<Rec>, Fail> {
    // the TypeScript recursed into each ProgTags; this keeps the walks it
    // had open on a stack, innermost last, and overflows at the same depth
    let ppt9 = units("___PPT9");
    let mut walks: Vec<(usize, usize)> = vec![(from, to)];
    while let Some(&mut (ref mut at, end)) = walks.last_mut() {
        let Some(rec) = lenient(s, *at, end).next() else {
            walks.pop();
            continue;
        };
        *at = rec.end();
        if rec.typ == types::PROG_TAGS {
            if walks.len() as u32 > MAX_JS_RECURSION {
                return Err(Fail::StackOverflow);
            }
            walks.push((rec.offset, rec.end()));
            continue;
        }
        if rec.typ != types::PROG_BINARY_TAG {
            continue;
        }
        let mut name = Vec::new();
        for inner in lenient_in(s, &rec) {
            if inner.typ == types::CSTRING {
                name = raw_text_chars(inner.payload(s));
            } else if inner.typ == types::BINARY_TAG_EXTENSION && name == ppt9 {
                return Ok(Some(inner));
            }
        }
    }
    Ok(None)
}

fn shape_auto_numbers_of(
    s: &[u8],
    shape: &Shape,
) -> Result<Option<Rc<Vec<Option<AutoNumber>>>>, Fail> {
    let Some(data) = shape.client_data else {
        return Ok(None);
    };
    let Some(ext) = pp9_extension_of(s, data.offset, data.end())? else {
        return Ok(None);
    };
    for rec in lenient_in(s, &ext) {
        if rec.typ == types::STYLE_TEXT_PROP9_ATOM {
            return Ok(Some(Rc::new(parse_style_text_prop9(rec.payload(s)))));
        }
    }
    Ok(None)
}

type OutlineProps9 = BTreeMap<u32, Vec<(i32, Rc<Vec<Option<AutoNumber>>>)>>;

fn outline_text_props9_of(s: &[u8], children: &[Rec]) -> Result<OutlineProps9, Fail> {
    let mut out: OutlineProps9 = BTreeMap::new();
    for rec in children {
        if rec.typ != types::PROG_TAGS && rec.typ != types::LIST {
            continue;
        }
        let Some(ext) = pp9_extension_of(s, rec.offset, rec.end())? else {
            continue;
        };
        for container in lenient_in(s, &ext) {
            if container.typ != types::OUTLINE_TEXT_PROPS9 {
                continue;
            }
            let mut header: Option<(u32, i32)> = None;
            for inner in lenient_in(s, &container) {
                if inner.typ == types::OUTLINE_TEXT_PROPS_HEADER9_ATOM && inner.length >= 8 {
                    header = Some((u32_at(s, inner.offset), u32_at(s, inner.offset + 4) as i32));
                } else if inner.typ == types::STYLE_TEXT_PROP9_ATOM {
                    if let Some((slide_id, kind)) = header.take() {
                        out.entry(slide_id)
                            .or_default()
                            .push((kind, Rc::new(parse_style_text_prop9(inner.payload(s)))));
                    }
                }
            }
        }
    }
    Ok(out)
}

/* ---------- containers ---------- */

fn slide_atom_of(s: &[u8], container: &Rec) -> Option<SlideAtomInfo> {
    for rec in lenient_in(s, container) {
        if rec.typ != types::SLIDE_ATOM || rec.length < 22 {
            continue;
        }
        let flags = u16_at(s, rec.offset + 20);
        return Some(SlideAtomInfo {
            master_id_ref: u32_at(s, rec.offset + 12),
            master_objects: flags & 0x1 != 0,
            master_scheme: flags & 0x2 != 0,
            master_background: flags & 0x4 != 0,
        });
    }
    None
}

fn scheme_of(s: &[u8], container: &Rec) -> Option<Scheme> {
    for rec in lenient_in(s, container) {
        if rec.typ != types::COLOR_SCHEME_ATOM || rec.instance != 1 || rec.length < 32 {
            continue;
        }
        let mut colors = [0u32; 8];
        for (index, color) in colors.iter_mut().enumerate() {
            let value = u32_at(s, rec.offset + index * 4) & 0xffffff;
            *color =
                office_art_color(value, &DEFAULT_SCHEME, &SysContext::default(), 0).unwrap_or(0);
        }
        return Some(Scheme(colors));
    }
    None
}

fn drawing_of(s: &[u8], container: &Rec) -> Vec<Rc<Shape>> {
    for rec in lenient_in(s, container) {
        if rec.typ != types::PP_DRAWING {
            continue;
        }
        for inner in lenient_in(s, &rec) {
            if inner.typ == ids::DG_CONTAINER {
                return parse_drawing(s, &inner);
            }
        }
    }
    Vec::new()
}

fn placeholder_type(s: &[u8], shape: &Shape) -> Option<u32> {
    let data = shape.client_data?;
    for rec in lenient_in(s, &data) {
        if rec.typ == types::OE_PLACEHOLDER_ATOM && rec.length >= 8 {
            return Some(s[rec.offset + 4] as u32);
        }
    }
    None
}

fn master_placeholder_type(slide_type: u32) -> u32 {
    match slide_type {
        13 | 17 => 1,
        15 => 3,
        14 | 18..=24 => 2,
        16 => 4,
        28 => 7,
        25 => 8,
        26 => 9,
        27 => 10,
        other => other,
    }
}

fn parse_master(doc: &Doc, rec: &Rec, parent: Option<&MasterInfo>) -> Result<MasterInfo, Fail> {
    let s = doc.stream;
    let shapes = drawing_of(s, rec);
    let mut styles = parent.map(|p| p.styles.clone()).unwrap_or_default();
    for inner in lenient_in(s, rec) {
        if inner.typ == types::TX_MASTER_STYLE_ATOM {
            styles.insert(
                inner.instance,
                parse_master_style(inner.payload(s), inner.instance),
            );
        }
    }
    let scheme = scheme_of(s, rec).or_else(|| parent.and_then(|p| p.scheme));
    let mut placeholders = parent.map(|p| p.placeholders.clone()).unwrap_or_default();
    for shape in &shapes {
        if let Some(t) = placeholder_type(s, shape) {
            placeholders.insert(t, shape.clone());
        }
    }
    if !placeholders.contains_key(&3) {
        if let Some(p) = placeholders.get(&1).cloned() {
            placeholders.insert(3, p);
        }
    }
    if !placeholders.contains_key(&4) {
        if let Some(p) = placeholders.get(&2).cloned() {
            placeholders.insert(4, p);
        }
    }
    if !placeholders.contains_key(&1) {
        if let Some(p) = placeholders.get(&3).cloned() {
            placeholders.insert(1, p);
        }
    }
    let background = background_of(doc, &shapes, &scheme.unwrap_or(DEFAULT_SCHEME))
        .or_else(|| parent.and_then(|p| p.background.clone()));
    Ok(MasterInfo {
        shapes,
        scheme,
        styles,
        placeholders,
        background,
    })
}

/// the master a SlideAtom names; a title master (a SlideContainer) is parsed
/// on first use, after the master it names in turn. The TypeScript recursed
/// down the chain; this walks it and parses on the way back up, raising the
/// same stack overflow at the same depth.
fn master_for(
    doc: &Doc,
    atom: Option<SlideAtomInfo>,
    fallback: Option<Rc<MasterInfo>>,
) -> Result<Option<Rc<MasterInfo>>, Fail> {
    // the title masters being parsed, outermost first
    let mut chain: Vec<(u32, Rec)> = Vec::new();
    let mut atom = atom;
    let mut depth = 0u32;
    let base = loop {
        if depth > MAX_JS_RECURSION {
            return Err(Fail::StackOverflow);
        }
        let Some(a) = atom.filter(|a| a.master_id_ref != 0) else {
            break fallback.clone();
        };
        let Some(rec) = doc
            .master_persist_ids
            .get(&a.master_id_ref)
            .and_then(|&id| doc.at(id))
        else {
            break fallback.clone();
        };
        if let Some(cached) = doc.masters.borrow().get(&rec.offset) {
            break Some(cached.clone());
        }
        if rec.typ != types::SLIDE_CONTAINER
            || doc.masters_in_progress.borrow().contains(&a.master_id_ref)
        {
            break fallback.clone();
        }
        doc.masters_in_progress.borrow_mut().insert(a.master_id_ref);
        chain.push((a.master_id_ref, rec));
        let own = slide_atom_of(doc.stream, &rec);
        match own {
            Some(o) if o.master_id_ref != a.master_id_ref => {
                atom = Some(o);
                depth += 1;
            }
            _ => break fallback.clone(),
        }
    };
    // a failure anywhere fails the whole parse, so what is still marked in
    // progress then no longer matters
    let mut parent = base;
    while let Some((id, rec)) = chain.pop() {
        let info = Rc::new(parse_master(doc, &rec, parent.as_deref())?);
        doc.masters.borrow_mut().insert(rec.offset, info.clone());
        doc.masters_in_progress.borrow_mut().remove(&id);
        parent = Some(info);
    }
    Ok(parent)
}

fn parse_slide(
    doc: &Doc,
    slide: &Rec,
    outline: &[OutlineEntry],
    first_master: Option<Rc<MasterInfo>>,
) -> Result<Slide, Fail> {
    let s = doc.stream;
    let atom = slide_atom_of(s, slide);
    let master = master_for(doc, atom, first_master)?;
    let own_scheme = scheme_of(s, slide);
    let master_scheme = master.as_ref().and_then(|m| m.scheme);
    let scheme = if atom.is_some_and(|a| a.master_scheme) {
        master_scheme.or(own_scheme)
    } else {
        own_scheme.or(master_scheme)
    }
    .unwrap_or(DEFAULT_SCHEME);
    let escher_shapes = drawing_of(s, slide);

    let mut ctx = ShapeContext {
        scheme,
        master: master.clone(),
        outline,
        outline_used: BTreeSet::new(),
        is_master: false,
        stacked: 0,
    };
    let mut shapes = Vec::new();
    if let Some(m) = &master {
        if atom.map_or(true, |a| a.master_objects) {
            let mut master_ctx = ShapeContext {
                scheme,
                master: master.clone(),
                outline: &[],
                outline_used: BTreeSet::new(),
                is_master: true,
                stacked: 0,
            };
            for shape in &m.shapes {
                collect_shapes(doc, &mut master_ctx, shape, None, 0, &mut shapes, None)?;
            }
        }
    }
    for shape in &escher_shapes {
        collect_shapes(doc, &mut ctx, shape, None, 0, &mut shapes, None)?;
    }

    let own_background = background_of(doc, &escher_shapes, &scheme);
    let master_background = master.as_ref().and_then(|m| m.background.clone());
    let background = if atom.is_some_and(|a| a.master_background) {
        master_background.or(own_background)
    } else {
        own_background.or(master_background)
    }
    .unwrap_or(Fill::Solid {
        color: scheme.0[0],
        alpha: Alpha::Absent,
    });

    let mut text_sequences: Vec<(i32, Units)> = Vec::new();
    let mut push = |kind: i32, text: Units| -> Result<(), Fail> {
        if trim(&text).is_empty() {
            return Ok(());
        }
        if text_sequences.len() >= MAX_TEXT_SEQUENCES {
            let mut detail = b"more than ".to_vec();
            num::write_u(&mut detail, MAX_TEXT_SEQUENCES as u64);
            detail.extend_from_slice(b" text sequences on one slide");
            return Err(Fail::legacy_detail(code::LIMITS_EXCEEDED, detail));
        }
        text_sequences.push((kind, text));
        Ok(())
    };
    for entry in outline {
        push(entry.kind, normalize_raw(&entry.raw))?;
    }
    let mut boxes = Vec::new();
    collect_text_boxes(s, slide.offset, slide.end(), 0, &mut boxes);
    for (kind, text) in boxes {
        push(kind, text)?;
    }
    for (index, entry) in outline.iter().enumerate() {
        if ctx.outline_used.contains(&index) || is_blank(&entry.raw) {
            continue;
        }
        let body = text_body_for(
            doc,
            &ctx,
            entry.kind,
            &entry.raw,
            entry.styles.as_deref(),
            &Props::default(),
            &entry.fields,
            entry.ruler.as_deref(),
            None,
            entry.auto_numbers.as_deref().map(|v| v.as_slice()),
        );
        let anchor = master.as_ref().and_then(|m| {
            m.placeholders
                .get(&master_placeholder_type(if entry.kind == 0 {
                    13
                } else {
                    14
                }))
                .and_then(|p| p.anchor)
        });
        let rect = match anchor {
            Some(a) => a,
            None => stacked_rect(doc, &mut ctx),
        };
        shapes.push(AnyShape::Shape {
            at: Placement {
                geo: rect_to_emu(&rect),
                rotation: 0.0,
                flip_h: false,
                flip_v: false,
            },
            outline: true,
            preset: None,
            path: None,
            adjust: None,
            fill: None,
            line: None,
            text: Some(body),
        });
    }
    Ok(Slide {
        text_sequences,
        shapes,
        background,
    })
}

/* ---------- shapes ---------- */

fn is_boolean_pid(pid: u16) -> bool {
    matches!(
        pid,
        opt::TEXT_BOOLEANS
            | opt::FILL_BOOLEANS
            | opt::LINE_BOOLEANS
            | opt::SHADOW_BOOLEANS
            | opt::GROUP_SHAPE_BOOLEANS
            | 0x033f
    )
}

/// A slide shape's properties over its master placeholder's; boolean sets merge bit by bit.
fn merge_props(base: &Props, own: &Props) -> Props {
    let mut out = base.clone();
    for &(pid, value) in &own.0 {
        match out.get(pid) {
            Some(inherited) if is_boolean_pid(pid) => {
                let use_mask = (value >> 16) & 0xffff;
                let merged = (inherited & !use_mask & !(use_mask << 16))
                    | (value & use_mask)
                    | (use_mask << 16);
                out.set(pid, merged);
            }
            _ => out.set(pid, value),
        }
    }
    out
}

fn stacked_rect(doc: &Doc, ctx: &mut ShapeContext) -> Rect {
    let margin = 288.0;
    let row_height = num::max(
        380.0,
        num::floor((doc.slide_height as f64 - margin * 2.0) / 6.0),
    );
    let top = margin + ctx.stacked as f64 * row_height;
    ctx.stacked += 1;
    Rect {
        left: margin,
        top,
        right: doc.slide_width as f64 - margin,
        bottom: top + row_height,
    }
}

fn rect_to_emu(rect: &Rect) -> Geometry {
    let left = num::min(rect.left, rect.right);
    let top = num::min(rect.top, rect.bottom);
    Geometry {
        x: round(left * EMU_PER_MASTER_UNIT),
        y: round(top * EMU_PER_MASTER_UNIT),
        cx: round((rect.right - rect.left).abs() * EMU_PER_MASTER_UNIT),
        cy: round((rect.bottom - rect.top).abs() * EMU_PER_MASTER_UNIT),
    }
}

fn map_child_rect(child: &Rect, bounds: &Rect, outer: &Rect) -> Option<Rect> {
    let bounds_width = bounds.right - bounds.left;
    let bounds_height = bounds.bottom - bounds.top;
    if bounds_width == 0.0 || bounds_height == 0.0 {
        return None;
    }
    let scale_x = (outer.right - outer.left) / bounds_width;
    let scale_y = (outer.bottom - outer.top) / bounds_height;
    Some(Rect {
        left: outer.left + (child.left - bounds.left) * scale_x,
        top: outer.top + (child.top - bounds.top) * scale_y,
        right: outer.left + (child.right - bounds.left) * scale_x,
        bottom: outer.top + (child.bottom - bounds.top) * scale_y,
    })
}

#[derive(Clone, Copy)]
struct GroupTransform {
    rotation: f64,
    flip_h: bool,
    flip_v: bool,
    center_x: f64,
    center_y: f64,
}

fn shape_rotation(props: &Props) -> f64 {
    match props.get(opt::ROTATION) {
        None => 0.0,
        Some(raw) => wrap360(fixed_prop(raw)),
    }
}

fn apply_group_transform(rect: &Rect, t: &GroupTransform) -> Rect {
    let mut cx = (rect.left + rect.right) / 2.0;
    let mut cy = (rect.top + rect.bottom) / 2.0;
    if t.flip_h {
        cx = 2.0 * t.center_x - cx;
    }
    if t.flip_v {
        cy = 2.0 * t.center_y - cy;
    }
    if t.rotation != 0.0 && !t.rotation.is_nan() {
        let rad = (t.rotation * core::f64::consts::PI) / 180.0;
        let dx = cx - t.center_x;
        let dy = cy - t.center_y;
        cx = t.center_x + dx * num::cos(rad) - dy * num::sin(rad);
        cy = t.center_y + dx * num::sin(rad) + dy * num::cos(rad);
    }
    let half_w = (rect.right - rect.left).abs() / 2.0;
    let half_h = (rect.bottom - rect.top).abs() / 2.0;
    Rect {
        left: cx - half_w,
        top: cy - half_h,
        right: cx + half_w,
        bottom: cy + half_h,
    }
}

fn is_quarter_turned(rotation: f64) -> bool {
    (rotation > 45.0 && rotation < 135.0) || (rotation > 225.0 && rotation < 315.0)
}

fn swap_sides(rect: &Rect) -> Rect {
    let cx = (rect.left + rect.right) / 2.0;
    let cy = (rect.top + rect.bottom) / 2.0;
    let half_w = (rect.right - rect.left).abs() / 2.0;
    let half_h = (rect.bottom - rect.top).abs() / 2.0;
    Rect {
        left: cx - half_h,
        top: cy - half_w,
        right: cx + half_h,
        bottom: cy + half_w,
    }
}

fn truthy(x: f64) -> bool {
    x != 0.0 && !x.is_nan()
}

#[allow(clippy::too_many_arguments)]
fn collect_shapes(
    doc: &Doc,
    ctx: &mut ShapeContext,
    shape: &Shape,
    rect: Option<Rect>,
    depth: u32,
    out: &mut Vec<AnyShape>,
    inherited: Option<GroupTransform>,
) -> Result<(), Fail> {
    if depth > MAX_GROUP_DEPTH || out.len() >= MAX_SHAPES_PER_SLIDE {
        return Ok(());
    }
    if shape.flags & fsp::DELETED != 0 || shape.flags & fsp::BACKGROUND != 0 {
        return Ok(());
    }
    if bool_prop(&shape.props, opt::GROUP_SHAPE_BOOLEANS, 0x02) == Some(true) {
        return Ok(());
    }
    let own = rect.or(shape.anchor);
    if shape.flags & fsp::GROUP != 0 {
        let (Some(mut own_rect), Some(bounds)) = (own, shape.group_bounds) else {
            return Ok(());
        };
        let rotation = shape_rotation(&shape.props);
        if is_quarter_turned(rotation) {
            own_rect = swap_sides(&own_rect);
        }
        let flip_h = shape.flags & fsp::FLIP_H != 0;
        let flip_v = shape.flags & fsp::FLIP_V != 0;
        let own_transform = if truthy(rotation) || flip_h || flip_v {
            Some(GroupTransform {
                rotation,
                flip_h,
                flip_v,
                center_x: (own_rect.left + own_rect.right) / 2.0,
                center_y: (own_rect.top + own_rect.bottom) / 2.0,
            })
        } else {
            None
        };
        let combined = combine_transforms(inherited, own_transform, &own_rect);
        for child in &shape.children {
            let Some(child_anchor) = child.child_anchor else {
                continue;
            };
            let Some(mut child_rect) = map_child_rect(&child_anchor, &bounds, &own_rect) else {
                continue;
            };
            if let Some(c) = &combined {
                child_rect = apply_group_transform(&child_rect, c);
            }
            collect_shapes(doc, ctx, child, Some(child_rect), depth + 1, out, combined)?;
        }
        return Ok(());
    }
    if let Some(built) = build_shape(doc, ctx, shape, own, inherited)? {
        out.push(built);
    }
    Ok(())
}

fn combine_transforms(
    outer: Option<GroupTransform>,
    inner: Option<GroupTransform>,
    inner_rect: &Rect,
) -> Option<GroupTransform> {
    let Some(outer) = outer else {
        return inner;
    };
    let center_x = (inner_rect.left + inner_rect.right) / 2.0;
    let center_y = (inner_rect.top + inner_rect.bottom) / 2.0;
    let Some(inner) = inner else {
        return Some(GroupTransform {
            center_x,
            center_y,
            ..outer
        });
    };
    let inner_rotation = if outer.flip_h != outer.flip_v {
        -inner.rotation
    } else {
        inner.rotation
    };
    Some(GroupTransform {
        rotation: wrap360(outer.rotation + inner_rotation),
        flip_h: outer.flip_h != inner.flip_h,
        flip_v: outer.flip_v != inner.flip_v,
        center_x,
        center_y,
    })
}

/// a shape with the master placeholder's properties under its own
struct Merged<'a> {
    base: &'a Shape,
    props: Props,
    complex: Complex,
}

impl Merged<'_> {
    fn geo<'a>(&'a self, stream: &'a [u8]) -> Geo<'a> {
        Geo {
            stream,
            props: &self.props,
            complex: &self.complex,
        }
    }
}

fn build_shape(
    doc: &Doc,
    ctx: &mut ShapeContext,
    raw: &Shape,
    rect: Option<Rect>,
    group: Option<GroupTransform>,
) -> Result<Option<AnyShape>, Fail> {
    let s = doc.stream;
    let placeholder = placeholder_type(s, raw);
    let mut master_type = placeholder.map(master_placeholder_type);
    if master_type.is_none() && !ctx.is_master {
        match text_kind_of_shape(s, ctx, raw) {
            Some(0) | Some(6) => master_type = Some(1),
            Some(1) | Some(5) | Some(7) | Some(8) => master_type = Some(2),
            _ => {}
        }
    }
    let inherited: Option<Rc<Shape>> = match (master_type, ctx.is_master, &ctx.master) {
        (Some(t), false, Some(m)) => m.placeholders.get(&t).cloned(),
        _ => None,
    };
    let shape = match &inherited {
        Some(inh) => {
            let mut base = inh.props.clone();
            if placeholder.is_none() {
                base.delete(opt::ANCHOR_TEXT);
            }
            let mut complex = inh.complex.clone();
            for &(pid, range) in &raw.complex.0 {
                complex.set(pid, range);
            }
            Merged {
                base: raw,
                props: merge_props(&base, &raw.props),
                complex,
            }
        }
        None => Merged {
            base: raw,
            props: raw.props.clone(),
            complex: raw.complex.clone(),
        },
    };
    let mut text = text_body_of(doc, ctx, &shape)?;
    if let (Some(t), Some(p)) = (&text, placeholder) {
        if (25..=28).contains(&p) {
            let mut plain: Units = Vec::new();
            let mut any_field = false;
            for run in t.paragraphs.iter().flat_map(|p| p.runs.iter()) {
                plain.extend_from_slice(&run.text);
                any_field |= run.field.is_some();
            }
            if trim(&plain) == [b'*' as u16] && !any_field {
                text = None;
            }
        }
    }
    let pib = shape.props.get(opt::PIB);
    let picture = pib.and_then(|p| doc.pictures.borrow_mut().get(p));

    let mut anchor = rect.or_else(|| inherited.as_ref().and_then(|i| i.anchor));
    if anchor.is_none() && text.is_some() && !ctx.is_master {
        anchor = Some(stacked_rect(doc, ctx));
    }
    let Some(anchor) = anchor else {
        return Ok(None);
    };
    if placeholder.is_some() && (ctx.is_master || (text.is_none() && picture.is_none())) {
        return Ok(None);
    }
    let mut geometry = rect_to_emu(&anchor);
    let own_rotation = shape_rotation(&shape.props);
    let own_flip_h = raw.flags & fsp::FLIP_H != 0;
    let own_flip_v = raw.flags & fsp::FLIP_V != 0;
    let rotation = match &group {
        Some(g) => {
            let mirrored = g.flip_h != g.flip_v;
            wrap360(
                g.rotation
                    + if mirrored {
                        -own_rotation
                    } else {
                        own_rotation
                    },
            )
        }
        None => own_rotation,
    };
    if is_quarter_turned(own_rotation) {
        let center_x = geometry.x + geometry.cx / 2.0;
        let center_y = geometry.y + geometry.cy / 2.0;
        core::mem::swap(&mut geometry.cx, &mut geometry.cy);
        geometry.x = round(center_x - geometry.cx / 2.0);
        geometry.y = round(center_y - geometry.cy / 2.0);
    }
    let flip_h = match &group {
        Some(g) => own_flip_h != g.flip_h,
        None => own_flip_h,
    };
    let flip_v = match &group {
        Some(g) => own_flip_v != g.flip_v,
        None => own_flip_v,
    };
    let adjust = if raw.shape_type == 19 {
        place_arc(&shape.geo(s), &mut geometry, rotation, flip_h, flip_v)
    } else {
        None
    };
    let at = Placement {
        geo: geometry,
        rotation,
        flip_h,
        flip_v,
    };
    let line = line_of(doc, ctx, raw.shape_type, &shape);
    if let Some(pib) = pib {
        if text.is_none() && (picture.is_some() || raw.shape_type == 75) {
            let crop = crop_of(&shape.props);
            let transparent = transparent_color_of(ctx, &shape.props, picture.as_deref());
            return Ok(Some(AnyShape::Picture {
                at,
                pib,
                line,
                crop,
                transparent,
            }));
        }
    }
    let fill = fill_of(doc, ctx, raw.shape_type, &shape, raw, placeholder.is_some());
    let mut preset = preset_of(raw.shape_type);
    let mut path = None;
    if raw.shape_type == 0 || preset.is_none() {
        path = freeform_path(&shape.geo(s));
        if path.is_none() {
            preset = Some("rect");
        }
    }
    if fill.is_none() && line.is_none() && text.is_none() {
        return Ok(None);
    }
    Ok(Some(AnyShape::Shape {
        at,
        outline: false,
        preset,
        path,
        adjust,
        fill,
        line,
        text,
    }))
}

/// An arc's anchor frames only the swept sector; DrawingML's `arc` frames the whole ellipse.
fn place_arc(
    g: &Geo,
    geometry: &mut Geometry,
    rotation: f64,
    flip_h: bool,
    flip_v: bool,
) -> Option<(f64, f64)> {
    let arc = arc_geometry(g);
    let bx = arc.bbox;
    let e = arc.ellipse;
    let box_w = bx.right - bx.left;
    let box_h = bx.bottom - bx.top;
    if box_w <= 0.0 || box_h <= 0.0 {
        return None;
    }
    let sx = geometry.cx / box_w;
    let sy = geometry.cy / box_h;
    let gx = *geometry;
    let map_x = |v: f64| -> f64 {
        if flip_h {
            gx.x + gx.cx - (v - bx.left) * sx
        } else {
            gx.x + (v - bx.left) * sx
        }
    };
    let map_y = |v: f64| -> f64 {
        if flip_v {
            gx.y + gx.cy - (v - bx.top) * sy
        } else {
            gx.y + (v - bx.top) * sy
        }
    };
    let left = num::min(map_x(e.left), map_x(e.right));
    let top = num::min(map_y(e.top), map_y(e.bottom));
    let cx = (e.right - e.left).abs() * sx;
    let cy = (e.bottom - e.top).abs() * sy;
    let anchor_center_x = gx.x + gx.cx / 2.0;
    let anchor_center_y = gx.y + gx.cy / 2.0;
    let mut center_x = left + cx / 2.0;
    let mut center_y = top + cy / 2.0;
    if truthy(rotation) {
        let a = (rotation * core::f64::consts::PI) / 180.0;
        let dx = center_x - anchor_center_x;
        let dy = center_y - anchor_center_y;
        center_x = anchor_center_x + dx * num::cos(a) - dy * num::sin(a);
        center_y = anchor_center_y + dx * num::sin(a) + dy * num::cos(a);
    }
    geometry.x = round(center_x - cx / 2.0);
    geometry.y = round(center_y - cy / 2.0);
    geometry.cx = round(cx);
    geometry.cy = round(cy);
    let ecx = (e.left + e.right) / 2.0;
    let ecy = (e.top + e.bottom) / 2.0;
    let angle_of = |(x, y): (f64, f64)| -> f64 {
        let degrees = (num::atan2(
            (y - ecy) / (e.bottom - e.top),
            (x - ecx) / (e.right - e.left),
        ) * 180.0)
            / core::f64::consts::PI;
        wrap360(degrees)
    };
    Some((
        round(angle_of(arc.start) * 60000.0),
        round(angle_of(arc.end) * 60000.0),
    ))
}

fn transparent_color_of(ctx: &ShapeContext, props: &Props, picture: Option<&Media>) -> Option<u32> {
    let value = props.get(opt::PICTURE_TRANSPARENT)?;
    let picture = picture?;
    if picture.media_type == MediaType::Emf || picture.media_type == MediaType::Wmf {
        return None;
    }
    office_art_color(value, &ctx.scheme, &SysContext::of(props), 0)
}

fn crop_of(props: &Props) -> Option<[f64; 4]> {
    let fraction = |pid: u16| -> f64 {
        let Some(value) = props.get(pid) else {
            return 0.0;
        };
        let signed = value as i32;
        if signed <= -0x10000 || signed >= 0x10000 {
            return 0.0;
        }
        round((signed as f64 * 100000.0) / 65536.0)
    };
    let l = fraction(opt::CROP_FROM_LEFT);
    let t = fraction(opt::CROP_FROM_TOP);
    let r = fraction(opt::CROP_FROM_RIGHT);
    let b = fraction(opt::CROP_FROM_BOTTOM);
    if l + r >= 100000.0 || t + b >= 100000.0 {
        return None;
    }
    if l != 0.0 || t != 0.0 || r != 0.0 || b != 0.0 {
        Some([l, t, r, b])
    } else {
        None
    }
}

fn is_line_type(t: u16) -> bool {
    t == 20 || (32..=40).contains(&t)
}

fn fill_of(
    doc: &Doc,
    ctx: &ShapeContext,
    shape_type: u16,
    shape: &Merged,
    own: &Shape,
    is_placeholder: bool,
) -> Option<Fill> {
    let default_filled = !(shape_type == 202
        || shape_type == 75
        || is_line_type(shape_type)
        || (shape_type == 0 && !shape.complex.has(opt::P_VERTICES)));
    let own_color = own.props.get(opt::FILL_COLOR);
    let opted_in = own.props.get(opt::FILL_TYPE).unwrap_or(0) != 0
        || own_color.is_some_and(|c| ((c >> 24) & 0x19) == 0);
    let filled = bool_prop(&own.props, opt::FILL_BOOLEANS, 0x10).unwrap_or_else(|| {
        if opted_in {
            true
        } else {
            bool_prop(&shape.props, opt::FILL_BOOLEANS, 0x10)
                .unwrap_or(!is_placeholder && default_filled)
        }
    });
    if !filled {
        return None;
    }
    Some(fill_from_props(
        doc,
        &shape.props,
        &shape.complex,
        &ctx.scheme,
    ))
}

fn fill_from_props(doc: &Doc, props: &Props, complex: &Complex, scheme: &Scheme) -> Fill {
    let fill_type = props.get(opt::FILL_TYPE).unwrap_or(0);
    let context = SysContext::of(props);
    let color = office_art_color(
        props.get(opt::FILL_COLOR).unwrap_or(0xffffff),
        scheme,
        &context,
        0,
    )
    .unwrap_or(0xffffff);
    let alpha = match props.get(opt::FILL_OPACITY) {
        None => Alpha::Unset,
        Some(o) => Alpha::Value(num::max(0.0, num::min(1.0, fixed_prop(o)))),
    };
    let back = || {
        office_art_color(
            props.get(opt::FILL_BACK_COLOR).unwrap_or(0xffffff),
            scheme,
            &context,
            0,
        )
        .unwrap_or(0xffffff)
    };
    if fill_type == 1 {
        let pib = props.get(opt::FILL_BLIP);
        let media = pib.and_then(|p| doc.pictures.borrow_mut().get(p));
        let pictures = doc.pictures.borrow().pictures();
        if let Some(media) = media {
            if let Some(mask) = patterns::mask_of(&media, pictures) {
                let preset = patterns::preset(&mask);
                let scheme_indexed = |v: Option<u32>| v.is_some_and(|v| ((v >> 24) & 0x08) != 0);
                if scheme_indexed(context.fill) || scheme_indexed(context.back) {
                    if let Some((fg, bg)) = patterns::palette_of(&media, pictures) {
                        return Fill::Pattern { preset, fg, bg };
                    }
                }
                return Fill::Pattern {
                    preset,
                    fg: color,
                    bg: back(),
                };
            }
        }
        return Fill::Solid { color, alpha };
    }
    if fill_type == 2 || fill_type == 3 {
        if let Some(pib) = props.get(opt::FILL_BLIP) {
            if doc.pictures.borrow_mut().get(pib).is_some() {
                return Fill::Picture {
                    pib,
                    tile: fill_type == 2,
                };
            }
        }
        return Fill::Solid { color, alpha };
    }
    if (4..=8).contains(&fill_type) {
        let back = back();
        let mut stops: Vec<(f64, u32)> = Vec::new();
        if let Some(shade) = complex.get(doc.stream, opt::FILL_SHADE_COLORS) {
            if shade.len() >= 6 {
                let count = u16_at(shade, 0) as usize;
                let mut index = 0;
                while index < count && 6 + index * 8 + 8 <= shade.len() {
                    let at = 6 + index * 8;
                    let stop_color = office_art_color(u32_at(shade, at), scheme, &context, 0);
                    let pos = num::max(
                        0.0,
                        num::min(100.0, fixed_prop(u32_at(shade, at + 4)) * 100.0),
                    );
                    if let Some(c) = stop_color {
                        stops.push((pos, c));
                    }
                    index += 1;
                }
                stops.sort_by(|a, b| a.0.partial_cmp(&b.0).unwrap_or(core::cmp::Ordering::Equal));
            }
        }
        let escher_angle = props.get(opt::FILL_ANGLE).map_or(0.0, fixed_prop);
        if stops.len() < 2 {
            stops = focus_stops(
                props.get(opt::FILL_FOCUS).unwrap_or(0),
                escher_angle,
                color,
                back,
            );
        }
        let angle = wrap360(90.0 - escher_angle);
        if fill_type == 5 || fill_type == 6 {
            let to = |pid: u16| -> f64 {
                match props.get(pid) {
                    None => 0.0,
                    Some(raw) => num::max(0.0, num::min(1.0, fixed_prop(raw))),
                }
            };
            let radial = Radial {
                shape: fill_type == 6,
                l: to(opt::FILL_TO_LEFT),
                t: to(opt::FILL_TO_TOP),
                r: 1.0 - to(opt::FILL_TO_RIGHT),
                b: 1.0 - to(opt::FILL_TO_BOTTOM),
            };
            return Fill::Gradient {
                stops,
                angle,
                radial: Some(radial),
            };
        }
        return Fill::Gradient {
            stops,
            angle,
            radial: None,
        };
    }
    if fill_type == 9 {
        return Fill::Background;
    }
    Fill::Solid { color, alpha }
}

fn focus_stops(focus_raw: u32, angle: f64, fill: u32, back: u32) -> Vec<(f64, u32)> {
    let focus = (focus_raw as i32).clamp(-100, 100).abs() as f64;
    if focus == 100.0 {
        return vec![(0.0, fill), (100.0, back)];
    }
    if focus == 0.0 {
        return vec![(0.0, back), (100.0, fill)];
    }
    let (ends, middle) = if angle.abs() > 180.0 {
        (back, fill)
    } else {
        (fill, back)
    };
    vec![(0.0, ends), (focus, middle), (100.0, ends)]
}

const LINE_DASHES: [Option<&str>; 11] = [
    None,
    Some("sysDash"),
    Some("sysDot"),
    Some("sysDashDot"),
    Some("sysDashDotDot"),
    Some("dot"),
    Some("dash"),
    Some("lgDash"),
    Some("dashDot"),
    Some("lgDashDot"),
    Some("lgDashDotDot"),
];

const LINE_COMPOUNDS: [Option<&str>; 5] = [
    None,
    Some("dbl"),
    Some("thickThin"),
    Some("thinThick"),
    Some("tri"),
];

fn line_of(doc: &Doc, ctx: &ShapeContext, shape_type: u16, shape: &Merged) -> Option<Line> {
    let default_line = !(shape_type == 202 || shape_type == 75 || shape_type == 0);
    let explicit = bool_prop(&shape.props, opt::LINE_BOOLEANS, 0x08);
    if !explicit.unwrap_or(default_line) {
        return None;
    }
    if explicit.is_none() {
        if let Some(blob) = shape.complex.get(doc.stream, opt::METRO_BLOB) {
            if metro::line_hidden(blob) {
                return None;
            }
        }
    }
    let color = office_art_color(
        shape.props.get(opt::LINE_COLOR).unwrap_or(0),
        &ctx.scheme,
        &SysContext::of(&shape.props),
        0,
    )
    .unwrap_or(0);
    let dash = LINE_DASHES
        .get(shape.props.get(opt::LINE_DASHING).unwrap_or(0) as usize)
        .copied()
        .flatten();
    let compound = LINE_COMPOUNDS
        .get(shape.props.get(opt::LINE_STYLE).unwrap_or(0) as usize)
        .copied()
        .flatten();
    Some(Line {
        color,
        width: shape.props.get(opt::LINE_WIDTH).unwrap_or(9525),
        dash,
        compound,
    })
}

fn background_of(doc: &Doc, shapes: &[Rc<Shape>], scheme: &Scheme) -> Option<Fill> {
    for shape in shapes {
        if shape.flags & fsp::BACKGROUND == 0 {
            continue;
        }
        let filled = bool_prop(&shape.props, opt::FILL_BOOLEANS, 0x10).unwrap_or(true);
        if !filled {
            return None;
        }
        let fill = fill_from_props(doc, &shape.props, &shape.complex, scheme);
        return match fill {
            Fill::Background => None,
            other => Some(other),
        };
    }
    None
}

/* ---------- text ---------- */

fn text_kind_of(s: &[u8], rec: &Rec) -> Option<i32> {
    if rec.length < 4 {
        return None;
    }
    Some(i32_at(s, rec.offset))
}

fn outline_kind(ctx: &ShapeContext, index: i32) -> Option<i32> {
    if index < 0 {
        return None;
    }
    ctx.outline.get(index as usize).map(|e| e.kind)
}

fn text_kind_of_shape(s: &[u8], ctx: &ShapeContext, shape: &Shape) -> Option<i32> {
    let textbox = shape.textbox?;
    for inner in lenient_in(s, &textbox) {
        if inner.typ == types::TEXT_HEADER_ATOM {
            return text_kind_of(s, &inner);
        }
        if inner.typ == types::OUTLINE_TEXT_REF_ATOM && inner.length >= 4 {
            return outline_kind(ctx, i32_at(s, inner.offset));
        }
    }
    None
}

fn text_body_of(
    doc: &Doc,
    ctx: &mut ShapeContext,
    shape: &Merged,
) -> Result<Option<TextBody>, Fail> {
    let s = doc.stream;
    let Some(textbox) = shape.base.textbox else {
        return Ok(None);
    };
    let mut kind = 4;
    let mut raw: Option<Units> = None;
    let mut styles: Option<Rc<StyleRuns>> = None;
    let mut ruler: Option<Rc<TextRuler>> = None;
    let mut outline_index: Option<i32> = None;
    let mut auto_numbers = shape_auto_numbers_of(s, shape.base)?;
    let mut fields: Rc<Vec<TextField>> = Rc::new(Vec::new());
    let mut own_fields: Vec<TextField> = Vec::new();
    for inner in lenient_in(s, &textbox) {
        if inner.typ == types::TEXT_HEADER_ATOM {
            kind = text_kind_of(s, &inner).unwrap_or(kind);
        } else if inner.typ == types::TEXT_CHARS_ATOM || inner.typ == types::TEXT_BYTES_ATOM {
            raw = Some(raw_text_of(s, &inner));
        } else if inner.typ == types::STYLE_TEXT_PROP_ATOM && raw.is_some() {
            let len = raw.as_ref().map_or(0, |r| r.len());
            styles = Some(Rc::new(parse_style_runs(inner.payload(s), len)));
        } else if inner.typ == types::TEXT_RULER_ATOM {
            ruler = Some(Rc::new(parse_text_ruler(inner.payload(s))));
        } else if inner.typ == types::OUTLINE_TEXT_REF_ATOM && inner.length >= 4 {
            outline_index = Some(i32_at(s, inner.offset));
        } else if let Some(field) = meta_char_field(s, &inner) {
            own_fields.push(field);
        }
    }
    let mut fields_from_outline = false;
    let mut raw_ref: Option<&[u16]> = raw.as_deref();
    if raw.is_none() {
        if let Some(index) = outline_index.filter(|&i| i >= 0) {
            if let Some(entry) = ctx.outline.get(index as usize) {
                ctx.outline_used.insert(index as usize);
                kind = entry.kind;
                raw_ref = Some(&entry.raw);
                styles = entry.styles.clone();
                if ruler.is_none() {
                    ruler = entry.ruler.clone();
                }
                fields = entry.fields.clone();
                fields_from_outline = true;
                if auto_numbers.is_none() {
                    auto_numbers = entry.auto_numbers.clone();
                }
            }
        }
    }
    if !fields_from_outline {
        fields = Rc::new(own_fields);
    }
    let Some(raw) = raw_ref else {
        return Ok(None);
    };
    if is_blank(raw) {
        return Ok(None);
    }
    let raw = raw.to_vec();
    Ok(Some(text_body_for(
        doc,
        ctx,
        kind,
        &raw,
        styles.as_deref(),
        &shape.props,
        &fields,
        ruler.as_deref(),
        shape.complex.get(s, opt::METRO_BLOB),
        auto_numbers.as_deref().map(|v| v.as_slice()),
    )))
}

#[allow(clippy::too_many_arguments)]
fn text_body_for(
    doc: &Doc,
    ctx: &ShapeContext,
    kind: i32,
    raw: &[u16],
    styles: Option<&StyleRuns>,
    props: &Props,
    fields: &[TextField],
    ruler: Option<&TextRuler>,
    metro_blob: Option<&[u8]>,
    auto_numbers: Option<&[Option<AutoNumber>]>,
) -> TextBody {
    let master = ctx.master.clone();
    let master_style = |i: u16| master.as_ref().and_then(|m| m.styles.get(&i).cloned());
    let doc_style = |i: u16| doc.doc_styles.get(&i).cloned();
    let (levels, base) = levels_for_text(kind as i64, ctx.is_master, &master_style, &doc_style);
    let mut paragraphs = resolve_text(
        raw,
        styles,
        &TextDefaults {
            levels: &levels,
            base: &base,
            fonts: &doc.fonts,
            scheme: &ctx.scheme,
            ruler,
            auto_numbers,
        },
    );
    if let Some(blob) = metro_blob {
        apply_metro_indents(&mut paragraphs, blob);
    }
    mark_fields(&mut paragraphs, fields);
    let anchor_raw = props.get(opt::ANCHOR_TEXT).unwrap_or(0);
    const ANCHORS: [&str; 10] = ["t", "ctr", "b", "t", "ctr", "b", "t", "b", "t", "b"];
    let anchor_center = (3..=5).contains(&anchor_raw) || anchor_raw == 8 || anchor_raw == 9;
    let wrap_raw = props.get(opt::WRAP_TEXT).unwrap_or(0);
    let flow = props.get(opt::TEXT_FLOW).unwrap_or(0);
    TextBody {
        kind,
        paragraphs,
        insets: [
            props.get(opt::DX_TEXT_LEFT).unwrap_or(91440),
            props.get(opt::DY_TEXT_TOP).unwrap_or(45720),
            props.get(opt::DX_TEXT_RIGHT).unwrap_or(91440),
            props.get(opt::DY_TEXT_BOTTOM).unwrap_or(45720),
        ],
        anchor: ANCHORS.get(anchor_raw as usize).copied().unwrap_or("t"),
        anchor_center,
        wrap: wrap_raw != 2,
        autofit: bool_prop(props, opt::TEXT_BOOLEANS, 0x02).unwrap_or(false),
        vertical: match flow {
            1 | 3 => Some("vert"),
            5 => Some("eaVert"),
            _ => None,
        },
    }
}

fn apply_metro_indents(paragraphs: &mut [ResolvedParagraph], blob: &[u8]) {
    let Some(indents) = metro::paragraph_indents(blob) else {
        return;
    };
    if indents.len() < paragraphs.len() || indents.len() > paragraphs.len() + 1 {
        return;
    }
    for (paragraph, indent) in paragraphs.iter_mut().zip(indents.iter()) {
        if let Some(mar_l) = indent.mar_l {
            paragraph.left_margin = mar_l / EMU_PER_MASTER_UNIT;
        }
        if let Some(i) = indent.indent {
            paragraph.indent = paragraph.left_margin + i / EMU_PER_MASTER_UNIT;
        }
    }
}

/// The '*' characters the MetaCharacter atoms name become runs of their own.
fn mark_fields(paragraphs: &mut [ResolvedParagraph], fields: &[TextField]) {
    if fields.is_empty() {
        return;
    }
    let mut offset: i64 = 0;
    for paragraph in paragraphs.iter_mut() {
        let mut runs: Vec<ResolvedRun> = Vec::new();
        for run in paragraph.runs.drain(..) {
            let start = offset;
            let end = offset + run.text.len() as i64;
            let mut hits: Vec<&TextField> = fields
                .iter()
                .filter(|f| (f.position as i64) >= start && (f.position as i64) < end)
                .collect();
            hits.sort_by_key(|f| f.position);
            if hits.is_empty() {
                runs.push(run);
            } else {
                let mut cursor = start;
                for hit in hits {
                    let position = hit.position as i64;
                    if position > cursor {
                        let mut piece = run.clone();
                        piece.text = run.text
                            [(cursor - start) as usize..(position - start) as usize]
                            .to_vec();
                        runs.push(piece);
                    }
                    let mut piece = run.clone();
                    let from = (position - start) as usize;
                    piece.text = run.text[from..(from + 1).min(run.text.len())].to_vec();
                    piece.field = Some(hit.field);
                    runs.push(piece);
                    cursor = position + 1;
                }
                if cursor < end {
                    let mut piece = run.clone();
                    piece.text = run.text[(cursor - start) as usize..].to_vec();
                    runs.push(piece);
                }
            }
            offset = end;
        }
        paragraph.runs = runs;
        offset += 1;
    }
}

/// The text boxes of a slide, for the `textSequences` view.
fn collect_text_boxes(s: &[u8], from: usize, to: usize, depth: u32, out: &mut Vec<(i32, Units)>) {
    if depth > MAX_RECORD_DEPTH {
        return;
    }
    for rec in lenient(s, from, to) {
        if rec.typ == types::ESCHER_CLIENT_TEXTBOX {
            if let Some(text) = text_of_textbox(s, &rec) {
                out.push(text);
            }
            continue;
        }
        if rec.is_container() {
            collect_text_boxes(s, rec.offset, rec.end(), depth + 1, out);
        }
    }
}

fn text_of_textbox(s: &[u8], rec: &Rec) -> Option<(i32, Units)> {
    let mut kind = 4;
    let mut text = None;
    for inner in lenient_in(s, rec) {
        if inner.typ == types::TEXT_HEADER_ATOM {
            kind = text_kind_of(s, &inner).unwrap_or(kind);
            continue;
        }
        if inner.typ != types::TEXT_CHARS_ATOM && inner.typ != types::TEXT_BYTES_ATOM {
            continue;
        }
        text = Some(text_of(s, &inner));
    }
    text.map(|t| (kind, t))
}
