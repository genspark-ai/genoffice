//! The OOXML package (pptx-writer.ts): one slide per PPT slide with its
//! background and shapes in z-order, one media part per distinct picture,
//! and the blank master/layout skeleton, zipped the way JSZip laid it out
//! (the same entries in the same order, folders included).

use super::escher::{CommandKind, Media};
use super::num::{self, round};
use super::parse::{AnyShape, Fill, Line, Placement, Presentation, TextBody, EMU_PER_MASTER_UNIT};
use super::style::{ResolvedParagraph, ResolvedRun, AUTO_NUMBER_SCHEMES};
use super::text::{push_escaped, Lone};
use crate::prelude::*;
use alloc::rc::Rc;

/// What the host gives the writer besides the presentation.
pub struct Options<'a> {
    /// pptx-writer's module-wide field counter, as the previous conversion left it
    pub field_counter: u64,
    pub lone: Lone,
    /// `${month}/${date}/${year}` of the host's local clock
    pub date: &'a [u8],
    pub dos_time: u16,
    pub dos_date: u16,
}

pub struct Written {
    pub zip: Vec<u8>,
    pub warnings: Vec<Vec<u8>>,
    pub field_counter: u64,
}

const NS: &str = "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" \
xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" \
xmlns:p=\"http://schemas.openxmlformats.org/presentationml/2006/main\"";

const XML_HEAD: &str = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>";

const EMPTY_TREE: &str = "<p:nvGrpSpPr><p:cNvPr id=\"1\" name=\"\"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>\
<p:grpSpPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/><a:chOff x=\"0\" y=\"0\"/><a:chExt cx=\"0\" cy=\"0\"/></a:xfrm></p:grpSpPr>";

const RELS_OPEN: &str =
    "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">";

const ALIGN: [&str; 5] = ["l", "ctr", "r", "just", "dist"];
const TAB_ALIGN: [&str; 4] = ["l", "ctr", "r", "dec"];

/// JavaScript truthiness of a number
fn truthy(x: f64) -> bool {
    x != 0.0 && !x.is_nan()
}

struct Out<'o> {
    buf: Vec<u8>,
    lone: Lone,
    opts: &'o Options<'o>,
}

impl Out<'_> {
    fn s(&mut self, text: &str) {
        self.buf.extend_from_slice(text.as_bytes());
    }
    fn n(&mut self, x: f64) {
        num::write(&mut self.buf, x, false);
    }
    fn u(&mut self, x: u64) {
        num::write_u(&mut self.buf, x);
    }
    fn esc(&mut self, text: &[u16]) {
        push_escaped(&mut self.buf, text, self.lone);
    }
    fn hex(&mut self, rgb: u32) {
        const HEX: &[u8; 16] = b"0123456789ABCDEF";
        for shift in [20, 16, 12, 8, 4, 0] {
            self.buf.push(HEX[((rgb >> shift) & 0xf) as usize]);
        }
    }
    fn take(&mut self) -> Vec<u8> {
        core::mem::take(&mut self.buf)
    }
}

struct Registry {
    /// pib, media file number, media
    files: Vec<(u32, Rc<Media>)>,
    extensions: Vec<&'static str>,
}

impl Registry {
    /// the media file number (1-based) a pib maps to
    fn file(&mut self, pib: u32, presentation: &Presentation) -> Option<usize> {
        if let Some(at) = self.files.iter().position(|(p, _)| *p == pib) {
            return Some(at + 1);
        }
        let media = presentation.pictures.borrow_mut().get(pib)?;
        let ext = media.media_type.extension();
        self.files.push((pib, media));
        if !self.extensions.contains(&ext) {
            self.extensions.push(ext);
        }
        Some(self.files.len())
    }
    fn name(&self, file: usize, out: &mut Vec<u8>) {
        out.extend_from_slice(b"image");
        num::write_u(out, file as u64);
        out.push(b'.');
        out.extend_from_slice(self.files[file - 1].1.media_type.extension().as_bytes());
    }
}

#[derive(Default)]
struct SlideMedia {
    /// pib → relationship number
    rels: Vec<(u32, usize)>,
    rel_xml: Vec<u8>,
}

struct Ctx<'p, 'a> {
    presentation: &'p Presentation<'a>,
    registry: Registry,
    field_counter: u64,
}

impl Ctx<'_, '_> {
    fn picture_rel(&mut self, pib: u32, media: &mut SlideMedia) -> Option<usize> {
        if let Some((_, rid)) = media.rels.iter().find(|(p, _)| *p == pib) {
            return Some(*rid);
        }
        let file = self.registry.file(pib, self.presentation)?;
        let rid = media.rels.len() + 2;
        media.rels.push((pib, rid));
        let x = &mut media.rel_xml;
        x.extend_from_slice(b"<Relationship Id=\"rId");
        num::write_u(x, rid as u64);
        x.extend_from_slice(b"\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image\" Target=\"../media/");
        self.registry.name(file, x);
        x.extend_from_slice(b"\"/>");
        Some(rid)
    }
}

fn solid_fill(o: &mut Out, color: u32, alpha: Option<f64>) {
    o.s("<a:solidFill><a:srgbClr val=\"");
    o.hex(color);
    o.s("\">");
    if let Some(a) = alpha {
        if a < 1.0 {
            o.s("<a:alpha val=\"");
            o.n(round(a * 100000.0));
            o.s("\"/>");
        }
    }
    o.s("</a:srgbClr></a:solidFill>");
}

fn fill_xml(o: &mut Out, fill: Option<&Fill>, media: &mut SlideMedia, ctx: &mut Ctx) {
    let fill = match fill {
        None | Some(Fill::Background) => return o.s("<a:noFill/>"),
        Some(f) => f,
    };
    match fill {
        Fill::Solid { color, alpha } => {
            let a = match alpha {
                super::parse::Alpha::Value(v) => Some(*v),
                _ => None,
            };
            solid_fill(o, *color, a)
        }
        Fill::Pattern { preset, fg, bg } => {
            o.s("<a:pattFill prst=\"");
            o.s(preset);
            o.s("\"><a:fgClr><a:srgbClr val=\"");
            o.hex(*fg);
            o.s("\"/></a:fgClr><a:bgClr><a:srgbClr val=\"");
            o.hex(*bg);
            o.s("\"/></a:bgClr></a:pattFill>");
        }
        Fill::Gradient {
            stops,
            angle,
            radial,
        } => {
            o.s("<a:gradFill rotWithShape=\"1\"><a:gsLst>");
            for (pos, color) in stops {
                o.s("<a:gs pos=\"");
                o.n(round(pos * 1000.0));
                o.s("\"><a:srgbClr val=\"");
                o.hex(*color);
                o.s("\"/></a:gs>");
            }
            o.s("</a:gsLst>");
            match radial {
                Some(r) => {
                    o.s("<a:path path=\"");
                    o.s(if r.shape { "shape" } else { "rect" });
                    o.s("\"><a:fillToRect l=\"");
                    o.n(round(r.l * 100000.0));
                    o.s("\" t=\"");
                    o.n(round(r.t * 100000.0));
                    o.s("\" r=\"");
                    o.n(round(r.r * 100000.0));
                    o.s("\" b=\"");
                    o.n(round(r.b * 100000.0));
                    o.s("\"/></a:path>");
                }
                None => {
                    o.s("<a:lin ang=\"");
                    o.n(round(angle * 60000.0));
                    o.s("\" scaled=\"0\"/>");
                }
            }
            o.s("</a:gradFill>");
        }
        Fill::Picture { pib, tile } => {
            let Some(rid) = ctx.picture_rel(*pib, media) else {
                return o.s("<a:noFill/>");
            };
            o.s("<a:blipFill><a:blip r:embed=\"rId");
            o.u(rid as u64);
            o.s("\"/>");
            o.s(if *tile {
                "<a:tile tx=\"0\" ty=\"0\" sx=\"100000\" sy=\"100000\" flip=\"none\" algn=\"tl\"/>"
            } else {
                "<a:stretch><a:fillRect/></a:stretch>"
            });
            o.s("</a:blipFill>");
        }
        Fill::Background => unreachable!(),
    }
}

fn line_xml(o: &mut Out, line: Option<&Line>) {
    let Some(line) = line else {
        return o.s("<a:ln><a:noFill/></a:ln>");
    };
    o.s("<a:ln w=\"");
    o.u(line.width as u64);
    o.s("\"");
    if let Some(c) = line.compound {
        o.s(" cmpd=\"");
        o.s(c);
        o.s("\"");
    }
    o.s(">");
    solid_fill(o, line.color, None);
    if let Some(d) = line.dash {
        o.s("<a:prstDash val=\"");
        o.s(d);
        o.s("\"/>");
    }
    o.s("</a:ln>");
}

fn xfrm_xml(o: &mut Out, at: &Placement) {
    o.s("<a:xfrm");
    if truthy(at.rotation) {
        o.s(" rot=\"");
        o.n(round(at.rotation * 60000.0));
        o.s("\"");
    }
    if at.flip_h {
        o.s(" flipH=\"1\"");
    }
    if at.flip_v {
        o.s(" flipV=\"1\"");
    }
    o.s("><a:off x=\"");
    o.n(at.geo.x);
    o.s("\" y=\"");
    o.n(at.geo.y);
    o.s("\"/><a:ext cx=\"");
    o.n(at.geo.cx);
    o.s("\" cy=\"");
    o.n(at.geo.cy);
    o.s("\"/></a:xfrm>");
}

fn pt(o: &mut Out, (x, y): (f64, f64)) {
    o.s("<a:pt x=\"");
    o.n(round(x));
    o.s("\" y=\"");
    o.n(round(y));
    o.s("\"/>");
}

fn geometry_xml(o: &mut Out, shape: &AnyShape) {
    let AnyShape::Shape {
        preset,
        path,
        adjust,
        ..
    } = shape
    else {
        return;
    };
    if let Some(path) = path {
        o.s("<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l=\"0\" t=\"0\" r=\"r\" b=\"b\"/><a:pathLst><a:path w=\"");
        o.n(num::max(1.0, path.width));
        o.s("\" h=\"");
        o.n(num::max(1.0, path.height));
        o.s("\">");
        for command in &path.commands {
            match command.kind {
                CommandKind::Move => {
                    o.s("<a:moveTo>");
                    pt(o, command.points[0]);
                    o.s("</a:moveTo>");
                }
                CommandKind::Line => {
                    for &p in &command.points {
                        o.s("<a:lnTo>");
                        pt(o, p);
                        o.s("</a:lnTo>");
                    }
                }
                CommandKind::Curve => {
                    let mut index = 0;
                    while index + 3 <= command.points.len() {
                        o.s("<a:cubicBezTo>");
                        pt(o, command.points[index]);
                        pt(o, command.points[index + 1]);
                        pt(o, command.points[index + 2]);
                        o.s("</a:cubicBezTo>");
                        index += 3;
                    }
                }
                CommandKind::Close => o.s("<a:close/>"),
            }
        }
        o.s("</a:path></a:pathLst></a:custGeom>");
        return;
    }
    o.s("<a:prstGeom prst=\"");
    o.s(preset.unwrap_or("rect"));
    o.s("\"><a:avLst>");
    if let Some((adj1, adj2)) = adjust {
        for (name, value) in [("adj1", *adj1), ("adj2", *adj2)] {
            o.s("<a:gd name=\"");
            o.s(name);
            o.s("\" fmla=\"val ");
            o.n(round(value));
            o.s("\"/>");
        }
    }
    o.s("</a:avLst></a:prstGeom>");
}

fn spacing_xml(o: &mut Out, tag: &str, value: Option<i16>) {
    let Some(value) = value else { return };
    if value == 0 {
        return;
    }
    o.s("<a:");
    o.s(tag);
    if value > 0 {
        o.s("><a:spcPct val=\"");
        o.n(round(value as f64 * 1000.0));
    } else {
        o.s("><a:spcPts val=\"");
        o.n(round(((value as f64).abs() / 8.0) * 100.0));
    }
    o.s("\"/></a:");
    o.s(tag);
    o.s(">");
}

fn non_empty(font: &Option<Rc<Vec<u16>>>) -> Option<&[u16]> {
    font.as_deref()
        .filter(|f| !f.is_empty())
        .map(|f| f.as_slice())
}

fn run_xml(o: &mut Out, run: &ResolvedRun, slide_number: usize, ctx: &mut Ctx) {
    let mut rpr = Out {
        buf: Vec::new(),
        lone: o.lone,
        opts: o.opts,
    };
    let r = &mut rpr;
    r.s("<a:rPr lang=\"en-US\" sz=\"");
    r.n(round(run.size * 100.0));
    r.s("\"");
    if run.bold {
        r.s(" b=\"1\"");
    }
    if run.italic {
        r.s(" i=\"1\"");
    }
    if run.underline {
        r.s(" u=\"sng\"");
    }
    if truthy(run.position) {
        r.s(" baseline=\"");
        r.n(round(run.position * 1000.0));
        r.s("\"");
    }
    r.s(">");
    solid_fill(r, run.color, None);
    if let Some(shadow) = run.shadow {
        r.s("<a:effectLst><a:outerShdw blurRad=\"38100\" dist=\"38100\" dir=\"2700000\" algn=\"tl\"><a:srgbClr val=\"");
        r.hex(shadow);
        r.s("\"><a:alpha val=\"43137\"/></a:srgbClr></a:outerShdw></a:effectLst>");
    }
    if let Some(font) = non_empty(&run.font) {
        r.s("<a:latin typeface=\"");
        r.esc(font);
        r.s("\"/>");
    }
    if let Some(font) = non_empty(&run.ea_font) {
        r.s("<a:ea typeface=\"");
        r.esc(font);
        r.s("\"/>");
    }
    r.s("</a:rPr>");
    let rpr = rpr.buf;
    if let Some(field) = run.field {
        ctx.field_counter += 1;
        o.s("<a:fld id=\"{");
        let mut hex = Vec::new();
        num::write_hex(&mut hex, ctx.field_counter);
        for _ in hex.len()..8 {
            o.buf.push(b'0');
        }
        hex.make_ascii_uppercase();
        o.buf.extend_from_slice(&hex);
        o.s("-0000-0000-0000-000000000000}\" type=\"");
        o.s(field.name());
        o.s("\">");
        o.buf.extend_from_slice(&rpr);
        o.s("<a:t>");
        match field {
            super::style::Field::SlideNum => o.u(slide_number as u64),
            super::style::Field::DateTime => o.buf.extend_from_slice(o.opts.date),
            _ => {
                if run.text.as_slice() != [b'*' as u16] {
                    o.esc(&run.text);
                }
            }
        }
        o.s("</a:t></a:fld>");
        return;
    }
    // '\u000b' is PowerPoint's soft line break
    for (index, piece) in run.text.split(|&u| u == 0x0b).enumerate() {
        if index > 0 {
            o.s("<a:br>");
            o.buf.extend_from_slice(&rpr);
            o.s("</a:br>");
        }
        if !piece.is_empty() {
            o.s("<a:r>");
            o.buf.extend_from_slice(&rpr);
            o.s("<a:t>");
            o.esc(piece);
            o.s("</a:t></a:r>");
        }
    }
}

fn paragraph_xml(o: &mut Out, p: &ResolvedParagraph, slide_number: usize, ctx: &mut Ctx) {
    let mar_l = round(p.left_margin * EMU_PER_MASTER_UNIT);
    let indent = round((p.indent - p.left_margin) * EMU_PER_MASTER_UNIT);
    o.s("<a:p><a:pPr marL=\"");
    o.n(num::max(0.0, mar_l));
    o.s("\" indent=\"");
    o.n(indent);
    o.s("\" lvl=\"");
    o.u(p.level as u64);
    o.s("\" algn=\"");
    o.s(ALIGN.get(p.align as usize).copied().unwrap_or("l"));
    o.s("\">");
    spacing_xml(o, "lnSpc", p.line_spacing);
    spacing_xml(o, "spcBef", p.space_before);
    spacing_xml(o, "spcAft", p.space_after);
    if p.bullet && !p.runs.is_empty() {
        if let Some(color) = p.bullet_color {
            o.s("<a:buClr><a:srgbClr val=\"");
            o.hex(color);
            o.s("\"/></a:buClr>");
        }
        if let Some(size) = p.bullet_size.filter(|&s| s > 0) {
            o.s("<a:buSzPct val=\"");
            o.n(size as f64 * 1000.0);
            o.s("\"/>");
        }
        if let Some(font) = non_empty(&p.bullet_font) {
            o.s("<a:buFont typeface=\"");
            o.esc(font);
            o.s("\"/>");
        }
        let scheme = p.auto_number.and_then(|a| {
            AUTO_NUMBER_SCHEMES
                .get(a.scheme as usize)
                .map(|s| (s, a.start_at))
        });
        match scheme {
            Some((scheme, start_at)) => {
                o.s("<a:buAutoNum type=\"");
                o.s(scheme);
                o.s("\"");
                if start_at > 1 {
                    o.s(" startAt=\"");
                    o.u(start_at as u64);
                    o.s("\"");
                }
                o.s("/>");
            }
            None => {
                o.s("<a:buChar char=\"");
                o.esc(&[p.bullet_char]);
                o.s("\"/>");
            }
        }
    } else {
        o.s("<a:buNone/>");
    }
    if let Some(tabs) = &p.tabs {
        o.s("<a:tabLst>");
        for tab in tabs.iter() {
            o.s("<a:tab pos=\"");
            o.n(round(tab.position as f64 * EMU_PER_MASTER_UNIT));
            o.s("\" algn=\"");
            o.s(TAB_ALIGN.get(tab.typ as usize).copied().unwrap_or("l"));
            o.s("\"/>");
        }
        o.s("</a:tabLst>");
    }
    o.s("</a:pPr>");
    for run in &p.runs {
        run_xml(o, run, slide_number, ctx);
    }
    o.s("<a:endParaRPr lang=\"en-US\" sz=\"");
    o.n(round(p.end_size * 100.0));
    o.s("\"/></a:p>");
}

fn text_body_xml(o: &mut Out, text: &TextBody, slide_number: usize, ctx: &mut Ctx) {
    let [l, t, r, b] = text.insets;
    o.s("<p:txBody><a:bodyPr wrap=\"");
    o.s(if text.wrap { "square" } else { "none" });
    for (name, v) in [
        ("\" lIns=\"", l),
        ("\" tIns=\"", t),
        ("\" rIns=\"", r),
        ("\" bIns=\"", b),
    ] {
        o.s(name);
        o.u(v as u64);
    }
    o.s("\" anchor=\"");
    o.s(text.anchor);
    o.s("\"");
    if text.anchor_center {
        o.s(" anchorCtr=\"1\"");
    }
    if let Some(v) = text.vertical {
        o.s(" vert=\"");
        o.s(v);
        o.s("\"");
    }
    o.s(">");
    if text.autofit {
        o.s("<a:spAutoFit/>");
    }
    o.s("</a:bodyPr><a:lstStyle/>");
    for p in &text.paragraphs {
        paragraph_xml(o, p, slide_number, ctx);
    }
    o.s("</p:txBody>");
}

fn shape_xml(
    o: &mut Out,
    shape: &AnyShape,
    id: u64,
    media: &mut SlideMedia,
    ctx: &mut Ctx,
    slide_number: usize,
) {
    match shape {
        AnyShape::Picture {
            at,
            pib,
            line,
            crop,
            transparent,
        } => {
            let Some(rid) = ctx.picture_rel(*pib, media) else {
                return;
            };
            o.s("<p:pic><p:nvPicPr><p:cNvPr id=\"");
            o.u(id);
            o.s("\" name=\"Picture ");
            o.u(id);
            o.s("\"/><p:cNvPicPr><a:picLocks noChangeAspect=\"1\"/></p:cNvPicPr><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed=\"rId");
            o.u(rid as u64);
            o.s("\">");
            if let Some(c) = transparent {
                o.s("<a:clrChange><a:clrFrom><a:srgbClr val=\"");
                o.hex(*c);
                o.s("\"/></a:clrFrom><a:clrTo><a:srgbClr val=\"");
                o.hex(*c);
                o.s("\"><a:alpha val=\"0\"/></a:srgbClr></a:clrTo></a:clrChange>");
            }
            o.s("</a:blip>");
            if let Some([l, t, r, b]) = crop {
                o.s("<a:srcRect l=\"");
                o.n(*l);
                o.s("\" t=\"");
                o.n(*t);
                o.s("\" r=\"");
                o.n(*r);
                o.s("\" b=\"");
                o.n(*b);
                o.s("\"/>");
            }
            o.s("<a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>");
            xfrm_xml(o, at);
            o.s("<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom>");
            line_xml(o, line.as_ref());
            o.s("</p:spPr></p:pic>");
        }
        AnyShape::Shape {
            at,
            fill,
            line,
            text,
            ..
        } => {
            let use_bg = matches!(fill, Some(Fill::Background));
            o.s(if use_bg {
                "<p:sp useBgFill=\"1\">"
            } else {
                "<p:sp>"
            });
            o.s("<p:nvSpPr><p:cNvPr id=\"");
            o.u(id);
            o.s("\" name=\"Shape ");
            o.u(id);
            o.s("\"/><p:cNvSpPr");
            if text.is_some() && fill.is_none() && line.is_none() {
                o.s(" txBox=\"1\"");
            }
            o.s("/><p:nvPr/></p:nvSpPr><p:spPr>");
            xfrm_xml(o, at);
            geometry_xml(o, shape);
            if !use_bg {
                fill_xml(o, fill.as_ref(), media, ctx);
            }
            line_xml(o, line.as_ref());
            o.s("</p:spPr>");
            if let Some(text) = text {
                text_body_xml(o, text, slide_number, ctx);
            }
            o.s("</p:sp>");
        }
    }
}

fn media_content_type(ext: &str) -> &'static str {
    match ext {
        "png" => "image/png",
        "jpeg" => "image/jpeg",
        "emf" => "image/x-emf",
        "wmf" => "image/x-wmf",
        "bmp" => "image/bmp",
        "tiff" => "image/tiff",
        _ => "application/octet-stream",
    }
}

/// Write the package for `presentation`.
pub fn write(presentation: &Presentation, opts: &Options) -> Written {
    let mut zip = Zip::new(opts);
    let mut o = Out {
        buf: Vec::new(),
        lone: opts.lone,
        opts,
    };
    let mut ctx = Ctx {
        presentation,
        registry: Registry {
            files: Vec::new(),
            extensions: Vec::new(),
        },
        field_counter: opts.field_counter,
    };
    let mut missing_pictures: u64 = 0;
    let mut name = Vec::new();

    for (index, slide) in presentation.slides.iter().enumerate() {
        let number = index + 1;
        let mut media = SlideMedia::default();
        o.s(XML_HEAD);
        o.s("<p:sld ");
        o.s(NS);
        o.s("><p:cSld><p:bg><p:bgPr>");
        fill_xml(&mut o, Some(&slide.background), &mut media, &mut ctx);
        o.s("<a:effectLst/></p:bgPr></p:bg><p:spTree>");
        o.s(EMPTY_TREE);
        let mut next_id = 2u64;
        for shape in &slide.shapes {
            if let AnyShape::Picture { pib, .. } = shape {
                if ctx.registry.file(*pib, presentation).is_none() {
                    missing_pictures += 1;
                    continue;
                }
            }
            shape_xml(&mut o, shape, next_id, &mut media, &mut ctx, number);
            next_id += 1;
        }
        o.s("</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>");
        let xml = o.take();
        name.clear();
        name.extend_from_slice(b"ppt/slides/slide");
        num::write_u(&mut name, number as u64);
        name.extend_from_slice(b".xml");
        zip.file(&name, &xml);

        o.s(XML_HEAD);
        o.s(RELS_OPEN);
        o.s("<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout\" Target=\"../slideLayouts/slideLayout1.xml\"/>");
        o.buf.extend_from_slice(&media.rel_xml);
        o.s("</Relationships>");
        let rels = o.take();
        name.clear();
        name.extend_from_slice(b"ppt/slides/_rels/slide");
        num::write_u(&mut name, number as u64);
        name.extend_from_slice(b".xml.rels");
        zip.file(&name, &rels);
    }
    let mut warnings = Vec::new();
    if missing_pictures > 0 {
        let mut w = Vec::new();
        num::write_u(&mut w, missing_pictures);
        w.extend_from_slice(b" picture(s) could not be decoded and were omitted");
        warnings.push(w);
    }

    {
        let pictures = presentation.pictures.borrow();
        let stream = pictures.pictures();
        for (file, (_, media)) in ctx.registry.files.iter().enumerate() {
            name.clear();
            name.extend_from_slice(b"ppt/media/");
            ctx.registry.name(file + 1, &mut name);
            zip.file(&name, media.bytes(stream));
        }
    }

    let slide_count = presentation.slides.len() as u64;
    o.s(XML_HEAD);
    o.s("<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">\
<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>\
<Default Extension=\"xml\" ContentType=\"application/xml\"/>");
    for ext in &ctx.registry.extensions {
        o.s("<Default Extension=\"");
        o.s(ext);
        o.s("\" ContentType=\"");
        o.s(media_content_type(ext));
        o.s("\"/>");
    }
    o.s("<Override PartName=\"/ppt/presentation.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml\"/>");
    for i in 1..=slide_count {
        o.s("<Override PartName=\"/ppt/slides/slide");
        o.u(i);
        o.s(".xml\" ContentType=\"application/vnd.openxmlformats-officedocument.presentationml.slide+xml\"/>");
    }
    o.s("<Override PartName=\"/ppt/slideMasters/slideMaster1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml\"/>\
<Override PartName=\"/ppt/slideLayouts/slideLayout1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml\"/>\
<Override PartName=\"/ppt/theme/theme1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.theme+xml\"/>\
</Types>");
    let part = o.take();
    zip.file(b"[Content_Types].xml", &part);

    o.s(XML_HEAD);
    o.s(RELS_OPEN);
    o.s("<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"ppt/presentation.xml\"/></Relationships>");
    let part = o.take();
    zip.file(b"_rels/.rels", &part);

    o.s(XML_HEAD);
    o.s("<p:presentation ");
    o.s(NS);
    o.s("><p:sldMasterIdLst><p:sldMasterId id=\"2147483648\" r:id=\"rId1\"/></p:sldMasterIdLst><p:sldIdLst>");
    for i in 0..slide_count {
        o.s("<p:sldId id=\"");
        o.u(256 + i);
        o.s("\" r:id=\"rId");
        o.u(i + 2);
        o.s("\"/>");
    }
    o.s("</p:sldIdLst><p:sldSz cx=\"");
    o.n(round(presentation.slide_width as f64 * EMU_PER_MASTER_UNIT));
    o.s("\" cy=\"");
    o.n(round(
        presentation.slide_height as f64 * EMU_PER_MASTER_UNIT,
    ));
    o.s("\"/><p:notesSz cx=\"6858000\" cy=\"9144000\"/></p:presentation>");
    let part = o.take();
    zip.file(b"ppt/presentation.xml", &part);

    o.s(XML_HEAD);
    o.s(RELS_OPEN);
    o.s("<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster\" Target=\"slideMasters/slideMaster1.xml\"/>");
    for i in 0..slide_count {
        o.s("<Relationship Id=\"rId");
        o.u(i + 2);
        o.s("\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide\" Target=\"slides/slide");
        o.u(i + 1);
        o.s(".xml\"/>");
    }
    o.s("<Relationship Id=\"rId");
    o.u(slide_count + 2);
    o.s("\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme\" Target=\"theme/theme1.xml\"/></Relationships>");
    let part = o.take();
    zip.file(b"ppt/_rels/presentation.xml.rels", &part);

    o.s(XML_HEAD);
    o.s("<p:sldMaster ");
    o.s(NS);
    o.s("><p:cSld><p:spTree>");
    o.s(EMPTY_TREE);
    o.s("</p:spTree></p:cSld>\
<p:clrMap bg1=\"lt1\" tx1=\"dk1\" bg2=\"lt2\" tx2=\"dk2\" accent1=\"accent1\" accent2=\"accent2\" accent3=\"accent3\" accent4=\"accent4\" accent5=\"accent5\" accent6=\"accent6\" hlink=\"hlink\" folHlink=\"folHlink\"/>\
<p:sldLayoutIdLst><p:sldLayoutId id=\"2147483649\" r:id=\"rId1\"/></p:sldLayoutIdLst></p:sldMaster>");
    let part = o.take();
    zip.file(b"ppt/slideMasters/slideMaster1.xml", &part);

    o.s(XML_HEAD);
    o.s(RELS_OPEN);
    o.s("<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout\" Target=\"../slideLayouts/slideLayout1.xml\"/>\
<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme\" Target=\"../theme/theme1.xml\"/></Relationships>");
    let part = o.take();
    zip.file(b"ppt/slideMasters/_rels/slideMaster1.xml.rels", &part);

    o.s(XML_HEAD);
    o.s("<p:sldLayout ");
    o.s(NS);
    o.s(" type=\"blank\"><p:cSld name=\"Blank\"><p:spTree>");
    o.s(EMPTY_TREE);
    o.s("</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>");
    let part = o.take();
    zip.file(b"ppt/slideLayouts/slideLayout1.xml", &part);

    o.s(XML_HEAD);
    o.s(RELS_OPEN);
    o.s("<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster\" Target=\"../slideMasters/slideMaster1.xml\"/></Relationships>");
    let part = o.take();
    zip.file(b"ppt/slideLayouts/_rels/slideLayout1.xml.rels", &part);

    o.s(XML_HEAD);
    o.s(THEME_XML);
    let part = o.take();
    zip.file(b"ppt/theme/theme1.xml", &part);

    Written {
        zip: zip.finish(),
        warnings,
        field_counter: ctx.field_counter,
    }
}

const THEME_XML: &str = "<a:theme xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" name=\"Office Theme\"><a:themeElements>\
<a:clrScheme name=\"Office\"><a:dk1><a:sysClr val=\"windowText\" lastClr=\"000000\"/></a:dk1><a:lt1><a:sysClr val=\"window\" lastClr=\"FFFFFF\"/></a:lt1>\
<a:dk2><a:srgbClr val=\"1F497D\"/></a:dk2><a:lt2><a:srgbClr val=\"EEECE1\"/></a:lt2><a:accent1><a:srgbClr val=\"4F81BD\"/></a:accent1>\
<a:accent2><a:srgbClr val=\"C0504D\"/></a:accent2><a:accent3><a:srgbClr val=\"9BBB59\"/></a:accent3><a:accent4><a:srgbClr val=\"8064A2\"/></a:accent4>\
<a:accent5><a:srgbClr val=\"4BACC6\"/></a:accent5><a:accent6><a:srgbClr val=\"F79646\"/></a:accent6><a:hlink><a:srgbClr val=\"0000FF\"/></a:hlink>\
<a:folHlink><a:srgbClr val=\"800080\"/></a:folHlink></a:clrScheme>\
<a:fontScheme name=\"Office\"><a:majorFont><a:latin typeface=\"Arial\"/><a:ea typeface=\"\"/><a:cs typeface=\"\"/></a:majorFont>\
<a:minorFont><a:latin typeface=\"Arial\"/><a:ea typeface=\"\"/><a:cs typeface=\"\"/></a:minorFont></a:fontScheme>\
<a:fmtScheme name=\"Office\"><a:fillStyleLst><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill></a:fillStyleLst>\
<a:lnStyleLst><a:ln w=\"9525\"><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill></a:ln><a:ln w=\"25400\"><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill></a:ln><a:ln w=\"38100\"><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill></a:ln></a:lnStyleLst>\
<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>\
<a:bgFillStyleLst><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill></a:bgFillStyleLst>\
</a:fmtScheme></a:themeElements></a:theme>";

/* ---------- the zip ---------- */

/// JSZip deflated at pako's level 6: lazy matching, 128-long chains. zlib-rs
/// runs its levels 3-6 through zlib-ng's faster "medium" matcher, which packs
/// a few percent looser; its level 7 is the lazy matcher with longer chains,
/// so the parts come out no bigger than JSZip's.
const DEFLATE_LEVEL: i32 = 7;

struct Entry {
    name: Vec<u8>,
    dir: bool,
    crc: u32,
    size: u32,
    data: Vec<u8>,
}

/// JSZip's `file()` + `generateAsync({ compression: 'DEFLATE' })`: a file's
/// missing parent folders become entries just before it, folders are
/// stored, files deflated.
struct Zip {
    entries: Vec<Entry>,
    deflate: zlib_rs::Deflate,
    time: u16,
    date: u16,
}

impl Zip {
    fn new(opts: &Options) -> Zip {
        Zip {
            entries: Vec::new(),
            deflate: zlib_rs::Deflate::new(DEFLATE_LEVEL, false, 15),
            time: opts.dos_time,
            date: opts.dos_date,
        }
    }

    fn has(&self, name: &[u8]) -> Option<usize> {
        self.entries.iter().position(|e| e.name == name)
    }

    fn folder(&mut self, name: &[u8]) {
        if let Some(parent) = parent_folder(name) {
            let mut folder = parent.to_vec();
            folder.push(b'/');
            if self.has(&folder).is_none() {
                self.folder(&folder);
                self.entries.push(Entry {
                    name: folder,
                    dir: true,
                    crc: 0,
                    size: 0,
                    data: Vec::new(),
                });
            }
        }
    }

    fn file(&mut self, name: &[u8], data: &[u8]) {
        self.folder(name);
        let mut out = vec![0u8; zlib_rs::compress_bound(data.len()) + 16];
        self.deflate.reset();
        let _ = self
            .deflate
            .compress(data, &mut out, zlib_rs::DeflateFlush::Finish);
        out.truncate(self.deflate.total_out() as usize);
        let entry = Entry {
            name: name.to_vec(),
            dir: false,
            crc: zlib_rs::crc32::crc32(0, data),
            size: data.len() as u32,
            data: out,
        };
        match self.has(name) {
            Some(at) => self.entries[at] = entry,
            None => self.entries.push(entry),
        }
    }

    fn finish(self) -> Vec<u8> {
        let total: usize = self
            .entries
            .iter()
            .map(|e| 30 + 46 + 2 * e.name.len() + e.data.len())
            .sum::<usize>()
            + 22;
        let mut out = Vec::with_capacity(total);
        let mut offsets = Vec::with_capacity(self.entries.len());
        let put16 = |out: &mut Vec<u8>, n: u16| out.extend_from_slice(&n.to_le_bytes());
        let put32 = |out: &mut Vec<u8>, n: u32| out.extend_from_slice(&n.to_le_bytes());
        let header = |out: &mut Vec<u8>, e: &Entry, time: u16, date: u16| {
            put16(out, 0x000a);
            put16(out, 0);
            put16(out, if e.dir { 0 } else { 8 });
            put16(out, time);
            put16(out, date);
            put32(out, e.crc);
            put32(out, e.data.len() as u32);
            put32(out, e.size);
            put16(out, e.name.len() as u16);
            put16(out, 0);
        };
        for e in &self.entries {
            offsets.push(out.len() as u32);
            put32(&mut out, 0x0403_4b50);
            header(&mut out, e, self.time, self.date);
            out.extend_from_slice(&e.name);
            out.extend_from_slice(&e.data);
        }
        let central = out.len() as u32;
        for (e, offset) in self.entries.iter().zip(offsets) {
            put32(&mut out, 0x0201_4b50);
            put16(&mut out, 0x0014);
            header(&mut out, e, self.time, self.date);
            put16(&mut out, 0);
            put16(&mut out, 0);
            put16(&mut out, 0);
            put32(&mut out, if e.dir { 0x10 } else { 0 });
            put32(&mut out, offset);
            out.extend_from_slice(&e.name);
        }
        let central_len = out.len() as u32 - central;
        put32(&mut out, 0x0605_4b50);
        put16(&mut out, 0);
        put16(&mut out, 0);
        put16(&mut out, self.entries.len() as u16);
        put16(&mut out, self.entries.len() as u16);
        put32(&mut out, central_len);
        put32(&mut out, central);
        put16(&mut out, 0);
        out
    }
}

/// JSZip's parentFolder: the path up to its last '/' (none at the root).
fn parent_folder(path: &[u8]) -> Option<&[u8]> {
    let path = path.strip_suffix(b"/").unwrap_or(path);
    match path.iter().rposition(|&c| c == b'/') {
        Some(at) if at > 0 => Some(&path[..at]),
        _ => None,
    }
}
