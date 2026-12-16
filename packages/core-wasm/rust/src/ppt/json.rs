//! The presentation model as JSON, for `parsePptPresentation`: the keys
//! the TypeScript objects carried, `null` where a key was present but
//! undefined (the host turns those back into `undefined`), and numbers
//! JSON cannot carry as `{"$n":"NaN"}` / `{"$n":"Infinity"}` /
//! `{"$n":"-Infinity"}`.

use super::num;
use super::parse::{Alpha, AnyShape, Fill, Line, Placement, Presentation, TextBody};
use super::style::{ResolvedParagraph, ResolvedRun};
use super::text::push_json_string;
use crate::prelude::*;

struct J {
    out: Vec<u8>,
}

impl J {
    fn s(&mut self, raw: &str) {
        self.out.extend_from_slice(raw.as_bytes());
    }
    fn n(&mut self, x: f64) {
        if x.is_finite() {
            num::write(&mut self.out, x, true);
        } else {
            self.s("{\"$n\":\"");
            num::write(&mut self.out, x, false);
            self.s("\"}");
        }
    }
    fn b(&mut self, v: bool) {
        self.s(if v { "true" } else { "false" });
    }
    fn str16(&mut self, text: &[u16]) {
        push_json_string(&mut self.out, text);
    }
    fn hex(&mut self, rgb: u32) {
        const HEX: &[u8; 16] = b"0123456789ABCDEF";
        self.out.push(b'"');
        for shift in [20, 16, 12, 8, 4, 0] {
            self.out.push(HEX[((rgb >> shift) & 0xf) as usize]);
        }
        self.out.push(b'"');
    }
    fn opt_hex(&mut self, rgb: Option<u32>) {
        match rgb {
            Some(c) => self.hex(c),
            None => self.s("null"),
        }
    }
    fn opt_str16(&mut self, text: Option<&[u16]>) {
        match text {
            Some(t) => self.str16(t),
            None => self.s("null"),
        }
    }
    fn opt_n(&mut self, x: Option<f64>) {
        match x {
            Some(v) => self.n(v),
            None => self.s("null"),
        }
    }
}

fn fill(j: &mut J, fill: &Fill) {
    match fill {
        Fill::Solid { color, alpha } => {
            j.s("{\"kind\":\"solid\",\"color\":");
            j.hex(*color);
            match alpha {
                Alpha::Absent => {}
                Alpha::Unset => j.s(",\"alpha\":null"),
                Alpha::Value(a) => {
                    j.s(",\"alpha\":");
                    j.n(*a);
                }
            }
            j.s("}");
        }
        Fill::Gradient {
            stops,
            angle,
            radial,
        } => {
            j.s("{\"kind\":\"gradient\",\"stops\":[");
            for (i, (pos, color)) in stops.iter().enumerate() {
                if i > 0 {
                    j.s(",");
                }
                j.s("{\"pos\":");
                j.n(*pos);
                j.s(",\"color\":");
                j.hex(*color);
                j.s("}");
            }
            j.s("],\"angle\":");
            j.n(*angle);
            if let Some(r) = radial {
                j.s(",\"radial\":{\"path\":");
                j.s(if r.shape { "\"shape\"" } else { "\"rect\"" });
                for (k, v) in [
                    (",\"l\":", r.l),
                    (",\"t\":", r.t),
                    (",\"r\":", r.r),
                    (",\"b\":", r.b),
                ] {
                    j.s(k);
                    j.n(v);
                }
                j.s("}");
            }
            j.s("}");
        }
        Fill::Picture { pib, tile } => {
            j.s("{\"kind\":\"picture\",\"pib\":");
            j.n(*pib as f64);
            if *tile {
                j.s(",\"tile\":true");
            }
            j.s("}");
        }
        Fill::Pattern { preset, fg, bg } => {
            j.s("{\"kind\":\"pattern\",\"preset\":\"");
            j.s(preset);
            j.s("\",\"fg\":");
            j.hex(*fg);
            j.s(",\"bg\":");
            j.hex(*bg);
            j.s("}");
        }
        Fill::Background => j.s("{\"kind\":\"background\"}"),
    }
}

fn line(j: &mut J, line: Option<&Line>) {
    let Some(line) = line else {
        return j.s("null");
    };
    j.s("{\"color\":");
    j.hex(line.color);
    j.s(",\"width\":");
    j.n(line.width as f64);
    if let Some(d) = line.dash {
        j.s(",\"dash\":\"");
        j.s(d);
        j.s("\"");
    }
    if let Some(c) = line.compound {
        j.s(",\"compound\":\"");
        j.s(c);
        j.s("\"");
    }
    j.s("}");
}

fn run(j: &mut J, r: &ResolvedRun) {
    j.s("{\"text\":");
    j.str16(&r.text);
    j.s(",\"bold\":");
    j.b(r.bold);
    j.s(",\"italic\":");
    j.b(r.italic);
    j.s(",\"underline\":");
    j.b(r.underline);
    j.s(",\"size\":");
    j.n(r.size);
    j.s(",\"color\":");
    j.hex(r.color);
    j.s(",\"shadow\":");
    j.opt_hex(r.shadow);
    j.s(",\"font\":");
    j.opt_str16(r.font.as_deref().map(|f| f.as_slice()));
    j.s(",\"eaFont\":");
    j.opt_str16(r.ea_font.as_deref().map(|f| f.as_slice()));
    j.s(",\"position\":");
    j.n(r.position);
    if let Some(field) = r.field {
        j.s(",\"field\":\"");
        j.s(field.name());
        j.s("\"");
    }
    j.s("}");
}

fn paragraph(j: &mut J, p: &ResolvedParagraph) {
    j.s("{\"level\":");
    j.n(p.level as f64);
    j.s(",\"align\":");
    j.n(p.align as f64);
    j.s(",\"bullet\":");
    j.b(p.bullet);
    j.s(",\"bulletChar\":");
    j.str16(&[p.bullet_char]);
    j.s(",\"bulletFont\":");
    j.opt_str16(p.bullet_font.as_deref().map(|f| f.as_slice()));
    j.s(",\"bulletColor\":");
    j.opt_hex(p.bullet_color);
    j.s(",\"bulletSize\":");
    j.opt_n(p.bullet_size.map(|v| v as f64));
    j.s(",\"lineSpacing\":");
    j.opt_n(p.line_spacing.map(|v| v as f64));
    j.s(",\"spaceBefore\":");
    j.opt_n(p.space_before.map(|v| v as f64));
    j.s(",\"spaceAfter\":");
    j.opt_n(p.space_after.map(|v| v as f64));
    j.s(",\"leftMargin\":");
    j.n(p.left_margin);
    j.s(",\"indent\":");
    j.n(p.indent);
    if let Some(tabs) = &p.tabs {
        j.s(",\"tabs\":[");
        for (i, tab) in tabs.iter().enumerate() {
            if i > 0 {
                j.s(",");
            }
            j.s("{\"position\":");
            j.n(tab.position as f64);
            j.s(",\"type\":");
            j.n(tab.typ as f64);
            j.s("}");
        }
        j.s("]");
    }
    if let Some(a) = p.auto_number {
        j.s(",\"autoNumber\":{\"scheme\":");
        j.n(a.scheme as f64);
        j.s(",\"startAt\":");
        j.n(a.start_at as f64);
        j.s("}");
    }
    j.s(",\"runs\":[");
    for (i, r) in p.runs.iter().enumerate() {
        if i > 0 {
            j.s(",");
        }
        run(j, r);
    }
    j.s("],\"endSize\":");
    j.n(p.end_size);
    j.s("}");
}

fn text_body(j: &mut J, t: Option<&TextBody>) {
    let Some(t) = t else {
        return j.s("null");
    };
    j.s("{\"kind\":");
    j.n(t.kind as f64);
    j.s(",\"paragraphs\":[");
    for (i, p) in t.paragraphs.iter().enumerate() {
        if i > 0 {
            j.s(",");
        }
        paragraph(j, p);
    }
    j.s("],\"insets\":[");
    for (i, v) in t.insets.iter().enumerate() {
        if i > 0 {
            j.s(",");
        }
        j.n(*v as f64);
    }
    j.s("],\"anchor\":\"");
    j.s(t.anchor);
    j.s("\",\"anchorCenter\":");
    j.b(t.anchor_center);
    j.s(",\"wrap\":");
    j.b(t.wrap);
    j.s(",\"autofit\":");
    j.b(t.autofit);
    j.s(",\"vertical\":");
    match t.vertical {
        Some(v) => {
            j.s("\"");
            j.s(v);
            j.s("\"");
        }
        None => j.s("null"),
    }
    j.s("}");
}

fn placement(j: &mut J, at: &Placement) {
    for (k, v) in [
        (",\"x\":", at.geo.x),
        (",\"y\":", at.geo.y),
        (",\"cx\":", at.geo.cx),
        (",\"cy\":", at.geo.cy),
        (",\"rotation\":", at.rotation),
    ] {
        j.s(k);
        j.n(v);
    }
    j.s(",\"flipH\":");
    j.b(at.flip_h);
    j.s(",\"flipV\":");
    j.b(at.flip_v);
}

fn shape(j: &mut J, s: &AnyShape) {
    match s {
        AnyShape::Picture {
            at,
            pib,
            line: l,
            crop,
            transparent,
        } => {
            j.s("{\"type\":\"picture\"");
            placement(j, at);
            j.s(",\"pib\":");
            j.n(*pib as f64);
            j.s(",\"line\":");
            line(j, l.as_ref());
            if let Some([cl, ct, cr, cb]) = crop {
                j.s(",\"crop\":{\"l\":");
                j.n(*cl);
                j.s(",\"t\":");
                j.n(*ct);
                j.s(",\"r\":");
                j.n(*cr);
                j.s(",\"b\":");
                j.n(*cb);
                j.s("}");
            }
            if let Some(c) = transparent {
                j.s(",\"transparent\":");
                j.hex(*c);
            }
            j.s("}");
        }
        AnyShape::Shape {
            at,
            outline,
            preset,
            path,
            adjust,
            fill: f,
            line: l,
            text,
        } => {
            j.s("{\"type\":\"shape\"");
            placement(j, at);
            if *outline {
                j.s(",\"text\":");
                text_body(j, text.as_ref());
                j.s("}");
                return;
            }
            j.s(",\"preset\":");
            match preset {
                Some(p) => {
                    j.s("\"");
                    j.s(p);
                    j.s("\"");
                }
                None => j.s("null"),
            }
            j.s(",\"path\":");
            match path {
                Some(p) => {
                    j.s("{\"width\":");
                    j.n(p.width);
                    j.s(",\"height\":");
                    j.n(p.height);
                    j.s(",\"commands\":[");
                    for (i, c) in p.commands.iter().enumerate() {
                        if i > 0 {
                            j.s(",");
                        }
                        j.s("{\"kind\":\"");
                        j.s(c.kind.name());
                        j.s("\",\"points\":[");
                        for (k, (x, y)) in c.points.iter().enumerate() {
                            if k > 0 {
                                j.s(",");
                            }
                            j.s("[");
                            j.n(*x);
                            j.s(",");
                            j.n(*y);
                            j.s("]");
                        }
                        j.s("]}");
                    }
                    j.s("]}");
                }
                None => j.s("null"),
            }
            j.s(",\"adjust\":");
            match adjust {
                Some((a1, a2)) => {
                    j.s("{\"adj1\":");
                    j.n(*a1);
                    j.s(",\"adj2\":");
                    j.n(*a2);
                    j.s("}");
                }
                None => j.s("null"),
            }
            j.s(",\"fill\":");
            match f {
                Some(f) => fill(j, f),
                None => j.s("null"),
            }
            j.s(",\"line\":");
            line(j, l.as_ref());
            j.s(",\"text\":");
            text_body(j, text.as_ref());
            j.s("}");
        }
    }
}

/// `{"slides":[…],"slideWidth":…,"slideHeight":…}`
pub fn presentation(p: &Presentation) -> Vec<u8> {
    let mut j = J { out: Vec::new() };
    j.s("{\"slides\":[");
    for (i, slide) in p.slides.iter().enumerate() {
        if i > 0 {
            j.s(",");
        }
        j.s("{\"textSequences\":[");
        for (k, (kind, text)) in slide.text_sequences.iter().enumerate() {
            if k > 0 {
                j.s(",");
            }
            j.s("{\"kind\":");
            j.n(*kind as f64);
            j.s(",\"text\":");
            j.str16(text);
            j.s("}");
        }
        j.s("],\"shapes\":[");
        for (k, s) in slide.shapes.iter().enumerate() {
            if k > 0 {
                j.s(",");
            }
            shape(&mut j, s);
        }
        j.s("],\"background\":");
        fill(&mut j, &slide.background);
        j.s("}");
    }
    j.s("],\"slideWidth\":");
    j.n(p.slide_width as f64);
    j.s(",\"slideHeight\":");
    j.n(p.slide_height as f64);
    j.s("}");
    j.out
}
