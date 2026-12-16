//! The metroBlob (metro.ts): PowerPoint 2007+'s DrawingML copy of a shape,
//! an OPC package whose drs/shapexml.xml says what the legacy records cannot.
//! The regular expressions of the TypeScript are matched by hand here, over
//! the same UTF-16 text, with JavaScript's `\s` and `\b`.

use super::flate;
use super::records::{u16_at, u32_at};
use super::text::{decode_utf8, find, is_space, is_word, units};
use crate::prelude::*;

const MAX_METRO_PART_BYTES: usize = 16 * 1024 * 1024;

/// a part's bytes: a slice of the blob (stored) or inflated
enum Part<'a> {
    Stored(&'a [u8]),
    Inflated(Vec<u8>),
}

impl Part<'_> {
    fn bytes(&self) -> &[u8] {
        match self {
            Part::Stored(b) => b,
            Part::Inflated(v) => v,
        }
    }
}

fn is_shape_xml(name: &[u8]) -> bool {
    const NAME: &[u8] = b"drs/shapexml.xml";
    // TextDecoder drops a leading UTF-8 BOM before the names are compared
    name == NAME
        || (name.len() == NAME.len() + 3
            && name.starts_with(&[0xef, 0xbb, 0xbf])
            && &name[3..] == NAME)
}

fn shape_xml(bytes: &[u8]) -> Option<Part<'_>> {
    let len = bytes.len() as i64;
    let mut eocd: i64 = -1;
    let mut at = len - 22;
    while at >= 0 && at >= len - 22 - 0xffff {
        if u32_at(bytes, at as usize) == 0x0605_4b50 {
            eocd = at;
            break;
        }
        at -= 1;
    }
    if eocd < 0 {
        return None;
    }
    let eocd = eocd as usize;
    let count = u16_at(bytes, eocd + 10) as u32;
    let mut at = u32_at(bytes, eocd + 16) as u64;
    let len = bytes.len() as u64;
    let mut i = 0;
    while i < count && at + 46 <= len {
        let a = at as usize;
        if u32_at(bytes, a) != 0x0201_4b50 {
            return None;
        }
        let method = u16_at(bytes, a + 10);
        let compressed = u32_at(bytes, a + 20) as u64;
        let name_length = u16_at(bytes, a + 28) as u64;
        let extra_length = u16_at(bytes, a + 30) as u64;
        let comment_length = u16_at(bytes, a + 32) as u64;
        let local = u32_at(bytes, a + 42) as u64;
        let name_end = (at + 46 + name_length).min(len) as usize;
        if is_shape_xml(&bytes[a + 46..name_end]) {
            if local + 30 > len {
                return None;
            }
            let l = local as usize;
            let data_at = local + 30 + u16_at(bytes, l + 26) as u64 + u16_at(bytes, l + 28) as u64;
            let from = data_at.min(len) as usize;
            let to = (data_at + compressed).min(len) as usize;
            let data = &bytes[from..to.max(from)];
            if method == 0 {
                return Some(Part::Stored(data));
            }
            if method != 8 {
                return None;
            }
            // fflate's streaming Inflate: a 32 KB window to start, the cap checked after
            return flate::inflate(data, 32768, MAX_METRO_PART_BYTES)
                .ok()
                .map(Part::Inflated);
        }
        at += 46 + name_length + extra_length + comment_length;
        i += 1;
    }
    None
}

/// `/<tag\b[^>]*>([\s\S]*?)<\/close>/` (the tag's attributes skipped), or
/// with `literal` the opening tag `open` exactly.
fn element_body<'a>(
    text: &'a [u16],
    open: &[u16],
    close: &[u16],
    literal: bool,
) -> Option<&'a [u16]> {
    let mut from = 0;
    while let Some(k) = find(text, open, from) {
        from = k + 1;
        let after = k + open.len();
        if literal {
            let end = find(text, close, after)?;
            return Some(&text[after..end]);
        }
        if after < text.len() && is_word(text[after]) {
            continue;
        }
        let gt = text[after..].iter().position(|&u| u == b'>' as u16)? + after;
        let end = find(text, close, gt + 1)?;
        return Some(&text[gt + 1..end]);
    }
    None
}

/// `/\bname="(-?\d+)"/` as its number.
fn int_attribute(text: &[u16], name: &[u16]) -> Option<f64> {
    let mut from = 0;
    while let Some(k) = find(text, name, from) {
        from = k + 1;
        if k > 0 && is_word(text[k - 1]) {
            continue;
        }
        let mut p = k + name.len();
        let start = p;
        if p < text.len() && text[p] == b'-' as u16 {
            p += 1;
        }
        let digits = p;
        while p < text.len() && (b'0' as u16..=b'9' as u16).contains(&text[p]) {
            p += 1;
        }
        if p == digits || p >= text.len() || text[p] != b'"' as u16 {
            continue;
        }
        let literal: String = text[start..p].iter().map(|&u| u as u8 as char).collect();
        return literal.parse::<f64>().ok();
    }
    None
}

pub struct Indent {
    pub mar_l: Option<f64>,
    pub indent: Option<f64>,
}

/// The per-paragraph marL / indent (EMU) of the blob's text body, when it has one.
pub fn paragraph_indents(blob: &[u8]) -> Option<Vec<Indent>> {
    let part = shape_xml(blob)?;
    let text = decode_utf8(part.bytes());
    let body = element_body(&text, &units("<p:txBody>"), &units("</p:txBody>"), true)?;
    if body.is_empty() {
        return None;
    }
    // body.split(/<a:p[\s>]/).slice(1)
    let sep = units("<a:p");
    let mut pieces: Vec<&[u16]> = Vec::new();
    let mut p = 0;
    let mut q = 0;
    while let Some(k) = find(body, &sep, q) {
        let next = k + sep.len();
        if next < body.len() && (is_space(body[next]) || body[next] == b'>' as u16) {
            pieces.push(&body[p..k]);
            p = next + 1;
            q = p;
        } else {
            q = k + 1;
        }
    }
    pieces.push(&body[p..]);
    let ppr_open = units("<a:pPr");
    let mar_l = units("marL=\"");
    let indent = units("indent=\"");
    let mut out = Vec::new();
    for paragraph in pieces.into_iter().skip(1) {
        let ppr = pptr_attributes(paragraph, &ppr_open);
        out.push(Indent {
            mar_l: int_attribute(ppr, &mar_l),
            indent: int_attribute(ppr, &indent),
        });
    }
    Some(out)
}

/// `/<a:pPr\b([^>]*)>/.exec(paragraph)?.[1] ?? ''`
fn pptr_attributes<'a>(text: &'a [u16], open: &[u16]) -> &'a [u16] {
    let mut from = 0;
    while let Some(k) = find(text, open, from) {
        from = k + 1;
        let after = k + open.len();
        if after < text.len() && is_word(text[after]) {
            continue;
        }
        return match text[after..].iter().position(|&u| u == b'>' as u16) {
            Some(gt) => &text[after..after + gt],
            None => &[],
        };
    }
    &[]
}

/// True when the blob's own outline is `<a:ln><a:noFill/>`.
pub fn line_hidden(blob: &[u8]) -> bool {
    let Some(part) = shape_xml(blob) else {
        return false;
    };
    let text = decode_utf8(part.bytes());
    let Some(sp_pr) = element_body(&text, &units("<p:spPr"), &units("</p:spPr>"), false) else {
        return false;
    };
    if sp_pr.is_empty() {
        return false;
    }
    let Some(ln) = element_body(sp_pr, &units("<a:ln"), &units("</a:ln>"), false) else {
        return false;
    };
    if ln.is_empty() {
        return false;
    }
    let start = ln.iter().position(|&u| !is_space(u)).unwrap_or(ln.len());
    let tag = units("<a:noFill");
    let rest = &ln[start..];
    rest.starts_with(&tag) && (rest.len() == tag.len() || !is_word(rest[tag.len()]))
}
