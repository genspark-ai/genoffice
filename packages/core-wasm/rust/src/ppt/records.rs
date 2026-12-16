//! The MS-PPT record walk (records.ts). Every record opens with a 16-bit
//! (version:4 | instance:12), a 16-bit type and a 32-bit length; containers
//! carry version 0xF.

use super::text::{decode_utf16le, name_specials, normalize_runes, Units};
use super::Fail;
use crate::prelude::*;

pub const HEADER: usize = 8;

pub mod types {
    pub const DOCUMENT_CONTAINER: u16 = 0x03e8;
    pub const ENVIRONMENT: u16 = 0x03f2;
    pub const PP_DRAWING_GROUP: u16 = 0x040b;
    pub const PP_DRAWING: u16 = 0x040c;
    pub const FONT_COLLECTION: u16 = 0x07d5;
    pub const COLOR_SCHEME_ATOM: u16 = 0x07f0;
    pub const OE_PLACEHOLDER_ATOM: u16 = 0x0bc3;
    pub const OUTLINE_TEXT_REF_ATOM: u16 = 0x0f9e;
    pub const STYLE_TEXT_PROP_ATOM: u16 = 0x0fa1;
    pub const TX_MASTER_STYLE_ATOM: u16 = 0x0fa3;
    pub const TEXT_RULER_ATOM: u16 = 0x0fa6;
    pub const FONT_ENTITY_ATOM: u16 = 0x0fb7;
    pub const DOCUMENT_ATOM: u16 = 0x03e9;
    pub const SLIDE_CONTAINER: u16 = 0x03ee;
    pub const SLIDE_ATOM: u16 = 0x03ef;
    pub const SLIDE_PERSIST_ATOM: u16 = 0x03f3;
    pub const MAIN_MASTER_CONTAINER: u16 = 0x03f8;
    pub const TEXT_HEADER_ATOM: u16 = 0x0f9f;
    pub const TEXT_CHARS_ATOM: u16 = 0x0fa0;
    pub const TEXT_BYTES_ATOM: u16 = 0x0fa8;
    pub const SLIDE_LIST_WITH_TEXT: u16 = 0x0ff0;
    pub const CSTRING: u16 = 0x0fba;
    pub const STYLE_TEXT_PROP9_ATOM: u16 = 0x0fac;
    pub const OUTLINE_TEXT_PROPS9: u16 = 0x0fae;
    pub const OUTLINE_TEXT_PROPS_HEADER9_ATOM: u16 = 0x0faf;
    pub const LIST: u16 = 0x07d0;
    pub const PROG_TAGS: u16 = 0x1388;
    pub const PROG_BINARY_TAG: u16 = 0x138a;
    pub const BINARY_TAG_EXTENSION: u16 = 0x138b;
    pub const USER_EDIT_ATOM: u16 = 0x0ff5;
    pub const CURRENT_USER_ATOM: u16 = 0x0ff6;
    pub const PERSIST_PTR_INCREMENTAL_BLOCK: u16 = 0x1772;
    pub const ESCHER_CLIENT_TEXTBOX: u16 = 0xf00d;
}

#[derive(Clone, Copy, Debug, PartialEq)]
pub struct Rec {
    pub version: u16,
    pub instance: u16,
    pub typ: u16,
    pub length: u32,
    /// offset of the payload in the stream
    pub offset: usize,
}

impl Rec {
    pub fn end(&self) -> usize {
        self.offset + self.length as usize
    }
    pub fn payload<'a>(&self, stream: &'a [u8]) -> &'a [u8] {
        &stream[self.offset..self.end()]
    }
    /// MS-PPT containers carry version 0xF; the Escher client textbox holds records too.
    pub fn is_container(&self) -> bool {
        self.version == 0xf || self.typ == types::ESCHER_CLIENT_TEXTBOX
    }
}

pub fn u16_at(s: &[u8], at: usize) -> u16 {
    u16::from_le_bytes([s[at], s[at + 1]])
}

pub fn u32_at(s: &[u8], at: usize) -> u32 {
    u32::from_le_bytes([s[at], s[at + 1], s[at + 2], s[at + 3]])
}

pub fn i32_at(s: &[u8], at: usize) -> i32 {
    u32_at(s, at) as i32
}

pub fn i16_at(s: &[u8], at: usize) -> i16 {
    u16_at(s, at) as i16
}

/// The record at `at` if its payload ends by `to` (else the declared length).
fn header(s: &[u8], at: usize, to: usize) -> Result<Rec, (u16, u32)> {
    let head = u16_at(s, at);
    let typ = u16_at(s, at + 2);
    let length = u32_at(s, at + 4);
    let offset = at + HEADER;
    if offset as u64 + length as u64 > to as u64 {
        return Err((typ, length));
    }
    Ok(Rec {
        version: head & 0xf,
        instance: head >> 4,
        typ,
        length,
        offset,
    })
}

/// `walkRecords`: a record that runs past `to` fails the walk when it is reached.
pub fn walk(s: &[u8], from: usize, to: usize) -> impl Iterator<Item = Result<Rec, Fail>> + '_ {
    let mut at = from;
    let mut done = false;
    core::iter::from_fn(move || {
        if done || at + HEADER > to {
            return None;
        }
        match header(s, at, to) {
            Ok(rec) => {
                at = rec.end();
                Some(Ok(rec))
            }
            Err((typ, length)) => {
                done = true;
                let mut detail = Vec::new();
                detail.extend_from_slice(b"record ");
                super::num::write_hex(&mut detail, typ as u64);
                detail.extend_from_slice(b" claims ");
                super::num::write_u(&mut detail, length as u64);
                detail.extend_from_slice(b" bytes");
                Some(Err(Fail::legacy_detail(super::code::TRUNCATED, detail)))
            }
        }
    })
}

/// `walkRecordsLenient`: a damaged record ends the walk.
pub fn lenient(s: &[u8], from: usize, to: usize) -> impl Iterator<Item = Rec> + '_ {
    let mut at = from;
    core::iter::from_fn(move || {
        if at + HEADER > to {
            return None;
        }
        let rec = header(s, at, to).ok()?;
        at = rec.end();
        Some(rec)
    })
}

pub fn lenient_in<'a>(s: &'a [u8], rec: &Rec) -> impl Iterator<Item = Rec> + 'a {
    lenient(s, rec.offset, rec.end())
}

/// `recordAt`: the record at a stream offset, or none when it would run off.
pub fn record_at(s: &[u8], offset: u64) -> Option<Rec> {
    if offset + HEADER as u64 > s.len() as u64 {
        return None;
    }
    header(s, offset as usize, s.len()).ok()
}

/// `rawTextChars`: UTF-16LE as PowerPoint stores it, specials named.
pub fn raw_text_chars(payload: &[u8]) -> Units {
    let mut text = decode_utf16le(payload);
    name_specials(&mut text);
    text
}

/// `rawTextBytes`: one byte per character.
pub fn raw_text_bytes(payload: &[u8]) -> Units {
    let mut text: Units = payload.iter().map(|&b| b as u16).collect();
    name_specials(&mut text);
    text
}

/// `decodeTextChars` / `decodeTextBytes` by the atom's type.
pub fn text_of(s: &[u8], rec: &Rec) -> Units {
    normalize_runes(&raw_text_of(s, rec))
}

pub fn raw_text_of(s: &[u8], rec: &Rec) -> Units {
    let payload = rec.payload(s);
    if rec.typ == types::TEXT_CHARS_ATOM {
        raw_text_chars(payload)
    } else {
        raw_text_bytes(payload)
    }
}
