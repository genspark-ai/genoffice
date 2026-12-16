//! Text the way the TypeScript held it: UTF-16 code units, decoded by
//! `TextDecoder` (replacement characters, a leading BOM dropped), trimmed by
//! `String.prototype.trim`, and encoded to UTF-8 the way JSZip writes a
//! string part.

use crate::prelude::*;

pub type Units = Vec<u16>;

pub fn units(s: &str) -> Units {
    s.encode_utf16().collect()
}

/// `new TextDecoder('utf-16le').decode(bytes)`
pub fn decode_utf16le(bytes: &[u8]) -> Units {
    let mut out = Vec::with_capacity(bytes.len() / 2 + 1);
    let mut lead: Option<u16> = None;
    let mut i = 0;
    while i + 1 < bytes.len() {
        let unit = u16::from_le_bytes([bytes[i], bytes[i + 1]]);
        i += 2;
        if let Some(l) = lead.take() {
            if (0xdc00..=0xdfff).contains(&unit) {
                out.push(l);
                out.push(unit);
                continue;
            }
            out.push(0xfffd);
        }
        if (0xd800..=0xdbff).contains(&unit) {
            lead = Some(unit);
        } else if (0xdc00..=0xdfff).contains(&unit) {
            out.push(0xfffd);
        } else {
            out.push(unit);
        }
    }
    // a pending lead surrogate and an odd trailing byte make one error
    if lead.is_some() || i < bytes.len() {
        out.push(0xfffd);
    }
    // ignoreBOM is unset: a leading U+FEFF (from the bytes FF FE) is the BOM
    if bytes.len() >= 2 && bytes[0] == 0xff && bytes[1] == 0xfe {
        out.remove(0);
    }
    out
}

/// `new TextDecoder().decode(bytes)` (UTF-8, replacement, BOM dropped)
pub fn decode_utf8(bytes: &[u8]) -> Units {
    let mut out = Vec::with_capacity(bytes.len());
    let push = |cp: u32, out: &mut Units| {
        if cp >= 0x10000 {
            let c = cp - 0x10000;
            out.push(0xd800 | (c >> 10) as u16);
            out.push(0xdc00 | (c & 0x3ff) as u16);
        } else {
            out.push(cp as u16);
        }
    };
    let (mut needed, mut seen, mut cp) = (0u32, 0u32, 0u32);
    let (mut lower, mut upper) = (0x80u8, 0xbfu8);
    let mut i = 0;
    while i < bytes.len() {
        let b = bytes[i];
        if needed == 0 {
            i += 1;
            match b {
                0x00..=0x7f => push(b as u32, &mut out),
                0xc2..=0xdf => {
                    needed = 1;
                    cp = (b & 0x1f) as u32;
                }
                0xe0..=0xef => {
                    if b == 0xe0 {
                        lower = 0xa0;
                    }
                    if b == 0xed {
                        upper = 0x9f;
                    }
                    needed = 2;
                    cp = (b & 0xf) as u32;
                }
                0xf0..=0xf4 => {
                    if b == 0xf0 {
                        lower = 0x90;
                    }
                    if b == 0xf4 {
                        upper = 0x8f;
                    }
                    needed = 3;
                    cp = (b & 0x7) as u32;
                }
                _ => push(0xfffd, &mut out),
            }
            continue;
        }
        if b < lower || b > upper {
            // the byte starts over
            needed = 0;
            seen = 0;
            cp = 0;
            lower = 0x80;
            upper = 0xbf;
            push(0xfffd, &mut out);
            continue;
        }
        i += 1;
        lower = 0x80;
        upper = 0xbf;
        cp = (cp << 6) | (b & 0x3f) as u32;
        seen += 1;
        if seen == needed {
            push(cp, &mut out);
            needed = 0;
            seen = 0;
            cp = 0;
        }
    }
    if needed != 0 {
        push(0xfffd, &mut out);
    }
    if bytes.starts_with(&[0xef, 0xbb, 0xbf]) {
        out.remove(0);
    }
    out
}

/// Windows-1252's 0x80–0x9F block as Unicode (the five undefined bytes keep their value).
pub fn cp1252(unit: u16) -> u16 {
    match unit {
        0x80 => 0x20ac,
        0x82 => 0x201a,
        0x83 => 0x0192,
        0x84 => 0x201e,
        0x85 => 0x2026,
        0x86 => 0x2020,
        0x87 => 0x2021,
        0x88 => 0x02c6,
        0x89 => 0x2030,
        0x8a => 0x0160,
        0x8b => 0x2039,
        0x8c => 0x0152,
        0x8e => 0x017d,
        0x91 => 0x2018,
        0x92 => 0x2019,
        0x93 => 0x201c,
        0x94 => 0x201d,
        0x95 => 0x2022,
        0x96 => 0x2013,
        0x97 => 0x2014,
        0x98 => 0x02dc,
        0x99 => 0x2122,
        0x9a => 0x0161,
        0x9b => 0x203a,
        0x9c => 0x0153,
        0x9e => 0x017e,
        0x9f => 0x0178,
        other => other,
    }
}

/// `nameSpecials`: the cp1252 runes named, the bullet markers blanked.
pub fn name_specials(text: &mut [u16]) {
    for u in text.iter_mut() {
        *u = if *u == 0x1e || *u == 0x1f {
            0x20
        } else {
            cp1252(*u)
        };
    }
}

/// `normalizeRunes`: soft breaks to newlines, then `\r\n?` to `\n`.
pub fn normalize_runes(text: &[u16]) -> Units {
    let mut out = Vec::with_capacity(text.len());
    let mut i = 0;
    while i < text.len() {
        let u = text[i];
        i += 1;
        match u {
            0x0b => out.push(0x0a),
            0x1e | 0x1f => out.push(0x20),
            0x0d => {
                out.push(0x0a);
                if i < text.len() && text[i] == 0x0a {
                    i += 1;
                }
            }
            other => out.push(cp1252(other)),
        }
    }
    out
}

/// `normalizeRaw`: `\r` and `\u000b` to `\n`, the bullet markers to spaces.
pub fn normalize_raw(text: &[u16]) -> Units {
    text.iter()
        .map(|&u| match u {
            0x0d | 0x0b => 0x0a,
            0x1e | 0x1f => 0x20,
            other => other,
        })
        .collect()
}

/// What `\s` and `String.prototype.trim` count as white space.
pub fn is_space(u: u16) -> bool {
    matches!(
        u,
        0x09..=0x0d
            | 0x20
            | 0xa0
            | 0x1680
            | 0x2000..=0x200a
            | 0x2028
            | 0x2029
            | 0x202f
            | 0x205f
            | 0x3000
            | 0xfeff
    )
}

pub fn trim(text: &[u16]) -> &[u16] {
    let start = text
        .iter()
        .position(|&u| !is_space(u))
        .unwrap_or(text.len());
    let end = text
        .iter()
        .rposition(|&u| !is_space(u))
        .map_or(start, |e| e + 1);
    &text[start..end.max(start)]
}

pub fn is_blank(text: &[u16]) -> bool {
    text.iter().all(|&u| is_space(u))
}

/// How a lone surrogate reaches the part's bytes: JSZip encodes a string with
/// `Buffer.from(text, 'utf-8')` where a Buffer exists (U+FFFD) and with its
/// own encoder elsewhere (the surrogate's three-byte form).
#[derive(Clone, Copy, PartialEq)]
pub enum Lone {
    Replace,
    Keep,
}

pub fn push_utf8_cp(out: &mut Vec<u8>, cp: u32) {
    if cp < 0x80 {
        out.push(cp as u8);
    } else if cp < 0x800 {
        out.push(0xc0 | (cp >> 6) as u8);
        out.push(0x80 | (cp & 0x3f) as u8);
    } else if cp < 0x10000 {
        out.push(0xe0 | (cp >> 12) as u8);
        out.push(0x80 | ((cp >> 6) & 0x3f) as u8);
        out.push(0x80 | (cp & 0x3f) as u8);
    } else {
        out.push(0xf0 | (cp >> 18) as u8);
        out.push(0x80 | ((cp >> 12) & 0x3f) as u8);
        out.push(0x80 | ((cp >> 6) & 0x3f) as u8);
        out.push(0x80 | (cp & 0x3f) as u8);
    }
}

/// The code points of UTF-16 text: pairs joined, lone surrogates as themselves.
pub fn code_points(text: &[u16]) -> impl Iterator<Item = (u32, usize)> + '_ {
    let mut i = 0;
    core::iter::from_fn(move || {
        if i >= text.len() {
            return None;
        }
        let u = text[i] as u32;
        if (0xd800..=0xdbff).contains(&u) && i + 1 < text.len() {
            let t = text[i + 1] as u32;
            if (0xdc00..=0xdfff).contains(&t) {
                i += 2;
                return Some((0x10000 + ((u - 0xd800) << 10) + (t - 0xdc00), 2));
            }
        }
        i += 1;
        Some((u, 1))
    })
}

/// `escapeXml` followed by the UTF-8 encoding of the part: characters XML
/// cannot carry are dropped first (which can join two lone halves into a
/// pair, as it did in the string), then `& < > "` are escaped.
pub fn push_escaped(out: &mut Vec<u8>, text: &[u16], lone: Lone) {
    let legal =
        |c: u32| (c >= 0x20 && c != 0xfffe && c != 0xffff) || c == 0x9 || c == 0xa || c == 0xd;
    let simple = text.iter().all(|&u| !(0xd800..=0xdfff).contains(&u));
    let filtered: Units;
    let kept: &[u16] = if simple && text.iter().all(|&u| legal(u as u32)) {
        text
    } else {
        let mut f = Vec::with_capacity(text.len());
        let mut i = 0;
        for (cp, n) in code_points(text) {
            if legal(cp) {
                f.extend_from_slice(&text[i..i + n]);
            }
            i += n;
        }
        filtered = f;
        &filtered
    };
    for (cp, _) in code_points(kept) {
        match cp {
            0x26 => out.extend_from_slice(b"&amp;"),
            0x3c => out.extend_from_slice(b"&lt;"),
            0x3e => out.extend_from_slice(b"&gt;"),
            0x22 => out.extend_from_slice(b"&quot;"),
            0xd800..=0xdfff if lone == Lone::Replace => push_utf8_cp(out, 0xfffd),
            c => push_utf8_cp(out, c),
        }
    }
}

/// A JSON string literal of UTF-16 text (every unit kept, lone surrogates too).
pub fn push_json_string(out: &mut Vec<u8>, text: &[u16]) {
    out.push(b'"');
    for &u in text {
        match u {
            0x22 => out.extend_from_slice(b"\\\""),
            0x5c => out.extend_from_slice(b"\\\\"),
            0x20..=0x7e => out.push(u as u8),
            _ => {
                const HEX: &[u8; 16] = b"0123456789abcdef";
                out.extend_from_slice(b"\\u");
                for shift in [12, 8, 4, 0] {
                    out.push(HEX[((u >> shift) & 0xf) as usize]);
                }
            }
        }
    }
    out.push(b'"');
}

/// ASCII word characters, as a regex `\b` sees them.
pub fn is_word(u: u16) -> bool {
    matches!(u, 0x30..=0x39 | 0x41..=0x5a | 0x61..=0x7a | 0x5f)
}

pub fn find(hay: &[u16], needle: &[u16], from: usize) -> Option<usize> {
    if needle.is_empty() || from > hay.len() || hay.len() - from < needle.len() {
        return None;
    }
    let first = needle[0];
    let last = hay.len() - needle.len();
    let mut i = from;
    while i <= last {
        if hay[i] == first && &hay[i..i + needle.len()] == needle {
            return Some(i);
        }
        i += 1;
    }
    None
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn decodes_utf16_like_text_decoder() {
        assert_eq!(decode_utf16le(&[0x41, 0]), vec![0x41]);
        assert_eq!(decode_utf16le(&[0xff, 0xfe, 0x41, 0]), vec![0x41]);
        assert_eq!(decode_utf16le(&[0x41, 0, 0x42]), vec![0x41, 0xfffd]);
        assert_eq!(decode_utf16le(&[0x00, 0xd8, 0x41, 0]), vec![0xfffd, 0x41]);
        assert_eq!(decode_utf16le(&[0x00, 0xd8, 0x41]), vec![0xfffd]);
        assert_eq!(decode_utf16le(&[0x00, 0xdc]), vec![0xfffd]);
        assert_eq!(
            decode_utf16le(&[0x3d, 0xd8, 0x00, 0xde]),
            vec![0xd83d, 0xde00]
        );
    }

    #[test]
    fn decodes_utf8_like_text_decoder() {
        assert_eq!(decode_utf8(b"\xef\xbb\xbfab"), units("ab"));
        assert_eq!(decode_utf8(b"a\xe2\x82"), vec![0x61, 0xfffd]);
        assert_eq!(decode_utf8(b"\xe2\x82a"), vec![0xfffd, 0x61]);
        assert_eq!(decode_utf8(b"\xed\xa0\x80"), vec![0xfffd, 0xfffd, 0xfffd]);
        assert_eq!(decode_utf8(b"\xf0\x9f\x98\x80"), vec![0xd83d, 0xde00]);
    }

    #[test]
    fn escapes_after_dropping_illegal_characters() {
        let mut out = Vec::new();
        push_escaped(&mut out, &[0xd800, 0x01, 0xdc00, 0x26], Lone::Replace);
        assert_eq!(out, "\u{10000}&amp;".as_bytes());
        let mut out = Vec::new();
        push_escaped(&mut out, &[0xd800, 0x41], Lone::Replace);
        assert_eq!(out, "\u{fffd}A".as_bytes());
        let mut out = Vec::new();
        push_escaped(&mut out, &[0xd800], Lone::Keep);
        assert_eq!(out, vec![0xed, 0xa0, 0x80]);
    }
}
