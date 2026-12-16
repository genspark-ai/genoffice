//! The XML reader of `@genoffice/hwp2docx` and `@genoffice/odf2ooxml`: what
//! fast-xml-parser 5.12 builds in `preserveOrder` mode with the options both
//! packages pass (attributes kept under `:@` without a prefix, values and
//! text untrimmed and unparsed, the five XML entities decoded, comments and
//! CDATA kept, processing instructions dropped).
//!
//! It follows `OrderedObjParser.parseXml` step by step, on UTF-16 code units
//! like the JavaScript string it reads, so it accepts what that parser
//! accepts, drops what it drops and builds the same tree. Where that parser
//! throws, or where it would read a DOCTYPE (whose entity rules this reader
//! does not carry), the answer is [`Outcome::Defer`]: the host then runs
//! fast-xml-parser itself, so every such input still gets its exact answer.
//!
//! The tree goes to the host as a stream of operations over one string, the
//! document itself followed by the strings entity decoding made:
//! open / empty element (name, attributes), close, text, comment, CDATA.

use crate::prelude::*;

/// fast-xml-parser's `maxNestedTags`
const MAX_NESTED: usize = 100;

pub const OP_OPEN: u32 = 0;
pub const OP_EMPTY: u32 = 1;
pub const OP_CLOSE: u32 = 2;
pub const OP_TEXT: u32 = 3;
pub const OP_COMMENT: u32 = 4;
pub const OP_CDATA: u32 = 5;

/// The parser gives up: the host asks fast-xml-parser.
#[derive(Debug, PartialEq, Eq)]
pub struct Defer;

type R<T> = Result<T, Defer>;

/// What a document reads as.
pub struct Tree {
    /// the document (CR LF and lone CR read as LF), then decoded strings
    pub text: Vec<u16>,
    /// element and attribute names, as start, end pairs into `text`
    pub names: Vec<u32>,
    pub ops: Vec<u32>,
}

// ---- JavaScript string semantics ----------------------------------------------

/// `\s` and the characters `trim()` removes (WhiteSpace and LineTerminator).
#[inline]
pub fn is_js_space(c: u16) -> bool {
    matches!(
        c,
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

fn index_of(s: &[u16], c: u16, from: usize) -> Option<usize> {
    if from >= s.len() {
        return None;
    }
    s[from..].iter().position(|&x| x == c).map(|p| p + from)
}

fn index_of_seq(s: &[u16], pat: &[u16], from: usize) -> Option<usize> {
    let n = pat.len();
    if s.len() < n {
        return None;
    }
    let mut i = from;
    while i + n <= s.len() {
        match index_of(s, pat[0], i) {
            None => return None,
            Some(p) => {
                if p + n <= s.len() && &s[p..p + n] == pat {
                    return Some(p);
                }
                i = p + 1;
            }
        }
    }
    None
}

fn trim_range(s: &[u16], mut a: usize, mut b: usize) -> (usize, usize) {
    while a < b && is_js_space(s[a]) {
        a += 1;
    }
    while b > a && is_js_space(s[b - 1]) {
        b -= 1;
    }
    (a, b)
}

/// `parseInt(text, radix)` for radix 10 or 16: None for NaN, the value
/// saturated past the code point range otherwise (sign kept apart, since
/// `-0` is a zero).
fn parse_int(s: &[u16], radix: u32) -> Option<(bool, u64)> {
    let mut i = 0;
    while i < s.len() && is_js_space(s[i]) {
        i += 1;
    }
    let mut negative = false;
    if i < s.len() && (s[i] == b'-' as u16 || s[i] == b'+' as u16) {
        negative = s[i] == b'-' as u16;
        i += 1;
    }
    if radix == 16
        && i + 1 < s.len()
        && s[i] == b'0' as u16
        && (s[i + 1] == b'x' as u16 || s[i + 1] == b'X' as u16)
    {
        i += 2;
    }
    let mut value: u64 = 0;
    let mut digits = 0;
    while i < s.len() {
        let c = s[i];
        let d = match c {
            0x30..=0x39 => (c - 0x30) as u32,
            0x61..=0x7a => (c - 0x61) as u32 + 10,
            0x41..=0x5a => (c - 0x41) as u32 + 10,
            _ => 99,
        };
        if d >= radix {
            break;
        }
        value = (value * radix as u64 + d as u64).min(1 << 40);
        digits += 1;
        i += 1;
    }
    if digits == 0 {
        None
    } else {
        Some((negative, value))
    }
}

/// `Number(text) === 1.1` (the only version that changes how references read).
fn is_version_1_1(s: &[u16]) -> bool {
    let (a, b) = trim_range(s, 0, s.len());
    let t = &s[a..b];
    // JavaScript's StrDecimalLiteral: sign, digits, '.', digits, exponent
    let mut ascii = String::new();
    for &c in t {
        if c > 0x7f {
            return false;
        }
        ascii.push(c as u8 as char);
    }
    let bytes = ascii.as_bytes();
    let mut i = 0;
    if i < bytes.len() && (bytes[i] == b'+' || bytes[i] == b'-') {
        i += 1;
    }
    let int_start = i;
    while i < bytes.len() && bytes[i].is_ascii_digit() {
        i += 1;
    }
    let int_digits = i - int_start;
    let mut frac_digits = 0;
    if i < bytes.len() && bytes[i] == b'.' {
        i += 1;
        let f = i;
        while i < bytes.len() && bytes[i].is_ascii_digit() {
            i += 1;
        }
        frac_digits = i - f;
    }
    if int_digits + frac_digits == 0 {
        return false;
    }
    if i < bytes.len() && (bytes[i] == b'e' || bytes[i] == b'E') {
        i += 1;
        if i < bytes.len() && (bytes[i] == b'+' || bytes[i] == b'-') {
            i += 1;
        }
        let e = i;
        while i < bytes.len() && bytes[i].is_ascii_digit() {
            i += 1;
        }
        if i == e {
            return false;
        }
    }
    if i != bytes.len() {
        return false;
    }
    match ascii.parse::<f64>() {
        Ok(v) => v == 1.1,
        Err(_) => false,
    }
}

// ---- names ---------------------------------------------------------------------

fn ascii_eq(s: &[u16], t: &str) -> bool {
    s.len() == t.len() && s.iter().zip(t.bytes()).all(|(&a, b)| a == b as u16)
}

const CRITICAL: [&str; 3] = ["__proto__", "constructor", "prototype"];
const DANGEROUS: [&str; 7] = [
    "hasOwnProperty",
    "toString",
    "valueOf",
    "__defineGetter__",
    "__defineSetter__",
    "__lookupGetter__",
    "__lookupSetter__",
];

/// fast-xml-parser's `sanitizeName`: a prototype key throws, an Object method
/// name gets a `__` prefix.
fn sanitize(name: &[u16]) -> R<Option<Vec<u16>>> {
    if name.len() < 7 || name.len() > 16 {
        return Ok(None);
    }
    if CRITICAL.iter().any(|c| ascii_eq(name, c)) {
        return Err(Defer);
    }
    if DANGEROUS.iter().any(|d| ascii_eq(name, d)) {
        let mut out: Vec<u16> = vec![b'_' as u16, b'_' as u16];
        out.extend_from_slice(name);
        return Ok(Some(out));
    }
    Ok(None)
}

/// Element and attribute names, each kept once.
struct Names {
    /// open addressing over `list`
    slots: Vec<u32>,
    list: Vec<(u32, u32)>,
}

impl Names {
    fn new() -> Self {
        Names {
            slots: vec![u32::MAX; 256],
            list: Vec::new(),
        }
    }

    fn hash(name: &[u16]) -> u32 {
        let mut h: u32 = 0x811c9dc5;
        for &c in name {
            h = (h ^ c as u32).wrapping_mul(0x01000193);
        }
        h
    }

    /// the index of `name`; a new name is stored as `at` (a range of `text`)
    fn intern(&mut self, text: &mut Vec<u16>, name: NameRef) -> u32 {
        let slice: &[u16] = match &name {
            NameRef::Doc(a, b) => &text[*a..*b],
            NameRef::Owned(v) => v,
        };
        let mask = self.slots.len() - 1;
        let mut at = Self::hash(slice) as usize & mask;
        loop {
            let slot = self.slots[at];
            if slot == u32::MAX {
                break;
            }
            let (a, b) = self.list[slot as usize];
            if &text[a as usize..b as usize] == slice {
                return slot;
            }
            at = (at + 1) & mask;
        }
        let range = match name {
            NameRef::Doc(a, b) => (a as u32, b as u32),
            NameRef::Owned(v) => {
                let a = text.len() as u32;
                text.extend_from_slice(&v);
                (a, text.len() as u32)
            }
        };
        let index = self.list.len() as u32;
        self.list.push(range);
        self.slots[at] = index;
        if self.list.len() * 2 > self.slots.len() {
            self.grow(text);
        }
        index
    }

    fn grow(&mut self, text: &[u16]) {
        let size = self.slots.len() * 2;
        self.slots = vec![u32::MAX; size];
        for (index, &(a, b)) in self.list.iter().enumerate() {
            let mut at = Self::hash(&text[a as usize..b as usize]) as usize & (size - 1);
            while self.slots[at] != u32::MAX {
                at = (at + 1) & (size - 1);
            }
            self.slots[at] = index as u32;
        }
    }
}

enum NameRef {
    Doc(usize, usize),
    Owned(Vec<u16>),
}

// ---- the parser ------------------------------------------------------------------

struct Parser {
    /// the document, then the strings decoding made
    text: Vec<u16>,
    /// length of the document part of `text`
    len: usize,
    names: Names,
    ops: Vec<u32>,
    /// XML 1.0 removes C0 control references; 1.1 leaves them
    xml11: bool,
    attrs: Vec<(u32, u32, u32)>,
    /// scratch of `attributes`: name and value ranges, decoded values
    found: Vec<(usize, usize, usize, usize)>,
    values: Vec<Str>,
}

/// A string the tree holds: a range of `text`.
type Str = (u32, u32);

impl Parser {
    #[inline]
    fn at(&self, i: usize) -> u16 {
        if i < self.len {
            self.text[i]
        } else {
            // past the end: charCodeAt is NaN, equal to nothing the callers test
            0xffff
        }
    }

    fn name_slice<'a>(&'a self, name: &'a NameRef) -> &'a [u16] {
        match name {
            NameRef::Doc(a, b) => &self.text[*a..*b],
            NameRef::Owned(v) => v,
        }
    }

    /// `EntityDecoder.decode` over `text[a..b]` (only the XML entities are
    /// named; numeric references stay as written unless they name a code
    /// point XML forbids, which is removed).
    fn decode(&mut self, a: usize, b: usize) -> Str {
        let s = &self.text[a..b];
        if !s.contains(&(b'&' as u16)) {
            return (a as u32, b as u32);
        }
        let len = s.len();
        let mut out: Vec<u16> = Vec::new();
        let mut replaced = false;
        let mut last = 0;
        let mut i = 0;
        while i < len {
            if s[i] != b'&' as u16 {
                i += 1;
                continue;
            }
            let mut j = i + 1;
            while j < len && s[j] != b';' as u16 && (j - i) <= 32 {
                j += 1;
            }
            if j >= len || s[j] != b';' as u16 {
                i += 1;
                continue;
            }
            let token = &s[i + 1..j];
            if token.is_empty() {
                i += 1;
                continue;
            }
            let replacement: Option<&[u16]> = if token[0] == b'#' as u16 {
                if self.ncr_removed(token) {
                    Some(&[])
                } else {
                    None
                }
            } else if ascii_eq(token, "amp") {
                Some(&[b'&' as u16])
            } else if ascii_eq(token, "apos") {
                Some(&[b'\'' as u16])
            } else if ascii_eq(token, "gt") {
                Some(&[b'>' as u16])
            } else if ascii_eq(token, "lt") {
                Some(&[b'<' as u16])
            } else if ascii_eq(token, "quot") {
                Some(&[b'"' as u16])
            } else {
                None
            };
            let Some(replacement) = replacement else {
                i += 1;
                continue;
            };
            out.extend_from_slice(&s[last..i]);
            out.extend_from_slice(replacement);
            replaced = true;
            last = j + 1;
            i = last;
        }
        if !replaced {
            return (a as u32, b as u32);
        }
        out.extend_from_slice(&s[last..]);
        let start = self.text.len();
        self.text.extend_from_slice(&out);
        (start as u32, self.text.len() as u32)
    }

    /// `_resolveNCR` with numeric references not allowed: true when the
    /// reference is removed, false when it stays as written.
    fn ncr_removed(&self, token: &[u16]) -> bool {
        let second = token.get(1).copied().unwrap_or(0);
        let parsed = if second == b'x' as u16 || second == b'X' as u16 {
            parse_int(&token[2..], 16)
        } else {
            parse_int(&token[1..], 10)
        };
        let Some((negative, value)) = parsed else {
            return false;
        };
        if negative && value != 0 {
            return false;
        }
        if value > 0x10ffff {
            return false;
        }
        let cp = value as u32;
        cp == 0
            || (0xd800..=0xdfff).contains(&cp)
            || (!self.xml11 && (1..=0x1f).contains(&cp) && cp != 9 && cp != 10 && cp != 13)
    }

    /// `tagExpWithClosingIndex` + `readTagExp`: the tag's name and the rest
    /// of its expression (both ranges of the document) and where it closes.
    fn read_tag_exp(&self, i: usize, two: bool) -> Option<((usize, usize), (usize, usize), usize)> {
        let s = &self.text[..self.len];
        let close0 = if two { b'?' as u16 } else { b'>' as u16 };
        let start = i + 1;
        let mut index = start;
        while index < s.len() {
            let c = s[index];
            if c == b'"' as u16 || c == b'\'' as u16 {
                index = index_of(s, c, index + 1)?;
            } else if c == close0 && (!two || self.at(index + 1) == b'>' as u16) {
                let data = (start, index);
                let sep = s[start..index].iter().position(|&c| is_js_space(c));
                return Some(match sep {
                    Some(p) => {
                        let mut e = start + p + 1;
                        while e < index && is_js_space(s[e]) {
                            e += 1;
                        }
                        ((start, start + p), (e, index), index)
                    }
                    None => (data, data, index),
                });
            }
            index += 1;
        }
        None
    }

    /// `buildAttributesMap` over the document range `base..end`: the
    /// attributes that carry a value, in order, names sanitized.
    fn attributes(&mut self, base: usize, end: usize) -> R<()> {
        self.attrs.clear();
        let n = end - base;
        let mut found = core::mem::take(&mut self.found);
        found.clear();
        {
            let s = &self.text[base..end];
            let mut pos = 0;
            while pos < n {
                let c = s[pos];
                if is_js_space(c) || c == b'=' as u16 {
                    pos += 1;
                    continue;
                }
                // ([^\s=]+)\s*(=\s*(?:"([^"]*)"|'([^']*)'))?
                let name_start = pos;
                while pos < n && !is_js_space(s[pos]) && s[pos] != b'=' as u16 {
                    pos += 1;
                }
                let name_end = pos;
                let mut p = pos;
                while p < n && is_js_space(s[p]) {
                    p += 1;
                }
                let mut value = None;
                if p < n && s[p] == b'=' as u16 {
                    let mut q = p + 1;
                    while q < n && is_js_space(s[q]) {
                        q += 1;
                    }
                    if q < n && (s[q] == b'"' as u16 || s[q] == b'\'' as u16) {
                        if let Some(close) = index_of(s, s[q], q + 1) {
                            value = Some((q + 1, close));
                            pos = close + 1;
                        }
                    }
                }
                match value {
                    Some((va, vb)) => found.push((name_start, name_end, va, vb)),
                    None => {
                        // fast-xml-parser sanitizes the name of a match
                        // without a value too, and throws on the same names
                        sanitize(&s[name_start..name_end])?;
                        pos = p
                    }
                }
            }
        }
        if found.is_empty() {
            self.found = found;
            return Ok(());
        }
        // first pass: the values, decoded
        let mut values = core::mem::take(&mut self.values);
        values.clear();
        for &(_, _, va, vb) in &found {
            values.push(self.decode(base + va, base + vb));
        }
        // second pass: the names
        for (k, &(na, nb, _, _)) in found.iter().enumerate() {
            let interned = match sanitize(&self.text[base + na..base + nb])? {
                Some(renamed) => self.names.intern(&mut self.text, NameRef::Owned(renamed)),
                None => self
                    .names
                    .intern(&mut self.text, NameRef::Doc(base + na, base + nb)),
            };
            self.attrs.push((interned, values[k].0, values[k].1));
        }
        self.found = found;
        self.values = values;
        Ok(())
    }

    fn emit_text(&mut self, op: u32, s: Str) {
        self.ops.push(op);
        self.ops.push(s.0);
        self.ops.push(s.1);
    }

    /// `saveTextToParentTag`: pending text becomes a text node unless it
    /// decodes to nothing.
    fn save_text(&mut self, text: &mut Option<usize>, end: usize) {
        if let Some(start) = text.take() {
            if end > start {
                let s = self.decode(start, end);
                if s.1 > s.0 {
                    self.emit_text(OP_TEXT, s);
                }
            }
        }
    }

    fn emit_element(&mut self, op: u32, name: u32) {
        self.ops.push(op | (name << 3));
        self.ops.push(self.attrs.len() as u32);
        for k in 0..self.attrs.len() {
            let (n, a, b) = self.attrs[k];
            self.ops.push(n);
            self.ops.push(a);
            self.ops.push(b);
        }
    }

    fn run(&mut self) -> R<()> {
        let len = self.len;
        let mut depth: usize = 0;
        // textData: the run of characters since the last markup, from here
        let mut text: Option<usize> = None;
        let lt = b'<' as u16;
        let mut i = 0;
        while i < len {
            if self.text[i] != lt {
                if text.is_none() {
                    text = Some(i);
                }
                i += 1;
                continue;
            }
            let c1 = self.at(i + 1);
            if c1 == b'/' as u16 {
                // closing tag
                let close = index_of(&self.text[..len], b'>' as u16, i).ok_or(Defer)?;
                let (a, b) = trim_range(&self.text, (i + 2).min(close), close);
                sanitize(&self.text[a..b])?;
                self.save_text(&mut text, i);
                if depth > 0 {
                    depth -= 1;
                    self.ops.push(OP_CLOSE);
                }
                text = None;
                i = close;
            } else if c1 == b'?' as u16 {
                let (_, exp, close) = self.read_tag_exp(i, true).ok_or(Defer)?;
                self.save_text(&mut text, i);
                self.attributes(exp.0, exp.1)?;
                if !self.attrs.is_empty() {
                    // attsMap.version: the last one wins; none reads as 1.0
                    let version = self
                        .attrs
                        .iter()
                        .rev()
                        .find(|&&(n, _, _)| {
                            let (a, b) = self.names.list[n as usize];
                            ascii_eq(&self.text[a as usize..b as usize], "version")
                        })
                        .map(|&(_, a, b)| (a, b));
                    self.xml11 = match version {
                        Some((a, b)) => is_version_1_1(&self.text[a as usize..b as usize]),
                        None => false,
                    };
                }
                i = close + 1;
            } else if c1 == b'!' as u16
                && self.at(i + 2) == b'-' as u16
                && self.at(i + 3) == b'-' as u16
            {
                let end =
                    index_of_seq(&self.text[..len], &[0x2d, 0x2d, 0x3e], i + 4).ok_or(Defer)?;
                self.save_text(&mut text, i);
                self.emit_text(OP_COMMENT, ((i + 4) as u32, end as u32));
                i = end + 2;
            } else if c1 == b'!' as u16 && self.at(i + 2) == b'D' as u16 {
                // a DOCTYPE brings entity rules of its own
                return Err(Defer);
            } else if c1 == b'!' as u16 && self.at(i + 2) == b'[' as u16 {
                let close = index_of_seq(&self.text[..len], &[0x5d, 0x5d, 0x3e], i).ok_or(Defer)?;
                // xmlData.substring(i + 9, close): clamped, and swapped when reversed
                let a = (i + 9).min(len);
                let (a, b) = if a > close { (close, a) } else { (a, close) };
                self.save_text(&mut text, i);
                self.emit_text(OP_CDATA, (a as u32, b as u32));
                i = close + 2;
            } else {
                // opening tag
                let (raw, exp, close) = self.read_tag_exp(i, false).ok_or(Defer)?;
                // tagName, sanitized: the document's spelling unless renamed
                let mut tag_name = match sanitize(&self.text[raw.0..raw.1])? {
                    Some(v) => NameRef::Owned(v),
                    None => NameRef::Doc(raw.0, raw.1),
                };
                {
                    let t = self.name_slice(&tag_name);
                    if ascii_eq(t, "#comment") || ascii_eq(t, "#cdata") || ascii_eq(t, "#text") {
                        return Err(Defer);
                    }
                }
                if depth > 0 {
                    self.save_text(&mut text, i);
                }
                text = None;
                let self_closing = exp.1 > exp.0 && self.text[exp.1 - 1] == b'/' as u16;
                // tagExp: the range exp.0..exp_end, or (exp_is_name) the name itself
                let mut exp_end = exp.1;
                let mut exp_is_name = false;
                let mut attr_present = true;
                if self_closing {
                    let ends_with_slash = self.name_slice(&tag_name).last() == Some(&(b'/' as u16));
                    if ends_with_slash {
                        // a renamed name never ends with '/': this is the document's
                        if let NameRef::Doc(a, b) = tag_name {
                            tag_name = NameRef::Doc(a, b - 1);
                        }
                        exp_is_name = true;
                        attr_present = false;
                    } else {
                        exp_end -= 1;
                        attr_present = *self.name_slice(&tag_name) != self.text[exp.0..exp_end];
                    }
                }
                let differs =
                    !exp_is_name && *self.name_slice(&tag_name) != self.text[exp.0..exp_end];
                if differs && attr_present {
                    self.attributes(exp.0, exp_end)?;
                } else {
                    self.attrs.clear();
                }
                if self_closing {
                    if let Some(v) = sanitize(self.name_slice(&tag_name))? {
                        tag_name = NameRef::Owned(v);
                    }
                    let name = self.names.intern(&mut self.text, tag_name);
                    self.emit_element(OP_EMPTY, name);
                } else {
                    if depth > MAX_NESTED {
                        return Err(Defer);
                    }
                    depth += 1;
                    let name = self.names.intern(&mut self.text, tag_name);
                    self.emit_element(OP_OPEN, name);
                }
                i = close;
            }
            // the markup's last character; the loop moves past it
            i += 1;
        }
        Ok(())
    }
}

/// The WHATWG UTF-8 decoder (`new TextDecoder()`), into UTF-16, with CR LF
/// and lone CR read as LF (`xmlData.replace(/\r\n?/g, "\n")`). `strip_bom`
/// drops a leading byte order mark, as `decode()` does.
pub fn decode_utf8(bytes: &[u8], strip_bom: bool) -> Vec<u16> {
    let mut out: Vec<u16> = Vec::with_capacity(bytes.len() + 16);
    let mut i = if strip_bom && bytes.starts_with(&[0xef, 0xbb, 0xbf]) {
        3
    } else {
        0
    };
    let n = bytes.len();
    // the last character was a CR (written as LF): an LF right after it goes
    let mut cr = false;
    while i < n {
        let b = bytes[i];
        if b < 0x80 {
            if b == b'\r' {
                out.push(0x0a);
                cr = true;
                i += 1;
                continue;
            }
            if b == b'\n' && cr {
                cr = false;
                i += 1;
                continue;
            }
            cr = false;
            let start = i;
            i += 1;
            while i < n && bytes[i] < 0x80 && bytes[i] != b'\r' {
                i += 1;
            }
            out.extend(bytes[start..i].iter().map(|&c| c as u16));
            continue;
        }
        cr = false;
        let (needed, mut cp, lower, upper) = match b {
            0xc2..=0xdf => (1, (b & 0x1f) as u32, 0x80u8, 0xbfu8),
            0xe0 => (2, (b & 0x0f) as u32, 0xa0, 0xbf),
            0xe1..=0xec | 0xee..=0xef => (2, (b & 0x0f) as u32, 0x80, 0xbf),
            0xed => (2, (b & 0x0f) as u32, 0x80, 0x9f),
            0xf0 => (3, (b & 0x07) as u32, 0x90, 0xbf),
            0xf1..=0xf3 => (3, (b & 0x07) as u32, 0x80, 0xbf),
            0xf4 => (3, (b & 0x07) as u32, 0x80, 0x8f),
            _ => {
                out.push(0xfffd);
                i += 1;
                continue;
            }
        };
        i += 1;
        let mut ok = true;
        for k in 0..needed {
            let lo = if k == 0 { lower } else { 0x80 };
            let hi = if k == 0 { upper } else { 0xbf };
            if i < n && bytes[i] >= lo && bytes[i] <= hi {
                cp = (cp << 6) | (bytes[i] & 0x3f) as u32;
                i += 1;
            } else {
                ok = false;
                break;
            }
        }
        if !ok {
            // the maximal subpart is replaced; the offending byte is read again
            out.push(0xfffd);
            continue;
        }
        if cp >= 0x10000 {
            let v = cp - 0x10000;
            out.push(0xd800 | (v >> 10) as u16);
            out.push(0xdc00 | (v & 0x3ff) as u16);
        } else {
            out.push(cp as u16);
        }
    }
    out
}

/// Parses a document already read into UTF-16 (line ends normalized).
pub fn parse(doc: Vec<u16>) -> Result<Tree, Defer> {
    let len = doc.len();
    let mut p = Parser {
        text: doc,
        len,
        names: Names::new(),
        ops: Vec::new(),
        xml11: false,
        attrs: Vec::new(),
        found: Vec::new(),
        values: Vec::new(),
    };
    p.run()?;
    let mut names = Vec::with_capacity(p.names.list.len() * 2);
    for &(a, b) in &p.names.list {
        names.push(a);
        names.push(b);
    }
    Ok(Tree {
        text: p.text,
        names,
        ops: p.ops,
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    fn u(s: &str) -> Vec<u16> {
        s.encode_utf16().collect()
    }

    #[test]
    fn utf8_matches_whatwg() {
        assert_eq!(decode_utf8(b"\xef\xbb\xbfa\r\nb\rc", true), u("a\nb\nc"));
        assert_eq!(decode_utf8(b"\xe0\x80x", false), u("\u{fffd}\u{fffd}x"));
        assert_eq!(decode_utf8(b"\xf0\x9f\x98", false), u("\u{fffd}"));
        assert_eq!(
            decode_utf8(b"\xed\xa0\x80", false),
            u("\u{fffd}\u{fffd}\u{fffd}")
        );
    }

    #[test]
    fn version() {
        assert!(is_version_1_1(&u(" 1.10 ")));
        assert!(is_version_1_1(&u("11e-1")));
        assert!(!is_version_1_1(&u("1.1x")));
        assert!(!is_version_1_1(&u("")));
    }

    #[test]
    fn parses_and_defers() {
        assert!(parse(u("<a b='1'>x&amp;y</a>")).is_ok());
        assert_eq!(parse(u("<!DOCTYPE x><a/>")).err(), Some(Defer));
        assert_eq!(parse(u("<a")).err(), Some(Defer));
        assert_eq!(parse(u("<constructor/>")).err(), Some(Defer));
        // a name without a value is sanitized too
        assert_eq!(parse(u("<a constructor/>")).err(), Some(Defer));
        assert_eq!(parse(u("<a constructor=<b/>")).err(), Some(Defer));
        assert!(parse(u("<a toString/>")).is_ok());
    }
}

#[cfg(test)]
mod bench {
    extern crate std;
    #[test]
    fn time_env_file() {
        let Ok(path) = std::env::var("MARKUP_BENCH") else {
            return;
        };
        let bytes = std::fs::read(path).unwrap();
        for _ in 0..5 {
            let t = std::time::Instant::now();
            let doc = super::decode_utf8(&bytes, true);
            let t1 = t.elapsed();
            let tree = super::parse(doc).unwrap();
            let t2 = t.elapsed();
            let answer = crate::markup::tree_answer_for_bench(&tree);
            std::println!(
                "decode {:?} parse {:?} answer {:?} ops {} bytes {}",
                t1,
                t2 - t1,
                t.elapsed() - t2,
                tree.ops.len(),
                answer
            );
        }
    }
}
