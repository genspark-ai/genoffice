//! The byte and text work of `@genoffice/hwp2docx` and `@genoffice/odf2ooxml`
//! (feature `markup`): reading their zip packages the way JSZip reads them
//! (`jszip`), the XML of the parts the way fast-xml-parser reads it (`xml`),
//! and BMP pictures re-encoded as PNG (`bmp`).

pub mod jszip;
pub mod xml;

use crate::abi::{input, put_u32, set_result, Slot};
use crate::prelude::*;

/// The last tree, kept where the host reads it in place.
static TREE: Slot<Option<xml::Tree>> = Slot::new(None);

/// The tree answer: the counts and where the names (ranges), operations
/// and UTF-16 text sit in memory; the host reads them before its next call.
fn tree_answer(tree: &xml::Tree) -> Vec<u8> {
    let mut out = Vec::with_capacity(24);
    put_u32(&mut out, (tree.names.len() / 2) as u32);
    put_u32(&mut out, tree.text.len() as u32);
    put_u32(&mut out, tree.ops.len() as u32);
    put_u32(&mut out, tree.names.as_ptr() as usize as u32);
    put_u32(&mut out, tree.ops.as_ptr() as usize as u32);
    put_u32(&mut out, tree.text.as_ptr() as usize as u32);
    out
}

/// Reads UTF-8 bytes (`strip_bom`: as `new TextDecoder().decode` does) as
/// XML. 0: the tree; 2: the host asks fast-xml-parser instead.
///
/// # Safety
/// `ptr` / `len` come from `alloc`.
#[no_mangle]
pub unsafe extern "C" fn xml_parse(ptr: *const u8, len: usize, strip_bom: u32) -> u32 {
    let doc = xml::decode_utf8(input(ptr, len), strip_bom != 0);
    match xml::parse(doc) {
        Ok(tree) => {
            let answer = tree_answer(&tree);
            *TREE.get() = Some(tree);
            set_result(answer);
            0
        }
        Err(xml::Defer) => {
            set_result(Vec::new());
            2
        }
    }
}

/// The entries of a zip package as JSZip loads them. 0: the listing
/// (count, then per entry name range, version made by, external
/// attributes, declared size, method, data range); 1: JSZip refuses it.
///
/// # Safety
/// `ptr` / `len` come from `alloc`.
#[no_mangle]
pub unsafe extern "C" fn jszip_entries(ptr: *const u8, len: usize) -> u32 {
    match jszip::entries(input(ptr, len)) {
        Ok(list) => {
            let mut out = Vec::with_capacity(4 + list.len() * 32);
            put_u32(&mut out, list.len() as u32);
            for e in &list {
                put_u32(&mut out, e.name.0 as u32);
                put_u32(&mut out, e.name.1 as u32);
                put_u32(&mut out, e.version_made_by as u32);
                put_u32(&mut out, e.external_attributes as i32 as u32);
                put_u32(&mut out, e.uncompressed_size as i32 as u32);
                put_u32(&mut out, e.method);
                put_u32(&mut out, e.data.0 as u32);
                put_u32(&mut out, e.data.1 as u32);
            }
            set_result(out);
            0
        }
        Err(jszip::Unreadable) => {
            set_result(Vec::new());
            1
        }
    }
}

/// A deflated entry's bytes as JSZip delivers them. 0: the bytes; 1: more
/// than `cap` of them.
///
/// # Safety
/// `ptr` / `len` come from `alloc`.
#[no_mangle]
pub unsafe extern "C" fn jszip_inflate(ptr: *const u8, len: usize, cap: f64) -> u32 {
    let cap = if cap >= 0.0 { cap as u64 } else { 0 };
    match jszip::inflate(input(ptr, len), cap) {
        jszip::Inflated::Data(bytes) => {
            set_result(bytes);
            0
        }
        jszip::Inflated::Over => {
            set_result(Vec::new());
            1
        }
    }
}

#[cfg(test)]
pub fn tree_answer_for_bench(tree: &xml::Tree) -> usize {
    tree_answer(tree).len() + tree.text.len() * 2 + tree.ops.len() * 4
}
