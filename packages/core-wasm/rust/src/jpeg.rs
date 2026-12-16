//! A baseline JPEG encoder for `@genoffice/pdf2docx`'s rasters (feature
//! `jpeg`). A PDF page's painted background or a re-rendered photo was
//! written as a lossless PNG: a photographic page is a few megabytes that
//! way, a few hundred kilobytes as JPEG. The caller encodes both and keeps
//! the JPEG only when it is much smaller, so flat artwork stays PNG.
//!
//! Plain sequential baseline (ITU T.81, the tables of its Annex K): YCbCr with
//! 4:2:0 chroma, or one grey component when every pixel is grey; the AAN
//! factored DCT; the standard Huffman tables. Every decoder reads it.

use crate::abi::{input, set_result};
use crate::prelude::*;

/// T.81 Annex K.1 quantization tables, natural (row-major) order
const LUMA_Q: [u8; 64] = [
    16, 11, 10, 16, 24, 40, 51, 61, 12, 12, 14, 19, 26, 58, 60, 55, 14, 13, 16, 24, 40, 57, 69, 56,
    14, 17, 22, 29, 51, 87, 80, 62, 18, 22, 37, 56, 68, 109, 103, 77, 24, 35, 55, 64, 81, 104, 113,
    92, 49, 64, 78, 87, 103, 121, 120, 101, 72, 92, 95, 98, 112, 100, 103, 99,
];
const CHROMA_Q: [u8; 64] = [
    17, 18, 24, 47, 99, 99, 99, 99, 18, 21, 26, 66, 99, 99, 99, 99, 24, 26, 56, 99, 99, 99, 99, 99,
    47, 66, 99, 99, 99, 99, 99, 99, 99, 99, 99, 99, 99, 99, 99, 99, 99, 99, 99, 99, 99, 99, 99, 99,
    99, 99, 99, 99, 99, 99, 99, 99, 99, 99, 99, 99, 99, 99, 99, 99,
];

/// zigzag position -> natural index
const ZIGZAG: [usize; 64] = [
    0, 1, 8, 16, 9, 2, 3, 10, 17, 24, 32, 25, 18, 11, 4, 5, 12, 19, 26, 33, 40, 48, 41, 34, 27, 20,
    13, 6, 7, 14, 21, 28, 35, 42, 49, 56, 57, 50, 43, 36, 29, 22, 15, 23, 30, 37, 44, 51, 58, 59,
    52, 45, 38, 31, 39, 46, 53, 60, 61, 54, 47, 55, 62, 63,
];

/// T.81 Annex K.3 Huffman tables: code counts per length 1..16, then symbols
const DC_LUMA_BITS: [u8; 16] = [0, 1, 5, 1, 1, 1, 1, 1, 1, 0, 0, 0, 0, 0, 0, 0];
const DC_CHROMA_BITS: [u8; 16] = [0, 3, 1, 1, 1, 1, 1, 1, 1, 1, 1, 0, 0, 0, 0, 0];
const DC_VALS: [u8; 12] = [0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11];
const AC_LUMA_BITS: [u8; 16] = [0, 2, 1, 3, 3, 2, 4, 3, 5, 5, 4, 4, 0, 0, 1, 0x7d];
const AC_LUMA_VALS: [u8; 162] = [
    0x01, 0x02, 0x03, 0x00, 0x04, 0x11, 0x05, 0x12, 0x21, 0x31, 0x41, 0x06, 0x13, 0x51, 0x61, 0x07,
    0x22, 0x71, 0x14, 0x32, 0x81, 0x91, 0xa1, 0x08, 0x23, 0x42, 0xb1, 0xc1, 0x15, 0x52, 0xd1, 0xf0,
    0x24, 0x33, 0x62, 0x72, 0x82, 0x09, 0x0a, 0x16, 0x17, 0x18, 0x19, 0x1a, 0x25, 0x26, 0x27, 0x28,
    0x29, 0x2a, 0x34, 0x35, 0x36, 0x37, 0x38, 0x39, 0x3a, 0x43, 0x44, 0x45, 0x46, 0x47, 0x48, 0x49,
    0x4a, 0x53, 0x54, 0x55, 0x56, 0x57, 0x58, 0x59, 0x5a, 0x63, 0x64, 0x65, 0x66, 0x67, 0x68, 0x69,
    0x6a, 0x73, 0x74, 0x75, 0x76, 0x77, 0x78, 0x79, 0x7a, 0x83, 0x84, 0x85, 0x86, 0x87, 0x88, 0x89,
    0x8a, 0x92, 0x93, 0x94, 0x95, 0x96, 0x97, 0x98, 0x99, 0x9a, 0xa2, 0xa3, 0xa4, 0xa5, 0xa6, 0xa7,
    0xa8, 0xa9, 0xaa, 0xb2, 0xb3, 0xb4, 0xb5, 0xb6, 0xb7, 0xb8, 0xb9, 0xba, 0xc2, 0xc3, 0xc4, 0xc5,
    0xc6, 0xc7, 0xc8, 0xc9, 0xca, 0xd2, 0xd3, 0xd4, 0xd5, 0xd6, 0xd7, 0xd8, 0xd9, 0xda, 0xe1, 0xe2,
    0xe3, 0xe4, 0xe5, 0xe6, 0xe7, 0xe8, 0xe9, 0xea, 0xf1, 0xf2, 0xf3, 0xf4, 0xf5, 0xf6, 0xf7, 0xf8,
    0xf9, 0xfa,
];
const AC_CHROMA_BITS: [u8; 16] = [0, 2, 1, 2, 4, 4, 3, 4, 7, 5, 4, 4, 0, 1, 2, 0x77];
const AC_CHROMA_VALS: [u8; 162] = [
    0x00, 0x01, 0x02, 0x03, 0x11, 0x04, 0x05, 0x21, 0x31, 0x06, 0x12, 0x41, 0x51, 0x07, 0x61, 0x71,
    0x13, 0x22, 0x32, 0x81, 0x08, 0x14, 0x42, 0x91, 0xa1, 0xb1, 0xc1, 0x09, 0x23, 0x33, 0x52, 0xf0,
    0x15, 0x62, 0x72, 0xd1, 0x0a, 0x16, 0x24, 0x34, 0xe1, 0x25, 0xf1, 0x17, 0x18, 0x19, 0x1a, 0x26,
    0x27, 0x28, 0x29, 0x2a, 0x35, 0x36, 0x37, 0x38, 0x39, 0x3a, 0x43, 0x44, 0x45, 0x46, 0x47, 0x48,
    0x49, 0x4a, 0x53, 0x54, 0x55, 0x56, 0x57, 0x58, 0x59, 0x5a, 0x63, 0x64, 0x65, 0x66, 0x67, 0x68,
    0x69, 0x6a, 0x73, 0x74, 0x75, 0x76, 0x77, 0x78, 0x79, 0x7a, 0x82, 0x83, 0x84, 0x85, 0x86, 0x87,
    0x88, 0x89, 0x8a, 0x92, 0x93, 0x94, 0x95, 0x96, 0x97, 0x98, 0x99, 0x9a, 0xa2, 0xa3, 0xa4, 0xa5,
    0xa6, 0xa7, 0xa8, 0xa9, 0xaa, 0xb2, 0xb3, 0xb4, 0xb5, 0xb6, 0xb7, 0xb8, 0xb9, 0xba, 0xc2, 0xc3,
    0xc4, 0xc5, 0xc6, 0xc7, 0xc8, 0xc9, 0xca, 0xd2, 0xd3, 0xd4, 0xd5, 0xd6, 0xd7, 0xd8, 0xd9, 0xda,
    0xe2, 0xe3, 0xe4, 0xe5, 0xe6, 0xe7, 0xe8, 0xe9, 0xea, 0xf2, 0xf3, 0xf4, 0xf5, 0xf6, 0xf7, 0xf8,
    0xf9, 0xfa,
];

/// AAN DCT output scale per frequency, folded into the quantizer divisors
const AAN: [f32; 8] = [
    1.0,
    1.387_039_8,
    1.306_563,
    1.175_875_6,
    1.0,
    0.785_694_96,
    0.541_196_1,
    0.275_899_38,
];

/// code and length for each symbol of a table
struct Huffman {
    code: [u16; 256],
    len: [u8; 256],
}

impl Huffman {
    fn new(bits: &[u8; 16], vals: &[u8]) -> Self {
        let mut h = Huffman {
            code: [0; 256],
            len: [0; 256],
        };
        let mut code: u16 = 0;
        let mut k = 0;
        for (i, &n) in bits.iter().enumerate() {
            for _ in 0..n {
                let s = vals[k] as usize;
                h.code[s] = code;
                h.len[s] = (i + 1) as u8;
                code += 1;
                k += 1;
            }
            code <<= 1;
        }
        h
    }
}

struct BitWriter {
    out: Vec<u8>,
    acc: u32,
    n: u32,
}

impl BitWriter {
    fn put(&mut self, code: u32, len: u32) {
        if len == 0 {
            return;
        }
        self.acc = (self.acc << len) | (code & ((1 << len) - 1));
        self.n += len;
        while self.n >= 8 {
            let b = (self.acc >> (self.n - 8)) as u8;
            self.out.push(b);
            if b == 0xff {
                self.out.push(0); // byte stuffing
            }
            self.n -= 8;
        }
        self.acc &= (1 << self.n) - 1;
    }
    fn flush(&mut self) {
        if self.n > 0 {
            let pad = 8 - self.n;
            self.put((1 << pad) - 1, pad); // pad with 1 bits
        }
    }
}

/// magnitude category and the low bits written for a coefficient
fn category(v: i32) -> (u32, u32) {
    let a = v.unsigned_abs();
    let cat = 32 - a.leading_zeros();
    let bits = if v < 0 { (v - 1) as u32 } else { v as u32 };
    (cat, bits & ((1u32 << cat).wrapping_sub(1)))
}

/// in-place AAN forward DCT of an 8x8 block (rows, then columns)
fn fdct(d: &mut [f32; 64]) {
    for pass in 0..2 {
        for i in 0..8 {
            let (base, step) = if pass == 0 { (i * 8, 1) } else { (i, 8) };
            let p = |k: usize| base + k * step;
            let tmp0 = d[p(0)] + d[p(7)];
            let tmp7 = d[p(0)] - d[p(7)];
            let tmp1 = d[p(1)] + d[p(6)];
            let tmp6 = d[p(1)] - d[p(6)];
            let tmp2 = d[p(2)] + d[p(5)];
            let tmp5 = d[p(2)] - d[p(5)];
            let tmp3 = d[p(3)] + d[p(4)];
            let tmp4 = d[p(3)] - d[p(4)];

            let tmp10 = tmp0 + tmp3;
            let tmp13 = tmp0 - tmp3;
            let tmp11 = tmp1 + tmp2;
            let tmp12 = tmp1 - tmp2;
            d[p(0)] = tmp10 + tmp11;
            d[p(4)] = tmp10 - tmp11;
            let z1 = (tmp12 + tmp13) * 0.707_106_77;
            d[p(2)] = tmp13 + z1;
            d[p(6)] = tmp13 - z1;

            let tmp10 = tmp4 + tmp5;
            let tmp11 = tmp5 + tmp6;
            let tmp12 = tmp6 + tmp7;
            let z5 = (tmp10 - tmp12) * 0.382_683_43;
            let z2 = 0.541_196_1 * tmp10 + z5;
            let z4 = 1.306_563 * tmp12 + z5;
            let z3 = tmp11 * 0.707_106_77;
            let z11 = tmp7 + z3;
            let z13 = tmp7 - z3;
            d[p(5)] = z13 + z2;
            d[p(3)] = z13 - z2;
            d[p(1)] = z11 + z4;
            d[p(7)] = z11 - z4;
        }
    }
}

fn round(v: f32) -> i32 {
    if v >= 0.0 {
        (v + 0.5) as i32
    } else {
        (v - 0.5) as i32
    }
}

/// IJG-style quality scaling of a base table; returns (table in zigzag order
/// for DQT, reciprocal divisors in natural order for the AAN output)
fn scaled_table(base: &[u8; 64], quality: u32) -> ([u8; 64], [f32; 64]) {
    let q = quality.clamp(1, 100);
    let scale = if q < 50 { 5000 / q } else { 200 - q * 2 };
    let mut zz = [0u8; 64];
    let mut recip = [0f32; 64];
    for (k, &nat) in ZIGZAG.iter().enumerate() {
        let v = ((base[nat] as u32 * scale + 50) / 100).clamp(1, 255);
        zz[k] = v as u8;
        let (r, c) = (nat / 8, nat % 8);
        recip[nat] = 1.0 / (v as f32 * AAN[r] * AAN[c] * 8.0);
    }
    (zz, recip)
}

struct Component<'a> {
    recip: &'a [f32; 64],
    dc: &'a Huffman,
    ac: &'a Huffman,
    pred: i32,
}

fn encode_block(w: &mut BitWriter, block: &mut [f32; 64], comp: &mut Component) {
    fdct(block);
    let mut q = [0i32; 64];
    for (k, &nat) in ZIGZAG.iter().enumerate() {
        q[k] = round(block[nat] * comp.recip[nat]);
    }
    let diff = q[0] - comp.pred;
    comp.pred = q[0];
    let (cat, bits) = category(diff);
    w.put(
        comp.dc.code[cat as usize] as u32,
        comp.dc.len[cat as usize] as u32,
    );
    w.put(bits, cat);
    let mut run = 0u32;
    for &v in &q[1..] {
        if v == 0 {
            run += 1;
            continue;
        }
        while run >= 16 {
            w.put(comp.ac.code[0xf0] as u32, comp.ac.len[0xf0] as u32); // ZRL
            run -= 16;
        }
        let (cat, bits) = category(v);
        let sym = ((run << 4) | cat) as usize;
        w.put(comp.ac.code[sym] as u32, comp.ac.len[sym] as u32);
        w.put(bits, cat);
        run = 0;
    }
    if run > 0 {
        w.put(comp.ac.code[0] as u32, comp.ac.len[0] as u32); // EOB
    }
}

fn marker(out: &mut Vec<u8>, m: u8, body: &[u8]) {
    out.extend_from_slice(&[0xff, m]);
    out.extend_from_slice(&((body.len() + 2) as u16).to_be_bytes());
    out.extend_from_slice(body);
}

fn dht(out: &mut Vec<u8>, class_id: u8, bits: &[u8; 16], vals: &[u8]) {
    let mut body = vec![class_id];
    body.extend_from_slice(bits);
    body.extend_from_slice(vals);
    marker(out, 0xc4, &body);
}

/// Encodes tightly packed RGBA8 pixels (alpha ignored: the caller sends
/// opaque pixels) as a baseline JFIF file. None for an empty or short buffer.
pub fn encode(rgba: &[u8], width: usize, height: usize, quality: u32) -> Option<Vec<u8>> {
    if width == 0 || height == 0 || width > 0xffff || height > 0xffff {
        return None;
    }
    if rgba.len() < width * height * 4 {
        return None;
    }
    let grey = rgba
        .chunks_exact(4)
        .take(width * height)
        .all(|p| p[0] == p[1] && p[1] == p[2]);
    let (lq_zz, lq) = scaled_table(&LUMA_Q, quality);
    let (cq_zz, cq) = scaled_table(&CHROMA_Q, quality);
    let dc_l = Huffman::new(&DC_LUMA_BITS, &DC_VALS);
    let ac_l = Huffman::new(&AC_LUMA_BITS, &AC_LUMA_VALS);
    let dc_c = Huffman::new(&DC_CHROMA_BITS, &DC_VALS);
    let ac_c = Huffman::new(&AC_CHROMA_BITS, &AC_CHROMA_VALS);

    let mut out = Vec::with_capacity(width * height / 4 + 1024);
    out.extend_from_slice(&[0xff, 0xd8]);
    marker(
        &mut out,
        0xe0,
        &[b'J', b'F', b'I', b'F', 0, 1, 1, 0, 0, 1, 0, 1, 0, 0],
    );
    let mut dqt = vec![0u8];
    dqt.extend_from_slice(&lq_zz);
    if !grey {
        dqt.push(1);
        dqt.extend_from_slice(&cq_zz);
    }
    marker(&mut out, 0xdb, &dqt);
    let (w16, h16) = ((width as u16).to_be_bytes(), (height as u16).to_be_bytes());
    let mut sof = vec![8, h16[0], h16[1], w16[0], w16[1]];
    if grey {
        sof.extend_from_slice(&[1, 1, 0x11, 0]);
    } else {
        sof.extend_from_slice(&[3, 1, 0x22, 0, 2, 0x11, 1, 3, 0x11, 1]);
    }
    marker(&mut out, 0xc0, &sof);
    dht(&mut out, 0x00, &DC_LUMA_BITS, &DC_VALS);
    dht(&mut out, 0x10, &AC_LUMA_BITS, &AC_LUMA_VALS);
    if !grey {
        dht(&mut out, 0x01, &DC_CHROMA_BITS, &DC_VALS);
        dht(&mut out, 0x11, &AC_CHROMA_BITS, &AC_CHROMA_VALS);
        marker(&mut out, 0xda, &[3, 1, 0x00, 2, 0x11, 3, 0x11, 0, 63, 0]);
    } else {
        marker(&mut out, 0xda, &[1, 1, 0x00, 0, 63, 0]);
    }

    // pixel at (x, y), edges replicated past the image
    let px = |x: usize, y: usize| -> (f32, f32, f32) {
        let i = (y.min(height - 1) * width + x.min(width - 1)) * 4;
        (rgba[i] as f32, rgba[i + 1] as f32, rgba[i + 2] as f32)
    };
    let luma = |(r, g, b): (f32, f32, f32)| 0.299 * r + 0.587 * g + 0.114 * b - 128.0;

    let mut w = BitWriter { out, acc: 0, n: 0 };
    let mut y_c = Component {
        recip: &lq,
        dc: &dc_l,
        ac: &ac_l,
        pred: 0,
    };
    let mut block = [0f32; 64];
    if grey {
        for by in (0..height).step_by(8) {
            for bx in (0..width).step_by(8) {
                for j in 0..8 {
                    for i in 0..8 {
                        block[j * 8 + i] = px(bx + i, by + j).0 - 128.0;
                    }
                }
                encode_block(&mut w, &mut block, &mut y_c);
            }
        }
    } else {
        let mut cb_c = Component {
            recip: &cq,
            dc: &dc_c,
            ac: &ac_c,
            pred: 0,
        };
        let mut cr_c = Component {
            recip: &cq,
            dc: &dc_c,
            ac: &ac_c,
            pred: 0,
        };
        let mut cb = [0f32; 64];
        let mut cr = [0f32; 64];
        for my in (0..height).step_by(16) {
            for mx in (0..width).step_by(16) {
                for (oy, ox) in [(0, 0), (0, 8), (8, 0), (8, 8)] {
                    for j in 0..8 {
                        for i in 0..8 {
                            block[j * 8 + i] = luma(px(mx + ox + i, my + oy + j));
                        }
                    }
                    encode_block(&mut w, &mut block, &mut y_c);
                }
                // 2x2 averaged chroma
                for j in 0..8 {
                    for i in 0..8 {
                        let (mut sb, mut sr) = (0.0, 0.0);
                        for (dy, dx) in [(0, 0), (0, 1), (1, 0), (1, 1)] {
                            let (r, g, b) = px(mx + i * 2 + dx, my + j * 2 + dy);
                            sb += -0.168_736 * r - 0.331_264 * g + 0.5 * b;
                            sr += 0.5 * r - 0.418_688 * g - 0.081_312 * b;
                        }
                        cb[j * 8 + i] = sb * 0.25;
                        cr[j * 8 + i] = sr * 0.25;
                    }
                }
                encode_block(&mut w, &mut cb, &mut cb_c);
                encode_block(&mut w, &mut cr, &mut cr_c);
            }
        }
    }
    w.flush();
    let mut out = w.out;
    out.extend_from_slice(&[0xff, 0xd9]);
    Some(out)
}

/// RGBA at `ptr`/`len`, `width` x `height`; the JPEG file is the answer.
/// Returns 0, or 2 when the input does not describe an image.
///
/// # Safety
/// `ptr`/`len` come from `alloc`.
#[no_mangle]
pub unsafe extern "C" fn jpeg_encode(
    ptr: *mut u8,
    len: usize,
    width: u32,
    height: u32,
    quality: u32,
) -> u32 {
    match encode(input(ptr, len), width as usize, height as usize, quality) {
        Some(bytes) => {
            set_result(bytes);
            0
        }
        None => 2,
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn tables_are_complete() {
        assert_eq!(AC_LUMA_BITS.iter().map(|&b| b as usize).sum::<usize>(), 162);
        assert_eq!(
            AC_CHROMA_BITS.iter().map(|&b| b as usize).sum::<usize>(),
            162
        );
        assert_eq!(DC_LUMA_BITS.iter().map(|&b| b as usize).sum::<usize>(), 12);
        assert_eq!(
            DC_CHROMA_BITS.iter().map(|&b| b as usize).sum::<usize>(),
            12
        );
    }

    #[test]
    fn categories() {
        assert_eq!(category(0), (0, 0));
        assert_eq!(category(1), (1, 1));
        assert_eq!(category(-1), (1, 0));
        assert_eq!(category(5), (3, 5));
        assert_eq!(category(-5), (3, 2));
    }

    #[test]
    fn frames_a_file() {
        let rgba: Vec<u8> = (0..20 * 13)
            .flat_map(|i| [(i * 7) as u8, 40, 200, 255])
            .collect();
        let jpg = encode(&rgba, 20, 13, 85).unwrap();
        assert_eq!(&jpg[..2], &[0xff, 0xd8]);
        assert_eq!(&jpg[jpg.len() - 2..], &[0xff, 0xd9]);
        assert!(encode(&rgba, 0, 13, 85).is_none());
        assert!(encode(&rgba[..10], 20, 13, 85).is_none());
    }
}
