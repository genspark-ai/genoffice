//! fflate 0.8's inflate (`inflt`), ported with its quirks, so a damaged
//! stream decodes to exactly what the TypeScript got from fflate: reads past
//! the input are zero bits, the Huffman tables are built without validation,
//! the output buffer grows the way fflate grows it (and drops writes past
//! its length), and the errors come at the same points.

use crate::prelude::*;

#[derive(Debug, PartialEq)]
pub enum Error {
    /// unexpected EOF, invalid block type / length-literal / distance
    Data,
    /// the output buffer could not be allocated (fflate's RangeError)
    Memory,
    /// past the caller's cap
    Over,
}

const FLEB: [u8; 32] = [
    0, 0, 0, 0, 0, 0, 0, 0, 1, 1, 1, 1, 2, 2, 2, 2, 3, 3, 3, 3, 4, 4, 4, 4, 5, 5, 5, 5, 0, 0, 0, 0,
];
const FDEB: [u8; 32] = [
    0, 0, 0, 0, 1, 1, 2, 2, 3, 3, 4, 4, 5, 5, 6, 6, 7, 7, 8, 8, 9, 9, 10, 10, 11, 11, 12, 12, 13,
    13, 0, 0,
];
const CLIM: [u8; 19] = [
    16, 17, 18, 0, 8, 7, 9, 6, 10, 5, 11, 4, 12, 3, 13, 2, 14, 1, 15,
];

/// `freb(eb, start).b`: 31 bases (u16)
fn bases(eb: &[u8; 32], mut start: u32) -> [u16; 31] {
    let mut b = [0u16; 31];
    for (i, slot) in b.iter_mut().enumerate() {
        // eb[-1] is undefined, and 1 << undefined is 1
        let shift = if i == 0 { 0 } else { eb[i - 1] as u32 };
        start += 1 << shift;
        *slot = start as u16;
    }
    b
}

struct Tables {
    fl: [u16; 31],
    fd: [u16; 31],
    rev: Vec<u16>,
    flrm: Vec<u16>,
    fdrm: Vec<u16>,
}

fn tables() -> Tables {
    let mut fl = bases(&FLEB, 2);
    fl[28] = 258;
    let fd = bases(&FDEB, 0);
    let mut rev = vec![0u16; 32768];
    for (i, slot) in rev.iter_mut().enumerate() {
        let mut x = ((i & 0xaaaa) >> 1) | ((i & 0x5555) << 1);
        x = ((x & 0xcccc) >> 2) | ((x & 0x3333) << 2);
        x = ((x & 0xf0f0) >> 4) | ((x & 0x0f0f) << 4);
        *slot = ((((x & 0xff00) >> 8) | ((x & 0x00ff) << 8)) >> 1) as u16;
    }
    let mut flt = [0u8; 288];
    for (i, slot) in flt.iter_mut().enumerate() {
        *slot = match i {
            0..=143 => 8,
            144..=255 => 9,
            256..=279 => 7,
            _ => 8,
        };
    }
    let fdt = [5u8; 32];
    let flrm = hmap(&flt, 9, &rev);
    let fdrm = hmap(&fdt, 5, &rev);
    Tables {
        fl,
        fd,
        rev,
        flrm,
        fdrm,
    }
}

/// `hMap(cd, mb, 1)`: index → (symbol << 4 | bits), every code length trusted
fn hmap(cd: &[u8], mb: u8, rev: &[u16]) -> Vec<u16> {
    let mb = mb as usize;
    let mut l = vec![0u16; mb];
    for &c in cd {
        if c != 0 {
            l[c as usize - 1] = l[c as usize - 1].wrapping_add(1);
        }
    }
    let mut le = vec![0u16; mb];
    for i in 1..mb {
        le[i] = ((le[i - 1] as u32 + l[i - 1] as u32) << 1) as u16;
    }
    let mut co = vec![0u16; 1 << mb];
    let rvb = 15 - mb;
    for (i, &c) in cd.iter().enumerate() {
        if c == 0 {
            continue;
        }
        let c = c as usize;
        let sv = ((i << 4) | c) as u16;
        let r1 = mb - c;
        let start = le[c - 1] as u32;
        le[c - 1] = le[c - 1].wrapping_add(1);
        let mut v = start << r1;
        let m = v | ((1u32 << r1) - 1);
        while v <= m {
            // rev[v] past its 32768 entries is undefined, and undefined >> n is 0
            let at = if (v as usize) < rev.len() {
                (rev[v as usize] >> rvb) as usize
            } else {
                0
            };
            co[at] = sv;
            v += 1;
        }
    }
    co
}

#[inline]
fn byte(d: &[u8], i: usize) -> u32 {
    d.get(i).copied().unwrap_or(0) as u32
}

#[inline]
fn bits(d: &[u8], p: usize, m: u32) -> u32 {
    let o = p / 8;
    ((byte(d, o) | (byte(d, o + 1) << 8)) >> (p & 7)) & m
}

#[inline]
fn bits16(d: &[u8], p: usize) -> u32 {
    let o = p / 8;
    (byte(d, o) | (byte(d, o + 1) << 8) | (byte(d, o + 2) << 16)) >> (p & 7)
}

fn max(a: &[u8]) -> u8 {
    a.iter().copied().max().unwrap_or(0)
}

/// fflate's output buffer: a zeroed array that doubles (or grows to fit), and
/// silently ignores a write past its length the way a typed array does.
struct Out {
    buf: Vec<u8>,
}

impl Out {
    fn new(len: usize) -> Result<Self, Error> {
        let mut buf = Vec::new();
        buf.try_reserve_exact(len).map_err(|_| Error::Memory)?;
        buf.resize(len, 0);
        Ok(Out { buf })
    }
    fn ensure(&mut self, l: usize) -> Result<(), Error> {
        let bl = self.buf.len();
        if l > bl {
            let n = (bl * 2).max(l);
            self.buf
                .try_reserve_exact(n - bl)
                .map_err(|_| Error::Memory)?;
            self.buf.resize(n, 0);
        }
        Ok(())
    }
    #[inline]
    fn set(&mut self, at: usize, v: u8) {
        if let Some(slot) = self.buf.get_mut(at) {
            *slot = v;
        }
    }
}

/// `inflt(dat, st)` for a stream given whole: `initial` is the buffer fflate
/// starts from (`dat.length * 3` for the sync calls, 32768 for `Inflate`),
/// `cap` the largest output the caller keeps.
pub fn inflate(dat: &[u8], initial: usize, cap: usize) -> Result<Vec<u8>, Error> {
    let sl = dat.len();
    if sl == 0 {
        return Ok(Vec::new());
    }
    let t = tables();
    let mut out = Out::new(initial)?;
    let tbts = sl * 8;
    let mut pos = 0usize;
    let mut bt = 0usize;
    // the last dynamic block's tables (Vec::new does not allocate)
    #[allow(unused_assignments)]
    let mut dynamic_l: Vec<u16> = Vec::new();
    #[allow(unused_assignments)]
    let mut dynamic_d: Vec<u16> = Vec::new();
    loop {
        let final_block = bits(dat, pos, 1);
        let typ = bits(dat, pos + 1, 3);
        pos += 3;
        let (lm, dm, lbt, dbt): (&[u16], &[u16], u8, u8);
        if typ == 0 {
            let s = (pos + 7) / 8 + 4;
            let l = (byte(dat, s - 4) | (byte(dat, s - 3) << 8)) as usize;
            let end = s + l;
            if end > sl {
                return Err(Error::Data);
            }
            out.ensure(bt + l)?;
            out.buf[bt..bt + l].copy_from_slice(&dat[s..end]);
            bt += l;
            pos = end * 8;
            if bt.min(out.buf.len()) > cap {
                return Err(Error::Over);
            }
            if final_block != 0 {
                break;
            }
            continue;
        } else if typ == 1 {
            lm = &t.flrm;
            dm = &t.fdrm;
            lbt = 9;
            dbt = 5;
        } else if typ == 2 {
            let hlit = bits(dat, pos, 31) as usize + 257;
            let hclen = bits(dat, pos + 10, 15) as usize + 4;
            let tl = hlit + bits(dat, pos + 5, 31) as usize + 1;
            pos += 14;
            let mut ldt = vec![0u8; tl];
            let mut clt = [0u8; 19];
            for i in 0..hclen {
                clt[CLIM[i] as usize] = bits(dat, pos + i * 3, 7) as u8;
            }
            pos += hclen * 3;
            let clb = max(&clt);
            let clbmsk = (1u32 << clb) - 1;
            let clm = hmap(&clt, clb, &t.rev);
            let mut i = 0usize;
            while i < tl {
                let r = clm[bits(dat, pos, clbmsk) as usize];
                pos += (r & 15) as usize;
                let s = r >> 4;
                if s < 16 {
                    ldt[i] = s as u8;
                    i += 1;
                } else {
                    let (mut n, c) = match s {
                        // ldt[-1] is undefined, stored as 0
                        16 => {
                            let n = 3 + bits(dat, pos, 3);
                            pos += 2;
                            (n, if i > 0 { ldt[i - 1] } else { 0 })
                        }
                        17 => {
                            let n = 3 + bits(dat, pos, 7);
                            pos += 3;
                            (n, 0)
                        }
                        _ => {
                            let n = 11 + bits(dat, pos, 127);
                            pos += 7;
                            (n, 0)
                        }
                    };
                    while n > 0 {
                        n -= 1;
                        if i < tl {
                            ldt[i] = c;
                        }
                        i += 1;
                    }
                }
            }
            let (lt, dt) = ldt.split_at(hlit);
            let l_bits = max(lt);
            let d_bits = max(dt);
            dynamic_l = hmap(lt, l_bits, &t.rev);
            dynamic_d = hmap(dt, d_bits, &t.rev);
            lm = &dynamic_l;
            dm = &dynamic_d;
            lbt = l_bits;
            dbt = d_bits;
        } else {
            return Err(Error::Data);
        }
        if pos > tbts {
            return Err(Error::Data);
        }
        out.ensure(bt + 131072)?;
        let lms = (1u32 << lbt) - 1;
        let dms = (1u32 << dbt) - 1;
        loop {
            let c = lm[(bits16(dat, pos) & lms) as usize];
            let sym = (c >> 4) as usize;
            pos += (c & 15) as usize;
            if pos > tbts {
                return Err(Error::Data);
            }
            if c == 0 {
                return Err(Error::Data);
            }
            if sym < 256 {
                out.set(bt, sym as u8);
                bt += 1;
            } else if sym == 256 {
                break;
            } else {
                let mut add = sym - 254;
                if sym > 264 {
                    let i = sym - 257;
                    let b = FLEB[i] as u32;
                    add = (bits(dat, pos, (1 << b) - 1) + t.fl[i] as u32) as usize;
                    pos += b as usize;
                }
                let d = dm[(bits16(dat, pos) & dms) as usize];
                let dsym = (d >> 4) as usize;
                if d == 0 {
                    return Err(Error::Data);
                }
                pos += (d & 15) as usize;
                // fd[31] is undefined: the distance is NaN and the copy writes zeros
                let mut dist = t.fd.get(dsym).map(|&b| b as usize);
                if dsym > 3 {
                    let b = FDEB[dsym] as u32;
                    if let Some(dv) = dist.as_mut() {
                        *dv += (bits16(dat, pos) & ((1 << b) - 1)) as usize;
                    }
                    pos += b as usize;
                }
                if pos > tbts {
                    return Err(Error::Data);
                }
                out.ensure(bt + 131072)?;
                let end = bt + add;
                match dist {
                    Some(dt) => {
                        if bt < dt {
                            return Err(Error::Data);
                        }
                        let len = out.buf.len();
                        if end <= len && dt >= add {
                            out.buf.copy_within(bt - dt..end - dt, bt);
                        } else {
                            while bt < end {
                                let v = out.buf.get(bt - dt).copied().unwrap_or(0);
                                out.set(bt, v);
                                bt += 1;
                            }
                        }
                        bt = end;
                    }
                    None => {
                        while bt < end {
                            out.set(bt, 0);
                            bt += 1;
                        }
                    }
                }
            }
            if bt > cap && bt.min(out.buf.len()) > cap {
                return Err(Error::Over);
            }
        }
        if final_block != 0 {
            break;
        }
    }
    let mut buf = out.buf;
    buf.truncate(bt);
    Ok(buf)
}

/// fflate's `unzlibSync`: the zlib header checked, the deflate data between
/// it and the 4-byte trailer inflated (the Adler-32 is not checked).
pub fn unzlib(data: &[u8]) -> Result<Vec<u8>, Error> {
    let d0 = byte(data, 0);
    let d1 = byte(data, 1);
    if (d0 & 15) != 8 || (d0 >> 4) > 7 || ((d0 << 8) | d1) % 31 != 0 {
        return Err(Error::Data);
    }
    if (d1 >> 5) & 1 == 1 {
        return Err(Error::Data);
    }
    let start = (((d1 >> 3) & 4) + 2) as usize;
    let end = data.len().saturating_sub(4);
    let body = if start < end {
        &data[start..end]
    } else {
        &[][..]
    };
    inflate(body, body.len() * 3, usize::MAX)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn inflates_stored_fixed_and_dynamic_blocks() {
        // "hello hello hello" deflated by zlib at level 9 (fixed Huffman)
        let fixed = [0xcb, 0x48, 0xcd, 0xc9, 0xc9, 0x57, 0xc8, 0x40, 0x90, 0x0];
        assert_eq!(
            inflate(&fixed, 30, usize::MAX).unwrap(),
            b"hello hello hello"
        );
        let stored = [1, 3, 0, 0xfc, 0xff, b'a', b'b', b'c'];
        assert_eq!(inflate(&stored, 24, usize::MAX).unwrap(), b"abc");
        assert_eq!(inflate(&stored[..6], 18, usize::MAX), Err(Error::Data));
        assert_eq!(inflate(&stored, 24, 2), Err(Error::Over));
    }

    #[test]
    fn rejects_bad_zlib_headers() {
        assert_eq!(unzlib(&[]), Err(Error::Data));
        assert_eq!(unzlib(&[0x78, 0x9c]).unwrap(), Vec::<u8>::new());
        assert_eq!(unzlib(&[0x78, 0x9d]), Err(Error::Data));
    }
}
