//! The OLE2 compound-file side of `@genoffice/compound-file`.
//!
//! The reader is a port of the `cfb` npm package's `parse` (the library the
//! TypeScript opener called): the same header checks, the same lenient
//! sector chains, the same directory walk and path reconstruction, so a
//! damaged legacy file that opened before opens the same way now and one
//! that failed still fails. `cfb` reads a little-endian number past the end
//! of its buffer as NaN, which ends a chain; numbers read from the file are
//! therefore kept as f64 here, NaN included, and compared as JavaScript
//! compares them. Where `cfb` would loop forever, exhaust the stack or run
//! out of memory on a hostile file, this stops: a sector chain at its first
//! repeat, a directory walk as corrupt.
//!
//! The writer produces the layout `cfb` wrote for a Package object (version
//! 3, 512-byte sectors, every child on one right-sibling chain).

// `!(a < b)` is JavaScript's comparison with NaN, kept as `cfb` wrote it
#![allow(clippy::neg_cmp_op_on_partial_ord)]

use crate::abi::{input, put_bytes, put_u32, set_result};
use crate::prelude::*;
use core::ops::Range;

/// A map keyed by i64: a slot per index below `n`, a sorted list for the rest
/// (the keys a damaged file names outside its own range).
pub struct IdxMap<T> {
    slots: Vec<Option<T>>,
    rest: Vec<(i64, T)>,
}

impl<T> IdxMap<T> {
    pub fn new(n: usize) -> Self {
        IdxMap {
            slots: (0..n).map(|_| None).collect(),
            rest: Vec::new(),
        }
    }
    pub fn get(&self, k: i64) -> Option<&T> {
        if k >= 0 && (k as usize) < self.slots.len() {
            return self.slots[k as usize].as_ref();
        }
        self.rest
            .binary_search_by(|(x, _)| x.cmp(&k))
            .ok()
            .map(|i| &self.rest[i].1)
    }
    pub fn has(&self, k: i64) -> bool {
        self.get(k).is_some()
    }
    pub fn insert(&mut self, k: i64, v: T) {
        if k >= 0 && (k as usize) < self.slots.len() {
            self.slots[k as usize] = Some(v);
            return;
        }
        match self.rest.binary_search_by(|(x, _)| x.cmp(&k)) {
            Ok(i) => self.rest[i].1 = v,
            Err(i) => self.rest.insert(i, (k, v)),
        }
    }
}

pub const OLE2_MAGIC: [u8; 8] = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];
pub const OLE2_HEADER_BYTES: usize = 512;
const ENDOFCHAIN: f64 = -2.0;
const NOSTREAM: f64 = -1.0;
const MSSZ: usize = 64;

pub fn has_signature(bytes: &[u8]) -> bool {
    bytes.len() >= OLE2_MAGIC.len() && bytes[..OLE2_MAGIC.len()] == OLE2_MAGIC
}

/// `cfb`'s `__readInt32LE`: NaN when the first byte is missing, a missing
/// later byte reads as zero.
fn i32_at(b: &[u8], i: f64) -> f64 {
    if !(i >= 0.0) || i >= b.len() as f64 {
        return f64::NAN;
    }
    let i = i as usize;
    let byte = |k: usize| *b.get(i + k).unwrap_or(&0) as u32;
    (byte(0) | byte(1) << 8 | byte(2) << 16 | byte(3) << 24) as i32 as f64
}

/// `cfb`'s `__readUInt16LE`: NaN when either byte is missing.
fn u16_at(b: &[u8], i: usize) -> f64 {
    match (b.get(i), b.get(i + 1)) {
        (Some(&lo), Some(&hi)) => (lo as u32 | (hi as u32) << 8) as f64,
        _ => f64::NAN,
    }
}

/// An index a JavaScript array would find: an integer, NaN never.
fn key(x: f64) -> Option<i64> {
    (!x.is_nan()).then_some(x as i64)
}

/// Why a container could not be read; the host reports it as `corrupt`.
#[derive(Debug, PartialEq)]
pub struct Corrupt(pub &'static str);

/// One directory entry, as `cfb` keeps it.
#[derive(Clone, Debug)]
pub struct Entry {
    pub name: Vec<u16>,
    pub kind: u8,
    pub l: f64,
    pub r: f64,
    pub c: f64,
    pub content: Vec<u8>,
}

struct Sectors<'a> {
    file: &'a [u8],
    ssz: usize,
    count: i64,
}

impl<'a> Sectors<'a> {
    /// `sectorify`: sector k is file[(k+1)*ssz ..], the last one possibly short
    fn get(&self, k: f64) -> Option<&'a [u8]> {
        let k = key(k)?;
        if k < 0 || k >= self.count {
            return None;
        }
        let start = (k as usize + 1) * self.ssz;
        let end = if k == self.count - 1 {
            self.file.len()
        } else {
            start + self.ssz
        };
        self.file.get(start..end.min(self.file.len()))
    }
}

struct Fat<'a> {
    sectors: Sectors<'a>,
    addrs: Vec<f64>,
}

impl Fat<'_> {
    /// the next sector of a chain, or None where `cfb` stops before reading one
    fn next(&self, j: f64) -> Option<f64> {
        let ssz = self.sectors.ssz as f64;
        let addr = *self.addrs.get(libm_floor(j * 4.0 / ssz)?)?;
        let sector = self.sectors.get(addr)?;
        // JavaScript's `(j*4) & (ssz-1)`: the low bits of the 32-bit integer
        let jj = ((j * 4.0) as i64 as u32 as usize) & (self.sectors.ssz - 1);
        Some(i32_at(sector, jj as f64))
    }

    /// The sectors of the chain from `start`, as `cfb` builds them, ending at
    /// the first repeat (`cfb`'s own on-demand walk would loop forever).
    /// `stamp` is scratch shared between walks: per sector, the walk that
    /// last visited it.
    fn chain(
        &self,
        start: f64,
        walk: u32,
        stamp: &mut [u32],
        mut mark: impl FnMut(i64),
    ) -> Vec<i64> {
        let mut nodes = Vec::new();
        let mut outside: Vec<i64> = Vec::new();
        let mut j = start;
        while j >= 0.0 {
            let k = j as i64;
            let seen = |stamp: &[u32], outside: &[i64], n: i64| {
                if (n as u64) < stamp.len() as u64 {
                    stamp[n as usize] == walk
                } else {
                    outside.binary_search(&n).is_ok()
                }
            };
            if (k as u64) < stamp.len() as u64 {
                stamp[k as usize] = walk;
            } else if let Err(i) = outside.binary_search(&k) {
                outside.insert(i, k);
            }
            mark(k);
            nodes.push(k);
            match self.next(j) {
                Some(n) if n >= 0.0 && seen(stamp, &outside, n as i64) => break,
                Some(n) => j = n,
                None => break,
            }
        }
        nodes
    }

    fn data(&self, nodes: &[i64]) -> Vec<u8> {
        let mut out = Vec::new();
        for &n in nodes {
            if let Some(s) = self.sectors.get(n as f64) {
                out.extend_from_slice(s);
            }
        }
        out
    }
}

/// `Math.floor` of a non-negative quotient as an index; None for anything else
fn libm_floor(x: f64) -> Option<usize> {
    (x >= 0.0 && x < usize::MAX as f64).then_some(x as usize)
}

/// `cfb`'s `parse`, up to the entries and their full paths.
pub fn parse(file: &[u8]) -> Result<(Vec<Entry>, Vec<Vec<u16>>), Corrupt> {
    if file.len() < 512 {
        return Err(Corrupt("the header is incomplete"));
    }
    let mver = u16_at(file, 26);
    let ssz: usize = if mver == 3.0 {
        512
    } else if mver == 4.0 {
        4096
    } else {
        return Err(Corrupt("unsupported major version"));
    };
    let h = &file[..ssz.min(file.len())];
    let shift = u16_at(h, 30);
    if !((shift == 9.0 && mver == 3.0) || (shift == 12.0 && mver == 4.0)) {
        return Err(Corrupt("bad sector size"));
    }
    if u16_at(h, 32) != 6.0 {
        return Err(Corrupt("bad mini sector size"));
    }
    if h[34..40].iter().any(|&b| b != 0) {
        return Err(Corrupt("reserved header bytes are not zero"));
    }
    if mver == 3.0 && i32_at(h, 40.0) != 0.0 {
        return Err(Corrupt("a version 3 header counts directory sectors"));
    }
    let dir_start = i32_at(h, 48.0);
    if i32_at(h, 56.0) != 4096.0 {
        return Err(Corrupt("bad mini stream cutoff"));
    }
    let minifat_start = i32_at(h, 60.0);
    let nmfs = i32_at(h, 64.0);
    let difat_start = i32_at(h, 68.0);
    let difat_count = i32_at(h, 72.0);
    let mut addrs = Vec::new();
    for j in 0..109 {
        let q = i32_at(h, (76 + j * 4) as f64);
        if q < 0.0 {
            break;
        }
        addrs.push(q);
    }
    let count = (file.len() as i64 + ssz as i64 - 1) / ssz as i64 - 1;
    let sectors = Sectors { file, ssz, count };

    // sleuth_fat: the DIFAT sectors past the header
    let (mut idx, mut cnt) = (difat_start, difat_count);
    let mut steps = 0usize;
    loop {
        if idx == ENDOFCHAIN {
            if cnt != 0.0 {
                return Err(Corrupt("DIFAT chain shorter than expected"));
            }
            break;
        }
        if idx == NOSTREAM {
            break;
        }
        let Some(sector) = sectors.get(idx) else {
            break;
        };
        for i in 0..(ssz / 4 - 1) {
            let q = i32_at(sector, (i * 4) as f64);
            if q == ENDOFCHAIN {
                break;
            }
            addrs.push(q);
        }
        if !(cnt >= 1.0) {
            break;
        }
        steps += 1;
        // `cfb` recurses once per DIFAT sector: a chain this long overflows its stack
        if steps > 10_000 {
            return Err(Corrupt("DIFAT chain too long"));
        }
        idx = i32_at(sector, (ssz - 4) as f64);
        cnt -= 1.0;
    }
    let fat = Fat { sectors, addrs };

    // make_sector_list: chains from every sector, starting at the directory
    let sl = fat.sectors.count.max(0);
    let mut chkd = vec![false; sl as usize];
    let mut chkd_out: Vec<i64> = Vec::new();
    let mut stamp = vec![0u32; sl as usize];
    let mut walks = 0u32;
    let mut lists: IdxMap<Vec<i64>> = IdxMap::new(sl as usize);
    let start_at = key(dir_start);
    for i in 0..sl {
        // `i + dir_start`, wrapped once; NaN or a stray start names no sector
        let Some(base) = start_at else { break };
        let mut k = i + base;
        if k >= sl {
            k -= sl;
        }
        let checked = if (k as u64) < sl as u64 {
            chkd[k as usize]
        } else {
            chkd_out.binary_search(&k).is_ok()
        };
        if checked {
            continue;
        }
        walks += 1;
        let nodes = fat.chain(k as f64, walks, &mut stamp, |j| {
            if (j as u64) < sl as u64 {
                chkd[j as usize] = true;
            } else if let Err(at) = chkd_out.binary_search(&j) {
                chkd_out.insert(at, j);
            }
        });
        lists.insert(k, nodes);
    }
    let has = |lists: &IdxMap<Vec<i64>>, x: f64| key(x).is_some_and(|k| lists.has(k));
    if !has(&lists, dir_start) {
        return Err(Corrupt("the directory chain is missing"));
    }
    if nmfs > 0.0 && minifat_start != ENDOFCHAIN && !has(&lists, minifat_start) {
        return Err(Corrupt("the mini FAT chain is missing"));
    }
    match fat.addrs.first() {
        Some(&a) if has(&lists, a) => {}
        _ => return Err(Corrupt("the FAT is missing")),
    }

    // read_directory
    let dir = fat.data(lists.get(dir_start as i64).unwrap());
    let mut entries: Vec<Entry> = Vec::new();
    let mut paths_names: Vec<Vec<u16>> = Vec::new();
    let mut minifat_store: f64 = 0.0;
    // the mini stream and the mini FAT, read once rather than per entry
    let mut payload: Option<(i64, Vec<u8>)> = None;
    let mini = key(minifat_start)
        .and_then(|k| lists.get(k))
        .map(|n| fat.data(n));
    let mut i = 0;
    while i < dir.len() {
        let blob = &dir[i..(i + 128).min(dir.len())];
        // `cfb` formats the class id byte by byte and throws past the end
        if blob.len() < 96 {
            return Err(Corrupt("the directory ends inside an entry"));
        }
        let namelen = u16_at(blob, 64);
        // `cfb` takes `namelen - pl` bytes with `pl` fixed at 0 (its Paths start empty)
        let end = namelen;
        let mut name = Vec::new();
        let mut p = 0usize;
        while (p as f64) < end {
            let c = u16_at(blob, p);
            // NaN reads as U+0000, and `cfb` strips every U+0000
            if !c.is_nan() && c != 0.0 {
                name.push(c as u16);
            }
            p += 2;
        }
        paths_names.push(name.clone());
        let mut e = Entry {
            name,
            kind: blob[66],
            l: i32_at(blob, 68.0),
            r: i32_at(blob, 72.0),
            c: i32_at(blob, 76.0),
            content: Vec::new(),
        };
        let mut start = i32_at(blob, 116.0);
        let mut size = i32_at(blob, 120.0);
        if size < 0.0 && start < 0.0 {
            size = 0.0;
            e.kind = 0;
            start = ENDOFCHAIN;
            e.name = Vec::new();
        }
        if e.kind == 5 {
            minifat_store = start;
            if nmfs > 0.0 && minifat_store != ENDOFCHAIN && !has(&lists, minifat_store) {
                return Err(Corrupt("the mini stream is missing"));
            }
        } else if size >= 4096.0 {
            let k = start as i64;
            if !lists.has(k) {
                walks += 1;
                let nodes = fat.chain(start, walks, &mut stamp, |_| {});
                lists.insert(k, nodes);
            }
            let mut data = fat.data(lists.get(k).unwrap());
            data.truncate(size as usize);
            e.content = data;
        } else if !(size < 0.0)
            && minifat_store != ENDOFCHAIN
            && start != ENDOFCHAIN
            && has(&lists, minifat_store)
        {
            let store = minifat_store as i64;
            if payload.as_ref().map(|p| p.0) != Some(store) {
                payload = Some((store, fat.data(lists.get(store).unwrap())));
            }
            let payload = &payload.as_ref().unwrap().1;
            e.content = mfat_entry(start, size, payload, mini.as_deref());
        }
        entries.push(e);
        i += 128;
    }
    let paths = full_paths(&entries, &paths_names)?;
    Ok((entries, paths))
}

/// get_mfat_entry
fn mfat_entry(start: f64, size: f64, payload: &[u8], mini: Option<&[u8]>) -> Vec<u8> {
    let Some(mini) = mini else { return Vec::new() };
    let mut out = Vec::new();
    let mut left = size;
    let mut idx = start;
    while left > 0.0 && idx >= 0.0 {
        let from = idx * MSSZ as f64;
        if from < payload.len() as f64 {
            let from = from as usize;
            out.extend_from_slice(&payload[from..(from + MSSZ).min(payload.len())]);
        }
        left -= MSSZ as f64;
        idx = i32_at(mini, idx * 4.0);
    }
    out.truncate(size as usize);
    out
}

/// A `dad` slot: `cfb` keeps them in a JS array, so a slot past the end reads undefined.
type Dad = IdxMap<Option<i64>>;

fn dad_of(dad: &Dad, k: i64) -> Option<i64> {
    dad.get(k).copied().flatten()
}

fn units(s: &str) -> Vec<u16> {
    s.encode_utf16().collect()
}

/// build_full_paths, including its quirks (a parent it cannot place reads as
/// "undefined", and the fix-up pass uses the last entry's siblings).
fn full_paths(entries: &[Entry], names: &[Vec<u16>]) -> Result<Vec<Vec<u16>>, Corrupt> {
    let pl = names.len() as i64;
    let mut fp: Vec<Vec<u16>> = names.to_vec();
    let mut dad: Dad = IdxMap::new(pl as usize);
    for i in 0..pl {
        dad.insert(i, Some(i));
    }
    let mut q: Vec<i64> = (0..pl).collect();
    // where each value last went into `q` (`q.lastIndexOf`, without the scan)
    let mut last: IdxMap<i64> = IdxMap::new(pl as usize);
    for i in 0..pl {
        last.insert(i, i);
    }
    let last_index = |last: &IdxMap<i64>, v: i64| last.get(v).copied().unwrap_or(-1);
    let (mut l, mut r) = (0i64, 0i64);
    let mut j = 0usize;
    while j < q.len() {
        // `cfb` walks a looping tree until it runs out of memory
        if q.len() > (pl as usize + 1) * 64 {
            return Err(Corrupt("the directory tree loops"));
        }
        let i = q[j];
        let e = entries
            .get(i as usize)
            .filter(|_| i >= 0)
            .ok_or(Corrupt("the directory names an entry that does not exist"))?;
        l = e.l as i64;
        r = e.r as i64;
        let c = e.c as i64;
        if dad_of(&dad, i) == Some(i) {
            if l != -1 && dad_of(&dad, l) != Some(l) {
                dad.insert(i, dad_of(&dad, l));
            }
            if r != -1 && dad_of(&dad, r) != Some(r) {
                dad.insert(i, dad_of(&dad, r));
            }
        }
        if c != -1 {
            dad.insert(c, Some(i));
        }
        let di = dad_of(&dad, i);
        if l != -1 && Some(i) != di {
            dad.insert(l, di);
            if last_index(&last, l) < j as i64 {
                last.insert(l, q.len() as i64);
                q.push(l);
            }
        }
        if r != -1 && Some(i) != di {
            dad.insert(r, di);
            if last_index(&last, r) < j as i64 {
                last.insert(r, q.len() as i64);
                q.push(r);
            }
        }
        j += 1;
    }
    for i in 1..pl {
        if dad_of(&dad, i) == Some(i) {
            if r != -1 && dad_of(&dad, r) != Some(r) {
                dad.insert(i, dad_of(&dad, r));
            } else if l != -1 && dad_of(&dad, l) != Some(l) {
                dad.insert(i, dad_of(&dad, l));
            }
        }
    }
    let undefined = units("undefined");
    let path = |fp: &[Vec<u16>], k: Option<i64>| -> Vec<u16> {
        k.filter(|&k| k >= 0)
            .and_then(|k| fp.get(k as usize).cloned())
            .unwrap_or_else(|| undefined.clone())
    };
    for i in 1..pl {
        if entries[i as usize].kind == 0 {
            continue;
        }
        let mut j: Option<i64> = Some(i);
        if j != dad_of(&dad, i) {
            let mut steps = 0;
            loop {
                j = j.and_then(|k| dad_of(&dad, k));
                let mut joined = path(&fp, j);
                joined.push(b'/' as u16);
                joined.extend_from_slice(&fp[i as usize]);
                fp[i as usize] = joined;
                steps += 1;
                // `cfb` loops until the string outgrows the engine
                if steps > pl + 1 {
                    return Err(Corrupt("the directory tree loops"));
                }
                let dj = j.and_then(|k| dad_of(&dad, k));
                if !(j != Some(0) && dj != Some(-1) && j != dj) {
                    break;
                }
            }
        }
        dad.insert(i, Some(-1));
    }
    for (i, p) in fp.iter_mut().enumerate() {
        if i == 0 || entries[i].kind != 2 {
            p.push(b'/' as u16);
        }
    }
    Ok(fp)
}

/// Streams by name, in UTF-16 units, in directory order.
pub type Streams = Vec<(Vec<u16>, Vec<u8>)>;

/// What the opener reports when it refuses a file.
#[derive(Debug, PartialEq)]
pub enum OpenFailure {
    Empty,
    TooLarge,
    NotCfb,
    Truncated,
    Corrupt(&'static str),
}

/// The streams of an OLE2 container, by path below the root entry, in
/// directory order, without producer markers or repeated names:
/// `openOle2Container`.
pub fn open_container(bytes: &[u8], max_bytes: f64) -> Result<Streams, OpenFailure> {
    if bytes.is_empty() {
        return Err(OpenFailure::Empty);
    }
    if bytes.len() as f64 > max_bytes {
        return Err(OpenFailure::TooLarge);
    }
    if !has_signature(bytes) {
        return Err(OpenFailure::NotCfb);
    }
    if bytes.len() < OLE2_HEADER_BYTES {
        return Err(OpenFailure::Truncated);
    }
    let (mut entries, paths) = parse(bytes).map_err(|c| OpenFailure::Corrupt(c.0))?;
    let root = units("Root Entry/");
    let mut out: Streams = Vec::new();
    let mut taken: Vec<Vec<u16>> = Vec::new();
    for (index, path) in paths.iter().enumerate() {
        let entry = &mut entries[index];
        if entry.kind != 2 {
            continue;
        }
        let relative: &[u16] = match path.strip_prefix(root.as_slice()) {
            Some(rest) => rest,
            None => {
                let skip = path.iter().take_while(|&&c| c == b'/' as u16).count();
                &path[skip..]
            }
        };
        let name = if relative.is_empty() {
            entry.name.clone()
        } else {
            relative.to_vec()
        };
        if name.is_empty() || name[0] == 1 {
            continue;
        }
        match taken.binary_search(&name) {
            Ok(_) => continue,
            Err(at) => taken.insert(at, name.clone()),
        }
        out.push((name, core::mem::take(&mut entry.content)));
    }
    Ok(out)
}

// ---- writing ---------------------------------------------------------------

const END_OF_CHAIN: i64 = -2;
const NO_STREAM: i64 = -1;

/// CFB name order: shorter first, then by upper-cased UTF-16 units.
fn name_order(a: &[u16], b: &[u16]) -> core::cmp::Ordering {
    let up = |c: u16| {
        if (b'a' as u16..=b'z' as u16).contains(&c) {
            c - 32
        } else {
            c
        }
    };
    a.len()
        .cmp(&b.len())
        .then_with(|| a.iter().map(|&c| up(c)).cmp(b.iter().map(|&c| up(c))))
}

/// A version-3 compound file holding `streams` at the root, with `clsid` on
/// the root entry.
pub fn write_cfb(streams: &[(Vec<u16>, Vec<u8>)], clsid: [u8; 16]) -> Vec<u8> {
    const SSZ: usize = 512;
    // name order by insertion: a package object has two streams
    let mut order: Vec<usize> = Vec::with_capacity(streams.len());
    for k in 0..streams.len() {
        let at = order
            .iter()
            .position(|&o| name_order(&streams[k].0, &streams[o].0).is_lt())
            .unwrap_or(order.len());
        order.insert(at, k);
    }

    // the mini stream: every stream under the cutoff, in 64-byte sectors
    let mut ministream = Vec::new();
    let mut minifat: Vec<i64> = Vec::new();
    let mut starts = vec![END_OF_CHAIN; streams.len()];
    for (k, (_, data)) in streams.iter().enumerate() {
        if data.len() >= 4096 || data.is_empty() {
            continue;
        }
        let first = minifat.len();
        let n = data.len().div_ceil(MSSZ);
        for s in 0..n {
            minifat.push(if s + 1 == n {
                END_OF_CHAIN
            } else {
                (first + s + 1) as i64
            });
        }
        starts[k] = first as i64;
        ministream.extend_from_slice(data);
        ministream.resize(minifat.len() * MSSZ, 0);
    }
    let sectors_of = |len: usize| len.div_ceil(SSZ);
    let n_minifat = sectors_of(minifat.len() * 4);
    let n_dir = sectors_of((streams.len() + 1) * 128);
    let n_mini = sectors_of(ministream.len());
    let big: usize = streams
        .iter()
        .filter(|(_, d)| d.len() >= 4096)
        .map(|(_, d)| sectors_of(d.len()))
        .sum();
    let data_sectors = n_minifat + n_dir + n_mini + big;
    let (mut n_fat, mut n_difat) = (1usize, 0usize);
    loop {
        let fat = (data_sectors + n_fat + n_difat).div_ceil(SSZ / 4);
        let difat = if fat > 109 {
            (fat - 109).div_ceil(SSZ / 4 - 1)
        } else {
            0
        };
        if fat == n_fat && difat == n_difat {
            break;
        }
        n_fat = fat;
        n_difat = difat;
    }
    // layout: FAT, DIFAT, mini FAT, directory, mini stream, large streams
    let mut fat: Vec<i64> = Vec::new();
    fat.extend(core::iter::repeat_n(-3, n_fat));
    fat.extend(core::iter::repeat_n(-4, n_difat));
    let chain = |fat: &mut Vec<i64>, n: usize| -> i64 {
        if n == 0 {
            return END_OF_CHAIN;
        }
        let first = fat.len();
        for s in 0..n {
            fat.push(if s + 1 == n {
                END_OF_CHAIN
            } else {
                (first + s + 1) as i64
            });
        }
        first as i64
    };
    let minifat_start = chain(&mut fat, n_minifat);
    let dir_start = chain(&mut fat, n_dir);
    let mini_start = chain(&mut fat, n_mini);
    for (k, (_, data)) in streams.iter().enumerate() {
        if data.len() >= 4096 {
            starts[k] = chain(&mut fat, sectors_of(data.len()));
        }
    }
    let total = fat.len();
    fat.resize(n_fat * SSZ / 4, NO_STREAM);

    let mut out = vec![0u8; SSZ * (1 + total)];
    let put32 = |out: &mut Vec<u8>, at: usize, v: i64| {
        out[at..at + 4].copy_from_slice(&(v as i32).to_le_bytes())
    };
    let put16 =
        |out: &mut Vec<u8>, at: usize, v: u16| out[at..at + 2].copy_from_slice(&v.to_le_bytes());
    out[..8].copy_from_slice(&OLE2_MAGIC);
    put16(&mut out, 24, 0x3e);
    put16(&mut out, 26, 3);
    put16(&mut out, 28, 0xfffe);
    put16(&mut out, 30, 9);
    put16(&mut out, 32, 6);
    put32(&mut out, 44, n_fat as i64);
    put32(&mut out, 48, dir_start);
    put32(&mut out, 56, 4096);
    put32(&mut out, 60, minifat_start);
    put32(&mut out, 64, n_minifat as i64);
    put32(
        &mut out,
        68,
        if n_difat > 0 {
            n_fat as i64
        } else {
            END_OF_CHAIN
        },
    );
    put32(&mut out, 72, n_difat as i64);
    let sector = |k: usize| (k + 1) * SSZ;
    // DIFAT: 109 in the header, then 127 per DIFAT sector and a link
    let mut fat_sectors = (0..n_fat).map(|k| k as i64);
    for j in 0..109 {
        put32(
            &mut out,
            76 + j * 4,
            fat_sectors.next().unwrap_or(NO_STREAM),
        );
    }
    for d in 0..n_difat {
        let at = sector(n_fat + d);
        for j in 0..(SSZ / 4 - 1) {
            put32(
                &mut out,
                at + j * 4,
                fat_sectors.next().unwrap_or(NO_STREAM),
            );
        }
        let link = if d + 1 < n_difat {
            (n_fat + d + 1) as i64
        } else {
            END_OF_CHAIN
        };
        put32(&mut out, at + SSZ - 4, link);
    }
    for (k, v) in fat.iter().enumerate() {
        put32(&mut out, sector(k * 4 / SSZ) + (k * 4) % SSZ, *v);
    }
    let write_run = |out: &mut Vec<u8>, start: i64, bytes: &[u8]| {
        if start >= 0 {
            let at = sector(start as usize);
            out[at..at + bytes.len()].copy_from_slice(bytes);
        }
    };
    let mut mf = Vec::with_capacity(n_minifat * SSZ);
    for v in &minifat {
        mf.extend_from_slice(&(*v as i32).to_le_bytes());
    }
    mf.resize(n_minifat * SSZ, 0xff);
    write_run(&mut out, minifat_start, &mf);
    write_run(&mut out, mini_start, &ministream);
    for (k, (_, data)) in streams.iter().enumerate() {
        if data.len() >= 4096 {
            write_run(&mut out, starts[k], data);
        }
    }
    // the directory: root, then the streams on one right-sibling chain in name order
    let mut dir = vec![0u8; n_dir * SSZ];
    let entry = |dir: &mut Vec<u8>,
                 i: usize,
                 name: &[u16],
                 kind: u8,
                 r: i64,
                 c: i64,
                 start: i64,
                 size: usize| {
        let at = i * 128;
        for (p, ch) in name.iter().enumerate() {
            dir[at + p * 2..at + p * 2 + 2].copy_from_slice(&ch.to_le_bytes());
        }
        dir[at + 64..at + 66].copy_from_slice(&(((name.len() + 1) * 2) as u16).to_le_bytes());
        dir[at + 66] = kind;
        dir[at + 67] = 1;
        dir[at + 68..at + 72].copy_from_slice(&(-1i32).to_le_bytes());
        dir[at + 72..at + 76].copy_from_slice(&(r as i32).to_le_bytes());
        dir[at + 76..at + 80].copy_from_slice(&(c as i32).to_le_bytes());
        dir[at + 116..at + 120].copy_from_slice(&(start as i32).to_le_bytes());
        dir[at + 120..at + 124].copy_from_slice(&(size as u32).to_le_bytes());
    };
    let root: Vec<u16> = "Root Entry".encode_utf16().collect();
    let first_child = if order.is_empty() {
        NO_STREAM
    } else {
        order[0] as i64 + 1
    };
    entry(
        &mut dir,
        0,
        &root,
        5,
        NO_STREAM,
        first_child,
        mini_start,
        ministream.len(),
    );
    dir[80..96].copy_from_slice(&clsid);
    for (pos, &k) in order.iter().enumerate() {
        let next = order
            .get(pos + 1)
            .map(|&n| n as i64 + 1)
            .unwrap_or(NO_STREAM);
        let (name, data) = &streams[k];
        entry(
            &mut dir,
            k + 1,
            name,
            2,
            next,
            NO_STREAM,
            starts[k],
            data.len(),
        );
    }
    // unused entries: no name, no siblings
    for i in streams.len() + 1..n_dir * 4 {
        let at = i * 128;
        for off in [68, 72, 76] {
            dir[at + off..at + off + 4].copy_from_slice(&(-1i32).to_le_bytes());
        }
    }
    write_run(&mut out, dir_start, &dir);
    out
}

// ---- the OLE Package object -------------------------------------------------

/// {0003000C-0000-0000-C000-000000000046}, as the bytes lie in the file
const PACKAGE_CLSID: [u8; 16] = [
    0x0c, 0x00, 0x03, 0x00, 0x00, 0x00, 0x00, 0x00, 0xc0, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x46,
];

fn push32(out: &mut Vec<u8>, n: u32) {
    out.extend_from_slice(&n.to_le_bytes());
}

/// One byte per UTF-16 unit, NUL-terminated; what the code page cannot hold becomes "_".
fn ansi(text: &[u16]) -> Vec<u8> {
    let mut out: Vec<u8> = text
        .iter()
        .map(|&c| if c < 0x80 { c as u8 } else { 0x5f })
        .collect();
    out.push(0);
    out
}

fn base_name(path: &[u16]) -> &[u16] {
    match path
        .iter()
        .rposition(|&c| c == b'/' as u16 || c == b'\\' as u16)
    {
        Some(i) => &path[i + 1..],
        None => path,
    }
}

fn native_stream(file_name: &[u16], data: &[u8]) -> Vec<u8> {
    let base = base_name(file_name);
    let file = if base.is_empty() {
        units("file")
    } else {
        base.to_vec()
    };
    let name = ansi(&file);
    let mut body = Vec::with_capacity(data.len() + name.len() * 3 + 64);
    body.extend_from_slice(&2u16.to_le_bytes());
    body.extend_from_slice(&name);
    body.extend_from_slice(&name);
    body.extend_from_slice(&0u16.to_le_bytes());
    body.extend_from_slice(&3u16.to_le_bytes());
    push32(&mut body, name.len() as u32);
    body.extend_from_slice(&name);
    push32(&mut body, data.len() as u32);
    body.extend_from_slice(data);
    // the same three names again in full, for names the code page cannot hold
    if file.iter().any(|&c| !(0x20..=0x7e).contains(&c)) {
        for _ in 0..3 {
            push32(&mut body, file.len() as u32);
            for &c in &file {
                body.extend_from_slice(&c.to_le_bytes());
            }
        }
    }
    let mut out = Vec::with_capacity(body.len() + 4);
    push32(&mut out, body.len() as u32);
    out.extend_from_slice(&body);
    out
}

fn comp_obj() -> Vec<u8> {
    let kind = ansi(&units("Package"));
    let mut out = vec![1, 0, 0xfe, 0xff, 3, 0x0a, 0, 0, 0xff, 0xff, 0xff, 0xff];
    out.extend_from_slice(&PACKAGE_CLSID);
    push32(&mut out, kind.len() as u32);
    out.extend_from_slice(&kind);
    push32(&mut out, 0);
    push32(&mut out, kind.len() as u32);
    out.extend_from_slice(&kind);
    for n in [0x71b2_39f4, 0, 0, 0] {
        push32(&mut out, n);
    }
    out
}

/// The compound file of a Package object holding the file: `writePackageObject`.
pub fn write_package_object(file_name: &[u16], data: &[u8]) -> Vec<u8> {
    write_cfb(
        &[
            (units("\u{1}CompObj"), comp_obj()),
            (units("\u{1}Ole10Native"), native_stream(file_name, data)),
        ],
        PACKAGE_CLSID,
    )
}

/// The file a Package object carries: `readPackageObject`.
pub fn read_package_object(
    bytes: &[u8],
    max_bytes: f64,
) -> Option<(Vec<u16>, Vec<u8>, Range<usize>)> {
    if bytes.len() as f64 > max_bytes || !has_signature(bytes) {
        return None;
    }
    let (entries, _) = parse(bytes).ok()?;
    let native = units("\u{1}Ole10Native");
    let entry = entries
        .into_iter()
        .find(|e| e.kind == 2 && e.name == native)?;
    let (name, range) = parse_native(&entry.content)?;
    Some((name, entry.content, range))
}

fn parse_native(stream: &[u8]) -> Option<(Vec<u16>, Range<usize>)> {
    if stream.len() < 12 {
        return None;
    }
    let u32_at =
        |i: usize| u32::from_le_bytes([stream[i], stream[i + 1], stream[i + 2], stream[i + 3]]);
    let mut at = 6usize;
    let text = |at: &mut usize| -> Option<Vec<u16>> {
        let end = stream[*at..].iter().position(|&b| b == 0)? + *at;
        let s = stream[*at..end].iter().map(|&b| b as u16).collect();
        *at = end + 1;
        Some(s)
    };
    let label = text(&mut at)?;
    let source = text(&mut at)?;
    if at + 8 > stream.len() {
        return None;
    }
    at += 4;
    let temp_length = u32_at(at) as usize;
    at = at.checked_add(4)?.checked_add(temp_length)?;
    if at.checked_add(4)? > stream.len() {
        return None;
    }
    let size = u32_at(at) as usize;
    at += 4;
    if at.checked_add(size)? > stream.len() {
        return None;
    }
    let data = at..at + size;
    at += size;
    // names in full follow when the code page could not hold them: command, label, path
    let wide_at = |at: &mut usize| -> Option<Vec<u16>> {
        if *at + 4 > stream.len() {
            return None;
        }
        let chars = u32_at(*at) as usize;
        if (*at + 4).checked_add(chars.checked_mul(2)?)? > stream.len() {
            return None;
        }
        let s = (0..chars)
            .map(|i| u16::from_le_bytes([stream[*at + 4 + i * 2], stream[*at + 5 + i * 2]]))
            .collect();
        *at += 4 + chars * 2;
        Some(s)
    };
    let _command = wide_at(&mut at);
    let full_label = wide_at(&mut at).filter(|s| !s.is_empty());
    let chosen = full_label
        .or_else(|| (!label.is_empty()).then_some(label))
        .unwrap_or(source);
    let file_name: Vec<u16> = base_name(&chosen)
        .iter()
        .copied()
        .filter(|&c| c != 0)
        .collect();
    (!file_name.is_empty()).then_some((file_name, data))
}

// ---- entry points -------------------------------------------------------------

/// Answer: the streams (u32 count; per stream its name in UTF-16 units, as a
/// u32 unit count and the units, then its bytes, as a u32 length and the bytes); on
/// failure status 1 with a u32 code (1 empty, 2 too large, 3 not cfb,
/// 4 truncated, 5 corrupt) and the reason.
///
/// # Safety
/// `ptr`/`len` come from `alloc`.
#[no_mangle]
pub unsafe extern "C" fn ole_open(ptr: *const u8, len: usize, max_bytes: f64) -> u32 {
    let bytes = input(ptr, len);
    match open_container(bytes, max_bytes) {
        Ok(streams) => {
            let mut out = Vec::new();
            put_u32(&mut out, streams.len() as u32);
            for (name, data) in &streams {
                put_u32(&mut out, name.len() as u32);
                for c in name {
                    out.extend_from_slice(&c.to_le_bytes());
                }
                put_bytes(&mut out, data);
            }
            {
                set_result(out);
                0
            }
        }
        Err(failure) => {
            let (code, reason) = match failure {
                OpenFailure::Empty => (1, ""),
                OpenFailure::TooLarge => (2, ""),
                OpenFailure::NotCfb => (3, ""),
                OpenFailure::Truncated => (4, ""),
                OpenFailure::Corrupt(reason) => (5, reason),
            };
            let mut out = Vec::new();
            put_u32(&mut out, code);
            put_bytes(&mut out, reason.as_bytes());
            set_result(out);
            1
        }
    }
}

fn read_units(bytes: &[u8]) -> Vec<u16> {
    bytes
        .chunks_exact(2)
        .map(|p| u16::from_le_bytes([p[0], p[1]]))
        .collect()
}

/// Input: u32 name length in UTF-16 units, the units, then the file's bytes.
///
/// # Safety
/// `ptr`/`len` come from `alloc`.
#[no_mangle]
pub unsafe extern "C" fn ole_write_package(ptr: *const u8, len: usize) -> u32 {
    let bytes = input(ptr, len);
    let fail = || {
        set_result(Vec::new());
        1
    };
    if bytes.len() < 4 {
        return fail();
    }
    let n = u32::from_le_bytes([bytes[0], bytes[1], bytes[2], bytes[3]]) as usize;
    let Some(name) = bytes.get(4..4 + n * 2) else {
        return fail();
    };
    let out = write_package_object(&read_units(name), &bytes[4 + n * 2..]);
    {
        set_result(out);
        0
    }
}

/// Answer: u32 name length in UTF-16 units, the units, then the data; status 2 when none.
///
/// # Safety
/// `ptr`/`len` come from `alloc`.
#[no_mangle]
pub unsafe extern "C" fn ole_read_package(ptr: *const u8, len: usize, max_bytes: f64) -> u32 {
    let bytes = input(ptr, len);
    match read_package_object(bytes, max_bytes) {
        Some((name, stream, range)) => {
            let data = &stream[range];
            let mut out = Vec::with_capacity(4 + name.len() * 2 + data.len());
            put_u32(&mut out, name.len() as u32);
            for c in name {
                out.extend_from_slice(&c.to_le_bytes());
            }
            out.extend_from_slice(data);
            {
                set_result(out);
                0
            }
        }
        None => {
            set_result(Vec::new());
            2
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn package_objects_round_trip() {
        for size in [0usize, 1, 64, 4095, 4096, 70_000] {
            let data: Vec<u8> = (0..size).map(|i| (i * 7) as u8).collect();
            let name = units("Résumé.pdf");
            let written = write_package_object(&name, &data);
            let (read_name, stream, range) = read_package_object(&written, f64::INFINITY).unwrap();
            assert_eq!(read_name, name);
            assert_eq!(&stream[range], &data[..]);
            let streams = open_container(&written, f64::INFINITY).unwrap();
            // the producer streams start with U+0001 and are left out
            assert!(streams.is_empty());
        }
    }

    #[test]
    fn refuses_what_is_not_a_compound_file() {
        assert_eq!(open_container(&[], 1e9), Err(OpenFailure::Empty));
        assert_eq!(open_container(&[0; 600], 1e9), Err(OpenFailure::NotCfb));
        assert_eq!(
            open_container(&OLE2_MAGIC, 1e9),
            Err(OpenFailure::Truncated)
        );
        assert_eq!(open_container(&[0; 600], 10.0), Err(OpenFailure::TooLarge));
        let mut header = vec![0u8; 1024];
        header[..8].copy_from_slice(&OLE2_MAGIC);
        assert!(matches!(
            open_container(&header, 1e9),
            Err(OpenFailure::Corrupt(_))
        ));
    }

    #[test]
    fn stops_at_a_looping_sector_chain() {
        let data: Vec<u8> = (0..10_000).map(|i| i as u8).collect();
        let mut file = write_package_object(&units("a.bin"), &data);
        // point the last FAT entry of every chain back at its first sector
        let fat = 512;
        for k in 0..(file.len() / 512 - 1) {
            let at = fat + k * 4;
            if i32::from_le_bytes(file[at..at + 4].try_into().unwrap()) == -2 {
                file[at..at + 4].copy_from_slice(&(k as i32).to_le_bytes());
            }
        }
        let _ = open_container(&file, 1e9);
        let _ = read_package_object(&file, 1e9);
    }
}
