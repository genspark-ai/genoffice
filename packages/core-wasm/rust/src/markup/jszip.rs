//! Zip packages read the way JSZip 3.10 reads them (`JSZip.loadAsync` with
//! its default options), so the same archives open, the same ones are
//! refused, and every entry has the same name, flags and bytes.
//!
//! This follows `ZipEntries.load` and `ZipEntry` read for read, keeping their
//! arithmetic: integers are read through JavaScript's 32-bit shifts (a 4- or
//! 8-byte field is the signed 32-bit value of its low four bytes), offsets
//! are relative to the reader's `zero`, and a negative length moves the
//! reader back. Entry names are left as bytes: JSZip decodes them
//! differently under Node and in the browser, so the host does it.
//!
//! One deliberate difference: a zip64 end-of-central-directory record whose
//! extensible data JSZip would loop over forever (a field length that walks
//! the reader back) is refused instead.
//!
//! Inflating follows pako 1.0 under JSZip's `FlateWorker`: output reaches the
//! entry in 16 KiB chunks, and a stream that fails or stops short keeps only
//! the chunks completed before that.

use crate::prelude::*;
use zlib_rs::{Inflate, InflateFlush, Status};

/// JSZip throws while loading: the archive cannot be read.
#[derive(Debug, PartialEq, Eq)]
pub struct Unreadable;

type R<T> = Result<T, Unreadable>;

const LOCAL_FILE_HEADER: [u8; 4] = *b"PK\x03\x04";
const CENTRAL_FILE_HEADER: [u8; 4] = *b"PK\x01\x02";
const CENTRAL_DIRECTORY_END: [u8; 4] = *b"PK\x05\x06";
const ZIP64_LOCATOR: [u8; 4] = *b"PK\x06\x07";
const ZIP64_END: [u8; 4] = *b"PK\x06\x06";
const MAX_16: i64 = 0xffff;
const MAX_32: i64 = 0xffff_ffff;

/// `DataReader` over a Uint8Array.
struct Reader<'a> {
    data: &'a [u8],
    index: i64,
    zero: i64,
}

impl<'a> Reader<'a> {
    fn new(data: &'a [u8]) -> Self {
        Reader {
            data,
            index: 0,
            zero: 0,
        }
    }

    fn len(&self) -> i64 {
        self.data.len() as i64
    }

    fn check_index(&self, new_index: i64) -> R<()> {
        if self.len() < self.zero + new_index || new_index < 0 {
            return Err(Unreadable);
        }
        Ok(())
    }

    fn set_index(&mut self, new_index: i64) -> R<()> {
        self.check_index(new_index)?;
        self.index = new_index;
        Ok(())
    }

    fn skip(&mut self, n: i64) -> R<()> {
        self.set_index(self.index + n)
    }

    /// `(result << 8) + byte`, from the last byte to the first
    fn read_int(&mut self, size: i64) -> R<i64> {
        self.check_index(self.index + size)?;
        let mut result: i64 = 0;
        let mut i = self.index + size - 1;
        while i >= self.index {
            let byte = self.data[(self.zero + i) as usize] as i64;
            result = ((result as i32).wrapping_shl(8)) as i64 + byte;
            i -= 1;
        }
        self.index += size;
        Ok(result)
    }

    /// `readData`: the absolute range of the bytes read (empty for a
    /// negative size, which still moves the reader)
    fn read_data(&mut self, size: i64) -> R<(usize, usize)> {
        self.check_index(self.index + size)?;
        let start = self.zero + self.index;
        let range = if size <= 0 {
            (start as usize, start as usize)
        } else {
            (start as usize, (start + size) as usize)
        };
        self.index += size;
        Ok(range)
    }

    fn bytes(&self, range: (usize, usize)) -> &'a [u8] {
        &self.data[range.0..range.1]
    }

    fn read_and_check_signature(&mut self, sig: [u8; 4]) -> R<bool> {
        let range = self.read_data(4)?;
        Ok(self.bytes(range) == sig)
    }

    fn check_signature(&mut self, sig: [u8; 4]) -> R<()> {
        if !self.read_and_check_signature(sig)? {
            return Err(Unreadable);
        }
        Ok(())
    }

    fn last_index_of_signature(&self, sig: [u8; 4]) -> i64 {
        let mut i = self.len() - 4;
        while i >= 0 {
            let at = i as usize;
            if self.data[at..at + 4] == sig {
                return i - self.zero;
            }
            i -= 1;
        }
        -1
    }

    fn is_signature(&mut self, asked: i64, sig: [u8; 4]) -> R<bool> {
        let current = self.index;
        self.set_index(asked)?;
        let range = self.read_data(4)?;
        let result = self.bytes(range) == sig;
        self.set_index(current)?;
        Ok(result)
    }
}

/// JSZip's `crc32`: 0 for no bytes, else the signed 32-bit CRC.
fn crc32(bytes: &[u8]) -> i64 {
    if bytes.is_empty() {
        return 0;
    }
    let mut c: u32 = 0xffff_ffff;
    for &b in bytes {
        c ^= b as u32;
        for _ in 0..8 {
            c = if c & 1 != 0 {
                0xedb8_8320 ^ (c >> 1)
            } else {
                c >> 1
            };
        }
    }
    (!c) as i32 as i64
}

/// One entry as `addFiles` sees it.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Entry {
    /// the bytes JSZip decodes as the name: the Info-ZIP Unicode path when
    /// it applies, else the local header's name (absolute range)
    pub name: (usize, usize),
    pub version_made_by: i64,
    pub external_attributes: i64,
    pub uncompressed_size: i64,
    /// 0 stored, 8 deflated
    pub method: u32,
    /// the compressed bytes (absolute range)
    pub data: (usize, usize),
}

struct Central {
    version_made_by: i64,
    bit_flag: i64,
    method: (usize, usize),
    compressed_size: i64,
    uncompressed_size: i64,
    external_attributes: i64,
    local_header_offset: i64,
    extra_7075: Option<((usize, usize), i64)>,
    extra_6375: Option<((usize, usize), i64)>,
    comment: (usize, usize),
}

fn read_end_of_central(r: &mut Reader) -> R<(i64, i64)> {
    let offset = r.last_index_of_signature(CENTRAL_DIRECTORY_END);
    if offset < 0 {
        // either message JSZip gives, the archive is refused
        return Err(Unreadable);
    }
    r.set_index(offset)?;
    let end_of_central_offset = offset;
    r.check_signature(CENTRAL_DIRECTORY_END)?;
    let disk_number = r.read_int(2)?;
    let disk_with_central_start = r.read_int(2)?;
    let records_on_disk = r.read_int(2)?;
    let records = r.read_int(2)?;
    let mut central_size = r.read_int(4)?;
    let mut central_offset = r.read_int(4)?;
    let comment_length = r.read_int(2)?;
    r.read_data(comment_length)?;
    let mut records = records;
    let mut zip64 = false;
    let mut zip64_end_size = 0;
    if disk_number == MAX_16
        || disk_with_central_start == MAX_16
        || records_on_disk == MAX_16
        || records == MAX_16
        || central_size == MAX_32
        || central_offset == MAX_32
    {
        zip64 = true;
        let offset = r.last_index_of_signature(ZIP64_LOCATOR);
        if offset < 0 {
            return Err(Unreadable);
        }
        r.set_index(offset)?;
        r.check_signature(ZIP64_LOCATOR)?;
        r.read_int(4)?;
        let mut relative = r.read_int(8)?;
        let disks = r.read_int(4)?;
        if disks > 1 {
            return Err(Unreadable);
        }
        if !r.is_signature(relative, ZIP64_END)? {
            relative = r.last_index_of_signature(ZIP64_END);
            if relative < 0 {
                return Err(Unreadable);
            }
        }
        r.set_index(relative)?;
        r.check_signature(ZIP64_END)?;
        zip64_end_size = r.read_int(8)?;
        r.skip(4)?;
        r.read_int(4)?;
        r.read_int(4)?;
        r.read_int(8)?;
        records = r.read_int(8)?;
        central_size = r.read_int(8)?;
        central_offset = r.read_int(8)?;
        // `while (index < extraDataSize)` never advances `index`: it reads
        // until the reader throws, or forever when a field walks it back
        if zip64_end_size - 44 > 0 {
            let mut steps: usize = 0;
            loop {
                r.read_int(2)?;
                let length = r.read_int(4)?;
                r.read_data(length)?;
                steps += 1;
                if steps > r.data.len() + 2 {
                    return Err(Unreadable);
                }
            }
        }
    }
    let mut expected = central_offset + central_size;
    if zip64 {
        expected += 20;
        expected += 12 + zip64_end_size;
    }
    let extra_bytes = end_of_central_offset - expected;
    if extra_bytes > 0 {
        if !r.is_signature(end_of_central_offset, CENTRAL_FILE_HEADER)? {
            r.zero = extra_bytes;
        }
    } else if extra_bytes < 0 {
        return Err(Unreadable);
    }
    Ok((central_offset, records))
}

fn read_central_part(r: &mut Reader) -> R<Central> {
    let version_made_by = r.read_int(2)?;
    r.skip(2)?;
    let bit_flag = r.read_int(2)?;
    let method = r.read_data(2)?;
    r.read_int(4)?; // date
    r.read_int(4)?; // crc32
    let compressed_size = r.read_int(4)?;
    let uncompressed_size = r.read_int(4)?;
    let name_length = r.read_int(2)?;
    let extra_length = r.read_int(2)?;
    let comment_length = r.read_int(2)?;
    r.read_int(2)?; // disk number start
    r.read_int(2)?; // internal attributes
    let external_attributes = r.read_int(4)?;
    let local_header_offset = r.read_int(4)?;
    if bit_flag & 1 == 1 {
        return Err(Unreadable);
    }
    r.skip(name_length)?;
    // readExtraFields: a later field with the same id replaces an earlier one
    let end = r.index + extra_length;
    let mut extra_7075 = None;
    let mut extra_6375 = None;
    while r.index + 4 < end {
        let id = r.read_int(2)?;
        let length = r.read_int(2)?;
        let value = r.read_data(length)?;
        if id == 0x7075 {
            extra_7075 = Some((value, length));
        } else if id == 0x6375 {
            extra_6375 = Some((value, length));
        }
    }
    r.set_index(end)?;
    // parseZIP64ExtraField compares the signed sizes with 0xFFFFFFFF: never equal
    let comment = r.read_data(comment_length)?;
    Ok(Central {
        version_made_by,
        bit_flag,
        method,
        compressed_size,
        uncompressed_size,
        external_attributes,
        local_header_offset,
        extra_7075,
        extra_6375,
        comment,
    })
}

/// `findExtraFieldUnicodePath` / `...Comment`: the Unicode text's range, or
/// None when the field is absent, of another version or out of date.
fn unicode_extra(
    data: &[u8],
    field: Option<((usize, usize), i64)>,
    original: &[u8],
) -> R<Option<(usize, usize)>> {
    let Some((value, length)) = field else {
        return Ok(None);
    };
    let mut r = Reader::new(&data[value.0..value.1]);
    if r.read_int(1)? != 1 {
        return Ok(None);
    }
    if crc32(original) != r.read_int(4)? {
        return Ok(None);
    }
    let (a, b) = r.read_data(length - 5)?;
    Ok(Some((value.0 + a, value.0 + b)))
}

/// `ZipEntries.load`: every entry in central-directory order.
pub fn entries(data: &[u8]) -> R<Vec<Entry>> {
    let mut r = Reader::new(data);
    let (central_offset, records) = read_end_of_central(&mut r)?;
    r.set_index(central_offset)?;
    let mut centrals = Vec::new();
    while r.read_and_check_signature(CENTRAL_FILE_HEADER)? {
        centrals.push(read_central_part(&mut r)?);
    }
    if records != centrals.len() as i64 && records != 0 && centrals.is_empty() {
        return Err(Unreadable);
    }
    let mut out = Vec::with_capacity(centrals.len());
    for c in &centrals {
        r.set_index(c.local_header_offset)?;
        r.check_signature(LOCAL_FILE_HEADER)?;
        r.skip(22)?;
        let name_length = r.read_int(2)?;
        let extra_length = r.read_int(2)?;
        let name = r.read_data(name_length)?;
        r.skip(extra_length)?;
        if c.compressed_size == -1 || c.uncompressed_size == -1 {
            return Err(Unreadable);
        }
        let method = match r.bytes(c.method) {
            [0, 0] => 0,
            [8, 0] => 8,
            _ => return Err(Unreadable),
        };
        let data_range = r.read_data(c.compressed_size)?;
        // handleUTF8
        let mut name_bytes = name;
        if c.bit_flag & 0x0800 != 0x0800 {
            if let Some(path) = unicode_extra(data, c.extra_7075, r.bytes(name))? {
                name_bytes = path;
            }
            unicode_extra(data, c.extra_6375, r.bytes(c.comment))?;
        }
        out.push(Entry {
            name: name_bytes,
            version_made_by: c.version_made_by,
            external_attributes: c.external_attributes,
            uncompressed_size: c.uncompressed_size,
            method,
            data: data_range,
        });
    }
    Ok(out)
}

/// pako's output chunk
pub const CHUNK: usize = 16 * 1024;

pub enum Inflated {
    Data(Vec<u8>),
    /// more than `cap` bytes reach the entry
    Over,
}

/// A deflate-raw stream as JSZip hands it on: everything up to the end of
/// the stream, or, when it fails or stops short, the whole 16 KiB chunks
/// inflated before that. `Over` when that is more than `cap` bytes.
pub fn inflate(raw: &[u8], cap: u64) -> Inflated {
    let mut z = Inflate::new(false, 15);
    let mut out: Vec<u8> = Vec::with_capacity(raw.len().saturating_mul(4).clamp(CHUNK, 1 << 24));
    let floor = |n: usize| n - n % CHUNK;
    loop {
        let in_pos = z.total_in() as usize;
        let before = z.total_out();
        let room = out.spare_capacity_mut();
        let room_len = room.len();
        let status = z.decompress_uninit(&raw[in_pos..], room, InflateFlush::NoFlush);
        let wrote = (z.total_out() - before) as usize;
        // SAFETY: the inflater initialised `wrote` bytes past the length
        unsafe { out.set_len(out.len() + wrote) };
        if floor(out.len()) as u64 > cap {
            return Inflated::Over;
        }
        let done = match status {
            Ok(Status::StreamEnd) => {
                if out.len() as u64 > cap {
                    return Inflated::Over;
                }
                return Inflated::Data(out);
            }
            Ok(_) if wrote == room_len => false,
            Ok(_) => {
                z.total_in() as usize == raw.len()
                    || (wrote == 0 && z.total_in() as usize == in_pos)
            }
            Err(_) => true,
        };
        if done {
            let keep = floor(out.len());
            out.truncate(keep);
            return Inflated::Data(out);
        }
        let grown = out.len().saturating_mul(2).max(64 * 1024);
        out.reserve_exact(grown - out.len());
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn crc_is_signed() {
        assert_eq!(crc32(b"a"), 0xe8b7be43u32 as i32 as i64);
        assert_eq!(crc32(b""), 0);
    }

    #[test]
    fn refuses_garbage() {
        assert_eq!(entries(b"hello").err(), Some(Unreadable));
        assert_eq!(entries(b"").err(), Some(Unreadable));
    }

    #[test]
    fn truncated_stream_keeps_whole_chunks() {
        // stored block of 40000 bytes, truncated
        let mut raw = vec![0u8];
        let n: u16 = 40000;
        raw.extend_from_slice(&n.to_le_bytes());
        raw.extend_from_slice(&(!n).to_le_bytes());
        raw.extend(core::iter::repeat_n(7u8, 33000));
        match inflate(&raw, 1 << 26) {
            Inflated::Data(d) => assert_eq!(d.len(), 32768),
            Inflated::Over => panic!(),
        }
    }
}
