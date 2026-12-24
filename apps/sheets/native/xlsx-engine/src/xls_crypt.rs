//! Legacy .xls encryption (MS-XLS 2.2.10, MS-OFFCRYPTO 2.3.5 to 2.3.7): XOR
//! obfuscation, RC4, and RC4 CryptoAPI over the workbook stream.
//!
//! Excel encrypts a workbook that is only protected (structure, sheets, or a
//! write reservation) with a fixed password of its own, so the file opens
//! without asking anyone for one. Such a stream is decrypted here; a stream
//! encrypted with a password someone chose stays locked.

/// The password Excel uses when the user gave none.
pub(crate) const DEFAULT_PASSWORD: &str = "VelvetSweatshop";

const FILEPASS: u16 = 0x002F;
const BOUNDSHEET: u16 = 0x0085;
const EOF: u16 = 0x000A;
/// An id no reader acts on: a decrypted stream keeps its FILEPASS bytes under
/// it, so every stream position after it stays where BOUNDSHEET says it is.
const SPENT_FILEPASS: u16 = 0x0FFF;
const RC4_BLOCK: usize = 1024;

#[derive(Debug, PartialEq, Eq)]
pub(crate) enum Unlock {
    /// No FILEPASS record: the stream was never encrypted.
    Plain,
    /// Decrypted in place.
    Unlocked,
    /// Encrypted with another password, or with a scheme not read here.
    Locked,
}

pub(crate) fn unlock(data: &mut [u8]) -> Unlock {
    unlock_with(data, DEFAULT_PASSWORD)
}

pub(crate) fn unlock_with(data: &mut [u8], password: &str) -> Unlock {
    let Some(at) = find_filepass(data) else {
        return Unlock::Plain;
    };
    let end = at + 4 + u16::from_le_bytes([data[at + 2], data[at + 3]]) as usize;
    let Some(cipher) = data
        .get(at + 4..end)
        .and_then(|filepass| Cipher::open(filepass, password))
    else {
        return Unlock::Locked;
    };
    cipher.apply(data, end, Direction::Decrypt);
    data[at..at + 2].copy_from_slice(&SPENT_FILEPASS.to_le_bytes());
    Unlock::Unlocked
}

/// Whether the stream these bytes open carries a FILEPASS record. It sits
/// among the first records, so a prefix of the stream answers.
pub(crate) fn has_filepass(prefix: &[u8]) -> bool {
    find_filepass(prefix).is_some()
}

/// Position of the FILEPASS record in the globals substream, which opens the
/// stream.
fn find_filepass(data: &[u8]) -> Option<usize> {
    let mut pos = 0usize;
    while pos + 4 <= data.len() {
        let id = u16::from_le_bytes([data[pos], data[pos + 1]]);
        let len = u16::from_le_bytes([data[pos + 2], data[pos + 3]]) as usize;
        if pos == 0 && !is_bof(id) {
            return None;
        }
        match id {
            FILEPASS => return Some(pos),
            EOF => return None,
            _ => pos += 4 + len,
        }
    }
    None
}

fn is_bof(id: u16) -> bool {
    matches!(id, 0x0809 | 0x0409 | 0x0209 | 0x0009)
}

/// Records that are stored in the clear inside an encrypted stream.
fn stays_plain(id: u16) -> bool {
    is_bof(id) || matches!(id, FILEPASS | 0x00E1 | 0x0138 | 0x0194 | 0x0195 | 0x0196)
}

#[derive(Clone, Copy, PartialEq, Eq)]
pub(crate) enum Direction {
    Decrypt,
    #[cfg_attr(not(test), allow(dead_code))]
    Encrypt,
}

pub(crate) enum Cipher {
    Xor([u8; 16]),
    Rc4(Rc4Key),
}

pub(crate) enum Rc4Key {
    /// MD5 of the password and salt, truncated to 40 bits.
    Standard([u8; 5]),
    /// SHA-1 of the salt and password, with the key length in bytes.
    CryptoApi([u8; 20], usize),
}

impl Rc4Key {
    fn block(&self, block: u32) -> Rc4 {
        match self {
            Rc4Key::Standard(base) => {
                let mut input = base.to_vec();
                input.extend_from_slice(&block.to_le_bytes());
                Rc4::new(&md5(&input))
            }
            Rc4Key::CryptoApi(base, key_len) => {
                let mut input = base.to_vec();
                input.extend_from_slice(&block.to_le_bytes());
                let hash = sha1(&input);
                let mut key = hash[..*key_len].to_vec();
                if *key_len == 5 {
                    key.resize(16, 0);
                }
                Rc4::new(&key)
            }
        }
    }
}

fn utf16le(text: &str) -> Vec<u8> {
    text.encode_utf16().flat_map(u16::to_le_bytes).collect()
}

pub(crate) fn standard_rc4_key(password: &str, salt: &[u8]) -> Rc4Key {
    let password_hash = md5(&utf16le(password));
    let mut input = Vec::with_capacity(16 * 21);
    for _ in 0..16 {
        input.extend_from_slice(&password_hash[..5]);
        input.extend_from_slice(salt);
    }
    let hash = md5(&input);
    Rc4Key::Standard([hash[0], hash[1], hash[2], hash[3], hash[4]])
}

pub(crate) fn crypto_api_rc4_key(password: &str, salt: &[u8], key_bits: u32) -> Option<Rc4Key> {
    let key_bits = if key_bits == 0 { 40 } else { key_bits };
    if key_bits % 8 != 0 || !(40..=128).contains(&key_bits) {
        return None;
    }
    let mut input = salt.to_vec();
    input.extend_from_slice(&utf16le(password));
    Some(Rc4Key::CryptoApi(sha1(&input), key_bits as usize / 8))
}

fn u16_at(bytes: &[u8], at: usize) -> Option<u16> {
    Some(u16::from_le_bytes(bytes.get(at..at + 2)?.try_into().ok()?))
}

fn u32_at(bytes: &[u8], at: usize) -> Option<u32> {
    Some(u32::from_le_bytes(bytes.get(at..at + 4)?.try_into().ok()?))
}

impl Cipher {
    /// The cipher a FILEPASS payload describes, when `password` is the one it
    /// was written with.
    fn open(filepass: &[u8], password: &str) -> Option<Cipher> {
        // BIFF5 has no scheme field: the payload is the XOR key and verifier.
        let xor = match filepass.len() {
            4 => Some(0),
            _ if u16_at(filepass, 0)? == 0 => Some(2),
            _ => None,
        };
        if let Some(at) = xor {
            let (key, verifier) = (u16_at(filepass, at)?, u16_at(filepass, at + 2)?);
            let bytes = xor_password_bytes(password)?;
            return (xor_key(&bytes) == key && xor_verifier(&bytes) == verifier)
                .then(|| Cipher::Xor(xor_array(&bytes, key)));
        }
        if u16_at(filepass, 0)? != 1 {
            return None;
        }
        let (major, minor) = (u16_at(filepass, 2)?, u16_at(filepass, 4)?);
        if (major, minor) == (1, 1) {
            let salt = filepass.get(6..22)?;
            let key = standard_rc4_key(password, salt);
            let mut check = filepass.get(22..54)?.to_vec();
            key.block(0).apply(&mut check);
            return (md5(&check[..16])[..] == check[16..]).then_some(Cipher::Rc4(key));
        }
        if !(2..=4).contains(&major) || minor != 2 {
            return None;
        }
        let header_size = u32_at(filepass, 10)? as usize;
        let header = filepass.get(14..14usize.checked_add(header_size)?)?;
        const CALG_RC4: u32 = 0x6801;
        if u32_at(header, 8)? != CALG_RC4 {
            return None;
        }
        let verifier = &filepass[14 + header_size..];
        let salt_size = u32_at(verifier, 0)? as usize;
        let salt = verifier.get(4..4usize.checked_add(salt_size)?)?;
        let rest = &verifier[4 + salt_size..];
        let hash_size = u32_at(rest, 16)? as usize;
        if hash_size != 20 {
            return None;
        }
        let key = crypto_api_rc4_key(password, salt, u32_at(header, 16)?)?;
        let mut check = rest.get(..16)?.to_vec();
        check.extend_from_slice(rest.get(20..40)?);
        key.block(0).apply(&mut check);
        (sha1(&check[..16])[..] == check[16..]).then_some(Cipher::Rc4(key))
    }

    /// Runs the cipher over every record from `start` on. Record headers and
    /// a few whole records stay in the clear, yet the cipher position follows
    /// the stream position through them.
    pub(crate) fn apply(&self, data: &mut [u8], start: usize, direction: Direction) {
        let mut rc4 = match self {
            Cipher::Rc4(key) => Some(Rc4Position::new(key)),
            Cipher::Xor(_) => None,
        };
        let mut pos = start;
        while pos + 4 <= data.len() {
            let id = u16::from_le_bytes([data[pos], data[pos + 1]]);
            let len = u16::from_le_bytes([data[pos + 2], data[pos + 3]]) as usize;
            let body = pos + 4;
            let end = body + len;
            if end > data.len() {
                break;
            }
            pos = end;
            if stays_plain(id) {
                continue;
            }
            // the sheet's stream position leads BOUNDSHEET, in the clear
            let from = if id == BOUNDSHEET {
                (body + 4).min(end)
            } else {
                body
            };
            match (self, &mut rc4) {
                (Cipher::Xor(array), _) => {
                    for at in from..end {
                        let key = array[(at + len) % 16];
                        data[at] = match direction {
                            Direction::Decrypt => (data[at] ^ key).rotate_right(5),
                            Direction::Encrypt => data[at].rotate_left(5) ^ key,
                        };
                    }
                }
                (Cipher::Rc4(_), Some(rc4)) => rc4.apply(from, &mut data[from..end]),
                (Cipher::Rc4(_), None) => {}
            }
        }
    }
}

/// An RC4 keystream addressed by stream position: the key changes every
/// 1024 bytes of the stream.
struct Rc4Position<'a> {
    key: &'a Rc4Key,
    rc4: Rc4,
    block: usize,
    offset: usize,
}

impl<'a> Rc4Position<'a> {
    fn new(key: &'a Rc4Key) -> Self {
        Self {
            key,
            rc4: key.block(0),
            block: 0,
            offset: 0,
        }
    }

    fn apply(&mut self, at: usize, mut bytes: &mut [u8]) {
        let mut at = at;
        while !bytes.is_empty() {
            let (block, offset) = (at / RC4_BLOCK, at % RC4_BLOCK);
            if block != self.block || offset < self.offset {
                self.rc4 = self.key.block(block as u32);
                self.block = block;
                self.offset = 0;
            }
            self.rc4.skip(offset - self.offset);
            let take = bytes.len().min(RC4_BLOCK - offset);
            let (head, tail) = bytes.split_at_mut(take);
            self.rc4.apply(head);
            self.offset = offset + take;
            at += take;
            bytes = tail;
        }
    }
}

struct Rc4 {
    state: [u8; 256],
    i: u8,
    j: u8,
}

impl Rc4 {
    fn new(key: &[u8]) -> Self {
        let mut state = [0u8; 256];
        for (index, slot) in state.iter_mut().enumerate() {
            *slot = index as u8;
        }
        let mut j = 0u8;
        for i in 0..256 {
            j = j.wrapping_add(state[i]).wrapping_add(key[i % key.len()]);
            state.swap(i, j as usize);
        }
        Self { state, i: 0, j: 0 }
    }

    fn next(&mut self) -> u8 {
        self.i = self.i.wrapping_add(1);
        self.j = self.j.wrapping_add(self.state[self.i as usize]);
        self.state.swap(self.i as usize, self.j as usize);
        let sum = self.state[self.i as usize].wrapping_add(self.state[self.j as usize]);
        self.state[sum as usize]
    }

    fn skip(&mut self, count: usize) {
        for _ in 0..count {
            self.next();
        }
    }

    fn apply(&mut self, bytes: &mut [u8]) {
        for byte in bytes {
            *byte ^= self.next();
        }
    }
}

/// XOR obfuscation takes the password as at most 15 single-byte characters.
fn xor_password_bytes(password: &str) -> Option<Vec<u8>> {
    (password.is_ascii() && !password.is_empty() && password.len() <= 15)
        .then(|| password.as_bytes().to_vec())
}

fn xor_verifier(password: &[u8]) -> u16 {
    let mut verifier = 0u16;
    let length = [password.len() as u8];
    for &byte in length.iter().chain(password).rev() {
        let carry = (verifier >> 14) & 1;
        verifier = (carry | ((verifier << 1) & 0x7FFF)) ^ u16::from(byte);
    }
    verifier ^ 0xCE4B
}

fn xor_key(password: &[u8]) -> u16 {
    const INITIAL: [u16; 15] = [
        0xE1F0, 0x1D0F, 0xCC9C, 0x84C0, 0x110C, 0x0E10, 0xF1CE, 0x313E, 0x1872, 0xE139, 0xD40F,
        0x84F9, 0x280C, 0xA96A, 0x4EC3,
    ];
    // Seven doublings in GF(2^16) per password character, last character
    // first; the eighth doubling of each run is skipped.
    let mut matrix = [0u16; 105];
    let mut term = 0x1021u16;
    for row in matrix.chunks_exact_mut(7).rev() {
        for slot in row {
            *slot = term;
            term = xor_double(term);
        }
        term = xor_double(term);
    }
    let mut key = INITIAL[password.len() - 1];
    let mut element = matrix.len();
    for &byte in password.iter().rev() {
        for bit in (0..7).rev() {
            element -= 1;
            if byte & (1 << bit) != 0 {
                key ^= matrix[element];
            }
        }
    }
    key
}

fn xor_double(term: u16) -> u16 {
    (term << 1) ^ if term & 0x8000 != 0 { 0x1021 } else { 0 }
}

fn xor_array(password: &[u8], key: u16) -> [u8; 16] {
    const PAD: [u8; 15] = [
        0xBB, 0xFF, 0xFF, 0xBA, 0xFF, 0xFF, 0xB9, 0x80, 0x00, 0xBE, 0x0F, 0x00, 0xBF, 0x0F, 0x00,
    ];
    let [low, high] = key.to_le_bytes();
    let mut array = [0u8; 16];
    for (index, slot) in array.iter_mut().enumerate() {
        let plain = match password.get(index) {
            Some(&byte) => byte,
            None => PAD[index - password.len()],
        };
        *slot = (plain ^ if index % 2 == 0 { low } else { high }).rotate_right(1);
    }
    array
}

pub(crate) fn md5(input: &[u8]) -> [u8; 16] {
    const SHIFTS: [u32; 16] = [7, 12, 17, 22, 5, 9, 14, 20, 4, 11, 16, 23, 6, 10, 15, 21];
    const SINES: [u32; 64] = [
        0xd76aa478, 0xe8c7b756, 0x242070db, 0xc1bdceee, 0xf57c0faf, 0x4787c62a, 0xa8304613,
        0xfd469501, 0x698098d8, 0x8b44f7af, 0xffff5bb1, 0x895cd7be, 0x6b901122, 0xfd987193,
        0xa679438e, 0x49b40821, 0xf61e2562, 0xc040b340, 0x265e5a51, 0xe9b6c7aa, 0xd62f105d,
        0x02441453, 0xd8a1e681, 0xe7d3fbc8, 0x21e1cde6, 0xc33707d6, 0xf4d50d87, 0x455a14ed,
        0xa9e3e905, 0xfcefa3f8, 0x676f02d9, 0x8d2a4c8a, 0xfffa3942, 0x8771f681, 0x6d9d6122,
        0xfde5380c, 0xa4beea44, 0x4bdecfa9, 0xf6bb4b60, 0xbebfbc70, 0x289b7ec6, 0xeaa127fa,
        0xd4ef3085, 0x04881d05, 0xd9d4d039, 0xe6db99e5, 0x1fa27cf8, 0xc4ac5665, 0xf4292244,
        0x432aff97, 0xab9423a7, 0xfc93a039, 0x655b59c3, 0x8f0ccc92, 0xffeff47d, 0x85845dd1,
        0x6fa87e4f, 0xfe2ce6e0, 0xa3014314, 0x4e0811a1, 0xf7537e82, 0xbd3af235, 0x2ad7d2bb,
        0xeb86d391,
    ];
    let mut state: [u32; 4] = [0x67452301, 0xefcdab89, 0x98badcfe, 0x10325476];
    for chunk in padded(input, false).chunks_exact(64) {
        let mut words = [0u32; 16];
        for (word, bytes) in words.iter_mut().zip(chunk.chunks_exact(4)) {
            *word = u32::from_le_bytes([bytes[0], bytes[1], bytes[2], bytes[3]]);
        }
        let [mut a, mut b, mut c, mut d] = state;
        for round in 0..64 {
            let (mix, word) = match round / 16 {
                0 => ((b & c) | (!b & d), round),
                1 => ((d & b) | (!d & c), (5 * round + 1) % 16),
                2 => (b ^ c ^ d, (3 * round + 5) % 16),
                _ => (c ^ (b | !d), (7 * round) % 16),
            };
            let sum = a
                .wrapping_add(mix)
                .wrapping_add(SINES[round])
                .wrapping_add(words[word]);
            a = d;
            d = c;
            c = b;
            b = b.wrapping_add(sum.rotate_left(SHIFTS[round / 16 * 4 + round % 4]));
        }
        for (slot, value) in state.iter_mut().zip([a, b, c, d]) {
            *slot = slot.wrapping_add(value);
        }
    }
    let mut out = [0u8; 16];
    for (bytes, word) in out.chunks_exact_mut(4).zip(state) {
        bytes.copy_from_slice(&word.to_le_bytes());
    }
    out
}

pub(crate) fn sha1(input: &[u8]) -> [u8; 20] {
    let mut state: [u32; 5] = [0x67452301, 0xEFCDAB89, 0x98BADCFE, 0x10325476, 0xC3D2E1F0];
    for chunk in padded(input, true).chunks_exact(64) {
        let mut words = [0u32; 80];
        for (word, bytes) in words.iter_mut().zip(chunk.chunks_exact(4)) {
            *word = u32::from_be_bytes([bytes[0], bytes[1], bytes[2], bytes[3]]);
        }
        for index in 16..80 {
            words[index] =
                (words[index - 3] ^ words[index - 8] ^ words[index - 14] ^ words[index - 16])
                    .rotate_left(1);
        }
        let [mut a, mut b, mut c, mut d, mut e] = state;
        for (round, word) in words.iter().enumerate() {
            let (mix, constant) = match round / 20 {
                0 => ((b & c) | (!b & d), 0x5A827999),
                1 => (b ^ c ^ d, 0x6ED9EBA1),
                2 => ((b & c) | (b & d) | (c & d), 0x8F1BBCDC),
                _ => (b ^ c ^ d, 0xCA62C1D6u32),
            };
            let sum = a
                .rotate_left(5)
                .wrapping_add(mix)
                .wrapping_add(e)
                .wrapping_add(constant)
                .wrapping_add(*word);
            e = d;
            d = c;
            c = b.rotate_left(30);
            b = a;
            a = sum;
        }
        for (slot, value) in state.iter_mut().zip([a, b, c, d, e]) {
            *slot = slot.wrapping_add(value);
        }
    }
    let mut out = [0u8; 20];
    for (bytes, word) in out.chunks_exact_mut(4).zip(state) {
        bytes.copy_from_slice(&word.to_be_bytes());
    }
    out
}

/// The message with the hash padding both digests share: a 0x80 byte, zeros
/// to 56 mod 64, then the bit length.
fn padded(input: &[u8], big_endian: bool) -> Vec<u8> {
    let mut message = input.to_vec();
    message.push(0x80);
    while message.len() % 64 != 56 {
        message.push(0);
    }
    let bits = (input.len() as u64).wrapping_mul(8);
    message.extend_from_slice(&if big_endian {
        bits.to_be_bytes()
    } else {
        bits.to_le_bytes()
    });
    message
}

#[cfg(test)]
pub(crate) mod testing {
    use super::*;

    #[derive(Clone, Copy, Debug)]
    pub(crate) enum Scheme {
        Xor,
        Rc4,
        CryptoApi(u32),
    }

    const SALT: [u8; 16] = *b"0123456789abcdef";
    const VERIFIER: [u8; 16] = *b"fedcba9876543210";

    fn filepass(scheme: Scheme, password: &str) -> (Vec<u8>, Cipher) {
        match scheme {
            Scheme::Xor => {
                let bytes = xor_password_bytes(password).unwrap();
                let key = xor_key(&bytes);
                let mut payload = vec![0, 0];
                payload.extend_from_slice(&key.to_le_bytes());
                payload.extend_from_slice(&xor_verifier(&bytes).to_le_bytes());
                (payload, Cipher::Xor(xor_array(&bytes, key)))
            }
            Scheme::Rc4 => {
                let key = standard_rc4_key(password, &SALT);
                let mut check = VERIFIER.to_vec();
                check.extend_from_slice(&md5(&VERIFIER));
                key.block(0).apply(&mut check);
                let mut payload = vec![1, 0, 1, 0, 1, 0];
                payload.extend_from_slice(&SALT);
                payload.extend_from_slice(&check);
                (payload, Cipher::Rc4(key))
            }
            Scheme::CryptoApi(key_bits) => {
                let key = crypto_api_rc4_key(password, &SALT, key_bits).unwrap();
                let mut check = VERIFIER.to_vec();
                check.extend_from_slice(&sha1(&VERIFIER));
                key.block(0).apply(&mut check);
                let mut header = Vec::new();
                for field in [0x04, 0, 0x6801, 0x8004, key_bits, 1, 0, 0] {
                    header.extend_from_slice(&u32::to_le_bytes(field));
                }
                header.extend_from_slice(&utf16le("RC4\0"));
                let mut payload = vec![1, 0, 2, 0, 2, 0];
                payload.extend_from_slice(&0x04u32.to_le_bytes());
                payload.extend_from_slice(&(header.len() as u32).to_le_bytes());
                payload.extend_from_slice(&header);
                payload.extend_from_slice(&16u32.to_le_bytes());
                payload.extend_from_slice(&SALT);
                payload.extend_from_slice(&check[..16]);
                payload.extend_from_slice(&20u32.to_le_bytes());
                payload.extend_from_slice(&check[16..]);
                (payload, Cipher::Rc4(key))
            }
        }
    }

    /// Encrypts a plain workbook stream the way Excel does: FILEPASS goes in
    /// after the first BOF, and every BOUNDSHEET position moves with it.
    pub(crate) fn lock(plain: &[u8], scheme: Scheme, password: &str) -> Vec<u8> {
        let (payload, cipher) = filepass(scheme, password);
        let bof_end = 4 + u16::from_le_bytes([plain[2], plain[3]]) as usize;
        let mut data = plain[..bof_end].to_vec();
        data.extend_from_slice(&FILEPASS.to_le_bytes());
        data.extend_from_slice(&(payload.len() as u16).to_le_bytes());
        data.extend_from_slice(&payload);
        let start = data.len();
        let shift = (start - bof_end) as u32;
        data.extend_from_slice(&plain[bof_end..]);
        let mut pos = start;
        while pos + 4 <= data.len() {
            let id = u16::from_le_bytes([data[pos], data[pos + 1]]);
            let len = u16::from_le_bytes([data[pos + 2], data[pos + 3]]) as usize;
            if id == BOUNDSHEET {
                let field = &mut data[pos + 4..pos + 8];
                let moved = u32::from_le_bytes(field.try_into().unwrap()) + shift;
                field.copy_from_slice(&moved.to_le_bytes());
            }
            pos += 4 + len;
        }
        cipher.apply(&mut data, start, Direction::Encrypt);
        data
    }
}

#[cfg(test)]
mod tests {
    use super::testing::{Scheme, lock};
    use super::*;

    fn hex(bytes: &[u8]) -> String {
        bytes.iter().map(|byte| format!("{byte:02x}")).collect()
    }

    fn unhex(text: &str) -> Vec<u8> {
        (0..text.len())
            .step_by(2)
            .map(|at| u8::from_str_radix(&text[at..at + 2], 16).unwrap())
            .collect()
    }

    #[test]
    fn md5_matches_the_rfc_1321_vectors() {
        assert_eq!(hex(&md5(b"")), "d41d8cd98f00b204e9800998ecf8427e");
        assert_eq!(hex(&md5(b"abc")), "900150983cd24fb0d6963f7d28e17f72");
        assert_eq!(
            hex(&md5(&b"1234567890".repeat(8))),
            "57edf4a22be3c955ac49da2e2107b67a"
        );
    }

    #[test]
    fn sha1_matches_the_fips_180_vectors() {
        assert_eq!(
            hex(&sha1(b"abc")),
            "a9993e364706816aba3e25717850c26c9cd0d89d"
        );
        assert_eq!(
            hex(&sha1(
                b"abcdbcdecdefdefgefghfghighijhijkijkljklmklmnlmnomnopnopq"
            )),
            "84983e441c3bd26ebaae4aa1f95129e5e54670f1"
        );
    }

    #[test]
    fn rc4_matches_a_known_keystream() {
        let mut text = b"Plaintext".to_vec();
        Rc4::new(b"Key").apply(&mut text);
        assert_eq!(hex(&text), "bbf316e8d940af0ad3");
    }

    #[test]
    fn xor_key_and_verifier_match_what_excel_stores() {
        for (password, key, verifier) in [
            ("abc", 0x514A, 0xCC1A),
            ("password", 0x147A, 0x83AF),
            (DEFAULT_PASSWORD, 0xB359, 0x9A0A),
        ] {
            assert_eq!(xor_key(password.as_bytes()), key, "{password}");
            assert_eq!(xor_verifier(password.as_bytes()), verifier, "{password}");
        }
    }

    // FILEPASS payloads as Excel wrote them, each with the password it was
    // saved under.
    const EXCEL_RC4_DEFAULT: &str = "0100010001002c8556096f59ef0180278bfcf2b8f918f7bb5c8cc636a2f10bfc896cfe0c7cc4ebefa6b9d5f6d1efac02985a4ced79a2";
    const EXCEL_RC4_PASSWORD: &str = "01000100010068a75dab8dff01c4fa376368e65efc5fdaa7a36e2421fba36ab4ec92fa2aa09af7896935e1c3adb71628edb7543c09fa";
    const EXCEL_CRYPTO_API_FREEDOM: &str = "0100040002000c0000007e0000000c000000000000000168000004800000800000000100000000000000000000004d006900630072006f0073006f0066007400200045006e00680061006e006300650064002000430072007900700074006f0067007200610070006800690063002000500072006f00760069006400650072002000760031002e003000000010000000e2f5f90214a23a31c490916e2015da52937516471a45b2b72ce1fb1bef45637614000000327032ffb14de9065a7332aff746fef30dd59543";

    #[test]
    fn a_filepass_opens_only_with_its_own_password() {
        for (filepass, password) in [
            (EXCEL_RC4_DEFAULT, DEFAULT_PASSWORD),
            (EXCEL_RC4_PASSWORD, "password"),
            (EXCEL_CRYPTO_API_FREEDOM, "freedom"),
        ] {
            let filepass = unhex(filepass);
            assert!(Cipher::open(&filepass, password).is_some(), "{password}");
            assert!(Cipher::open(&filepass, "another").is_none(), "{password}");
        }
        assert!(Cipher::open(&[0, 0, 0x59, 0xB3, 0x0A, 0x9A], DEFAULT_PASSWORD).is_some());
        assert!(Cipher::open(&[0x59, 0xB3, 0x0A, 0x9A], DEFAULT_PASSWORD).is_some());
        assert!(Cipher::open(&[0, 0, 0x4A, 0x51, 0x1A, 0xCC], DEFAULT_PASSWORD).is_none());
    }

    #[test]
    fn a_damaged_or_unknown_filepass_stays_locked() {
        let real = unhex(EXCEL_CRYPTO_API_FREEDOM);
        for cut in 0..real.len() {
            assert!(Cipher::open(&real[..cut], "freedom").is_none(), "{cut}");
        }
        // AES behind the CryptoAPI header is not an .xls scheme this reads
        let mut aes = real.clone();
        aes[22..26].copy_from_slice(&0x660Eu32.to_le_bytes());
        assert!(Cipher::open(&aes, "freedom").is_none());
        let mut stream = vec![0x09, 0x08, 0, 0, 0x2F, 0, 2, 0, 9, 0];
        assert_eq!(unlock(&mut stream), Unlock::Locked);
        let mut truncated = vec![0x09, 0x08, 0, 0, 0x2F, 0, 54, 0, 1, 0];
        assert_eq!(unlock(&mut truncated), Unlock::Locked);
    }

    fn record(id: u16, payload: &[u8]) -> Vec<u8> {
        let mut out = id.to_le_bytes().to_vec();
        out.extend_from_slice(&(payload.len() as u16).to_le_bytes());
        out.extend_from_slice(payload);
        out
    }

    /// Globals with a BOUNDSHEET, then a sheet substream long enough to cross
    /// several RC4 blocks, with a record split by a CONTINUE.
    fn plain_stream() -> Vec<u8> {
        let bof = record(0x0809, &[0, 6, 5, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]);
        let mut globals = bof.clone();
        globals.extend(record(0x00E1, &[0xB0, 0x04]));
        globals.extend(record(0x0042, &[0xB0, 0x04]));
        let mut boundsheet = vec![0, 0, 0, 0, 0, 0, 5, 0];
        boundsheet.extend_from_slice(b"Sheet");
        let sheet_at = (globals.len() + 4 + boundsheet.len() + 4) as u32;
        boundsheet[..4].copy_from_slice(&sheet_at.to_le_bytes());
        globals.extend(record(BOUNDSHEET, &boundsheet));
        globals.extend(record(EOF, &[]));
        let mut stream = globals;
        stream.extend(bof);
        for row in 0..400u16 {
            let mut cell = row.to_le_bytes().to_vec();
            cell.extend_from_slice(&[0, 0, 15, 0]);
            cell.extend_from_slice(&f64::from(row).to_le_bytes());
            stream.extend(record(0x0203, &cell));
        }
        stream.extend(record(0x00EC, &[0xAB; 3000]));
        stream.extend(record(0x003C, &[0xCD; 3000]));
        stream.extend(record(EOF, &[]));
        stream
    }

    #[test]
    fn every_scheme_decrypts_back_to_the_plain_stream() {
        let plain = plain_stream();
        for scheme in [
            Scheme::Xor,
            Scheme::Rc4,
            Scheme::CryptoApi(40),
            Scheme::CryptoApi(128),
        ] {
            let mut locked = lock(&plain, scheme, DEFAULT_PASSWORD);
            let filepass_len = locked.len() - plain.len();
            assert_ne!(locked[20 + filepass_len + 30..], plain[50..], "{scheme:?}");
            assert_eq!(unlock(&mut locked), Unlock::Unlocked, "{scheme:?}");
            // the spent FILEPASS stays in place; everything after it is plain
            assert_eq!(locked[..20], plain[..20]);
            assert_eq!(locked[20..22], SPENT_FILEPASS.to_le_bytes());
            let mut expected = plain[20..].to_vec();
            let at = 6 + 6 + 4;
            let moved =
                u32::from_le_bytes(expected[at..at + 4].try_into().unwrap()) + filepass_len as u32;
            expected[at..at + 4].copy_from_slice(&moved.to_le_bytes());
            assert_eq!(locked[20 + filepass_len..], expected[..], "{scheme:?}");
            assert_eq!(unlock(&mut locked), Unlock::Plain);
        }
    }

    #[test]
    fn records_stored_in_the_clear_are_left_alone() {
        let plain = plain_stream();
        for scheme in [Scheme::Xor, Scheme::Rc4, Scheme::CryptoApi(128)] {
            let locked = lock(&plain, scheme, DEFAULT_PASSWORD);
            let filepass_len = locked.len() - plain.len();
            let after = 20 + filepass_len;
            // INTERFACEHDR, every record header, the sheet position that
            // leads BOUNDSHEET, and the sheet's BOF
            assert_eq!(locked[after..after + 6], plain[20..26], "{scheme:?}");
            assert_eq!(locked[after + 6..after + 10], plain[26..30]);
            assert_ne!(locked[after + 10..after + 12], plain[30..32]);
            assert_eq!(locked[after + 12..after + 16], plain[32..36]);
            let sheet = u32::from_le_bytes(locked[after + 16..after + 20].try_into().unwrap());
            assert_eq!(sheet as usize, 20 + 6 + 6 + 17 + 4 + filepass_len);
            assert_ne!(locked[after + 20..after + 28], plain[40..48]);
            let sheet = sheet as usize;
            assert_eq!(locked[sheet..sheet + 20], plain[..20], "{scheme:?}");
        }
    }

    #[test]
    fn another_password_leaves_the_stream_locked_and_untouched() {
        let plain = plain_stream();
        for scheme in [Scheme::Xor, Scheme::Rc4, Scheme::CryptoApi(128)] {
            let mut locked = lock(&plain, scheme, "secret");
            let before = locked.clone();
            assert_eq!(unlock(&mut locked), Unlock::Locked, "{scheme:?}");
            assert_eq!(locked, before);
            assert_eq!(unlock_with(&mut locked, "secret"), Unlock::Unlocked);
        }
    }

    #[test]
    fn a_stream_without_filepass_is_plain() {
        let mut plain = plain_stream();
        let before = plain.clone();
        assert_eq!(unlock(&mut plain), Unlock::Plain);
        assert_eq!(plain, before);
        assert!(!has_filepass(&plain[..512]));
        assert!(has_filepass(
            &lock(&before, Scheme::CryptoApi(128), "x")[..512]
        ));
        // a FILEPASS id past the globals' EOF, or in a stream that does not
        // open with BOF, is somebody's data
        assert_eq!(unlock(&mut [0x2F, 0, 2, 0, 1, 0]), Unlock::Plain);
        let mut late = record(0x0809, &[0; 16]);
        late.extend(record(EOF, &[]));
        late.extend(record(FILEPASS, &[1, 0]));
        assert_eq!(unlock(&mut late), Unlock::Plain);
    }
}
