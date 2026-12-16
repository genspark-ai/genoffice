//! `createHash` for the browser's `node:crypto`
//! (packages/host/src/node-shims/crypto.ts): md5, sha1, sha256, sha384 and
//! sha512 on the RustCrypto crates. One instance holds one hash: `hash_init`
//! picks the algorithm, `hash_update` feeds bytes (and frees them, so a long
//! stream of updates reuses the same memory), `hash_digest` answers.

use crate::abi::{input, set_result, Slot};
use crate::prelude::*;
use sha2::Digest;

pub enum Hasher {
    Md5(md5::Md5),
    Sha1(sha1::Sha1),
    Sha256(sha2::Sha256),
    Sha384(sha2::Sha384),
    Sha512(sha2::Sha512),
}

impl Hasher {
    pub fn new(algorithm: u32) -> Option<Hasher> {
        Some(match algorithm {
            0 => Hasher::Md5(md5::Md5::new()),
            1 => Hasher::Sha1(sha1::Sha1::new()),
            2 => Hasher::Sha256(sha2::Sha256::new()),
            3 => Hasher::Sha384(sha2::Sha384::new()),
            4 => Hasher::Sha512(sha2::Sha512::new()),
            _ => return None,
        })
    }

    pub fn update(&mut self, bytes: &[u8]) {
        match self {
            Hasher::Md5(h) => h.update(bytes),
            Hasher::Sha1(h) => h.update(bytes),
            Hasher::Sha256(h) => h.update(bytes),
            Hasher::Sha384(h) => h.update(bytes),
            Hasher::Sha512(h) => h.update(bytes),
        }
    }

    pub fn finish(self) -> Vec<u8> {
        match self {
            Hasher::Md5(h) => h.finalize().to_vec(),
            Hasher::Sha1(h) => h.finalize().to_vec(),
            Hasher::Sha256(h) => h.finalize().to_vec(),
            Hasher::Sha384(h) => h.finalize().to_vec(),
            Hasher::Sha512(h) => h.finalize().to_vec(),
        }
    }
}

static HASH: Slot<Option<Hasher>> = Slot::new(None);

/// 0 when the algorithm is known (0 md5, 1 sha1, 2 sha256, 3 sha384, 4 sha512).
#[no_mangle]
pub extern "C" fn hash_init(algorithm: u32) -> u32 {
    let hasher = Hasher::new(algorithm);
    let known = hasher.is_some();
    unsafe { *HASH.get() = hasher };
    if known {
        0
    } else {
        2
    }
}

/// # Safety
/// `ptr`/`len` come from `alloc`, and are freed here.
#[no_mangle]
pub unsafe extern "C" fn hash_update(ptr: *mut u8, len: usize) -> u32 {
    let Some(h) = HASH.get().as_mut() else {
        return 2;
    };
    h.update(input(ptr, len));
    // the block `alloc` made for these bytes: handing it back lets the
    // next update's block start at the same place
    drop(Vec::from_raw_parts(ptr, 0, len.max(1)));
    0
}

#[no_mangle]
pub extern "C" fn hash_digest() -> u32 {
    match unsafe { HASH.get().take() } {
        Some(h) => {
            set_result(h.finish());
            0
        }
        None => 2,
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn hex(bytes: &[u8]) -> String {
        bytes.iter().map(|b| alloc::format!("{b:02x}")).collect()
    }

    #[test]
    fn digests_match_the_known_answers() {
        let cases = [
            (0, "900150983cd24fb0d6963f7d28e17f72"),
            (1, "a9993e364706816aba3e25717850c26c9cd0d89d"),
            (
                2,
                "ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad",
            ),
        ];
        for (alg, want) in cases {
            let mut h = Hasher::new(alg).unwrap();
            h.update(b"a");
            h.update(b"bc");
            assert_eq!(hex(&h.finish()), want);
        }
        assert!(Hasher::new(9).is_none());
    }
}
