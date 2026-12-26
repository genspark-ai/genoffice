// A small secret, encrypted with what the operating system offers for it
// (Keychain on macOS, DPAPI on Windows, the desktop keyring on Linux), behind
// an interface small enough to fake: what gets stored, moved and refused is
// decided in code that runs without Electron and without a keychain.

export interface SecretCipher {
  /** True only when the operating system really protects what is encrypted. */
  isAvailable(): boolean
  /** The ciphertext as base64; throws when the system refuses. */
  encrypt(plain: string): string
  /** Throws when the ciphertext cannot be decrypted: key lost, another account, damaged. */
  decrypt(blob: string): string
}

/** the part of Electron's `safeStorage` the cipher uses */
export interface SafeStorageLike {
  isEncryptionAvailable(): boolean
  /** Linux only */
  getSelectedStorageBackend?(): string
  encryptString(plainText: string): Buffer
  decryptString(encrypted: Buffer): string
}

/**
 * `safeStorage` is handed over as a getter and only called for a secret that
 * is there to encrypt or decrypt: its first use reaches for the system
 * keychain, which someone who never set up an image host must not see.
 */
export function createSafeStorageCipher(
  safeStorage: () => SafeStorageLike,
  platform: NodeJS.Platform = process.platform,
): SecretCipher {
  return {
    isAvailable() {
      try {
        const safe = safeStorage()
        if (!safe.isEncryptionAvailable()) return false
        // Without a keyring Chromium falls back to a password that is the same
        // on every computer: that obscures the key, it does not protect it.
        if (platform === 'linux' && safe.getSelectedStorageBackend?.() === 'basic_text')
          return false
        return true
      } catch {
        return false
      }
    },
    encrypt: (plain) => safeStorage().encryptString(plain).toString('base64'),
    decrypt: (blob) => safeStorage().decryptString(Buffer.from(blob, 'base64')),
  }
}

/**
 * The same cipher, reporting no encryption while `off()` holds: a development
 * run can then act as a computer whose system cannot encrypt, and show what
 * the app says there. It only ever takes encryption away, so the outcome is a
 * key that is refused, never one that is written around the encryption.
 */
export function unavailableWhile(cipher: SecretCipher, off: () => boolean): SecretCipher {
  return {
    isAvailable: () => !off() && cipher.isAvailable(),
    encrypt: (plain) => cipher.encrypt(plain),
    decrypt: (blob) => cipher.decrypt(blob),
  }
}
