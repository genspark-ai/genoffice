// @vitest-environment node
import { describe, expect, it, vi } from 'vitest'
import {
  createSafeStorageCipher,
  unavailableWhile,
  type SafeStorageLike,
} from '../src/main/secret-cipher'

/**
 * The adapter over Electron's `safeStorage`, with a stand-in for it: when the
 * system's encryption counts as protection, and that nothing reaches for it
 * before there is a secret to handle.
 */

const reversed = (bytes: Buffer): Buffer => Buffer.from([...bytes].reverse())

function fakeSafeStorage(overrides: Partial<SafeStorageLike> = {}): SafeStorageLike {
  return {
    isEncryptionAvailable: () => true,
    encryptString: (plain) => reversed(Buffer.from(plain, 'utf8')),
    decryptString: (encrypted) => reversed(encrypted).toString('utf8'),
    ...overrides,
  }
}

describe('whether the system really protects a secret', () => {
  it('is what safeStorage says on macOS and Windows', () => {
    for (const platform of ['darwin', 'win32'] as const) {
      expect(createSafeStorageCipher(() => fakeSafeStorage(), platform).isAvailable()).toBe(true)
      expect(
        createSafeStorageCipher(
          () => fakeSafeStorage({ isEncryptionAvailable: () => false }),
          platform,
        ).isAvailable(),
      ).toBe(false)
    }
  })

  it('is not, on Linux, with the hard-coded password of the basic_text backend', () => {
    const backend = (name: string) =>
      createSafeStorageCipher(
        () => fakeSafeStorage({ getSelectedStorageBackend: () => name }),
        'linux',
      ).isAvailable()
    expect(backend('basic_text')).toBe(false)
    expect(backend('gnome_libsecret')).toBe(true)
    expect(backend('kwallet6')).toBe(true)
  })

  it('is not when safeStorage throws', () => {
    const throwing = (overrides: Partial<SafeStorageLike>, platform: NodeJS.Platform) =>
      createSafeStorageCipher(() => fakeSafeStorage(overrides), platform).isAvailable()
    const fail = () => {
      throw new Error('keychain is locked')
    }
    expect(throwing({ isEncryptionAvailable: fail }, 'darwin')).toBe(false)
    expect(throwing({ getSelectedStorageBackend: fail }, 'linux')).toBe(false)
    expect(
      createSafeStorageCipher(() => {
        throw new Error('not ready')
      }, 'darwin').isAvailable(),
    ).toBe(false)
  })
})

describe('the cipher', () => {
  it('does not touch safeStorage until it is asked something', () => {
    const safeStorage = vi.fn(() => fakeSafeStorage())
    const cipher = createSafeStorageCipher(safeStorage, 'darwin')
    expect(safeStorage).not.toHaveBeenCalled()
    cipher.isAvailable()
    expect(safeStorage).toHaveBeenCalledTimes(1)
  })

  it('hands the ciphertext over as base64 and reads it back', () => {
    const cipher = createSafeStorageCipher(() => fakeSafeStorage(), 'darwin')
    const blob = cipher.encrypt('fake-token-000')
    expect(blob).toBe(Buffer.from('000-nekot-ekaf', 'utf8').toString('base64'))
    expect(cipher.decrypt(blob)).toBe('fake-token-000')
  })

  it('lets a failure of the system through, for the caller to treat as unreadable', () => {
    const cipher = createSafeStorageCipher(
      () =>
        fakeSafeStorage({
          decryptString: () => {
            throw new Error('Error while decrypting the ciphertext')
          },
        }),
      'darwin',
    )
    expect(() => cipher.decrypt('AA==')).toThrow()
  })
})

describe('a run that acts as a computer without system encryption', () => {
  it('reports no encryption while the switch is on, without asking safeStorage', () => {
    const safeStorage = vi.fn(() => fakeSafeStorage())
    let off = true
    const cipher = unavailableWhile(createSafeStorageCipher(safeStorage, 'darwin'), () => off)
    expect(cipher.isAvailable()).toBe(false)
    expect(safeStorage).not.toHaveBeenCalled()
    off = false
    expect(cipher.isAvailable()).toBe(true)
    expect(cipher.decrypt(cipher.encrypt('fake-token-000'))).toBe('fake-token-000')
  })
})
