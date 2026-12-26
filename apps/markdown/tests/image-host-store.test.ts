// @vitest-environment node
import { mkdtemp, readFile, readdir, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { createImageHostStore, DEV_IMAGE_HOST_FILE } from '../src/main/image-host-store'
import { createSafeStorageCipher, type SecretCipher } from '../src/main/secret-cipher'
import { createSettingsFile, nodeSettingsFs, type SettingsFs } from '../src/main/settings-file'
import type { ImageHostConfig } from '../src/shared/ipc'

/**
 * The image host's key on disk: encrypted, moved there from the plain text an
 * earlier version wrote, and never quietly left or written in the clear.
 *
 * Everything runs on a scratch directory with a stand-in cipher: no Electron,
 * no keychain, and no key that is not made up.
 */

const SECRET = 'fake-token-000'

const GITHUB: ImageHostConfig = {
  kind: 'github',
  token: SECRET,
  owner: 'me',
  repo: 'pics',
  branch: 'main',
  dir: 'images/',
  urlPrefix: '',
}

const SERVICES: { config: ImageHostConfig; field: 'token' | 'secretAccessKey' }[] = [
  {
    config: {
      kind: 's3',
      endpoint: 'https://host.example',
      region: 'auto',
      bucket: 'pics',
      accessKeyId: 'fake-access-id-000',
      secretAccessKey: SECRET,
      prefix: '',
      publicBase: '',
    },
    field: 'secretAccessKey',
  },
  { config: { kind: 'smms', token: SECRET }, field: 'token' },
  { config: GITHUB, field: 'token' },
]

const xor = (bytes: Buffer): Buffer => Buffer.from(Uint8Array.from(bytes, (byte) => byte ^ 0x5a))

/** Stands in for the system's encryption, and counts what is asked of it. */
function fakeCipher(overrides: Partial<SecretCipher> = {}): SecretCipher & { calls: string[] } {
  const calls: string[] = []
  const cipher: SecretCipher = {
    isAvailable: () => true,
    encrypt: (plain) => xor(Buffer.from(plain, 'utf8')).toString('base64'),
    decrypt: (blob) => xor(Buffer.from(blob, 'base64')).toString('utf8'),
    ...overrides,
  }
  return {
    calls,
    isAvailable: () => (calls.push('isAvailable'), cipher.isAvailable()),
    encrypt: (plain) => (calls.push('encrypt'), cipher.encrypt(plain)),
    decrypt: (blob) => (calls.push('decrypt'), cipher.decrypt(blob)),
  }
}

const unavailable = (): SecretCipher & { calls: string[] } =>
  fakeCipher({ isAvailable: () => false })

let dir: string
let path: string

beforeEach(async () => {
  dir = await mkdtemp(join(tmpdir(), 'markdown-image-host-'))
  path = join(dir, 'markdown-settings.json')
})

afterEach(async () => {
  await rm(dir, { recursive: true, force: true })
})

/** the file system of the scratch directory, with every read and write noted */
function recordingFs(overrides: Partial<SettingsFs> = {}) {
  const ops: string[] = []
  const written: string[] = []
  const fs: SettingsFs = {
    ...nodeSettingsFs,
    readFile: async (file) => {
      ops.push('read')
      return (overrides.readFile ?? nodeSettingsFs.readFile)(file)
    },
    writeFile: async (file, data) => {
      ops.push('write')
      written.push(data.toString('utf8'))
      return (overrides.writeFile ?? nodeSettingsFs.writeFile)(file, data)
    },
  }
  return { fs, ops, written }
}

const storeWith = (cipher: SecretCipher, fs: SettingsFs = nodeSettingsFs) =>
  createImageHostStore({ settings: createSettingsFile(() => path, fs), cipher })

const put = (file: unknown) => writeFile(path, JSON.stringify(file, null, 2))
const raw = () => readFile(path)
const parsed = async () => JSON.parse(await readFile(path, 'utf8')) as Record<string, any>

/** the secret is nowhere in the bytes: not as it is, and not in a readable encoding */
function expectNoSecret(bytes: Buffer | string, secret = SECRET) {
  const buffer = Buffer.isBuffer(bytes) ? bytes : Buffer.from(bytes, 'utf8')
  expect(buffer.includes(Buffer.from(secret, 'utf8'))).toBe(false)
  expect(buffer.includes(Buffer.from(secret, 'utf8').toString('base64'))).toBe(false)
  expect(buffer.includes(encodeURIComponent(secret))).toBe(false)
}

const legacyFile = () => ({ markdownTheme: 'default', imageHost: { ...GITHUB } })

describe('saving', () => {
  for (const { config, field } of SERVICES) {
    it(`${config.kind}: the key is not in the file, and comes back on load`, async () => {
      const store = storeWith(fakeCipher())
      expect(await store.save(config)).toEqual({ ok: true, usable: true, storage: 'encrypted' })

      expectNoSecret(await raw())
      const { imageHost } = await parsed()
      expect(imageHost[field]).toBeUndefined()
      expect(imageHost.encryptedSecret).toEqual({
        scheme: 'safeStorage',
        v: 1,
        data: expect.stringMatching(/^[A-Za-z0-9+/]+=*$/),
      })
      // what is no secret stays readable where it was
      const { [field]: _secret, ...open } = config
      expect(imageHost).toMatchObject(open)

      expect(await store.load()).toEqual({ config, usable: true, storage: 'encrypted' })
      // and for another run of the app
      expect(await storeWith(fakeCipher()).load()).toEqual({
        config,
        usable: true,
        storage: 'encrypted',
      })
    })
  }

  it('leaves the other settings in the file alone', async () => {
    await put({ markdownTheme: 'newsprint', markdownPageSize: 'a4' })
    await storeWith(fakeCipher()).save(GITHUB)
    expect(await parsed()).toMatchObject({ markdownTheme: 'newsprint', markdownPageSize: 'a4' })
  })

  it('refuses an incomplete form without touching the file', async () => {
    const store = storeWith(fakeCipher())
    await store.save(GITHUB)
    const before = await raw()
    expect(await store.save({ kind: 'github', token: 'fake-token-111' })).toEqual({
      ok: false,
      reason: 'invalid',
    })
    expect(await store.save('nonsense')).toEqual({ ok: false, reason: 'invalid' })
    expect((await raw()).equals(before)).toBe(true)
  })

  it('clears the host on null, key included', async () => {
    const store = storeWith(fakeCipher())
    await store.save(GITHUB)
    expect(await store.save(null)).toEqual({ ok: true, usable: false, storage: 'none' })
    expect((await parsed()).imageHost).toBeNull()
    expect(await store.load()).toEqual({ config: null, usable: false, storage: 'none' })
  })

  it('replaces a key left in plain text by the encrypted one', async () => {
    await put(legacyFile())
    await storeWith(fakeCipher()).save({ ...GITHUB, token: 'fake-token-222' })
    expectNoSecret(await raw())
    expectNoSecret(await raw(), 'fake-token-222')
  })

  it('throws when the file cannot be written, without the key in the message', async () => {
    const { fs } = recordingFs({
      writeFile: async () => {
        throw new Error('EACCES: permission denied')
      },
    })
    const failure = await storeWith(fakeCipher(), fs)
      .save(GITHUB)
      .catch((error: Error) => error)
    expect(failure).toBeInstanceOf(Error)
    expect(String((failure as Error).message)).not.toContain(SECRET)
  })
})

describe('nothing to protect', () => {
  it('reports no host, and never reaches for the system encryption', async () => {
    const cipher = fakeCipher()
    const store = storeWith(cipher)
    // no file
    expect(await store.load()).toEqual({ config: null, usable: false, storage: 'none' })
    // a file with other settings only
    await put({ markdownTheme: 'default' })
    expect(await store.load()).toEqual({ config: null, usable: false, storage: 'none' })
    // a file that is not JSON, an entry that is no host
    await writeFile(path, '{ not json')
    expect(await store.load()).toEqual({ config: null, usable: false, storage: 'none' })
    await put({ imageHost: { kind: 'ftp', token: SECRET } })
    expect(await store.load()).toEqual({ config: null, usable: false, storage: 'none' })
    // clearing needs no encryption either
    await store.save(null)
    expect(cipher.calls).toEqual([])
  })

  it('a host stored without any key is simply not usable', async () => {
    const cipher = fakeCipher()
    await put({ imageHost: { kind: 'github', owner: 'me', repo: 'pics' } })
    const state = await storeWith(cipher).load()
    expect(state).toMatchObject({ usable: false, storage: 'none' })
    expect(state.config).toMatchObject({ kind: 'github', owner: 'me', repo: 'pics' })
    expect(cipher.calls).toEqual([])
  })
})

describe('a key an earlier version left as plain text', () => {
  it('is moved to the encrypted form by one read', async () => {
    await put(legacyFile())
    const store = storeWith(fakeCipher())

    expect(await store.load()).toEqual({ config: GITHUB, usable: true, storage: 'encrypted' })
    expectNoSecret(await raw())
    const file = await parsed()
    expect(file.markdownTheme).toBe('default')
    expect(file.imageHost.token).toBeUndefined()
    expect(file.imageHost).toMatchObject({ kind: 'github', owner: 'me', repo: 'pics' })

    // reading again, in this run and in the next, still yields the key
    expect(await store.load()).toEqual({ config: GITHUB, usable: true, storage: 'encrypted' })
    expect(await storeWith(fakeCipher()).load()).toEqual({
      config: GITHUB,
      usable: true,
      storage: 'encrypted',
    })
  })

  for (const { config, field } of SERVICES) {
    it(`${config.kind}: the plaintext ${field} is the one that goes`, async () => {
      await put({ imageHost: config })
      expect(await storeWith(fakeCipher()).load()).toEqual({
        config,
        usable: true,
        storage: 'encrypted',
      })
      expectNoSecret(await raw())
      expect((await parsed()).imageHost[field]).toBeUndefined()
    })
  }

  it('writes the encrypted form first and removes the plaintext only after reading it back', async () => {
    await put(legacyFile())
    const { fs, ops, written } = recordingFs()
    await storeWith(fakeCipher(), fs).load()

    expect(ops).toEqual(['read', 'write', 'read', 'write'])
    // step 1: both forms, so that a usable copy is there whatever happens next
    const first = JSON.parse(written[0]!)
    expect(first.imageHost.token).toBe(SECRET)
    expect(first.imageHost.encryptedSecret.data).toEqual(expect.any(String))
    // step 3: the plaintext is gone, the encrypted form is the same one
    const second = JSON.parse(written[1]!)
    expect(second.imageHost.token).toBeUndefined()
    expect(second.imageHost.encryptedSecret).toEqual(first.imageHost.encryptedSecret)
    expectNoSecret(written[1]!)
  })

  it('keeps the plaintext when the encrypted form is not on disk after the write', async () => {
    await put(legacyFile())
    // a write that reports success and lands nothing
    const { fs, ops } = recordingFs({ writeFile: async () => {} })
    const store = storeWith(fakeCipher(), fs)

    expect(await store.load()).toEqual({ config: GITHUB, usable: true, storage: 'unencrypted' })
    expect((await parsed()).imageHost.token).toBe(SECRET)
    // not tried over and over within one run
    const settled = ops.length
    expect(await store.load()).toEqual({ config: GITHUB, usable: true, storage: 'unencrypted' })
    expect(ops.slice(settled)).toEqual(['read'])
  })

  it('keeps the plaintext and drops the encrypted form when that does not decrypt back', async () => {
    await put(legacyFile())
    let decrypts = 0
    // passes the check in memory, then fails on what was read back from disk
    const flaky = fakeCipher({
      decrypt: (blob) => {
        decrypts += 1
        if (decrypts > 1) throw new Error('decrypt failed')
        return xor(Buffer.from(blob, 'base64')).toString('utf8')
      },
    })
    const store = storeWith(flaky)

    expect(await store.load()).toEqual({ config: GITHUB, usable: true, storage: 'unencrypted' })
    const file = await parsed()
    expect(file.imageHost.token).toBe(SECRET)
    expect(file.imageHost.encryptedSecret).toBeUndefined()
    expect(file.markdownTheme).toBe('default')

    // the next run, with encryption that works, completes the move
    expect(await storeWith(fakeCipher()).load()).toEqual({
      config: GITHUB,
      usable: true,
      storage: 'encrypted',
    })
    expectNoSecret(await raw())
  })

  it('keeps the plaintext when the system cannot encrypt it after all', async () => {
    await put(legacyFile())
    const before = await raw()
    const broken = fakeCipher({
      encrypt: () => {
        throw new Error('encrypt failed')
      },
    })
    expect(await storeWith(broken).load()).toEqual({
      config: GITHUB,
      usable: true,
      storage: 'unencrypted',
    })
    expect((await raw()).equals(before)).toBe(true)
  })

  it('finishes on the next read a move that was cut short after its first write', async () => {
    await put(legacyFile())
    let writes = 0
    const { fs } = recordingFs({
      writeFile: async (file, data) => {
        writes += 1
        // the process dies before the plaintext is removed
        if (writes === 2) throw new Error('interrupted')
        return nodeSettingsFs.writeFile(file, data)
      },
    })
    // the key keeps working meanwhile, and is not called protected yet
    expect(await storeWith(fakeCipher(), fs).load()).toEqual({
      config: GITHUB,
      usable: true,
      storage: 'unencrypted',
    })
    const both = await parsed()
    expect(both.imageHost.token).toBe(SECRET)
    expect(both.imageHost.encryptedSecret).toBeDefined()

    const next = recordingFs()
    expect(await storeWith(fakeCipher(), next.fs).load()).toEqual({
      config: GITHUB,
      usable: true,
      storage: 'encrypted',
    })
    // nothing is encrypted anew: the form already there is proven and kept
    expect(next.ops).toEqual(['read', 'write'])
    expectNoSecret(await raw())
    expect((await parsed()).imageHost.encryptedSecret).toEqual(both.imageHost.encryptedSecret)
  })

  it('finishes it in the same run too, when only the last write failed', async () => {
    await put(legacyFile())
    let writes = 0
    const { fs } = recordingFs({
      writeFile: async (file, data) => {
        writes += 1
        if (writes === 2) throw new Error('EBUSY: resource busy or locked')
        return nodeSettingsFs.writeFile(file, data)
      },
    })
    const store = storeWith(fakeCipher(), fs)
    expect((await store.load()).storage).toBe('unencrypted')
    expect((await parsed()).imageHost.token).toBe(SECRET)
    expect(await store.load()).toEqual({ config: GITHUB, usable: true, storage: 'encrypted' })
    expectNoSecret(await raw())
  })

  it('leaves a file that cannot be written alone for the rest of the run', async () => {
    await put(legacyFile())
    const before = await raw()
    const { fs, ops } = recordingFs({
      writeFile: async () => {
        throw new Error('EROFS: read-only file system')
      },
    })
    const store = storeWith(fakeCipher(), fs)
    expect(await store.load()).toEqual({ config: GITHUB, usable: true, storage: 'unencrypted' })
    expect(ops).toEqual(['read', 'write'])
    // the key still works, and no paste after this one tries the write again
    expect(await store.load()).toEqual({ config: GITHUB, usable: true, storage: 'unencrypted' })
    expect(ops).toEqual(['read', 'write', 'read'])
    expect((await raw()).equals(before)).toBe(true)
  })

  it('goes by the plaintext when the encrypted form beside it is another key', async () => {
    await storeWith(fakeCipher()).save({ ...GITHUB, token: 'fake-token-old' })
    const stale = (await parsed()).imageHost.encryptedSecret
    await put({ imageHost: { ...GITHUB, encryptedSecret: stale } })
    expect(await storeWith(fakeCipher()).load()).toEqual({
      config: GITHUB,
      usable: true,
      storage: 'encrypted',
    })
    expectNoSecret(await raw())
    expect(await storeWith(fakeCipher()).load()).toMatchObject({ config: GITHUB })
  })

  it('removes what an interrupted write left beside the file, and nothing else', async () => {
    await put(legacyFile())
    const leftovers = [
      'markdown-settings.json.0123456789ab.tmp',
      'markdown-settings.json.unsaved.tmp',
    ]
    const others = ['other-settings.json.0123456789ab.tmp', 'markdown-settings.json.bak']
    for (const name of [...leftovers, ...others])
      await writeFile(join(dir, name), JSON.stringify(legacyFile()))

    await storeWith(fakeCipher()).load()
    expect((await readdir(dir)).sort()).toEqual(['markdown-settings.json', ...others].sort())
  })

  it('is moved once when the file is read twice in the same moment', async () => {
    // the dialog and the paste path both ask for the host as the app starts
    await put(legacyFile())
    const { fs, ops } = recordingFs()
    const cipher = fakeCipher()
    const store = storeWith(cipher, fs)
    const [first, second] = await Promise.all([store.load(), store.load()])
    expect(first).toEqual({ config: GITHUB, usable: true, storage: 'encrypted' })
    expect(second).toEqual(first)
    // one move (write, read back, write), then a plain read for the second caller
    expect(ops).toEqual(['read', 'write', 'read', 'write', 'read'])
    expect(cipher.calls.filter((call) => call === 'encrypt')).toHaveLength(1)
    expectNoSecret(await raw())
  })

  it('moves a key of any shape, and gives back the very same one', async () => {
    const awkward = [
      'two  spaces inside',
      'quote " backslash \\ slash / angle <>&',
      'non-ASCII ключ \u5bc6\u94a5 🔑',
      // as long as a key may be: a longer one is cut on reading, as it always was
      'x'.repeat(256),
    ]
    for (const secret of awkward) {
      await put({ imageHost: { ...GITHUB, token: secret } })
      const moved = await storeWith(fakeCipher()).load()
      expect(moved.storage).toBe('encrypted')
      expect(moved.config?.kind === 'github' && moved.config.token).toBe(secret)
      expect((await parsed()).imageHost.token).toBeUndefined()
      // and in the next run
      const again = await storeWith(fakeCipher()).load()
      expect(again.config?.kind === 'github' && again.config.token).toBe(secret)
    }
  })

  it('takes its turn with a setting saved in the same moment', async () => {
    await put(legacyFile())
    const settings = createSettingsFile(() => path)
    const store = createImageHostStore({ settings, cipher: fakeCipher() })
    const [first, , second] = await Promise.all([
      store.load(),
      settings.set('markdownTheme', 'newsprint'),
      store.load(),
    ])
    expect(first.storage).toBe('encrypted')
    expect(second).toEqual({ config: GITHUB, usable: true, storage: 'encrypted' })
    const file = await parsed()
    expect(file.markdownTheme).toBe('newsprint')
    expect(file.imageHost.token).toBeUndefined()
    expectNoSecret(await raw())
  })
})

describe('where the system cannot encrypt', () => {
  it('does not store a new key, and says why', async () => {
    const cipher = unavailable()
    const store = storeWith(cipher)
    expect(await store.save(GITHUB)).toEqual({ ok: false, reason: 'encryption-unavailable' })
    // nothing was written, and nothing is kept for the session
    await expect(raw()).rejects.toMatchObject({ code: 'ENOENT' })
    expect(await store.load()).toEqual({ config: null, usable: false, storage: 'none' })
    expect(cipher.calls).not.toContain('encrypt')
  })

  it('leaves the stored host as it was when a changed key is refused', async () => {
    await storeWith(fakeCipher()).save(GITHUB)
    const before = await raw()
    expect(await storeWith(unavailable()).save({ ...GITHUB, token: 'fake-token-333' })).toEqual({
      ok: false,
      reason: 'encryption-unavailable',
    })
    expect((await raw()).equals(before)).toBe(true)
  })

  it('keeps a plaintext key from an earlier version working, and reports it as unencrypted', async () => {
    await put(legacyFile())
    const before = await raw()
    const cipher = unavailable()
    const store = storeWith(cipher)
    expect(await store.load()).toEqual({ config: GITHUB, usable: true, storage: 'unencrypted' })
    // the user's key is neither deleted nor rewritten
    expect((await raw()).equals(before)).toBe(true)
    expect(cipher.calls).not.toContain('encrypt')
  })

  it('lets the other fields of such a host be edited while the key stays the same', async () => {
    await put(legacyFile())
    const store = storeWith(unavailable())
    expect(await store.save({ ...GITHUB, repo: 'photos' })).toEqual({
      ok: true,
      usable: true,
      storage: 'unencrypted',
    })
    expect((await parsed()).imageHost).toMatchObject({ repo: 'photos', token: SECRET })
    // a different key is a new key
    expect(await store.save({ ...GITHUB, token: 'fake-token-444' })).toEqual({
      ok: false,
      reason: 'encryption-unavailable',
    })
    // and so is the same one for another service
    expect(await store.save({ kind: 'smms', token: SECRET })).toEqual({
      ok: false,
      reason: 'encryption-unavailable',
    })
    expect((await parsed()).imageHost).toMatchObject({ kind: 'github', token: SECRET })
  })

  it('counts encryption that throws, or does not give the key back, as unavailable', async () => {
    const throwing = [
      fakeCipher({
        isAvailable: () => {
          throw new Error('no keychain')
        },
      }),
      fakeCipher({
        encrypt: () => {
          throw new Error('encrypt failed')
        },
      }),
      fakeCipher({
        decrypt: () => {
          throw new Error('decrypt failed')
        },
      }),
      fakeCipher({ decrypt: () => 'something else' }),
      fakeCipher({ encrypt: () => '' }),
    ]
    for (const cipher of throwing) {
      expect(await storeWith(cipher).save(GITHUB)).toEqual({
        ok: false,
        reason: 'encryption-unavailable',
      })
      await expect(raw()).rejects.toMatchObject({ code: 'ENOENT' })
    }
  })

  it('counts the hard-coded password of a Linux desktop without a keyring as unavailable', async () => {
    const safeStorage = {
      isEncryptionAvailable: () => true,
      getSelectedStorageBackend: () => 'basic_text',
      encryptString: (plain: string) => xor(Buffer.from(plain, 'utf8')),
      decryptString: (encrypted: Buffer) => xor(encrypted).toString('utf8'),
    }
    const basicText = createSafeStorageCipher(() => safeStorage, 'linux')
    expect(await storeWith(basicText).save(GITHUB)).toEqual({
      ok: false,
      reason: 'encryption-unavailable',
    })
    await expect(raw()).rejects.toMatchObject({ code: 'ENOENT' })

    // with a keyring behind it, the same system stores the key
    const keyring = createSafeStorageCipher(
      () => ({ ...safeStorage, getSelectedStorageBackend: () => 'gnome_libsecret' }),
      'linux',
    )
    expect(await storeWith(keyring).save(GITHUB)).toMatchObject({ ok: true, storage: 'encrypted' })
    expectNoSecret(await raw())
  })
})

describe('a stored key that cannot be decrypted', () => {
  /** on disk, and as the dialog gets it: every field but the key */
  const { token: _token, ...openFields } = GITHUB
  const withoutKey: ImageHostConfig = { ...GITHUB, token: '' }

  const cases: [string, () => Promise<SecretCipher>][] = [
    [
      'the keychain entry is lost',
      async () => {
        await storeWith(fakeCipher()).save(GITHUB)
        return fakeCipher({
          decrypt: () => {
            throw new Error('Error while decrypting the ciphertext')
          },
        })
      },
    ],
    [
      'the system encryption is not available in this run',
      async () => {
        await storeWith(fakeCipher()).save(GITHUB)
        return unavailable()
      },
    ],
    [
      'the entry was written in a format this version does not know',
      async () => {
        await put({
          imageHost: {
            ...openFields,
            encryptedSecret: { scheme: 'safeStorage', v: 2, data: 'AA==' },
          },
        })
        return fakeCipher()
      },
    ],
    [
      'the entry is damaged',
      async () => {
        await put({ imageHost: { ...openFields, encryptedSecret: 'AA==' } })
        return fakeCipher()
      },
    ],
    [
      'the entry decrypts to nothing',
      async () => {
        await storeWith(fakeCipher()).save(GITHUB)
        return fakeCipher({ decrypt: () => '' })
      },
    ],
    [
      // a system key that was lost and made anew can decrypt to bytes instead of failing
      'the entry decrypts to something that was never stored',
      async () => {
        await storeWith(fakeCipher()).save(GITHUB)
        return fakeCipher({ decrypt: () => '\ufffd\u0012 not-the-key' })
      },
    ],
  ]

  for (const [name, arrange] of cases) {
    it(`${name}: the host needs its key again, and nothing throws`, async () => {
      const cipher = await arrange()
      const before = await raw()
      const state = await storeWith(cipher).load()
      // not usable for uploads; the dialog still gets the fields that are no secret
      expect(state).toEqual({ config: withoutKey, usable: false, storage: 'unreadable' })
      // the entry is left alone: the keychain may be back in a later run
      expect((await raw()).equals(before)).toBe(true)
    })
  }

  it('is replaced once the key is entered again', async () => {
    await storeWith(fakeCipher()).save(GITHUB)
    const lost = fakeCipher({
      decrypt: () => {
        throw new Error('Error while decrypting the ciphertext')
      },
    })
    expect((await storeWith(lost).load()).storage).toBe('unreadable')
    const store = storeWith(fakeCipher())
    await store.save({ ...GITHUB, token: 'fake-token-555' })
    expect(await store.load()).toEqual({
      config: { ...GITHUB, token: 'fake-token-555' },
      usable: true,
      storage: 'encrypted',
    })
  })
})

/**
 * An unpackaged run keeps its host in a file of its own, beside the settings
 * file (DEV_IMAGE_HOST_FILE): its keychain is not the installed app's, so it
 * must not get to move or replace the key in the settings file. A store is
 * given one file, and that is all it may touch.
 */
describe('two stores in one folder, each with its own file', () => {
  const OTHER_SECRET = 'fake-dev-token-111'
  const OTHER: ImageHostConfig = { kind: 'smms', token: OTHER_SECRET }
  /** a keychain of its own: what the other cipher encrypted does not decrypt with it */
  const otherKey = (bytes: Buffer): Buffer =>
    Buffer.from(Uint8Array.from(bytes, (byte) => byte ^ 0x33))
  const otherCipher = () =>
    fakeCipher({
      encrypt: (plain) => otherKey(Buffer.from(plain, 'utf8')).toString('base64'),
      decrypt: (blob) => otherKey(Buffer.from(blob, 'base64')).toString('utf8'),
    })

  /** a store on `file`, with every path it reads, writes, lists or removes noted */
  function storeOn(file: string, cipher: SecretCipher) {
    const touched = new Set<string>()
    const note = <A extends unknown[], R>(run: (target: string, ...rest: A) => R) => {
      return (target: string, ...rest: A): R => {
        touched.add(target)
        return run(target, ...rest)
      }
    }
    const fs: SettingsFs = {
      readFile: note(nodeSettingsFs.readFile),
      writeFile: note(nodeSettingsFs.writeFile),
      readdir: nodeSettingsFs.readdir,
      unlink: note(nodeSettingsFs.unlink),
    }
    const store = createImageHostStore({ settings: createSettingsFile(() => file, fs), cipher })
    return { store, touched }
  }

  it('the second store neither moves nor reads a plaintext key in the first file', async () => {
    await put(legacyFile())
    const before = await raw()
    const otherPath = join(dir, DEV_IMAGE_HOST_FILE)
    const cipher = otherCipher()
    const { store, touched } = storeOn(otherPath, cipher)

    expect(await store.load()).toEqual({ config: null, usable: false, storage: 'none' })
    expect(cipher.calls).toEqual([])
    expect(await store.save(OTHER)).toEqual({ ok: true, usable: true, storage: 'encrypted' })
    expect(await store.load()).toEqual({ config: OTHER, usable: true, storage: 'encrypted' })
    await store.save(null)
    await store.save(OTHER)

    expect([...touched]).toEqual([otherPath])
    expect((await raw()).equals(before)).toBe(true)
    expect((await readdir(dir)).sort()).toEqual([DEV_IMAGE_HOST_FILE, 'markdown-settings.json'])
    expectNoSecret(await readFile(otherPath), OTHER_SECRET)

    // the first store still finds its key and moves it, without a look at the other file
    const first = storeOn(path, fakeCipher())
    const otherBefore = await readFile(otherPath)
    expect(await first.store.load()).toEqual({ config: GITHUB, usable: true, storage: 'encrypted' })
    expect([...first.touched]).toEqual([path])
    expect((await readFile(otherPath)).equals(otherBefore)).toBe(true)
  })

  it('the second store leaves an encrypted key in the first file as it is', async () => {
    await storeWith(fakeCipher()).save(GITHUB)
    const before = await raw()
    const { store } = storeOn(join(dir, DEV_IMAGE_HOST_FILE), otherCipher())

    expect(await store.load()).toEqual({ config: null, usable: false, storage: 'none' })
    await store.save(OTHER)
    await store.save({ ...OTHER, token: 'fake-dev-token-222' })
    await store.save(null)

    expect((await raw()).equals(before)).toBe(true)
    expect(await storeWith(fakeCipher()).load()).toEqual({
      config: GITHUB,
      usable: true,
      storage: 'encrypted',
    })
  })

  it('sweeping the leftovers of one file keeps those of the other', async () => {
    const otherPath = join(dir, DEV_IMAGE_HOST_FILE)
    // an interrupted write of the first file, with a plaintext key in it
    const leftover = `${path}.0123456789ab.tmp`
    await writeFile(leftover, JSON.stringify(legacyFile()))
    const { store } = storeOn(otherPath, otherCipher())
    await store.save(OTHER)
    await store.save(null)
    expect((await readdir(dir)).sort()).toEqual([
      DEV_IMAGE_HOST_FILE,
      'markdown-settings.json.0123456789ab.tmp',
    ])
  })

  it('shows what one file for both would cost: the key moved by one is lost to the other', async () => {
    // the case the two files rule out
    await put(legacyFile())
    expect((await storeWith(otherCipher()).load()).storage).toBe('encrypted')
    expectNoSecret(await raw())
    expect(await storeWith(fakeCipher()).load()).toMatchObject({
      usable: false,
      storage: 'unreadable',
    })
  })
})
