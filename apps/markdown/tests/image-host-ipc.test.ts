// @vitest-environment node
import { mkdtemp, readFile, readdir, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'

/**
 * The image host through the IPC handlers the renderer calls, with Electron
 * replaced by stand-ins: the key reaches the settings file encrypted, an upload
 * still gets it, and `safeStorage` is left alone for as long as there is no
 * key. The userData directory is a scratch one and `safeStorage` is a fake, so
 * no real settings and no keychain are involved.
 *
 * The fake encrypts with one key for the installed app and another for an
 * unpackaged run, as the real ones do on macOS (the system keychain there, and
 * Chromium's mock keychain here): what one of them encrypted, the other cannot
 * read.
 */

type IpcHandler = (event: unknown, ...args: unknown[]) => unknown

const fake = vi.hoisted(() => {
  const xor = (bytes: Uint8Array) =>
    Buffer.from(Uint8Array.from(bytes, (byte) => byte ^ (fake.packaged ? 0x5a : 0x33)))
  return {
    userData: '',
    packaged: false,
    handlers: new Map<string, (event: unknown, ...args: unknown[]) => unknown>(),
    available: true,
    readable: true,
    safeStorage: {
      isEncryptionAvailable: vi.fn(() => fake.available),
      getSelectedStorageBackend: vi.fn(() => 'gnome_libsecret'),
      encryptString: vi.fn((plain: string) => xor(Buffer.from(plain, 'utf8'))),
      decryptString: vi.fn((encrypted: Buffer) => {
        if (!fake.readable) throw new Error('Error while decrypting the ciphertext')
        return xor(encrypted).toString('utf8')
      }),
    },
  }
})

vi.mock('electron', () => ({
  app: {
    get isPackaged() {
      return fake.packaged
    },
    getPath: vi.fn(() => fake.userData),
    on: vi.fn(),
    once: vi.fn(),
    quit: vi.fn(),
    whenReady: vi.fn(() => new Promise(() => {})),
  },
  BrowserWindow: class {
    static fromWebContents() {
      return null
    }
    static getFocusedWindow() {
      return null
    }
  },
  dialog: { showMessageBox: vi.fn() },
  ipcMain: {
    handle: vi.fn((channel: string, handler: IpcHandler) => fake.handlers.set(channel, handler)),
    on: vi.fn((channel: string, handler: IpcHandler) => fake.handlers.set(channel, handler)),
    removeHandler: vi.fn(),
  },
  net: { fetch: vi.fn() },
  protocol: { handle: vi.fn() },
  safeStorage: fake.safeStorage,
  shell: { openExternal: vi.fn() },
  webContents: { getAllWebContents: vi.fn(() => []) },
  WebContentsView: class {
    webContents = {
      id: 1,
      isDestroyed: vi.fn(() => false),
      loadFile: vi.fn(),
      loadURL: vi.fn(),
      once: vi.fn(),
      send: vi.fn(),
      setWindowOpenHandler: vi.fn(),
    }
  },
}))

vi.mock('@genoffice/electron-utils', () => ({
  configuredDefaultSaveDir: vi.fn(() => fake.userData),
  contextMenuLabels: vi.fn(() => ({})),
  installContextMenu: vi.fn(),
  installNavigationGuard: vi.fn(),
  paintThemeSurfaceWhileLoading: vi.fn(),
  rendererUrl: vi.fn(() => 'genoffice-app://markdown/index.html'),
  safeExternalUrl: vi.fn(() => null),
  showOpenDialogWithMemory: vi.fn(),
  showSaveDialogWithMemory: vi.fn(),
}))

import { DEV_IMAGE_HOST_FILE } from '../src/main/image-host-store'
import { createMarkdownView } from '../src/main/markdown-main'
import { MARKDOWN_CHANNELS } from '../src/shared/ipc'
import type { ImageHostSaveResult, ImageHostState, ImageUploadResult } from '../src/shared/ipc'

const SECRET = 'fake-token-000'
const GITHUB = { kind: 'github', token: SECRET, owner: 'me', repo: 'pics' }
const PNG = Buffer.from('pngdata').toString('base64')

const invoke = <T>(channel: string, ...args: unknown[]): Promise<T> =>
  Promise.resolve(fake.handlers.get(channel)!({ sender: { id: 1 } }, ...args) as T)

const settingsPath = () => join(fake.userData, 'markdown-settings.json')
/** where an unpackaged run keeps its image host */
const devHostPath = () => join(fake.userData, DEV_IMAGE_HOST_FILE)
const rawSettings = () => readFile(settingsPath())
const settings = async () =>
  JSON.parse(await readFile(settingsPath(), 'utf8')) as Record<string, any>
const safeStorageCalls = () =>
  Object.values(fake.safeStorage).reduce((count, spy) => count + spy.mock.calls.length, 0)

const LOGS = ['log', 'info', 'warn', 'error', 'debug'] as const
let logged: unknown[][] = []

beforeEach(async () => {
  fake.userData = await mkdtemp(join(tmpdir(), 'markdown-image-host-ipc-'))
  fake.available = true
  fake.readable = true
  // the installed app, unless a test says it is an unpackaged run
  fake.packaged = true
  for (const spy of Object.values(fake.safeStorage)) spy.mockClear()
  logged = []
  for (const method of LOGS)
    vi.spyOn(console, method).mockImplementation((...args: unknown[]) => void logged.push(args))
  // registers the handlers once; later calls are no-ops
  createMarkdownView(null)
})

afterEach(async () => {
  vi.restoreAllMocks()
  vi.unstubAllGlobals()
  vi.unstubAllEnvs()
  await rm(fake.userData, { recursive: true, force: true })
})

describe('the image host over IPC', () => {
  it('never reaches safeStorage for someone who has no image host', async () => {
    expect(await invoke<ImageHostState>(MARKDOWN_CHANNELS.getImageHost)).toEqual({
      config: null,
      usable: false,
      storage: 'none',
    })
    // the other settings in the same file are read and written without it too
    await invoke(MARKDOWN_CHANNELS.setMarkdownTheme, 'default')
    await invoke(MARKDOWN_CHANNELS.getMarkdownTheme)
    await invoke(MARKDOWN_CHANNELS.setMarkdownPageSize, 'auto')
    expect(
      await invoke<ImageUploadResult>(MARKDOWN_CHANNELS.uploadImage, { base64: PNG, ext: 'png' }),
    ).toEqual({ ok: false, error: 'no usable image host configured' })
    expect(safeStorageCalls()).toBe(0)
  })

  it('stores the key encrypted, next to the other settings, and uploads with it', async () => {
    await invoke(MARKDOWN_CHANNELS.setMarkdownTheme, 'default')
    expect(await invoke<ImageHostSaveResult>(MARKDOWN_CHANNELS.setImageHost, GITHUB)).toEqual({
      ok: true,
      usable: true,
      storage: 'encrypted',
    })
    // the system's encryption is what the key went through
    expect(fake.safeStorage.encryptString).toHaveBeenCalledWith(expect.stringContaining(SECRET))
    expect((await rawSettings()).includes(SECRET)).toBe(false)

    // a theme or page size saved afterwards keeps the host and its key
    await invoke(MARKDOWN_CHANNELS.setMarkdownTheme, 'default')
    await invoke(MARKDOWN_CHANNELS.setMarkdownPageSize, 'auto')
    const file = await settings()
    expect(file).toMatchObject({ markdownTheme: 'default', markdownPageSize: 'auto' })
    expect(file.imageHost.token).toBeUndefined()
    expect(file.imageHost.encryptedSecret).toMatchObject({ scheme: 'safeStorage', v: 1 })

    const state = await invoke<ImageHostState>(MARKDOWN_CHANNELS.getImageHost)
    expect(state).toMatchObject({ usable: true, storage: 'encrypted' })
    expect(state.config).toMatchObject(GITHUB)

    let authorization = ''
    vi.stubGlobal(
      'fetch',
      vi.fn(async (_url: string, init: { headers: Record<string, string> }) => {
        authorization = init.headers.Authorization!
        return {
          ok: true,
          status: 201,
          headers: { get: () => null },
          text: async () =>
            JSON.stringify({ content: { download_url: 'https://raw.example/pics/x.png' } }),
        }
      }),
    )
    expect(
      await invoke<ImageUploadResult>(MARKDOWN_CHANNELS.uploadImage, { base64: PNG, ext: 'png' }),
    ).toEqual({ ok: true, url: 'https://raw.example/pics/x.png' })
    expect(authorization).toBe(`Bearer ${SECRET}`)
    expect(logged.flat().map(String).join('\n')).not.toContain(SECRET)
  })

  it('moves a key an earlier version left in plain text, on the first read', async () => {
    await writeFile(settingsPath(), JSON.stringify({ markdownTheme: 'default', imageHost: GITHUB }))
    const state = await invoke<ImageHostState>(MARKDOWN_CHANNELS.getImageHost)
    expect(state).toMatchObject({ usable: true, storage: 'encrypted' })
    expect(state.config).toMatchObject(GITHUB)
    expect((await rawSettings()).includes(SECRET)).toBe(false)
    expect((await settings()).markdownTheme).toBe('default')
  })

  it('refuses to save a key the system cannot encrypt, and writes nothing', async () => {
    fake.available = false
    expect(await invoke<ImageHostSaveResult>(MARKDOWN_CHANNELS.setImageHost, GITHUB)).toEqual({
      ok: false,
      reason: 'encryption-unavailable',
    })
    await expect(rawSettings()).rejects.toMatchObject({ code: 'ENOENT' })
    expect(fake.safeStorage.encryptString).not.toHaveBeenCalled()
    // and it is not kept for the session either
    expect(
      await invoke<ImageUploadResult>(MARKDOWN_CHANNELS.uploadImage, { base64: PNG, ext: 'png' }),
    ).toEqual({ ok: false, error: 'no usable image host configured' })
  })

  it('lets an unpackaged run act as a computer that cannot encrypt, and no installed app', async () => {
    vi.stubEnv('GENOFFICE_NO_SAFE_STORAGE', '1')
    fake.packaged = false
    expect(await invoke<ImageHostSaveResult>(MARKDOWN_CHANNELS.setImageHost, GITHUB)).toEqual({
      ok: false,
      reason: 'encryption-unavailable',
    })
    await expect(readFile(devHostPath())).rejects.toMatchObject({ code: 'ENOENT' })
    await expect(rawSettings()).rejects.toMatchObject({ code: 'ENOENT' })
    expect(safeStorageCalls()).toBe(0)

    // a key in plain text, in the file such a run reads, is reported and not moved
    await writeFile(devHostPath(), JSON.stringify({ imageHost: GITHUB }))
    expect(await invoke<ImageHostState>(MARKDOWN_CHANNELS.getImageHost)).toMatchObject({
      usable: true,
      storage: 'unencrypted',
    })
    expect((await readFile(devHostPath())).includes(SECRET)).toBe(true)

    // the installed app does not listen to the variable
    fake.packaged = true
    await writeFile(settingsPath(), JSON.stringify({ imageHost: GITHUB }))
    expect(await invoke<ImageHostState>(MARKDOWN_CHANNELS.getImageHost)).toMatchObject({
      usable: true,
      storage: 'encrypted',
    })
    expect((await rawSettings()).includes(SECRET)).toBe(false)
  })

  it('treats a host whose key cannot be decrypted as not configured for uploads', async () => {
    await invoke(MARKDOWN_CHANNELS.setImageHost, GITHUB)
    fake.readable = false
    const fetchSpy = vi.fn()
    vi.stubGlobal('fetch', fetchSpy)
    const state = await invoke<ImageHostState>(MARKDOWN_CHANNELS.getImageHost)
    expect(state).toMatchObject({ usable: false, storage: 'unreadable' })
    expect(state.config).toMatchObject({ kind: 'github', owner: 'me', repo: 'pics', token: '' })
    expect(
      await invoke<ImageUploadResult>(MARKDOWN_CHANNELS.uploadImage, { base64: PNG, ext: 'png' }),
    ).toEqual({ ok: false, error: 'no usable image host configured' })
    expect(fetchSpy).not.toHaveBeenCalled()
  })

  it('hands the renderer an upload failure without the key in it', async () => {
    await invoke(MARKDOWN_CHANNELS.setImageHost, GITHUB)
    vi.stubGlobal(
      'fetch',
      vi.fn(async (_url: string, init: { headers: Record<string, string> }) => {
        throw new TypeError(
          `Headers.append: "${init.headers.Authorization}" is an invalid header value.`,
        )
      }),
    )
    const result = await invoke<ImageUploadResult>(MARKDOWN_CHANNELS.uploadImage, {
      base64: PNG,
      ext: 'png',
    })
    expect(result.ok).toBe(false)
    expect(result.error).toContain('is an invalid header value')
    expect(`${result.error}\n${logged.flat().map(String).join('\n')}`).not.toContain(SECRET)
  })
})

/**
 * An unpackaged run (development, tests, screenshots) encrypts with a keychain
 * the installed app does not have. Its profile is its own by default, but
 * GENOFFICE_USER_DATA can point it at any folder, the installed app's
 * included: every test below puts both in ONE folder, which is that case. The
 * two must then not read, move or replace each other's image host.
 */
describe('an unpackaged run and the installed app, in one profile folder', () => {
  const DEV_SECRET = 'fake-dev-token-111'
  const DEV_HOST = { kind: 'smms', token: DEV_SECRET }
  const NO_HOST = { config: null, usable: false, storage: 'none' }

  /** the installed app's file as an earlier version left it: the key in plain text */
  const plainInstalled = () =>
    writeFile(
      settingsPath(),
      JSON.stringify({ markdownTheme: 'default', imageHost: GITHUB }, null, 2),
    )

  /** the installed app's file with the key encrypted by the installed app */
  const encryptedInstalled = async () => {
    fake.packaged = true
    await invoke(MARKDOWN_CHANNELS.setMarkdownTheme, 'default')
    expect(await invoke<ImageHostSaveResult>(MARKDOWN_CHANNELS.setImageHost, GITHUB)).toMatchObject(
      { ok: true, storage: 'encrypted' },
    )
  }

  const filesIn = async () => (await readdir(fake.userData)).sort()

  /** everything an unpackaged run can do to its image host, and a paste on top */
  const everythingUnpackaged = async () => {
    fake.packaged = false
    expect(await invoke<ImageHostState>(MARKDOWN_CHANNELS.getImageHost)).toEqual(NO_HOST)
    expect(await invoke<ImageHostSaveResult>(MARKDOWN_CHANNELS.setImageHost, DEV_HOST)).toEqual({
      ok: true,
      usable: true,
      storage: 'encrypted',
    })
    const state = await invoke<ImageHostState>(MARKDOWN_CHANNELS.getImageHost)
    expect(state).toMatchObject({ usable: true, storage: 'encrypted' })
    expect(state.config).toMatchObject(DEV_HOST)
    let sent = ''
    vi.stubGlobal(
      'fetch',
      vi.fn(async (_url: string, init: { headers: Record<string, string> }) => {
        sent = init.headers.Authorization!
        return {
          ok: true,
          status: 200,
          headers: { get: () => null },
          text: async () => JSON.stringify({ success: true, data: { url: 'https://i.example/x' } }),
        }
      }),
    )
    expect(
      await invoke<ImageUploadResult>(MARKDOWN_CHANNELS.uploadImage, { base64: PNG, ext: 'png' }),
    ).toEqual({ ok: true, url: 'https://i.example/x' })
    // the run's own key went out, not the installed app's
    expect(sent).toContain(DEV_SECRET)
    expect(sent).not.toContain(SECRET)
    vi.unstubAllGlobals()
    await invoke(MARKDOWN_CHANNELS.setImageHost, null)
    expect(await invoke<ImageHostState>(MARKDOWN_CHANNELS.getImageHost)).toEqual(NO_HOST)
    await invoke(MARKDOWN_CHANNELS.setImageHost, DEV_HOST)
  }

  it('an unpackaged run leaves a plaintext key of the installed app where it is', async () => {
    await plainInstalled()
    const before = await rawSettings()

    await everythingUnpackaged()

    // not moved to a form only this run could read, and not rewritten at all
    expect((await rawSettings()).equals(before)).toBe(true)
    expect(await filesIn()).toEqual([DEV_IMAGE_HOST_FILE, 'markdown-settings.json'])

    // the installed app still finds its key, and moves it with its own keychain
    fake.packaged = true
    const state = await invoke<ImageHostState>(MARKDOWN_CHANNELS.getImageHost)
    expect(state).toMatchObject({ usable: true, storage: 'encrypted' })
    expect(state.config).toMatchObject(GITHUB)
    expect((await rawSettings()).includes(SECRET)).toBe(false)
  })

  it('an unpackaged run neither reads nor replaces an encrypted key of the installed app', async () => {
    await encryptedInstalled()
    const before = await rawSettings()
    for (const spy of Object.values(fake.safeStorage)) spy.mockClear()

    fake.packaged = false
    // it is not even tried: the entry is not this run's to decrypt
    expect(await invoke<ImageHostState>(MARKDOWN_CHANNELS.getImageHost)).toEqual(NO_HOST)
    expect(safeStorageCalls()).toBe(0)
    await everythingUnpackaged()

    expect((await rawSettings()).equals(before)).toBe(true)
    fake.packaged = true
    const state = await invoke<ImageHostState>(MARKDOWN_CHANNELS.getImageHost)
    expect(state).toMatchObject({ usable: true, storage: 'encrypted' })
    expect(state.config).toMatchObject(GITHUB)
  })

  it('a setting an unpackaged run changes in the shared file keeps the host entry as it was', async () => {
    for (const prepare of [plainInstalled, encryptedInstalled]) {
      await prepare()
      const hostBefore = JSON.stringify((await settings()).imageHost)

      fake.packaged = false
      await invoke(MARKDOWN_CHANNELS.setMarkdownTheme, 'notion-dark')
      await invoke(MARKDOWN_CHANNELS.setMarkdownPageSize, 'a4')

      const file = await settings()
      expect(file).toMatchObject({ markdownTheme: 'notion-dark', markdownPageSize: 'a4' })
      expect(JSON.stringify(file.imageHost)).toBe(hostBefore)
      await rm(settingsPath())
    }
  })

  it('the installed app leaves the file of an unpackaged run alone', async () => {
    fake.packaged = false
    await invoke(MARKDOWN_CHANNELS.setImageHost, DEV_HOST)
    const devBefore = await readFile(devHostPath())
    expect(devBefore.includes(DEV_SECRET)).toBe(false)

    fake.packaged = true
    // nothing of its own yet: the other run's host is not taken for it
    expect(await invoke<ImageHostState>(MARKDOWN_CHANNELS.getImageHost)).toEqual(NO_HOST)
    await expect(rawSettings()).rejects.toMatchObject({ code: 'ENOENT' })
    // moving a plaintext key, saving, clearing and saving again: all in its own file
    await plainInstalled()
    expect(await invoke<ImageHostState>(MARKDOWN_CHANNELS.getImageHost)).toMatchObject({
      storage: 'encrypted',
    })
    await invoke(MARKDOWN_CHANNELS.setImageHost, null)
    await invoke(MARKDOWN_CHANNELS.setImageHost, GITHUB)
    await invoke(MARKDOWN_CHANNELS.setMarkdownTheme, 'default')

    expect((await readFile(devHostPath())).equals(devBefore)).toBe(true)
    expect(await filesIn()).toEqual([DEV_IMAGE_HOST_FILE, 'markdown-settings.json'])

    // and each still reads its own
    expect((await invoke<ImageHostState>(MARKDOWN_CHANNELS.getImageHost)).config).toMatchObject(
      GITHUB,
    )
    fake.packaged = false
    expect((await invoke<ImageHostState>(MARKDOWN_CHANNELS.getImageHost)).config).toMatchObject(
      DEV_HOST,
    )
  })

  it('what the fake keychains stand for: neither can read what the other encrypted', async () => {
    // Were the two to share one entry, this is what would be lost: the reason they do not.
    await encryptedInstalled()
    const installed = (await settings()).imageHost
    fake.packaged = false
    await writeFile(devHostPath(), JSON.stringify({ imageHost: installed }))
    expect(await invoke<ImageHostState>(MARKDOWN_CHANNELS.getImageHost)).toMatchObject({
      usable: false,
      storage: 'unreadable',
    })
  })

  it('an unpackaged run that cannot encrypt writes nothing, in either file', async () => {
    await plainInstalled()
    const before = await rawSettings()
    fake.packaged = false
    vi.stubEnv('GENOFFICE_NO_SAFE_STORAGE', '1')
    expect(await invoke<ImageHostState>(MARKDOWN_CHANNELS.getImageHost)).toEqual(NO_HOST)
    expect(await invoke<ImageHostSaveResult>(MARKDOWN_CHANNELS.setImageHost, DEV_HOST)).toEqual({
      ok: false,
      reason: 'encryption-unavailable',
    })
    expect((await rawSettings()).equals(before)).toBe(true)
    expect(await filesIn()).toEqual(['markdown-settings.json'])
  })
})
