// Modified for ForaOffice from GenOffice v0.12.852.
// @vitest-environment node
import { mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { EventEmitter } from 'node:events'
import { join } from 'node:path'
import { afterEach, beforeEach, expect, it, vi } from 'vitest'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import type { WebContents } from 'electron'

type IpcHandler = (...args: unknown[]) => unknown
const state = vi.hoisted(() => ({
  root: '',
  handlers: new Map<string, IpcHandler>(),
  pick: vi.fn(),
}))

vi.mock('electron', () => ({
  app: {
    isPackaged: true,
    whenReady: () => new Promise<void>(() => {}),
    getPath: (name: string) => join(state.root, name),
    getAppPath: () => state.root,
    getVersion: () => '0.1',
    getName: () => 'GenOffice',
    on: vi.fn(),
  },
  BrowserWindow: class {
    static getFocusedWindow() {
      return null
    }
    static fromWebContents() {
      return null
    }
    static getAllWindows() {
      return []
    }
  },
  WebContentsView: class {},
  Menu: { buildFromTemplate: () => ({}), setApplicationMenu: vi.fn() },
  dialog: { showSaveDialog: state.pick, showOpenDialog: state.pick },
  ipcMain: {
    handle: (name: string, handler: IpcHandler) => state.handlers.set(name, handler),
    on: vi.fn(),
    removeHandler: vi.fn(),
  },
  shell: {},
  clipboard: {},
  nativeImage: {},
  net: {},
  session: {},
  webContents: {},
  protocol: { registerSchemesAsPrivileged: vi.fn() },
}))

beforeEach(async () => {
  vi.resetModules()
  state.root = mkdtempSync(join(tmpdir(), 'genoffice-save-as-'))
  for (const dir of ['userData', 'documents', 'picked']) mkdirSync(join(state.root, dir))
  state.handlers.clear()
  state.pick.mockReset()
  const { registerDocsIpc } = await import('../src/main/docs-main')
  registerDocsIpc()
}, 30000)

afterEach(() => rmSync(state.root, { recursive: true, force: true }))

const blocker = () => join(state.root, 'documents', 'GenOffice')

it.each(['did-start-navigation', 'render-process-gone'])(
  'revokes picked image targets and outstanding pickers on %s',
  async (eventName) => {
    const sender = Object.assign(new EventEmitter(), {
      id: 81,
      mainFrame: {},
      isDestroyed: () => false,
      getOwnerBrowserWindow: () => null,
    })
    const event = { sender, senderFrame: sender.mainFrame }
    const answer = { canceled: false, filePaths: [join(state.root, 'picked')] }
    state.pick.mockResolvedValueOnce(answer)
    const pick = () =>
      state.handlers.get('docs:pick-export-images-target')!(event) as Promise<{
        pdfPath: string
      } | null>
    const target = await pick()
    let choose!: () => void
    state.pick.mockImplementationOnce(
      () =>
        new Promise((resolve) => {
          choose = () => resolve(answer)
        }),
    )
    const later = pick()
    sender.emit(eventName, { isMainFrame: true, isSameDocument: false })
    choose()
    expect(await later).toBeNull()
    expect(
      await state.handlers.get('docs:take-export-pdf')!(event, target!.pdfPath, true),
    ).toMatchObject({ ok: false })
  },
)
const selected = () => join(state.root, 'picked', 'saved.docx')
const documentBytes = () => buildDocx({ bodyXml: '<w:p><w:r><w:t>Save fixture</w:t></w:r></w:p>' })

async function saveAs(bytes: Uint8Array, source: string | null = null) {
  const sender = {
    id: 71,
    send: vi.fn(),
    isDestroyed: () => false,
    getOwnerBrowserWindow: () => null,
  }
  return state.handlers.get('docs:save-as')!(
    { sender },
    'Draft.docx',
    bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength),
    source,
  )
}

it('opens Save As despite a real blocking file at the default folder and writes only the chosen file', async () => {
  writeFileSync(blocker(), 'blocking file')
  const bytes = await documentBytes()
  state.pick.mockResolvedValue({ canceled: false, filePath: selected() })
  expect(await saveAs(bytes)).toMatchObject({ ok: true, path: selected() })
  expect(state.pick).toHaveBeenCalledWith(expect.objectContaining({ defaultPath: 'Draft.docx' }))
  expect(readFileSync(selected())).toEqual(Buffer.from(bytes))
  expect(readFileSync(blocker(), 'utf8')).toBe('blocking file')
})

it('preserves the opened document location without resolving an unusable default', async () => {
  writeFileSync(blocker(), 'blocking file')
  const bytes = await documentBytes()
  const source = join(state.root, 'picked', 'source.docx')
  writeFileSync(source, bytes)
  state.pick.mockResolvedValue({ canceled: false, filePath: selected() })
  expect(await saveAs(bytes, source)).toMatchObject({ ok: true, path: selected() })
  expect(state.pick).toHaveBeenCalledWith(
    expect.objectContaining({ defaultPath: join(state.root, 'picked', 'Draft.docx') }),
  )
  expect(readFileSync(source)).toEqual(Buffer.from(bytes))
  expect(readFileSync(selected())).toEqual(Buffer.from(bytes))
})

it('allows cancellation when the default folder is blocked without writing a document', async () => {
  writeFileSync(blocker(), 'blocking file')
  state.pick.mockResolvedValue({ canceled: true, filePath: '' })
  expect(await saveAs(await documentBytes())).toEqual({ ok: false })
  expect(readFileSync(blocker(), 'utf8')).toBe('blocking file')
})

it('continues using a valid configured default as the initial suggestion', async () => {
  const custom = join(state.root, 'custom')
  writeFileSync(
    join(state.root, 'userData', 'app-settings.json'),
    JSON.stringify({ defaultSaveDir: custom }),
  )
  state.pick.mockResolvedValue({ canceled: false, filePath: selected() })
  expect(await saveAs(await documentBytes())).toMatchObject({ ok: true, path: selected() })
  expect(state.pick).toHaveBeenCalledWith(
    expect.objectContaining({ defaultPath: join(custom, 'Draft.docx') }),
  )
})

it.each(['docs:save-as', 'docs:save-new', 'docs:save-to'])(
  'reports the committed file effect after %s loses its document, without deleting a subsequent external write',
  async (channel) => {
    const main = await import('../src/main/docs-main')
    const atomic = await import('../src/main/atomic-write')
    const write = atomic.atomicWriteFile
    const sender = {
      id: 71,
      send: vi.fn(),
      isDestroyed: () => false,
      getOwnerBrowserWindow: () => null,
    }
    const bytes = await documentBytes()
    const buffer = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength)
    const external = Buffer.from('A later write by another application')
    let actualPath = ''
    state.pick.mockResolvedValue({ canceled: false, filePath: selected() })
    main.authorizeMcpDocWrite(sender.id, selected())
    const intercepted = vi
      .spyOn(atomic, 'atomicWriteFile')
      .mockImplementationOnce(async (...args) => {
        await write(...args)
        actualPath = args[0]
        writeFileSync(actualPath, external)
        main.teardownDocsRenderer(sender as unknown as WebContents)
      })
    try {
      const args =
        channel === 'docs:save-to' ? [selected(), buffer, false, null] : ['Draft.docx', buffer]
      expect(await state.handlers.get(channel)!({ sender }, ...args)).toMatchObject({
        ok: false,
        committed: true,
        errorCode: 'stale_target',
      })
      expect(readFileSync(actualPath)).toEqual(external)
    } finally {
      intercepted.mockRestore()
    }
  },
)
