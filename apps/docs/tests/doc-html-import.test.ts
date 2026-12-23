// @vitest-environment node
import { existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { afterAll, beforeAll, beforeEach, expect, it, vi } from 'vitest'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { getUiLang, setUiLang } from '@genoffice/i18n'

/**
 * A .doc is opened by what it holds: a page goes through the html2docx chain
 * (stubbed here, it needs a browser) into the .docx copy the user picked, and
 * a format without a reader is named.
 */
type IpcHandler = (...args: unknown[]) => unknown
const state = vi.hoisted(() => ({
  root: '',
  handlers: new Map<string, IpcHandler>(),
  openDialog: vi.fn(),
  saveDialog: vi.fn(),
  message: vi.fn(),
  /** what the hidden window was given to render */
  rendered: [] as string[],
  converted: null as Uint8Array | null,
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
      return { isDestroyed: () => false }
    }
    static getAllWindows() {
      return []
    }
  },
  WebContentsView: class {},
  Menu: { buildFromTemplate: () => ({}), setApplicationMenu: vi.fn() },
  dialog: {
    showOpenDialog: state.openDialog,
    showSaveDialog: state.saveDialog,
    showMessageBox: state.message,
  },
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
  webContents: { fromId: () => ({}) },
  protocol: { registerSchemesAsPrivileged: vi.fn() },
}))

vi.mock('../../../packages/html2docx/src/drivers/electron', () => ({
  ElectronBrowserDriver: {
    create: async () => ({ close: async () => {}, isWindowDestroyed: () => false }),
  },
}))
vi.mock('../../../packages/html2docx/src', () => ({
  convertHtmlToDocx: async ({ url }: { url: string }) => {
    state.rendered.push(readFileSync(fileURLToPath(url), 'utf8'))
    if (!state.converted) throw new Error('the page did not render')
    return { docx: state.converted }
  },
}))

const PAGE =
  '<html><head><meta charset="utf-8" /></head><body><table><tr><td>Record form</td></tr></table></body></html>'
const RTF = '{\\rtf1\\ansi\\pard Record form\\par}'
const sender = { id: 71, send: vi.fn(), isDestroyed: () => false }
const copy = () => join(state.root, 'picked', 'record.docx')

beforeAll(async () => {
  state.root = mkdtempSync(join(tmpdir(), 'genoffice-doc-html-'))
  for (const dir of ['userData', 'documents', 'picked']) mkdirSync(join(state.root, dir))
  const { registerDocsIpc } = await import('../src/main/docs-main')
  registerDocsIpc()
}, 60_000)

afterAll(() => rmSync(state.root, { recursive: true, force: true }))

beforeEach(async () => {
  rmSync(copy(), { force: true })
  state.rendered.length = 0
  state.converted = await buildDocx({ bodyXml: '<w:p><w:r><w:t>Record form</w:t></w:r></w:p>' })
  state.saveDialog.mockReset().mockResolvedValue({ canceled: false, filePath: copy() })
  state.message.mockReset().mockResolvedValue({ response: 0, checkboxChecked: false })
})

/** picks a file with this content in the dialog of the channel */
async function pick(
  channel: 'docs:open' | 'docs:open-template',
  name: string,
  content: string | Buffer,
) {
  const source = join(state.root, 'picked', name)
  writeFileSync(source, content)
  state.openDialog.mockResolvedValue({ canceled: false, filePaths: [source] })
  const opened = await state.handlers.get(channel)!({ sender })
  expect(readFileSync(source)).toEqual(Buffer.from(content as string))
  return opened
}

const errors = () =>
  state.message.mock.calls
    .map(([, options]) => options as { type: string; detail: string })
    .filter(({ type }) => type === 'error')
    .map(({ detail }) => detail)

it('opens a .doc that holds HTML as the .docx copy the user picked', async () => {
  const opened = await pick('docs:open', 'record.doc', PAGE)
  expect(opened).toMatchObject({ path: copy(), name: 'record.docx' })
  // with its scripts turned off
  expect(state.rendered).toEqual([
    expect.stringMatching(
      /^\ufeff<meta http-equiv="Content-Security-Policy" content="default-src 'none'/,
    ),
  ])
  expect(state.rendered[0]).toContain(PAGE)
  expect(readFileSync(copy())).toEqual(Buffer.from(state.converted!))
  expect(errors()).toEqual([])
})

it('reads a page that names no charset in the one of the UI language', async () => {
  const lang = getUiLang()
  setUiLang('zh')
  try {
    await pick('docs:open', 'record.doc', Buffer.from('<div>\xd6\xd0\xce\xc4</div>', 'latin1'))
  } finally {
    setUiLang(lang)
  }
  expect(state.rendered[0]).toContain('<div>\u4e2d\u6587</div>')
})

it('starts a document from a .dot that holds HTML', async () => {
  const opened = await pick('docs:open-template', 'record.dot', PAGE)
  expect(opened).toMatchObject({ path: '', name: 'record.dot', template: true })
  expect(state.rendered).toHaveLength(1)
  expect(state.saveDialog).not.toHaveBeenCalled()
})

it.each(['docs:open', 'docs:open-template'] as const)(
  '%s names RTF, which has no reader, and writes nothing',
  async (channel) => {
    expect(await pick(channel, 'record.dot', RTF)).toBeNull()
    expect(errors()).toEqual([expect.stringMatching(/^record\.dot: .*RTF.*\.docx/)])
    expect(state.rendered).toEqual([])
    expect(existsSync(copy())).toBe(false)
  },
)

it('reports a page that does not render as unreadable and writes nothing', async () => {
  state.converted = null
  vi.spyOn(console, 'warn').mockImplementation(() => {})
  expect(await pick('docs:open', 'record.doc', PAGE)).toBeNull()
  expect(errors()).toHaveLength(1)
  expect(errors()[0]).not.toContain('RTF')
  expect(existsSync(copy())).toBe(false)
})

it('still converts the HTML of a w:altChunk for the renderer', async () => {
  const convert = state.handlers.get('docs:altchunk-html-to-docx')!
  expect(await convert({ sender }, '<p>chunk</p>')).toBe(state.converted)
  expect(state.rendered).toEqual(['\ufeff<p>chunk</p>'])
  expect(await convert({ sender }, ' ')).toBeNull()
  expect(await convert({ sender }, 42)).toBeNull()
})
