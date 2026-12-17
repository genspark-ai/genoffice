/**
 * The slice of Electron's API that the PDF back end (src/main) and its bridge
 * (src/preload) use, implemented inside the page. Both halves run in
 * the same window: `ipcRenderer.invoke` calls the handler `ipcMain.handle`
 * registered, with arguments and results structured-cloned as Electron's IPC
 * would, and `webContents.send` dispatches to `ipcRenderer.on` listeners on a
 * later task. There is one "web contents" (id 1): the page.
 *
 * Dialogs go to the host (a PDF to open or insert) or a plain file input
 * (several PDFs, certificates, attachments), and through the paths
 * src/browser/files.ts keeps; message boxes are drawn in the page. Nothing
 * here reaches the network.
 */
import { basename } from 'node:path'
import { readFileSync } from 'node:fs'
import { getHost } from '@genoffice/host'
import {
  adoptHostDocument,
  adoptLocalFile,
  newDocumentPath,
  newExportDir,
  newExportPath,
} from './files'
import {
  pickLocalFiles,
  showMessageBox as drawMessageBox,
  type MessageBoxOptions,
  type MessageBoxReturnValue,
} from '@genoffice/ui/message-box'

// ── web contents: the page ───────────────────────────────────────────────

type ContentsEvent = 'destroyed' | 'unresponsive' | string

export class PageContents {
  readonly id = 1
  private readonly listeners = new Map<string, Set<(...args: any[]) => void>>()

  send(channel: string, ...args: any[]): void {
    const cloned = args.map(cloneForIpc)
    setTimeout(() => ipcRenderer.emit(channel, cloned), 0)
  }
  isDestroyed(): boolean {
    return false
  }
  isLoading(): boolean {
    return false
  }
  on(event: ContentsEvent, listener: (...args: any[]) => void): this {
    let set = this.listeners.get(event)
    if (!set) this.listeners.set(event, (set = new Set()))
    set.add(listener)
    return this
  }
  once(event: ContentsEvent, listener: (...args: any[]) => void): this {
    return this.on(event, listener)
  }
  off(event: ContentsEvent, listener: (...args: any[]) => void): this {
    this.listeners.get(event)?.delete(listener)
    return this
  }
  removeListener(event: ContentsEvent, listener: (...args: any[]) => void): this {
    return this.off(event, listener)
  }
  focus(): void {
    window.focus()
  }
  reload(): void {
    window.location.reload()
  }
  setWindowOpenHandler(_handler: unknown): void {}
  getOSProcessId(): number {
    return 0
  }
  forcefullyCrashRenderer(): void {}
  getMediaSourceId(): string {
    return ''
  }
  async getPrintersAsync(): Promise<Array<{ name: string; displayName: string }>> {
    return []
  }
  /** the page's CSP forbids eval; callers (complex-script width refinement) fall back */
  async executeJavaScript(_code: string): Promise<unknown> {
    throw new Error('executeJavaScript is not available in the browser.')
  }
  copy(): void {
    document.execCommand('copy')
  }
  cut(): void {
    document.execCommand('cut')
  }
  /**
   * A script cannot make the browser paste: what the clipboard holds goes into
   * the focused text as a typed edit, which the editor's undo keeps.
   */
  paste(): void {
    void pasteIntoFocus(false)
  }
  pasteAndMatchStyle(): void {
    void pasteIntoFocus(true)
  }
}

async function pasteIntoFocus(plain: boolean): Promise<void> {
  const target = document.activeElement
  await clipboard.syncFromSystem()
  if (document.activeElement !== target) return
  const html = plain ? '' : clipboard.readHTML()
  const text = clipboard.readText()
  if (html) document.execCommand('insertHTML', false, html)
  else if (text) document.execCommand('insertText', false, text)
}

export type WebContents = PageContents
const page = new PageContents()

export const webContents = {
  fromId(id: number): PageContents | undefined {
    return id === page.id ? page : undefined
  },
  getAllWebContents(): PageContents[] {
    return [page]
  },
  getFocusedWebContents(): PageContents {
    return page
  },
}

// ── the window ───────────────────────────────────────────────────────────

export class BrowserWindow {
  readonly webContents = page
  readonly id = 1
  constructor(_options?: unknown) {}
  static fromWebContents(_wc: unknown): BrowserWindow {
    return pageWindow
  }
  static getFocusedWindow(): BrowserWindow {
    return pageWindow
  }
  static getAllWindows(): BrowserWindow[] {
    return [pageWindow]
  }
  isDestroyed(): boolean {
    return false
  }
  destroy(): void {}
  close(): void {}
  show(): void {}
  hide(): void {}
  focus(): void {
    window.focus()
  }
  setTitle(title: string): void {
    document.title = title
  }
  getTitle(): string {
    return document.title
  }
  isFullScreen(): boolean {
    return !!document.fullscreenElement
  }
  setFullScreen(on: boolean): void {
    if (on && !document.fullscreenElement) void document.documentElement.requestFullscreen?.()
    if (!on && document.fullscreenElement) void document.exitFullscreen?.()
  }
  isSimpleFullScreen(): boolean {
    return this.isFullScreen()
  }
  setSimpleFullScreen(on: boolean): void {
    this.setFullScreen(on)
  }
  setFullScreenable(_on: boolean): void {}
  getMediaSourceId(): string {
    return ''
  }
  async loadFile(_path: string): Promise<void> {
    throw new Error('Opening another window is not available in the browser.')
  }
  async loadURL(_url: string): Promise<void> {
    throw new Error('Opening another window is not available in the browser.')
  }
}
const pageWindow = new BrowserWindow()

// ── IPC ──────────────────────────────────────────────────────────────────

/** what Electron's structured-clone IPC would let through */
function cloneForIpc<T>(value: T): T {
  if (value === undefined || value === null || typeof value !== 'object') return value
  return structuredClone(value)
}

export interface IpcMainInvokeEvent {
  sender: PageContents
  senderFrame: null
}
export interface IpcMainEvent extends IpcMainInvokeEvent {
  returnValue: unknown
  reply(channel: string, ...args: any[]): void
}
type InvokeHandler = (event: IpcMainInvokeEvent, ...args: any[]) => unknown
type MainListener = (event: IpcMainEvent, ...args: any[]) => void

const handlers = new Map<string, InvokeHandler>()
const mainListeners = new Map<string, Set<MainListener>>()

export interface IpcMain {
  handle(channel: string, handler: InvokeHandler): void
  handleOnce(channel: string, handler: InvokeHandler): void
  removeHandler(channel: string): void
  on(channel: string, listener: MainListener): IpcMain
  once(channel: string, listener: MainListener): IpcMain
  removeListener(channel: string, listener: MainListener): IpcMain
  removeAllListeners(channel?: string): IpcMain
}

export const ipcMain: IpcMain = {
  handle(channel: string, handler: InvokeHandler): void {
    if (handlers.has(channel))
      throw new Error(`Attempted to register a second handler for '${channel}'`)
    handlers.set(channel, handler)
  },
  handleOnce(channel: string, handler: InvokeHandler): void {
    ipcMain.handle(channel, (event, ...args) => {
      handlers.delete(channel)
      return handler(event, ...args)
    })
  },
  removeHandler(channel: string): void {
    handlers.delete(channel)
  },
  on(channel: string, listener: MainListener): IpcMain {
    let set = mainListeners.get(channel)
    if (!set) mainListeners.set(channel, (set = new Set()))
    set.add(listener)
    return ipcMain
  },
  once(channel: string, listener: MainListener): IpcMain {
    const wrapped: MainListener = (event, ...args) => {
      mainListeners.get(channel)?.delete(wrapped)
      listener(event, ...args)
    }
    return ipcMain.on(channel, wrapped)
  },
  removeListener(channel: string, listener: MainListener): IpcMain {
    mainListeners.get(channel)?.delete(listener)
    return ipcMain
  },
  removeAllListeners(channel?: string): IpcMain {
    if (channel) mainListeners.delete(channel)
    else mainListeners.clear()
    return ipcMain
  },
}

export interface IpcRendererEvent {
  sender: IpcRenderer
}
type RendererListener = (event: IpcRendererEvent, ...args: any[]) => void
const rendererListeners = new Map<string, Set<RendererListener>>()

export interface IpcRenderer {
  invoke(channel: string, ...args: any[]): Promise<any>
  send(channel: string, ...args: any[]): void
  on(channel: string, listener: RendererListener): IpcRenderer
  once(channel: string, listener: RendererListener): IpcRenderer
  removeListener(channel: string, listener: RendererListener): IpcRenderer
  removeAllListeners(channel: string): IpcRenderer
  emit(channel: string, args: unknown[]): void
}

export const ipcRenderer: IpcRenderer = {
  async invoke(channel: string, ...args: any[]): Promise<any> {
    const handler = handlers.get(channel)
    if (!handler) throw new Error(`No handler registered for '${channel}'`)
    // a task boundary, as a real IPC round trip has: the caller's state settles first
    await Promise.resolve()
    const result = await handler({ sender: page, senderFrame: null }, ...args.map(cloneForIpc))
    return cloneForIpc(result)
  },
  send(channel: string, ...args: any[]): void {
    const set = mainListeners.get(channel)
    if (!set?.size) return
    const cloned = args.map(cloneForIpc)
    setTimeout(() => {
      const event: IpcMainEvent = {
        sender: page,
        senderFrame: null,
        returnValue: undefined,
        reply: (replyChannel, ...replyArgs) => page.send(replyChannel, ...replyArgs),
      }
      for (const listener of [...set]) listener(event, ...cloned)
    }, 0)
  },
  on(channel: string, listener: RendererListener): IpcRenderer {
    let set = rendererListeners.get(channel)
    if (!set) rendererListeners.set(channel, (set = new Set()))
    set.add(listener)
    return ipcRenderer
  },
  once(channel: string, listener: RendererListener): IpcRenderer {
    const wrapped: RendererListener = (event, ...args) => {
      rendererListeners.get(channel)?.delete(wrapped)
      listener(event, ...args)
    }
    return ipcRenderer.on(channel, wrapped)
  },
  removeListener(channel: string, listener: RendererListener): IpcRenderer {
    rendererListeners.get(channel)?.delete(listener)
    return ipcRenderer
  },
  removeAllListeners(channel: string): IpcRenderer {
    rendererListeners.delete(channel)
    return ipcRenderer
  },
  /** dispatch from webContents.send */
  emit(channel: string, args: unknown[]): void {
    const set = rendererListeners.get(channel)
    if (!set) return
    for (const listener of [...set]) listener({ sender: ipcRenderer }, ...args)
  },
}

export const contextBridge = {
  exposeInMainWorld(name: string, api: unknown): void {
    ;(window as unknown as Record<string, unknown>)[name] = api
  },
}

// ── app ──────────────────────────────────────────────────────────────────

export const app = {
  isPackaged: true,
  getPath(_name: string): string {
    return '/tmp'
  },
  getAppPath(): string {
    return '/app'
  },
  getName(): string {
    return 'PDF'
  },
  getVersion(): string {
    return '0.1.0'
  },
  whenReady(): Promise<void> {
    return Promise.resolve()
  },
  isEmojiPanelSupported(): boolean {
    return false
  },
  showEmojiPanel(): void {},
  getAppMetrics(): unknown[] {
    return []
  },
  getGPUFeatureStatus(): Record<string, string> {
    return {}
  },
  addRecentDocument(_path: string): void {},
}

// ── dialogs ──────────────────────────────────────────────────────────────

export interface FileFilter {
  name: string
  extensions: string[]
}
export interface OpenDialogOptions {
  title?: string
  defaultPath?: string
  buttonLabel?: string
  filters?: FileFilter[]
  properties?: string[]
}
export interface SaveDialogOptions {
  title?: string
  defaultPath?: string
  buttonLabel?: string
  filters?: FileFilter[]
}
export interface OpenDialogReturnValue {
  canceled: boolean
  filePaths: string[]
}
export interface SaveDialogReturnValue {
  canceled: boolean
  filePath: string
}

/** Electron's (parent?, options) overloads */
function optionsOf<T>(a: unknown, b: unknown): T {
  return (b ?? a) as T
}

function extensionsOf(filters: FileFilter[] | undefined): string[] {
  return (filters ?? []).flatMap((f) => f.extensions.map((e) => e.toLowerCase()))
}

async function showOpenDialog(a: unknown, b?: unknown): Promise<OpenDialogReturnValue> {
  const options = optionsOf<OpenDialogOptions>(a, b)
  const properties = options.properties ?? []
  // a folder for an export of several files: the files leave one by one through the host
  if (properties.includes('openDirectory')) return { canceled: false, filePaths: [newExportDir()] }
  const extensions = extensionsOf(options.filters)
  // one PDF (to insert, replace pages from, compare with) comes from where the
  // user's documents are; several at once (merge) from the browser's picker
  const isPdfPick =
    extensions.length > 0 &&
    extensions.every((e) => e === 'pdf') &&
    !properties.includes('multiSelections')
  if (isPdfPick) {
    const doc = await getHost().pickDocument({
      accept: ['.pdf'],
      description: options.filters?.[0]?.name ?? 'PDF',
    })
    if (!doc) return { canceled: true, filePaths: [] }
    return { canceled: false, filePaths: [await adoptHostDocument(doc)] }
  }
  const files = await pickLocalFiles(extensions, properties.includes('multiSelections'))
  if (!files.length) return { canceled: true, filePaths: [] }
  const filePaths: string[] = []
  for (const file of files)
    filePaths.push(adoptLocalFile(file.name, new Uint8Array(await file.arrayBuffer())))
  return { canceled: false, filePaths }
}

async function showSaveDialog(a: unknown, b?: unknown): Promise<SaveDialogReturnValue> {
  const options = optionsOf<SaveDialogOptions>(a, b)
  const extensions = extensionsOf(options.filters)
  let name = basename(options.defaultPath || 'Document.pdf')
  const ext = name.includes('.') ? name.split('.').pop()!.toLowerCase() : ''
  if (!ext && extensions[0] && extensions[0] !== '*') name = `${name}.${extensions[0]}`
  const finalExt = name.split('.').pop()!.toLowerCase()
  // a PDF goes to the host as a new document when it is written; anything
  // else (an attachment, pictures) leaves as an export
  const filePath = finalExt === 'pdf' ? newDocumentPath(name) : newExportPath(name)
  return { canceled: false, filePath }
}

async function showMessageBox(a: unknown, b?: unknown): Promise<MessageBoxReturnValue> {
  return drawMessageBox(optionsOf<MessageBoxOptions>(a, b))
}

function showErrorBox(title: string, content: string): void {
  void drawMessageBox({ type: 'error', message: title, detail: content })
}

export const dialog = { showOpenDialog, showSaveDialog, showMessageBox, showErrorBox }
export type Dialog = typeof dialog

// ── clipboard and images ─────────────────────────────────────────────────

/** custom formats live in the page: only this app reads them */
const customFormats = new Map<string, Uint8Array>()
let lastImage: NativeImage | null = null
let lastText = ''
let lastHtml = ''

/**
 * What the system clipboard held when the page's own copy was last made: while it
 * still holds that, the page's copy (with its custom formats) is what a paste
 * reads; once it holds something else, another app or tab copied after us.
 * Only text and whether there is a picture are compared: the browser re-encodes
 * pictures and rewrites markup on the way through.
 */
let systemBaseline: string | null = null
/** settles once the baseline of the latest copy is known */
let baselineReady: Promise<void> = Promise.resolve()

interface SystemClip {
  signature: string
  text: string
  html: string
  png: Uint8Array | null
}

const signatureOf = (text: string, hasImage: boolean): string =>
  `${hasImage ? 'image' : ''}|${text}`

async function readSystemClipboard(): Promise<SystemClip | null> {
  if (typeof navigator === 'undefined' || !navigator.clipboard?.read) return null
  try {
    const items = await navigator.clipboard.read()
    let text = ''
    let html = ''
    let png: Uint8Array | null = null
    for (const item of items) {
      if (!text && item.types.includes('text/plain'))
        text = await (await item.getType('text/plain')).text()
      if (!html && item.types.includes('text/html'))
        html = await (await item.getType('text/html')).text()
      if (!png && item.types.includes('image/png'))
        png = new Uint8Array(await (await item.getType('image/png')).arrayBuffer())
    }
    return { signature: signatureOf(text, !!png), text, html, png }
  } catch {
    // no permission, or the page does not have the focus: keep what the page holds
    return null
  }
}

function rememberSystemWrite(write: Promise<void> | undefined): void {
  // a write that fails leaves the system clipboard as it was: that then stands for our copy
  const written = write ? write.then(() => true).catch(() => false) : Promise.resolve(false)
  baselineReady = written.then(async (ok) => {
    systemBaseline = ok ? null : ((await readSystemClipboard())?.signature ?? null)
  })
}

export const clipboard = {
  readText(): string {
    return lastText
  },
  readHTML(): string {
    return lastHtml
  },
  writeText(text: string): void {
    customFormats.clear()
    lastImage = null
    lastText = text
    lastHtml = ''
    rememberSystemWrite(navigator.clipboard?.writeText(text))
  },
  readBuffer(format: string): Buffer {
    return Buffer.from(customFormats.get(format) ?? new Uint8Array())
  },
  /** a format only this page reads: the system clipboard keeps what it holds, which stands for this copy */
  writeBuffer(format: string, bytes: Uint8Array): void {
    customFormats.set(format, Uint8Array.from(bytes))
    rememberSystemWrite(undefined)
  },
  readImage(): NativeImage {
    return lastImage ?? nativeImage.createEmpty()
  },
  availableFormats(): string[] {
    return [
      ...customFormats.keys(),
      ...(lastImage ? ['image/png'] : []),
      ...(lastText ? ['text/plain'] : []),
    ]
  },
  write(data: { text?: string; html?: string; image?: NativeImage }): void {
    customFormats.clear()
    lastImage = data.image && !data.image.isEmpty() ? data.image : null
    lastText = data.text ?? ''
    lastHtml = data.html ?? ''
    const items: Record<string, Blob> = {}
    if (data.html) items['text/html'] = new Blob([data.html], { type: 'text/html' })
    if (data.text) items['text/plain'] = new Blob([data.text], { type: 'text/plain' })
    if (lastImage)
      items['image/png'] = new Blob([lastImage.toPNG() as BlobPart], { type: 'image/png' })
    const write =
      Object.keys(items).length && typeof ClipboardItem !== 'undefined'
        ? navigator.clipboard?.write([new ClipboardItem(items)])
        : undefined
    rememberSystemWrite(write)
  },
  clear(): void {
    customFormats.clear()
    lastImage = null
    lastText = ''
    lastHtml = ''
    rememberSystemWrite(navigator.clipboard?.writeText(''))
  },
  /**
   * Before a paste reads the clipboard: what another app or tab copied since the
   * page's own copy replaces it. Reading needs the page's focus and the
   * browser's clipboard permission; without them the page's copy stays.
   */
  async syncFromSystem(): Promise<void> {
    await baselineReady
    const system = await readSystemClipboard()
    if (!system) return
    // no baseline: the system clipboard holds what the page last wrote to it
    const ours = systemBaseline ?? signatureOf(lastText, !!lastImage)
    if (system.signature === ours) return
    if (!system.text && !system.png) return
    customFormats.clear()
    lastText = system.text
    lastHtml = system.html
    lastImage = system.png ? nativeImage.createFromBuffer(Buffer.from(system.png)) : null
    systemBaseline = system.signature
  },
}

function imageSize(bytes: Uint8Array): { width: number; height: number } {
  const b = bytes
  // PNG: IHDR width/height
  if (b.length > 24 && b[0] === 0x89 && b[1] === 0x50 && b[2] === 0x4e && b[3] === 0x47) {
    const view = new DataView(b.buffer, b.byteOffset, b.byteLength)
    return { width: view.getUint32(16), height: view.getUint32(20) }
  }
  // GIF: logical screen size
  if (b.length > 10 && b[0] === 0x47 && b[1] === 0x49 && b[2] === 0x46) {
    return { width: b[6]! | (b[7]! << 8), height: b[8]! | (b[9]! << 8) }
  }
  // BMP
  if (b.length > 26 && b[0] === 0x42 && b[1] === 0x4d) {
    const view = new DataView(b.buffer, b.byteOffset, b.byteLength)
    return { width: Math.abs(view.getInt32(18, true)), height: Math.abs(view.getInt32(22, true)) }
  }
  // JPEG: the first start-of-frame marker
  if (b.length > 4 && b[0] === 0xff && b[1] === 0xd8) {
    let at = 2
    while (at + 9 < b.length) {
      if (b[at] !== 0xff) {
        at++
        continue
      }
      const marker = b[at + 1]!
      const length = (b[at + 2]! << 8) | b[at + 3]!
      if (
        marker >= 0xc0 &&
        marker <= 0xcf &&
        marker !== 0xc4 &&
        marker !== 0xc8 &&
        marker !== 0xcc
      ) {
        return { height: (b[at + 5]! << 8) | b[at + 6]!, width: (b[at + 7]! << 8) | b[at + 8]! }
      }
      at += 2 + length
    }
  }
  // WebP (VP8X / VP8 / VP8L)
  if (b.length > 30 && b[0] === 0x52 && b[1] === 0x49 && b[8] === 0x57 && b[9] === 0x45) {
    const chunk = String.fromCharCode(b[12]!, b[13]!, b[14]!, b[15]!)
    if (chunk === 'VP8X')
      return {
        width: 1 + (b[24]! | (b[25]! << 8) | (b[26]! << 16)),
        height: 1 + (b[27]! | (b[28]! << 8) | (b[29]! << 16)),
      }
    if (chunk === 'VP8 ')
      return { width: (b[26]! | (b[27]! << 8)) & 0x3fff, height: (b[28]! | (b[29]! << 8)) & 0x3fff }
    if (chunk === 'VP8L') {
      const bits = b[21]! | (b[22]! << 8) | (b[23]! << 16) | (b[24]! << 24)
      return { width: (bits & 0x3fff) + 1, height: ((bits >> 14) & 0x3fff) + 1 }
    }
  }
  return { width: 0, height: 0 }
}

export class NativeImage {
  constructor(private readonly bytes: Uint8Array) {}
  isEmpty(): boolean {
    return this.bytes.length === 0 || this.getSize().width === 0
  }
  getSize(): { width: number; height: number } {
    return imageSize(this.bytes)
  }
  getAspectRatio(): number {
    const { width, height } = this.getSize()
    return height ? width / height : 1
  }
  /** the bytes as given: callers hand PNG in where they later read PNG back */
  toPNG(): Buffer {
    return Buffer.from(this.bytes)
  }
  toJPEG(_quality: number): Buffer {
    return Buffer.from(this.bytes)
  }
  toDataURL(): string {
    return `data:image/png;base64,${Buffer.from(this.bytes).toString('base64')}`
  }
  resize(_options: unknown): NativeImage {
    return this
  }
  crop(_rect: unknown): NativeImage {
    return this
  }
}

export const nativeImage = {
  createEmpty(): NativeImage {
    return new NativeImage(new Uint8Array())
  },
  createFromBuffer(bytes: Uint8Array): NativeImage {
    return new NativeImage(Uint8Array.from(bytes))
  },
  createFromPath(path: string): NativeImage {
    try {
      return new NativeImage(new Uint8Array(readFileSync(path)))
    } catch {
      return nativeImage.createEmpty()
    }
  },
  createFromDataURL(url: string): NativeImage {
    const comma = url.indexOf(',')
    return new NativeImage(Buffer.from(url.slice(comma + 1), 'base64'))
  },
  async createThumbnailFromPath(_path: string, _size: unknown): Promise<NativeImage> {
    throw new Error('No thumbnail available.')
  },
}

// ── shell, screen, session, menus: the page has none of these ───────────

const SAFE_URL = /^(https?:|mailto:)/i

export const shell = {
  async openPath(_path: string): Promise<string> {
    return 'Opening files is not available in the browser.'
  },
  showItemInFolder(_path: string): void {},
  /** a link the user clicked: the browser opens it, the app itself fetches nothing */
  async openExternal(url: string): Promise<void> {
    if (SAFE_URL.test(url)) window.open(url, '_blank', 'noopener,noreferrer')
  },
}

export const systemPreferences = {
  getMediaAccessStatus(_type: string): string {
    return 'granted'
  },
  async askForMediaAccess(_type: string): Promise<boolean> {
    return true
  },
}

export const Menu = {
  getApplicationMenu(): null {
    return null
  },
}

export type { MessageBoxOptions }
export type PrintToPDFOptions = Record<string, unknown>
