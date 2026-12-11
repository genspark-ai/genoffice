import { DRAW_NAME } from '../shared/name'
import {
  BrowserWindow,
  WebContentsView,
  dialog,
  ipcMain,
  type OpenDialogOptions,
  type WebContents,
} from 'electron'
import { open, readFile, realpath, stat } from 'node:fs/promises'
import { basename, dirname, extname, join } from 'node:path'
import { atomicWriteFile } from '@genoffice/electron-utils'
import { DRAW_CHANNELS as ipc, type ImportedFile, type Theme } from '../shared/api'
import {
  DRAW_EXTENSION,
  MAX_DRAW_BYTES,
  blankDrawDoc,
  drawDocSchema,
  encodeDrawDoc,
  type DrawDoc,
} from '../shared/doc'

interface Runtime {
  preloadPath: string
  rendererFile: string
  rendererUrl?: string
  language(): string
  theme(): Theme
  aiModelSettings?: boolean
  defaultDir(): string
  saved?(wc: WebContents, filePath: string): void
}

interface Session {
  path?: string
  folder?: string
  doc: DrawDoc
  saved: DrawDoc
  loaded: Promise<void>
  modified?: number
  saving?: Promise<boolean>
}

const sessions = new Map<number, Session>()
const savingPaths = new Set<string>()
let runtime: Runtime

export function configureDraw(options: Runtime): void {
  runtime = options
}

async function loadFile(session: Session, path: string): Promise<void> {
  const file = await open(path, 'r')
  try {
    const details = await file.stat()
    if (!details.isFile() || details.size > MAX_DRAW_BYTES)
      throw new Error('Invalid draw document size.')
    const bytes = Buffer.alloc(details.size)
    const { bytesRead } = await file.read(bytes, 0, bytes.length, 0)
    if (bytesRead !== details.size || (await file.stat()).mtimeMs !== details.mtimeMs) {
      throw new Error('The draw document changed while opening.')
    }
    session.doc = session.saved = drawDocSchema.parse(JSON.parse(bytes.toString('utf8')))
    session.modified = details.mtimeMs
  } finally {
    await file.close()
  }
}

export function createDrawView(path?: string, folder?: string): WebContentsView {
  const view = new WebContentsView({
    webPreferences: {
      preload: runtime.preloadPath,
      sandbox: true,
      contextIsolation: true,
      nodeIntegration: false,
    },
  })
  const wc = view.webContents
  const initial = blankDrawDoc(DRAW_NAME)
  const session: Session = {
    path,
    folder,
    doc: initial,
    saved: initial,
    loaded: Promise.resolve(),
  }
  if (path) {
    session.loaded = loadFile(session, path)
    // Keep failures for load IPC even if reading finishes before the renderer mounts.
    void session.loaded.catch(() => {})
  }
  sessions.set(wc.id, session)
  const id = wc.id
  wc.once('destroyed', () => sessions.delete(id))
  wc.setWindowOpenHandler(() => ({ action: 'deny' }))
  wc.on('will-navigate', (event) => event.preventDefault())
  const loading =
    runtime.rendererUrl && /^(?:https?|genoffice-app):/.test(runtime.rendererUrl)
      ? wc.loadURL(runtime.rendererUrl)
      : wc.loadFile(runtime.rendererFile)
  void loading.catch((error: unknown) => {
    if (!wc.isDestroyed()) console.error('[draw] Failed to load renderer:', error)
  })
  return view
}

function activeSession(wc: WebContents): Session {
  const session = sessions.get(wc.id)
  if (!session) throw new Error('Draw session is unavailable.')
  return session
}

export function registerDrawIpc(): void {
  ipcMain.handle(ipc.load, async ({ sender, senderFrame }) => {
    if (senderFrame !== sender.mainFrame) throw new Error('Invalid draw frame.')
    const session = activeSession(sender)
    await session.loaded
    return {
      doc: session.doc,
      path: session.path,
      language: runtime.language(),
      theme: runtime.theme(),
      aiModelSettings: runtime.aiModelSettings,
    }
  })
  ipcMain.on(ipc.update, ({ sender, senderFrame }, doc: unknown) => {
    const session = sessions.get(sender.id)
    if (!session || senderFrame !== sender.mainFrame) return
    const value = drawDocSchema.safeParse(doc)
    if (value.success) session.doc = value.data
  })
  ipcMain.handle(ipc.save, (event, asCopy: unknown) => {
    if (event.senderFrame !== event.sender.mainFrame) return false
    return saveDraw(event.sender, asCopy === true)
  })
  ipcMain.handle(ipc.importFile, async (event): Promise<ImportedFile | null> => {
    if (event.senderFrame !== event.sender.mainFrame) return null
    const win = BrowserWindow.fromWebContents(event.sender)
    const options: OpenDialogOptions = {
      title: `Import into ${DRAW_NAME}`,
      filters: [
        { name: 'draw.io / Excalidraw', extensions: ['drawio', 'xml', 'svg', 'excalidraw'] },
        { name: 'draw.io', extensions: ['drawio', 'xml', 'svg'] },
        { name: 'Excalidraw', extensions: ['excalidraw'] },
      ],
      properties: ['openFile'],
    }
    const result = win
      ? await dialog.showOpenDialog(win, options)
      : await dialog.showOpenDialog(options)
    if (result.canceled || !result.filePaths[0]) return null
    const filePath = result.filePaths[0]
    const details = await stat(filePath)
    if (!details.isFile() || details.size > MAX_DRAW_BYTES)
      throw new Error('The selected file is too large.')
    const content = await readFile(filePath, 'utf8')
    const ext = extname(filePath).slice(1).toLowerCase()
    return {
      format: ext === 'excalidraw' ? 'excalidraw' : 'drawio',
      content,
      name: basename(filePath),
    }
  })
  ipcMain.handle(
    ipc.exportFile,
    async (event, format: unknown, content: unknown, name: unknown): Promise<boolean> => {
      if (event.senderFrame !== event.sender.mainFrame) return false
      if (format !== 'drawio' && format !== 'excalidraw') return false
      if (typeof content !== 'string' || content.length > MAX_DRAW_BYTES) return false
      const extension = format === 'drawio' ? 'drawio' : 'excalidraw'
      const safeName =
        (typeof name === 'string' ? name : DRAW_NAME).replace(/[<>:"/\\|?*]/g, '_') || DRAW_NAME
      const win = BrowserWindow.fromWebContents(event.sender)
      const openPath = sessionPath(event.sender)
      const options = {
        title: `Export ${DRAW_NAME}`,
        defaultPath: openPath
          ? join(dirname(openPath), `${safeName}.${extension}`)
          : join(runtime.defaultDir(), `${safeName}.${extension}`),
        filters: [
          { name: format === 'drawio' ? 'draw.io' : 'Excalidraw', extensions: [extension] },
        ],
      }
      const result = win
        ? await dialog.showSaveDialog(win, options)
        : await dialog.showSaveDialog(options)
      if (result.canceled || !result.filePath) return false
      const path = result.filePath.toLowerCase().endsWith(`.${extension}`)
        ? result.filePath
        : `${result.filePath}.${extension}`
      await atomicWriteFile(path, Buffer.from(content, 'utf8'))
      return true
    },
  )
}

function sessionPath(wc: WebContents): string | undefined {
  return sessions.get(wc.id)?.path
}

export function drawIsDirty(id: number): boolean {
  const session = sessions.get(id)
  return !!session && session.doc !== session.saved
}

export function drawFileRenamed(wc: WebContents, newPath: string): void {
  const session = sessions.get(wc.id)
  if (session) session.path = newPath
}

export function requestDrawSave(contents: WebContents, asCopy = false): void {
  contents.send(ipc.requestSave, asCopy)
}

async function choosePath(session: Session, win: BrowserWindow): Promise<string | undefined> {
  const title = Array.from(session.doc.title.trim())
    .map((character) => (character.charCodeAt(0) < 32 ? '_' : character))
    .join('')
  const name = title.replace(/[<>:"/\\|?*]/g, '_') || DRAW_NAME
  const result = await dialog.showSaveDialog(win, {
    defaultPath: join(
      session.path ? dirname(session.path) : (session.folder ?? runtime.defaultDir()),
      session.path ? basename(session.path) : `${name}.${DRAW_EXTENSION}`,
    ),
    filters: [{ name: DRAW_NAME, extensions: [DRAW_EXTENSION] }],
  })
  if (result.canceled || !result.filePath) return
  return result.filePath.toLowerCase().endsWith(`.${DRAW_EXTENSION}`)
    ? result.filePath
    : `${result.filePath}.${DRAW_EXTENSION}`
}

function saveDraw(wc: WebContents, asCopy: boolean): Promise<boolean> {
  const session = activeSession(wc)
  if (session.saving) return session.saving
  const win = BrowserWindow.fromWebContents(wc)
  if (!win) return Promise.resolve(false)
  session.saving = (async () => {
    await session.loaded
    const snapshot = session.doc
    const path = !session.path || asCopy ? await choosePath(session, win) : session.path
    if (!path || wc.isDestroyed()) return false
    const writePath = await realpath(path).catch(() => path)
    const pathKey = process.platform === 'win32' ? writePath.toLowerCase() : writePath
    if (savingPaths.has(pathKey)) throw new Error('Another tab is saving to this file.')
    savingPaths.add(pathKey)
    try {
      for (const other of sessions.values()) {
        if (
          other !== session &&
          other.path &&
          (await realpath(other.path).catch(() => other.path)) === writePath
        ) {
          throw new Error('This document is already open in another tab.')
        }
      }
      const sameFile =
        !!session.path && (await realpath(session.path).catch(() => session.path)) === writePath
      if (
        sameFile &&
        (await stat(writePath).catch(() => undefined))?.mtimeMs !== session.modified
      ) {
        throw new Error('The document changed on disk. Use Save As to keep your edits.')
      }
      await atomicWriteFile(writePath, Buffer.from(encodeDrawDoc(snapshot)))
      session.modified = (await stat(writePath)).mtimeMs
      session.path = path
      session.saved = snapshot
      if (!wc.isDestroyed()) {
        runtime.saved?.(wc, path)
        wc.send(ipc.saved)
      }
      return true
    } finally {
      savingPaths.delete(pathKey)
    }
  })()
    .catch(async (error: unknown) => {
      if (!win.isDestroyed()) {
        await dialog.showMessageBox(win, {
          type: 'error',
          message: `Could not save ${DRAW_NAME}`,
          detail: String(error),
        })
      }
      return false
    })
    .finally(() => {
      session.saving = undefined
    })
  return session.saving
}

export async function requestDrawClose(wc: WebContents, win: BrowserWindow): Promise<boolean> {
  const session = sessions.get(wc.id)
  if (!session) return true
  if (session.saving) await session.saving
  if (!drawIsDirty(wc.id)) return true
  const chinese = runtime.language().startsWith('zh')
  const { response } = await dialog.showMessageBox(win, {
    type: 'warning',
    message: chinese ? `要保存对 ${DRAW_NAME} 的更改吗？` : `Save changes to ${DRAW_NAME}?`,
    buttons: chinese ? ['保存', '不保存', '取消'] : ['Save', 'Don’t Save', 'Cancel'],
    defaultId: 0,
    cancelId: 2,
  })
  if (response === 1) return true
  return response === 0 && (await saveDraw(wc, false)) && !drawIsDirty(wc.id)
}
