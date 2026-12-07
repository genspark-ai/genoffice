import { BrowserWindow, WebContentsView, dialog, ipcMain, type WebContents } from 'electron'
import { open, realpath, stat } from 'node:fs/promises'
import { basename, dirname, join } from 'node:path'
import { atomicWriteFile } from '@genoffice/electron-utils'
import { WHITEBOARD_CHANNELS as ipc, type Theme } from '../shared/api'
import {
  BOARD_EXTENSION,
  MAX_BOARD_BYTES,
  blankBoard,
  boardSchema,
  encodeBoard,
  type Board,
} from '../shared/board'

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
  board: Board
  saved: Board
  loaded: Promise<void>
  modified?: number
  saving?: Promise<boolean>
}

const sessions = new Map<number, Session>()
const savingPaths = new Set<string>()
let runtime: Runtime

export function configureWhiteboard(options: Runtime): void {
  runtime = options
}

async function loadFile(session: Session, path: string): Promise<void> {
  const file = await open(path, 'r')
  try {
    const details = await file.stat()
    if (!details.isFile() || details.size > MAX_BOARD_BYTES)
      throw new Error('Invalid whiteboard file size.')
    const bytes = Buffer.alloc(details.size)
    const { bytesRead } = await file.read(bytes, 0, bytes.length, 0)
    if (bytesRead !== details.size || (await file.stat()).mtimeMs !== details.mtimeMs) {
      throw new Error('The whiteboard changed while opening.')
    }
    session.board = session.saved = boardSchema.parse(JSON.parse(bytes.toString('utf8')))
    session.modified = details.mtimeMs
  } finally {
    await file.close()
  }
}

export function createWhiteboardView(path?: string, folder?: string): WebContentsView {
  const view = new WebContentsView({
    webPreferences: {
      preload: runtime.preloadPath,
      sandbox: true,
      contextIsolation: true,
      nodeIntegration: false,
    },
  })
  const wc = view.webContents
  const initial = blankBoard(
    runtime.language().startsWith('zh') ? '未命名白板' : 'Untitled whiteboard',
  )
  const session: Session = {
    path,
    folder,
    board: initial,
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
  const loading = runtime.rendererUrl
    ? wc.loadURL(runtime.rendererUrl)
    : wc.loadFile(runtime.rendererFile)
  void loading.catch((error: unknown) => {
    if (!wc.isDestroyed()) console.error('[whiteboard] Failed to load renderer:', error)
  })
  return view
}

function activeSession(wc: WebContents): Session {
  const session = sessions.get(wc.id)
  if (!session) throw new Error('Whiteboard session is unavailable.')
  return session
}

export function registerWhiteboardIpc(): void {
  ipcMain.handle(ipc.load, async ({ sender, senderFrame }) => {
    if (senderFrame !== sender.mainFrame) throw new Error('Invalid whiteboard frame.')
    const session = activeSession(sender)
    await session.loaded
    return {
      board: session.board,
      path: session.path,
      language: runtime.language(),
      theme: runtime.theme(),
      aiModelSettings: runtime.aiModelSettings,
    }
  })
  ipcMain.on(ipc.update, ({ sender, senderFrame }, board: unknown) => {
    const session = sessions.get(sender.id)
    if (!session || senderFrame !== sender.mainFrame) return
    const value = boardSchema.safeParse(board)
    if (value.success) session.board = value.data
  })
  ipcMain.handle(ipc.save, (event, asCopy: unknown) => {
    if (event.senderFrame !== event.sender.mainFrame) return false
    return saveWhiteboard(event.sender, asCopy === true)
  })
}

export function whiteboardIsDirty(id: number): boolean {
  const session = sessions.get(id)
  return !!session && session.board !== session.saved
}

export function whiteboardFileRenamed(wc: WebContents, newPath: string): void {
  const session = sessions.get(wc.id)
  if (session) session.path = newPath
}

export function requestWhiteboardSave(contents: WebContents, asCopy = false): void {
  contents.send(ipc.requestSave, asCopy)
}

async function choosePath(session: Session, win: BrowserWindow): Promise<string | undefined> {
  const title = Array.from(session.board.title.trim())
    .map((character) => (character.charCodeAt(0) < 32 ? '_' : character))
    .join('')
  const name = title.replace(/[<>:"/\\|?*]/g, '_') || 'Whiteboard'
  const result = await dialog.showSaveDialog(win, {
    defaultPath: join(
      session.path ? dirname(session.path) : (session.folder ?? runtime.defaultDir()),
      session.path ? basename(session.path) : `${name}.${BOARD_EXTENSION}`,
    ),
    filters: [{ name: 'Whiteboard', extensions: [BOARD_EXTENSION] }],
  })
  if (result.canceled || !result.filePath) return
  return result.filePath.toLowerCase().endsWith(`.${BOARD_EXTENSION}`)
    ? result.filePath
    : `${result.filePath}.${BOARD_EXTENSION}`
}

function saveWhiteboard(wc: WebContents, asCopy: boolean): Promise<boolean> {
  const session = activeSession(wc)
  if (session.saving) return session.saving
  const win = BrowserWindow.fromWebContents(wc)
  if (!win) return Promise.resolve(false)
  session.saving = (async () => {
    await session.loaded
    const snapshot = session.board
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
          throw new Error('This whiteboard is already open in another tab.')
        }
      }
      const sameFile =
        !!session.path && (await realpath(session.path).catch(() => session.path)) === writePath
      if (
        sameFile &&
        (await stat(writePath).catch(() => undefined))?.mtimeMs !== session.modified
      ) {
        throw new Error('The whiteboard changed on disk. Use Save As to keep your edits.')
      }
      await atomicWriteFile(writePath, Buffer.from(encodeBoard(snapshot)))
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
          message: 'Could not save whiteboard',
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

export async function requestWhiteboardClose(
  wc: WebContents,
  win: BrowserWindow,
): Promise<boolean> {
  const session = sessions.get(wc.id)
  if (!session) return true
  if (session.saving) await session.saving
  if (!whiteboardIsDirty(wc.id)) return true
  const chinese = runtime.language().startsWith('zh')
  const { response } = await dialog.showMessageBox(win, {
    type: 'warning',
    message: chinese ? '要保存对白板的更改吗？' : 'Save changes to this whiteboard?',
    buttons: chinese ? ['保存', '不保存', '取消'] : ['Save', 'Don’t Save', 'Cancel'],
    defaultId: 0,
    cancelId: 2,
  })
  if (response === 1) return true
  return response === 0 && (await saveWhiteboard(wc, false)) && !whiteboardIsDirty(wc.id)
}
