import {
  BrowserWindow,
  WebContentsView,
  clipboard,
  dialog,
  ipcMain,
  nativeImage,
  shell,
  type WebContents,
} from 'electron'
import { randomUUID } from 'node:crypto'
import { mkdir, open, realpath, rename, rm, stat, writeFile } from 'node:fs/promises'
import { basename, dirname, extname, join } from 'node:path'
import {
  atomicWriteFile,
  recoveryCopyDiskNewer,
  rendererUrl,
  safeExternalUrl,
  paintThemeSurfaceWhileLoading,
  showSaveDialogWithMemory,
} from '@genoffice/electron-utils'
import { normalizeLang, type Lang } from '@genoffice/i18n'
import { isWriteRefused } from '@genoffice/ui/file-error'
import { SAVE_REFUSED_LABELS } from '@genoffice/ui/save-refused-labels'
import { z } from 'zod'
import { VsdxError, readVsdx, writeVsdx, type VisioDocument } from '@genoffice/vsdx-reader'
import {
  WHITEBOARD_CHANNELS as ipc,
  type CopiedObjects,
  type InsertTarget,
  type Theme,
} from '../shared/api'
import {
  BOARD_EXTENSION,
  BOARD_EXTENSIONS,
  MAX_BOARD_BYTES,
  blankBoard,
  boardSchema,
  encodeBoard,
  pageView,
  shapeSchema,
  type Board,
  type PageView,
  type Shape,
} from '../shared/board'
import { readBoard, withBranches } from '../shared/read-board'
import { externalOpsResult, type ExternalOpsResult } from '../shared/external-ops'
import { PICTURE_ASPECTS } from '../shared/picture'
import { MAX_MIND_MAP_BYTES, importKind } from '../shared/mind-map'
import { MAX_VISIO_BYTES, type VisioNote } from '../shared/visio'
import { parseBoardPicture, type BoardPicture } from './board-picture'
import { boardToVisio } from './board-to-visio'
import { generatedPictureDataUrl } from './generated-picture'
import { tMain, type MainStringKey } from './i18n/strings-main'
import { boardPdf } from './pdf-export'
import { draftPathIn, fileNameOf, readRecovery, recoveryPathFor } from './recovery'
import { exifTurned, type Pixels } from './bitmap'
import { undrawnPictures, visioToBoard, type UndrawnPicture } from './visio-to-board'
import { mindMapFilePages } from '../renderer/import/mind-map-file'

interface Runtime {
  preloadPath: string
  rendererUrl?: string
  language(): string
  theme(): Theme
  aiModelSettings?: boolean
  insertPicture?(wc: WebContents, target: InsertTarget, picture: BoardPicture): Promise<void>
  generatePicture?(prompt: string, aspect?: string): Promise<Uint8Array>
  defaultDir(): string
  // where the unsaved state of saved boards is kept against a crash
  recoveryDir(): string
  saved?(wc: WebContents, filePath: string): void
}

interface Session {
  wc: WebContents
  path?: string
  // the Visio drawing an unsaved import came from; never written
  source?: string
  notes?: VisioNote[]
  // a Visio drawing whose metafile pictures wait for the editor to draw them
  undrawn?: { drawing: VisioDocument; title: string; pictures: UndrawnPicture[] }
  folder?: string
  board: Board
  // the page the editor shows, which is the one read and changed from outside it
  page?: string
  // renderer-assigned number of `board`, and of the board last written to disk
  revision: number
  savedRevision: number
  loaded: Promise<void>
  modified?: number
  saving?: Promise<boolean>
  // the last save shown to the user failed because the file or its folder refused the write
  refused?: boolean
  // set once the file is read and any recovery prompt answered
  ready?: boolean
  // its tab is gone
  closed?: boolean
  // being closed: from the request until the answer about its changes is acted on
  asking?: boolean
  // a save nobody asked for, on its way
  auto?: Promise<boolean>
  // the board last written as a recovery copy, and the one whose copy was thrown away
  copied?: Board
  dropped?: Board
  // how many times its changes were given up
  drops?: number
  // opened without an editor, to be drawn: takes the pictures of its pages, or why there are none
  drawn?: (result: { sheets?: unknown; error?: string }) => void
  // where the unsaved state of `path` is kept, and of a board that has no file yet
  copy?: string
  draft?: string
}

const sessions = new Map<number, Session>()
const pendingOps = new Map<string, (result: ExternalOpsResult) => void>()
// the editor refuses a request past its deadline; the gap leaves an apply started just before it time to answer
const OPS_DEADLINE_MS = 8_000
const OPS_TIMEOUT_MS = 10_000
// what was last copied on any board, and the board it was copied on
let copied: { shapes: Shape[]; picked: string[]; from: number } | undefined
const copiedShapes = z.array(shapeSchema).min(1).max(5000)
// metafile pictures handed to the editor to draw: how many, and how large together
const MAX_METAFILES = 400
const MAX_METAFILE_BYTES = 64 * 1024 * 1024
const PNG_URL = 'data:image/png;base64,'
const drawnPicture = z.object({
  key: z.string().max(100),
  dataUrl: z
    .string()
    .max(12_000_000)
    .regex(/^data:image\/png;base64,[A-Za-z0-9+/=]+$/),
})
const copiedPicks = z.array(z.string().max(100)).max(5000)
const picturePrompt = z.object({
  prompt: z.string().trim().min(1).max(2000),
  aspect: z.enum(PICTURE_ASPECTS).optional(),
})
const savingPaths = new Set<string>()
const RECOVERY_INTERVAL_MS = 30_000
let runtime: Runtime

export function configureWhiteboard(options: Runtime): void {
  runtime = options
}

const currentLang = (): Lang => normalizeLang(runtime.language())
const tm = (key: MainStringKey) => tMain(currentLang(), key)

async function readWhole(
  path: string,
  limit: number,
  tooLarge: MainStringKey,
): Promise<{ bytes: Buffer; modified: number }> {
  const file = await open(path, 'r')
  try {
    const details = await file.stat()
    if (!details.isFile() || details.size > limit) throw new Error(tm(tooLarge))
    const bytes = Buffer.alloc(details.size)
    const { bytesRead } = await file.read(bytes, 0, bytes.length, 0)
    if (bytesRead !== details.size || (await file.stat()).mtimeMs !== details.mtimeMs) {
      throw new Error(tm('errChangedWhileOpening'))
    }
    return { bytes, modified: details.mtimeMs }
  } finally {
    await file.close()
  }
}

async function loadFile(session: Session, path: string): Promise<void> {
  // settled before the file is read, so a rename from here on finds the copy to move
  session.copy = await copyOf(path)
  const { bytes, modified } = await readWhole(path, MAX_BOARD_BYTES, 'errFileSize')
  session.board = readBoard(JSON.parse(bytes.toString('utf8')))
  session.modified = modified
  await offerRecovery(session, session.copy)
}

// One copy per file, however its path is spelled.
async function copyOf(path: string): Promise<string> {
  // a file that is not there yet is still told apart by the folder it will be in
  const real = await realpath(path).catch(() =>
    realpath(dirname(path)).then(
      (folder) => join(folder, basename(path)),
      () => path,
    ),
  )
  return recoveryPathFor(
    runtime.recoveryDir(),
    process.platform === 'win32' ? real.toLowerCase() : real,
  )
}
const isDirty = (session: Session) => session.revision !== session.savedRevision

// By what it holds: the editor may send the same board again as a new object.
const givenUp = (session: Session, board: Board): boolean =>
  !!session.dropped &&
  (board === session.dropped || JSON.stringify(board) === JSON.stringify(session.dropped))

async function sameFile(one: string, other: string): Promise<boolean> {
  if (one === other) return true
  const [a, b] = await Promise.all([one, other].map((path) => stat(path).catch(() => undefined)))
  return !!a && !!b && a.ino !== 0 && a.ino === b.ino && a.dev === b.dev
}

/** Offers the changes a session that ended without saving left behind for this file. */
async function offerRecovery(session: Session, copy: string): Promise<void> {
  // after any removal still on its way from a board that was just closed
  const found = await inTurn(() => readRecovery(copy, session.board))
  // a tab that went while its file was opening leaves the copy for the next open to offer
  if (!found || session.closed) return
  const win = BrowserWindow.getFocusedWindow() ?? BrowserWindow.getAllWindows()[0]
  const options = {
    type: 'question' as const,
    buttons: [tm('recoveryRestore'), tm('recoveryDiscard')],
    defaultId: 0,
    cancelId: 1,
    message: tm('recoveryFound'),
    detail: recoveryCopyDiskNewer(found.written, session.modified ?? 0)
      ? `${tm('recoveryFoundDetail')}\n\n${tm('recoveryDiskNewer')}`
      : tm('recoveryFoundDetail'),
  }
  const { response } = win
    ? await dialog.showMessageBox(win, options)
    : await dialog.showMessageBox(options)
  // a prompt that went with its tab was not answered
  if (session.closed) return
  if (response !== 0) {
    await inTurn(() => remove(copy))
    return
  }
  // unsaved again, with its copy kept until it is saved
  session.board = found.board
  session.savedRevision = -1
  session.copied = found.board
}

// Recovery files are written, moved and removed one at a time, in the order asked for.
let disk: Promise<unknown> = Promise.resolve()
function inTurn<T>(task: () => Promise<T>): Promise<T> {
  const run = disk.then(task)
  disk = run.catch(() => {})
  return run
}
const remove = (path: string) => rm(path, { force: true }).catch(() => {})

/**
 * Throws away what was kept of the session's unsaved changes, and the copies in `also`;
 * a draft that is `keep` stays. Settles once the files are gone.
 */
function clearRecovery(session: Session, also: string[] = [], keep?: string): Promise<void> {
  const { draft } = session
  session.copied = undefined
  session.draft = undefined
  return inTurn(async () => {
    // read in its turn: a rename asked for earlier has moved the copy by now
    const copies = new Set(session.copy ? [session.copy, ...also] : also)
    for (const copy of copies) await remove(copy)
    if (draft && !(keep && (await sameFile(draft, keep)))) await remove(draft)
  })
}

function writeRecovery(session: Session): Promise<void> {
  return inTurn(async () => {
    const { board } = session
    if (session.saving) return
    if (!isDirty(session)) {
      // undone back to what is saved: the copy would offer changes that were taken back
      const { draft, copy } = session
      session.copied = undefined
      session.draft = undefined
      if (copy) await remove(copy)
      if (draft) await remove(draft)
      return
    }
    if (board === session.copied || givenUp(session, board)) return
    session.draft ??= session.copy
      ? undefined
      : draftPathIn(runtime.defaultDir(), fileNameOf(board.title, tm('untitledBoard')), new Date())
    const target = session.copy ?? session.draft!
    await mkdir(dirname(target), { recursive: true })
    await atomicWriteFile(target, Buffer.from(encodeBoard(board)))
    session.copied = board
  })
}

// a board still opening, or waiting on its recovery prompt, has nothing new to keep
const backUp = (session: Session) =>
  (session.ready ? writeRecovery(session) : Promise.resolve()).catch((error: unknown) =>
    console.warn('[whiteboard] recovery copy failed:', error),
  )

let round: Promise<void> | undefined
/** Writes a recovery copy of every board that has changed since its last one. */
export function backUpWhiteboards(): Promise<void> {
  round ??= Promise.all([...sessions.values()].map(backUp))
    .then(() => {})
    .finally(() => (round = undefined))
  return round
}

/** For a close that drops the changes without asking: the next open does not offer them back. */
export function discardWhiteboardRecovery(wc: WebContents): Promise<void> {
  const session = sessions.get(wc.id)
  if (!session) return Promise.resolve()
  session.dropped = session.board
  session.drops = (session.drops ?? 0) + 1
  return clearRecovery(session)
}

// the reader hands over a picture this large so the import can cut it down, not drop it
const MAX_PICTURE_BYTES = 64 * 1024 * 1024
const MAX_PICTURES_BYTES = 256 * 1024 * 1024

// A bitmap without see-through parts is a photograph as often as not: a JPEG keeps the board small.
function photograph({ width, height, rgba, opaque }: Pixels) {
  if (!opaque) return
  const bgra = Buffer.from(rgba)
  for (let i = 0; i < bgra.length; i += 4) {
    bgra[i] = rgba[i + 2]
    bgra[i + 2] = rgba[i]
  }
  const bytes = nativeImage.createFromBitmap(bgra, { width, height }).toJPEG(85)
  return bytes.length ? { mime: 'image/jpeg', bytes } : undefined
}

// A camera picture shown as a thumbnail would use up the room every other picture needs.
function fitted(
  picture: { mime: string; bytes: Uint8Array },
  width: number,
  height: number,
  crop?: { left: number; top: number; width: number; height: number },
) {
  if (exifTurned(picture.bytes)) return
  const read = nativeImage.createFromBuffer(Buffer.from(picture.bytes))
  const all = read.getSize()
  if (read.isEmpty() || !(width > 0 && height > 0)) return
  const image = crop
    ? read.crop({
        x: Math.round(crop.left * all.width),
        y: Math.round(crop.top * all.height),
        width: Math.max(1, Math.round(crop.width * all.width)),
        height: Math.max(1, Math.round(crop.height * all.height)),
      })
    : read
  const size = image.getSize()
  if (image.isEmpty() || (!crop && size.width <= width && size.height <= height)) return
  // the board stretches a picture over its box, so each side is cut down on its own
  const small = image.resize({
    width: Math.max(1, Math.round(Math.min(size.width, width))),
    height: Math.max(1, Math.round(Math.min(size.height, height))),
    quality: 'best',
  })
  const pixels = small.toBitmap()
  let opaque = true
  for (let i = 3; i < pixels.length && opaque; i += 4) opaque = pixels[i] === 255
  const bytes = opaque ? small.toJPEG(85) : small.toPNG()
  // a copy that only makes the picture lighter is not worth it when it does not
  if (!bytes.length || (!crop && bytes.length >= picture.bytes.length)) return
  return { mime: opaque ? 'image/jpeg' : 'image/png', bytes }
}

const PICTURES = { encodePicture: photograph, fitPicture: fitted }

async function importVisio(session: Session, path: string): Promise<void> {
  const { bytes } = await readWhole(path, MAX_VISIO_BYTES, 'errVisioTooLarge')
  const drawing = await readVsdx(bytes, {
    limits: { maxImageBytes: MAX_PICTURE_BYTES, maxTotalImageBytes: MAX_PICTURES_BYTES },
  }).catch((error: unknown) => {
    if (!(error instanceof VsdxError)) throw error
    throw new Error(tm(error.code === 'legacy-binary' ? 'errVisioLegacy' : 'errVisioInvalid'))
  })
  const title = basename(path, extname(path))
  const { board, notes } = visioToBoard(drawing, { title, ...PICTURES })
  session.board = withBranches(board)
  session.notes = notes
  let room = MAX_METAFILE_BYTES
  const pictures = undrawnPictures(drawing)
    .slice(0, MAX_METAFILES)
    .filter((picture) => (room -= picture.bytes.length) >= 0)
  if (pictures.length > 0) session.undrawn = { drawing, title, pictures }
}

// an XMind, FreeMind or OPML file: every sheet a page, laid out as the board's mind map
async function importMindMap(session: Session, path: string): Promise<void> {
  const { bytes } = await readWhole(path, MAX_MIND_MAP_BYTES, 'errMindMapInvalid')
  const read = await mindMapFilePages(bytes, basename(path), randomUUID).catch(() => undefined)
  const board = boardSchema.safeParse({
    ...blankBoard(basename(path, extname(path)), randomUUID),
    pages: read?.pages.map((page) => ({ id: randomUUID(), ...page })),
  })
  if (!read || !board.success) throw new Error(tm('errMindMapInvalid'))
  session.board = board.data
  if (read.left) session.notes = [{ kind: 'mindMap', count: read.left }]
}

const keyOf = (picture: UndrawnPicture): string =>
  `${picture.background ? 'b' : 'p'}${picture.page}/${picture.id}`

// The drawing read again with the pictures the editor drew in place of their metafiles.
function withDrawnPictures(session: Session, given: unknown): boolean {
  const { undrawn } = session
  session.undrawn = undefined
  if (!undrawn || !Array.isArray(given)) return false
  // one picture that is not a PNG the board can hold does not cost the others their place
  const pngs = new Map(
    given.slice(0, MAX_METAFILES).flatMap((one: unknown) => {
      const picture = drawnPicture.safeParse(one)
      return picture.success ? [[picture.data.key, picture.data.dataUrl] as const] : []
    }),
  )
  let placed = 0
  for (const picture of undrawn.pictures) {
    const png = pngs.get(keyOf(picture))
    const pages = picture.background ? undrawn.drawing.backgrounds : undrawn.drawing.pages
    const shape = pages[picture.page]?.shapes.find((one) => one.id === picture.id)
    if (!png || !shape) continue
    const bytes = Buffer.from(png.slice(PNG_URL.length), 'base64')
    // the drawn picture is still the whole one: the part the shape shows is cut from it later
    shape.image = {
      mime: 'image/png',
      bytes,
      ...(shape.image?.crop ? { crop: shape.image.crop } : {}),
    }
    placed++
  }
  if (placed === 0) return false
  const { board, notes } = visioToBoard(undrawn.drawing, {
    title: undrawn.title,
    ...PICTURES,
  })
  session.board = withBranches(board)
  session.notes = notes
  return true
}

export const legacyVisioMessage = (): string => tm('errVisioLegacy')

export function createWhiteboardView(path?: string, folder?: string): WebContentsView {
  const view = new WebContentsView({
    webPreferences: {
      preload: runtime.preloadPath,
      sandbox: true,
      contextIsolation: true,
      nodeIntegration: false,
    },
  })
  paintThemeSurfaceWhileLoading(view)
  const wc = view.webContents
  const initial = blankBoard(tm('untitledBoard'), randomUUID)
  const kind = path ? importKind(path) : undefined
  const imported = !!kind
  const session: Session = {
    wc,
    path: imported ? undefined : path,
    source: imported ? path : undefined,
    folder,
    board: initial,
    revision: 0,
    savedRevision: 0,
    loaded: Promise.resolve(),
  }
  if (path) {
    session.loaded =
      kind === 'visio'
        ? importVisio(session, path)
        : kind
          ? importMindMap(session, path)
          : loadFile(session, path)
    // Keep failures for load IPC even if reading finishes before the renderer mounts.
    void session.loaded.then(
      () => (session.ready = !session.closed),
      () => {},
    )
  } else {
    session.ready = true
  }
  sessions.set(wc.id, session)
  const id = wc.id
  wc.once('destroyed', () => {
    // closed with nothing unsaved: whatever is left of a copy is stale. One that never
    // opened has not offered its copy yet, and keeps it
    if (session.ready && !isDirty(session)) void clearRecovery(session)
    session.closed = true
    sessions.delete(id)
  })
  // its own turn: a round under way may already be past this board
  wc.on('render-process-gone', () => void backUp(session))
  wc.setWindowOpenHandler(() => ({ action: 'deny' }))
  wc.on('will-navigate', (event) => event.preventDefault())
  void wc.loadURL(rendererUrl(runtime.rendererUrl, 'whiteboard')).catch((error: unknown) => {
    if (!wc.isDestroyed()) console.error('[whiteboard] Failed to load renderer:', error)
  })
  return view
}

/**
 * The board in `input` as a PDF at `outPath`, a sheet for each page, with no window shown: a
 * hidden editor page draws the pages as the PDF export of the File menu draws them. The file is
 * only read: no recovery copy is offered or kept.
 */
export async function exportWhiteboardPdfHeadless(
  input: string,
  outPath: string,
  timeoutMs = 120_000,
): Promise<void> {
  const { bytes } = await readWhole(input, MAX_BOARD_BYTES, 'errFileSize')
  const board = readBoard(JSON.parse(bytes.toString('utf8')))
  const window = new BrowserWindow({
    show: false,
    webPreferences: {
      preload: runtime.preloadPath,
      sandbox: true,
      contextIsolation: true,
      nodeIntegration: false,
      backgroundThrottling: false,
    },
  })
  const wc = window.webContents
  const id = wc.id
  wc.setWindowOpenHandler(() => ({ action: 'deny' }))
  wc.on('will-navigate', (event) => event.preventDefault())
  let timer: ReturnType<typeof setTimeout> | undefined
  try {
    const result = await new Promise<{ sheets?: unknown; error?: string }>((resolve) => {
      sessions.set(id, {
        wc,
        board,
        revision: 0,
        savedRevision: 0,
        loaded: Promise.resolve(),
        drawn: resolve,
      })
      wc.on('render-process-gone', (_event, details) =>
        resolve({ error: `whiteboard renderer stopped (${details.reason})` }),
      )
      timer = setTimeout(
        () => resolve({ error: `whiteboard export timed out after ${timeoutMs}ms` }),
        timeoutMs,
      )
      wc.loadURL(rendererUrl(runtime.rendererUrl, 'whiteboard')).catch((error: unknown) =>
        resolve({ error: error instanceof Error ? error.message : String(error) }),
      )
    })
    if (result.error || !result.sheets) throw new Error(result.error ?? 'whiteboard export failed')
    await writeFile(outPath, await boardPdf(result.sheets))
  } finally {
    clearTimeout(timer)
    sessions.delete(id)
    if (!window.isDestroyed()) window.destroy()
  }
}

function activeSession(wc: WebContents): Session {
  const session = sessions.get(wc.id)
  if (!session) throw new Error('Whiteboard session is unavailable.')
  return session
}

export function registerWhiteboardIpc(): void {
  setInterval(() => void backUpWhiteboards(), RECOVERY_INTERVAL_MS).unref()
  ipcMain.handle(ipc.load, async ({ sender, senderFrame }) => {
    if (senderFrame !== sender.mainFrame) throw new Error('Invalid whiteboard frame.')
    const session = activeSession(sender)
    await session.loaded
    // a renderer that loads again starts numbering from zero
    const dirty = isDirty(session)
    session.revision = 0
    session.savedRevision = dirty ? -1 : 0
    session.page = undefined
    const importNotes = session.notes
    session.notes = undefined
    return {
      board: session.board,
      dirty,
      path: session.path,
      importNotes,
      metafiles: session.undrawn?.pictures.map((picture) => ({
        key: keyOf(picture),
        mime: picture.mime,
        bytes: picture.bytes,
        width: picture.width,
        height: picture.height,
      })),
      language: currentLang(),
      theme: runtime.theme(),
      aiModelSettings: runtime.aiModelSettings,
      insertTargets: !!runtime.insertPicture,
      aiPictures: !!runtime.generatePicture,
      copied: !!copied,
      headless: !!session.drawn,
    }
  })
  ipcMain.handle(ipc.drawnPictures, ({ sender, senderFrame }, pictures: unknown) => {
    if (senderFrame !== sender.mainFrame) throw new Error('Invalid whiteboard frame.')
    const session = activeSession(sender)
    // only the board as it was loaded takes them: an edit since then is not read over
    if (session.revision !== 0 || !withDrawnPictures(session, pictures)) {
      session.undrawn = undefined
      return {}
    }
    const importNotes = session.notes
    session.notes = undefined
    return { board: session.board, importNotes }
  })
  ipcMain.on(ipc.copyObjects, ({ sender, senderFrame }, shapes: unknown, picked: unknown) => {
    if (senderFrame !== sender.mainFrame || !sessions.has(sender.id)) return
    const objects = copiedShapes.safeParse(shapes)
    const picks = copiedPicks.safeParse(picked)
    if (!objects.success || !picks.success) return
    copied = { shapes: objects.data, picked: picks.data, from: sender.id }
    for (const { wc } of sessions.values()) {
      if (wc !== sender && !wc.isDestroyed()) wc.send(ipc.copied)
    }
  })
  ipcMain.handle(ipc.copiedObjects, ({ sender, senderFrame }): CopiedObjects | undefined => {
    if (senderFrame !== sender.mainFrame || !sessions.has(sender.id)) {
      throw new Error('Invalid whiteboard frame.')
    }
    if (!copied) return
    const { shapes, picked, from } = copied
    return { shapes, picked, own: from === sender.id }
  })
  ipcMain.on(ipc.update, ({ sender, senderFrame }, board: unknown, revision: unknown) => {
    const session = sessions.get(sender.id)
    if (!session || senderFrame !== sender.mainFrame || !Number.isSafeInteger(revision)) return
    const value = boardSchema.safeParse(board)
    if (!value.success) {
      // nothing after it would be kept either, and a save would write the board from before
      sender.send(ipc.refused)
      return
    }
    session.board = value.data
    session.revision = revision as number
  })
  ipcMain.on(ipc.showPage, ({ sender, senderFrame }, page: unknown) => {
    const session = sessions.get(sender.id)
    if (session && senderFrame === sender.mainFrame && typeof page === 'string') session.page = page
  })
  ipcMain.on(ipc.openLink, ({ sender, senderFrame }, link: unknown) => {
    const session = sessions.get(sender.id)
    if (!session || senderFrame !== sender.mainFrame) return
    // only an address the board itself carries, and only to a browser or mail program
    if (!session.board.pages.some((page) => page.shapes.some((shape) => shape.link === link)))
      return
    const target = safeExternalUrl(link, { allowedProtocols: ['http:', 'https:', 'mailto:'] })
    if (target) void shell.openExternal(target).catch(() => {})
  })
  ipcMain.on(ipc.opsApplied, ({ sender, senderFrame }, id: unknown, result: unknown) => {
    if (senderFrame !== sender.mainFrame || typeof id !== 'string') return
    const parsed = externalOpsResult.safeParse(result)
    if (parsed.success) pendingOps.get(`${sender.id}:${id}`)?.(parsed.data)
  })
  ipcMain.handle(ipc.save, async (event, asCopy: unknown) => {
    if (event.senderFrame !== event.sender.mainFrame) return false
    // a save the user asks for is its own, with its dialogs: never the silent one under way
    const session = sessions.get(event.sender.id)
    while (session?.auto) await session.auto
    if (session) session.refused = false
    const saved = await saveWhiteboard(event.sender, asCopy === true)
    // a write the file or its folder refused goes on to Save As
    if (saved || asCopy === true || !session?.refused) return saved
    return saveWhiteboard(event.sender, true)
  })
  ipcMain.handle(ipc.autoSave, async ({ sender, senderFrame }) => {
    const session = sessions.get(sender.id)
    if (!session || senderFrame !== sender.mainFrame) return true
    while (session.saving) await session.saving
    // a board with no file of its own waits for a first save that names one; one being
    // closed, or whose changes were given up, is left as it is
    if (
      !session.ready ||
      !session.path ||
      session.asking ||
      givenUp(session, session.board) ||
      !isDirty(session)
    ) {
      return true
    }
    session.auto = saveWhiteboard(sender, false, undefined, {
      path: session.path,
      failed: (error) => console.warn('[whiteboard] auto save failed:', error),
      auto: true,
    }).finally(() => (session.auto = undefined))
    return session.auto
  })
  ipcMain.handle(ipc.exportPdf, ({ sender, senderFrame }, sheets) => {
    if (senderFrame !== sender.mainFrame || !sessions.has(sender.id)) {
      throw new Error('Invalid whiteboard frame.')
    }
    return boardPdf(sheets)
  })
  ipcMain.on(ipc.headlessDrawn, ({ sender, senderFrame }, result: unknown) => {
    const session = sessions.get(sender.id)
    if (!session?.drawn || senderFrame !== sender.mainFrame) return
    const { sheets, error } = (result ?? {}) as { sheets?: unknown; error?: unknown }
    session.drawn({ sheets, error: typeof error === 'string' ? error.slice(0, 500) : undefined })
  })
  ipcMain.handle(ipc.exportVisio, async ({ sender, senderFrame }, only: unknown) => {
    if (senderFrame !== sender.mainFrame || !sessions.has(sender.id)) {
      throw new Error('Invalid whiteboard frame.')
    }
    const { board, path } = activeSession(sender)
    const ids = only === undefined ? undefined : new Set(copiedPicks.parse(only))
    const pages = ids
      ? board.pages
          .map((page) => ({ ...page, shapes: page.shapes.filter((shape) => ids.has(shape.id)) }))
          .filter((page) => page.shapes.length)
      : board.pages
    // named after the board's file, as every other export is; the name the board carries
    // only until it has one
    return writeVsdx(boardToVisio({ ...board, pages }).pages, {
      title: path ? basename(path, extname(path)) : board.title,
    })
  })
  ipcMain.handle(ipc.generatePicture, async ({ sender, senderFrame }, prompt, aspect) => {
    if (senderFrame !== sender.mainFrame || !sessions.has(sender.id)) {
      throw new Error('Invalid whiteboard frame.')
    }
    const asked = picturePrompt.safeParse({ prompt, aspect })
    if (!runtime.generatePicture || !asked.success) throw new Error('Invalid picture request.')
    try {
      const made = await runtime.generatePicture(asked.data.prompt, asked.data.aspect)
      return { dataUrl: generatedPictureDataUrl(made) }
    } catch (reason) {
      return { error: reason instanceof Error ? reason.message : String(reason) }
    }
  })
  ipcMain.handle(ipc.copyPicture, ({ sender, senderFrame }, dataUrl, width, height) => {
    if (senderFrame !== sender.mainFrame || !sessions.has(sender.id)) {
      throw new Error('Invalid whiteboard frame.')
    }
    const picture = parseBoardPicture(dataUrl, width, height)
    clipboard.writeImage(nativeImage.createFromDataURL(picture.dataUrl))
  })
  ipcMain.handle(
    ipc.insertPicture,
    async ({ sender, senderFrame }, target, dataUrl, width, height) => {
      if (senderFrame !== sender.mainFrame || !sessions.has(sender.id)) {
        throw new Error('Invalid whiteboard frame.')
      }
      if (!runtime.insertPicture || (target !== 'docs' && target !== 'slides')) {
        throw new Error('Invalid insert target.')
      }
      await runtime.insertPicture(sender, target, parseBoardPicture(dataUrl, width, height))
    },
  )
}

export function whiteboardIsDirty(id: number): boolean {
  const session = sessions.get(id)
  return !!session && isDirty(session)
}

/** The page the editor shows, unsaved changes included. */
export async function whiteboardPage(wc: WebContents, page?: number): Promise<PageView> {
  const session = activeSession(wc)
  await session.loaded
  return pageView(session.board, page === undefined ? session.page : pageId(session.board, page))
}

// `page` counts from 1
function pageId(board: Board, page: number): string {
  const found = board.pages[page - 1]
  if (!found) throw new Error(`The whiteboard has no page ${page}; it has ${board.pages.length}.`)
  return found.id
}

/**
 * Hands operations to the editor, which owns undo and the revision numbers: they land
 * as one undo step and reach this process again as an ordinary board update.
 */
export async function applyWhiteboardOps(
  wc: WebContents,
  ops: unknown[],
  atomic: boolean,
  page?: number,
): Promise<ExternalOpsResult> {
  const session = activeSession(wc)
  await session.loaded
  const on = page === undefined ? undefined : pageId(session.board, page)
  const id = randomUUID()
  const key = `${wc.id}:${id}`
  return new Promise((resolve, reject) => {
    const timer = setTimeout(() => {
      pendingOps.delete(key)
      reject(new Error('The whiteboard did not answer; nothing was applied.'))
    }, OPS_TIMEOUT_MS)
    pendingOps.set(key, (result) => {
      clearTimeout(timer)
      pendingOps.delete(key)
      resolve(result)
    })
    wc.send(ipc.applyOps, {
      id,
      ops,
      atomic,
      ...(on ? { page: on } : {}),
      expires: Date.now() + OPS_DEADLINE_MS,
    })
  })
}

/** Saves without a dialog to `path`, which becomes the board's file. */
export async function saveWhiteboardTo(wc: WebContents, path: string): Promise<void> {
  const session = activeSession(wc)
  if (session.saving) await session.saving
  let failure: unknown
  const saved = await saveWhiteboard(wc, false, undefined, {
    path,
    failed: (error) => (failure = error),
  })
  if (!saved) throw failure instanceof Error ? failure : new Error(tm('saveFailed'))
}

export function whiteboardFileRenamed(wc: WebContents, newPath: string): void {
  const session = sessions.get(wc.id)
  if (session?.path) {
    session.path = newPath
    if (!wc.isDestroyed()) wc.send(ipc.path, newPath)
    const move = () =>
      inTurn(async () => {
        const from = session.copy
        const to = await copyOf(newPath)
        if (from && from !== to) {
          const failed = await rename(from, to).then(
            () => undefined,
            (error: NodeJS.ErrnoException) => error,
          )
          // a board that never opened leaves the copy where it is, and goes on looking there
          if (failed && !session.ready && failed.code !== 'ENOENT') return
          if (failed && session.ready) {
            // no copy of another board stays under the new name, and this one is written afresh
            await remove(from)
            await remove(to)
            session.copied = undefined
          }
        }
        session.copy = to
      })
    // a board still opening looks for its copy under the old name first; waiting for that
    // inside the turn would hold up the very read it waits for
    if (session.ready) void move()
    // one that fails to open still takes its copy along, to be offered under the new name
    else void session.loaded.then(move, move)
  } else if (session?.source) session.source = newPath
}

export function requestWhiteboardSave(contents: WebContents, asCopy = false): void {
  contents.send(ipc.requestSave, asCopy)
}

async function choosePath(session: Session, win: BrowserWindow): Promise<string | undefined> {
  const name = fileNameOf(session.board.title, tm('untitledBoard'))
  const result = await showSaveDialogWithMemory(
    dialog,
    win,
    {
      defaultPath: join(
        session.path
          ? dirname(session.path)
          : session.source
            ? dirname(session.source)
            : (session.folder ?? runtime.defaultDir()),
        session.path ? basename(session.path) : `${name}.${BOARD_EXTENSION}`,
      ),
      filters: [{ name: tm('filterWhiteboard'), extensions: [...BOARD_EXTENSIONS] }],
    },
    () => runtime.defaultDir(),
  )
  if (result.canceled || !result.filePath) return
  const chosen = result.filePath.toLowerCase()
  return BOARD_EXTENSIONS.some((extension) => chosen.endsWith(`.${extension}`))
    ? result.filePath
    : `${result.filePath}.${BOARD_EXTENSION}`
}

function saveWhiteboard(
  wc: WebContents,
  asCopy: boolean,
  host?: BrowserWindow,
  // a save nobody is watching: the path is given and a failure is reported, not shown
  silent?: { path: string; failed: (error: unknown) => void; auto?: boolean },
): Promise<boolean> {
  const session = activeSession(wc)
  if (session.saving) return session.saving
  const win = host ?? BrowserWindow.fromWebContents(wc) ?? BrowserWindow.getFocusedWindow()
  if (!win && !silent) return Promise.resolve(false)
  const { drops } = session
  session.saving = (async () => {
    await session.loaded
    // a recovery copy on its way must not land over what this writes
    await disk
    const snapshot = session.board
    const revision = session.revision
    const path =
      silent?.path ?? (!session.path || asCopy ? await choosePath(session, win!) : session.path)
    if (!path || wc.isDestroyed()) return false
    const writePath = await realpath(path).catch(() => path)
    const pathKey = process.platform === 'win32' ? writePath.toLowerCase() : writePath
    if (savingPaths.has(pathKey)) throw new Error(tm('errSavingElsewhere'))
    savingPaths.add(pathKey)
    try {
      for (const other of sessions.values()) {
        if (
          other !== session &&
          other.path &&
          (await realpath(other.path).catch(() => other.path)) === writePath
        ) {
          throw new Error(tm('errOpenElsewhere'))
        }
      }
      const sameFile =
        !!session.path && (await realpath(session.path).catch(() => session.path)) === writePath
      if (
        sameFile &&
        (await stat(writePath).catch(() => undefined))?.mtimeMs !== session.modified
      ) {
        throw new Error(tm('errChangedOnDisk'))
      }
      // given up since this began, whatever was edited between: nothing nobody asked for
      // is written
      if (silent?.auto && (session.drops !== drops || givenUp(session, snapshot))) return true
      await atomicWriteFile(writePath, Buffer.from(encodeBoard(snapshot)))
      session.modified = (await stat(writePath)).mtimeMs
      // gone before the save is reported, with whatever an earlier board left for this file;
      // what was edited meanwhile is copied again for it
      const copy = await copyOf(writePath)
      await clearRecovery(session, [copy], writePath)
      session.copy = copy
      session.path = path
      session.source = undefined
      session.savedRevision = revision
      if (!wc.isDestroyed()) {
        runtime.saved?.(wc, path)
        wc.send(ipc.saved, revision)
        wc.send(ipc.path, path)
      }
      return true
    } finally {
      savingPaths.delete(pathKey)
    }
  })()
    .catch(async (error: unknown) => {
      if (silent) silent.failed(error)
      else if (win && !win.isDestroyed()) {
        session.refused = isWriteRefused(error)
        await dialog.showMessageBox(win, {
          type: 'error',
          message: tm('saveFailed'),
          detail: isWriteRefused(error)
            ? SAVE_REFUSED_LABELS[currentLang()]
            : error instanceof Error
              ? error.message
              : String(error),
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
  // set before waiting, so no silent save starts once the board is on its way out
  session.asking = true
  try {
    while (session.saving) await session.saving
    if (!whiteboardIsDirty(wc.id)) return true
    const { response } = await dialog.showMessageBox(win, {
      type: 'warning',
      message: tm('closeUnsavedMsg'),
      buttons: [tm('btnSave'), tm('btnDontSave'), tm('btnCancel')],
      defaultId: 0,
      cancelId: 2,
      noLink: true,
    })
    if (response === 1) {
      await discardWhiteboardRecovery(wc)
      return true
    }
    return response === 0 && (await saveWhiteboard(wc, false, win)) && !whiteboardIsDirty(wc.id)
  } finally {
    session.asking = false
  }
}
