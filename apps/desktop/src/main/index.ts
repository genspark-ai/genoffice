/**
 * The desktop app's main process. It shows the three editors' production
 * builds (apps/<app>/dist) in Electron windows and gives them the desktop host
 * (packages/host/src/desktop.ts): system Open and Save dialogs, saving back
 * into the opened file, recent files, files opened from the OS (double-click,
 * "Open with", drag onto the Dock icon). Nothing here talks to the network:
 * every http(s) and ws(s) request any window makes is cancelled.
 */
import {
  BrowserWindow,
  Menu,
  app,
  dialog,
  ipcMain,
  nativeTheme,
  net,
  protocol,
  session,
  shell,
  type IpcMainInvokeEvent,
  type MenuItemConstructorOptions,
  type WebContents,
} from 'electron'
import { readFile, writeFile } from 'node:fs/promises'
import { userInfo } from 'node:os'
import { basename, dirname, join } from 'node:path'
import { pathToFileURL } from 'node:url'
import { SCHEME, assetPath, siteOf, siteUrl, type Site } from './assets'
import {
  Grants,
  OPEN_EXTENSIONS,
  addRecent,
  appForPath,
  documentArgs,
  filtersFor,
  readDocument,
  writeDocument,
} from './files'
import { strings } from '../i18n/en'

protocol.registerSchemesAsPrivileged([
  {
    scheme: SCHEME,
    privileges: {
      standard: true,
      secure: true,
      supportFetchAPI: true,
      corsEnabled: true,
      stream: true,
      codeCache: true,
    },
  },
])

// the name menus and the profile folder use, also when run from the checkout
app.setName('OfficeFoundry')

// one app instance: a second launch (opening a file from the OS) hands its
// files to this one
if (!app.requestSingleInstanceLock()) app.quit()

/** where a site's files are: the app bundle when packaged, the builds in the checkout otherwise */
function siteRoot(site: Site): string {
  if (site === 'home') return join(__dirname, 'home')
  return app.isPackaged
    ? join(process.resourcesPath, 'apps', site)
    : join(__dirname, '..', '..', site, 'dist')
}

/* ---------- recent files ---------- */

const recentFile = () => join(app.getPath('userData'), 'recent.json')
let recent: string[] = []

async function loadRecent(): Promise<void> {
  try {
    const list: unknown = JSON.parse(await readFile(recentFile(), 'utf8'))
    recent = Array.isArray(list) ? list.filter((p): p is string => typeof p === 'string') : []
  } catch {
    recent = []
  }
}

function noteRecent(path: string): void {
  recent = addRecent(recent, path)
  app.addRecentDocument(path)
  void writeFile(recentFile(), JSON.stringify(recent)).catch(() => {})
  buildMenu()
}

/* ---------- windows ---------- */

interface WindowState {
  site: Site
  /** the file this window was opened for */
  initial?: string
}
const windows = new Map<number, WindowState>()
const grants = new Grants()

function webPreferences(): Electron.WebPreferences {
  return {
    preload: join(__dirname, 'preload.cjs'),
    contextIsolation: true,
    sandbox: true,
    nodeIntegration: false,
    webSecurity: true,
    // Electron's Linux spellchecker downloads dictionaries; the editors bring their own
    spellcheck: false,
  }
}

function setUpWindow(win: BrowserWindow, state: WindowState): void {
  const id = win.webContents.id
  windows.set(id, state)
  if (state.initial) grants.grant(id, state.initial)
  win.on('closed', () => {
    windows.delete(id)
    grants.forget(id)
  })
  guardContents(win.webContents)
}

/** links and window.open: the app's own pages open as windows, web links in the browser */
function guardContents(contents: WebContents): void {
  contents.setWindowOpenHandler(({ url }) => {
    const site = siteOf(url)
    if (site && site !== 'home') {
      return {
        action: 'allow',
        overrideBrowserWindowOptions: windowOptions(),
      }
    }
    if (/^(?:https?|mailto):/i.test(url)) void shell.openExternal(url)
    return { action: 'deny' }
  })
  contents.on('did-create-window', (child, { url }) => {
    const site = siteOf(url)
    if (site) setUpWindow(child, { site })
  })
  contents.on('will-navigate', (event, url) => {
    // the editors never navigate their own frame (the link guard sees to it)
    if (siteOf(url) !== siteOf(contents.getURL())) event.preventDefault()
  })
  // closing with unsaved work: the page's beforeunload asks, the user decides
  contents.on('will-prevent-unload', (event) => {
    const win = BrowserWindow.fromWebContents(contents)
    const choice = dialog.showMessageBoxSync(win ?? undefined!, {
      type: 'question',
      buttons: [strings.closeAnyway, strings.keepEditing],
      defaultId: 1,
      cancelId: 1,
      message: strings.unsavedTitle,
      detail: strings.unsavedDetail,
    })
    if (choice === 0) event.preventDefault()
  })
}

function windowOptions(): Electron.BrowserWindowConstructorOptions {
  return {
    width: 1320,
    height: 880,
    minWidth: 760,
    minHeight: 520,
    show: false,
    backgroundColor: nativeTheme.shouldUseDarkColors ? '#1f1f1f' : '#ffffff',
    icon: join(__dirname, 'icon.png'),
    webPreferences: webPreferences(),
  }
}

function openWindow(site: Site, initial?: string): BrowserWindow {
  const win = new BrowserWindow(windowOptions())
  setUpWindow(win, { site, initial })
  win.once('ready-to-show', () => win.show())
  void win.loadURL(siteUrl(site))
  return win
}

let home: BrowserWindow | null = null
function showHome(): void {
  if (home && !home.isDestroyed()) {
    home.show()
    home.focus()
    return
  }
  home = openWindow('home')
  home.setSize(980, 640)
  home.center()
  home.on('closed', () => (home = null))
}

/** opens a file from the OS, the home window or a recent list in the editor that reads it */
function openPath(path: string): void {
  const target = appForPath(path)
  if (!target) {
    void dialog.showMessageBox({
      type: 'warning',
      message: strings.cannotOpenTitle,
      detail: strings.cannotOpenDetail(basename(path)),
    })
    return
  }
  // already open: bring that window forward
  for (const [id, state] of windows) {
    if (state.initial !== path) continue
    const win = BrowserWindow.getAllWindows().find((w) => w.webContents.id === id)
    if (win) {
      if (win.isMinimized()) win.restore()
      win.focus()
      return
    }
  }
  noteRecent(path)
  openWindow(target, path)
}

/* ---------- the bridge (see src/preload) ---------- */

/** the window asking, if it is one of ours showing one of our pages */
function caller(event: IpcMainInvokeEvent): { win: BrowserWindow; state: WindowState } | null {
  const frame = event.senderFrame
  if (!frame || frame !== event.sender.mainFrame) return null
  const site = siteOf(frame.url)
  const state = windows.get(event.sender.id)
  const win = BrowserWindow.fromWebContents(event.sender)
  if (!site || !state || !win || state.site !== site) return null
  return { win, state }
}

function errorText(error: unknown): string {
  return error instanceof Error ? error.message : String(error)
}

function registerBridge(): void {
  ipcMain.handle('host:initialDocument', async (event, editor: unknown) => {
    const from = caller(event)
    if (!from || from.state.site !== editor || !from.state.initial) return null
    return readDocument(from.state.initial)
  })

  ipcMain.handle('host:pickDocument', async (event, options: unknown) => {
    const from = caller(event)
    if (!from || from.state.site === 'home') return null
    const { accept, description } = (options ?? {}) as { accept?: unknown; description?: unknown }
    const extensions = Array.isArray(accept)
      ? accept.filter((e): e is string => typeof e === 'string').map((e) => e.replace(/^\./, ''))
      : []
    const result = await dialog.showOpenDialog(from.win, {
      properties: ['openFile'],
      filters: [
        { name: typeof description === 'string' ? description : strings.documents, extensions },
        { name: strings.allFiles, extensions: ['*'] },
      ],
    })
    const path = result.filePaths[0]
    if (result.canceled || !path) return null
    const owner = appForPath(path)
    if (owner && owner !== from.state.site) {
      // a file of another editor's kind opens there, not in this window
      openPath(path)
      return null
    }
    grants.grant(event.sender.id, path)
    noteRecent(path)
    return readDocument(path)
  })

  ipcMain.handle('host:saveDocument', async (event, request: unknown) => {
    const from = caller(event)
    if (!from || from.state.site === 'home') return { ok: false, error: 'not-allowed' }
    const { id, name, bytes, mode } = (request ?? {}) as {
      id?: unknown
      name?: unknown
      bytes?: unknown
      mode?: unknown
    }
    if (!(bytes instanceof Uint8Array) || typeof name !== 'string')
      return { ok: false, error: 'bad-request' }
    const target = typeof id === 'string' && grants.allows(event.sender.id, id) ? id : null
    if (mode !== 'saveAs' && target) {
      try {
        await writeDocument(target, bytes)
        return { ok: true, id: target, name: basename(target) }
      } catch (error) {
        return { ok: false, error: errorText(error) }
      }
    }
    // autosave never asks where: a document no file holds waits for a real save
    if (mode === 'auto') return { ok: false, error: 'no-target' }
    return saveWithDialog(from.win, event.sender.id, name, bytes, target, true)
  })

  ipcMain.handle('host:exportFile', async (event, request: unknown) => {
    const from = caller(event)
    if (!from || from.state.site === 'home') return { ok: false, error: 'not-allowed' }
    const { name, bytes } = (request ?? {}) as { name?: unknown; bytes?: unknown }
    if (!(bytes instanceof Uint8Array) || typeof name !== 'string')
      return { ok: false, error: 'bad-request' }
    return saveWithDialog(from.win, event.sender.id, name, bytes, from.state.initial ?? null, false)
  })

  ipcMain.handle('host:userName', (event) => {
    if (!caller(event)) return ''
    try {
      return userInfo().username
    } catch {
      return ''
    }
  })

  // the home window
  ipcMain.handle('home:recent', (event) => {
    if (caller(event)?.state.site !== 'home') return []
    return recent.map((path) => ({ path, name: basename(path), app: appForPath(path) }))
  })
  ipcMain.handle('home:new', (event, editor: unknown) => {
    if (caller(event)?.state.site !== 'home') return
    if (editor === 'docs' || editor === 'sheets' || editor === 'slides') openWindow(editor)
  })
  ipcMain.handle('home:open', async (event) => {
    const from = caller(event)
    if (from?.state.site !== 'home') return
    await openWithDialog(from.win)
  })
  ipcMain.handle('home:openRecent', (event, path: unknown) => {
    if (caller(event)?.state.site !== 'home') return
    if (typeof path === 'string' && recent.includes(path)) openPath(path)
  })
}

async function saveWithDialog(
  win: BrowserWindow,
  windowId: number,
  name: string,
  bytes: Uint8Array,
  near: string | null,
  isDocument: boolean,
) {
  const result = await dialog.showSaveDialog(win, {
    defaultPath: join(near ? dirname(near) : app.getPath('documents'), name),
    filters: filtersFor(name),
  })
  if (result.canceled || !result.filePath) return { ok: false, canceled: true }
  try {
    await writeDocument(result.filePath, bytes)
  } catch (error) {
    return { ok: false, error: errorText(error) }
  }
  grants.grant(windowId, result.filePath)
  if (isDocument) noteRecent(result.filePath)
  return { ok: true, id: result.filePath, name: basename(result.filePath) }
}

const ALL_OPENABLE = [...OPEN_EXTENSIONS.docs, ...OPEN_EXTENSIONS.sheets, ...OPEN_EXTENSIONS.slides]

async function openWithDialog(win?: BrowserWindow): Promise<void> {
  const options: Electron.OpenDialogOptions = {
    properties: ['openFile', 'multiSelections'],
    defaultPath: app.getPath('documents'),
    filters: [
      { name: strings.allDocuments, extensions: ALL_OPENABLE },
      { name: strings.wordDocuments, extensions: [...OPEN_EXTENSIONS.docs] },
      { name: strings.workbooks, extensions: [...OPEN_EXTENSIONS.sheets] },
      { name: strings.presentations, extensions: [...OPEN_EXTENSIONS.slides] },
    ],
  }
  const result = win
    ? await dialog.showOpenDialog(win, options)
    : await dialog.showOpenDialog(options)
  if (!result.canceled) for (const path of result.filePaths) openPath(path)
}

/* ---------- menu ---------- */

function buildMenu(): void {
  // on Windows and Linux the editors' own ribbons and menus are the menu
  // bar; leaving Electron's default menu would add reload and devtools keys
  if (process.platform !== 'darwin') {
    Menu.setApplicationMenu(null)
    return
  }
  const recentItems: MenuItemConstructorOptions[] = recent.length
    ? recent.map((path) => ({ label: basename(path), click: () => openPath(path) }))
    : [{ label: strings.noRecent, enabled: false }]
  const template: MenuItemConstructorOptions[] = [
    { role: 'appMenu' },
    {
      label: strings.menuFile,
      submenu: [
        { label: strings.newWord, click: () => openWindow('docs') },
        { label: strings.newWorkbook, click: () => openWindow('sheets') },
        { label: strings.newPresentation, click: () => openWindow('slides') },
        { type: 'separator' },
        { label: strings.openEllipsis, click: () => void openWithDialog() },
        { label: strings.openRecent, submenu: recentItems },
        { label: strings.home, click: showHome },
        { type: 'separator' },
        { role: 'close' },
      ],
    },
    // undo and redo stay with the editors' own keys; the clipboard roles are
    // what make Cmd+C/X/V/A reach the page on macOS
    {
      label: strings.menuEdit,
      submenu: [{ role: 'cut' }, { role: 'copy' }, { role: 'paste' }, { role: 'selectAll' }],
    },
    { label: strings.menuView, submenu: [{ role: 'togglefullscreen' }] },
    { role: 'windowMenu' },
  ]
  Menu.setApplicationMenu(Menu.buildFromTemplate(template))
}

/* ---------- lifecycle ---------- */

/** files the OS asked to open before the app was ready (macOS open-file) */
const pending: string[] = documentArgs(process.argv.slice(app.isPackaged ? 1 : 2))

app.on('open-file', (event, path) => {
  event.preventDefault()
  if (app.isReady()) openPath(path)
  else pending.push(path)
})

app.on('second-instance', (_event, argv, workingDirectory) => {
  const files = documentArgs(argv.slice(1)).map((p) =>
    p.startsWith('/') || /^[a-z]:[\\/]/i.test(p) ? p : join(workingDirectory, p),
  )
  if (files.length) for (const path of files) openPath(path)
  else showHome()
})

app.on('window-all-closed', () => {
  if (process.platform !== 'darwin') app.quit()
})

app.on('activate', () => {
  if (BrowserWindow.getAllWindows().length === 0) showHome()
})

void app.whenReady().then(async () => {
  // Chromium's spellchecker fetches dictionaries from Google on Linux and
  // Windows; the editors check spelling themselves
  session.defaultSession.setSpellCheckerEnabled(false)
  session.defaultSession.setSpellCheckerDictionaryDownloadURL(`${SCHEME}://home/no-dictionaries/`)
  // no window may reach the network, whatever its page tries
  session.defaultSession.webRequest.onBeforeRequest(
    { urls: ['http://*/*', 'https://*/*', 'ws://*/*', 'wss://*/*'] },
    (_details, callback) => callback({ cancel: true }),
  )
  const allowed = new Set([
    'clipboard-read',
    'clipboard-sanitized-write',
    'fullscreen',
    'local-fonts',
  ])
  session.defaultSession.setPermissionRequestHandler((contents, permission, callback) =>
    callback(allowed.has(permission) && siteOf(contents.getURL()) !== null),
  )
  session.defaultSession.setPermissionCheckHandler(
    (_contents, permission, origin) => allowed.has(permission) && siteOf(origin) !== null,
  )
  protocol.handle(SCHEME, async (request) => {
    const site = siteOf(request.url)
    const file = site ? assetPath(siteRoot(site), request.url) : null
    if (!file) return new Response(null, { status: 404 })
    const response = await net.fetch(pathToFileURL(file).href).catch(() => null)
    return response ?? new Response(null, { status: 404 })
  })

  await loadRecent()
  registerBridge()
  buildMenu()

  if (pending.length) for (const path of pending.splice(0)) openPath(path)
  else showHome()
})
