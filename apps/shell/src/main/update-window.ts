import { join } from 'node:path'
import { BrowserWindow, ipcMain } from 'electron'
import type { UpdateUiState } from '../shared/update-api'
import { UPDATE_CHANNELS } from '../shared/update-api'

/**
 * The update window: a frameless card centered over the shell window —
 * non-modal since the settings entry landed, so it never blocks work; its
 * "minimize" action folds it away and Settings → About re-opens it on demand.
 * Content lives in renderer/update.html; this module owns the window
 * lifecycle, the pushed UI state, and the download / install / later IPC
 * surface, plus the settings-facing get-state / open-for-update entry — the
 * last two are registered at module load, since the shell window invokes them
 * before any update is known (see registerSettingsIpc).
 */

interface UpdateActions {
  onDownload: () => void
  onInstall: () => void
  onLater: () => void
  onOpenDownload: () => void
}

/** the card's window size */
const CARD = { width: 400, height: 430 }

/**
 * Top-left corner that centers the card over the shell window. Without a
 * position the OS centers a new window on the screen, which is only the
 * middle of the shell window when that window happens to sit mid-screen.
 */
export function cardPositionOver(shell: { x: number; y: number; width: number; height: number }): {
  x: number
  y: number
} {
  return {
    x: Math.round(shell.x + (shell.width - CARD.width) / 2),
    y: Math.round(shell.y + (shell.height - CARD.height) / 2),
  }
}

let updateWin: BrowserWindow | null = null
let currentState: UpdateUiState | null = null
let actions: UpdateActions | null = null
let ipcRegistered = false
let parentGetter: () => BrowserWindow | null = () => null
/** fallback when no getter was registered (tests, direct callers) */
let lastParent: BrowserWindow | null = null
// distinguishes programmatic close (install/quit) from the user closing the
// window some other way (Alt+F4…), which counts as "later"
let closingProgrammatically = false
/** the shell window is showing something the card must not land on (the first-run guide) */
let held = false
/** the card was kept back or put away by the hold, and comes out when the hold lifts */
let owed = false

/** The shell window is recreated on macOS after close, so it is resolved per call, never cached. */
export function setUpdateParentWindow(getter: () => BrowserWindow | null): void {
  parentGetter = getter
}

function parentWindow(): BrowserWindow | null {
  const win = parentGetter() ?? lastParent
  return win && !win.isDestroyed() ? win : null
}

/** re-surface the card where it belongs: the shell window may have moved since it was last shown */
function showCentered(win: BrowserWindow): void {
  const shell = parentWindow()
  if (shell) {
    const { x, y } = cardPositionOver(shell.getBounds())
    win.setPosition(x, y)
  }
  win.show()
  win.focus()
}

function broadcastState(): void {
  parentWindow()?.webContents.send(UPDATE_CHANNELS.stateChanged, currentState)
}

/**
 * Keep the card off the shell window while it shows its first-run guide: two
 * cards stacked on one window ask a new user for two decisions at once. The
 * update itself carries on underneath — only the card waits, and it comes out
 * the moment the hold lifts.
 */
export function holdUpdateWindow(hold: boolean): void {
  if (hold === held) return
  held = hold
  const win = updateWin && !updateWin.isDestroyed() ? updateWin : null
  if (hold) {
    if (win?.isVisible()) {
      owed = true
      win.hide()
    }
    return
  }
  if (!owed) return
  owed = false
  if (win) {
    showCentered(win)
    return
  }
  const parent = parentWindow()
  if (parent && currentState) showUpdateWindow(parent, currentState, actions ?? dummyActions)
}

/**
 * The two channels the shell window invokes from Settings → About. That call
 * happens on mount — long before any update is known, which on a fresh launch
 * is every launch — so these cannot live behind showUpdateWindow: a handler
 * that only exists once the dialog has opened cannot answer the very first
 * invoke, and ipcRenderer.invoke rejects with "No handler registered".
 * currentState is null until the updater reports something, and null is the
 * answer ("no update known"), not an error, so module load is the right
 * registration point: this module is pulled in statically by updater.ts at
 * main-process start, long before any renderer exists.
 */
function registerSettingsIpc(): void {
  ipcMain.handle(UPDATE_CHANNELS.getState, () => currentState)
  // Settings → About "update to vX": surface the dialog again (it may have
  // been minimized) and, when nothing has started yet, start the download.
  // Returns false while no update is known — the settings button stays
  // hidden in that state, so callers treat it as a no-op.
  ipcMain.handle(UPDATE_CHANNELS.openForUpdate, (): boolean => {
    if (!currentState) return false
    if (updateWin && !updateWin.isDestroyed()) {
      showCentered(updateWin)
    } else {
      const parent = parentWindow()
      if (parent) {
        showUpdateWindow(parent, currentState, actions ?? dummyActions, { userAsked: true })
      }
    }
    if (currentState.phase === 'available' || currentState.phase === 'error') actions?.onDownload()
    return true
  })
}
registerSettingsIpc()

/**
 * The dialog's own channels. They stay here: only renderer/update.html loads
 * preload/update.js, and that file exists solely because showUpdateWindow
 * created the window, so nothing can reach these handlers before then. Their
 * callbacks read `actions`, which is only assigned alongside that window.
 */
function registerIpc(): void {
  if (ipcRegistered) return
  ipcRegistered = true
  ipcMain.handle(UPDATE_CHANNELS.download, () => actions?.onDownload())
  ipcMain.handle(UPDATE_CHANNELS.install, () => actions?.onInstall())
  ipcMain.handle(UPDATE_CHANNELS.later, () => actions?.onLater())
  ipcMain.handle(UPDATE_CHANNELS.openDownload, () => actions?.onOpenDownload())
}

/** keeps the handler total when actions are missing (cannot happen today) */
const dummyActions: UpdateActions = {
  onDownload: () => {},
  onInstall: () => {},
  onLater: () => {},
  onOpenDownload: () => {},
}

/** the freshest pushed state (null before the first update was ever seen) */
export function currentUpdateUiState(): UpdateUiState | null {
  return currentState
}

/**
 * `userAsked`: the user asked for the card just now (Check for Updates…,
 * Settings → About), so it shows even over the first-run guide.
 */
export function showUpdateWindow(
  parent: BrowserWindow | null,
  state: UpdateUiState,
  windowActions: UpdateActions,
  { userAsked = false }: { userAsked?: boolean } = {},
): void {
  currentState = state
  actions = windowActions
  if (parent && !parent.isDestroyed()) lastParent = parent
  registerIpc()
  broadcastState()
  const wait = held && !userAsked

  if (updateWin && !updateWin.isDestroyed()) {
    updateWin.webContents.send(UPDATE_CHANNELS.changed, currentState)
    if (wait) owed = true
    else showCentered(updateWin)
    return
  }
  if (wait) {
    // no window yet: it is created, centered and shown when the hold lifts
    owed = true
    return
  }

  const win = new BrowserWindow({
    ...CARD,
    ...(parent && !parent.isDestroyed() ? { parent, ...cardPositionOver(parent.getBounds()) } : {}),
    frame: false,
    transparent: true,
    backgroundColor: '#00000000',
    resizable: false,
    minimizable: false,
    maximizable: false,
    fullscreenable: false,
    show: false,
    title: state.strings.title,
    webPreferences: {
      preload: join(__dirname, '../preload/update.js'),
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
    },
  })
  updateWin = win

  win.once('ready-to-show', () => {
    // the guide can come up while the card is still loading
    if (held && !userAsked) owed = true
    else win.show()
  })
  win.on('closed', () => {
    updateWin = null
    if (!closingProgrammatically) actions?.onLater()
    closingProgrammatically = false
  })

  if (process.env.ELECTRON_RENDERER_URL) {
    void win.loadURL(`${process.env.ELECTRON_RENDERER_URL}/update.html`)
  } else {
    void win.loadFile(join(__dirname, '../renderer/update.html'))
  }
}

export function isUpdateWindowOpen(): boolean {
  return updateWin !== null && !updateWin.isDestroyed()
}

export function pushUpdateState(patch: Partial<UpdateUiState>): void {
  if (!currentState) return
  currentState = { ...currentState, ...patch }
  if (updateWin && !updateWin.isDestroyed()) {
    updateWin.webContents.send(UPDATE_CHANNELS.changed, currentState)
  }
  broadcastState()
}

/** Forget the known update (channel switch): About stops offering it and open-for-update answers false. */
export function clearUpdateState(): void {
  closeUpdateWindow()
  currentState = null
  broadcastState()
}

export function closeUpdateWindow(): void {
  owed = false
  if (updateWin && !updateWin.isDestroyed()) {
    closingProgrammatically = true
    updateWin.close()
  }
  updateWin = null
}
