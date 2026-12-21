/**
 * Presenter-view multi-screen show, extracted from slides-main.ts: audience
 * window on the external display + presenter->audience state forwarding.
 * The audience window shares the same Session as the presenter (sessions holds
 * one reference per wc.id), so read-only IPC (get-render-slides/get-animations/
 * get-transition…) works naturally, and it sees the in-memory document
 * (including unsaved changes) without re-reading from disk.
 */
import { rendererUrl } from '@genoffice/electron-utils'
import { BrowserWindow, ipcMain, screen } from 'electron'
import type { WebContents } from 'electron'
import type { AudienceNavAction, ShowInkEvent, ShowSyncState } from '../shared/ipc'
import { hostWindowFor, runtime, sessions, viewerWcIds } from './session-state'

interface PresenterShow {
  presenterWc: WebContents
  audienceWin: BrowserWindow | null
  /** Target display id for the audience window (used when the compositor reports overlapping bounds, e.g. Wayland). */
  audienceDisplayId: number | null
  /** Most recent sync state: audience-ready re-sends it when the audience window mounts after the broadcast */
  lastSync: ShowSyncState | null
}
const presenterShows = new Map<number, PresenterShow>()
/** Audience wc.id -> presenter wc.id (routing for navigation actions sent back) */
const audiencePresenter = new Map<number, number>()
/** Pending async leave-full-screen transitions per window, cancelled before starting a new move or on close. */
const pendingFullScreenMoves = new WeakMap<BrowserWindow, () => void>()
const FULLSCREEN_LEAVE_TIMEOUT_MS = 400
let screenListenersRegistered = false

/** The presenter an audience window mirrors, by webContents id */
export const audiencePresenterId = (audienceWcId: number): number | undefined =>
  audiencePresenter.get(audienceWcId)

/** Host window of the presenter renderer (standalone, detached tab window, or the shell window) */
function presenterHostWindow(wc: WebContents): BrowserWindow | null {
  return hostWindowFor(wc) ?? null
}

function hostDisplayFor(host: BrowserWindow | null): Electron.Display {
  return host && typeof screen.getDisplayMatching === 'function'
    ? screen.getDisplayMatching(host.getBounds())
    : screen.getPrimaryDisplay()
}

function pickExternalDisplay(host: BrowserWindow | null): Electron.Display | undefined {
  const hostDisplay = hostDisplayFor(host)
  return (
    screen.getAllDisplays().find((d) => d.id !== hostDisplay.id) ??
    // the e2e host has one display: the audience window shares it
    (process.env.GENOFFICE_E2E_AUDIENCE === '1' ? hostDisplay : undefined)
  )
}

function cancelPendingFullScreenMove(win: BrowserWindow): void {
  pendingFullScreenMoves.get(win)?.()
  pendingFullScreenMoves.delete(win)
}

/**
 * Fullscreen a window on a given display.
 * macOS uses simpleFullScreen to avoid Spaces animations and cross-screen move restrictions.
 * On Linux/Windows, setFullScreen(false) is asynchronous, so wait for leave-full-screen
 * (with a fallback timer) before moving and re-entering fullscreen.
 */
function fullScreenOnDisplay(
  win: BrowserWindow,
  bounds: Electron.Rectangle,
  onDone?: () => void,
): void {
  if (win.isDestroyed?.()) return
  cancelPendingFullScreenMove(win)
  if (process.platform === 'darwin') {
    if (win.isSimpleFullScreen?.()) win.setSimpleFullScreen(false)
    win.setBounds(bounds)
    win.setSimpleFullScreen(true)
    onDone?.()
    return
  }
  const place = (): void => {
    if (win.isDestroyed?.()) return
    win.setBounds(bounds)
    win.setFullScreen(true)
    onDone?.()
  }
  if (win.isFullScreen?.()) {
    let settled = false
    const finish = (): void => {
      if (settled) return
      settled = true
      clearTimeout(timer)
      win.removeListener?.('leave-full-screen', finish)
      pendingFullScreenMoves.delete(win)
      place()
    }
    const timer = setTimeout(finish, FULLSCREEN_LEAVE_TIMEOUT_MS)
    pendingFullScreenMoves.set(win, () => {
      if (settled) return
      settled = true
      clearTimeout(timer)
      win.removeListener?.('leave-full-screen', finish)
    })
    win.once('leave-full-screen', finish)
    win.setFullScreen(false)
  } else {
    place()
  }
}

/** Move the presenter host window to another display, preserving its fullscreen form. */
function moveHostToDisplay(
  host: BrowserWindow,
  workArea: Electron.Rectangle,
  onDone?: () => void,
): void {
  if (host.isDestroyed?.()) return
  cancelPendingFullScreenMove(host)
  if (host.isFullScreen?.()) {
    let settled = false
    const finish = (): void => {
      if (settled) return
      settled = true
      clearTimeout(timer)
      host.removeListener?.('leave-full-screen', finish)
      pendingFullScreenMoves.delete(host)
      if (host.isDestroyed?.()) return
      host.setBounds(workArea)
      host.setFullScreen(true)
      onDone?.()
    }
    const timer = setTimeout(finish, FULLSCREEN_LEAVE_TIMEOUT_MS)
    pendingFullScreenMoves.set(host, () => {
      if (settled) return
      settled = true
      clearTimeout(timer)
      host.removeListener?.('leave-full-screen', finish)
    })
    host.once('leave-full-screen', finish)
    host.setFullScreen(false)
  } else if (host.isSimpleFullScreen?.()) {
    host.setSimpleFullScreen(false)
    host.setBounds(workArea)
    host.setSimpleFullScreen(true)
    onDone?.()
  } else {
    host.setBounds(workArea)
    onDone?.()
  }
}

function notifyAudienceState(show: PresenterShow): void {
  const wc = show.presenterWc
  if (!wc.isDestroyed?.() && typeof wc.send === 'function') {
    const active = show.audienceWin != null && !show.audienceWin.isDestroyed?.()
    wc.send('slides:presenter-audience-changed', active)
  }
}

function closeAudienceWindow(show: PresenterShow): void {
  const win = show.audienceWin
  show.audienceWin = null
  show.audienceDisplayId = null
  if (win && !win.isDestroyed?.()) {
    cancelPendingFullScreenMove(win)
    if (process.platform === 'darwin' && win.isSimpleFullScreen?.()) {
      win.setSimpleFullScreen(false)
    }
    win.close()
  }
}

function closePresenterShow(presenterId: number): void {
  const show = presenterShows.get(presenterId)
  if (!show) return
  presenterShows.delete(presenterId)
  closeAudienceWindow(show)
}

function openAudienceWindow(show: PresenterShow, external: Electron.Display): boolean {
  const presenterId = show.presenterWc.id
  const session = sessions.get(presenterId)
  if (!session) return false
  const win = new BrowserWindow({
    ...external.bounds,
    frame: false,
    show: false,
    backgroundColor: '#000000',
    webPreferences: {
      preload: runtime.preloadPath,
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
    },
  })
  show.audienceWin = win
  show.audienceDisplayId = external.id
  sessions.set(win.webContents.id, session)
  audiencePresenter.set(win.webContents.id, presenterId)
  const audienceWcId = win.webContents.id
  viewerWcIds.add(audienceWcId)
  win.once('ready-to-show', () => {
    if (win.isDestroyed?.()) return
    win.setBounds?.(external.bounds)
    // Show inactive so the audience window does not steal focus while Presenter View enters fullscreen
    if (typeof win.showInactive === 'function') win.showInactive()
    else win.show()
    fullScreenOnDisplay(win, external.bounds, () => {
      if (!show.presenterWc.isDestroyed?.() && typeof show.presenterWc.focus === 'function') {
        show.presenterWc.focus()
      }
    })
  })
  win.on('closed', () => {
    cancelPendingFullScreenMove(win)
    sessions.delete(audienceWcId)
    viewerWcIds.delete(audienceWcId)
    audiencePresenter.delete(audienceWcId)
    const s = presenterShows.get(presenterId)
    if (s?.audienceWin === win) {
      s.audienceWin = null
      s.audienceDisplayId = null
      notifyAudienceState(s)
    }
  })
  void win.loadURL(rendererUrl(runtime.rendererDevUrl, 'slides', { mode: 'audience' }))
  return true
}

function ensureScreenListeners(): void {
  if (screenListenersRegistered || typeof screen.on !== 'function') return
  screenListenersRegistered = true

  screen.on('display-added', () => {
    for (const show of presenterShows.values()) {
      if (show.audienceWin && !show.audienceWin.isDestroyed?.()) continue
      const external = pickExternalDisplay(presenterHostWindow(show.presenterWc))
      if (external && openAudienceWindow(show, external)) {
        notifyAudienceState(show)
      }
    }
  })

  screen.on('display-removed', (_e, oldDisplay) => {
    const remainingIds = new Set(screen.getAllDisplays().map((d) => d.id))
    for (const show of presenterShows.values()) {
      const win = show.audienceWin
      if (!win || win.isDestroyed?.()) continue
      const lostDisplay =
        show.audienceDisplayId === oldDisplay.id ||
        (show.audienceDisplayId != null && !remainingIds.has(show.audienceDisplayId))
      if (!lostDisplay) continue
      const nextExternal = pickExternalDisplay(presenterHostWindow(show.presenterWc))
      if (nextExternal) {
        show.audienceDisplayId = nextExternal.id
        fullScreenOnDisplay(win, nextExternal.bounds)
      } else {
        // Close cleanly rather than letting the WM relocate a fullscreen audience window onto the presenter display
        closeAudienceWindow(show)
        notifyAudienceState(show)
      }
    }
  })

  screen.on('display-metrics-changed', (_e, display, changedMetrics) => {
    if (!changedMetrics.some((m) => m === 'bounds' || m === 'scaleFactor')) return
    for (const show of presenterShows.values()) {
      const win = show.audienceWin
      if (!win || win.isDestroyed?.()) continue
      if (show.audienceDisplayId === display.id) {
        fullScreenOnDisplay(win, display.bounds)
      }
    }
  })
}

/** Register the slides:presenter-* / slides:audience-* channels (called from registerSlidesIpc). */
export function registerPresenterIpc(): void {
  ipcMain.handle('slides:presenter-start', (e) => {
    ensureScreenListeners()
    const existing = presenterShows.get(e.sender.id)
    if (existing) {
      if (!existing.audienceWin || existing.audienceWin.isDestroyed?.()) {
        const external = pickExternalDisplay(presenterHostWindow(e.sender))
        if (external) openAudienceWindow(existing, external)
      }
      return { audience: existing.audienceWin != null && !existing.audienceWin.isDestroyed?.() }
    }
    const show: PresenterShow = {
      presenterWc: e.sender,
      audienceWin: null,
      audienceDisplayId: null,
      lastSync: null,
    }
    presenterShows.set(e.sender.id, show)
    e.sender.once('destroyed', () => closePresenterShow(e.sender.id))

    const external = pickExternalDisplay(presenterHostWindow(e.sender))
    if (!external || !openAudienceWindow(show, external)) return { audience: false }
    return { audience: true }
  })

  ipcMain.on('slides:presenter-sync', (e, state: ShowSyncState) => {
    const show = presenterShows.get(e.sender.id)
    if (!show) return
    show.lastSync = state
    const wc = show.audienceWin?.webContents
    if (wc && !wc.isDestroyed()) wc.send('slides:show-sync', state)
  })

  ipcMain.on('slides:presenter-ink', (e, ev: ShowInkEvent) => {
    const wc = presenterShows.get(e.sender.id)?.audienceWin?.webContents
    if (wc && !wc.isDestroyed()) wc.send('slides:show-ink', ev)
  })

  ipcMain.handle('slides:presenter-swap', (e) => {
    const show = presenterShows.get(e.sender.id)
    const aWin = show?.audienceWin
    const host = presenterHostWindow(e.sender)
    if (!show || !aWin || aWin.isDestroyed?.() || !host || host.isDestroyed?.()) return false
    const hDisplay = hostDisplayFor(host)
    const matchedAudience = screen.getDisplayMatching(aWin.getBounds())
    const allDisplays = screen.getAllDisplays()
    // Compositors such as Wayland can report overlapping bounds for aWin; fall back to tracked/other display
    const aDisplay =
      matchedAudience.id !== hDisplay.id
        ? matchedAudience
        : (allDisplays.find((d) => d.id === show.audienceDisplayId && d.id !== hDisplay.id) ??
          allDisplays.find((d) => d.id !== hDisplay.id))
    if (!aDisplay || aDisplay.id === hDisplay.id) return false
    show.audienceDisplayId = hDisplay.id
    fullScreenOnDisplay(aWin, hDisplay.bounds)
    moveHostToDisplay(host, aDisplay.workArea, () => {
      if (!show.presenterWc.isDestroyed?.() && typeof show.presenterWc.focus === 'function') {
        show.presenterWc.focus()
      }
    })
    return true
  })

  ipcMain.handle('slides:presenter-end', (e) => {
    closePresenterShow(e.sender.id)
  })

  ipcMain.handle('slides:audience-ready', (e) => {
    const pid = audiencePresenter.get(e.sender.id)
    return (pid != null ? presenterShows.get(pid)?.lastSync : null) ?? null
  })

  ipcMain.on('slides:audience-nav', (e, action: AudienceNavAction) => {
    const pid = audiencePresenter.get(e.sender.id)
    const wc = pid != null ? presenterShows.get(pid)?.presenterWc : null
    if (wc && !wc.isDestroyed()) wc.send('slides:audience-nav', action)
  })
}
