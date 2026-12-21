import { release } from 'node:os'
import { join } from 'node:path'
import { BrowserWindow, globalShortcut, screen } from 'electron'
import { getUiLang } from '@genoffice/i18n'

/**
 * While a spoken command operates another application, a click-through border
 * marks every display, and Esc or the pointer flung into the top-left corner of its display
 * stops the command and refuses the rest of its actions.
 */

const CORNER_PX = 4
// Windows before 10 2004 has no exclusion: a protected window is captured as a black one
const CAPTURE_EXCLUSION =
  process.platform !== 'win32' || Number(release().split('.')[2] ?? 0) >= 19041
const POLL_MS = 120
const MARKS_MAX = 6
/** how long what was pointed out stays once the command is over */
const MARKS_MS = 8000

export interface Mark {
  /** in screen points */
  x: number
  y: number
  width: number
  height: number
  label: string
}

export const STOPPED = 'The user stopped this: do nothing more and say that it stopped.'

export interface Takeover {
  /** before an action in another application: throws once the user has stopped the command */
  hold(): void
  /** the user stopped the command by voice or the Stop button: the action under way ends at its next step */
  halt(): void
  /** the command is over: drop the border and forget the stop */
  release(): void
  /** where the next action lands, in screen points: the overlay's own pointer goes there and ripples */
  point(at: { x: number; y: number }): void
  /** what the command is acting on now, shown under the badge; '' for nothing */
  step(text: string): void
  /** the command has turned to another application: the user's own input is watched from here on */
  watch(): void
  /** the command waits for the user to finish with the mouse or keyboard: the badge says so, put up for it if need be */
  paused(on: boolean): void
  /** frame something on the screen without touching it: it stays a while after the command */
  mark(mark: Mark): void
  /** take down what was pointed out: it is of a screen that is about to change */
  unmark(): void
  /** run our own Esc key press without it counting as the user's stop */
  quietly<T>(fn: () => Promise<T>): Promise<T>
}

export function createTakeover(
  onStop: () => void,
  /** starts watching the user's own input: returns what ends it */
  startWatch: () => () => void = () => () => {},
): Takeover {
  let windows: BrowserWindow[] = []
  let stepText = ''
  let pointAt: { x: number; y: number } | null = null
  let marks: Mark[] = []
  let fading: ReturnType<typeof setTimeout> | null = null

  const ready = new WeakSet<BrowserWindow>()

  const tell = (win: BrowserWindow, call: string): void => {
    if (win.isDestroyed() || !ready.has(win)) return
    win.webContents.executeJavaScript(`window.voiceOverlay?.${call}`).catch(() => {})
  }
  let disarm: (() => void) | null = null
  let unwatch: (() => void) | null = null
  let stopped = false
  let pausedNow = false
  let quiet = 0

  const showPoint = (win: BrowserWindow, at: { x: number; y: number }): void => {
    if (win.isDestroyed()) return
    const bounds = win.getBounds()
    const x = at.x - bounds.x
    const y = at.y - bounds.y
    const inside = x >= 0 && y >= 0 && x < bounds.width && y < bounds.height
    tell(win, inside ? `point(${Math.round(x)}, ${Math.round(y)})` : 'point(null)')
  }

  const showMarks = (win: BrowserWindow): void => {
    if (win.isDestroyed()) return
    const bounds = win.getBounds()
    const here = marks
      .map((mark) => ({ ...mark, x: mark.x - bounds.x, y: mark.y - bounds.y }))
      .filter(
        (mark) =>
          mark.x < bounds.width &&
          mark.y < bounds.height &&
          mark.x + mark.width > 0 &&
          mark.y + mark.height > 0,
      )
    tell(win, `marks(${JSON.stringify(here)})`)
  }

  const close = (): void => {
    if (fading) clearTimeout(fading)
    fading = null
    marks = []
    for (const win of windows) if (!win.isDestroyed()) win.destroy()
    windows = []
  }

  const show = (): void => {
    if (windows.length) return
    for (const display of screen.getAllDisplays()) {
      const win = new BrowserWindow({
        ...display.bounds,
        frame: false,
        transparent: true,
        hasShadow: false,
        resizable: false,
        movable: false,
        focusable: false,
        skipTaskbar: true,
        show: false,
        enableLargerThanScreen: true,
        webPreferences: { contextIsolation: true, nodeIntegration: false, sandbox: true },
      })
      win.setIgnoreMouseEvents(true)
      // the pictures the model is shown are of the screen, not of what is drawn over it
      if (CAPTURE_EXCLUSION) win.setContentProtection(true)
      win.setAlwaysOnTop(true, 'screen-saver')
      // without skipTransformProcessType the whole app loses its Dock icon for good
      win.setVisibleOnAllWorkspaces(true, {
        visibleOnFullScreen: true,
        skipTransformProcessType: true,
      })
      const loaded = process.env.ELECTRON_RENDERER_URL
        ? win.loadURL(`${process.env.ELECTRON_RENDERER_URL}/voice-overlay.html?lang=${getUiLang()}`)
        : win.loadFile(join(__dirname, '../renderer/voice-overlay.html'), {
            query: { lang: getUiLang() },
          })
      void loaded.then(() => {
        if (win.isDestroyed()) return
        win.showInactive()
        ready.add(win)
        tell(win, `operating(${Boolean(disarm)})`)
        tell(win, `step(${JSON.stringify(stepText)})`)
        tell(win, `paused(${pausedNow})`)
        if (pointAt) showPoint(win, pointAt)
        showMarks(win)
      })
      windows.push(win)
    }
  }

  const stop = (): void => {
    if (quiet > 0 || stopped || !disarm) return
    stopped = true
    onStop()
  }

  const arm = (): (() => void) => {
    const registered = globalShortcut.register('Escape', stop)
    // a pointer resting in the corner already is not a stop: it has to arrive there
    let away = false
    const timer = setInterval(() => {
      const point = screen.getCursorScreenPoint()
      const origin = screen.getDisplayNearestPoint(point).bounds
      const inCorner = point.x <= origin.x + CORNER_PX && point.y <= origin.y + CORNER_PX
      if (inCorner && away) stop()
      away = !inCorner
    }, POLL_MS)
    return () => {
      clearInterval(timer)
      if (registered) globalShortcut.unregister('Escape')
    }
  }

  const operate = (): void => {
    show()
    disarm = arm()
    for (const win of windows) tell(win, 'operating(true)')
  }

  return {
    hold() {
      if (stopped) throw new Error(STOPPED)
      unwatch ??= startWatch()
      if (!disarm) operate()
    },
    halt() {
      stopped = true
    },
    mark(mark) {
      if (fading) clearTimeout(fading)
      fading = null
      marks = [...marks, { ...mark, label: mark.label.replace(/\s+/g, ' ').trim().slice(0, 40) }]
      marks = marks.slice(-MARKS_MAX)
      show()
      for (const win of windows) showMarks(win)
    },
    unmark() {
      if (!marks.length) return
      if (!disarm) return close()
      marks = []
      for (const win of windows) showMarks(win)
    },
    point(at) {
      pointAt = at
      for (const win of windows) showPoint(win, at)
    },
    step(text) {
      stepText = text.replace(/\s+/g, ' ').trim().slice(0, 60)
      for (const win of windows) tell(win, `step(${JSON.stringify(stepText)})`)
    },
    watch() {
      unwatch ??= startWatch()
    },
    paused(on) {
      pausedNow = on
      // the wait comes before the action that would have put the border up
      if (on && unwatch && !disarm && !stopped) operate()
      for (const win of windows) tell(win, `paused(${on})`)
    },
    release() {
      disarm?.()
      disarm = null
      unwatch?.()
      unwatch = null
      stopped = false
      pausedNow = false
      stepText = ''
      pointAt = null
      if (!marks.length) return close()
      // what was pointed out outlives the command; the border, the badge and the pointer do not
      for (const win of windows) {
        tell(win, 'operating(false)')
        tell(win, 'step("")')
        tell(win, 'point(null)')
      }
      fading ??= setTimeout(close, MARKS_MS)
    },
    async quietly(fn) {
      quiet++
      try {
        return await fn()
      } finally {
        quiet--
      }
    },
  }
}
