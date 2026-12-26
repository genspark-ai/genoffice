import { join } from 'node:path'
import { BrowserWindow } from 'electron'
import {
  hoverCardBounds,
  parseHoverCardSize,
  type HoverCardContent,
  type HoverCardRequest,
} from '../shared/tab-hover-card'

/**
 * The window that shows a tab's hover card (shared/tab-hover-card.ts).
 *
 * A window of its own, like the voice overlay: the editors are views painted
 * over the shell page, so nothing the strip draws below itself can be seen.
 * It never takes focus or the pointer — it cannot be focused, and presses go
 * through it to whatever is underneath — and it is only ever shown over the
 * shell window while that window is the one in use.
 */
export interface TabHoverCard {
  /** show the card under the tab at `anchor` (window CSS px), or move it there */
  show(content: HoverCardContent, anchor: Pick<HoverCardRequest, 'left' | 'right'>): void
  hide(): void
  dispose(): void
}

export function createTabHoverCard(host: BrowserWindow, stripHeight: () => number): TabHoverCard {
  let card: BrowserWindow | null = null
  let loaded: Promise<unknown> = Promise.resolve()
  // every show and hide takes a turn; an answer that belongs to an earlier one is dropped
  let turn = 0

  const ensure = (): BrowserWindow => {
    if (card && !card.isDestroyed()) return card
    const win = new BrowserWindow({
      parent: host,
      width: 320,
      height: 80,
      show: false,
      frame: false,
      transparent: true,
      hasShadow: false,
      resizable: false,
      movable: false,
      minimizable: false,
      maximizable: false,
      fullscreenable: false,
      focusable: false,
      skipTaskbar: true,
      webPreferences: { contextIsolation: true, nodeIntegration: false, sandbox: true },
    })
    win.setIgnoreMouseEvents(true)
    loaded = (
      process.env.ELECTRON_RENDERER_URL
        ? win.loadURL(`${process.env.ELECTRON_RENDERER_URL}/tab-card.html`)
        : win.loadFile(join(__dirname, '../renderer/tab-card.html'))
    ).catch(() => {})
    card = win
    return win
  }

  const hide = (): void => {
    turn++
    if (card && !card.isDestroyed() && card.isVisible()) card.hide()
  }

  const show: TabHoverCard['show'] = (content, anchor) => {
    // a card is for the window in use: never over another application, never for a hidden strip
    if (host.isDestroyed() || !host.isVisible() || host.isMinimized() || !host.isFocused()) {
      hide()
      return
    }
    const mine = ++turn
    const win = ensure()
    void loaded
      .then(() =>
        mine === turn && !win.isDestroyed()
          ? win.webContents.executeJavaScript(`window.tabCard?.show(${JSON.stringify(content)})`)
          : null,
      )
      .then((answer: unknown) => {
        const size = parseHoverCardSize(answer)
        if (!size || mine !== turn || win.isDestroyed() || host.isDestroyed()) return
        win.setBounds(hoverCardBounds(host.getContentBounds(), stripHeight(), anchor, size))
        if (!win.isVisible()) win.showInactive()
      })
      .catch(() => {})
  }

  // the card belongs to one place in one window: anything that moves either takes it down
  const events = [
    'blur',
    'move',
    'resize',
    'hide',
    'minimize',
    'enter-full-screen',
    'leave-full-screen',
  ]
  const emitter: NodeJS.EventEmitter = host
  for (const event of events) emitter.on(event, hide)

  const dispose = (): void => {
    turn++
    for (const event of events) emitter.off(event, hide)
    if (card && !card.isDestroyed()) card.destroy()
    card = null
  }
  host.once('closed', dispose)

  return { show, hide, dispose }
}
