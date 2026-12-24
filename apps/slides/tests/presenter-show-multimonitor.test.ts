import { EventEmitter } from 'node:events'
import { afterEach, beforeAll, beforeEach, describe, expect, it, vi } from 'vitest'

interface Rect {
  x: number
  y: number
  width: number
  height: number
}

interface FakeDisplay {
  id: number
  bounds: Rect
  workArea: Rect
}

const { FakeBrowserWindow, DISPLAY_1, DISPLAY_2, screenState, screenEmitter, handlers } =
  await vi.hoisted(async () => {
    const { EventEmitter: EE } = await import('node:events')
    class FakeBrowserWindow extends EE {
      static fromWebContents = vi.fn(() => null as FakeBrowserWindow | null)
      static instances: FakeBrowserWindow[] = []
      static focused: FakeBrowserWindow | null = null
      static getFocusedWindow = () => FakeBrowserWindow.focused

      webContents: { id: number; isDestroyed: () => boolean; send: ReturnType<typeof vi.fn> }
      bounds: Rect
      fullscreen = false
      simpleFullscreen = false
      destroyed = false
      calls: string[] = []

      constructor(opts: { x?: number; y?: number; width?: number; height?: number } = {}) {
        super()
        this.bounds = {
          x: opts.x ?? 0,
          y: opts.y ?? 0,
          width: opts.width ?? 800,
          height: opts.height ?? 600,
        }
        const id = 100 + FakeBrowserWindow.instances.length
        this.webContents = { id, isDestroyed: () => this.destroyed, send: vi.fn() }
        FakeBrowserWindow.instances.push(this)
      }

      getBounds(): Rect {
        return { ...this.bounds }
      }
      setBounds(r: Rect): void {
        this.calls.push(`setBounds:${r.x},${r.y},${r.width},${r.height}`)
        this.bounds = { ...r }
      }
      show(): void {
        this.calls.push('show')
      }
      showInactive(): void {
        this.calls.push('showInactive')
      }
      focuses = 0
      focus(): void {
        this.focuses += 1
      }
      isFullScreen(): boolean {
        return this.fullscreen
      }
      setFullScreen(flag: boolean): void {
        this.calls.push(`setFullScreen:${flag}`)
        this.fullscreen = flag
      }
      isSimpleFullScreen(): boolean {
        return this.simpleFullscreen
      }
      setSimpleFullScreen(flag: boolean): void {
        this.calls.push(`setSimpleFullScreen:${flag}`)
        this.simpleFullscreen = flag
      }
      isDestroyed(): boolean {
        return this.destroyed
      }
      close(): void {
        this.calls.push('close')
        this.destroyed = true
        this.emit('closed')
      }
      loadURL = vi.fn(() => Promise.resolve())
    }

    const DISPLAY_1: FakeDisplay = {
      id: 1,
      bounds: { x: 0, y: 0, width: 1920, height: 1080 },
      workArea: { x: 0, y: 32, width: 1920, height: 1048 },
    }
    const DISPLAY_2: FakeDisplay = {
      id: 2,
      bounds: { x: 1920, y: 0, width: 1920, height: 1080 },
      workArea: { x: 1920, y: 0, width: 1920, height: 1080 },
    }

    return {
      FakeBrowserWindow,
      DISPLAY_1,
      DISPLAY_2,
      screenState: { displays: [DISPLAY_1, DISPLAY_2] as FakeDisplay[] },
      screenEmitter: new EE(),
      handlers: new Map<string, (...args: never[]) => unknown>(),
    }
  })

vi.mock('electron', () => ({
  BrowserWindow: FakeBrowserWindow,
  ipcMain: {
    handle: (channel: string, fn: (...args: never[]) => unknown) => handlers.set(channel, fn),
    on: () => {},
  },
  screen: {
    getPrimaryDisplay: () => screenState.displays[0]!,
    getAllDisplays: () => screenState.displays,
    getDisplayMatching: (rect: Rect) =>
      screenState.displays.find(
        (d) =>
          rect.x >= d.bounds.x &&
          rect.x < d.bounds.x + d.bounds.width &&
          rect.y >= d.bounds.y &&
          rect.y < d.bounds.y + d.bounds.height,
      ) ?? screenState.displays[0]!,
    on: (ev: string, fn: (...args: unknown[]) => void) => screenEmitter.on(ev, fn),
  },
  webContents: { fromId: () => null },
}))
vi.mock('../src/main/shaped-metrics', () => ({
  shapedMetricsReady: async () => {},
  refineComplexWidths: async () => {},
  complexScriptOf: () => null,
  initShapedMetrics: () => {},
  gtMeasure: (t: string) => ({ width: t.length * 8 }),
  shapedFamily: () => null,
  shapedMeasure: () => ({ width: 0 }),
}))

import { registerPresenterIpc } from '../src/main/presenter-show'
import {
  sessions,
  setSlidesHostWindowHook,
  setSlidesShellWindow,
  type Session,
} from '../src/main/session-state'

function makePresenterWc(id: number) {
  const emitter = new EventEmitter()
  return {
    id,
    isDestroyed: () => false,
    send: vi.fn(),
    focus: vi.fn(),
    once: (ev: string, fn: (...args: unknown[]) => void) => emitter.once(ev, fn),
    emit: (ev: string, ...args: unknown[]) => emitter.emit(ev, ...args),
  }
}

const invoke = (sender: ReturnType<typeof makePresenterWc>, channel: string, ...args: unknown[]) =>
  (handlers.get(channel) as (...a: unknown[]) => unknown)({ sender }, ...args)

describe('presenter-show multi-monitor handling', () => {
  const originalPlatform = process.platform

  beforeAll(() => {
    registerPresenterIpc()
  })

  beforeEach(() => {
    FakeBrowserWindow.instances = []
    FakeBrowserWindow.focused = null
    FakeBrowserWindow.fromWebContents.mockReset()
    FakeBrowserWindow.fromWebContents.mockReturnValue(null)
    screenState.displays = [DISPLAY_1, DISPLAY_2]
    sessions.clear()
    setSlidesShellWindow(null)
    setSlidesHostWindowHook(null)
    Object.defineProperty(process, 'platform', { value: 'linux', configurable: true })
  })

  afterEach(() => {
    Object.defineProperty(process, 'platform', { value: originalPlatform, configurable: true })
    vi.useRealTimers()
  })

  it('shows the audience window inactive on the external display and refocuses presenter', async () => {
    const shell = new FakeBrowserWindow(DISPLAY_1.bounds)
    setSlidesShellWindow(shell as unknown as Electron.BrowserWindow)
    const presenter = makePresenterWc(1)
    sessions.set(1, {} as Session)

    expect(await invoke(presenter, 'slides:presenter-start')).toEqual({ audience: true })
    const audience = FakeBrowserWindow.instances[1]!
    audience.emit('ready-to-show')

    expect(audience.calls).toEqual([
      'setBounds:1920,0,1920,1080',
      'showInactive',
      'setBounds:1920,0,1920,1080',
      'setFullScreen:true',
    ])
    expect(presenter.focus).toHaveBeenCalledTimes(1)

    await invoke(presenter, 'slides:presenter-end')
  })

  it('detects the detached host window display via showChrome.hostWindow', async () => {
    const shellOnPrimary = new FakeBrowserWindow(DISPLAY_1.bounds)
    const detachedOnSecondary = new FakeBrowserWindow(DISPLAY_2.bounds)
    setSlidesShellWindow(shellOnPrimary as unknown as Electron.BrowserWindow)
    setSlidesHostWindowHook(() => detachedOnSecondary as unknown as Electron.BrowserWindow)

    const presenter = makePresenterWc(2)
    sessions.set(2, {} as Session)

    expect(await invoke(presenter, 'slides:presenter-start')).toEqual({ audience: true })
    const audience = FakeBrowserWindow.instances[2]!
    // Presenter is on display 2, so audience must open on display 1 (not display 2)
    expect(audience.bounds).toEqual(DISPLAY_1.bounds)

    await invoke(presenter, 'slides:presenter-end')
  })

  it('waits for leave-full-screen before moving and re-fullscreening on swap', async () => {
    const host = new FakeBrowserWindow(DISPLAY_1.bounds)
    host.fullscreen = true
    setSlidesShellWindow(host as unknown as Electron.BrowserWindow)

    const presenter = makePresenterWc(3)
    sessions.set(3, {} as Session)

    await invoke(presenter, 'slides:presenter-start')
    const audience = FakeBrowserWindow.instances[1]!
    audience.emit('ready-to-show')
    audience.calls = []
    host.calls = []

    expect(await invoke(presenter, 'slides:presenter-swap')).toBe(true)

    // Both windows must exit fullscreen first and NOT call setBounds before leave-full-screen
    expect(audience.calls).toEqual(['setFullScreen:false'])
    expect(host.calls).toEqual(['setFullScreen:false'])

    audience.emit('leave-full-screen')
    host.emit('leave-full-screen')

    expect(audience.calls).toEqual([
      'setFullScreen:false',
      'setBounds:0,0,1920,1080',
      'setFullScreen:true',
    ])
    expect(host.calls).toEqual([
      'setFullScreen:false',
      'setBounds:1920,0,1920,1080',
      'setFullScreen:true',
    ])

    await invoke(presenter, 'slides:presenter-end')
  })

  it('swaps using tracked audienceDisplayId when compositor reports overlapping bounds (Wayland)', async () => {
    const host = new FakeBrowserWindow(DISPLAY_1.bounds)
    setSlidesShellWindow(host as unknown as Electron.BrowserWindow)

    const presenter = makePresenterWc(4)
    sessions.set(4, {} as Session)

    await invoke(presenter, 'slides:presenter-start')
    const audience = FakeBrowserWindow.instances[1]!
    // Simulate Wayland reporting (0, 0) for the audience window
    audience.bounds = { ...DISPLAY_1.bounds }

    expect(await invoke(presenter, 'slides:presenter-swap')).toBe(true)
    expect(host.bounds).toEqual(DISPLAY_2.workArea)
    expect(audience.bounds).toEqual(DISPLAY_1.bounds)

    await invoke(presenter, 'slides:presenter-end')
  })

  it('opens the audience window on display-added and closes cleanly on display-removed', async () => {
    screenState.displays = [DISPLAY_1]
    const host = new FakeBrowserWindow(DISPLAY_1.bounds)
    setSlidesShellWindow(host as unknown as Electron.BrowserWindow)

    const presenter = makePresenterWc(5)
    sessions.set(5, {} as Session)

    expect(await invoke(presenter, 'slides:presenter-start')).toEqual({ audience: false })
    expect(FakeBrowserWindow.instances).toHaveLength(1)

    // Plug in external projector
    screenState.displays = [DISPLAY_1, DISPLAY_2]
    screenEmitter.emit('display-added', {}, DISPLAY_2)

    expect(FakeBrowserWindow.instances).toHaveLength(2)
    expect(presenter.send).toHaveBeenCalledWith('slides:presenter-audience-changed', true)

    // Unplug external projector
    const audience = FakeBrowserWindow.instances[1]!
    screenState.displays = [DISPLAY_1]
    screenEmitter.emit('display-removed', {}, DISPLAY_2)

    expect(audience.isDestroyed()).toBe(true)
    expect(presenter.send).toHaveBeenCalledWith('slides:presenter-audience-changed', false)

    await invoke(presenter, 'slides:presenter-end')
  })

  it('re-applies fullscreen bounds when the audience display metrics change', async () => {
    const host = new FakeBrowserWindow(DISPLAY_1.bounds)
    setSlidesShellWindow(host as unknown as Electron.BrowserWindow)

    const presenter = makePresenterWc(6)
    sessions.set(6, {} as Session)

    await invoke(presenter, 'slides:presenter-start')
    const audience = FakeBrowserWindow.instances[1]!
    audience.emit('ready-to-show')
    audience.calls = []

    const resized: FakeDisplay = {
      id: 2,
      bounds: { x: 1920, y: 0, width: 1280, height: 720 },
      workArea: { x: 1920, y: 0, width: 1280, height: 720 },
    }
    screenState.displays = [DISPLAY_1, resized]
    screenEmitter.emit('display-metrics-changed', {}, resized, ['bounds'])
    audience.emit('leave-full-screen')

    expect(audience.calls).toEqual([
      'setFullScreen:false',
      'setBounds:1920,0,1280,720',
      'setFullScreen:true',
    ])

    // the refit window took the keys as it entered full screen: they go back to Presenter View
    presenter.focus.mockClear()
    FakeBrowserWindow.focused = audience
    audience.emit('enter-full-screen')
    expect(host.focuses).toBe(1)
    expect(presenter.focus).toHaveBeenCalledTimes(1)

    await invoke(presenter, 'slides:presenter-end')
  })

  it('waits 600ms after leave-full-screen before moving native fullscreen host on macOS', async () => {
    vi.useFakeTimers()
    Object.defineProperty(process, 'platform', { value: 'darwin', configurable: true })

    const host = new FakeBrowserWindow(DISPLAY_1.bounds)
    host.fullscreen = true
    setSlidesShellWindow(host as unknown as Electron.BrowserWindow)

    const presenter = makePresenterWc(7)
    sessions.set(7, {} as Session)

    await invoke(presenter, 'slides:presenter-start')
    const audience = FakeBrowserWindow.instances[1]!
    audience.emit('ready-to-show')
    host.calls = []

    expect(await invoke(presenter, 'slides:presenter-swap')).toBe(true)
    expect(host.calls).toEqual(['setFullScreen:false'])

    // 580ms passes before macOS emits leave-full-screen: fallback (2000ms) must NOT have fired
    vi.advanceTimersByTime(580)
    expect(host.calls).toEqual(['setFullScreen:false'])

    host.emit('leave-full-screen')
    // Must still wait 600ms after leave-full-screen before setBounds + setFullScreen(true)
    vi.advanceTimersByTime(599)
    expect(host.calls).toEqual(['setFullScreen:false'])

    vi.advanceTimersByTime(1)
    expect(host.calls).toEqual([
      'setFullScreen:false',
      'setBounds:1920,0,1920,1080',
      'setFullScreen:true',
    ])

    // the window takes the keys again once it is in full screen on the other display
    FakeBrowserWindow.focused = audience
    host.emit('enter-full-screen')
    expect(host.focuses).toBe(1)

    await invoke(presenter, 'slides:presenter-end')
  })

  it('places an audience window that finishes loading on the display it was moved to meanwhile', async () => {
    const host = new FakeBrowserWindow(DISPLAY_1.bounds)
    setSlidesShellWindow(host as unknown as Electron.BrowserWindow)

    const presenter = makePresenterWc(8)
    sessions.set(8, {} as Session)

    await invoke(presenter, 'slides:presenter-start')
    const audience = FakeBrowserWindow.instances[1]!
    const resized: FakeDisplay = {
      id: 2,
      bounds: { x: 1920, y: 0, width: 1280, height: 720 },
      workArea: { x: 1920, y: 0, width: 1280, height: 720 },
    }
    screenState.displays = [DISPLAY_1, resized]
    screenEmitter.emit('display-metrics-changed', {}, resized, ['bounds'])
    audience.calls = []

    audience.emit('ready-to-show')
    expect(audience.calls[0]).toBe('setBounds:1920,0,1280,720')

    await invoke(presenter, 'slides:presenter-end')
  })
})
