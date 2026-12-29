/**
 * The Find key with the keyboard inside the preview. The whole app is mounted and its preview
 * frame runs the document the app served to it, inspector included, so a key pressed in the frame
 * travels the real way: inspector, postMessage, the frame's own check, the app.
 */
import { readFile } from 'node:fs/promises'
import { fileURLToPath } from 'node:url'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { act, createElement, type ReactElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { EditorView } from '@codemirror/view'
import App from '../src/renderer/App'
import { PresentView } from '../src/renderer/PresentView'
import { LocaleProvider } from '../src/renderer/i18n/locale'
import { PreviewFrame } from '../src/renderer/preview/PreviewFrame'
import { instrumentForPreview } from '../src/renderer/preview/instrument'
import { buildParseMap } from '../src/renderer/document/parse-map'
import inspectorSource from '../src/renderer/preview/inspector.js?raw'

const PAGE =
  '<!doctype html>\n<html>\n<body>\n<h1>Alpha</h1>\n<p>Call 13800138000 now</p>\n</body>\n</html>\n'
// jsdom names no platform, which both the app and the inspector read as "not a Mac"
const FIND_KEY = { key: 'f', ctrlKey: true }

let host: HTMLElement
let root: Root
/** the document the app last served to html-preview:// */
let served = ''
/** every message a preview frame posted to the app */
let posted: Array<{ type: string; version: number }> = []
const clientRects = Range.prototype.getClientRects

/** Enough of the preload API for the app to open one document. */
function makeHtmlApi() {
  const explicit: Record<string, unknown> = {
    consumePending: () => Promise.resolve('/tmp/page.html'),
    readFile: () => Promise.resolve(PAGE),
    getPreviewInfo: () => Promise.resolve({ url: 'html-preview://test/' }),
    updatePreview: (html: string) => {
      served = html
    },
  }
  const fallbacks = new Map<string, unknown>()
  return new Proxy(explicit, {
    get(target, prop: string) {
      if (prop in target) return target[prop]
      if (!fallbacks.has(prop))
        // a subscription hands back its unsubscribe; a request resolves to nothing
        fallbacks.set(prop, prop.startsWith('on') ? () => () => {} : () => Promise.resolve(null))
      return fallbacks.get(prop)
    },
  })
}

beforeEach(() => {
  vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true)
  vi.stubGlobal('htmlApi', makeHtmlApi())
  vi.stubGlobal(
    'ResizeObserver',
    class {
      observe() {}
      unobserve() {}
      disconnect() {}
    },
  )
  vi.stubGlobal('matchMedia', () => ({
    matches: false,
    addEventListener() {},
    removeEventListener() {},
  }))
  // jsdom lays nothing out; the source editor measures its lines once it is mounted
  Range.prototype.getClientRects = () => [] as unknown as DOMRectList
  localStorage.clear()
  served = ''
  posted = []
  host = document.body.appendChild(document.createElement('div'))
  root = createRoot(host)
})

afterEach(() => {
  act(() => root.unmount())
  host.remove()
  document.querySelectorAll('iframe').forEach((frame) => frame.remove())
  Range.prototype.getClientRects = clientRects
  vi.restoreAllMocks()
  vi.unstubAllGlobals()
})

async function settle(): Promise<void> {
  for (let i = 0; i < 8; i++)
    await act(async () => {
      await new Promise((resolve) => setTimeout(resolve, 0))
    })
}

async function mount(element: ReactElement): Promise<void> {
  await act(async () => {
    root.render(createElement(LocaleProvider, { initial: 'en' }, element))
  })
  await settle()
}

const previewFrame = () => host.querySelector<HTMLIFrameElement>('.preview-frame')!
const findPanel = () => host.querySelector('.find-panel')
const findFields = () => [...host.querySelectorAll<HTMLInputElement>('.find-panel .find-input')]
const openDialog = () => document.querySelector('[role="dialog"][aria-modal="true"]')
const sourceView = () => EditorView.findFromDOM(host.querySelector<HTMLElement>('.cm-editor')!)!

/** A message event as a browser delivers it: with the window it came from. */
function deliver(source: Window | null, data: unknown): void {
  act(() => {
    window.dispatchEvent(new MessageEvent('message', { data, source }))
  })
}

/**
 * Loads a document into the preview frame, as the navigation to html-preview:// does, and
 * returns the frame's window. jsdom leaves the sender out of a posted message; a browser names it.
 */
async function loadPreview(html: string): Promise<Window & typeof globalThis> {
  const win = previewFrame().contentWindow as Window & typeof globalThis
  vi.spyOn(win.parent, 'postMessage').mockImplementation((data: unknown) => {
    posted.push(data as { type: string; version: number })
    window.dispatchEvent(new MessageEvent('message', { data, source: win }))
  })
  act(() => {
    win.document.open()
    win.document.write(html)
    win.document.close()
  })
  // the app answers the inspector's gx:ready with the frame's mode
  await settle()
  expect(posted[0]).toMatchObject({ type: 'gx:ready' })
  return win
}

/** One key pressed with the keyboard in the given frame. */
function press(win: Window & typeof globalThis, init: KeyboardEventInit): KeyboardEvent {
  const event = new win.KeyboardEvent('keydown', { bubbles: true, cancelable: true, ...init })
  act(() => {
    ;(win.document.body ?? win.document).dispatchEvent(event)
  })
  return event
}

const finds = () => posted.filter((msg) => msg.type === 'gx:find')

/** The app's own dialog: Source pane, a selection, right click, "Hide the selection from AI". */
function openHideDialog(): void {
  const from = PAGE.indexOf('13800138000')
  act(() => sourceView().dispatch({ selection: { anchor: from, head: from + 11 } }))
  act(() => {
    host
      .querySelector('.source-editor')!
      .dispatchEvent(new MouseEvent('contextmenu', { bubbles: true, cancelable: true }))
  })
  act(() => host.querySelector<HTMLElement>('.source-ctx-item')!.click())
}

describe('the Find key pressed inside the preview', () => {
  it('opens Find and hands its field the keyboard', async () => {
    await mount(createElement(App))
    const win = await loadPreview(served)
    previewFrame().focus()
    expect(document.activeElement).toBe(previewFrame())
    expect(findPanel()).toBeNull()
    expect(host.querySelector('.workspace')!.className).toContain('view-preview')

    const key = press(win, FIND_KEY)
    expect(key.defaultPrevented).toBe(true)
    expect(finds()).toHaveLength(1)
    expect(findPanel()).not.toBeNull()
    expect(document.activeElement).toBe(findFields()[0])
    // the hits are in the source pane, which comes on screen as it does for the app's own key
    expect(host.querySelector('.workspace')!.className).toContain('view-split')

    // pressed again with Find open and the keyboard back in the page
    previewFrame().focus()
    press(win, FIND_KEY)
    expect(host.querySelectorAll('.find-panel')).toHaveLength(1)
    expect(document.activeElement).toBe(findFields()[0])
  })

  it('opens nothing while a dialog is open, and Find once the dialog is closed', async () => {
    await mount(createElement(App))
    const win = await loadPreview(served)
    openHideDialog()
    const dialog = openDialog()
    expect(dialog).not.toBeNull()
    const field = dialog!.querySelector('input')!
    act(() => field.focus())

    const key = press(win, FIND_KEY)
    // the frame reported the key; it is the app that declines it
    expect(key.defaultPrevented).toBe(true)
    expect(finds()).toHaveLength(1)
    expect(findPanel()).toBeNull()
    expect(openDialog()).toBe(dialog)
    expect(document.activeElement).toBe(field)
    expect(host.querySelector('.workspace')!.className).toContain('view-preview')

    act(() => dialog!.querySelector<HTMLElement>('.modal-actions button')!.click())
    expect(openDialog()).toBeNull()
    press(win, FIND_KEY)
    expect(findPanel()).not.toBeNull()
    expect(document.activeElement).toBe(findFields()[0])
  })

  it('counts only as a well-formed report from the preview frame itself', async () => {
    await mount(createElement(App))
    const win = await loadPreview(served)
    const { version } = posted[0]!
    const stranger = document.body.appendChild(document.createElement('iframe'))

    deliver(stranger.contentWindow, { type: 'gx:find', version })
    deliver(win.parent, { type: 'gx:find', version })
    deliver(null, { type: 'gx:find', version })
    deliver(win, { type: 'gx:find' })
    deliver(win, { type: 'gx:find', version: String(version) })
    deliver(win, { type: 'gx:Find', version })
    deliver(win, 'gx:find')
    // a copy of the page the frame no longer runs
    deliver(win, { type: 'gx:find', version: version + 100 })
    expect(findPanel()).toBeNull()

    deliver(win, { type: 'gx:find', version })
    expect(findPanel()).not.toBeNull()
  })

  it('opens Find and does nothing else, whatever a page adds to a report it fakes', async () => {
    await mount(createElement(App))
    const win = await loadPreview(served)
    const { version } = posted[0]!
    // an element is selected, as it is when the page's own Delete key would remove it
    act(() => {
      win.document
        .querySelector('h1')!
        .dispatchEvent(new win.MouseEvent('click', { bubbles: true, cancelable: true }))
    })
    expect(host.querySelector('.hx-float')).not.toBeNull()
    const source = sourceView().state.doc.toString()
    const before = served
    const open = vi.spyOn(window, 'open').mockImplementation(() => null)

    deliver(win, {
      type: 'gx:find',
      version,
      replace: true,
      query: 'Alpha',
      command: 'delete',
      sid: 1,
      html: '<b>x</b>',
      newText: 'x',
      href: 'https://example.com/',
    })
    await settle()
    const [find, replace] = findFields()
    expect(document.activeElement).toBe(find)
    expect(find!.value).toBe('')
    expect(replace!.value).toBe('')
    expect(sourceView().state.doc.toString()).toBe(source)
    expect(served).toBe(before)
    expect(open).not.toHaveBeenCalled()
    expect(openDialog()).toBeNull()
    expect(host.querySelector('.hx-float')).not.toBeNull()
  })

  it('stays with the page during a presentation in the tab, which has no Find', async () => {
    await mount(createElement(App))
    const win = await loadPreview(served)
    const { version } = posted[0]!
    const present = [...host.querySelectorAll<HTMLElement>('button[aria-haspopup="menu"]')].find(
      (button) => /Present/.test(button.textContent ?? ''),
    )!
    act(() => present.click())
    const inTab = [...host.querySelectorAll<HTMLElement>('.rb-menu [role="menuitem"]')].find(
      (item) => /In this tab/.test(item.textContent ?? ''),
    )!
    act(() => inTab.click())
    // the frame hears of its new mode a moment later
    await settle()
    expect(host.querySelector('.app')!.className).toContain('present')

    const key = press(win, FIND_KEY)
    expect(key.defaultPrevented).toBe(false)
    expect(finds()).toHaveLength(0)
    // a report that arrives all the same is dropped by the app
    deliver(win, { type: 'gx:find', version })
    expect(findPanel()).toBeNull()
  })

  it('is ignored by a presentation in its own tab', async () => {
    await mount(createElement(PresentView, { title: 'page.html' }))
    const html = instrumentForPreview(PAGE, buildParseMap(PAGE, 3), inspectorSource)
    const win = await loadPreview(html)
    const before = host.innerHTML

    const key = press(win, FIND_KEY)
    expect(key.defaultPrevented).toBe(false)
    expect(finds()).toHaveLength(0)
    deliver(win, { type: 'gx:find', version: 3 })
    expect(document.querySelector('.find-panel')).toBeNull()
    expect(host.innerHTML).toBe(before)
  })
})

describe('the Find key pressed in the mirror of a page the AI is still writing', () => {
  const mirror = () => {
    const frame = host.querySelector<HTMLIFrameElement>('.draft-preview-frame')!
    return frame.contentWindow as Window & typeof globalThis
  }
  const frameWith = (draft: string, onDraftFindKey?: () => void) =>
    createElement(PreviewFrame, {
      url: null,
      nonce: 0,
      zoom: 100,
      onMessage: () => {},
      draft,
      onDraftFindKey,
    })

  it('reaches the app once per press, also after the draft grew or started over', async () => {
    const onFind = vi.fn()
    await mount(frameWith('<h1>One</h1>', onFind))
    expect(press(mirror(), FIND_KEY).defaultPrevented).toBe(true)
    expect(onFind).toHaveBeenCalledTimes(1)

    // appended to the open document
    await mount(frameWith('<h1>One</h1><p>Two</p>', onFind))
    press(mirror(), FIND_KEY)
    expect(onFind).toHaveBeenCalledTimes(2)

    // written from the start again
    await mount(frameWith('<h1>Other</h1>', onFind))
    expect(mirror().document.body.textContent).toBe('Other')
    press(mirror(), FIND_KEY)
    expect(onFind).toHaveBeenCalledTimes(3)
  })

  it('is the command key with F, and neither Shift nor Alt', async () => {
    const onFind = vi.fn()
    await mount(frameWith('<h1>One</h1>', onFind))
    for (const keys of [
      { key: 'f' },
      { key: 'f', metaKey: true },
      { key: 'f', ctrlKey: true, metaKey: true },
      { key: 'f', ctrlKey: true, shiftKey: true },
      { key: 'f', ctrlKey: true, altKey: true },
      { key: 'g', ctrlKey: true },
      { key: 'h', ctrlKey: true },
      { key: 's', ctrlKey: true },
    ])
      expect(press(mirror(), keys).defaultPrevented, JSON.stringify(keys)).toBe(false)
    expect(onFind).not.toHaveBeenCalled()
    expect(press(mirror(), { key: 'F', ctrlKey: true }).defaultPrevented).toBe(true)
    expect(onFind).toHaveBeenCalledTimes(1)
  })

  it('stays with the mirror where nobody asks for it', async () => {
    await mount(frameWith('<h1>One</h1>'))
    expect(press(mirror(), FIND_KEY).defaultPrevented).toBe(false)
  })
})

// a literal inside new URL() would be rewritten by Vite
const APP = '../src/renderer/App.tsx'

it('App.tsx sends both preview routes to the Find of its own key', async () => {
  // the mirror only shows during an AI run, so this half of the wiring is pinned by reading the source
  const app = await readFile(fileURLToPath(new URL(APP, import.meta.url)), 'utf8')
  expect(app).toContain('const findFromPreview = useCallback(() => openFindRef.current(false), [])')
  expect(app).toContain('openFindRef.current = openFind')
  expect(app).toContain('onDraftFindKey={findFromPreview}')
})
