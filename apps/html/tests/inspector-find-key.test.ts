/** The Find key inside the preview frame: what the injected inspector tells the app, and when. */
import { afterEach, describe, expect, it, vi } from 'vitest'
import { isCommandKey } from '@genoffice/ui/command-key'
import inspectorSource from '../src/renderer/preview/inspector.js?raw'
import { isFromInspector } from '../src/renderer/preview/inspector-protocol'

const VERSION = 7
const FIND = { type: 'gx:find', version: VERSION }
const PLATFORMS = [
  { name: 'macOS', platform: 'MacIntel', mac: true, command: { metaKey: true } },
  { name: 'Windows', platform: 'Win32', mac: false, command: { ctrlKey: true } },
  { name: 'Linux', platform: 'Linux x86_64', mac: false, command: { ctrlKey: true } },
]
const HELD = [false, true]

const frames: HTMLIFrameElement[] = []

afterEach(() => {
  for (const frame of frames.splice(0)) frame.remove()
  vi.restoreAllMocks()
})

/** A frame running the inspector the way the preview does, on the given platform. */
function inspect(platform: string) {
  const frame = document.body.appendChild(document.createElement('iframe'))
  frames.push(frame)
  const win = frame.contentWindow as Window & typeof globalThis
  Object.defineProperty(win.navigator, 'platform', { value: platform, configurable: true })
  win.document.body.innerHTML = '<p data-gx-sid="1">Some text</p><input id="field">'
  const posted = vi.spyOn(win.parent, 'postMessage').mockImplementation(() => {})
  win.eval(inspectorSource.replace('__GX_VERSION__', String(VERSION)))
  const text = win.document.querySelector('p')!
  const field = win.document.querySelector('input')!
  return {
    text,
    field,
    /** a message from the app */
    tell(data: unknown) {
      win.dispatchEvent(new win.MessageEvent('message', { data }))
    },
    /** what the frame posted to the app for one key, and whether the page lost the key's default */
    press(init: KeyboardEventInit, target: EventTarget = win.document.body) {
      posted.mockClear()
      const event = new win.KeyboardEvent('keydown', { bubbles: true, cancelable: true, ...init })
      target.dispatchEvent(event)
      return { posted: posted.mock.calls.map(([data]) => data), prevented: event.defaultPrevented }
    },
  }
}

describe.each(PLATFORMS)(
  'the Find key inside the preview on $name',
  ({ platform, mac, command }) => {
    it('is reported to the app, with nothing but its tag and the frame version', () => {
      const { press } = inspect(platform)
      for (const key of ['f', 'F']) {
        const { posted, prevented } = press({ key, ...command })
        expect(posted, key).toEqual([FIND])
        expect(isFromInspector(posted[0]), key).toBe(true)
        expect(prevented, key).toBe(true)
      }
    })

    it("is the app's own: its command key with F, and neither Shift nor Alt", () => {
      const { press } = inspect(platform)
      for (const metaKey of HELD)
        for (const ctrlKey of HELD)
          for (const shiftKey of HELD)
            for (const altKey of HELD) {
              const keys = { metaKey, ctrlKey, shiftKey, altKey }
              const find = isCommandKey(keys, mac) && !shiftKey && !altKey
              expect(press({ key: 'f', ...keys }), JSON.stringify(keys)).toEqual({
                posted: find ? [FIND] : [],
                prevented: find,
              })
            }
      // Control is the Mac's cursor key, the Windows key is nobody's
      const other = mac ? { ctrlKey: true } : { metaKey: true }
      expect(press({ key: 'f', ...other })).toEqual({ posted: [], prevented: false })
    })

    it('is no other key: the neighbours of F, Replace and Save stay where they were', () => {
      const { press } = inspect(platform)
      for (const key of ['g', 'd', 'h', 's', 'Enter', 'F3'])
        expect(press({ key, ...command }), key).toEqual({ posted: [], prevented: false })
    })

    it('is reported from a field of the page, which keeps its own Undo', () => {
      const { press, field } = inspect(platform)
      expect(press({ key: 'f', ...command }, field)).toEqual({ posted: [FIND], prevented: true })
      expect(press({ key: 'z', ...command }, field)).toEqual({ posted: [], prevented: false })
    })

    it('is reported while a text of the page is being edited, and leaves the edit open', () => {
      const { press, tell, text } = inspect(platform)
      tell({ type: 'gx:beginTextEdit', sid: 1 })
      expect(text.getAttribute('contenteditable')).toBe('true')
      expect(press({ key: 'f', ...command }, text)).toEqual({ posted: [FIND], prevented: true })
      expect(text.getAttribute('contenteditable')).toBe('true')
    })

    it('stays with the page in a presentation, where there is no Find', () => {
      const { press, tell } = inspect(platform)
      tell({ type: 'gx:setMode', mode: 'browse' })
      expect(press({ key: 'f', ...command })).toEqual({ posted: [], prevented: false })
      tell({ type: 'gx:setMode', mode: 'inspect' })
      expect(press({ key: 'f', ...command })).toEqual({ posted: [FIND], prevented: true })
    })
  },
)
