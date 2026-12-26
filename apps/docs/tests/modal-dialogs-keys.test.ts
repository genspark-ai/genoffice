import { Editor } from '@tiptap/core'
import { act, createElement, useState, type ReactElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { EquationModal } from '../src/renderer/components/EquationModal'
import { LinkInsertModal } from '../src/renderer/components/LinkDialog'
import { ModalBackdrop } from '../src/renderer/components/ModalBackdrop'
import { PasswordDialog } from '../src/renderer/components/PasswordDialog'
import { CropDialog, CutoutDialog } from '../src/renderer/components/PictureDialogs'
import { PrintDialog } from '../src/renderer/components/PrintDialog'
import { PromptModal } from '../src/renderer/components/PromptModal'
import { ProtectDialog } from '../src/renderer/components/ProtectDialog'
import { BookmarkModal } from '../src/renderer/components/ReferenceDialogs'
import { SourceModal } from '../src/renderer/components/ribbon-references-tab'
import { collectBookmarks } from '../src/renderer/editor/cross-reference'
import { editorExtensions } from '../src/renderer/editor/extensions'

let root: Root
let host: HTMLElement
beforeEach(() => {
  vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true)
  host = document.createElement('div')
  document.body.append(host)
  root = createRoot(host)
})
afterEach(() => {
  act(() => root.unmount())
  host.remove()
  vi.unstubAllGlobals()
})

const show = (dialog: ReactElement) => act(async () => root.render(dialog))
const press = (key: string, init: KeyboardEventInit = {}) => {
  const event = new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true, ...init })
  act(() => void (document.activeElement ?? document.body).dispatchEvent(event))
  return event
}
const blur = () => act(() => (document.activeElement as HTMLElement).blur())
const button = (text: string) =>
  [...host.querySelectorAll('button')].find((b) => b.textContent === text)!
const write = (input: HTMLInputElement, value: string) =>
  act(() => {
    Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!.call(input, value)
    input.dispatchEvent(new Event('input', { bubbles: true }))
  })

const passwordDialog = (onCancel: () => void, onSubmit = () => {}, busy = false) =>
  createElement(PasswordDialog, {
    title: 'Password',
    body: '',
    label: 'Password',
    value: 'x',
    error: '',
    busy,
    submitLabel: 'OK',
    cancelLabel: 'Cancel',
    onChange: () => {},
    onSubmit,
    onCancel,
  })

/** a picture that loads when `loaded` is called */
function stubPicture(): { loaded: () => Promise<void> } {
  let onload: (() => void) | null = null
  vi.stubGlobal(
    'Image',
    class {
      naturalWidth = 40
      naturalHeight = 20
      set onload(run: () => void) {
        onload = run
      }
      set src(_: string) {}
    },
  )
  const pixels = { data: new Uint8ClampedArray(40 * 20 * 4), width: 40, height: 20 }
  vi.stubGlobal('ImageData', class {})
  vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue({
    drawImage() {},
    getImageData: () => pixels,
    putImageData() {},
  } as never)
  vi.spyOn(HTMLCanvasElement.prototype, 'toDataURL').mockReturnValue('data:,cropped')
  return { loaded: () => act(async () => onload!()) }
}

describe('dialogs that hold the keyboard', () => {
  const dialogs: Array<[string, (onClose: () => void) => ReactElement]> = [
    [
      'Page Number Format',
      (onClose) =>
        createElement(ModalBackdrop, {
          onClose,
          children: [
            createElement('select', { key: 1, disabled: true }),
            createElement('input', { key: 2 }),
            createElement('button', { key: 3 }, 'OK'),
          ],
        }),
    ],
    [
      'Create Source',
      (onClose) => createElement(SourceModal, { sources: [], onAdd: () => {}, onClose }),
    ],
    ['a password prompt', (onClose) => passwordDialog(onClose)],
    ['a password prompt at work', (onClose) => passwordDialog(onClose, undefined, true)],
    [
      'Protect Document',
      (onClose) =>
        createElement(ProtectDialog, {
          encrypted: false,
          writeProtection: null,
          protection: null,
          removePersonalInfo: false,
          onApply: () => {},
          onCancel: onClose,
        }),
    ],
    [
      'Print',
      (onClose) => {
        vi.stubGlobal('desktop', { listPrinters: async () => [] })
        return createElement(PrintDialog, { onClose, setStatus: () => {}, editor: null })
      },
    ],
    [
      'Remove Background, its picture not loaded',
      (onClose) => {
        stubPicture()
        return createElement(CutoutDialog, {
          dataUrl: 'data:,',
          onApply: () => {},
          onCancel: onClose,
        })
      },
    ],
  ]

  it.each(dialogs)('%s: first focus, Tab both ways, Escape', async (_name, dialog) => {
    const onClose = vi.fn()
    await show(dialog(onClose))
    const backdrop = host.querySelector('.modal-backdrop')!
    expect(backdrop.contains(document.activeElement)).toBe(true)
    // the focus lost to the page: Tab finds the way back
    for (const shiftKey of [false, true]) {
      blur()
      expect(press('Tab', { shiftKey }).defaultPrevented).toBe(true)
      expect(backdrop.contains(document.activeElement)).toBe(true)
    }
    press('Tab')
    expect(backdrop.contains(document.activeElement)).toBe(true)
    press('Escape')
    expect(onClose).toHaveBeenCalledTimes(1)
    blur()
    press('Escape')
    expect(onClose).toHaveBeenCalledTimes(2)
  })

  it('Escape with the focus lost closes the dialog on top only', async () => {
    const outer = vi.fn()
    function Two() {
      const [open, setOpen] = useState(true)
      return createElement(ModalBackdrop, {
        onClose: outer,
        children: [
          createElement('button', { key: 1, onClick: () => setOpen(true) }, 'under'),
          open && createElement(Sheet, { key: 2, onClose: () => setOpen(false) }),
        ],
      })
    }
    function Sheet({ onClose }: { onClose: () => void }) {
      return createElement(ModalBackdrop, { onClose, children: createElement('input') })
    }
    await show(createElement(Two))
    press('Escape')
    act(() => button('under').click())
    expect(host.querySelector('input')).not.toBeNull()
    blur()
    press('Escape')
    expect(host.querySelector('input')).toBeNull()
    expect(outer).not.toHaveBeenCalled()
    press('Escape')
    expect(outer).toHaveBeenCalledTimes(1)
  })
})

describe('the picture dialogs', () => {
  it('Remove Background starts on its slider once the picture is there', async () => {
    const { loaded } = stubPicture()
    await show(
      createElement(CutoutDialog, { dataUrl: 'data:,', onApply: () => {}, onCancel: () => {} }),
    )
    expect(document.activeElement).toBe(host.querySelector('[role="dialog"]'))
    await loaded()
    expect(document.activeElement).toBe(host.querySelector('input[type="range"]'))
  })

  it('Crop starts on Apply; Enter applies there, and presses Cancel on Cancel', async () => {
    const { loaded } = stubPicture()
    const onApply = vi.fn()
    await show(createElement(CropDialog, { dataUrl: 'data:,', onApply, onCancel: () => {} }))
    await loaded()
    const apply = host.querySelector<HTMLButtonElement>('button.primary')!
    expect(document.activeElement).toBe(apply)
    // the browser turns an Enter nobody took into a press of the button
    expect(press('Enter').defaultPrevented).toBe(false)
    host.querySelector<HTMLButtonElement>('.modal-actions button:not(.primary)')!.focus()
    expect(press('Enter').defaultPrevented).toBe(false)
    expect(onApply).not.toHaveBeenCalled()
    blur()
    press('Enter')
    expect(onApply).toHaveBeenCalledWith('data:,cropped')
  })
})

describe('Enter that confirms a word of an input method', () => {
  const editor = () =>
    new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: '<p>Some text</p>',
    })
  /** answers nothing while composing, by either sign of it; the next Enter does */
  const expectGuarded = (answered: () => boolean) => {
    press('Enter', { isComposing: true })
    press('Enter', { keyCode: 229 })
    expect(answered()).toBe(false)
    press('Enter')
    expect(answered()).toBe(true)
  }

  it('does not submit a prompt or a password', async () => {
    const onSubmit = vi.fn()
    await show(
      createElement(PromptModal, { title: 'Name', initial: 'a', onSubmit, onClose: () => {} }),
    )
    expectGuarded(() => onSubmit.mock.calls.length > 0)
    onSubmit.mockClear()
    await show(passwordDialog(() => {}, onSubmit))
    expectGuarded(() => onSubmit.mock.calls.length > 0)
  })

  it('does not add a bookmark, insert an equation or a link', async () => {
    const e = editor()
    await show(createElement(BookmarkModal, { editor: e, onClose: () => {} }))
    const name = host.querySelector<HTMLInputElement>('input[name="bookmark-name"]')!
    write(name, 'Zeta')
    act(() => name.focus())
    expectGuarded(() => collectBookmarks(e.state.doc).length > 0)

    const onClose = vi.fn()
    await show(createElement(EquationModal, { editor: e, onClose }))
    write(host.querySelector('input')!, 'x^2')
    act(() => host.querySelector('input')!.focus())
    expectGuarded(() => onClose.mock.calls.length > 0)
    onClose.mockClear()

    await show(createElement(LinkInsertModal, { editor: e, onClose } as never))
    const address = host.querySelector<HTMLInputElement>('input[name="linkAddress"]')!
    write(address, 'https://example.com')
    act(() => address.focus())
    expectGuarded(() => onClose.mock.calls.length > 0)
    e.destroy()
  })

  it('leaves the dialog open when Escape only drops the candidate', async () => {
    const onClose = vi.fn()
    await show(createElement(PromptModal, { title: 'Name', onSubmit: () => {}, onClose }))
    press('Escape', { isComposing: true })
    expect(onClose).not.toHaveBeenCalled()
    press('Escape')
    expect(onClose).toHaveBeenCalledTimes(1)
  })
})
