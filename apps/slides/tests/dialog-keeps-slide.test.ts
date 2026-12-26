import { act, createElement, useState, type ReactElement } from 'react'
import { flushSync } from 'react-dom'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'

// drawing a slide needs a canvas
vi.mock('react-konva', () => ({}))
vi.mock('konva', () => ({ default: {} }))
vi.mock('../src/renderer/SlideThumb', () => ({ SlideThumb: () => null }))
vi.mock('../src/renderer/clipboard-actions', () => ({
  deleteSelected: vi.fn(),
  duplicateSelected: vi.fn(),
  pasteClipboard: vi.fn(),
}))
vi.mock('../src/renderer/slide-actions', () => ({ addSlide: vi.fn(), duplicateSlides: vi.fn() }))
vi.mock('../src/renderer/show-actions', () => ({ startSlideShow: vi.fn() }))

import type { ActionCtx } from '../src/renderer/action-context'
import * as clipboardActions from '../src/renderer/clipboard-actions'
import { runMenuCommand, type CommandHost } from '../src/renderer/commands/menu-commands'
import { FindReplaceDialog } from '../src/renderer/components/FindReplaceDialog'
import { LanguageDialog } from '../src/renderer/components/FileToolsDialogs'
import { LinkDialog } from '../src/renderer/components/InsertDialogs'
import { PasteSpecialDialog } from '../src/renderer/components/PasteSpecialDialog'
import { RedactDialog } from '../src/renderer/components/RedactDialog'
import { SplitCellsDialog } from '../src/renderer/components/TextDialogs'
import { handleGlobalKeydown } from '../src/renderer/keyboard-actions'
import * as showActions from '../src/renderer/show-actions'
import * as slideActions from '../src/renderer/slide-actions'
import type { CommandId } from '../src/shared/commands'

;(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true

const box = { x: 100, y: 100, w: 50, h: 50, rotationDeg: 0 }
const shape = { type: 'shape', sourceId: 's1', box, text: { lines: [] } }
const cell = { row: 0, col: 0, rowSpan: 1, colSpan: 1 }
const table = { type: 'table', sourceId: 't1', box, cells: [cell] }

const makeCtx = (over: Record<string, unknown> = {}) =>
  ({
    selectedIds: ['s1'],
    slide: { nodes: [shape] },
    slides: [{}, {}, {}],
    current: 0,
    selectedSlides: [0],
    inkTool: 'select',
    viewMode: 'normal',
    zoom: 1,
    overlayOpen: true,
    findNodeCtx: () => ({ node: shape }),
    setEditing: vi.fn(),
    setEditingCell: vi.fn(),
    setSelectedIds: vi.fn(),
    setZoom: vi.fn(),
    onTransform: vi.fn(async () => {}),
    undo: vi.fn(async () => {}),
    redo: vi.fn(async () => {}),
    ...over,
  }) as unknown as ActionCtx

let root: Root
let host: HTMLElement
let ctx: ActionCtx
const onKey = (e: KeyboardEvent) => {
  // the browser redraws between two listeners: a dialog the key confirmed is gone by now
  flushSync(() => {})
  handleGlobalKeydown(ctx, e, 'MacIntel')
}
beforeEach(() => {
  vi.clearAllMocks()
  ctx = makeCtx()
  host = document.body.appendChild(document.createElement('div'))
  root = createRoot(host)
  window.addEventListener('keydown', onKey)
})
afterEach(() => {
  window.removeEventListener('keydown', onKey)
  act(() => root.unmount())
  host.remove()
})

/** the dialog `make` builds, open until it closes itself */
function Shown({ make }: { make: (close: () => void) => ReactElement }) {
  const [open, setOpen] = useState(true)
  return open ? make(() => setOpen(false)) : null
}
const show = (make: (close: () => void) => ReactElement) =>
  act(async () => root.render(createElement(Shown, { make })))
const press = async (key: string, init: KeyboardEventInit = {}) => {
  const e = new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true, ...init })
  await act(async () => void document.activeElement!.dispatchEvent(e))
  return e
}
const link = (close: () => void) =>
  createElement(LinkDialog, {
    initial: { kind: 'slide', slideIndex: 1 },
    slideCount: 3,
    currentSlide: 0,
    onApply: close,
    onClose: close,
  })
const expectDeckAlone = () => {
  expect(clipboardActions.deleteSelected).not.toHaveBeenCalled()
  expect(clipboardActions.duplicateSelected).not.toHaveBeenCalled()
  expect(clipboardActions.pasteClipboard).not.toHaveBeenCalled()
  expect(slideActions.addSlide).not.toHaveBeenCalled()
  expect(showActions.startSlideShow).not.toHaveBeenCalled()
  for (const fn of [ctx.onTransform, ctx.setEditing, ctx.setSelectedIds, ctx.undo])
    expect(fn).not.toHaveBeenCalled()
}

describe('keys under a modal dialog', () => {
  it.each(['Cancel', 'a blank spot'])('with the focus on %s leave the shape alone', async (at) => {
    await show(link)
    const cancel = host.querySelector<HTMLElement>('.modal-actions button:not(.primary)')!
    cancel.focus()
    if (at !== 'Cancel') cancel.blur()
    for (const key of ['Delete', 'Backspace', 'ArrowDown', 'x', 'F2', 'F5']) await press(key)
    for (const key of ['d', 'v', 'z', 'Enter']) await press(key, { metaKey: true })
    await press('N', { metaKey: true, shiftKey: true })
    expectDeckAlone()
    // not every text of the page either
    expect((await press('a', { metaKey: true })).defaultPrevented).toBe(true)
  })

  it('the arrows of a list move its choice only', async () => {
    await show(link)
    const picked = () => host.querySelector('[role="option"][aria-selected="true"]')!.textContent
    const before = picked()
    await press('ArrowDown')
    expect(picked()).not.toBe(before)
    expectDeckAlone()
  })

  it("the Language list keeps the browser's own arrows", async () => {
    const now = { lang: 'en-US', noProof: false }
    await show((close) =>
      createElement(LanguageDialog, {
        initial: { selected: now, slide: now, document: now },
        onApply: close,
        onClose: close,
      }),
    )
    expect(document.activeElement!.tagName).toBe('SELECT')
    expect((await press('ArrowDown')).defaultPrevented).toBe(false)
    expectDeckAlone()
  })

  it('Escape closes the dialog and keeps the selection', async () => {
    await show(link)
    await press('Escape')
    expect(host.querySelector('.modal')).toBeNull()
    expectDeckAlone()
  })

  it('a field keeps its own keys', async () => {
    await show((close) =>
      createElement(LinkDialog, {
        initial: null,
        slideCount: 3,
        currentSlide: 0,
        onApply: close,
        onClose: close,
      }),
    )
    expect(document.activeElement!.tagName).toBe('INPUT')
    for (const key of ['z', 'c', 'v', 'a'])
      expect((await press(key, { metaKey: true })).defaultPrevented, key).toBe(false)
    expect((await press('ArrowLeft')).defaultPrevented).toBe(false)
    expectDeckAlone()
  })

  it('Find and Replace is not modal: the shape still takes the keys', async () => {
    await show((close) =>
      createElement(FindReplaceDialog, {
        slides: [],
        onNavigate: () => {},
        onReplaced: () => {},
        onClose: close,
      }),
    )
    ;(document.activeElement as HTMLElement).blur()
    await press('Delete')
    expect(clipboardActions.deleteSelected).toHaveBeenCalledTimes(1)
  })
})

describe('Enter that confirms a dialog', () => {
  it('Paste Special: does not open the selected shape', async () => {
    const onPaste = vi.fn()
    await show((close) =>
      createElement(PasteSpecialDialog, {
        formats: ['html', 'text'],
        onPaste: (format) => {
          onPaste(format)
          close()
        },
        onClose: close,
      }),
    )
    expect((await press('Enter')).defaultPrevented).toBe(true)
    expect(onPaste).toHaveBeenCalledWith('html')
    expect(host.querySelector('.modal')).toBeNull()
    expect(ctx.setEditing).not.toHaveBeenCalled()
  })

  it('Split Cells: does not open the picked cell, the next Enter does', async () => {
    const at = { row: 0, col: 0 }
    ctx = makeCtx({
      selectedIds: ['t1'],
      slide: { nodes: [table] },
      tableRange: { sourceId: 't1', anchor: at, focus: at },
    })
    await show((close) => createElement(SplitCellsDialog, { onApply: close, onClose: close }))
    await press('Enter')
    expect(host.querySelector('.modal')).toBeNull()
    expect(ctx.setEditingCell).not.toHaveBeenCalled()
    await press('Enter')
    expect(ctx.setEditingCell).toHaveBeenCalledWith({ sourceId: 't1', ...at })
  })
})

describe('menu commands under a modal dialog', () => {
  const commandHost = {
    save: vi.fn(),
    zoomIn: vi.fn(),
    cut: vi.fn(),
    copy: vi.fn(),
    paste: vi.fn(),
    open: vi.fn(),
    openPath: vi.fn(),
  }
  const run = (...ids: CommandId[]) =>
    ids.forEach((id) => runMenuCommand(id, ctx, commandHost as unknown as CommandHost))

  it('do not change the deck; saving and zooming still work', async () => {
    await show(link)
    run(
      'duplicate',
      'clear',
      'new-slide',
      'duplicate-slide',
      'undo',
      'redo',
      'cut',
      'copy',
      'paste',
    )
    run('play-from-start', 'font-dialog', 'open')
    runMenuCommand('open-recent', ctx, commandHost as unknown as CommandHost, '/deck.pptx')
    expectDeckAlone()
    expect(slideActions.duplicateSlides).not.toHaveBeenCalled()
    const { cut, copy, paste, open, openPath } = commandHost
    for (const fn of [cut, copy, paste, open, openPath]) expect(fn).not.toHaveBeenCalled()
    run('save', 'zoom-in')
    expect(commandHost.save).toHaveBeenCalledTimes(1)
    expect(commandHost.zoomIn).toHaveBeenCalledTimes(1)
  })

  it('undo and the clipboard act on the field with the focus, not on a check box', async () => {
    await show((close) => createElement(SplitCellsDialog, { onApply: close, onClose: close }))
    const input = document.activeElement as HTMLInputElement
    expect(input.tagName).toBe('INPUT')
    run('undo', 'cut', 'copy', 'paste')
    for (const fn of [ctx.undo, commandHost.cut, commandHost.copy, commandHost.paste])
      expect(fn).toHaveBeenCalledTimes(1)
    const check = host.querySelector('.modal')!.appendChild(document.createElement('input'))
    check.type = 'checkbox'
    check.focus()
    run('undo')
    expect(ctx.undo).toHaveBeenCalledTimes(1)
  })
})

it('Hide from AI: Escape while composing leaves the dialog open, the next one closes it', async () => {
  const onCancel = vi.fn()
  await show(() =>
    createElement(RedactDialog, { selection: 'x', usedLabels: [], onSubmit: () => {}, onCancel }),
  )
  await press('Escape', { isComposing: true })
  expect(onCancel).not.toHaveBeenCalled()
  await press('Escape')
  expect(onCancel).toHaveBeenCalledTimes(1)
  expect(ctx.setSelectedIds).not.toHaveBeenCalled()
})
