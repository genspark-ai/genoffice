import { act, createElement, type ReactElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'

// drawing a slide needs a canvas
vi.mock('react-konva', () => ({}))
vi.mock('konva', () => ({ default: {} }))
vi.mock('../src/renderer/file-actions', () => ({ flushActiveEdit: vi.fn(async () => {}) }))

import type { ActionCtx } from '../src/renderer/action-context'
import { MENU_HANDLERS, type CommandHost } from '../src/renderer/commands/menu-commands'
import { FindReplaceDialog } from '../src/renderer/components/FindReplaceDialog'
import { KeepInkDialog } from '../src/renderer/components/KeepInkDialog'
import { RedactDialog } from '../src/renderer/components/RedactDialog'
import { flushActiveEdit } from '../src/renderer/file-actions'
import { handleGlobalKeydown } from '../src/renderer/keyboard-actions'
import { isModalOpen, openFindPanel } from '../src/renderer/modal-open'

// ⌘F is the Mac's chord
Object.defineProperty(navigator, 'platform', { value: 'MacIntel', configurable: true })
;(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true

let root: Root
let host: HTMLElement
beforeEach(() => {
  vi.clearAllMocks()
  host = document.body.appendChild(document.createElement('div'))
  root = createRoot(host)
})
afterEach(() => {
  act(() => root.unmount())
  host.remove()
})

const show = (element: ReactElement | null) => act(async () => root.render(element))
const nothing = () => {}
const keepInk = createElement(KeepInkDialog, { onKeep: nothing, onDiscard: nothing })
const find = createElement(FindReplaceDialog, {
  slides: [],
  onNavigate: nothing,
  onReplaced: nothing,
  onClose: nothing,
})

describe('isModalOpen', () => {
  it('sees a dialog of the editor and the shared one, and not once they are closed', async () => {
    const redact = createElement(RedactDialog, {
      selection: 'x',
      usedLabels: [],
      onSubmit: nothing,
      onCancel: nothing,
    })
    for (const dialog of [keepInk, redact]) {
      expect(isModalOpen()).toBe(false)
      await show(dialog)
      expect(isModalOpen()).toBe(true)
      await show(null)
    }
    expect(isModalOpen()).toBe(false)
  })

  it('leaves Find and Replace alone', async () => {
    await show(find)
    expect(host.querySelector('.find-panel')).not.toBeNull()
    expect(isModalOpen()).toBe(false)
  })
})

describe('Find under a modal dialog', () => {
  // the ribbon has the button where there is no menu bar
  it("the ribbon's button opens it, and not while one is open", async () => {
    const setFindOpen = vi.fn()
    openFindPanel(setFindOpen)
    expect(setFindOpen).toHaveBeenCalledWith(true)
    await show(keepInk)
    openFindPanel(setFindOpen)
    expect(setFindOpen).toHaveBeenCalledTimes(1)
  })

  const ctx = () =>
    ({
      setFindOpen: vi.fn(),
      slideShow: false,
      presenter: false,
      editing: null,
      masterItems: null,
      inkTool: 'select',
      brushMode: null,
      enteredGroupId: null,
      overlayOpen: false,
      current: 0,
      selectedSlides: [0],
      findNodeCtx: () => null,
      selectedIds: [],
      slides: [{}],
      slide: { nodes: [] },
      viewMode: 'normal',
    }) as unknown as ActionCtx & { setFindOpen: ReturnType<typeof vi.fn> }
  const commandF = () => new KeyboardEvent('keydown', { key: 'f', metaKey: true, cancelable: true })
  const pick = (id: 'find' | 'replace', c: ActionCtx) =>
    act(async () => void MENU_HANDLERS[id](c, {} as CommandHost, undefined, false))

  it('the shortcut and both menu entries open it, also beside itself', async () => {
    for (const under of [null, find]) {
      await show(under)
      const c = ctx()
      handleGlobalKeydown(c, commandF())
      expect(c.setFindOpen).toHaveBeenCalledTimes(1)
      await pick('find', c)
      await pick('replace', c)
      expect(c.setFindOpen).toHaveBeenCalledTimes(3)
    }
  })

  it('they do nothing while one is open, and the text being typed stays open', async () => {
    await show(keepInk)
    const c = ctx()
    const e = commandF()
    handleGlobalKeydown(c, e)
    expect(e.defaultPrevented).toBe(true)
    await pick('find', c)
    await pick('replace', c)
    expect(c.setFindOpen).not.toHaveBeenCalled()
    expect(flushActiveEdit).not.toHaveBeenCalled()
  })
})
