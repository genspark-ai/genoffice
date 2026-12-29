import { readFile } from 'node:fs/promises'
import { fileURLToPath } from 'node:url'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { act, createElement, type ReactElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { Dropdown, CropDialog, CutoutDialog, FindPanel, type FindTarget } from '@genoffice/ui'
import { RedactDialog } from '../src/renderer/components/RedactDialog'
import { isModalOpen, keepInputInModal, modalHoldsShortcut } from '../src/renderer/modal-open'

const LABELS = {
  cancel: 'Cancel',
  apply: 'Apply',
  applying: '',
  loading: '',
  loadFailed: '',
  processFailed: '',
  cutoutTitle: 'Cutout',
  tolerance: '',
  cutoutHint: '',
  cutoutRemoved: () => '',
  cutoutAlmostAll: '',
  cropTitle: 'Crop',
  cropHint: '',
}

let root: Root
let host: HTMLElement

beforeEach(() => {
  vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true)
  host = document.body.appendChild(document.createElement('div'))
  root = createRoot(host)
})

afterEach(() => {
  act(() => root.unmount())
  host.remove()
  vi.unstubAllGlobals()
})

const show = (element: ReactElement | null) => act(() => root.render(element))
const nothing = () => {}

describe('isModalOpen', () => {
  it('sees the hide-from-AI dialog, and not once it is closed', () => {
    expect(isModalOpen()).toBe(false)
    show(
      createElement(RedactDialog, {
        selection: 'x',
        usedLabels: [],
        onSubmit: nothing,
        onCancel: nothing,
      }),
    )
    expect(isModalOpen()).toBe(true)
    show(null)
    expect(isModalOpen()).toBe(false)
  })

  it('sees the crop dialog, and not once it is closed', () => {
    expect(isModalOpen()).toBe(false)
    show(
      createElement(CropDialog, {
        labels: LABELS,
        image: 'data:,x',
        onApply: nothing,
        onCancel: nothing,
      }),
    )
    expect(isModalOpen()).toBe(true)
    show(null)
    expect(isModalOpen()).toBe(false)
  })

  it('sees the remove-background dialog, and not once it is closed', () => {
    expect(isModalOpen()).toBe(false)
    show(
      createElement(CutoutDialog, {
        labels: LABELS,
        image: 'data:,x',
        onApply: nothing,
        onCancel: nothing,
      }),
    )
    expect(isModalOpen()).toBe(true)
    show(null)
    expect(isModalOpen()).toBe(false)
  })

  it('leaves a popover alone', () => {
    show(
      createElement(Dropdown, {
        value: 'a',
        options: [{ value: 'a', label: 'A' }],
        onPick: nothing,
      }),
    )
    act(() => host.querySelector('button')!.click())
    expect(host.querySelector('[role="listbox"]')).not.toBeNull()
    expect(isModalOpen()).toBe(false)
  })

  it('leaves the find panel alone', () => {
    const strings = {
      findPlaceholder: 'Find',
      replacePlaceholder: 'Replace',
      matchCase: 'Case',
      wholeWord: 'Word',
      noResults: 'None',
      prevMatch: 'Previous',
      nextMatch: 'Next',
      closeEsc: 'Close',
      replace: 'Replace',
      replaceAll: 'All',
    }
    const target = {
      search: () => 0,
      clear: nothing,
      onDocChanged: () => nothing,
    } as unknown as FindTarget
    show(
      createElement(FindPanel, {
        target,
        strings,
        onClose: nothing,
        focusRequest: { field: 'find', nonce: 1 },
      }),
    )
    expect(host.querySelector('.find-panel')).not.toBeNull()
    expect(isModalOpen()).toBe(false)
  })
})

const OPEN = createElement(RedactDialog, {
  selection: 'x',
  usedLabels: [],
  onSubmit: nothing,
  onCancel: nothing,
})
const KEYS = ['\\', 'b', 'i', '=', '-', '0', 'z', 'y']

describe("shortcuts and the menu's Undo while a dialog is open", () => {
  const press = (target: EventTarget, key: string) => {
    let held = false
    const listen = (event: KeyboardEvent) => {
      held = modalHoldsShortcut(event)
    }
    window.addEventListener('keydown', listen, true)
    const event = new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true })
    target.dispatchEvent(event)
    window.removeEventListener('keydown', listen, true)
    return { held, prevented: event.defaultPrevented }
  }
  const undoFrom = (target: EventTarget) => {
    window.addEventListener('beforeinput', keepInputInModal, true)
    const event = new InputEvent('beforeinput', {
      inputType: 'historyUndo',
      bubbles: true,
      cancelable: true,
    })
    target.dispatchEvent(event)
    window.removeEventListener('beforeinput', keepInputInModal, true)
    return event.defaultPrevented
  }

  it('holds everything but Save and Find, wherever the focus is', () => {
    show(OPEN)
    const field = host.querySelector('input')!
    const button = host.querySelector('button')!
    for (const target of [field, button, document.body]) {
      for (const key of KEYS) expect(press(target, key).held, key).toBe(true)
      for (const key of ['s', 'S', 'f', 'h']) expect(press(target, key).held, key).toBe(false)
    }
    // Undo is the field's own in a field, and nobody's on a button
    expect(press(field, 'z').prevented).toBe(false)
    expect(press(button, 'z').prevented).toBe(true)
    show(null)
    for (const key of KEYS) expect(press(document.body, key).held, key).toBe(false)
  })

  it('keeps an undo from the menu inside the dialog', () => {
    const text = host.parentElement!.appendChild(document.createElement('div'))
    expect(undoFrom(text)).toBe(false)
    show(OPEN)
    expect(undoFrom(text)).toBe(true)
    expect(undoFrom(host.querySelector('button')!)).toBe(true)
    expect(undoFrom(host.querySelector('input')!)).toBe(false)
    text.remove()
  })
})

// a literal inside new URL() would be rewritten by Vite
const APP = '../src/renderer/App.tsx'

it('App.tsx asks before a shortcut, a menu command or an undo reaches the page', async () => {
  // App pulls in the whole editor, so its wiring is pinned by reading the source
  const app = await readFile(fileURLToPath(new URL(APP, import.meta.url)), 'utf8')
  expect(app).toContain('if (modalHoldsShortcut(event)) return')
  expect(app).toContain("addEventListener('beforeinput', keepInputInModal, true)")
  expect(app).toContain('if (!isModalOpen()) void runExport(format)')
  expect(app).toContain('if (!isModalOpen()) void runPrint()')
})
