// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from 'vitest'

import {
  isClearKeyUnderDialog,
  isHistoryKeyUnderDialog,
  isModalOpen,
  menuHistoryTarget,
  menuSelectAllTarget,
} from '../src/renderer/global-shortcuts'
import { installPictureTransfer } from '../src/renderer/picture-paste'

const DIALOG =
  '<div class="dialog-backdrop"><div role="dialog"><input /><button></button></div></div>'
const ENGINE_BOX = (state: string): string =>
  `<div class="univer-fixed univer-inset-0" data-state="${state}"></div>
   <div role="dialog" class="univer-max-w-lg"><button></button></div>`

const show = (html: string): void => {
  document.body.innerHTML = html
}
const focus = (selector: string): void => document.querySelector<HTMLElement>(selector)!.focus()

afterEach(() => show(''))

describe('isModalOpen', () => {
  it("knows the engine's boxes by their mask", () => {
    show(ENGINE_BOX('open'))
    expect(isModalOpen()).toBe(true)
    show(ENGINE_BOX('closed'))
    expect(isModalOpen()).toBe(false)
    // the engine's Find dialog, hidden under ours, has no mask
    show('<div role="dialog" class="univer-max-w-lg"></div>')
    expect(isModalOpen()).toBe(false)
  })
})

describe('Undo and Redo of the application menu', () => {
  it('act on the workbook only while no dialog is open', () => {
    expect(menuHistoryTarget()).toBe('workbook')
    for (const html of [DIALOG, ENGINE_BOX('open')]) {
      show(html)
      expect(menuHistoryTarget()).toBeNull()
      focus('button')
      expect(menuHistoryTarget()).toBeNull()
    }
  })

  it('stay with a text field, in a dialog or not', () => {
    show(DIALOG)
    focus('input')
    expect(menuHistoryTarget()).toBe('text')
    show('<textarea></textarea>')
    focus('textarea')
    expect(menuHistoryTarget()).toBe('text')
  })
})

describe('Select All of the application menu', () => {
  const GRID_INPUT =
    '<div id="univer-container"><div data-u-comp="editor" contenteditable="true" tabindex="0"></div></div>'

  it('selects cells from the grid, and the text of a cell being edited', () => {
    expect(menuSelectAllTarget(false)).toBe('grid')
    show(GRID_INPUT)
    focus('[data-u-comp="editor"]')
    expect(menuSelectAllTarget(false)).toBe('grid')
    expect(menuSelectAllTarget(true)).toBe('editor')
  })

  it('stays with a text field, in a dialog or not', () => {
    show(`${GRID_INPUT}${DIALOG}`)
    focus('input')
    expect(menuSelectAllTarget(false)).toBe('text')
    show(
      `${GRID_INPUT}<textarea></textarea><div class="composer" contenteditable="true" tabindex="0"></div>`,
    )
    focus('textarea')
    expect(menuSelectAllTarget(false)).toBe('text')
    focus('.composer')
    expect(menuSelectAllTarget(true)).toBe('text')
  })

  it('leaves the cells behind a dialog alone', () => {
    for (const html of [DIALOG, ENGINE_BOX('open')]) {
      show(`${GRID_INPUT}${html}`)
      focus('[data-u-comp="editor"]')
      expect(menuSelectAllTarget(false)).toBeNull()
      focus('button')
      expect(menuSelectAllTarget(false)).toBeNull()
    }
  })
})

describe('Undo and Redo keys', () => {
  const taken = (target: Element, init: KeyboardEventInit = {}): boolean => {
    let result = false
    const listen = (event: KeyboardEvent): void => {
      result = isHistoryKeyUnderDialog(event)
    }
    window.addEventListener('keydown', listen, { capture: true, once: true })
    target.dispatchEvent(
      new KeyboardEvent('keydown', { keyCode: 90, metaKey: true, bubbles: true, ...init }),
    )
    return result
  }

  it('are taken from the page behind a dialog, not from its text fields', () => {
    expect(taken(document.body)).toBe(false)
    show(DIALOG)
    expect(taken(document.body)).toBe(true)
    expect(taken(document.body, { shiftKey: true })).toBe(true)
    expect(taken(document.body, { keyCode: 89 })).toBe(true)
    expect(taken(document.querySelector('input')!)).toBe(false)
    expect(taken(document.body, { metaKey: false })).toBe(false)
    expect(taken(document.body, { keyCode: 87 })).toBe(false)
  })
})

describe('Backspace and Delete', () => {
  it('clear no cells after a press on the card of a floating window', () => {
    for (const name of ['function-args-dialog', 'spelling-dlg']) {
      show(`<div id="grid" tabindex="-1"></div><div class="${name}" role="dialog"></div>`)
      expect(isClearKeyUnderDialog(document.body)).toBe(true)
      expect(isClearKeyUnderDialog(document.querySelector('#grid'))).toBe(false)
    }
  })

  it('clear them with nothing open, and never behind a dialog', () => {
    show('<div id="grid"></div>')
    expect(isClearKeyUnderDialog(document.body)).toBe(false)
    show(`<div id="grid"></div>${DIALOG}`)
    expect(isClearKeyUnderDialog(document.querySelector('#grid'))).toBe(true)
  })
})

describe('a pasted picture', () => {
  it('stays out of the workbook while a dialog is open', () => {
    const insert = vi.fn()
    const remove = installPictureTransfer(document.createElement('div'), {
      isCellEditing: () => false,
      cellAtPoint: () => null,
      insert,
    })
    const file = new File(['x'], 'image.png', { type: 'image/png' })
    const paste = (target: Element = document.body): boolean => {
      const event = new Event('paste', { bubbles: true, cancelable: true })
      const clipboardData = {
        items: [{ kind: 'file', type: file.type, getAsFile: () => file }],
        getData: () => '',
      }
      target.dispatchEvent(Object.assign(event, { clipboardData }))
      return event.defaultPrevented
    }

    show(DIALOG)
    // taken all the same, or the engine would paste it
    expect(paste()).toBe(true)
    expect(paste(document.querySelector('input')!)).toBe(false)
    expect(insert).not.toHaveBeenCalled()
    show('')
    paste()
    expect(insert).toHaveBeenCalledOnce()
    remove()
  })
})
