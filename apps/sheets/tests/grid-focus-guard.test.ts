// @vitest-environment jsdom
import { DocSelectionRenderService } from '@univerjs/docs-ui'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'

import { installGridFocusGuard } from '../src/renderer/grid-focus-guard'

let dispose: () => void
const el = (selector: string): HTMLElement => document.querySelector<HTMLElement>(selector)!

/// What the mount of an opened workbook ends in.
function gridTakesFocus(): Element | null {
  const service = Object.create(DocSelectionRenderService.prototype) as DocSelectionRenderService
  Object.assign(service, { _input: el('#cell') })
  service.focus()
  return document.activeElement
}
const press = (selector: string): void => {
  el(selector).dispatchEvent(new Event('pointerdown', { bubbles: true }))
}

beforeEach(() => {
  document.body.innerHTML = `
    <button id="ribbon"></button>
    <textarea id="chat"></textarea>
    <div id="univer-container"><canvas></canvas><input id="popup"><div id="cell" tabindex="0"></div></div>
    <div class="modal-backdrop dialog-backdrop"><input id="left"><button id="ok"></button></div>`
  dispose = installGridFocusGuard()
})
afterEach(() => dispose())

describe('the grid focuses its cell editor', () => {
  it.each(['#left', '#ok', '#chat'])('but not while %s has the focus', (field) => {
    el(field).focus()
    expect(gridTakesFocus()).toBe(el(field))
  })

  it.each(['#ribbon', '#popup'])('from %s, which nobody types in outside the grid', (from) => {
    el(from).focus()
    expect(gridTakesFocus()).toBe(el('#cell'))
  })

  it('when nothing has the focus', () => {
    expect(gridTakesFocus()).toBe(el('#cell'))
  })

  it('when it is pressed, until a field is gone back to', () => {
    el('#chat').focus()
    press('canvas')
    expect(gridTakesFocus()).toBe(el('#cell'))
    el('#chat').focus()
    expect(gridTakesFocus()).toBe(el('#chat'))
    press('canvas')
    press('#chat')
    expect(gridTakesFocus()).toBe(el('#chat'))
  })

  it('as before once the guard is gone', () => {
    dispose()
    el('#left').focus()
    expect(gridTakesFocus()).toBe(el('#cell'))
  })
})
