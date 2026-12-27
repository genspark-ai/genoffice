import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { onKeyDown, saveKeyOverrides, setKeyLayerRunner } from '../src/renderer/key-layer'
import { isModalOpen, menuCommandRunner } from '../src/renderer/modal-open'

const PAGE =
  '<div class="ProseMirror" contenteditable="true" tabindex="0"><p>x</p></div><button id="ribbon">x</button>'
const DIALOG = '<div class="modal-backdrop"><input id="field" /><button id="ok">OK</button></div>'
const by = (selector: string) => document.querySelector<HTMLElement>(selector)!

afterEach(() => {
  document.body.innerHTML = ''
})

describe('a modal dialog is open', () => {
  it('with a backdrop or aria-modal; not with Find or a task pane', () => {
    document.body.innerHTML =
      '<div class="find-panel" role="dialog"><input /></div><aside class="task-pane"></aside>'
    expect(isModalOpen()).toBe(false)
    document.body.innerHTML = DIALOG
    expect(isModalOpen()).toBe(true)
    document.body.innerHTML = '<div role="dialog" aria-modal="true"></div>'
    expect(isModalOpen()).toBe(true)
  })
})

describe('the menu bar under a dialog', () => {
  it('may save, and does nothing else until the dialog is closed', () => {
    const run = vi.fn()
    const refused = vi.fn()
    const send = menuCommandRunner(run, refused)
    document.body.innerHTML = DIALOG
    for (const command of ['bold', 'undo', 'find', 'replace', 'goto', 'toggle-ai'] as const)
      send(command as never)
    expect(run).not.toHaveBeenCalled()
    expect(refused).toHaveBeenCalledTimes(6)
    send('save')
    send('save-as')
    expect(run.mock.calls.map(([command]) => command)).toEqual(['save', 'save-as'])
    document.body.innerHTML = ''
    send('bold')
    send('table-insert' as never, '2x3')
    expect(run).toHaveBeenLastCalledWith('table-insert', '2x3')
    expect(refused).toHaveBeenCalledTimes(6)
  })
})

describe('the keys under a dialog', () => {
  const run = vi.fn()
  const editorKeys = vi.fn()
  beforeEach(() => {
    window.addEventListener('keydown', onKeyDown, true)
    saveKeyOverrides({ bold: ['Ctrl+Shift+Y'] })
    setKeyLayerRunner(run)
    document.body.innerHTML = PAGE + DIALOG
    by('.ProseMirror').addEventListener('keydown', editorKeys)
    run.mockClear()
    editorKeys.mockClear()
  })
  afterEach(() => {
    window.removeEventListener('keydown', onKeyDown, true)
    setKeyLayerRunner(null)
    saveKeyOverrides({})
  })
  const press = (target: Element, init: KeyboardEventInit) => {
    const event = new KeyboardEvent('keydown', { bubbles: true, cancelable: true, ...init })
    target.dispatchEvent(event)
    return event
  }
  const CUSTOM = { key: 'Y', code: 'KeyY', ctrlKey: true, shiftKey: true }

  it('run no command, wherever the focus is', () => {
    for (const at of ['#ok', '#field', '#ribbon', '.ProseMirror', 'body']) press(by(at), CUSTOM)
    expect(run).not.toHaveBeenCalled()
    by('.modal-backdrop').remove()
    press(by('#ribbon'), CUSTOM)
    expect(run).toHaveBeenCalledWith('bold', undefined)
  })

  it('leave a text field of the dialog its own', () => {
    by('#field').focus()
    for (const key of ['z', 'c', 'v', 'a'])
      expect(press(by('#field'), { key, metaKey: true }).defaultPrevented).toBe(false)
    expect(document.activeElement).toBe(by('#field'))
  })

  it('do not reach an editor that took the focus back; saving, Escape and Tab go on', () => {
    by('.ProseMirror').focus()
    press(by('.ProseMirror'), { key: 'a', code: 'KeyA' })
    expect(editorKeys).not.toHaveBeenCalled()
    expect(document.activeElement).toBe(document.body)
    press(by('.ProseMirror'), { key: 's', code: 'KeyS', ctrlKey: true })
    press(by('.ProseMirror'), { key: 'Escape' })
    press(by('.ProseMirror'), { key: 'Tab' })
    expect(editorKeys).toHaveBeenCalledTimes(3)
  })
})
