import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { SmartArtInlineEdit } from '../src/renderer/components/SmartArtInlineEdit'

describe('a SmartArt item edited where it stands', () => {
  let host: HTMLDivElement
  let root: Root
  beforeEach(() => {
    ;(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true
    host = document.createElement('div')
    document.body.append(host)
    root = createRoot(host)
  })
  afterEach(() => {
    act(() => root.unmount())
    host.remove()
  })

  const show = (text: string) => {
    const onCommit = vi.fn()
    const onCancel = vi.fn()
    act(() =>
      root.render(
        createElement(SmartArtInlineEdit, {
          target: {
            sourceId: 'd',
            path: [2],
            text,
            box: { x: 0, y: 0, w: 200, h: 100 },
            fontSize: 20,
          },
          onCommit,
          onCancel,
        }),
      ),
    )
    return { editor: host.querySelector('textarea')!, onCommit, onCancel }
  }
  const press = (el: HTMLElement, key: string, over: KeyboardEventInit = {}): boolean =>
    el.dispatchEvent(
      new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true, ...over }),
    )

  it('Enter is left to the editor, which breaks the line; the edit goes on', () => {
    const { editor, onCommit, onCancel } = show('Two')
    let passed = false
    act(() => {
      passed = press(editor, 'Enter')
    })
    expect(passed).toBe(true)
    expect(onCommit).not.toHaveBeenCalled()
    expect(onCancel).not.toHaveBeenCalled()
    expect(host.querySelector('textarea')).toBe(editor)
  })

  it('Tab puts a tab where the caret is and keeps the focus', () => {
    const { editor, onCommit } = show('Two')
    editor.setSelectionRange(2, 2)
    let passed = true
    act(() => {
      passed = press(editor, 'Tab')
    })
    expect(passed).toBe(false)
    expect(editor.value).toBe('Tw\to')
    expect(onCommit).not.toHaveBeenCalled()
    // Shift+Tab is the browser's
    act(() => {
      passed = press(editor, 'Tab', { shiftKey: true })
    })
    expect(passed).toBe(true)
    expect(editor.value).toBe('Tw\to')
  })

  it('leaving keeps both paragraphs', () => {
    const { editor, onCommit } = show('Two\nmore')
    act(() => {
      editor.dispatchEvent(new FocusEvent('focusout', { bubbles: true }))
    })
    expect(onCommit).toHaveBeenCalledWith('Two\nmore')
  })

  it('an item left with nothing but line breaks is kept empty', () => {
    const { editor, onCommit } = show('')
    act(() => {
      editor.value = '\n\n'
      editor.dispatchEvent(new FocusEvent('focusout', { bubbles: true }))
    })
    expect(onCommit).toHaveBeenCalledWith('')
  })

  it('Esc gives the text up', () => {
    const { editor, onCommit, onCancel } = show('Two')
    act(() => {
      press(editor, 'Escape')
    })
    expect(onCancel).toHaveBeenCalledTimes(1)
    expect(onCommit).not.toHaveBeenCalled()
  })
})
