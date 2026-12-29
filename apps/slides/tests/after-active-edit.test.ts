import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import {
  afterActiveEdit,
  afterComposition,
  editCommitted,
  caretAfterStep,
  historyInEdit,
  holdHistoryStep,
  isTypingHeld,
} from '../src/renderer/active-edit'
import type { ActionCtx, EditSelection } from '../src/renderer/action-context'

const platform = vi.hoisted(() => ({ isMac: false }))
vi.mock('../src/renderer/platform-modifiers', () => platform)

/** a focused text editor whose blur commits a tick later, as the overlay's does */
function openEditor(ctx: ActionCtx, log: string[]): HTMLElement {
  const editor = document.createElement('div')
  editor.tabIndex = 0
  // jsdom does not implement isContentEditable
  Object.defineProperty(editor, 'isContentEditable', { value: true })
  editor.addEventListener('blur', () => {
    setTimeout(() => {
      log.push('commit')
      ctx.editingActiveRef.current = false
    }, 10)
  })
  document.body.append(editor)
  editor.focus()
  return editor
}

/** the text edit opened again, as the overlay draws it: until it is there the change
 *  waits for it, past the end of a test that never opens one */
function openAgain(): HTMLElement {
  const editor = document.createElement('div')
  editor.className = 'slide-text-editor'
  editor.tabIndex = 0
  editor.append(document.createElement('div'))
  document.body.append(editor)
  afterComposition(() => editor.focus())
  return editor
}

describe('a shape-level pick from the ribbon', () => {
  afterEach(() => {
    document.body.innerHTML = ''
  })

  it('lands after the open text edit is committed, though the pick never took focus', async () => {
    const log: string[] = []
    const ctx = { editingActiveRef: { current: true } } as unknown as ActionCtx
    const editor = openEditor(ctx, log)
    const pick = afterActiveEdit(
      () => ctx,
      (fill: string) => log.push(`fill ${fill}`),
    )

    pick('#ff0000')
    expect(document.activeElement).not.toBe(editor)
    expect(log).toEqual([])
    await new Promise((resolve) => setTimeout(resolve, 120))
    expect(log).toEqual(['commit', 'fill #ff0000'])
  })

  it('waits for a commit already in flight when the pick itself took focus', async () => {
    const log: string[] = []
    const ctx = { editingActiveRef: { current: true } } as unknown as ActionCtx
    openEditor(ctx, log).blur()
    afterActiveEdit(
      () => ctx,
      () => log.push('outline'),
    )()
    await new Promise((resolve) => setTimeout(resolve, 120))
    expect(log).toEqual(['commit', 'outline'])
  })

  it('goes back into the same text edit once the change has landed', async () => {
    const log: string[] = []
    const ctx = {
      editingActiveRef: { current: true },
      editing: { sourceId: 's1' },
      findNodeCtx: (id: string) => (id === 's1' ? { node: {} } : undefined),
      startEdit: (id: string) => {
        log.push(`edit ${id}`)
        openAgain()
      },
    } as unknown as ActionCtx
    openEditor(ctx, log)
    afterActiveEdit(
      () => ctx,
      async () => {
        await new Promise((resolve) => setTimeout(resolve, 5))
        log.push('fill')
      },
    )()
    await new Promise((resolve) => setTimeout(resolve, 150))
    expect(log).toEqual(['commit', 'fill', 'edit s1'])
  })

  it('does not go back into a text box the commit discarded', async () => {
    const log: string[] = []
    const ctx = {
      editingActiveRef: { current: true },
      editing: { sourceId: 'gone' },
      findNodeCtx: () => undefined,
      startEdit: (id: string) => log.push(`edit ${id}`),
    } as unknown as ActionCtx
    openEditor(ctx, log)
    afterActiveEdit(
      () => ctx,
      () => log.push('fill'),
    )()
    await new Promise((resolve) => setTimeout(resolve, 150))
    expect(log).toEqual(['commit', 'fill'])
  })

  it('applies at once when no text is being edited', async () => {
    const log: string[] = []
    const ctx = { editingActiveRef: { current: false } } as unknown as ActionCtx
    afterActiveEdit(
      () => ctx,
      () => log.push('fill'),
    )()
    await new Promise((resolve) => setTimeout(resolve, 0))
    expect(log).toEqual(['fill'])
  })
})

describe('typing while the text edit is closed for a pick', () => {
  const onShape = vi.fn()
  let log: string[]

  beforeEach(() => {
    log = []
    onShape.mockClear()
    document.addEventListener('keydown', onShape)
    Object.defineProperty(document, 'execCommand', {
      configurable: true,
      value: (command: string, _ui: boolean, text?: string) =>
        log.push([command, text].filter(Boolean).join(' ')),
    })
  })

  afterEach(() => {
    platform.isMac = false
    document.removeEventListener('keydown', onShape)
    document.body.innerHTML = ''
    Reflect.deleteProperty(document, 'execCommand')
  })

  const press = (key: string, init: KeyboardEventInit = {}): boolean =>
    (document.activeElement ?? document.body).dispatchEvent(
      new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true, ...init }),
    )
  const settled = () => new Promise((resolve) => setTimeout(resolve, 150))

  /** a pick made with the caret between "a" and "b"; `reopens` false is a text box the commit discarded */
  function pick(reopens = true): void {
    const ctx = {
      editingActiveRef: { current: true },
      editing: { sourceId: 's1' },
      findNodeCtx: () => (reopens ? { node: {} } : undefined),
      startEdit: (id: string, _point: unknown, selection?: EditSelection) => {
        log.push(`edit ${id} at ${selection?.focus.at}`)
        openAgain()
      },
    } as unknown as ActionCtx
    const editor = openEditor(ctx, log)
    editor.className = 'slide-text-editor'
    editor.textContent = 'ab'
    window.getSelection()!.collapse(editor.firstChild, 1)
    editor.addEventListener('blur', () => editor.remove())
    afterActiveEdit(
      () => ctx,
      () => log.push('fill'),
    )()
  }

  it('reaches the text when it opens again, at the caret, and never the selected shape', async () => {
    pick()
    press('x')
    press('Backspace')
    expect(onShape).not.toHaveBeenCalled()
    await settled()
    expect(log).toEqual(['commit', 'fill', 'edit s1 at 1', 'insertText x', 'delete'])

    // the edit is open again: keys go their own way
    press('y')
    expect(onShape).toHaveBeenCalledTimes(1)
  })

  it('leaves shortcuts and the keys of an input method alone', async () => {
    pick()
    press('b', { metaKey: true })
    press('b', { ctrlKey: true })
    press('n', { isComposing: true })
    press('n', { keyCode: 229 })
    press('Process')
    expect(onShape).toHaveBeenCalledTimes(5)
    await settled()
    expect(log).toEqual(['commit', 'fill', 'edit s1 at 1'])
  })

  it('keeps the characters Option types on the Mac, and leaves Alt shortcuts alone elsewhere', async () => {
    pick()
    press('b', { altKey: true })
    expect(onShape).toHaveBeenCalledTimes(1)
    await settled()
    expect(log).toEqual(['commit', 'fill', 'edit s1 at 1'])

    platform.isMac = true
    log.length = 0
    document.body.innerHTML = ''
    pick()
    press('\u2022', { altKey: true })
    press('b', { ctrlKey: true })
    await settled()
    expect(log).toEqual(['commit', 'fill', 'edit s1 at 1', 'insertText \u2022'])
  })

  it('keeps editing keys pressed with Shift, or by the word, away from the shape', async () => {
    const modify = vi.fn((...how: string[]) => log.push(how.join(' ')))
    Object.defineProperty(Selection.prototype, 'modify', { configurable: true, value: modify })
    pick()
    press('ArrowLeft', { shiftKey: true })
    press('ArrowRight', { ctrlKey: true })
    press('Backspace', { shiftKey: true })
    press('Delete', { ctrlKey: true })
    expect(onShape).not.toHaveBeenCalled()
    await settled()
    expect(log.slice(3)).toEqual([
      'extend left character',
      'move right word',
      'delete',
      'extend forward word',
      'forwardDelete',
    ])
    Reflect.deleteProperty(Selection.prototype, 'modify')
  })

  it.each([
    [
      false,
      { ctrlKey: true },
      [
        'move backward paragraph',
        'extend forward paragraph',
        'move backward documentboundary',
        'extend forward documentboundary',
      ],
    ],
    [
      true,
      { altKey: true },
      [
        'move backward character',
        'move backward paragraphboundary',
        'extend forward paragraph',
        'move backward lineboundary',
        'extend forward lineboundary',
      ],
    ],
  ])('takes the up, down, Home and End keys further (Mac: %s)', async (isMac, mod, expected) => {
    platform.isMac = isMac
    const modify = vi.fn((...how: string[]) => log.push(how.join(' ')))
    Object.defineProperty(Selection.prototype, 'modify', { configurable: true, value: modify })
    pick()
    press('ArrowUp', mod)
    press('ArrowDown', { ...mod, shiftKey: true })
    press('Home', mod)
    press('End', { ...mod, shiftKey: true })
    expect(onShape).not.toHaveBeenCalled()
    await settled()
    expect(log.slice(3)).toEqual(expected)
    Reflect.deleteProperty(Selection.prototype, 'modify')
  })

  it('takes a step of the history in its turn among what was typed', async () => {
    expect(isTypingHeld()).toBe(false)
    expect(holdHistoryStep(() => log.push('undo'))).toBe(false)
    pick()
    expect(isTypingHeld()).toBe(true)
    press('a')
    expect(holdHistoryStep(() => log.push('undo'))).toBe(true)
    press('b')
    await settled()
    expect(log.slice(3)).toEqual(['insertText a', 'undo', 'insertText b'])
    expect(isTypingHeld()).toBe(false)
  })

  it('hands Shift+Enter and Tab to the editor, which has its own way with them', async () => {
    pick()
    press('Enter', { shiftKey: true })
    press('Tab')
    expect(onShape).not.toHaveBeenCalled()
    await settled()
    const keys = onShape.mock.calls.map(([e]) => [e.key, e.shiftKey, e.target.className])
    expect(keys).toEqual([
      ['Enter', true, 'slide-text-editor'],
      ['Tab', false, 'slide-text-editor'],
    ])
  })

  it('waits for the word an input method is composing before the edit takes the focus back', async () => {
    pick()
    const field = document.activeElement as HTMLTextAreaElement
    expect(field.tagName).toBe('TEXTAREA')
    field.dispatchEvent(new CompositionEvent('compositionstart'))
    field.value = 'ni'
    field.dispatchEvent(new InputEvent('input'))
    await settled()
    expect(document.activeElement).toBe(field)
    expect(log).toEqual(['commit', 'fill', 'edit s1 at 1'])
    field.value = '\u4f60'
    field.dispatchEvent(new CompositionEvent('compositionend'))
    await settled()
    expect(log).toEqual(['commit', 'fill', 'edit s1 at 1', 'insertText \u4f60'])
    expect(field.isConnected).toBe(false)
  })

  it('is dropped when the edit does not open again', async () => {
    pick(false)
    press('x')
    await settled()
    expect(log).toEqual(['commit', 'fill'])
    press('y')
    expect(onShape).toHaveBeenCalledTimes(1)
  })

  it('is dropped once the focus goes to a field elsewhere, which keeps its own keys', async () => {
    const field = document.createElement('input')
    document.body.append(field)
    pick()
    press('x')
    field.focus()
    press('5')
    expect(onShape).toHaveBeenCalledTimes(1)
    await settled()
    expect(log).toEqual(['commit', 'fill', 'edit s1 at 1'])
  })
})

describe('undo while a text is open', () => {
  afterEach(() => {
    document.body.innerHTML = ''
    Reflect.deleteProperty(document, 'execCommand')
  })

  function undo(typed: boolean) {
    const log: string[] = []
    const ctx = {
      editingActiveRef: { current: true },
      editing: { sourceId: 's1' },
      findNodeCtx: () => ({ node: {} }),
      startEdit: (id: string) => {
        log.push(`edit ${id}`)
        openAgain()
      },
    } as unknown as ActionCtx
    const editor = openEditor(ctx, log)
    editor.className = 'slide-text-editor'
    // the overlay takes the editor away once its text is committed
    editor.addEventListener('blur', () => editor.remove())
    editor.innerHTML = '<div>ab</div>'
    Object.defineProperty(document, 'execCommand', {
      configurable: true,
      value: () => typed && (editor.innerHTML = '<div>a</div>'),
    })
    return {
      log,
      run: (stays = true) =>
        historyInEdit(
          () => ctx,
          'undo',
          async () => {
            log.push('deck')
            return stays
          },
          () => [],
        ),
    }
  }
  const settled = () => new Promise((resolve) => setTimeout(resolve, 150))

  it('takes back typed text first and leaves the deck alone', async () => {
    const { log, run } = undo(true)
    run()
    await settled()
    expect(log).toEqual([])
  })

  it('takes back the last step of the deck when nothing was typed, and goes back into the text', async () => {
    const { log, run } = undo(false)
    run()
    await settled()
    expect(log).toEqual(['commit', 'deck', 'edit s1'])
  })

  it('leaves the text when that step took the object away', async () => {
    const { log, run } = undo(false)
    run(false)
    await settled()
    expect(log).toEqual(['commit', 'deck'])
  })
})

describe('the caret after a step of the history', () => {
  it.each([
    ['behind what came back', 'Hello world', 'Helloab world', 5, 7],
    ['where what went was', 'Helloab world', 'Hello world', 7, 5],
    ['behind what came back away from the caret', 'Hello world', 'Helloab world', 0, 7],
    ['where what went was, the caret elsewhere', 'Helloab world', 'Hello world', 13, 5],
    // which of the like letters it was shows at the caret alone
    ['among like letters, typed', 'aaa', 'aaaa', 1, 2],
    ['among like letters, taken away', 'aaaa', 'aaa', 2, 1],
    ['behind what replaced something', 'one two', 'one six', 7, 7],
    ['at the start of an emptied text', 'ab', '', 2, 0],
  ])('%s', (_, before, after, caret, expected) => {
    expect(caretAfterStep(before, after, caret)).toBe(expected)
  })

  it('stays when the text is the same', () => {
    expect(caretAfterStep('ab', 'ab', 1)).toBeUndefined()
  })
})

describe('an edit whose editor has already blurred', () => {
  it('is waited for until its commit lands', async () => {
    const ctx = { editingActiveRef: { current: true } } as unknown as ActionCtx
    let landed = false
    setTimeout(() => {
      landed = true
      ctx.editingActiveRef.current = false
    }, 60)
    await editCommitted(ctx)
    expect(landed).toBe(true)
  })
})
