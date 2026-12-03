import { afterEach, describe, expect, it } from 'vitest'
import { afterActiveEdit, editCommitted } from '../src/renderer/active-edit'
import type { ActionCtx } from '../src/renderer/action-context'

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
      startEdit: (id: string) => log.push(`edit ${id}`),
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
