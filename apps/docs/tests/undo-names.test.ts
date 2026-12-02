/**
 * Edit > Undo / Redo name the step they would take. The names are kept beside
 * the editor's history, so these run a real history plugin and check the names
 * stay with their steps through edits, undo, redo and a history that is emptied.
 */
import { describe, expect, it } from 'vitest'
import { Schema } from '@tiptap/pm/model'
import { EditorState, TextSelection, type Transaction } from '@tiptap/pm/state'
import { closeHistory, history, redo, redoDepth, undo, undoDepth } from '@tiptap/pm/history'
import {
  namedApply,
  recordUndoName,
  stepLabel,
  undoNameKey,
  withCommandName,
  withStepName,
  type UndoName,
} from '../src/renderer/commands/undo-names'
import { toCommandMenuState } from '../src/shared/commands'

const schema = new Schema({
  nodes: {
    doc: { content: 'paragraph+' },
    paragraph: { content: 'text*', toDOM: () => ['p', 0] },
    text: {},
  },
  marks: { bold: { toDOM: () => ['b', 0] }, del: { toDOM: () => ['del', 0] } },
})

function session(text = 'one two three', depth = 100) {
  let state = EditorState.create({
    doc: schema.node('doc', null, [
      schema.node('paragraph', null, text ? [schema.text(text)] : []),
    ]),
    plugins: [history({ depth })],
  })
  const names: { undo: (UndoName | null)[]; redo: (UndoName | null)[] } = { undo: [], redo: [] }
  const apply = (tr: Transaction) => {
    state = state.apply(tr)
    recordUndoName(names, tr, undoDepth(state), redoDepth(state))
  }
  return {
    names,
    get state() {
      return state
    },
    edit: (make: (tr: Transaction) => Transaction) => apply(make(closeHistory(state.tr))),
    join: (make: (tr: Transaction) => Transaction) => apply(make(state.tr)),
    undo: () => undo(state, apply),
    redo: () => redo(state, apply),
    top: () => names.undo.at(-1) ?? null,
  }
}

describe('undo step names', () => {
  it('names typed text and a key-sized deletion Typing, a larger deletion Delete', () => {
    const s = session()
    s.edit((tr) => tr.insertText('x', 1))
    expect(s.top()).toBe('typing')
    s.edit((tr) => tr.delete(1, 2))
    expect(s.top()).toBe('typing')
    s.edit((tr) => tr.delete(1, 8))
    expect(s.top()).toBe('delete')
    expect(s.names.undo).toEqual(['typing', 'typing', 'delete'])
  })

  it('names a split paragraph Typing', () => {
    const s = session()
    s.edit((tr) => tr.split(4))
    expect(s.top()).toBe('typing')
  })

  it('names a tracked deletion by its size', () => {
    const s = session()
    s.edit((tr) => tr.addMark(1, 8, schema.marks.del!.create()))
    expect(s.top()).toBe('delete')
  })

  it('takes the name of the command whose handler made the edit', () => {
    const s = session()
    withCommandName('bold', () => s.edit((tr) => tr.addMark(1, 4, schema.marks.bold!.create())))
    expect(s.top()).toBe('bold')
    s.edit((tr) => tr.addMark(5, 8, schema.marks.bold!.create()))
    expect(s.top()).toBeNull()
  })

  it('takes the label a dialog gives its own Apply, around whatever the handler returns', () => {
    const s = session()
    const apply = namedApply('ribbonTabsTitle', (at: number) => {
      s.edit((tr) => tr.addMark(at, at + 3, schema.marks.bold!.create()))
      return at
    })
    expect(apply(1)).toBe(1)
    expect(s.top()).toBe('label:ribbonTabsTitle')
    // a step named inside a running command keeps the inner name
    withCommandName('bold', () =>
      withStepName('typing', () => s.edit((tr) => tr.insertText('x', 1))),
    )
    expect(s.top()).toBe('typing')
  })

  it('takes paste and cut from the clipboard event', () => {
    const s = session()
    s.edit((tr) => tr.insertText('pasted', 1).setMeta('uiEvent', 'paste'))
    expect(s.top()).toBe('paste')
    s.edit((tr) => tr.delete(1, 7).setMeta('uiEvent', 'cut'))
    expect(s.top()).toBe('cut')
  })

  it('moves a name to Redo on undo and back on redo', () => {
    const s = session()
    s.edit((tr) => tr.insertText('x', 1))
    withCommandName('bold', () => s.edit((tr) => tr.addMark(1, 4, schema.marks.bold!.create())))
    s.undo()
    expect(s.names).toEqual({ undo: ['typing'], redo: ['bold'] })
    s.undo()
    expect(s.names).toEqual({ undo: [], redo: ['bold', 'typing'] })
    s.redo()
    expect(s.names).toEqual({ undo: ['typing'], redo: ['bold'] })
    s.edit((tr) => tr.delete(1, 8))
    expect(s.names).toEqual({ undo: ['typing', 'delete'], redo: [] })
  })

  it('keeps the name of a step that more typing joins, and renames it for a command', () => {
    const s = session()
    withCommandName('insert-table', () => s.edit((tr) => tr.insertText('t', 1)))
    s.join((tr) => tr.insertText('y', 2))
    expect(s.names.undo).toEqual(['insert-table'])
    withCommandName('italic', () => s.join((tr) => tr.insertText('z', 3)))
    expect(s.names.undo).toEqual(['italic'])
  })

  it('leaves edits kept out of the history unnamed and uncounted', () => {
    const s = session()
    s.edit((tr) => tr.insertText('x', 1).setMeta('addToHistory', false))
    expect(s.names.undo).toEqual([])
    s.join((tr) => tr.setSelection(TextSelection.create(tr.doc, 2)))
    expect(s.names.undo).toEqual([])
  })

  it('drops names the history no longer has steps for', () => {
    const s = session()
    s.edit((tr) => tr.insertText('x', 1))
    recordUndoName(s.names, s.state.tr, 0, 0)
    expect(s.names).toEqual({ undo: [], redo: [] })
  })

  it('keeps the newest names when the history drops its oldest steps at its depth', () => {
    const s = session('one two three', 3)
    for (let i = 0; i < 30; i++) {
      const name = i % 2 ? 'bold' : 'italic'
      withCommandName(name, () => s.edit((tr) => tr.insertText('x', 1)))
      expect(s.names.undo).toHaveLength(undoDepth(s.state))
      expect(s.top()).toBe(name)
    }
    expect(undoDepth(s.state)).toBeLessThan(30)
    s.undo()
    expect(s.top()).toBe('italic')
    expect(s.names.redo).toEqual(['bold'])
  })

  it('maps a name to a label that exists, and strips the dots of a dialog opener', () => {
    expect(undoNameKey('typing')).toBe('appUndoTyping')
    expect(undoNameKey('bold')).toBe('appFontBold')
    expect(undoNameKey('zoom-in')).toBeNull()
    expect(undoNameKey(null)).toBeNull()
    expect(undoNameKey('label:ribbonTabsTitle')).toBe('ribbonTabsTitle')
    expect(stepLabel('Delete Cells…')).toBe('Delete Cells')
    expect(stepLabel('Font...')).toBe('Font')
  })
})

describe('undo names over IPC', () => {
  it('keeps a text name, trimmed and bounded, and drops anything else', () => {
    const state = toCommandMenuState({
      checked: [],
      disabled: [],
      undoName: '  Typing ',
      redoName: 7,
    })
    expect(state.undoName).toBe('Typing')
    expect('redoName' in state).toBe(false)
    expect(toCommandMenuState({ undoName: 'x'.repeat(500) }).undoName).toHaveLength(80)
    expect('undoName' in toCommandMenuState({ undoName: '   ' })).toBe(false)
  })
})
