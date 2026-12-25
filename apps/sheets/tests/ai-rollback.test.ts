import { describe, expect, it } from 'vitest'

import {
  dropLostPoints,
  dropStackPoints,
  rollbackStanding,
  undoItemsFrom,
} from '../src/renderer/ai-rollback'
import { captureUndoCarry, carriedUndoItem } from '../src/renderer/undo-carry'
import type { UniverRuntime } from '../src/renderer/univer-state'

const item = (name: string): object => ({ name })

describe('sheets AI roll-back points', () => {
  it('releases every stack-held point at once and keeps revision points', () => {
    const chat = [
      { snapshot: { first: item('a') } },
      { snapshot: { adapterSteps: 1 } },
      {},
      // rolled back: left for the stacks to settle into the rolled-back note
      { snapshot: { first: item('b') }, rolledBack: true, rollbackUndo: true },
    ]
    expect(dropStackPoints(chat).map((entry) => entry.snapshot !== undefined)).toEqual([
      false,
      true,
      false,
      true,
    ])
    const none = [{ snapshot: { adapterSteps: 1 } }]
    expect(dropStackPoints(none)).toBe(none)
  })

  it('rolls back the run and everything after it', () => {
    const [a, b, c] = [item('a'), item('b'), item('c')]
    expect(undoItemsFrom(b, { undo: [a, b, c], redo: [] })).toEqual([b, c])
    expect(undoItemsFrom(b, { undo: [a], redo: [c, b] })).toEqual([])
  })

  it('tells a pending roll-back from a redone one and from a history that moved on', () => {
    const [a, b, c, x] = [item('a'), item('b'), item('c'), item('x')]
    expect(rollbackStanding([b, c], { undo: [a], redo: [c, b] })).toEqual({
      state: 'reverted',
      items: [b, c],
    })
    // one step redone by hand: still on offer
    expect(rollbackStanding([b, c], { undo: [a, b], redo: [c] }).state).toBe('reverted')
    // undone further by hand
    expect(rollbackStanding([b, c], { undo: [], redo: [c, b, a] }).state).toBe('reverted')
    expect(rollbackStanding([b, c], { undo: [a, b, c], redo: [] }).state).toBe('reapplied')
    // a new edit emptied the redo stack
    expect(rollbackStanding([b, c], { undo: [a, x], redo: [] }).state).toBe('gone')
  })

  it('releases a point once its entry left the undo stack, and leaves rolled-back replies alone', () => {
    const [a, b, c] = [item('a'), item('b'), item('c')]
    const chat = [
      { snapshot: { first: a } },
      { snapshot: { first: b } },
      { snapshot: { first: c }, rolledBack: true, rollbackUndo: true },
      { snapshot: { adapterSteps: 2 } },
    ]
    const out = dropLostPoints(chat, { undo: [b], redo: [c] })
    expect(out.map((entry) => entry.snapshot !== undefined)).toEqual([false, true, true, true])
    const same = [{ snapshot: { first: b } }]
    expect(dropLostPoints(same, { undo: [b], redo: [] })).toBe(same)
  })

  it('follows an entry to its carried copy across a save', () => {
    const oldItem = { unitID: 'file-old', undoMutations: [], redoMutations: [] }
    const runtime = {
      univerAPI: {
        getActiveWorkbook: () => ({ getId: () => 'file-old', getSnapshot: () => ({ styles: {} }) }),
      },
      univer: {
        __getInjector: () => ({
          get: () => ({ _undoStacks: new Map([['file-old', [oldItem]]]), _redoStacks: new Map() }),
        }),
      },
    } as unknown as UniverRuntime
    captureUndoCarry(runtime, 'new')
    const carried = carriedUndoItem(oldItem)!
    expect(carried).toMatchObject({ unitID: 'file-new' })
    const stacks = { undo: [carried], redo: [] }
    expect(undoItemsFrom(oldItem, stacks)).toEqual([carried])
    expect(dropLostPoints([{ snapshot: { first: oldItem } }], stacks)[0]!.snapshot).toEqual({
      first: carried,
    })
  })
})
