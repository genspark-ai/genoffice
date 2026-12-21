import { LocalUndoRedoService } from '@univerjs/core'
import { describe, expect, it } from 'vitest'

import { installJournalSuppressionUndoFilter } from '../src/renderer/univer-state'

describe('undo of a batch', () => {
  it('runs the undo of the newest change first', () => {
    installJournalSuppressionUndoFilter()
    const stack: unknown[] = []
    const service = Object.assign(Object.create(LocalUndoRedoService.prototype), {
      _getRedoStack: () => [],
      _getUndoStack: () => stack,
      _pitchUndoElement: () => (stack.length ? stack[stack.length - 1] : null),
      _batchingStatus: new Map([['wb', 0]]),
      _updateStatus: () => {},
    }) as { pushUndoRedo(item: unknown): void }
    service.pushUndoRedo({ unitID: 'wb', undoMutations: ['clear E1'], redoMutations: ['write E1'] })
    service.pushUndoRedo({
      unitID: 'wb',
      undoMutations: ['E1 as written, not bold'],
      redoMutations: ['bold E1'],
    })
    expect(stack).toEqual([
      {
        unitID: 'wb',
        undoMutations: ['E1 as written, not bold', 'clear E1'],
        redoMutations: ['write E1', 'bold E1'],
      },
    ])
  })
})
