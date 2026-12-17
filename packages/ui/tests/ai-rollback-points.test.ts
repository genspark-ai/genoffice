// The Markdown and HTML AI panels pin the document a run started from onto the run's reply,
// and the reply's roll-back action renders from that field. Each point is a whole copy of the
// document, so the panel keeps only the newest few. A roll-back marks the runs it took back and
// stays undoable from the reply until the document is changed again.
import { describe, expect, it } from 'vitest'
import {
  MAX_ROLLBACK_BYTES,
  MAX_ROLLBACK_POINTS,
  MIN_ROLLBACK_POINTS,
  boundRollbackPoints,
  markRolledBack,
  settleRolledBack,
  unmarkRolledBack,
} from '../src/ai-rollback-points'

interface Entry {
  role: 'user' | 'assistant'
  text: string
  snapshot?: { text: string }
  rolledBack?: boolean
  rollbackUndo?: boolean
}

const chars = (snapshot: { text: string }): number => snapshot.text.length

/** one turn: the user's message and the reply that carries the roll-back point */
function turn(i: number, docChars = 8): Entry[] {
  return [
    { role: 'user', text: `question ${i}` },
    { role: 'assistant', text: `answer ${i}`, snapshot: { text: 'x'.repeat(docChars) } },
  ]
}

const turns = (count: number, docChars?: number): Entry[] =>
  Array.from({ length: count }, (_, i) => turn(i, docChars)).flat()

const pointsOf = (entries: Entry[]): number[] =>
  entries.flatMap((entry, i) => (entry.snapshot ? [i] : []))

describe('boundRollbackPoints', () => {
  it('returns the same array while every point fits', () => {
    const chat = turns(MAX_ROLLBACK_POINTS)
    expect(boundRollbackPoints(chat, chars)).toBe(chat)
  })

  it('keeps the newest points and releases the older ones', () => {
    const chat = turns(MAX_ROLLBACK_POINTS + 3)
    const bounded = boundRollbackPoints(chat, chars)
    expect(pointsOf(bounded)).toHaveLength(MAX_ROLLBACK_POINTS)
    // the three oldest replies lost their point
    expect(pointsOf(bounded)[0]).toBe(7)
    expect(bounded.at(-1)?.snapshot).toBeDefined()
  })

  it('leaves a released entry in place with its text', () => {
    const chat = turns(MAX_ROLLBACK_POINTS + 1)
    const bounded = boundRollbackPoints(chat, chars)
    expect(bounded).toHaveLength(chat.length)
    expect(bounded[1]).toEqual({ role: 'assistant', text: 'answer 0', snapshot: undefined })
    // the caller's array is not written to
    expect(chat[1]?.snapshot).toBeDefined()
  })

  it('releases points past the byte budget', () => {
    // each point is a quarter of the budget: four fit, the fifth goes over
    const quarter = MAX_ROLLBACK_BYTES / 2 / 4
    const bounded = boundRollbackPoints(turns(8, quarter), chars)
    expect(pointsOf(bounded)).toHaveLength(4)
    expect(bounded.at(-1)?.snapshot).toBeDefined()
  })

  it('keeps the newest few even when each is over the budget alone', () => {
    const huge = MAX_ROLLBACK_BYTES
    const bounded = boundRollbackPoints(turns(6, huge), chars)
    expect(pointsOf(bounded)).toHaveLength(MIN_ROLLBACK_POINTS)
  })
})

describe('rolling back and undoing it', () => {
  const marks = (entries: Entry[]): string[] =>
    entries.flatMap((entry) =>
      entry.role === 'assistant'
        ? [
            entry.rolledBack
              ? entry.rollbackUndo
                ? 'rolled back, undoable'
                : 'rolled back'
              : entry.snapshot
                ? 'action'
                : 'none',
          ]
        : [],
    )

  it('marks the rolled-back run and every later one, and keeps their points', () => {
    // four runs; roll back to the second reply
    const after = markRolledBack(turns(4), 3)
    expect(marks(after)).toEqual(['action', 'rolled back, undoable', 'rolled back', 'rolled back'])
    expect(pointsOf(after)).toEqual([1, 3, 5, 7])
  })

  it('gives every run its action back when the roll-back is undone', () => {
    const chat = turns(4)
    const undone = unmarkRolledBack(markRolledBack(chat, 3))
    expect(marks(undone)).toEqual(['action', 'action', 'action', 'action'])
    expect(undone.map((entry) => entry.snapshot)).toEqual(chat.map((entry) => entry.snapshot))
  })

  it('keeps the mark and releases the points once the document moves on', () => {
    const settled = settleRolledBack(markRolledBack(turns(4), 3))
    expect(marks(settled)).toEqual(['action', 'rolled back', 'rolled back', 'rolled back'])
    expect(pointsOf(settled)).toEqual([1])
    // nothing is left to undo
    expect(unmarkRolledBack(settled)).toBe(settled)
  })

  it('settles an earlier roll-back when another one is made', () => {
    // roll back the last run, then roll back further without undoing
    const twice = markRolledBack(markRolledBack(turns(3), 5), 1)
    expect(marks(twice)).toEqual(['rolled back, undoable', 'rolled back', 'rolled back'])
    // the first roll-back gave up its point; undoing restores only the second
    expect(marks(unmarkRolledBack(twice))).toEqual(['action', 'action', 'rolled back'])
  })

  it('returns the same array when no roll-back is waiting', () => {
    const chat = turns(2)
    expect(settleRolledBack(chat)).toBe(chat)
    expect(unmarkRolledBack(chat)).toBe(chat)
  })
})
