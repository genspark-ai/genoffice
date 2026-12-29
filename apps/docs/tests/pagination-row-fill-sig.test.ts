import { describe, expect, it } from 'vitest'
import { rowFillsSig } from '../src/renderer/editor/pagination-gaps'

describe('rowFillsSig', () => {
  it('is stable across sub-pixel jitter of the same fills', () => {
    const a = rowFillsSig([{ blockTop: 60622.2, row: 7, targetPx: 605.3, extraPx: 48.7 }])
    const b = rowFillsSig([{ blockTop: 60622.4, row: 7, targetPx: 605.1, extraPx: 48.9 }])
    expect(a).toBe(b)
  })

  it('changes when a fill appears, moves rows or is dropped', () => {
    const none = rowFillsSig([])
    const one = rowFillsSig([{ blockTop: 100, row: 7, targetPx: 605 }])
    const other = rowFillsSig([{ blockTop: 100, row: 8, targetPx: 605 }])
    expect(one).not.toBe(none)
    expect(one).not.toBe(other)
    expect(none).toBe('')
  })

  it('keys fills by the owning table so a fill moved with the flow is not a change', () => {
    const keyOf = () => 'A'
    const before = rowFillsSig([{ blockTop: 30398, row: 0, targetPx: 100, extraPx: 30 }], keyOf)
    const moved = rowFillsSig([{ blockTop: 30532, row: 0, targetPx: 100, extraPx: 30 }], keyOf)
    expect(moved).toBe(before)
    const retargeted = rowFillsSig([{ blockTop: 30532, row: 0, targetPx: 112, extraPx: 30 }], keyOf)
    expect(retargeted).not.toBe(before)
    const otherTable = rowFillsSig(
      [{ blockTop: 30398, row: 0, targetPx: 100, extraPx: 30 }],
      () => 'other',
    )
    expect(otherTable).not.toBe(before)
  })
})
