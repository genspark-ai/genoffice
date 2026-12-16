import { describe, expect, it } from 'vitest'
import { keepWrittenValues } from '../src/renderer/synced-value-order'

describe('keepWrittenValues', () => {
  it('keeps the values the preceding write set, and clears the rest', () => {
    const written = {
      1: {
        5: { f: '=ROUND(E2+1,0)', v: 7, t: 2 },
        6: { f: '=A1*3' },
      },
    }
    const clear = {
      1: {
        5: { f: '=ROUND(E2+1,0)', si: null, v: null, t: null },
        6: { f: '=A1*3', si: null, v: null, t: null },
      },
      2: { 1: { f: '=B2', v: null } },
    }
    keepWrittenValues(written, clear as never)
    expect(clear[1][5]).toEqual({ f: '=ROUND(E2+1,0)', si: null })
    // a new formula with no value: its old value is stale and stays cleared
    expect(clear[1][6]).toEqual({ f: '=A1*3', si: null, v: null, t: null })
    expect(clear[2][1]).toEqual({ f: '=B2', v: null })
  })
})
