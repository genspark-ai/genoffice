import { describe, expect, it } from 'vitest'

import { inSpans, spansOf } from '../src/renderer/header-echo'

describe('header echo spans', () => {
  it('merges overlapping and touching selection intervals', () => {
    expect(
      spansOf([
        [5, 7],
        [0, 2],
        [3, 4],
        [10, 10],
      ]),
    ).toEqual([
      [0, 7],
      [10, 10],
    ])
  })

  it('marks exactly the rows / columns a selection covers', () => {
    const spans = spansOf([
      [2, 4],
      [8, 8],
    ])
    expect([1, 2, 4, 5, 8, 9].map((i) => inSpans(spans, i))).toEqual([
      false,
      true,
      true,
      false,
      true,
      false,
    ])
  })
})
