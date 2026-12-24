import { describe, expect, it } from 'vitest'
import type { TabStop } from '@genoffice/docx-engine'
import { planStrayTab, widthBeforeTabAtLeast } from '../src/renderer/text-layout/stray-tab-stop'

const left = (pos: number): TabStop => ({ pos, val: 'left' })

describe('planStrayTab: several left stops on a stray line', () => {
  it('boxes each segment out to its own stop', () => {
    expect(planStrayTab([left(2640), left(4740)], 540, 2)).toEqual({
      kind: 'left',
      widthsTwips: [2100, 2100],
    })
  })

  it('counts a hanging indent as the first stop', () => {
    expect(planStrayTab([left(2640), left(4740)], 5117, 2, -4683)).toEqual({
      kind: 'left',
      widthsTwips: [2206, 2100],
    })
  })

  it('leaves a single tab on a flush line to the tab grid', () => {
    expect(planStrayTab([left(2640)], 540, 1).kind).not.toBe('left')
  })

  it('does not box a line whose stops are not plain left stops', () => {
    expect(planStrayTab([left(2640), { pos: 4740, val: 'right' }], 540, 2).kind).not.toBe('left')
  })
})

describe('planStrayTab: a stop the text has passed', () => {
  // genoffice#3319: a numbered line with a stop one twip past its indent and
  // an underlined tab after the sentence, drawn out to the stop near the margin
  it('is skipped for the stop past the text', () => {
    expect(planStrayTab([left(547), left(7261)], 546, 1, 0, 2000)).toEqual({
      kind: 'grid',
      tabSizeTwips: 6715,
    })
  })

  it('is the target when nothing is known to stand before the tab', () => {
    expect(planStrayTab([left(547), left(7261)], 546, 1)).toEqual({ kind: 'grid', tabSizeTwips: 1 })
  })

  it('measures what the text covers from where a hanging line starts', () => {
    expect(planStrayTab([left(900), left(3000)], 720, 1, -720, 500)).toEqual({
      kind: 'grid',
      tabSizeTwips: 180,
    })
    expect(planStrayTab([left(900), left(3000)], 720, 1, -720, 1000)).toEqual({
      kind: 'grid',
      tabSizeTwips: 2280,
    })
  })

  it('falls back to the default pitch past the last stop', () => {
    expect(planStrayTab([left(547)], 546, 1, 0, 2000)).toEqual({ kind: 'grid', tabSizeTwips: 720 })
  })
})

describe('widthBeforeTabAtLeast', () => {
  it('counts a fifth of an em per character up to the first tab', () => {
    expect(
      widthBeforeTabAtLeast([
        { text: 'abcde', sizeHalfPoints: 20 },
        { text: 'fg\thij', sizeHalfPoints: 40 },
        { text: 'klm', sizeHalfPoints: 40 },
      ]),
    ).toBe(5 * 40 + 2 * 80)
  })

  it('takes tightened spacing off and never counts a character below nothing', () => {
    expect(widthBeforeTabAtLeast([{ text: 'ab', sizeHalfPoints: 20, charSpacingTwips: -30 }])).toBe(
      20,
    )
    expect(widthBeforeTabAtLeast([{ text: 'ab', sizeHalfPoints: 20, charSpacingTwips: -90 }])).toBe(
      0,
    )
    expect(widthBeforeTabAtLeast([{ text: 'ab', sizeHalfPoints: 20, charSpacingTwips: 50 }])).toBe(
      80,
    )
  })

  it('is nothing for a leading tab', () => {
    expect(widthBeforeTabAtLeast([{ text: '\tabc', sizeHalfPoints: 20 }])).toBe(0)
  })
})
