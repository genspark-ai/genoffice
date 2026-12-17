import { describe, expect, it } from 'vitest'
import {
  resolveTabTarget,
  sameVisualLine,
  tabInlineX,
  tabSegmentRectsWidth,
  tabSegmentWidth,
} from '../src/renderer/editor/decoration-extensions'

const line = (left: number, top: number) => ({ left, top, bottom: top + 20 })

describe('tabSegmentWidth', () => {
  it('measures a segment that stays on the tab line', () => {
    expect(tabSegmentWidth(line(100, 0), line(340, 0), 600, 1)).toBe(240)
    expect(tabSegmentWidth(line(100, 0), line(340, 0), 600, 2)).toBe(120)
    expect(tabSegmentWidth(line(100, 0), line(80, 5), 600, 1)).toBe(0)
  })

  // a wrapped segment is at least the column wide; measuring its endpoints
  // pinned a claim's tab to a space width when the last line ended flush right
  it('treats a segment ending on a later line as column-wide', () => {
    expect(tabSegmentWidth(line(100, 0), line(620, 28), 600, 1)).toBe(600)
    expect(tabSegmentWidth(line(100, 0), line(90, 56), 600, 1)).toBe(600)
  })

  // line=177 auto: 20px inline boxes on a 15px pitch overlap, yet the next
  // line's tab is not a same-line continuation (its segment measured 0 and the
  // following tab chained from the first stop onto the default grid)
  it('does not read an overlapping next line as the tab line', () => {
    expect(tabSegmentWidth(line(100, 0), line(60, 15), 600, 1)).toBe(600)
    expect(sameVisualLine(line(0, 0), line(0, 15))).toBe(false)
    // spans of different sizes on one line keep matching
    expect(sameVisualLine(line(0, 0), { top: 12, bottom: 18 })).toBe(true)
  })
})

const box = (left: number, right: number, top = 0) => ({ left, right, top, bottom: top + 20 })

describe('tabSegmentRectsWidth', () => {
  // an RTL line draws "<tab>12 kg" as "kg 12"
  it('spans every box of a bidi-reordered segment', () => {
    expect(tabSegmentRectsWidth([box(60, 80), box(40, 56)], 600, 1)).toBe(40)
    expect(tabSegmentRectsWidth([box(60, 80), box(40, 56)], 600, 2)).toBe(20)
  })

  it('ignores collapsed boxes and reads an empty segment as zero', () => {
    expect(tabSegmentRectsWidth([], 600, 1)).toBe(0)
    expect(tabSegmentRectsWidth([box(70, 70, 40), box(60, 80)], 600, 1)).toBe(20)
  })

  it('treats a segment that wrapped as column-wide', () => {
    expect(tabSegmentRectsWidth([box(10, 80), box(500, 590, 28)], 600, 1)).toBe(600)
  })
})

describe('tabInlineX', () => {
  it('counts from the left column edge in an LTR paragraph', () => {
    expect(tabInlineX(130, 100, 0, 1, false)).toBe(30)
    expect(tabInlineX(130, 100, 10, 2, false)).toBe(10)
  })

  it('counts from the right column edge in an RTL paragraph', () => {
    expect(tabInlineX(570, 600, 0, 1, true)).toBe(30)
    expect(tabInlineX(560, 600, 10, 2, true)).toBe(15)
  })

  // genoffice#2994: unmeasured, "<tab>1" took the browser's eight-space advance
  // in a 73px RTL cell and the digit wrapped on to a second line
  it('lets a leading tab in a narrow RTL cell reach its center stop', () => {
    const paraW = 73 - 9.6
    const x = tabInlineX(63.4, 73, 0, 1, true)
    const tab = resolveTabTarget({
      x,
      minAdv: 5,
      segWidth: 8,
      restWidth: 8,
      paraW,
      stops: [
        { x: 0, val: 'decimal' },
        { x: 493 / 15, val: 'center' },
      ],
      gridPx: 48,
    })
    expect(x).toBeCloseTo(9.6)
    expect(tab.val).toBe('center')
    expect(tab.target).toBeCloseTo(493 / 15 - 4)
    expect(tab.target + 8).toBeLessThan(paraW)
  })
})
