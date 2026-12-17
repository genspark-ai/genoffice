import { describe, expect, it } from 'vitest'

import {
  clampZoomPercent,
  percentFromRatio,
  ratioFromPercent,
  sheetZoomBase,
  SHEET_ZOOM_MAX,
  SHEET_ZOOM_MIN,
  stepZoomPercent,
} from '../src/renderer/zoom-range'

describe('zoom range', () => {
  it("clamps to Excel's 10-400 and rounds to whole percents", () => {
    expect(clampZoomPercent(5)).toBe(SHEET_ZOOM_MIN)
    expect(clampZoomPercent(10)).toBe(10)
    expect(clampZoomPercent(149.6)).toBe(150)
    expect(clampZoomPercent(400)).toBe(400)
    expect(clampZoomPercent(1000)).toBe(SHEET_ZOOM_MAX)
    expect(clampZoomPercent(Number.NaN)).toBe(100)
  })

  it("draws 100% at Excel for Mac's size on a Mac, at Univer's own elsewhere", () => {
    expect(sheetZoomBase('MacIntel')).toBe(0.75)
    expect(sheetZoomBase('Win32')).toBe(1)
    expect(sheetZoomBase('Linux x86_64')).toBe(1)
    // the percent shown and saved stays Excel's, both ways
    expect(ratioFromPercent(100, 0.75)).toBe(0.75)
    expect(ratioFromPercent(200, 0.75)).toBe(1.5)
    expect(percentFromRatio(0.75, 0.75)).toBe(100)
    expect(percentFromRatio(0.5625, 0.75)).toBe(75)
    expect(ratioFromPercent(100, 1)).toBe(1)
  })

  it("keeps Excel's whole 10-400% on a Mac, below Univer's 0.1 floor", () => {
    // the slider, the number and the file agree at every percent
    expect(ratioFromPercent(10, 0.75)).toBe(0.075)
    expect(ratioFromPercent(400, 0.75)).toBe(3)
    for (let percent = 10; percent <= 400; percent += 1) {
      expect(percentFromRatio(ratioFromPercent(percent, 0.75), 0.75)).toBe(percent)
      expect(percentFromRatio(ratioFromPercent(percent, 1), 1)).toBe(percent)
    }
    // what the range cannot draw stays inside it
    expect(ratioFromPercent(5, 0.75)).toBe(0.075)
    expect(ratioFromPercent(500, 0.75)).toBe(3)
  })

  it('steps by 10 and stops at the bounds', () => {
    expect(stepZoomPercent(100, 1)).toBe(110)
    expect(stepZoomPercent(15, -1)).toBe(10)
    expect(stepZoomPercent(395, 1)).toBe(400)
  })
})
