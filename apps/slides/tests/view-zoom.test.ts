import { describe, expect, it } from 'vitest'
import { VIEW_ZOOM_PERCENTS, fitViewport, parseZoomPercent } from '../src/renderer/view-zoom'
import { ZOOM_MAX, ZOOM_MIN } from '../src/renderer/zoom-steps'

describe('View Zoom dialog', () => {
  it('offers the percents PowerPoint lists, all of them within the zoom range', () => {
    expect([...VIEW_ZOOM_PERCENTS]).toEqual([400, 200, 100, 66, 50, 33])
    for (const p of VIEW_ZOOM_PERCENTS)
      expect(parseZoomPercent(String(p), ZOOM_MIN, ZOOM_MAX)).toBe(p)
  })

  it('reads a typed percent, with or without the sign, and refuses what the view cannot take', () => {
    const parse = (text: string) => parseZoomPercent(text, ZOOM_MIN, ZOOM_MAX)
    expect(parse(' 75 ')).toBe(75)
    expect(parse('150%')).toBe(150)
    expect(parse('62.5')).toBe(62.5)
    expect(parse('10')).toBe(10)
    expect(parse('400')).toBe(400)
    expect(parse('9')).toBeNull()
    expect(parse('401')).toBeNull()
    expect(parse('')).toBeNull()
    expect(parse('fit')).toBeNull()
    expect(parse('-50')).toBeNull()
  })

  it('Fit measures the same room with and without scrollbars showing', () => {
    // a 15px classic scrollbar takes its room from the client box, not the offset box
    const settled = { offsetWidth: 900, offsetHeight: 600, clientLeft: 0, clientTop: 0 }
    expect(fitViewport(settled)).toEqual({ w: 900, h: 600 })
    expect(fitViewport({ ...settled, clientLeft: 1, clientTop: 1 })).toEqual({ w: 898, h: 598 })
  })
})
