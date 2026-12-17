import { describe, expect, it } from 'vitest'
import { isFamilyInstalled } from '@genoffice/font-metrics'
import { HeuristicMetrics } from '@genoffice/pptx-render'
import { InstalledFontMetrics } from '../src/formats/installed-font-metrics'

const style = (fontFamily: string) => ({ fontFamily, fontSizePx: 24, bold: false, italic: false })

describe('InstalledFontMetrics', () => {
  it('measures a family this machine does not have as the heuristic does', () => {
    const metrics = new InstalledFontMetrics()
    const heuristic = new HeuristicMetrics()
    const missing = style('No Such Family 7f3a')
    expect(metrics.measure('Quarterly revenue', missing)).toBe(
      heuristic.measure('Quarterly revenue', missing),
    )
    expect(metrics.metrics(missing)).toEqual(heuristic.metrics(missing))
  })

  it('scales with the font size and adds up over the text', () => {
    const metrics = new InstalledFontMetrics()
    for (const family of ['Arial', 'DejaVu Sans', 'No Such Family 7f3a']) {
      const one = metrics.measure('Margin', style(family))
      expect(one).toBeGreaterThan(0)
      expect(metrics.measure('MarginMargin', style(family))).toBeCloseTo(one * 2, 5)
      expect(metrics.measure('Margin', { ...style(family), fontSizePx: 48 })).toBeCloseTo(
        one * 2,
        5,
      )
    }
  })

  it('measures Arabic letters in the forms they join into, not one isolated letter after another', () => {
    const metrics = new InstalledFontMetrics()
    const family = ['Tahoma', 'Arial', 'Geeza Pro', 'DejaVu Sans'].find((name) =>
      isFamilyInstalled(name),
    )
    if (!family) return
    const beh = metrics.measure('\u0628', style(family))
    const word = metrics.measure('\u0628\u0628\u0628\u0628', style(family))
    expect(word).toBeLessThan(beh * 3)
    // a font without the joined forms measures the letters themselves
    const missing = style('No Such Family 7f3a')
    expect(metrics.measure('\u0628\u0628', missing)).toBe(
      new HeuristicMetrics().measure('\u0628\u0628', missing),
    )
  })
})
