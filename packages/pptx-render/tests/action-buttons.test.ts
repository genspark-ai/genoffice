import { describe, it, expect } from 'vitest'
import { actionButtonPath, presetPath } from '../src/preset-geometry'

const BUTTONS = [
  'actionButtonBackPrevious',
  'actionButtonForwardNext',
  'actionButtonBeginning',
  'actionButtonEnd',
  'actionButtonHome',
  'actionButtonInformation',
  'actionButtonReturn',
  'actionButtonMovie',
  'actionButtonDocument',
  'actionButtonSound',
  'actionButtonHelp',
]

/** every coordinate pair of a path */
function points(d: string): Array<[number, number]> {
  const nums = d.match(/-?\d+(?:\.\d+)?/g)!.map(Number)
  const out: Array<[number, number]> = []
  for (let i = 0; i + 1 < nums.length; i += 2) out.push([nums[i]!, nums[i + 1]!])
  return out
}

describe('action button presets', () => {
  it('each button is its rectangle plus a glyph of its own, shaded darker', () => {
    const glyphs = new Set<string>()
    for (const prst of BUTTONS) {
      const p = actionButtonPath(prst, 200, 100)
      expect(p?.path, prst).toBe('M 0 0 L 200 0 L 200 100 L 0 100 Z')
      expect(p?.shadePath, prst).toBeTruthy()
      glyphs.add(p!.shadePath!)
    }
    expect(glyphs.size).toBe(BUTTONS.length)
  })

  it('keeps the glyph in a centred square three quarters of the short side', () => {
    for (const prst of BUTTONS) {
      for (const [x, y] of points(actionButtonPath(prst, 200, 100)!.shadePath!)) {
        expect(x, prst).toBeGreaterThanOrEqual(62.5 - 0.01)
        expect(x, prst).toBeLessThanOrEqual(137.5 + 0.01)
        expect(y, prst).toBeGreaterThanOrEqual(12.5 - 0.01)
        expect(y, prst).toBeLessThanOrEqual(87.5 + 0.01)
      }
    }
  })

  it('the Custom button is the bare rectangle, and other presets are not touched', () => {
    expect(actionButtonPath('actionButtonBlank', 80, 40)).toEqual({
      path: 'M 0 0 L 80 0 L 80 40 L 0 40 Z',
    })
    expect(actionButtonPath('actionButtonNope', 80, 40)).toBeNull()
    expect(actionButtonPath('rect', 80, 40)).toBeNull()
    // the apps that share presetPath keep drawing these presets as before
    expect(presetPath('actionButtonHome', 80, 40)).toBeNull()
  })

  it('Back points left and Forward points right', () => {
    const tip = (prst: string) => points(actionButtonPath(prst, 100, 100)!.shadePath!)[0]!
    expect(tip('actionButtonBackPrevious')).toEqual([12.5, 50])
    expect(tip('actionButtonForwardNext')).toEqual([87.5, 50])
  })
})
