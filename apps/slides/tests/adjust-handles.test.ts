import { describe, it, expect } from 'vitest'
import { ADJUST_HANDLE_SPECS } from '../src/renderer/adjust-handles'
import { presetPath, presetPolygon } from '@genoffice/pptx-render'

const CALLOUTS = [
  'wedgeRectCallout',
  'wedgeRoundRectCallout',
  'wedgeEllipseCallout',
  'cloudCallout',
]
const noVal = (_: string, def: number) => def

describe('callout tip handle (genoffice#3520)', () => {
  it('follows the pointer past twice the box size and back', () => {
    for (const preset of CALLOUTS) {
      const tip = ADJUST_HANDLE_SPECS[preset]![0]!
      const values = tip.values(200, 100, 1500, -900, noVal)
      expect(values, preset).toEqual({ adj1: 700000, adj2: -950000 })
      const pos = tip.pos(200, 100, (k, d) => values[k] ?? d)
      expect(pos, preset).toEqual({ x: 1500, y: -900 })
    }
  })

  it('the drawn tail ends where the handle sits', () => {
    const adjust = { adj1: 700000, adj2: -950000 }
    expect(presetPolygon('wedgeRectCallout', 200, 100, adjust)).toEqual(
      expect.arrayContaining([1500, -900]),
    )
    expect(presetPath('wedgeRoundRectCallout', 200, 100, adjust)!.path).toContain('1500 -900')
  })

  it('stays inside the 32-bit coordinate range the file format allows', () => {
    const tip = ADJUST_HANDLE_SPECS.wedgeRectCallout![0]!
    expect(tip.values(1e-6, 1e-6, 1e9, -1e9, noVal)).toEqual({
      adj1: 2147483647,
      adj2: -2147483647,
    })
  })
})
