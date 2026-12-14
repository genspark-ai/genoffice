import { describe, it, expect } from 'vitest'
import { HeuristicMetrics } from '../src/metrics'
import { layoutText } from '../src/text-layout'
import { makeViewport } from '../src/coords'
import type { Paragraph } from '@genoffice/pptx-engine'

const vp = makeViewport({ cx: 9525 * 1000, cy: 9525 * 1000 }, 1000)
const shadowOf = (shadow: object) =>
  layoutText({
    body: {
      paragraphs: [
        { runs: [{ text: 'Name', fontSize: 40, color: '#FFFFFF', shadow }] },
      ] as unknown as Paragraph[],
      anchor: 'top',
      insets: { l: 0, t: 0, r: 0, b: 0 },
      autofit: 'none',
      wrap: true,
    },
    boxWidthPx: 900,
    boxHeightPx: 400,
    metrics: new HeuristicMetrics(),
    vp,
  }).lines[0]!.runs[0]!.shadow

const BASE = { color: '#00000052', blurRad: 60007, dist: 200025, dirDeg: 250 }

describe('a run shadow', () => {
  it('keeps the scale, skew and anchor of a perspective shadow', () => {
    expect(shadowOf({ ...BASE, sy: 0.3, kxDeg: -30, algn: 'bl' })).toMatchObject({
      scaleY: 0.3,
      skewXDeg: -30,
      algn: 'bl',
    })
  })

  it('stays a plain offset shadow without them', () => {
    const s = shadowOf(BASE)!
    expect(s.scaleY).toBeUndefined()
    expect(s.offsetY).toBeLessThan(0)
  })

  it('is not drawn outside the glyphs when it is an inner shadow', () => {
    expect(shadowOf({ ...BASE, inner: true })).toBeUndefined()
  })
})
