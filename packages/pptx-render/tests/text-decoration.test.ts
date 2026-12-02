import { describe, it, expect } from 'vitest'
import { HeuristicMetrics } from '../src/metrics'
import { layoutText } from '../src/text-layout'
import { makeViewport } from '../src/coords'
import {
  decorationLines,
  hasCustomDecoration,
  wavePoints,
  type DecorationSource,
} from '../src/text-decoration'
import type { Paragraph } from '@genoffice/pptx-engine'

const run = (over: Partial<DecorationSource> = {}): DecorationSource => ({
  fontSizePx: 30,
  widthPx: 100,
  underline: true,
  ...over,
})

describe('underline and strikethrough as line primitives', () => {
  it('a plain single underline and a single strike stay with the text node', () => {
    expect(hasCustomDecoration(run())).toBe(false)
    expect(hasCustomDecoration(run({ underlineStyle: 'sng', strike: true }))).toBe(false)
    expect(decorationLines(run({ strike: true }))).toEqual([])
    // a style on a run that is not underlined draws nothing
    expect(decorationLines(run({ underline: false, underlineStyle: 'wavy' }))).toEqual([])
  })

  it('a coloured single underline sits where the plain one is drawn', () => {
    expect(decorationLines(run({ underlineColor: '#FF0000' }))).toEqual([
      { kind: 'underline', x0: 0, x1: 100, y: 30, thickness: 2, color: '#FF0000' },
    ])
  })

  it('a double underline is two thinner lines about that position', () => {
    const [a, b] = decorationLines(run({ underlineStyle: 'dbl' }))
    expect([a!.y, b!.y]).toEqual([28.5, 31.5])
    expect([a!.thickness, b!.thickness]).toEqual([1.5, 1.5])
    expect(a!.color).toBeUndefined()
  })

  it('heavy doubles the stroke; dotted and dashed styles take a pattern in stroke units', () => {
    expect(decorationLines(run({ underlineStyle: 'heavy' }))[0]).toMatchObject({ thickness: 4 })
    for (const style of [
      'dottedHeavy',
      'dashHeavy',
      'dashLongHeavy',
      'dotDashHeavy',
      'dotDotDashHeavy',
    ])
      expect(decorationLines(run({ underlineStyle: style }))[0]).toMatchObject({ thickness: 4 })
    expect(decorationLines(run({ underlineStyle: 'dotted' }))[0]!.dash).toEqual([2, 2])
    expect(decorationLines(run({ underlineStyle: 'dash' }))[0]!.dash).toEqual([8, 4])
    expect(decorationLines(run({ underlineStyle: 'dashLong' }))[0]!.dash).toEqual([16, 6])
    expect(decorationLines(run({ underlineStyle: 'dotDash' }))[0]!.dash).toEqual([8, 4, 2, 4])
    expect(decorationLines(run({ underlineStyle: 'dotDotDash' }))[0]!.dash).toEqual([
      8, 4, 2, 4, 2, 4,
    ])
    expect(decorationLines(run({ underlineStyle: 'dashHeavy' }))[0]).toMatchObject({
      thickness: 4,
      dash: [16, 8],
    })
  })

  it('a wavy underline is a sine about the line, a double one two of them', () => {
    const [wave] = decorationLines(run({ underlineStyle: 'wavy' }))
    expect(wave!.wave).toEqual({ amplitude: 1.8, length: 10 })
    const pts = wavePoints(wave!)
    expect(pts.slice(0, 2)).toEqual([0, 30])
    expect(pts[pts.length - 2]).toBe(100)
    const ys = pts.filter((_, i) => i % 2 === 1)
    expect(Math.max(...ys)).toBeCloseTo(31.8, 5)
    expect(Math.min(...ys)).toBeCloseTo(28.2, 5)
    expect(decorationLines(run({ underlineStyle: 'wavyDbl' })).map((l) => l.y)).toEqual([28, 32])
    expect(decorationLines(run({ underlineStyle: 'wavyHeavy' }))[0]!.thickness).toBeCloseTo(3.2, 5)
    // a straight line has just its two ends
    expect(wavePoints(decorationLines(run({ underlineStyle: 'heavy' }))[0]!)).toEqual([
      0, 30, 100, 30,
    ])
  })

  it('a double strikethrough is two lines about the middle of the em, in the text colour', () => {
    const lines = decorationLines(
      run({ underline: false, strike: true, strikeDouble: true, underlineColor: '#FF0000' }),
    )
    expect(lines).toEqual([
      { kind: 'strike', x0: 0, x1: 100, y: 13.5, thickness: 1.5 },
      { kind: 'strike', x0: 0, x1: 100, y: 16.5, thickness: 1.5 },
    ])
  })

  it('a styled underline and a double strike are drawn together', () => {
    const kinds = decorationLines(
      run({ underlineStyle: 'wavy', strike: true, strikeDouble: true }),
    ).map((l) => l.kind)
    expect(kinds).toEqual(['underline', 'strike', 'strike'])
  })
})

describe('what laid-out runs take from their model run', () => {
  const vp = makeViewport({ cx: 9525 * 1000, cy: 9525 * 1000 }, 1000)
  const lay = (paragraphs: Paragraph[], boxWidthPx = 900) =>
    layoutText({
      body: {
        paragraphs,
        anchor: 'top',
        insets: { l: 0, t: 0, r: 0, b: 0 },
        autofit: 'none',
        wrap: true,
      },
      boxWidthPx,
      boxHeightPx: 400,
      metrics: new HeuristicMetrics(),
      vp,
    }).lines.flatMap((l) => l.runs)

  it('carries the decoration styles, character spacing and East Asian face', () => {
    const runs = lay([
      {
        runs: [
          {
            text: 'one two',
            fontSize: 20,
            underline: true,
            underlineStyle: 'wavy',
            underlineColor: '#FF0000',
            strike: true,
            strikeStyle: 'dblStrike',
            letterSpacing: 2,
            eaFont: 'SimSun',
          },
          {
            text: ' three',
            fontSize: 20,
            underline: true,
            underlineStyle: 'sng',
            eaFont: '+mn-ea',
          },
          { text: ' four', fontSize: 20, underlineStyle: 'dbl', underlineColor: '#00FF00' },
        ],
      },
    ])
    const of = (src: number) => runs.filter((r) => r.srcRunIdx === src)
    for (const r of of(0))
      expect(r).toMatchObject({
        underlineStyle: 'wavy',
        underlineColor: '#FF0000',
        strikeDouble: true,
        letterSpacingPt: 2,
        eaFont: 'SimSun',
      })
    // a plain single underline, a theme reference and an underline that is off carry nothing
    for (const r of [...of(1), ...of(2)]) {
      expect(r.underlineStyle).toBeUndefined()
      expect(r.underlineColor).toBeUndefined()
      expect(r.strikeDouble).toBeUndefined()
      expect(r.eaFont).toBeUndefined()
    }
  })

  it('a cased run keeps the letters the file holds next to the ones it draws', () => {
    const all = lay([{ runs: [{ text: 'Mixed Case text', fontSize: 20, cap: 'all' }] }])
    expect(all.map((r) => r.text).join('')).toBe('MIXED CASE TEXT')
    expect(all.map((r) => r.srcText ?? r.text).join('')).toBe('Mixed Case text')
    expect(all.every((r) => r.cap === 'all' && !r.capLower)).toBe(true)

    const small = lay([{ runs: [{ text: 'Red de', fontSize: 20, cap: 'small' }] }])
    expect(small.map((r) => r.text).join('')).toBe('RED DE')
    expect(small.map((r) => r.srcText ?? r.text).join('')).toBe('Red de')
    // lowercase stretches are the reduced ones
    for (const r of small) {
      const src = r.srcText ?? r.text
      expect(!!r.capLower).toBe(/[a-z]/.test(src))
      if (r.capLower) expect(r.fontSizePx).toBeCloseTo(((20 * 96) / 72) * 0.8, 3)
    }
  })

  it('reads the source across a wrap, where the line end swallows a space', () => {
    const runs = lay(
      [{ runs: [{ text: 'alpha beta gamma delta', fontSize: 20, cap: 'all' }] }],
      120,
    )
    expect(new Set(runs.map((r) => r.baselineY)).size).toBeGreaterThan(1)
    expect(
      runs
        .map((r) => r.srcText ?? r.text)
        .join('')
        .replace(/\s/g, ''),
    ).toBe('alphabetagammadelta')
  })

  it('an uncased run has no source text of its own', () => {
    const runs = lay([{ runs: [{ text: 'Plain', fontSize: 20 }] }])
    expect(runs.every((r) => r.srcText === undefined && r.cap === undefined)).toBe(true)
  })
})
