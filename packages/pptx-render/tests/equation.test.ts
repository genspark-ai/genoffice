import { describe, it, expect } from 'vitest'
import { HeuristicMetrics, type FontMetricsProvider, type GlyphOutline } from '../src/metrics'
import { layoutEquation, restyledEquationXml } from '../src/equation'
import { layoutText } from '../src/text-layout'
import { makeViewport } from '../src/coords'
import type { TextBody, TextRun } from '@genoffice/pptx-engine'

const vp = makeViewport({ cx: 9525 * 1000, cy: 9525 * 1000 }, 1000)
const M = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"'
const RPR = '<a:rPr lang="en-US" i="1"><a:latin typeface="Cambria Math"/></a:rPr>'
const r = (t: string) => `<m:r>${RPR}<m:t>${t}</m:t></m:r>`
const inline = (body: string) => `<a14:m><m:oMath ${M}>${body}</m:oMath></a14:m>`
const display = (body: string) =>
  `<a14:m><m:oMathPara ${M}><m:oMath>${body}</m:oMath></m:oMathPara></a14:m>`
const FRACTION = `<m:f><m:num>${r('a')}</m:num><m:den>${r('b')}</m:den></m:f>`

/** Every character a 500 x 700 box standing on the baseline; `missing` have no glyph anywhere. */
function outlined(missing = ''): FontMetricsProvider & { asked: string[] } {
  const base = new HeuristicMetrics()
  const asked: string[] = []
  return {
    asked,
    metrics: (s) => base.metrics(s),
    measure: (t, s) => base.measure(t, s),
    glyphOutline: (ch): GlyphOutline | null => {
      asked.push(ch)
      if (missing.includes(ch)) return null
      // parentheses reach below the baseline, as in a real face
      if (ch === '(' || ch === ')')
        return { d: 'M0 240H500V-760H0Z', advance: 500, top: 760, bottom: 240 }
      return { d: 'M0 0H500V-700H0Z', advance: 500, top: 700, bottom: 0 }
    },
  }
}

const svgOf = (image: string) => atob(image.slice(image.indexOf(',') + 1))

describe('layoutEquation', () => {
  it('has no box without glyph outlines', () => {
    expect(
      layoutEquation(inline(r('x')), 'Cambria Math', 20, '#000000', new HeuristicMetrics()),
    ).toBe(null)
  })

  it('sets letters in the mathematical italic alphabet and digits upright', () => {
    const m = outlined()
    layoutEquation(inline(r('x2')), 'Cambria Math', 20, '#000000', m)
    expect(m.asked).toEqual(['\u{1d465}', '2'])
  })

  it('falls back to the plain letter, slanted, in a face without that alphabet', () => {
    const m = outlined('\u{1d465}')
    const eq = layoutEquation(inline(r('x')), 'Cambria Math', 20, '#000000', m)!
    expect(m.asked).toEqual(['\u{1d465}', 'x'])
    expect(svgOf(eq.image)).toContain('skewX(-12)')
  })

  it('stays text when a character has no glyph in any face', () => {
    expect(
      layoutEquation(inline(r('x\u2a00')), 'Cambria Math', 20, '#000000', outlined('\u2a00')),
    ).toBe(null)
  })

  it('scales with the font size and carries the colour', () => {
    const m = outlined()
    const small = layoutEquation(inline(FRACTION), 'Cambria Math', 20, '#112233', m)!
    const large = layoutEquation(inline(FRACTION), 'Cambria Math', 40, '#112233', m)!
    expect(large.widthPx).toBeCloseTo(small.widthPx * 2, 6)
    expect(large.ascentPx).toBeCloseTo(small.ascentPx * 2, 6)
    expect(large.descentPx).toBeCloseTo(small.descentPx * 2, 6)
    expect(small.image.startsWith('data:image/svg+xml;base64,')).toBe(true)
    expect(svgOf(small.image)).toContain('fill="#112233"')
    // one bar, two glyphs
    expect(svgOf(small.image).match(/<rect /g)).toHaveLength(1)
    expect(svgOf(small.image).match(/<path /g)).toHaveLength(2)
  })

  it('a fraction stands above and below the baseline; on its own line at full size', () => {
    const m = outlined()
    const letter = layoutEquation(inline(r('a')), 'Cambria Math', 100, '#000000', m)!
    const text = layoutEquation(inline(FRACTION), 'Cambria Math', 100, '#000000', m)!
    const disp = layoutEquation(display(FRACTION), 'Cambria Math', 100, '#000000', m)!
    expect(text.ascentPx).toBeGreaterThan(letter.ascentPx)
    expect(text.descentPx).toBeGreaterThan(letter.descentPx + 20)
    expect(disp.widthPx).toBeGreaterThan(text.widthPx)
    expect(disp.ascentPx + disp.descentPx).toBeGreaterThan(text.ascentPx + text.descentPx)
  })

  it('spaces a binary operator and a relation, but not a sign', () => {
    const m = outlined()
    const w = (body: string) =>
      layoutEquation(inline(body), 'Cambria Math', 1000, '#000000', m)!.widthPx
    const glyph = 500
    const margins = w(r('a')) - glyph
    expect(w(r('a+b')) - margins).toBeCloseTo(3 * glyph + 2 * 222, 3)
    expect(w(r('a=b')) - margins).toBeCloseTo(3 * glyph + 2 * 278, 3)
    expect(w(r('-b')) - margins).toBeCloseTo(2 * glyph, 3)
  })

  it('draws a radical, grown delimiters and an n-ary operator with limits', () => {
    const m = outlined()
    const svg = (body: string) =>
      svgOf(layoutEquation(display(body), 'Cambria Math', 100, '#000000', m)!.image)
    expect(
      svg(`<m:rad><m:radPr><m:degHide m:val="on"/></m:radPr><m:deg/><m:e>${r('x')}</m:e></m:rad>`),
    ).toContain('stroke-width')
    // short content keeps the font's own parentheses; a fraction gets drawn ones
    expect(svg(`<m:d><m:e>${r('x')}</m:e></m:d>`)).not.toMatch(/C[-\d. ]+L[-\d. ]+C[-\d. ]+Z/)
    expect(svg(`<m:d><m:e>${FRACTION}</m:e></m:d>`)).toMatch(/C[-\d. ]+L[-\d. ]+C[-\d. ]+Z/)
    const sum =
      `<m:nary><m:naryPr><m:chr m:val="\u2211"/><m:limLoc m:val="undOvr"/></m:naryPr>` +
      `<m:sub>${r('k=0')}</m:sub><m:sup>${r('n')}</m:sup><m:e>${r('k')}</m:e></m:nary>`
    const eq = layoutEquation(display(sum), 'Cambria Math', 100, '#000000', m)!
    expect(eq.ascentPx).toBeGreaterThan(130)
    expect(eq.descentPx).toBeGreaterThan(90)
  })
})

describe('an equation in a line of text', () => {
  const body = (runs: TextRun[]): TextBody => ({
    anchor: 'top',
    insets: { l: 0, t: 0, r: 0, b: 0 },
    autofit: 'none',
    wrap: true,
    paragraphs: [{ runs }],
  })
  const eqRun = (rawXml: string): TextRun => ({ text: 'a/b', rawXml, fontSize: 20 })
  const layout = (runs: TextRun[], metrics: FontMetricsProvider, extra: Partial<TextBody> = {}) =>
    layoutText({
      body: { ...body(runs), ...extra },
      boxWidthPx: 800,
      boxHeightPx: 400,
      metrics,
      vp,
    })

  it('is one image run between the words, with room left for it', () => {
    const runs = [
      { text: 'before ', fontSize: 20 },
      eqRun(inline(FRACTION)),
      { text: ' after', fontSize: 20 },
    ]
    const out = layout(runs, outlined())
    expect(out.lines).toHaveLength(1)
    const line = out.lines[0]!
    const eq = line.runs.find((g) => g.equation)!
    expect(eq.image).toMatch(/^data:image\/svg\+xml/)
    expect(eq.text).toBe('a/b')
    expect(eq.srcRunIdx).toBe(1)
    const after = line.runs[line.runs.indexOf(eq) + 1]!
    expect(after.x).toBeGreaterThanOrEqual(eq.x + eq.widthPx - 0.01)
    // the image hangs from its ascent above the shared baseline
    const text = line.runs[0]!
    expect(eq.baselineY).toBeCloseTo(text.baselineY, 6)
  })

  it('makes its line taller than the same line of text', () => {
    const plain = layout([{ text: 'before a/b after', fontSize: 20 }], outlined())
    const withEq = layout([{ text: 'before ', fontSize: 20 }, eqRun(display(FRACTION))], outlined())
    expect(withEq.lines[0]!.height).toBeGreaterThan(plain.lines[0]!.height)
    const g = withEq.lines[0]!.runs.find((x) => x.equation)!
    expect(g.baselineY - g.ascentPx!).toBeGreaterThanOrEqual(withEq.lines[0]!.top - 0.01)
    expect(g.baselineY + g.equation!.descentPx).toBeLessThanOrEqual(
      withEq.lines[0]!.top + withEq.lines[0]!.height + 0.01,
    )
  })

  it('moves to the next line whole when it does not fit', () => {
    const runs = [{ text: 'x '.repeat(40), fontSize: 20 }, eqRun(inline(r('abcdefgh')))]
    const out = layoutText({
      body: body(runs),
      boxWidthPx: 400,
      boxHeightPx: 400,
      metrics: outlined(),
      vp,
    })
    const lines = out.lines.filter((l) => l.runs.some((g) => g.equation))
    expect(lines).toHaveLength(1)
    expect(lines[0]!.runs.filter((g) => g.equation)).toHaveLength(1)
  })

  it('flows as its reading where nothing can typeset it', () => {
    const runs = [{ text: 'before ', fontSize: 20 }, eqRun(inline(FRACTION))]
    const asText = [
      { text: 'before ', fontSize: 20 },
      { text: 'a/b', fontSize: 20 },
    ]
    expect(layout(runs, new HeuristicMetrics())).toEqual(layout(asText, new HeuristicMetrics()))
  })

  it('turns with its line in rotated text, hung from its own top', () => {
    const runs = [{ text: 'before ', fontSize: 20 }, eqRun(inline(FRACTION))]
    const flat = layout(runs, outlined()).lines[0]!.runs.find((g) => g.equation)!
    const turned = layout(runs, outlined(), { vert: 'vert' })
      .lines.flatMap((l) => l.runs)
      .find((g) => g.equation)!
    expect(turned.rotate90).toBe(true)
    expect(turned.image).toBe(flat.image)
    // the draw origin (x, baselineY - ascent) is the picture's top-left, mapped a quarter turn
    expect(turned.baselineY - turned.ascentPx!).toBeCloseTo(flat.x, 6)
  })

  it('in vertical text is one unit of its column: turned with the line, upright where letters stand upright', () => {
    const runs = [{ text: 'ab ', fontSize: 20 }, eqRun(inline(FRACTION))]
    const flat = layout(runs, outlined()).lines[0]!.runs.find((x) => x.equation)!
    for (const vert of ['eaVert', 'wordArtVert'] as const) {
      const out = layout(runs, outlined(), { vert })
      const all = out.lines.flatMap((l) => l.runs)
      const eq = all.find((x) => x.equation)!
      // drawn as the same picture, not as its reading
      expect(eq.image).toBe(flat.image)
      expect(eq.widthPx).toBe(flat.widthPx)
      expect(!!eq.rotate90).toBe(vert === 'eaVert')
      expect(all.filter((x) => x.text === 'a/b' && !x.equation)).toHaveLength(0)
    }
    // without outlines there is no picture, and the reading flows as text as before
    const reading = layout(runs, new HeuristicMetrics(), { vert: 'eaVert' })
    expect(reading.lines.flatMap((l) => l.runs).some((x) => x.equation)).toBe(false)
  })

  it('an equation wider than its box breaks before an operator, on a line of its own or inside one', () => {
    const long = r('a+b+c+d+e+f+g+h')
    const wide = layoutEquation(display(long), 'Cambria Math', 100, '#000000', outlined())!
    const m = outlined()
    const narrow = layoutEquation(
      display(long),
      'Cambria Math',
      100,
      '#000000',
      m,
      wide.widthPx / 2,
    )!
    expect(narrow.widthPx).toBeLessThanOrEqual(wide.widthPx / 2)
    expect(narrow.ascentPx + narrow.descentPx).toBeGreaterThan(
      1.8 * (wide.ascentPx + wide.descentPx),
    )
    expect(svgOf(narrow.image).match(/<path /g)).toHaveLength(
      svgOf(wide.image).match(/<path /g)!.length,
    )
    const inLine = layoutEquation(
      inline(long),
      'Cambria Math',
      100,
      '#000000',
      m,
      wide.widthPx / 2,
    )!
    // one inside a line could never fit either: it breaks the same way
    expect(inLine.widthPx).toBeLessThanOrEqual(wide.widthPx / 2)
    // through the text layout: the box width is what it breaks at
    const out = layoutText({
      body: body([eqRun(display(long))]),
      boxWidthPx: Math.round(wide.widthPx / 5),
      boxHeightPx: 400,
      metrics: outlined(),
      vp,
    })
    const g = out.lines[0]!.runs.find((x) => x.equation)!
    expect(g.widthPx).toBeLessThanOrEqual(wide.widthPx / 5)
  })

  it('once it has to break, every relation starts a line and all lines start at the left edge', () => {
    const m = outlined()
    const chain = r('a=b+c=d')
    const whole = layoutEquation(display(chain), 'Cambria Math', 1000, '#000000', m)!
    const glyph = 500
    const margins =
      layoutEquation(display(r('a')), 'Cambria Math', 1000, '#000000', m)!.widthPx - glyph
    // one glyph too narrow: three lines (a / =b+c / =d), though "a=b" would fit on the first
    const broken = layoutEquation(
      display(chain),
      'Cambria Math',
      1000,
      '#000000',
      m,
      whole.widthPx - glyph,
    )!
    const lefts = [...svgOf(broken.image).matchAll(/translate\(([\d.]+) ([\d.-]+)\)/g)].map((x) => [
      Number(x[1]),
      Number(x[2]),
    ])
    const baselines = [...new Set(lefts.map((x) => x[1]))].sort((x, y) => x! - y!)
    expect(baselines).toHaveLength(3)
    for (const y of baselines)
      expect(Math.min(...lefts.filter((x) => x[1] === y).map((x) => x[0]!))).toBeCloseTo(
        margins / 2,
        3,
      )
    // the widest line is "=b+c": a relation with its space after it, two letters and a spaced operator
    expect(broken.widthPx - margins).toBeCloseTo(4 * glyph + 278 + 2 * 222, 0)
  })

  it('a run that states its own colour or size is drawn in it', () => {
    const base = '<a:rPr sz="2400"><a:solidFill><a:srgbClr val="112233"/></a:solidFill></a:rPr>'
    const red = '<a:rPr sz="4800"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:rPr>'
    const same = `<m:r>${base}<m:t>ab</m:t></m:r>`
    const mixed = `<m:r>${base}<m:t>a</m:t></m:r><m:r>${red}<m:t>b</m:t></m:r>`
    const plain = layoutEquation(inline(same), 'Cambria Math', 100, '#445566', outlined())!
    const eq = layoutEquation(inline(mixed), 'Cambria Math', 100, '#445566', outlined())!
    const svg = svgOf(eq.image)
    // the equation's own colour is the run's; only the run that differs carries one
    expect(svg).toContain('<g fill="#445566"')
    expect(svg.match(/fill="#FF0000"/g)).toHaveLength(1)
    expect(svgOf(plain.image)).not.toContain('FF0000')
    expect(eq.widthPx).toBeGreaterThan(plain.widthPx)
    expect(eq.ascentPx).toBeGreaterThan(plain.ascentPx)
  })
})

describe('an equation inside a line that is wider than the line', () => {
  it('breaks at its relations as a display equation does, and stays whole when it fits', () => {
    const m = outlined()
    const chain = r('a=b+c=d')
    const whole = layoutEquation(inline(chain), 'Cambria Math', 1000, '#000000', m)!
    const broken = layoutEquation(
      inline(chain),
      'Cambria Math',
      1000,
      '#000000',
      m,
      whole.widthPx - 500,
    )!
    expect(broken.widthPx).toBeLessThan(whole.widthPx)
    expect(broken.ascentPx + broken.descentPx).toBeGreaterThan(whole.ascentPx + whole.descentPx)
    const fits = layoutEquation(
      inline(chain),
      'Cambria Math',
      1000,
      '#000000',
      m,
      whole.widthPx + 1,
    )!
    expect(fits.widthPx).toBe(whole.widthPx)
  })
})

describe('an equation whose run was recoloured or resized since it was read', () => {
  const rPr = (color: string, sz = 2400) =>
    `<a:rPr lang="en-US" sz="${sz}" i="1"><a:solidFill><a:srgbClr val="${color}"/></a:solidFill><a:latin typeface="Cambria Math"/></a:rPr>`
  const r = (text: string, color: string, sz?: number) =>
    `<m:r>${rPr(color, sz)}<m:t>${text}</m:t></m:r>`
  const xml = `<a14:m><m:oMath>${r('x', '000000')}${r('=', 'FF0000')}${r('y', '000000', 3200)}</m:oMath></a14:m>`

  it('is left as it is while the run still has the colour and size it came with', () => {
    expect(restyledEquationXml(xml, { color: '000000', sz: 2400 })).toBe(xml)
    expect(restyledEquationXml(xml, {})).toBe(xml)
    expect(restyledEquationXml('<a:r><a:t>plain</a:t></a:r>', { color: 'FF0000' })).toBe(
      '<a:r><a:t>plain</a:t></a:r>',
    )
  })

  it('loses its parts\u2019 own colours when the run takes a new one, as the saved file will', () => {
    const out = restyledEquationXml(xml, { color: '00B050', sz: 2400 })
    expect(out).not.toContain('<a:solidFill>')
    // the sizes stay: the size did not change
    expect(out).toContain('sz="3200"')
    expect(out).toContain('<a:latin typeface="Cambria Math"/>')
  })

  it('loses its parts\u2019 own sizes when the run takes a new one', () => {
    const out = restyledEquationXml(xml, { color: '000000', sz: 4000 })
    expect(out).not.toMatch(/\ssz="/)
    expect(out).toContain('<a:srgbClr val="FF0000"/>')
  })
})
