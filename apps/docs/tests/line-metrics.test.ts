/**
 * Unit tests for the F1 line-box metrics engine
 *
 * Covers:
 *   - HeuristicMetrics measurements
 *   - computeLineHeight's three line-height modes
 *   - snapSpacingToGrid grid rounding
 *   - simulateLines line-wrapping simulation
 *   - computeLineMetrics main entry (various font sizes/rules/grids)
 */

import { afterEach, describe, it, expect, vi } from 'vitest'
import {
  HeuristicMetrics,
  runLatinFactorFaces,
  autospaceBoundaries,
  autospaceLatinFirst,
  autospacePadBetween,
  autospacePadScale,
  autospaceSeams,
  krNoBreakOffsets,
  scaledLatinLineFactor,
  isChromiumCjkSymbol,
  justifySymbolRanges,
  isCjkFontName,
  isCjkNamedFont,
  computeLineHeight,
  cssGridLineExpr,
  snapLineToPitch,
  estimateFootnoteHeight,
  footnoteLineHeightPx,
  noteLineHeightPx,
  noteRunStyle,
  monospaceAdvanceEm,
  cssLeadTop,
  fontBoxCss,
  cssLineHeight,
  emptyEaSlotHangulFactor,
  symbolBulletLinePt,
  mixedLatinLineFactor,
  markerFaceLifts,
  paraLineFactorCss,
  asciiOnlyCjkFace,
  nonCjkInkRanges,
  snapSpacingToGrid,
  simulateLines,
  computeLineMetrics,
  textHasCjk,
  textHasComplexScript,
  textHasHangul,
  fallbackGlyphLineFactor,
  fallbackGlyphRanges,
  symbolFallbackFontFamily,
  EMOJI_LINE_FACTOR,
  textInkIsEmoji,
  charScaleEm,
  runLetterSpacingCss,
} from '../src/renderer/line-metrics'
import {
  latinAutospaceGapEm,
  latinLineFactor,
  setDocFontTable,
  cssCsFontFamily,
  cssDualFontFamily,
  cssEaOnlyFontFamily,
  cssFontFamily,
  cssRunFontFamily,
  docLatinChainCss,
  krLineFactor,
  krCharsetRoute,
  isEaLayoutFace,
  cjkDeclaredLineFactor,
  lineFactorDecision,
  lineHeightFactor,
  setEmbeddedLineMetrics,
  simsunGapLineFactor,
  wordMetricAliasFace,
} from '../src/renderer/text-layout/font-rules'
import type { Run } from '@genoffice/docx-engine'
import {
  latinParaFactor,
  layoutParaOfRuns,
  paraLineFactor,
} from '../src/renderer/editor/para-layout-spec'
import {
  balancedSpaceOffsets,
  FOOTNOTE_SEPARATOR_H,
  noteSeparatorRow,
} from '../src/renderer/line-metrics'
import { prefetchFaces, setFontMetricsProvider } from '../src/renderer/font-resolve'

afterEach(() => setFontMetricsProvider(undefined))

/** SimSun stand-in chain, hangul tail and Batang chain the substitution route emits */
const SIMSUN =
  "'SimSun','GenOffice SimSun Latin','GenOffice Songti SC','STSong','Noto Serif CJK SC'"
const KOTAIL = "'GenOffice Batang','GenOffice Serif KR'"
const KO_SERIF = "'GenOffice Batang','GenOffice Serif KR','GenOffice Myungjo','Noto Serif KR'"

const TWIPS_TO_PX = 96 / 1440

// ─── HeuristicMetrics ─────────────────────────────────────────────────────

describe('HeuristicMetrics', () => {
  const m = new HeuristicMetrics()

  it('natural line height of 12pt Arial follows its hhea factor (1.15em)', () => {
    const fontSizePx = 12 * (96 / 72) // 16px
    const style = { fontFamily: 'Arial', fontSizePx, bold: false, italic: false }
    const metrics = m.metrics(style)
    expect(metrics.lineHeight).toBeCloseTo(fontSizePx * 1.15, 1)
    expect(metrics.ascent).toBeCloseTo(fontSizePx * 0.8, 1)
    expect(metrics.descent).toBeCloseTo(fontSizePx * 0.2, 1)
  })

  it('CJK character width ≈ 1em', () => {
    const fontSizePx = 16
    const style = { fontFamily: 'SimSun', fontSizePx, bold: false, italic: false }
    const w = m.measure('中文', style)
    expect(w).toBeCloseTo(fontSizePx * 2, 0)
  })

  it('Latin character width ≈ 0.52em (average)', () => {
    const fontSizePx = 16
    const style = { fontFamily: 'Calibri', fontSizePx, bold: false, italic: false }
    const w = m.measure('hello', style)
    // 5 chars × 0.52em × 16px ≈ 41.6
    expect(w).toBeGreaterThan(30)
    expect(w).toBeLessThan(60)
  })

  it('bold is slightly wider than regular (×1.04)', () => {
    const fontSizePx = 16
    const normal = m.measure('ABC', { fontFamily: 'Arial', fontSizePx, bold: false, italic: false })
    const bold = m.measure('ABC', { fontFamily: 'Arial', fontSizePx, bold: true, italic: false })
    expect(bold).toBeCloseTo(normal * 1.04, 2)
  })

  it('monospace Latin chars share one constant advance; proportional do not', () => {
    const fontSizePx = 16
    const mono = { fontFamily: 'Consolas', fontSizePx, bold: false, italic: false }
    expect(m.measure('iiii', mono)).toBeCloseTo(m.measure('mmmm', mono), 5)
    expect(m.measure('iiii', mono)).toBeCloseTo(4 * 0.55 * fontSizePx, 5)
    const sans = { fontFamily: 'Calibri', fontSizePx, bold: false, italic: false }
    expect(m.measure('iiii', sans)).toBeLessThan(m.measure('mmmm', sans))
  })

  it('monospace advance is judged by chain head; CJK stays 1em; Courier tier is 0.6em', () => {
    const fontSizePx = 16
    const chain = {
      fontFamily: "'Consolas','Menlo','Courier New','Liberation Mono',monospace",
      fontSizePx,
      bold: false,
      italic: false,
    }
    expect(m.measure('im', chain)).toBeCloseTo(2 * 0.55 * fontSizePx, 5)
    expect(m.measure('中', chain)).toBeCloseTo(fontSizePx, 5)
    const courier = { fontFamily: 'Courier New', fontSizePx, bold: false, italic: false }
    expect(m.measure('im', courier)).toBeCloseTo(2 * 0.6 * fontSizePx, 5)
  })

  it('bold does not widen monospace text', () => {
    const fontSizePx = 16
    const normal = m.measure('ab', { fontFamily: 'Menlo', fontSizePx, bold: false, italic: false })
    const bold = m.measure('ab', { fontFamily: 'Menlo', fontSizePx, bold: true, italic: false })
    expect(bold).toBe(normal)
  })
})

// ─── computeLineHeight ─────────────────────────────────────────────────────

describe('lineHeightFactor', () => {
  it('Comic Sans MS uses its own hhea total (Word renders the macOS face)', () => {
    expect(lineHeightFactor('Comic Sans MS')).toBe(1.3936)
    expect(lineHeightFactor('comic sans ms bold')).toBe(1.3936)
  })
  it('symbol faces take the metrics of the copies Word ships, not the unknown fallback', () => {
    expect(lineHeightFactor('Symbol')).toBe(1.2251)
    expect(lineHeightFactor('Wingdings')).toBe(1.1099)
    expect(lineHeightFactor('Wingdings 2')).toBe(1.0542)
    expect(lineHeightFactor('Wingdings 3')).toBe(1.1387)
    expect(lineHeightFactor('Webdings')).toBe(1.0)
    expect(lineHeightFactor('Segoe UI Symbol')).toBe(1.3301)
  })
  it('missing Noto/Source Han JP names: CJK text takes SimSun, Latin keeps the Cambria fallback', () => {
    // Word substitutes per script (probe 2026-08-13): the CJK factor comes
    // from cjkDeclaredLineFactor; Latin under the same name stays off 1.3
    for (const n of [
      'Noto Sans CJK JP',
      'Noto Sans JP',
      'Noto Serif CJK JP',
      'Source Han Sans JP',
    ]) {
      expect(cjkDeclaredLineFactor(n), n).toBe(1.3)
      expect(lineHeightFactor(n), n).toBe(1.172)
    }
  })
  it('a missing Latin name paces as its fontTable altName face', () => {
    setDocFontTable([
      { name: 'Probe Grotesk Text', altName: 'Calibri' },
      { name: 'Probe Grotesk Display', altName: 'Cambria', panose: '020B0604020202020204' },
      { name: 'Probe Grotesk Mono', altName: 'Probe Grotesk Mono' },
    ])
    try {
      expect(lineHeightFactor('Probe Grotesk Text')).toBe(1.2207)
      expect(lineHeightFactor('Probe Grotesk Display')).toBe(1.1724)
      expect(lineHeightFactor('Probe Grotesk Mono')).toBe(1.2207)
    } finally {
      setDocFontTable(null)
    }
  })
  it('a fontTable entry for a missing Noto JP name does not turn its Latin into Calibri', () => {
    setDocFontTable([
      { name: 'Noto Sans JP', panose: '020B0500000000000000' },
      { name: 'Noto Serif CJK JP', panose: '02020500000000000000' },
    ])
    try {
      expect(lineHeightFactor('Noto Sans JP')).toBe(1.172)
      expect(lineHeightFactor('Noto Serif CJK JP')).toBe(1.172)
      expect(cjkDeclaredLineFactor('Noto Sans JP')).toBe(1.3)
    } finally {
      setDocFontTable(null)
    }
  })
})

describe('embedded face line boxes', () => {
  afterEach(() => setEmbeddedLineMetrics([]))

  it('an embedded face supplies its hhea total ahead of the name table', () => {
    expect(lineHeightFactor('Fixture Serif')).toBe(1.1724)
    setEmbeddedLineMetrics([
      { family: 'Fixture Serif', ascent: 0.984, descent: 0.273, lineGap: 0 },
      { family: 'Fixture Serif', ascent: 1.2, descent: 0.4, lineGap: 0.1 },
      { family: 'Calibri', ascent: 0.75, descent: 0.25, lineGap: 0.2207 },
    ])
    expect(lineHeightFactor('Fixture Serif')).toBe(1.257)
    expect(lineHeightFactor('fixture serif')).toBe(1.257)
    // a family Word ships lays out with Word's copy, the embed is ignored
    expect(lineHeightFactor('Calibri')).toBe(1.2207)
    setEmbeddedLineMetrics([])
    expect(lineHeightFactor('Fixture Serif')).toBe(1.1724)
  })

  it('an embedded East Asian face keeps the Word EA factor over its hhea box', () => {
    setEmbeddedLineMetrics([
      { family: '\uB9D1\uC740 \uACE0\uB515', ascent: 1.0781, descent: 0.252, lineGap: 0 },
      { family: 'Malgun Gothic', ascent: 1.0781, descent: 0.252, lineGap: 0 },
      { family: '\uAD74\uB9BC', ascent: 0.859, descent: 0.141, lineGap: 0 },
      { family: 'PMingLiU', ascent: 0.801, descent: 0.199, lineGap: 0.199 },
    ])
    expect(lineHeightFactor('\uB9D1\uC740 \uACE0\uB515')).toBe(1.7291)
    expect(lineHeightFactor('Malgun Gothic')).toBe(1.7291)
    expect(lineHeightFactor('\uAD74\uB9BC')).toBe(1.3)
    expect(lineHeightFactor('PMingLiU')).toBe(1.3)
  })

  it('implausible boxes are ignored', () => {
    setEmbeddedLineMetrics([{ family: 'Broken', ascent: 0, descent: 0, lineGap: 0 }])
    expect(lineHeightFactor('Broken')).toBe(1.1724)
  })
})

describe('computeLineHeight', () => {
  const naturalH = 20 // px, assume the font's natural line height is 20px

  it('auto mode single spacing (240) = natural line height', () => {
    const h = computeLineHeight(naturalH, 'auto', 240, undefined)
    expect(h).toBeCloseTo(naturalH, 2)
  })

  it('auto mode 1.5x (360) = naturalH × 1.5', () => {
    const h = computeLineHeight(naturalH, 'auto', 360, undefined)
    expect(h).toBeCloseTo(naturalH * 1.5, 2)
  })

  it('auto mode 2x (480) = naturalH × 2', () => {
    const h = computeLineHeight(naturalH, 'auto', 480, undefined)
    expect(h).toBeCloseTo(naturalH * 2, 2)
  })

  it('atLeast mode: uses the specified value when it is larger than the natural height', () => {
    const atLeast = 400 // twips = 400/1440*96 ≈ 26.67px
    const atLeastPx = atLeast * TWIPS_TO_PX
    const h = computeLineHeight(naturalH, 'atLeast', atLeast, undefined)
    expect(h).toBeCloseTo(atLeastPx, 1)
    expect(h).toBeGreaterThan(naturalH)
  })

  it('atLeast mode: uses the natural height when the specified value is smaller', () => {
    const atLeast = 200 // twips = 200/1440*96 ≈ 13.33px < 20px
    const h = computeLineHeight(naturalH, 'atLeast', atLeast, undefined)
    expect(h).toBeCloseTo(naturalH, 2)
  })

  it('exact mode: fixed line height (independent of natural height)', () => {
    const exact = 300 // twips = 300/1440*96 = 20px
    const exactPx = exact * TWIPS_TO_PX
    const h = computeLineHeight(naturalH * 2, 'exact', exact, undefined)
    expect(h).toBeCloseTo(exactPx, 1)
  })

  it('no lineRule = default single spacing (returns natural line height)', () => {
    const h = computeLineHeight(naturalH, undefined, undefined, undefined)
    expect(h).toBeCloseTo(naturalH, 2)
  })

  it('docGrid lines mode: single lines snap up to whole linePitch cells', () => {
    const docGrid = { type: 'lines' as const, linePitch: 312 }
    const h = computeLineHeight(20, 'auto', 240, docGrid)
    expect(h).toBeCloseTo(312 * (96 / 1440), 2)
  })

  it('docGrid lines mode: taller lines take more whole cells', () => {
    const docGrid = { type: 'lines' as const, linePitch: 300 }
    const h = computeLineHeight(55, 'auto', 240, docGrid)
    // 300tw = 20px cell; 55px needs 3 cells = 60px
    expect(h).toBeCloseTo(60, 2)
  })

  // Word probe 2026-08-22 (15 cases): the multiple scales the PITCH — the
  // product does not re-snap — floored at the grid-snapped single height
  it('docGrid lines mode: auto multiple = max(mult x pitch, snapped single)', () => {
    const docGrid = { type: 'lines' as const, linePitch: 312 } // 20.8px cell
    // small font: 1.5 x pitch wins and stays un-snapped (probe m150-sz21: 1.5 grids)
    expect(computeLineHeight(18.3, 'auto', 360, docGrid)).toBeCloseTo(31.2, 2)
    // font taller than a cell: the snapped single floor wins (probe m150-sz28: 2 grids)
    expect(computeLineHeight(24.3, 'auto', 360, docGrid)).toBeCloseTo(41.6, 2)
    // triple spacing outgrows the floor again (probe m300-sz28: 3 grids)
    expect(computeLineHeight(24.3, 'auto', 720, docGrid)).toBeCloseTo(62.4, 2)
    // compressed multiple never dips below the snapped single (probe m070-sz21/28)
    expect(computeLineHeight(18.3, 'auto', 168, docGrid)).toBeCloseTo(20.8, 2)
    expect(computeLineHeight(24.3, 'auto', 168, docGrid)).toBeCloseTo(41.6, 2)
  })

  it('docGrid lines mode: exact keeps its value; atLeast floors at the snapped single', () => {
    const docGrid = { type: 'lines' as const, linePitch: 312 }
    expect(computeLineHeight(20, 'exact', 260, docGrid)).toBeCloseTo(260 * (96 / 1440), 2)
    // atLeast 0 is natural height off the grid (Word probe 2026-09-11: Meiryo UI
    // 10pt on a 350-twip grid lays 16.56pt, not the 17.5pt cell)
    expect(computeLineHeight(20, 'atLeast', 0, docGrid)).toBeCloseTo(20, 2)
    // face value above the snapped single stays un-snapped (probe atleast500-sz21: 25pt)
    expect(computeLineHeight(20, 'atLeast', 480, docGrid)).toBeCloseTo(480 * (96 / 1440), 2)
    // snapped single floor applies when the font outgrows the cell (probe atleast500-sz28)
    expect(computeLineHeight(24.3, 'atLeast', 360, docGrid)).toBeCloseTo(41.6, 2)
  })

  it('type=default does no grid rounding', () => {
    const docGrid = { type: 'default' as const, linePitch: 312 }
    const h = computeLineHeight(naturalH, 'auto', 240, docGrid)
    expect(h).toBeCloseTo(naturalH, 2)
  })

  // Word probe (sample 32, 18pt grid, Yu Mincho 1.44): 10.5pt lines take one
  // cell, 13pt lines flip to two — the calibrated flip threshold.
  it('18pt grid: 10.5pt/1.44 snaps to one 18pt cell, 13pt/1.44 to two (Word probe)', () => {
    const docGrid = { type: 'lines' as const, linePitch: 360 } // 18pt = 24px
    const pt = (v: number) => (v * 96) / 72
    expect(computeLineHeight(1.44 * pt(10.5), undefined, undefined, docGrid)).toBeCloseTo(pt(18), 2)
    expect(computeLineHeight(1.44 * pt(13), undefined, undefined, docGrid)).toBeCloseTo(pt(36), 2)
    // no grid: pure factor, unsnapped
    expect(computeLineHeight(1.44 * pt(10.5), undefined, undefined, undefined)).toBeCloseTo(
      1.44 * pt(10.5),
      2,
    )
  })
})

// ─── snapLineToPitch ────────────────────────────────────────────────────────

describe('snapLineToPitch', () => {
  it('ceils to whole cells; zero pitch is identity', () => {
    expect(snapLineToPitch(20.16, 24)).toBe(24)
    expect(snapLineToPitch(24.96, 24)).toBe(48)
    expect(snapLineToPitch(20.16, 0)).toBe(20.16)
  })

  it('ε keeps a needed height marginally past a cell boundary in the lower cell', () => {
    // Word: Yu Mincho 10.5pt on a 302-twip grid = 1 cell though 1.44em = 15.12pt > 15.1pt pitch
    expect(snapLineToPitch(20.16, 20.1333)).toBe(20.1333)
    expect(snapLineToPitch(24.09, 24)).toBe(24)
    expect(snapLineToPitch(24.1, 24)).toBe(48)
  })

  it('cssGridLineExpr mirrors the same formula and ε', () => {
    expect(cssGridLineExpr()).toBe(
      'round(up, calc(var(--doc-line-factor,1.2) * 1em - var(--doc-grid-pitch,0.0001px) * 0.004), var(--doc-grid-pitch,0.0001px))',
    )
  })
})

// ─── snapSpacingToGrid ─────────────────────────────────────────────────────

describe('snapSpacingToGrid', () => {
  it('converts straight to px without a docGrid', () => {
    const px = snapSpacingToGrid(160, undefined)
    expect(px).toBeCloseTo(160 * TWIPS_TO_PX, 2)
  })

  it('type=default does not round', () => {
    const px = snapSpacingToGrid(160, { type: 'default', linePitch: 312 })
    expect(px).toBeCloseTo(160 * TWIPS_TO_PX, 2)
  })

  it('type=lines keeps spacing at face value (Word probe 2026-08-13)', () => {
    expect(snapSpacingToGrid(160, { type: 'lines', linePitch: 312 })).toBeCloseTo(
      160 * TWIPS_TO_PX,
      2,
    )
    expect(snapSpacingToGrid(480, { type: 'lines', linePitch: 312 })).toBeCloseTo(
      480 * TWIPS_TO_PX,
      2,
    )
  })
})

// ─── simulateLines ─────────────────────────────────────────────────────────

describe('simulateLines', () => {
  const metrics = new HeuristicMetrics()
  const defaultSize = 12 // pt
  const defaultFamily = 'Calibri'

  it('empty runs return 1 line', () => {
    const lines = simulateLines([], 200, metrics, defaultSize, defaultFamily)
    expect(lines.length).toBe(1)
  })

  it('short text in a wide container stays on 1 line', () => {
    const runs = [{ text: 'Hello world', sizeHalfPoints: 24 }]
    const lines = simulateLines(runs, 500, metrics, defaultSize, defaultFamily)
    expect(lines.length).toBe(1)
  })

  it('spaces never break the line: a hanging run of spaces keeps the next word when it fits squeezed', () => {
    // Word (prod-sas 047 footer): "left" + 172 spaces + "right" stays on one line,
    // the space run squeezed so the right word ends at the margin
    const spaces = ' '.repeat(172)
    const runs = [{ text: `Lycee Montbareil${spaces}Mme Cariou`, sizeHalfPoints: 21 }]
    const lines = simulateLines(runs, 500, metrics, defaultSize, defaultFamily)
    expect(lines.length).toBe(1)
    // the words alone must fit: a right word wider than the room left after
    // fully squeezing the run still wraps
    const wide = [{ text: `Lycee Montbareil${spaces}${'x'.repeat(60)}`, sizeHalfPoints: 21 }]
    expect(simulateLines(wide, 500, metrics, defaultSize, defaultFamily).length).toBe(2)
    // single inter-word spaces are not squeezable: ordinary text still wraps by word
    const plain = [{ text: 'word '.repeat(20).trim(), sizeHalfPoints: 24 }]
    expect(simulateLines(plain, 100, metrics, defaultSize, defaultFamily).length).toBeGreaterThan(3)
  })

  it('long English paragraph wraps by word', () => {
    // Each word is ~5 chars × 0.52em × 16px ≈ 41.6px; 100px container → ~2 words/line
    const longText = 'word '.repeat(20).trim()
    const runs = [{ text: longText, sizeHalfPoints: 24 }]
    const lines = simulateLines(runs, 100, metrics, defaultSize, defaultFamily)
    expect(lines.length).toBeGreaterThan(3)
    expect(lines.length).toBeLessThan(20)
  })

  it('CJK per-character wrapping: Chinese chars × width ≈ 16px, 60px container → about 4 lines', () => {
    const cjkText = '中国政府工作报告示例文字' // 12 chars
    const runs = [{ text: cjkText, sizeHalfPoints: 24 }] // 16px per char
    const lines = simulateLines(runs, 60, metrics, defaultSize, defaultFamily)
    // 12 chars × 16px / 60px ≈ 3.2 → 4 lines
    expect(lines.length).toBeGreaterThanOrEqual(3)
    expect(lines.length).toBeLessThanOrEqual(5)
  })

  it('newline \\n forces a line break', () => {
    const runs = [{ text: 'line one\nline two\nline three', sizeHalfPoints: 24 }]
    const lines = simulateLines(runs, 500, metrics, defaultSize, defaultFamily)
    expect(lines.length).toBe(3)
  })
})

// ─── SimSun-substitution ・/〜 line lift (Word probe 2026-08-13) ─────────────

describe('ascii-only CJK face (no eastAsia slot)', () => {
  const yahei = { font: '\u5fae\u8f6f\u96c5\u9ed1', fontAscii: '\u5fae\u8f6f\u96c5\u9ed1' }
  it('asciiOnlyCjkFace: ascii-only CJK name yes; eastAsia declared, Latin name or EA-first no', () => {
    expect(asciiOnlyCjkFace(yahei)).toBe(yahei.font)
    expect(asciiOnlyCjkFace({ ...yahei, eastAsiaFont: yahei.font })).toBeNull()
    expect(asciiOnlyCjkFace({ font: 'Calibri', fontAscii: 'Calibri' })).toBeNull()
    expect(asciiOnlyCjkFace({ font: 'SimSun', fontAscii: 'Calibri' })).toBeNull()
  })
  it('nonCjkInkRanges: inked non-CJK stretches, whitespace-only gaps skipped', () => {
    expect(nonCjkInkRanges('\u56e2\u961f 123 \u6210\u5458')).toEqual([{ from: 2, to: 7 }])
    expect(nonCjkInkRanges('\u9677\u5165\u201c\u4e8b\u60c5')).toEqual([{ from: 2, to: 3 }])
    expect(nonCjkInkRanges('\u56e2 \u961f ')).toEqual([])
  })
  it('paraLineFactor: CJK text under an ascii-only YaHei run keeps the document EA var', () => {
    const text = '\u56e2\u961f\u5bb9\u6613'
    const factor = (runs: Run[]) => paraLineFactor(layoutParaOfRuns(runs, text, null))
    expect(factor([{ text, ...yahei }])).toBe('var(--doc-line-factor-cjk,1.7)')
    expect(factor([{ text, ...yahei, eastAsiaFont: yahei.font }])).toBe('1.7157')
  })
})

describe('SimSun-substitution ・/〜 line lift', () => {
  const metrics = new HeuristicMetrics()
  const sizePt = 10.5
  const sizePx = sizePt * (96 / 72)
  const jpRuns = (text: string) => [
    { text, fontFamily: 'Noto Sans JP', sizeHalfPoints: sizePt * 2 },
  ]

  it('simsunGapLineFactor hits JP/SC/TC substitution and SimSun, not KR/YaHei', () => {
    expect(simsunGapLineFactor('Noto Sans JP')).toBe(1.7157)
    expect(simsunGapLineFactor('Noto Sans CJK SC')).toBe(1.7157)
    expect(simsunGapLineFactor('SimSun')).toBe(1.7157)
    expect(simsunGapLineFactor('Batang')).toBeNull()
    expect(simsunGapLineFactor('Noto Sans KR')).toBeNull()
    expect(simsunGapLineFactor('Microsoft YaHei')).toBeNull()
  })

  it('XiaoBiaoSong takes the same gap lift as SimSun (it substitutes SimSun)', () => {
    const xbs = '\u65b9\u6b63\u5c0f\u6807\u5b8b\u7b80\u4f53'
    expect(lineHeightFactor(xbs)).toBe(lineHeightFactor('SimSun'))
    expect(simsunGapLineFactor(xbs)).toBe(simsunGapLineFactor('SimSun'))
    expect(simsunGapLineFactor('FZXiaoBiaoSong-B05S')).toBe(1.7157)
  })

  it('a line with \u30fb lifts to 1.7157 \u00d7 size; a plain line stays at 1.3', () => {
    const [plain] = simulateLines(jpRuns('日本語の本文'), 1000, metrics, sizePt, 'Noto Sans JP')
    const [lifted] = simulateLines(jpRuns('日本・語本文'), 1000, metrics, sizePt, 'Noto Sans JP')
    expect(plain.naturalLineH).toBeCloseTo(sizePx * 1.3, 1)
    expect(lifted.naturalLineH).toBeCloseTo(sizePx * 1.7157, 1)
  })

  it('〜 lifts too; a YaHei-declared run does not change', () => {
    const [lifted] = simulateLines(jpRuns('期間は9時〜17時'), 1000, metrics, sizePt, 'Noto Sans JP')
    expect(lifted.naturalLineH).toBeCloseTo(sizePx * 1.7157, 1)
    const yahei = [{ text: '項目・内容', fontFamily: 'Microsoft YaHei', sizeHalfPoints: 21 }]
    const [unchanged] = simulateLines(yahei, 1000, metrics, sizePt, 'Microsoft YaHei')
    expect(unchanged.naturalLineH).toBeCloseTo(sizePx * 1.7157, 1) // YaHei's own factor, no extra lift
  })

  it('fixed-factor table-cell path keeps its pinned factor', () => {
    const [line] = simulateLines(jpRuns('項目・内容'), 1000, metrics, sizePt, 'Noto Sans JP', 1.0)
    expect(line.naturalLineH).toBeCloseTo(sizePx * 1.0, 1)
  })
})

// ─── computeLineMetrics main entry ─────────────────────────────────────────

describe('computeLineMetrics', () => {
  it('empty paragraph returns 1 line with totalHeight > 0', () => {
    const result = computeLineMetrics({
      runs: [],
      availWidthPx: 400,
      isEmpty: true,
    })
    expect(result.lineCount).toBe(1)
    expect(result.totalHeight).toBeGreaterThan(0)
  })

  it('empty paragraph line height follows its mark run size/font (Word rule)', () => {
    const base = { availWidthPx: 400, isEmpty: true, defaultFontSizePt: 10.5 }
    const def = computeLineMetrics({ ...base, runs: [] })
    expect(def.totalHeight).toBeCloseTo(10.5 * (96 / 72) * 1.2207, 3)
    const sized = computeLineMetrics({ ...base, runs: [{ text: '', sizeHalfPoints: 28 }] })
    expect(sized.totalHeight).toBeCloseTo(14 * (96 / 72) * 1.2207, 3)
    const kr = computeLineMetrics({ ...base, runs: [{ text: ' ', fontFamily: 'Malgun Gothic' }] })
    expect(kr.totalHeight).toBeCloseTo(10.5 * (96 / 72) * 1.7291, 3)
    // unstyled whitespace runs keep the document default
    const plain = computeLineMetrics({ ...base, runs: [{ text: ' ' }] })
    expect(plain.totalHeight).toBeCloseTo(def.totalHeight, 3)
  })

  it('space before/after counts toward totalHeight', () => {
    const result = computeLineMetrics({
      runs: [{ text: 'test', sizeHalfPoints: 24 }],
      availWidthPx: 400,
      spaceBefore: 160, // ~10.7px
      spaceAfter: 200, // ~13.3px
    })
    const spBefore = result.spaceBeforePx
    const spAfter = result.spaceAfterPx
    expect(spBefore).toBeGreaterThan(0)
    expect(spAfter).toBeGreaterThan(0)
    expect(result.totalHeight).toBeCloseTo(
      result.lineHeights.reduce((s, h) => s + h, 0) + spBefore + spAfter,
      2,
    )
  })

  it('docGrid snaps line heights: Chinese official doc linePitch=312 (A4 page, 12pt SimSun)', () => {
    // LO baseline: 12pt SimSun natural (1.7em = 27.2px) exceeds one 20.8px cell,
    // so each line takes two cells before the 1.3 auto multiple applies
    const docGrid = { type: 'lines' as const, linePitch: 312 }
    const input = {
      runs: [{ text: '中华人民共和国', sizeHalfPoints: 24 }], // 12pt
      availWidthPx: 400,
      lineRule: 'auto' as const,
      lineRawTwips: 312,
    }
    const withGrid = computeLineMetrics({ ...input, docGrid })
    const without = computeLineMetrics(input)
    const cell = 312 * (96 / 1440)
    for (const [i, h] of withGrid.lineHeights.entries()) {
      expect(h).toBeCloseTo(
        Math.ceil(without.lineHeights[i] / (312 / 240) / cell - 0.001) * cell * (312 / 240),
        2,
      )
    }
  })

  it('exact line-height mode: total height = lineCount × exactPx + spacing', () => {
    const exactTwips = 360 // 360 twips = 24px
    const exactPx = exactTwips * TWIPS_TO_PX
    const result = computeLineMetrics({
      runs: [{ text: 'one two three', sizeHalfPoints: 24 }],
      availWidthPx: 400,
      lineRule: 'exact',
      lineRawTwips: exactTwips,
    })
    for (const h of result.lineHeights) {
      expect(h).toBeCloseTo(exactPx, 1)
    }
  })

  it('atLeast line-height mode: line height >= the specified value', () => {
    const atLeastTwips = 400
    const atLeastPx = atLeastTwips * TWIPS_TO_PX
    const result = computeLineMetrics({
      runs: [{ text: 'test', sizeHalfPoints: 24 }],
      availWidthPx: 400,
      lineRule: 'atLeast',
      lineRawTwips: atLeastTwips,
    })
    for (const h of result.lineHeights) {
      expect(h).toBeGreaterThanOrEqual(atLeastPx - 0.01)
    }
  })

  it('lineCount matches the length of the line-height array', () => {
    const result = computeLineMetrics({
      runs: [{ text: '这是一段较长的中文内容，需要换行处理' }],
      availWidthPx: 100,
      lineRule: 'auto',
      lineRawTwips: 240,
    })
    expect(result.lineCount).toBe(result.lineHeights.length)
    expect(result.lineCount).toBeGreaterThan(1)
  })
})

// ─── lineTexts (locating the page-start line for in-block page splits) ─────

describe('lineTexts', () => {
  it('CJK per-character wrapping: concatenated line texts restore the original and align with lineHeights', () => {
    const text = '这是一段很长的文字内容用于测试大段落的分页处理行为'
    const result = computeLineMetrics({
      runs: [{ text, sizeHalfPoints: 24 }],
      availWidthPx: 16 * 8, // 8 CJK chars per line
    })
    expect(result.lineTexts.length).toBe(result.lineHeights.length)
    expect(result.lineTexts.join('')).toBe(text)
    expect(result.lineTexts[0]).toBe('这是一段很长的文')
    expect(result.lineTexts[1]).toBe('字内容用于测试大')
  })

  it('English wraps by word: the space at the break is consumed and words are not split', () => {
    const result = computeLineMetrics({
      runs: [{ text: 'aaaa bbbb cccc dddd', sizeHalfPoints: 24 }],
      availWidthPx: 16 * 0.52 * 9, // fits roughly one word + a space
    })
    expect(result.lineTexts.length).toBe(result.lineHeights.length)
    expect(result.lineTexts.join(' ').replace(/\s+/g, ' ')).toBe('aaaa bbbb cccc dddd')
    for (const t of result.lineTexts) expect(t.trim().length).toBeGreaterThan(0)
  })

  it('empty paragraph lineTexts is a single empty string', () => {
    const result = computeLineMetrics({ runs: [], availWidthPx: 400, isEmpty: true })
    expect(result.lineTexts).toEqual([''])
  })
})

// ─── cssLeadTop (glyph shift inside the line box; Word probe 2026-09-23) ───

describe('cssLeadTop', () => {
  it('auto multiples release an inherited fixed-rule override (styles.css derives the shift)', () => {
    expect(cssLeadTop('auto', 360, undefined)).toBe('initial')
    expect(cssLeadTop('auto', 240, 1)).toBe('initial')
    expect(cssLeadTop(undefined, undefined, undefined)).toBeNull()
  })

  it('exact lines take the 0.8 h baseline shift, CSS centre where the face box is unknown', () => {
    expect(cssLeadTop('exact', 480, undefined)).toBe('var(--doc-lead-exact, 0px)')
  })

  it('atLeast lines sit at the bottom of the box: half the slack over the single line plus the single-line leading gap', () => {
    expect(cssLeadTop('atLeast', 480, undefined)).toBe(
      'calc(max(0px, (24.0pt - var(--doc-line-grid, calc(var(--doc-line-factor,1.2) * 1em))) / 2) + var(--doc-lead-gap, 0px))',
    )
    expect(cssLeadTop('atLeast', 0, undefined)).toBe('var(--doc-lead-gap, 0px)')
  })
})

// ─── fontBoxCss (Chromium content box of the strut face; Word probe 2026-09-30) ───

describe('fontBoxCss', () => {
  it('reports the hhea box and skew of the chain head', () => {
    expect(
      fontBoxCss("'Calibri','Carlito GO','Calibri Arabic GO','Noto Sans CJK SC',sans-serif"),
    ).toEqual(['--doc-font-box:1.0000', '--doc-font-skew:0.5000'])
    expect(fontBoxCss("'Times New Roman','SimSun',serif")).toEqual([
      '--doc-font-box:1.1074',
      '--doc-font-skew:0.6748',
    ])
  })

  it('only the chain head counts; an unknown named head resets an inherited box', () => {
    expect(fontBoxCss("'Arial','Times New Roman'")[0]).toBe('--doc-font-box:1.1172')
    expect(fontBoxCss('Georgia, serif')[0]).toBe('--doc-font-box:1.1362')
    // a rejected head must not borrow the box of a fallback member, nor keep the parent's
    const reset = ['--doc-font-box:initial', '--doc-font-skew:initial']
    expect(
      fontBoxCss("'Arial Unicode MS','Liberation Sans','Noto Sans CJK SC',sans-serif"),
    ).toEqual(reset)
    expect(fontBoxCss("'SimSun','Songti SC',serif")).toEqual(reset)
    expect(fontBoxCss("'DM Sans',sans-serif")).toEqual(reset)
  })

  it('a var() head leaves the box to the cascade that resolves the chain', () => {
    expect(fontBoxCss("var(--doc-latin-chain,'Latin Sans GO'),'SimSun',serif")).toEqual([])
    expect(fontBoxCss('')).toEqual([])
  })
})

// ─── cssLineHeight (canvas line height per the document's spacing rules) ───

describe('cssLineHeight', () => {
  it('auto multiple → --doc-line-max in grid docs, unitless factor x multiple otherwise', () => {
    expect(cssLineHeight('auto', 276, 1.15)).toBe(
      'var(--doc-line-max, calc(var(--doc-line-factor,1.2) * 1.15))',
    )
  })

  // unitless numbers inherit by value: a 36pt run in an 11pt paragraph keeps its
  // own line box instead of the paragraph's absolute height (regression sample 33)
  it('auto multiple is unitless outside typed-grid docs (no em/pt to inherit)', () => {
    const lh = cssLineHeight('auto', 276, 1.15)!
    expect(lh).not.toContain('em')
    expect(lh).not.toContain('pt')
  })

  it('derives the multiple from auto twips when lineSpacing is absent', () => {
    expect(cssLineHeight('auto', 360, undefined)).toBe(
      'var(--doc-line-max, calc(var(--doc-line-factor,1.2) * 1.5))',
    )
  })

  it('single spacing resolves the grid var ahead of the unitless factor', () => {
    expect(cssLineHeight('auto', 240, undefined)).toBe(
      'var(--doc-line-grid,var(--doc-line-factor,1.2))',
    )
  })

  it('exact → fixed pt', () => {
    expect(cssLineHeight('exact', 320, undefined)).toBe('16.0pt')
  })

  it('atLeast → max(pt, snapped single with a natural-height fallback)', () => {
    expect(cssLineHeight('atLeast', 360, undefined)).toBe(
      'max(18.0pt, var(--doc-line-grid, calc(var(--doc-line-factor,1.2) * 1em)))',
    )
  })

  it('atLeast line="0" → natural height, never the grid single', () => {
    expect(cssLineHeight('atLeast', 0, undefined)).toBe('calc(var(--doc-line-factor,1.2) * 1em)')
  })

  it('no line spacing settings at all → null (inherit)', () => {
    expect(cssLineHeight(undefined, undefined, undefined)).toBeNull()
  })
})

/** canvas stub for isFontAvailable: listed families measure differently from the generic fallbacks */
async function stubInstalled(families: string[]) {
  stubCanvas(families)
  const keys = new Set(families.map((f) => f.normalize('NFKC').toLowerCase()))
  setFontMetricsProvider(async (family) =>
    keys.has(family)
      ? ({
          unitsPerEm: 1000,
          hheaAscender: 900,
          hheaDescender: -200,
          hheaLineGap: 0,
          xAvgCharWidth: 500,
          codePageRange1: 0x3e0000,
        } as never)
      : null,
  )
  await prefetchFaces(families)
}

function stubCanvas(availableFamilies: string[]) {
  const known = new Set(availableFamilies)
  let width = 50
  const fake = {
    set font(spec: string) {
      const family = /"([^"]+)"/.exec(spec)?.[1]
      width = family !== undefined && known.has(family) ? 100 : 50
    },
    measureText: () => ({ width }),
  }
  vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue(
    fake as unknown as CanvasRenderingContext2D,
  )
}

describe('cssFontFamily', () => {
  it('common Word fonts → metric-compatible fallback + CJK safety net', () => {
    expect(cssFontFamily('Roboto')).toMatch(/^'Roboto','Roboto GO',/)
    expect(cssFontFamily('Roboto Mono')).not.toContain('Roboto GO')
    expect(cssFontFamily('Garamond')).toMatch(/^'Garamond','Garamond GO',.*serif$/)
    expect(cssFontFamily('EB Garamond')).not.toContain('Garamond GO')
    // Word for Mac draws the condensed glyphs but paces them at Calibri-like advances
    // (truth 2026-10-28), so the Carlito route wraps like Word; a size-adjusted condensed
    // alias shrank capitals to lowercase height and wrapped a line short
    setDocFontTable([{ name: 'Bahnschrift Light Condensed', panose: '020B0502040204020203' }])
    try {
      expect(cssFontFamily('Bahnschrift Light Condensed')).toMatch(
        /^'Bahnschrift Light Condensed','Calibri','Carlito GO',/,
      )
      expect(lineHeightFactor('Bahnschrift Light Condensed')).toBe(1.2207)
    } finally {
      setDocFontTable(null)
    }
    expect(cssFontFamily('Calibri')).toBe(
      "'Calibri','Carlito GO','Calibri Arabic GO','Noto Sans CJK SC',sans-serif",
    )
    expect(cssFontFamily('Calibri Light')).toBe(
      "'Calibri Light','Calibri Light GO','Carlito GO','Calibri Arabic GO','Noto Sans CJK SC',sans-serif",
    )
    expect(cssFontFamily('Times New Roman')).toBe(
      "'Times New Roman','Liberation Serif','GenOffice Box Drawing','Noto Serif CJK SC',serif",
    )
    expect(cssFontFamily('宋体')).toBe(
      "'\u5b8b\u4f53','GenOffice SimSun Latin','GenOffice Songti SC','STSong','SimSun','Noto Serif CJK SC',serif",
    )
  })

  it('Simplified-Chinese office fonts map to real macOS/Windows families', () => {
    // the corpus declares it with altName FangSong, which Word follows
    setDocFontTable([{ name: '\u4eff\u5b8b_GB2312', altName: '\u4eff\u5b8b' }])
    expect(cssFontFamily('仿宋_GB2312')).toBe(
      "'\u4eff\u5b8b_GB2312','\u4eff\u5b8b','STFangsong','FangSong','Noto Serif CJK SC',serif",
    )
    setDocFontTable([])
    // Word for Mac substitutes KaiTi GB2312 and FZ XiaoBiaoSong with Microsoft
    // YaHei wholesale (probe 2026-08-23) — not a Kai/Song face
    // DFKai-SB is missing on Word for Mac: Microsoft YaHei wholesale, with the
    // Latin alias for YaHei's digit widths
    expect(cssFontFamily('\u6a19\u6977\u9ad4')).toBe(
      "'\u6a19\u6977\u9ad4','Microsoft YaHei','GenOffice YaHei Latin','PingFang SC','Noto Sans CJK SC',sans-serif",
    )
    expect(cssFontFamily('DFKai-SB')).toBe(
      "'DFKai-SB','Microsoft YaHei','GenOffice YaHei Latin','PingFang SC','Noto Sans CJK SC',sans-serif",
    )
    expect(lineHeightFactor('DFKai-SB')).toBe(1.7157)
    expect(cssFontFamily('楷体_GB2312')).toBe(
      "'楷体_GB2312','Microsoft YaHei','PingFang SC','Noto Sans CJK SC',sans-serif",
    )
    expect(cssFontFamily('楷体')).toBe(
      "'楷体','STKaiti','Kaiti SC','KaiTi','Noto Serif CJK SC',serif",
    )
    expect(cssFontFamily('黑体')).toBe(
      "'黑体','Heiti SC','STHeiti','SimHei','PingFang SC','Noto Sans CJK SC',sans-serif",
    )
    // FZ XiaoBiaoSong substitutes SimSun on Word for Mac (probe 2026-09-30)
    expect(cssFontFamily('\u65b9\u6b63\u5c0f\u6807\u5b8b_GBK')).toBe(
      `'\u65b9\u6b63\u5c0f\u6807\u5b8b_GBK','KR Theme Latin GO',${SIMSUN},${KOTAIL},serif`,
    )
    expect(cssFontFamily('\u65b9\u6b63\u5c0f\u6807\u5b8b\u7b80\u4f53')).not.toContain(
      "'Microsoft YaHei'",
    )
    expect(lineHeightFactor('\u65b9\u6b63\u5c0f\u6807\u5b8b\u7b80\u4f53')).toBe(1.3)
    expect(lineHeightFactor('\u9ed1\u4f53')).toBe(1.3)
    expect(cssFontFamily('华文中宋')).toBe(
      "'华文中宋','STZhongsong','Songti SC','STSong','SimSun','Noto Serif CJK SC',serif",
    )
    expect(cssFontFamily('等线')).toBe(
      "'\u7b49\u7ebf','DengXian GO','DengXian','PingFang SC','Microsoft YaHei','Noto Sans CJK SC',sans-serif",
    )
  })

  it('a Latin name without a fontTable entry draws Cambria (probe 2026-10-22)', () => {
    for (const f of ['SomeCustomFont', 'Quokka Serif Custom']) {
      expect(cssFontFamily(f)).toBe(
        `'${f}','Cambria','Caladea','Cambria Cyrillic GO','GenOffice Box Drawing','Noto Serif CJK SC',serif`,
      )
    }
  })

  it('a CSS generic keyword used as a font name is a missing name: Cambria, the keyword never leads', () => {
    // an HTML export declaring system-ui on every run: Word prints Cambria, Chromium would draw the platform UI face
    for (const f of ['system-ui', 'sans-serif', 'cursive']) {
      expect(cssFontFamily(f)).toBe(
        "'Cambria','Caladea','Cambria Cyrillic GO','GenOffice Box Drawing','Noto Serif CJK SC',serif",
      )
      expect(lineHeightFactor(f)).toBe(1.1724)
    }
  })

  it('Kristen ITC (M365 cloud script face) draws its advance-matched alias at the cloud hhea', () => {
    setDocFontTable([
      { name: 'Kristen ITC', panose: '03050502040202030202', charset: '00', family: 'script' },
    ])
    expect(cssFontFamily('Kristen ITC')).toBe(
      "'Kristen ITC','Kristen ITC GO','Noto Sans CJK SC',sans-serif",
    )
    expect(lineHeightFactor('Kristen ITC')).toBeCloseTo(1.36, 2)
  })

  it('an unknown Han-named family draws SimSun, its Latin the Cambria substitute', () => {
    expect(cssFontFamily('\u534e\u5eb7\u5a03\u5a03\u4f53')).toBe(
      `'\u534e\u5eb7\u5a03\u5a03\u4f53','KR Theme Latin GO',${SIMSUN},${KOTAIL},serif`,
    )
  })

  it('monospace families map to a mono chain (Menlo first on macOS)', () => {
    // Consolas is Office-only: the size-adjusted alias stands in behind a real local copy
    expect(cssFontFamily('Consolas')).toBe("'Consolas','Consolas GO','Noto Sans CJK SC',monospace")
    expect(cssFontFamily('Courier New')).toBe(
      "'Courier New','Menlo','Liberation Mono','Noto Sans CJK SC',monospace",
    )
    for (const f of ['Menlo', 'Monaco']) expect(cssFontFamily(f)).toMatch(/,monospace$/)
    // a mono name Word lacks draws its Calibri/Cambria substitute, proportional
    expect(cssFontFamily('Cascadia Code')).toMatch(/^'Cascadia Code','Cambria',/)
  })

  it('mono css chain resolves the Consolas line factor, not Courier fallback', () => {
    expect(lineHeightFactor("'Consolas','Menlo','Courier New','Liberation Mono'")).toBe(1.1709)
  })

  it('Japanese fonts → same-script fallback chain, never falls back to Simplified Chinese', () => {
    expect(cssFontFamily('游ゴシック')).toBe(
      "'游ゴシック','Yu Gothic GO','Yu Gothic Sans GO','Yu Gothic','GenOffice Hiragino Sans','Meiryo','Noto Sans JP','GenOffice Sans KR',sans-serif",
    )
    expect(cssFontFamily('ＭＳ Ｐ明朝')).toBe(
      "'\uff2d\uff33 \uff30\u660e\u671d','MS PMincho GO','MS PMincho JA GO','Yu Mincho','GenOffice Hiragino Mincho','GenOffice MS Mincho','Noto Serif JP','GenOffice Batang','GenOffice Serif KR',serif",
    )
    expect(cssFontFamily('Meiryo')).toContain("'GenOffice Hiragino Sans'")
    expect(cssFontFamily('Meiryo')).not.toContain('CJK SC')
  })

  describe('BIZ UD faces (Word for Mac substitutes missing UDP cuts with Yu Gothic)', () => {
    afterEach(() => vi.restoreAllMocks())

    it('missing BIZ UDP names take the JA sans chain and the Yu Gothic factor, even the Mincho cut', () => {
      for (const name of ['BIZ UDPゴシック', 'BIZ UDPGothic', 'BIZ UDP明朝 Medium']) {
        expect(cssFontFamily(name)).toBe(
          `'${name}','Yu Gothic','Yu Gothic GO','Yu Gothic Sans GO','GenOffice Hiragino Sans','Meiryo','Noto Sans JP','GenOffice Sans KR',sans-serif`,
        )
        expect(lineHeightFactor(name)).toBe(1.4327)
        expect(isCjkFontName(name)).toBe(true)
      }
    })

    it('a canvas-visible BIZ UD face still follows the font index (no entry: Yu Gothic)', () => {
      stubCanvas(['BIZ UDGothic', 'BIZ UDMincho'])
      expect(lineHeightFactor('BIZ UDGothic')).toBe(1.4327)
      expect(cssFontFamily('BIZ UDMincho')).toMatch(/'Yu Gothic GO'.*,sans-serif$/)
    })
  })

  describe('HG faces (Word for Mac ships four cuts, substitutes the rest with Yu Gothic)', () => {
    afterEach(() => vi.restoreAllMocks())
    const kyokasho = 'HG\u6559\u79d1\u66f8\u4f53'
    const minchoB = 'HG\u660e\u671dB'
    const popTai = 'HGP\u5275\u82f1\u89d2\uff8e\uff9f\uff6f\uff8c\uff9f\u4f53'
    const gothicM = 'HG\uff7a\uff9e\uff7c\uff6f\uff78M'
    const hiraginoKakuGo = '\u30d2\u30e9\u30ae\u30ce\u89d2\u30b4 Pro W3'
    const maruGothic = 'HG\u4e38\uff7a\uff9e\uff7c\uff6f\uff78M-PRO'
    const minchoE = 'HG\u660e\u671dE'

    it('missing non-shipped names take the JA sans chain and the Yu Gothic factor, even the Mincho cut', () => {
      for (const name of [kyokasho, minchoB, popTai, gothicM, hiraginoKakuGo]) {
        expect(lineHeightFactor(name)).toBe(1.4327)
        expect(cssFontFamily(name)).toBe(
          `'${name}','Yu Gothic','Yu Gothic GO','Yu Gothic Sans GO','GenOffice Hiragino Sans','Meiryo','Noto Sans JP','GenOffice Sans KR',sans-serif`,
        )
        expect(isCjkFontName(name)).toBe(true)
      }
    })

    it('the shipped cuts keep the MS-class pitch and their own classification', () => {
      expect(lineHeightFactor(maruGothic)).toBe(1.3)
      expect(lineHeightFactor(minchoE)).toBe(1.3)
      // half-width spelling of the shipped Gothic E cut
      expect(lineHeightFactor('HG\uff7a\uff9e\uff7c\uff6f\uff78E')).toBe(1.3)
      expect(cssFontFamily(minchoE)).toMatch(/,serif$/)
    })

    it('a canvas-visible HG face still follows the font index (no entry: Yu Gothic)', () => {
      const installed = 'HGS\u6559\u79d1\u66f8\u4f53'
      stubCanvas([installed])
      expect(lineHeightFactor(installed)).toBe(1.4327)
    })

    it('the line simulator applies the Yu Gothic factor to half-width spellings too', () => {
      const metrics = new HeuristicMetrics()
      const runs = [{ text: '\u6587\u5b57', sizeHalfPoints: 20 }]
      const [halfWidth] = simulateLines(runs, 500, metrics, 10, gothicM)
      const [fullWidth] = simulateLines(runs, 500, metrics, 10, kyokasho)
      expect(halfWidth.naturalLineH).toBeCloseTo(fullWidth.naturalLineH, 5)
      expect(halfWidth.naturalLineH).toBeGreaterThan(
        simulateLines(runs, 500, metrics, 10, maruGothic)[0].naturalLineH,
      )
    })
  })

  it('Meiryo (UI) leads with the range-limited metric aliases ahead of the JP sans chain', () => {
    expect(cssFontFamily('Meiryo UI')).toBe(
      "'Meiryo UI','Meiryo UI GO','Yu Gothic','GenOffice Hiragino Sans','Meiryo','Noto Sans JP','GenOffice Sans KR',sans-serif",
    )
    expect(cssFontFamily('メイリオ')).toBe(
      "'メイリオ','Meiryo GO','Yu Gothic','GenOffice Hiragino Sans','Meiryo','Noto Sans JP','GenOffice Sans KR',sans-serif",
    )
    expect(cssFontFamily('Meiryo')).toContain("'Meiryo GO'")
    // localized UI spelling still selects the UI cut; no face carries that
    // name, so the kana-lettered missing name meters as SimSun
    expect(cssFontFamily('メイリオ UI')).toContain("'SimSun'")
    expect(lineHeightFactor('\u30e1\u30a4\u30ea\u30aa UI')).toBe(1.3)
    // dual-slot runs keep the alias behind the Latin head so kana still reach it
    expect(cssDualFontFamily('Calibri', 'Meiryo UI')).toContain("'Meiryo UI GO'")
  })

  it('MS Gothic family leads with its Word-metric alias (fonts.css), fullwidth names included', () => {
    expect(cssFontFamily('ＭＳ ゴシック')).toBe(
      "'ＭＳ ゴシック','MS Gothic GO','Yu Gothic','GenOffice Hiragino Sans','Meiryo','Noto Sans JP','GenOffice Sans KR',sans-serif",
    )
    expect(cssFontFamily('MS Gothic')).toContain("'MS Gothic GO'")
    expect(cssFontFamily('ＭＳ Ｐゴシック')).toContain(
      "'ＭＳ Ｐゴシック','MS PGothic GO','MS PGothic JA GO','Yu Gothic'",
    )
    expect(cssFontFamily('MS PGothic')).toContain("'MS PGothic GO','MS PGothic JA GO'")
    expect(cssFontFamily('MS UI Gothic')).toContain("'MS UI Gothic GO','MS UI Gothic JA GO'")
    // the Latin aliases survive the dual-slot Latin head; the kana aliases must
    // not, or they would take the kana from the eastAsia face
    expect(cssDualFontFamily('ＭＳ ゴシック', '游明朝')).toContain("'MS Gothic GO'")
    const dual = cssDualFontFamily('MS PGothic', '游明朝')
    expect(dual).toContain("'MS PGothic','MS PGothic GO','Yu Gothic'")
    expect(dual).not.toContain('JA GO')
    expect(cssDualFontFamily('MS UI Gothic', 'Meiryo')).not.toContain('JA GO')
    // the JA chains' hangul tail stays out of the Latin head: hangul of a dual-slot run is the eastAsia face's
    const jaKo = cssDualFontFamily('MS Mincho', 'Malgun Gothic')
    expect(jaKo.indexOf("'Malgun Gothic'")).toBeLessThan(jaKo.indexOf("'GenOffice Sans KR'"))
    expect(jaKo).not.toContain("'GenOffice Batang'")
    // a Korean ascii face keeps its bundled stand-ins in the inherited Latin chain
    expect(docLatinChainCss('Malgun Gothic')).toContain("'GenOffice Sans KR'")
    // a declared Noto JP head keeps its own substitute chain, only the KR tail goes
    const notoJp = docLatinChainCss('Noto Sans JP')
    expect(notoJp).toContain("'KR Theme Latin GO'")
    expect(notoJp).not.toContain("'GenOffice Sans KR'")
    expect(docLatinChainCss('MS PGothic')).not.toContain('JA GO')
    // Berlin Sans FB Demi rides its bold alias; the regular cut is unprobed
    expect(cssFontFamily('Berlin Sans FB Demi')).toContain("'Berlin Sans FB GO'")
    expect(cssFontFamily('Berlin Sans FB')).not.toContain("'Berlin Sans FB GO'")
    // MS Mincho shares the fixed-pitch Latin alias; MS PMincho has its own proportional pair
    expect(cssFontFamily('ＭＳ ゴシック 太字')).not.toContain("'MS Gothic GO'")
    expect(cssFontFamily('MS Mincho')).toMatch(/^'MS Mincho','MS Mincho GO',/)
    expect(cssFontFamily('\uFF2D\uFF33 \u660E\u671D')).toContain("'MS Mincho GO'")
    expect(cssFontFamily('MS PMincho')).toMatch(/^'MS PMincho','MS PMincho GO','MS PMincho JA GO',/)
    expect(cssFontFamily('\uFF2D\uFF33 \uFF30\u660E\u671D')).toContain("'MS PMincho JA GO'")
    expect(docLatinChainCss('MS PMincho')).not.toContain('JA GO')
    expect(monospaceAdvanceEm("'MS PMincho','MS PMincho GO'")).toBeNull()
    expect(monospaceAdvanceEm("'ＭＳ ゴシック','MS Gothic GO'")).toBe(0.5)
    expect(monospaceAdvanceEm("'MS Mincho','MS Mincho GO'")).toBe(0.5)
    expect(monospaceAdvanceEm("'MS PGothic'")).toBeNull()
  })

  it('missing Yu Mincho/Gothic declares take the Latin advance aliases ahead of the JA chain', () => {
    expect(cssFontFamily('\u6e38\u660e\u671d')).toMatch(
      /^'\u6e38\u660e\u671d','Yu Mincho GO','Yu Mincho Serif GO','Yu Mincho',/,
    )
    expect(cssFontFamily('Yu Mincho')).toMatch(/^'Yu Mincho','Yu Mincho GO','Yu Mincho Serif GO',/)
    expect(cssFontFamily('Yu Mincho Demibold')).toContain("'Yu Mincho GO'")
    expect(cssFontFamily('\u6e38\u660e\u671d Light')).toMatch(
      /^'[^']+','Yu Mincho Light GO','Yu Mincho Serif GO',/,
    )
    expect(cssFontFamily('Yu Gothic')).toMatch(/^'Yu Gothic','Yu Gothic GO','Yu Gothic Sans GO',/)
    expect(cssFontFamily('\u6e38\u30b4\u30b7\u30c3\u30af Light')).toContain("'Yu Gothic Light GO'")
    expect(cssFontFamily('Yu Gothic UI')).not.toContain(' GO')
    expect(cssFontFamily('\uFF2D\uFF33 \uFF30\u660E\u671D')).not.toContain('Yu Mincho GO')
  })

  describe('SC-variant declares (Word substitutes missing East Asian fonts with a serif)', () => {
    afterEach(() => vi.restoreAllMocks())

    it('missing SC sans routes to the SimSun-class serif chain', () => {
      expect(cssFontFamily('Noto Sans SC')).toBe(
        `'Noto Sans SC','KR Theme Latin GO',${SIMSUN},${KOTAIL},serif`,
      )
    })

    it('bundled subset faces count as missing and never lead the chain', () => {
      for (const f of ['Noto Sans CJK SC', 'Noto Serif CJK SC']) {
        expect(cssFontFamily(f)).toBe(`'KR Theme Latin GO',${SIMSUN},${KOTAIL},serif`)
      }
    })

    it('true SC serif declares keep their name at the head', () => {
      expect(cssFontFamily('Noto Serif SC')).toBe(
        `'Noto Serif SC','KR Theme Latin GO',${SIMSUN},${KOTAIL},serif`,
      )
    })

    it('locally installed SC sans keeps the declared name and a sans chain', async () => {
      await stubInstalled(['Source Han Sans CN'])
      expect(cssFontFamily('Source Han Sans CN')).toBe(
        "'Source Han Sans CN','PingFang SC','Microsoft YaHei','Noto Sans CJK SC',sans-serif",
      )
    })

    it('jp/kr/tc variants keep their same-script substitution', () => {
      // every missing regional name draws SimSun (probe 2026-10-22), KR ones Batang
      expect(cssFontFamily('Noto Sans CJK JP')).toBe(
        `'Noto Sans CJK JP','KR Theme Latin GO',${SIMSUN},${KOTAIL},serif`,
      )
      expect(cssFontFamily('Source Han Sans K')).toBe(
        `'Source Han Sans K','KR Theme Latin GO','Batang',${KO_SERIF},serif`,
      )
      expect(cssFontFamily('Noto Sans CJK TC')).toBe(
        `'Noto Sans CJK TC','KR Theme Latin GO',${SIMSUN},${KOTAIL},serif`,
      )
    })

    it('missing non-KR variants end in the 1em hangul faces Word substitutes (Batang), installed ones do not', async () => {
      // Word probe 2026-09-06: hangul in a missing Noto Sans CJK SC/JP/KR run is
      // Batang for every w:lang; the SC/TC/JP chains alone would drop hangul on
      // the system sans (0.865em) and wrap a 3-line Korean cell in 2 (sample 027)
      expect(cssFontFamily('Noto Sans CJK SC')).toMatch(
        /'GenOffice Batang','GenOffice Serif KR',serif$/,
      )
      expect(cssDualFontFamily('Calibri', 'Noto Sans CJK SC')).toMatch(
        /'GenOffice Serif KR',serif$/,
      )
      await stubInstalled(['Source Han Sans CN'])
      expect(cssFontFamily('Source Han Sans CN')).not.toContain('GenOffice Serif KR')
    })
  })

  it('Korean/Traditional Chinese fonts → same-script fallback chain', () => {
    expect(cssFontFamily('맑은 고딕')).toBe(
      "'맑은 고딕','Malgun Gothic','GenOffice Sans KR','Noto Sans CJK GO','PingFang TC','Apple SD Gothic Neo','Noto Sans KR',sans-serif",
    )
    expect(cssFontFamily('Batang')).toBe(
      "'Batang','GenOffice Batang','GenOffice Serif KR','GenOffice Myungjo','Noto Serif KR',serif",
    )
    expect(cssFontFamily('微軟正黑體')).toBe(
      "'微軟正黑體','Microsoft JhengHei','PingFang TC','GenOffice Heiti TC','Noto Sans TC',sans-serif",
    )
    expect(cssFontFamily('新細明體')).toBe(
      "'\u65b0\u7d30\u660e\u9ad4','PMingLiU GO','GenOffice MingLiU','GenOffice Fullwidth TC','GenOffice Songti TC','Songti TC','Noto Serif TC',serif",
    )
  })

  describe('KR chains (M3 probe: theme Latin head, downloadable source face)', () => {
    afterEach(() => vi.restoreAllMocks())

    it('missing KR variant gets the theme Latin head ahead of the Batang chain', () => {
      expect(cssFontFamily('Noto Sans CJK KR')).toBe(
        `'Noto Sans CJK KR','KR Theme Latin GO','Batang',${KO_SERIF},serif`,
      )
    })

    it('installed KR variant keeps its chain without the theme Latin head', async () => {
      await stubInstalled(['Noto Serif CJK KR'])
      expect(cssFontFamily('Noto Serif CJK KR')).toBe(
        "'Noto Serif CJK KR','GenOffice Batang','GenOffice Serif KR','GenOffice Myungjo','Noto Serif KR',serif",
      )
    })

    it('Malgun/Batang declares keep their Latin-normalized subsets (no theme head)', () => {
      expect(cssFontFamily('Malgun Gothic')).not.toContain("'KR Theme Latin GO'")
      expect(cssFontFamily('Batang')).not.toContain("'KR Theme Latin GO'")
    })

    it('the matching source family leads the bundled real-metric face', () => {
      stubCanvas(['NanumGothic'])
      expect(cssFontFamily('NanumGothic')).toBe(
        "'NanumGothic','GenOffice Gothic KR','Malgun Gothic','GenOffice Sans KR','Noto Sans CJK GO','PingFang TC','Apple SD Gothic Neo','Noto Sans KR',sans-serif",
      )
    })

    it('the localized source name takes the bundled face when missing', () => {
      expect(cssFontFamily('나눔고딕')).toBe(
        "'나눔고딕','GenOffice Gothic KR','Malgun Gothic','GenOffice Sans KR','Noto Sans CJK GO','PingFang TC','Apple SD Gothic Neo','Noto Sans KR',sans-serif",
      )
    })

    it('other source-vendor families keep the Batang-normalized serif chain', () => {
      expect(cssFontFamily('NanumBarunGothic')).toBe(
        `'NanumBarunGothic','Batang',${KO_SERIF},serif`,
      )
    })

    it('Nirmala UI leads the bundled Nirmala-metric Bengali face at its hhea pitch', () => {
      expect(cssFontFamily('Nirmala UI')).toBe(
        "'Nirmala UI','GenOffice Bengali','Kohinoor Bangla','Bangla Sangam MN',sans-serif",
      )
      expect(lineHeightFactor('Nirmala UI')).toBe(1.3301)
    })

    it('Helvetica Neue renders real at its hhea total (probe 2026-10-22)', () => {
      expect(lineHeightFactor('Helvetica Neue')).toBe(1.193)
    })

    it('Latha leads the bundled Latha-metric face; other Tamil names lay out as Vijaya', () => {
      expect(cssFontFamily('Latha')).toBe(
        "'Latha','GenOffice Tamil','InaiMathi','Tamil MN','Tamil Sangam MN',sans-serif",
      )
      expect(lineHeightFactor('Latha')).toBe(1.6602)
      // Word for Mac renders Vijaya and missing Tamil names with cloud-font
      // Vijaya at 1.00 (probe 2026-09-30); InaiMathi matches its advances
      for (const f of ['Noto Sans Tamil', 'Vijaya', 'TAU-Marutham']) {
        expect(cssFontFamily(f)).toBe(
          f === 'Vijaya'
            ? "'Vijaya','InaiMathi','Tamil Sangam MN','Tamil MN',sans-serif"
            : `'${f}','Vijaya','InaiMathi','Tamil Sangam MN','Tamil MN',sans-serif`,
        )
        expect(lineHeightFactor(f)).toBe(1.0068)
      }
    })
  })
})

describe('document fontTable substitution hints', () => {
  afterEach(() => {
    setDocFontTable(null)
    vi.restoreAllMocks()
  })

  it('a missing Hangul-charset face substitutes Malgun unless its family is roman (probe 2026-10-20)', () => {
    setDocFontTable([
      {
        name: '\ud568\ucd08\ub86c\ubc14\ud0d5',
        panose: '02030604000101010101',
        charset: '81',
        family: 'modern',
      },
      { name: 'Squirrel Serif Probe', charset: '81', family: 'auto' },
      { name: 'Squirrel Roman Probe', charset: '81', family: 'roman' },
      {
        name: '\ub2e4\ub78c\uc950\uc11c\uccb4',
        panose: '020B0604000101010101',
        charset: '81',
        family: 'roman',
      },
      {
        name: '\ub2e4\ub78c\uc950\uc11c\uccb42',
        panose: '02030604000101010101',
        charset: '00',
        family: 'modern',
      },
    ])
    // HCR Batang: serif PANOSE and a Korean serif name, still Malgun for hangul and Latin
    expect(krLineFactor('\ud568\ucd08\ub86c\ubc14\ud0d5')).toBe(1.7291)
    expect(lineHeightFactor('\ud568\ucd08\ub86c\ubc14\ud0d5')).toBe(1.7291)
    expect(cssFontFamily('\ud568\ucd08\ub86c\ubc14\ud0d5')).toBe(
      "'\ud568\ucd08\ub86c\ubc14\ud0d5','Malgun Gothic','GenOffice Sans KR','Noto Sans CJK GO','PingFang TC','Apple SD Gothic Neo','Noto Sans KR',sans-serif",
    )
    // Latin-named entry without PANOSE: charset alone decides
    expect(krLineFactor('Squirrel Serif Probe')).toBe(1.7291)
    expect(lineHeightFactor('Squirrel Serif Probe')).toBe(1.7291)
    expect(cssFontFamily('Squirrel Serif Probe')).toContain("'Malgun Gothic'")
    // Latin-named roman entry: Batang geometry for the Latin run and chain alike
    expect(krLineFactor('Squirrel Roman Probe')).toBe(1.3)
    expect(lineHeightFactor('Squirrel Roman Probe')).toBe(1.3)
    expect(cssFontFamily('Squirrel Roman Probe')).toBe(
      "'Squirrel Roman Probe','Batang','GenOffice Batang','GenOffice Serif KR','GenOffice Myungjo','Noto Serif KR',serif",
    )
    // family roman wins over a sans PANOSE
    expect(krLineFactor('\ub2e4\ub78c\uc950\uc11c\uccb4')).toBe(1.3)
    expect(cssFontFamily('\ub2e4\ub78c\uc950\uc11c\uccb4')).toContain("'GenOffice Batang'")
    // no Hangul charset: Batang-ward as before
    expect(krLineFactor('\ub2e4\ub78c\uc950\uc11c\uccb42')).toBe(1.3)
  })

  it('an installed Latin-named charset-81 face lays out for real at hhea x 1.3 (corpus 2026-11-03)', async () => {
    const table = [{ name: 'Pretendard', charset: '81', family: 'auto' }]
    setDocFontTable(table)
    expect(lineHeightFactor('Pretendard')).toBe(1.7291)
    expect(isEaLayoutFace('Pretendard')).toBe(false)
    stubCanvas(['Pretendard'])
    setFontMetricsProvider(async (family) =>
      family === 'pretendard'
        ? ({
            unitsPerEm: 2048,
            hheaAscender: 1950,
            hheaDescender: -494,
            hheaLineGap: 0,
            xAvgCharWidth: 1100,
            codePageRange1: 0x2008019f,
          } as never)
        : null,
    )
    await prefetchFaces(['Pretendard'])
    setDocFontTable(table)
    expect(krCharsetRoute('Pretendard')).toBeNull()
    expect(isEaLayoutFace('Pretendard')).toBe(true)
    expect(lineHeightFactor('Pretendard')).toBe(1.5514)
    expect(krLineFactor('Pretendard')).toBe(1.5514)
  })

  it('MS Reference Sans Serif takes Verdana metrics and the local() alias', () => {
    expect(lineHeightFactor('MS Reference Sans Serif')).toBe(1.2153)
    expect(cssFontFamily('MS Reference Sans Serif')).toBe(
      "'MS Reference Sans Serif','MS Reference Sans Serif GO','Verdana','Noto Sans CJK SC',sans-serif",
    )
  })

  it('Merriweather keeps the serif class through the Georgia alias', () => {
    expect(cssFontFamily('Merriweather')).toBe(
      "'Merriweather','Merriweather GO','Georgia','GenOffice Box Drawing','Noto Serif CJK SC',serif",
    )
  })

  it('a hangul-named face whose altName is Batang lays out as Batang even when installed', () => {
    // Word for Mac ignores the installed Nanum Myeongjo behind its Korean name
    // (corpus 2026-09-24: Batang spans, 15.1pt @10pt x 1.15 for our 17.2)
    setDocFontTable([{ name: '\ub098\ub214\uba85\uc870', altName: '\ubc14\ud0d5' }])
    stubCanvas(['\ub098\ub214\uba85\uc870', 'NanumMyeongjo'])
    expect(lineHeightFactor('\ub098\ub214\uba85\uc870')).toBe(1.3)
    // spaces keep the Batang subset's 0.333em; hangul-context ones widen
    // through .doc-balanced-space, not the chain
    expect(cssFontFamily('\ub098\ub214\uba85\uc870')).toBe(`'\ubc14\ud0d5',${KO_SERIF},serif`)
    // the Latin name keeps the real face (OS asset hhea 1.1504 x 1.3)
    expect(lineHeightFactor('NanumMyeongjo')).toBe(1.4955)
    expect(cssFontFamily('NanumMyeongjo')).toContain("'NanumMyeongjo'")
  })

  it('missing hangul-named face with a sans PANOSE stays Batang, its Latin Calibri (probe 2026-10-22)', () => {
    setDocFontTable([{ name: '원신한 Light', panose: '020B0303000000000000' }])
    expect(cssFontFamily('원신한 Light')).toBe(
      `'원신한 Light','Carlito GO','Batang',${KO_SERIF},serif`,
    )
    expect(krLineFactor('\uc6d0\uc2e0\ud55c Light')).toBe(1.3)
    expect(cjkDeclaredLineFactor('\uc6d0\uc2e0\ud55c Light')).toBe(1.3)
    expect(latinLineFactor('\uc6d0\uc2e0\ud55c Light')).toBe(1.2207)
    expect(isCjkFontName('원신한 Light')).toBe(true)
  })

  it('an altName on a CJK-named missing face drives the Latin slot metrics, not only its chain', () => {
    // Han names without any Latin family token: knownLineFactor has nothing to say
    const hanSerif = '\u67d0\u67d0\u5b8b\u4f53\u63a2\u9488'
    const hanSans = '\u5f20\u4e09\u4f53'
    const hangul = '\ud55c\uae00\ud504\ub85c\ube0c'
    setDocFontTable([
      { name: hangul, altName: 'Arial' },
      { name: hanSerif, altName: 'Times New Roman' },
      { name: hanSans, altName: 'Arial' },
    ])
    expect(isCjkNamedFont(hanSans)).toBe(true)
    for (const [name, target] of [
      [hangul, 'Arial'],
      [hanSerif, 'Times New Roman'],
      [hanSans, 'Arial'],
    ]) {
      expect(cssFontFamily(name)).toContain(`'${target}'`)
      expect(latinLineFactor(name)).toBe(lineHeightFactor(target))
      expect(latinAutospaceGapEm(name)).toBe(latinAutospaceGapEm(target))
    }
    expect(latinLineFactor(hanSerif)).toBe(1.1499)
    expect(latinAutospaceGapEm(hanSerif)).not.toBe(latinAutospaceGapEm(hanSans))
    setDocFontTable(null)
  })

  it('serif / all-zero / absent PANOSE keeps the Batang-ward default', () => {
    setDocFontTable([
      { name: '가온글꼴', panose: '02020603000000000000' },
      { name: '나래글꼴', panose: '00000000000000000000' },
    ])
    expect(cssFontFamily('가온글꼴')).toContain("'GenOffice Batang'")
    expect(krLineFactor('\uac00\uc628\uae00\uaf34')).toBe(1.3)
    expect(cssFontFamily('나래글꼴')).toContain("'GenOffice Batang'")
    expect(krLineFactor('\ub098\ub798\uae00\uaf34')).toBe(1.3)
    expect(krLineFactor('\ub2e4\uc19c\uae00\uaf34')).toBe(1.3)
    expect(cjkDeclaredLineFactor('\ub2e4\uc19c\uae00\uaf34')).toBe(1.3)
  })

  it('a missing Latin name with a fontTable entry substitutes Calibri, w:family roman Cambria (probes 2026-10-22, 2026-11-08)', () => {
    setDocFontTable([
      { name: 'Mont', panose: '00000700000000000000', charset: 'CC', family: 'auto' },
      { name: 'Quokka Probe B' },
      { name: 'Quokka Probe C', panose: '02030604000101010101', charset: '00', family: 'roman' },
      { name: 'Quokka Probe D', panose: '020B0604000101010101', charset: '00', family: 'swiss' },
      // serif PANOSE without w:family (the panose1-only fontTable of a Russian corpus document)
      { name: 'Quokka Probe F', panose: '020A0603040505020204' },
    ])
    for (const f of ['Mont', 'Quokka Probe B', 'Quokka Probe D', 'Quokka Probe F']) {
      expect(cssFontFamily(f)).toBe(
        `'${f}','Calibri','Carlito GO','Calibri Arabic GO','Noto Sans CJK SC',sans-serif`,
      )
      expect(lineHeightFactor(f)).toBe(1.2207)
    }
    expect(cssFontFamily('Quokka Probe C')).toBe(
      "'Quokka Probe C','Cambria','Caladea','Cambria Cyrillic GO','GenOffice Box Drawing','Noto Serif CJK SC',serif",
    )
    expect(lineHeightFactor('Quokka Probe C')).toBe(1.1724)
    // no fontTable entry: Cambria pitch, name-guessed chain
    expect(lineHeightFactor('Quokka Probe E')).toBe(1.1724)
    expect(cssFontFamily('Quokka Probe E')).toBe(
      "'Quokka Probe E','Cambria','Caladea','Cambria Cyrillic GO','GenOffice Box Drawing','Noto Serif CJK SC',serif",
    )
    // cloud faces Word renders real keep their own chain and factor
    setDocFontTable([
      { name: 'Open Sans', panose: '020B0606030504020204', charset: '00', family: 'swiss' },
    ])
    expect(cssFontFamily('Open Sans')).not.toContain("'Carlito GO'")
    expect(lineHeightFactor('Open Sans')).toBe(1.3618)
    setDocFontTable(null)
    expect(lineHeightFactor('Mont')).toBe(1.1724)
  })

  it('a missing name starting with PT draws Arial, not the Calibri fallback (Word probe 2026-11-08)', () => {
    setDocFontTable([
      { name: 'PT Astra Serif', panose: '020A0603040505020204' },
      { name: 'PT Zebra Roman', panose: '020A0603040505020204', family: 'roman' },
    ])
    for (const f of ['PT Astra Serif', 'PT Zebra Roman', 'PT Astra Sans Nope']) {
      expect(cssFontFamily(f)).toBe(
        `'${f}','Arial','Arial Arabic GO','Liberation Sans','Noto Sans CJK SC',sans-serif`,
      )
      expect(lineHeightFactor(f)).toBe(1.1499)
    }
    setDocFontTable(null)
  })

  it('missing Noto Sans KR with a sans PANOSE takes the Malgun class (Word probe 2026-09-11)', () => {
    setDocFontTable([{ name: 'Noto Sans KR', panose: '020B0200000000000000' }])
    const css = cssFontFamily('Noto Sans KR')
    expect(css).toContain("'GenOffice Sans KR'")
    expect(css).not.toContain("'GenOffice Batang'")
    expect(css).not.toContain("'KR Theme Latin GO'")
    expect(css.endsWith('sans-serif')).toBe(true)
    expect(lineHeightFactor('Noto Sans KR')).toBe(1.7291)
    expect(cjkDeclaredLineFactor('Noto Sans KR')).toBe(1.7291)
    expect(krLineFactor('Noto Sans KR')).toBe(1.7291)
  })

  it('Noto Sans KR without a fontTable sans hint stays Batang-ward (Word probe 2026-08-13)', () => {
    setDocFontTable([{ name: 'Noto Sans KR', panose: '00000000000000000000' }])
    expect(cssFontFamily('Noto Sans KR')).toContain("'GenOffice Batang'")
    expect(lineHeightFactor('Noto Sans KR')).toBe(1.3)
    setDocFontTable(null)
    expect(cjkDeclaredLineFactor('Noto Sans KR')).toBe(1.3)
  })

  it('Noto Sans CJK KR keeps its probed Batang-class behavior despite an altName', () => {
    setDocFontTable([
      { name: 'Noto Sans CJK KR', altName: 'Cambria', panose: '00000000000000000000' },
    ])
    expect(cssFontFamily('Noto Sans CJK KR')).toContain("'GenOffice Batang'")
    expect(cssFontFamily('Noto Sans CJK KR')).not.toContain("'Cambria'")
    expect(cjkDeclaredLineFactor('Noto Sans CJK KR')).toBe(1.3)
    expect(krLineFactor('Noto Sans CJK KR')).toBe(1.3)
  })

  it('missing unknown face follows its altName chain', () => {
    setDocFontTable([{ name: '华康某某体', altName: '仿宋' }])
    expect(cssFontFamily('华康某某体')).toBe(
      "'华康某某体','仿宋','STFangsong','FangSong','Noto Serif CJK SC',serif",
    )
  })

  it('hei-class altNames are followed like any other (probe 2026-10-22: SimHei wholesale)', () => {
    setDocFontTable([{ name: '汉仪旗黑-50简', altName: '黑体' }])
    expect(cssFontFamily('\u6c49\u4eea\u65d7\u9ed1-50\u7b80')).toBe(
      "'\u6c49\u4eea\u65d7\u9ed1-50\u7b80','\u9ed1\u4f53','Heiti SC','STHeiti','SimHei','PingFang SC','Noto Sans CJK SC',sans-serif",
    )
    expect(lineHeightFactor('\u6c49\u4eea\u65d7\u9ed1-50\u7b80')).toBe(1.3)
  })

  it('installed fonts skip the altName rewrite', async () => {
    await stubInstalled(['InstalledCloudFont'])
    setDocFontTable([{ name: 'InstalledCloudFont', altName: '仿宋' }])
    expect(cssFontFamily('InstalledCloudFont')).toBe(
      "'InstalledCloudFont','Noto Sans CJK GO','GenOffice PUA Blank',sans-serif",
    )
  })
})

describe('Segoe UI (M365 cloud face)', () => {
  it('text cuts take the cloud hhea factor and the size-adjusted Helvetica alias', () => {
    for (const name of ['Segoe UI', 'Segoe UI Semibold', 'Segoe UI Light']) {
      expect(lineHeightFactor(name)).toBe(1.3301)
      expect(cssFontFamily(name)).toBe(
        `'${name}','Segoe UI GO','Noto Sans CJK GO','GenOffice PUA Blank',sans-serif`,
      )
    }
  })
  it('emoji/script cuts pace by their own box (Word probe 2026-11-09)', () => {
    // Segoe Print / Script: DFonts hhea; Segoe UI Emoji: the typo box, pinned
    const own: Array<[string, number]> = [
      ['Segoe UI Emoji', 1.0698],
      ['Segoe Print', 1.7651],
      ['Segoe Script', 1.606],
    ]
    // pitch of the 12 pt probe lines, read on a 0.24 pt grid
    const probed: Record<string, number> = {
      'Segoe UI Emoji': 12.84,
      'Segoe Print': 21.21,
      'Segoe Script': 19.2,
    }
    for (const [name, factor] of own) {
      expect(lineHeightFactor(name)).toBe(factor)
      expect(Math.abs(lineHeightFactor(name) * 12 - probed[name]), name).toBeLessThan(0.12)
      expect(fontBoxCss(cssFontFamily(name)), name).toEqual([
        '--doc-font-box:initial',
        '--doc-font-skew:initial',
      ])
    }
    expect(cssFontFamily('Segoe Print')).not.toContain("'Segoe UI GO'")
    expect(cssFontFamily('Segoe Script')).not.toContain("'Segoe UI GO'")
  })
  it('Segoe UI Emoji borrows the Segoe UI advances, not its line (Word 2026-11-09, 2026-11-26)', () => {
    expect(cssFontFamily('Segoe UI Emoji')).toBe(
      "'Segoe UI Emoji','Segoe UI GO','Noto Sans CJK GO','GenOffice PUA Blank',sans-serif",
    )
    expect(lineFactorDecision('Segoe UI Emoji')).toEqual({ factor: 1.0698, source: 'pin' })
    expect(lineHeightFactor('Segoe UI Emoji')).not.toBe(lineHeightFactor('Segoe UI'))
  })
  it('Helvetica keeps its pin under a style word; prefixed names follow the resolver (Word probe 2026-11-09)', () => {
    expect(lineHeightFactor('Helvetica')).toBe(1.2)
    expect(lineHeightFactor('Helvetica Bold')).toBe(1.2)
    expect(lineHeightFactor('Helvetica 55 Roman')).toBe(1.1499)
    expect(lineHeightFactor('Helvetica Neue')).toBe(1.193)
  })
  it('Segoe UI Symbol paces at its own hhea box (Word probe 2026-11-07)', () => {
    expect(lineHeightFactor('Segoe UI Symbol')).toBe(1.3301)
    expect(cssFontFamily('Segoe UI Symbol')).not.toContain("'Segoe UI GO'")
  })
})

describe('fallback glyph line factors (Word probe 2026-11-07)', () => {
  it('emoji take the Apple Color Emoji box whatever face the run declares', () => {
    expect(fallbackGlyphLineFactor('\u274c ', 'Arial Unicode MS')).toBe(EMOJI_LINE_FACTOR)
    expect(fallbackGlyphLineFactor('\u2705', null)).toBe(EMOJI_LINE_FACTOR)
    expect(fallbackGlyphLineFactor('\u{1F600}', 'Times New Roman')).toBe(EMOJI_LINE_FACTOR)
    expect(fallbackGlyphLineFactor('\u2714\uFE0F', null)).toBe(EMOJI_LINE_FACTOR)
  })
  it('a declared Segoe UI Emoji run keeps the text line', () => {
    expect(fallbackGlyphLineFactor('\u{1F600}', 'Segoe UI Emoji')).toBeNull()
  })
  it('ballot boxes fall back to Segoe UI Symbol; text-presentation symbols do not lift', () => {
    expect(fallbackGlyphLineFactor('\u2610 yes', null)).toBe(1.3301)
    expect(fallbackGlyphLineFactor('\u2611 yes', 'Segoe UI Symbol')).toBe(1.3301)
    // the emoji selector turns a ballot box into emoji ink, like any pictograph
    expect(fallbackGlyphLineFactor('\u2611\ufe0f yes', null)).toBe(EMOJI_LINE_FACTOR)
    expect(fallbackGlyphRanges('\u2610 \u2611\ufe0f', null)).toEqual([
      { from: 0, to: 1, kind: 'segoe' },
      { from: 2, to: 4, kind: 'emoji' },
    ])
    expect(fallbackGlyphLineFactor('\u2022 abc', null)).toBeNull()
    expect(fallbackGlyphLineFactor('plain text', 'Arial Unicode MS')).toBeNull()
  })
  it('an emoji-only run lends no declared face box', () => {
    expect(textInkIsEmoji('\u274c ')).toBe(true)
    expect(textInkIsEmoji('\u{1F468}\u200D\u{1F4BB}\uFE0F')).toBe(true)
    expect(textInkIsEmoji('\u274c B1:')).toBe(false)
    expect(textInkIsEmoji('B1:')).toBe(false)
  })

  it('geometric symbols and dingbats a Latin face lacks (Word probe 2026-11-08)', () => {
    // U+25C6 U+25C7 U+2605 U+2606 U+2713: Segoe UI Symbol under Calibri, TNR and Arial
    for (const g of ['\u25c6', '\u25c7', '\u2605', '\u2606', '\u2713'])
      expect(fallbackGlyphLineFactor(`a ${g} b`, null), g).toBe(1.3301)
    // text-presentation pictographs draw in Apple Color Emoji, with or without U+FE0F
    for (const g of ['\u25b6', '\u2714', '\u26a0', '\u25b6\ufe0f', '\u2714\ufe0f'])
      expect(fallbackGlyphLineFactor(`a ${g} b`, null), g).toBe(EMOJI_LINE_FACTOR)
    // U+FE0F after a non-pictograph changes nothing
    expect(fallbackGlyphLineFactor('\u25c6\ufe0f', null)).toBe(1.3301)
    // WGL4 shapes and arrows: the text face (or Arial under Calibri) draws them, no lift
    for (const g of [
      '\u25a0',
      '\u25aa',
      '\u25a1',
      '\u25b2',
      '\u25bc',
      '\u25ba',
      '\u25cf',
      '\u25cb',
      '\u2192',
    ])
      expect(fallbackGlyphLineFactor(`a ${g} b`, 'Calibri'), g).toBeNull()
    expect(fallbackGlyphLineFactor('\u00a9 \u2122', null)).toBeNull()
    // a WGL4 pictograph with an emoji selector is still emoji ink
    expect(fallbackGlyphLineFactor('\u2665\ufe0f', null)).toBe(EMOJI_LINE_FACTOR)
    // WGL4 pictographs (suits, smiley, gender signs, arrows) stay on the text face too
    expect(
      fallbackGlyphLineFactor('\u2660\u2663\u2665\u2666 \u263a \u2640\u2642 \u2194\u2195', null),
    ).toBeNull()
  })

  it('fallbackGlyphRanges: per-glyph kinds, joiners stay with their glyph', () => {
    expect(fallbackGlyphRanges('Item \u25c6 x \u25b2 y', 'Calibri')).toEqual([
      { from: 5, to: 6, kind: 'segoe' },
      { from: 9, to: 10, kind: 'arial' },
    ])
    expect(fallbackGlyphRanges('\u25b2', 'Times New Roman')).toEqual([])
    expect(fallbackGlyphRanges('\u25b2', null, 'Calibri')).toEqual([
      { from: 0, to: 1, kind: 'arial' },
    ])
    // Calibri draws its own WGL4 bullets and boxes
    expect(fallbackGlyphRanges('\u25cf \u25a1 \u25aa', 'Calibri')).toEqual([])
    expect(fallbackGlyphRanges('\u2714\ufe0f \u{1F468}\u200D\u{1F4BB}', null)).toEqual([
      { from: 0, to: 2, kind: 'emoji' },
      { from: 3, to: 8, kind: 'emoji' },
    ])
    expect(fallbackGlyphRanges('\u2705', 'Segoe UI Emoji')).toEqual([])
    expect(symbolFallbackFontFamily('segoe')).toBe("'Segoe UI Symbol GO'")
    expect(symbolFallbackFontFamily('arial')).toMatch(/^Arial|^'Arial'/)
  })
})

describe('Lucida Handwriting (Office/Windows script face)', () => {
  it('takes its hhea pitch and the per-case size-adjusted alias', () => {
    expect(lineHeightFactor('Lucida Handwriting')).toBe(1.3794)
    expect(cssFontFamily('Lucida Handwriting')).toBe(
      "'Lucida Handwriting','Lucida Handwriting GO','Noto Sans CJK SC',sans-serif",
    )
  })
  it('does not capture the other Lucida cuts', () => {
    expect(lineHeightFactor('Lucida Sans')).toBe(1.1777)
    expect(cssFontFamily('Lucida Sans')).not.toContain('Lucida Handwriting GO')
  })
})

describe('Algerian (Office cloud face)', () => {
  it('paces at the corpus-measured 1.3167, not the gap-less cloud hhea total', () => {
    expect(lineHeightFactor('Algerian')).toBe(1.3167)
  })
})

describe('Aptos (M365 cloud face)', () => {
  afterEach(() => setDocFontTable(null))

  it('takes the size-adjusted Carlito aliases and the Calibri factor (Word probes 2026-08-22/09-03)', () => {
    expect(cssFontFamily('Aptos')).toBe(
      "'Aptos','Aptos GO','GenOffice PUA Blank','Noto Sans CJK SC',sans-serif",
    )
    expect(cssFontFamily('Aptos Display')).toBe(
      "'Aptos Display','Aptos Display GO','GenOffice PUA Blank','Noto Sans CJK SC',sans-serif",
    )
    expect(lineHeightFactor('Aptos')).toBe(1.2207)
    expect(lineHeightFactor('Aptos Display')).toBe(1.2207)
  })

  it('Aptos Narrow takes its own alias (letters ~Carlito, space -17%)', () => {
    expect(cssFontFamily('Aptos Narrow')).toBe(
      "'Aptos Narrow','Aptos Narrow GO','GenOffice PUA Blank','Noto Sans CJK SC',sans-serif",
    )
  })

  it('other Aptos cuts keep unscaled Carlito (Mono/Serif unprobed)', () => {
    for (const name of ['Aptos Mono', 'Aptos Serif']) {
      expect(cssFontFamily(name)).toBe(
        `'${name}','Carlito GO','GenOffice PUA Blank','Noto Sans CJK SC',sans-serif`,
      )
      expect(lineHeightFactor(name)).toBe(1.2207)
    }
  })

  it('an Arabic name whose altName has no Arabic glyphs keeps the Times Arabic tail', () => {
    setDocFontTable([
      { name: 'Noto Naskh Arabic', altName: 'Cambria' },
      { name: 'Amiri', altName: 'Calibri' },
    ])
    const naskh = cssFontFamily('Noto Naskh Arabic')
    expect(naskh.startsWith("'Cambria','Caladea'")).toBe(true)
    expect(naskh).toContain(
      "'Times New Roman','Naskh Digits GO','Noto Naskh Arabic TNR','Geeza Pro'",
    )
    expect(naskh.endsWith(',serif')).toBe(true)
    expect(lineHeightFactor('Noto Naskh Arabic')).toBe(lineHeightFactor('Cambria'))
    // Calibri carries its own Arabic (Calibri Arabic GO): no Times tail
    expect(cssFontFamily('Amiri')).toBe(
      "'Calibri','Carlito GO','Calibri Arabic GO','Noto Sans CJK SC',sans-serif",
    )
  })

  it('the Aptos branch wins over its fontTable altName (Arial in the wild)', () => {
    setDocFontTable([{ name: 'Aptos', altName: 'Arial' }])
    expect(cssFontFamily('Aptos')).toContain("'Aptos GO'")
    expect(cssFontFamily('Aptos')).not.toContain('Liberation Sans')
  })

  it('Montserrat cloud families bypass the altName; a PostScript-style name follows it', () => {
    setDocFontTable([
      { name: 'Montserrat', altName: 'Times New Roman' },
      { name: 'Montserrat SemiBold', altName: 'Times New Roman' },
      { name: 'Montserrat-Bold', altName: 'Times New Roman' },
    ])
    for (const name of ['Montserrat', 'Montserrat SemiBold']) {
      expect(cssFontFamily(name)).toBe(`'${name}','Montserrat GO','Noto Sans CJK SC',sans-serif`)
    }
    expect(cssFontFamily('Montserrat-Bold')).not.toContain('Montserrat GO')
    expect(cssFontFamily('Montserrat-Bold')).toContain("'Times New Roman','Liberation Serif'")
  })
})

describe('textHasCjk', () => {
  it('detects CJK vs pure Western text', () => {
    expect(textHasCjk('中文 abc')).toBe(true)
    expect(textHasCjk('English only, 123.')).toBe(false)
    expect(textHasCjk('')).toBe(false)
  })

  it('hangul counts as CJK (syllables + jamo)', () => {
    expect(textHasCjk('한국어 문서')).toBe(true)
    expect(textHasCjk('가')).toBe(true)
    expect(textHasCjk('ㄱㄴ')).toBe(true)
  })
})

// ─── Korean fidelity ────────────────────────────────────────────────────────

describe('Korean line metrics', () => {
  it('hangul advances 1.0em in the heuristic model', () => {
    const m = new HeuristicMetrics()
    const style = { fontFamily: 'Batang', fontSizePx: 16, bold: false, italic: false }
    expect(m.measure('한', style)).toBeCloseTo(16, 5)
    expect(m.measure('한글날', style)).toBeCloseTo(48, 5)
  })

  it('Korean font line factors: Batang-class 1.3, Malgun 1.7291 (Word probe)', () => {
    // Word pitch: 11 pt body 19.05 pt (18.96/19.20 alternating), 10.5 pt
    // empty table rows 18.17 pt; 1.7371 would give 19.11 / 18.24
    expect(lineHeightFactor('Malgun Gothic') * 11).toBeCloseTo(19.04, 1)
    expect(lineHeightFactor('Malgun Gothic') * 10.5).toBeCloseTo(18.17, 1)
    expect(lineHeightFactor('Batang')).toBe(1.3)
    expect(lineHeightFactor('\ubc14\ud0d5')).toBe(1.3)
    expect(lineHeightFactor('Gulim')).toBe(1.3)
    expect(lineHeightFactor('Dotum')).toBe(1.3)
    // NanumMyeongjo renders real via the OS downloadable asset (probe 2026-08-24)
    expect(lineHeightFactor('NanumMyeongjo')).toBe(1.4955)
    expect(lineHeightFactor('\ub098\ub214\uba85\uc870')).toBe(1.4955)
    expect(lineHeightFactor('NanumBarunGothic')).toBe(1.3)
    expect(lineHeightFactor('NanumGothic')).toBe(1.495)
    expect(lineHeightFactor('나눔고딕')).toBe(1.495)
    expect(lineHeightFactor('Malgun Gothic')).toBe(1.7291)
    expect(lineHeightFactor('\ub9d1\uc740 \uace0\ub515')).toBe(1.7291)
    expect(lineHeightFactor('Noto Sans CJK KR')).toBe(1.3)
    expect(lineHeightFactor('Noto Serif KR')).toBe(1.3)
    expect(lineHeightFactor('Source Han Sans K')).toBe(1.3)
  })

  it('Chinese/Japanese factors follow the Word probe (unprobed names keep LO values)', () => {
    expect(lineHeightFactor('SimSun')).toBe(1.3)
    expect(lineHeightFactor('\u5b8b\u4f53')).toBe(1.3)
    // DengXian renders real in Office for Mac (probe 2026-10-22: 13.545 @10pt = hhea 1.042 x 1.3)
    expect(lineHeightFactor('DengXian')).toBe(1.3546)
    expect(lineHeightFactor('\u7b49\u7ebf')).toBe(1.3546)
    expect(lineHeightFactor('DengXian Light')).toBe(1.3546)
    // FangSong renders in the SimSun class (Word probe 2026-08-22)
    expect(lineHeightFactor('FangSong')).toBe(1.3)
    expect(lineHeightFactor('\u4eff\u5b8b')).toBe(1.3)
    expect(lineHeightFactor('\u4eff\u5b8b_GB2312')).toBe(1.3)
    // SimHei ships with Office and Word renders it at the SimSun-class pitch (probe 2026-08-23)
    expect(lineHeightFactor('\u9ed1\u4f53')).toBe(1.3)
    expect(lineHeightFactor('SimHei')).toBe(1.3)
    // bare KaiTi ships with Office and renders real at the SimSun-class pitch (probe 2026-08-23)
    expect(lineHeightFactor('\u6977\u4f53')).toBe(1.3)
    expect(lineHeightFactor('KaiTi')).toBe(1.3)
    // KaiTi GB2312 substitutes to Microsoft YaHei (probe 2026-08-23); FZ
    // XiaoBiaoSong to SimSun (probe 2026-09-30)
    expect(lineHeightFactor('\u6977\u4f53_GB2312')).toBe(1.7157)
    expect(lineHeightFactor('\u65b9\u6b63\u5c0f\u6807\u5b8b\u7b80\u4f53')).toBe(1.3)
    // STZhongsong ships with Office and renders real (probe 2026-08-23)
    expect(lineHeightFactor('\u534e\u6587\u4e2d\u5b8b')).toBe(1.7225)
    expect(lineHeightFactor('STZhongsong')).toBe(1.7225)
    // STXihei is a macOS system face Word renders real (probe 2026-08-23)
    expect(lineHeightFactor('华文细黑')).toBe(1.79)
    expect(lineHeightFactor('STXihei')).toBe(1.79)
    expect(lineHeightFactor('\uff2d\uff33 \u660e\u671d')).toBe(1.3)
    expect(lineHeightFactor('MS Gothic')).toBe(1.3)
    expect(lineHeightFactor('\u6e38\u660e\u671d')).toBe(1.4327)
    expect(lineHeightFactor('Meiryo')).toBe(1.95)
    // Meiryo UI is the compact UI cut (Word probe 2026-08-22)
    expect(lineHeightFactor('Meiryo UI')).toBe(1.6511)
    expect(lineHeightFactor('Arial Unicode MS')).toBe(1.7417)
    // Microsoft JhengHei ships with Office (probe 2026-10-22: 17.29 @10pt = hhea 1.3301 x 1.3)
    expect(lineHeightFactor('Microsoft JhengHei')).toBe(1.7291)
    expect(lineHeightFactor('Calibri')).toBe(1.2207)
    // Century Gothic ships with Office and renders real (probe 2026-08-23)
    expect(lineHeightFactor('Century Gothic')).toBe(1.2261)
    // Helvetica renders real on Word for Mac: 12.6pt @10.5pt single (corpus 2026-09-24)
    expect(lineHeightFactor('Helvetica')).toBe(1.2)
    expect(lineHeightFactor('Helvetica Neue')).toBe(1.193)
  })

  it('missing SC-variant declares take the Word SimSun-substitution factor', () => {
    expect(lineHeightFactor('Noto Sans CJK SC')).toBe(1.3)
    expect(lineHeightFactor('Noto Sans CJK TC')).toBe(1.3)
    expect(lineHeightFactor('Noto Sans HK')).toBe(1.3)
    expect(lineHeightFactor('Noto Serif SC')).toBe(1.3)
    expect(lineHeightFactor('Source Han Sans CN')).toBe(1.3)
    expect(lineHeightFactor('Noto Sans SC')).toBe(1.3)
  })

  it('cjkDeclaredLineFactor maps regional Noto/Source Han variants for CJK runs', () => {
    expect(cjkDeclaredLineFactor('Noto Sans CJK JP')).toBe(1.3)
    expect(cjkDeclaredLineFactor('Noto Serif JP')).toBe(1.3)
    expect(cjkDeclaredLineFactor('Source Han Sans JP')).toBe(1.3)
    expect(cjkDeclaredLineFactor('Noto Sans CJK TC')).toBe(1.3)
    expect(cjkDeclaredLineFactor('Noto Sans HK')).toBe(1.3)
    expect(cjkDeclaredLineFactor('Noto Sans CJK KR')).toBe(1.3)
    expect(cjkDeclaredLineFactor('Noto Sans CJK SC')).toBe(1.3)
    expect(cjkDeclaredLineFactor('Source Han Sans CN')).toBe(1.3)
    expect(cjkDeclaredLineFactor('SimSun')).toBeNull()
    expect(cjkDeclaredLineFactor('Calibri')).toBeNull()
  })

  it('only Latha takes the Latha factor; other Tamil faces lay out as Vijaya (probe 2026-09-30)', () => {
    expect(lineHeightFactor('Latha')).toBe(1.6602)
    expect(lineHeightFactor('Noto Sans Tamil')).toBe(1.0068)
    expect(lineHeightFactor('Vijaya')).toBe(1.0068)
    expect(lineHeightFactor('InaiMathi')).toBe(1.25) // installed macOS copy, laid out real
    expect(lineHeightFactor('TAU-Marutham')).toBe(1.0068)
  })

  it('textHasHangul separates Korean from other CJK', () => {
    expect(textHasHangul('보고서 2026')).toBe(true)
    expect(textHasHangul('\u4e2d\u6587')).toBe(false)
    expect(textHasHangul('かな')).toBe(false)
  })

  it('paraLineFactorCss routes by script', () => {
    expect(paraLineFactorCss('\ud55c\uad6d\uc5b4')).toBe('var(--doc-line-factor-kr,1.3)')
    expect(paraLineFactorCss('\u4e2d\u6587')).toBe('var(--doc-line-factor-cjk,1.7)')
    expect(paraLineFactorCss('latin')).toBe('var(--doc-line-factor-latin,1.2)')
  })

  it('krLineFactor follows the EA face, defaulting to Batang-class', () => {
    expect(krLineFactor('Batang')).toBe(1.3)
    expect(krLineFactor('\ub9d1\uc740 \uace0\ub515')).toBe(1.7291)
    expect(krLineFactor(undefined)).toBe(1.3)
  })

  it('Korean ascii face in a dual-slot chain keeps only the literal family plus the Latin backstop', () => {
    expect(cssDualFontFamily('맑은 고딕', 'Batang')).toBe(
      "'맑은 고딕','Latin Sans GO','Batang','GenOffice Batang','GenOffice Serif KR','GenOffice Myungjo','Noto Serif KR',serif",
    )
  })

  it('mono ascii face keeps its mono faces, CJK falls through to the eastAsia font', () => {
    expect(cssDualFontFamily('Consolas', 'SimSun')).toBe(
      "'Consolas','Consolas GO','SimSun','GenOffice SimSun Latin','GenOffice Songti SC','STSong','Noto Serif CJK SC',serif",
    )
  })

  it('dual-slot Latin part is closed by a class-matched Latin backstop (Word never renders Latin from the EA slot)', () => {
    // ascii face + all its named fallbacks missing: Latin resolves the backstop, not Cambria/EA
    expect(cssDualFontFamily('Microsoft New Tai Lue', 'Cambria')).toBe(
      "'Microsoft New Tai Lue','Segoe UI','Helvetica','Liberation Sans','Latin Sans GO'," +
        "'Cambria','Caladea','Cambria Cyrillic GO','GenOffice Box Drawing','Noto Serif CJK SC',serif",
    )
    expect(cssDualFontFamily('Times New Roman', '宋体')).toBe(
      "'Times New Roman','Liberation Serif','GenOffice Box Drawing','Latin Serif GO'," +
        "'\u5b8b\u4f53','GenOffice SimSun Latin','GenOffice Songti SC','STSong','SimSun','Noto Serif CJK SC',serif",
    )
  })

  it('eastAsia-only runs route Latin through the inherited ascii chain', () => {
    expect(cssEaOnlyFontFamily('宋体')).toBe(
      "var(--doc-latin-chain,'Latin Serif GO')," +
        "'\u5b8b\u4f53','GenOffice SimSun Latin','GenOffice Songti SC','STSong','SimSun','Noto Serif CJK SC',serif",
    )
    expect(cssEaOnlyFontFamily('黑体')).toContain("var(--doc-latin-chain,'Latin Sans GO')")
    expect(cssRunFontFamily(null, 'Arial Unicode MS')).toContain('var(--doc-latin-chain')
    expect(cssRunFontFamily('Calibri', null)).toBe(cssFontFamily('Calibri'))
    expect(cssRunFontFamily('Calibri', '宋体')).toBe(cssDualFontFamily('Calibri', '宋体'))
  })

  it('docLatinChainCss carries the Latin head plus backstop', () => {
    expect(docLatinChainCss('Times New Roman')).toBe(
      "'Times New Roman','Liberation Serif','GenOffice Box Drawing','Latin Serif GO'",
    )
  })

  it('Office-real faces take Word-probed chains and factors (probe 2026-08-23)', () => {
    // Palatino Linotype ships with Office; macOS Palatino matches its widths
    expect(cssFontFamily('Palatino Linotype')).toBe(
      "'Palatino Linotype','Palatino','Book Antiqua','GenOffice Box Drawing','Noto Serif CJK SC',serif",
    )
    expect(lineHeightFactor('Palatino Linotype')).toBe(1.3491)
    expect(lineHeightFactor('Palatino')).toBe(1.1001)
    expect(lineHeightFactor('Book Antiqua')).toBe(1.2056)
    // Gungsuh's Latin is typewriter-slab: Courier New leads, hangul falls through
    expect(cssFontFamily('Gungsuh')).toBe(
      "'Gungsuh','Courier New','GungSeo','GenOffice Batang','GenOffice Serif KR','GenOffice Myungjo','Noto Serif KR',serif",
    )
    expect(lineHeightFactor('Gungsuh')).toBe(1.3)
    // Nunito Sans is an Office cloud font Word renders real
    expect(lineHeightFactor('Nunito Sans')).toBe(1.364)
    expect(lineHeightFactor('Microsoft New Tai Lue')).toBe(1.3081)
    // Poppins is an M365 cloud font Word renders real (probe 2026-09-01:
    // factor exactly 1.500 = hhea/typo); the bundled Latin subset leads
    expect(lineHeightFactor('Poppins')).toBe(1.5)
    expect(cssFontFamily('Poppins')).toBe(
      "'Poppins','GenOffice Poppins','Noto Sans CJK SC',sans-serif",
    )
    // DM Sans renders real when installed (corpus 2026-09-30: 1.302 = hhea);
    // the bundled Latin subset leads the fallback
    expect(lineHeightFactor('DM Sans')).toBe(1.302)
    expect(cssFontFamily('DM Sans')).toBe(
      "'DM Sans','GenOffice DM Sans','Noto Sans CJK SC',sans-serif",
    )
    // Barlow is a cloud face Word renders real (corpus 2026-11-19: 1.2 = hhea);
    // Barlow Condensed keeps its own alias
    expect(lineHeightFactor('Barlow')).toBe(1.2)
    expect(cssFontFamily('Barlow')).toBe(
      "'Barlow','GenOffice Barlow','Noto Sans CJK SC',sans-serif",
    )
    expect(cssFontFamily('Barlow Condensed')).toContain("'Barlow Condensed GO'")
    // the MT tag is not a style word: Abadi MT with a roman entry is Cambria, not the cloud Abadi
    setDocFontTable([{ name: 'Abadi MT', family: 'roman' }])
    try {
      expect(cssFontFamily('Abadi MT')).toContain("'Caladea'")
      expect(lineHeightFactor('Abadi MT')).toBe(lineHeightFactor('Cambria'))
    } finally {
      setDocFontTable(null)
    }
  })

  it('hangul wraps at word boundaries like Word, not per syllable', () => {
    const m = new HeuristicMetrics()
    const lines = simulateLines(
      [{ text: '가나다 라마바 사아자', sizeHalfPoints: 24 }],
      16 * 6 + 3, // fits 6 syllables (96px) but not word+space+word (101px)
      m,
      12,
      'Batang',
    )
    expect(lines.map((ln) => ln.text.trim())).toEqual(['가나다', '라마바', '사아자'])
  })

  it('an overlong hangul word still hard-breaks inside the word', () => {
    const m = new HeuristicMetrics()
    const lines = simulateLines(
      [{ text: '한글한글한글', sizeHalfPoints: 24 }],
      16 * 4 + 1, // 4 syllables per line at 12pt (16px)
      m,
      12,
      'Batang',
    )
    expect(lines.map((ln) => ln.text)).toEqual(['한글한글', '한글'])
  })

  it('hangul words keep the CJK line-height floor of the per-syllable model', () => {
    const m = new HeuristicMetrics()
    const lines = simulateLines([{ text: '한글 문서', sizeHalfPoints: 24 }], 500, m, 12, 'Calibri')
    // Latin-font run: CJK fallback factor 1.3 beats Calibri's 1.22
    expect(lines[0].naturalLineH).toBeCloseTo(16 * 1.3, 5)
  })

  it('Chinese keeps per-character wrapping even with spaces present', () => {
    const m = new HeuristicMetrics()
    const lines = simulateLines(
      [{ text: '中中中 中中中中中', sizeHalfPoints: 24 }],
      16 * 6 + 3,
      m,
      12,
      'SimSun',
    )
    // char-level fill: the second word splits across the line boundary
    expect(lines.length).toBe(2)
    expect(lines[0].text).toBe('中中中 中中')
  })

  it('Korean paragraphs pull mixed-in Han into the word buffer (keep-all)', () => {
    const m = new HeuristicMetrics()
    const lines = simulateLines(
      [{ text: '한글漢字한글 다음', sizeHalfPoints: 24 }],
      16 * 6 + 3, // fits 6 chars; the 7th ('다') would split a per-char line
      m,
      12,
      'Batang',
    )
    expect(lines.map((ln) => ln.text.trim())).toEqual(['한글漢字한글', '다음'])
  })
})

describe('Latin -> CJK autospace gap (Word probe 2026-10-20: half the Latin face xAvgCharWidth)', () => {
  it('reads the Latin face table', () => {
    expect(latinAutospaceGapEm('Cambria')).toBeCloseTo(0.3076, 3)
    expect(latinAutospaceGapEm('Calibri')).toBeCloseTo(0.2605, 3)
    expect(latinAutospaceGapEm('Times New Roman')).toBeCloseTo(0.2005, 3)
    expect(latinAutospaceGapEm('Aptos')).toBeCloseTo(0.2803, 3)
    expect(latinAutospaceGapEm('Garamond')).toBeCloseTo(0.1936, 3)
  })

  it('CJK-capable ascii faces and no face stay at 1/4 em', () => {
    expect(latinAutospaceGapEm('Batang')).toBe(0.25)
    expect(latinAutospaceGapEm('Malgun Gothic')).toBe(0.25)
    expect(latinAutospaceGapEm('Yu Gothic')).toBe(0.25)
    expect(latinAutospaceGapEm(null)).toBe(0.25)
  })

  it('a missing KR superfamily name lays its Latin out in Cambria', () => {
    expect(latinAutospaceGapEm('Noto Sans CJK KR')).toBeCloseTo(0.3076, 3)
    expect(latinAutospaceGapEm('Noto Sans CJK SC')).toBeCloseTo(0.3076, 3)
  })

  it('scales the pad to the whole gap in 1/8 em units', () => {
    // the whole gap in 1/8 em units: the pad's space suppresses the native gap, so no half is subtracted
    expect(autospacePadScale(0.25)).toBe(2)
    expect(autospacePadScale(0.3076)).toBeCloseTo(2.461, 3)
    expect(autospacePadScale(0.2005)).toBeCloseTo(1.604, 3)
  })

  it('autospaceSeams tells the Latin-first seams apart', () => {
    expect(autospaceSeams('\uac00\uac001\uc6d0 C\ub97c')).toEqual([
      { at: 2, latinFirst: false },
      { at: 3, latinFirst: true },
      { at: 6, latinFirst: true },
    ])
    expect(autospaceLatinFirst('PC')).toBe(true)
    expect(autospaceLatinFirst('\uac00')).toBe(false)
    expect(autospaceLatinFirst('')).toBe(false)
  })
})

describe('krNoBreakOffsets (Korean word-wrap keeps punctuation on the hangul token)', () => {
  it('glues middle-dot chains and brackets to their hangul neighbours', () => {
    expect(krNoBreakOffsets('\uac00\u00b7\ub098\u00b7\ub2e4 \ub77c')).toEqual([1, 2, 3, 4])
    expect(krNoBreakOffsets('\ub9e4\ud2b8(\uc81c\uc8fc')).toEqual([2])
    expect(krNoBreakOffsets('5,000\uc6d0)\uc774')).toEqual([7])
    expect(krNoBreakOffsets('[3]\uc544\ub0b4')).toEqual([3])
  })

  it('leaves spaces, sentence punctuation and Latin seams alone', () => {
    expect(krNoBreakOffsets('\ucd94\uac00 (\uc81c\uc8fc')).toEqual([])
    expect(krNoBreakOffsets('\ud655\uc778. \ucd08\ub85d')).toEqual([])
    expect(krNoBreakOffsets('\ub2c8\ub2e4, \ud06c\uae30: PC\ub97c')).toEqual([])
    expect(krNoBreakOffsets('plain latin (text)')).toEqual([])
  })
})

describe('latinLineFactor', () => {
  it('Latin lines of a missing KR superfamily follow the Cambria substitute', () => {
    expect(latinLineFactor('Noto Sans CJK KR')).toBe(1.1724)
    expect(latinLineFactor('Source Han Sans K')).toBe(1.1724)
    expect(latinLineFactor('Noto Sans CJK SC')).toBe(1.1724)
    expect(latinLineFactor('Calibri')).toBe(lineHeightFactor('Calibri'))
    expect(latinLineFactor('Batang')).toBe(1.3)
  })
})

describe('autospaceBoundaries', () => {
  it('finds kana-Latin and kana-digit boundaries', () => {
    expect(autospaceBoundaries('ペン12')).toEqual([2])
    expect(autospaceBoundaries('12ペン')).toEqual([2])
    expect(autospaceBoundaries('テスト17.0km')).toEqual([3])
  })

  it('covers Han and hangul on the CJK side', () => {
    expect(autospaceBoundaries('A漢B')).toEqual([1, 2])
    expect(autospaceBoundaries('한글A')).toEqual([2])
    // Word probe 2026-09-01: hangul-digit seams gap like Han/kana when the
    // document EA face resolves ('1에서' ~0.22em); suppression for unresolved
    // faces is document-level (docAutospaceOff), not a classification change
    expect(autospaceBoundaries('표 1에서')).toEqual([3])
  })

  it('pads only the letter or only the digit seams when one switch is off', () => {
    expect(autospaceBoundaries('\u6f22A1\u6f222B', 'latin')).toEqual([1])
    expect(autospaceBoundaries('\u6f22A1\u6f222B', 'digits')).toEqual([3, 4])
    expect(autospaceBoundaries('BIM\u7b4912', 'digits')).toEqual([4])
  })

  it('needs direct adjacency: spaces and punctuation get no pad', () => {
    expect(autospaceBoundaries('ペン 12')).toEqual([])
    expect(autospaceBoundaries('ペン、12')).toEqual([])
    expect(autospaceBoundaries('。A')).toEqual([])
    expect(autospaceBoundaries('あ・A')).toEqual([])
  })

  it('ignores fullwidth/halfwidth forms and non-CJK astral chars', () => {
    expect(autospaceBoundaries('Ａ' + '1')).toEqual([])
    expect(autospaceBoundaries('ｱA')).toEqual([])
    expect(autospaceBoundaries('あ\u{1F600}A')).toEqual([])
  })
})

describe('autospacePadBetween', () => {
  it('pads only when the seam chars are directly adjacent CJK and Latin', () => {
    expect(autospacePadBetween('ペン', '12')).toBe(true)
    expect(autospacePadBetween('12', 'ペン')).toBe(true)
    expect(autospacePadBetween('ペン ', '12')).toBe(false)
    expect(autospacePadBetween('ペン', ' 12')).toBe(false)
    expect(autospacePadBetween('', '12')).toBe(false)
    expect(autospacePadBetween('ペン', '')).toBe(false)
  })
})

// ─── Arabic fidelity ────────────────────────────────────────────────────────

describe('cssFontFamily Arabic', () => {
  it('missing naskh/serif-class names get a Times Latin head and the 90% TNR alias', () => {
    expect(cssFontFamily('Noto Naskh Arabic')).toBe(
      "'Noto Naskh Arabic W','Geeza Pro','Al Bayan',serif",
    )
    expect(cssFontFamily('Arabic Typesetting')).toBe(
      "'Arabic Typesetting','Times New Roman','Liberation Serif','Naskh Digits GO','Noto Naskh Arabic TNR','Geeza Pro','Al Bayan',serif",
    )
    expect(cssFontFamily('Amiri')).toContain("'Noto Naskh Arabic TNR'")
    expect(cssFontFamily('Scheherazade New')).toContain("'Noto Naskh Arabic TNR'")
  })

  it('a missing Arabic name with a non-Arabic altName takes the altName chain', () => {
    setDocFontTable([
      { name: 'Fixture Uthman Naskh', altName: 'Arial', charset: 'B2' },
      { name: 'Fixture Kufi', altName: 'Fixture Naskh Alt' },
    ])
    try {
      expect(cssFontFamily('Fixture Uthman Naskh')).toBe(
        "'Arial','Arial Arabic GO','Liberation Sans','Noto Sans CJK SC',sans-serif",
      )
      expect(cssFontFamily('Fixture Kufi')).toContain("'Noto Naskh Arabic TNR'")
      expect(lineHeightFactor('Fixture Uthman Naskh')).toBe(1.1499)
    } finally {
      setDocFontTable(null)
    }
  })
  it('a missing Arabic name whose fontTable sig covers the Arabic code page takes the Arial chain', () => {
    setDocFontTable([
      {
        name: 'Fixture Beirut Sans',
        panose: '02000500000000000000',
        charset: '00',
        csb0: '00000041',
      },
      { name: 'Fixture Beirut Naskh', charset: 'B2', csb0: '00000040' },
    ])
    try {
      expect(cssFontFamily('Fixture Beirut Sans')).toBe(cssFontFamily('Arial'))
      expect(lineHeightFactor('Fixture Beirut Sans')).toBe(1.1499)
      expect(cssFontFamily('Fixture Beirut Naskh')).toMatch(/Noto Naskh Arabic TNR/)
    } finally {
      setDocFontTable(null)
    }
  })

  it('missing Dubai rides its size-adjusted alias and paces the cloud hhea box', () => {
    expect(cssFontFamily('Dubai')).toBe(
      "'Dubai','Dubai GO','Arial','Liberation Sans','Noto Sans CJK SC',sans-serif",
    )
    expect(lineHeightFactor('Dubai')).toBe(1.688)
    expect(cssCsFontFamily('Dubai', 'Calibri')).toMatch(
      /^'Dubai','Dubai GO','Calibri','Carlito GO'/,
    )
  })

  it('unscaled digits alias precedes the TNR alias only in missing-serif chains', () => {
    const missing = cssFontFamily('Arabic Typesetting')
    expect(missing.indexOf("'Naskh Digits GO'")).toBeLessThan(
      missing.indexOf("'Noto Naskh Arabic TNR'"),
    )
    expect(cssFontFamily('Traditional Arabic')).not.toContain("'Naskh Digits GO'")
    expect(cssFontFamily('Noto Naskh Arabic')).not.toContain("'Naskh Digits GO'")
  })

  it('Traditional/Simplified Arabic map to the size-adjusted alias (no Times head)', () => {
    expect(cssFontFamily('Traditional Arabic')).toBe(
      "'Traditional Arabic','Noto Naskh Arabic TA','Times Punct GO','Geeza Pro','Al Bayan',serif",
    )
    expect(cssFontFamily('Traditional Arabic')).not.toContain("'Times New Roman'")
    // Simplified Arabic is a different cut (0.858 vs 0.693 of the Noto subset over
    // production bodies, cloud files shaped 2026-11-08) and gets its own alias
    expect(cssFontFamily('Simplified Arabic')).toBe(
      "'Simplified Arabic','Noto Naskh Arabic SA','Times Punct GO','Geeza Pro','Al Bayan',serif",
    )
    // other missing naskh-class names take the TNR calibration, not TA/SA
    expect(cssFontFamily('Amiri')).not.toMatch(/Noto Naskh Arabic (TA|SA)/)
    expect(cssFontFamily('Arabic Typesetting')).not.toMatch(/Noto Naskh Arabic (TA|SA)/)
    // M365 cloud fonts Word downloads and renders with real metrics (probe 2026-08-22)
    expect(lineHeightFactor('Simplified Arabic')).toBe(1.6577)
    expect(lineHeightFactor('Traditional Arabic')).toBe(1.4946)
  })

  it('Sakkal Majalla takes its per-class aliases and hhea factor (no Times head)', () => {
    expect(cssFontFamily('Sakkal Majalla')).toBe(
      "'Sakkal Majalla','Sakkal Majalla GO','Sakkal Majalla Latin GO','Geeza Pro','Al Bayan',serif",
    )
    // a run's own ascii face wins Latin letters: it splices in after the
    // Arabic/digit alias and before the letters alias
    const mixed = cssCsFontFamily('Sakkal Majalla', 'Times New Roman')
    expect(mixed.indexOf("'Sakkal Majalla GO'")).toBeLessThan(mixed.indexOf("'Times New Roman'"))
    expect(mixed.indexOf("'Times New Roman'")).toBeLessThan(
      mixed.indexOf("'Sakkal Majalla Latin GO'"),
    )
    // 1810 + 1050 over 2048 (Word PDF 14 pt body paces 22.5 = 14 x 1.3965 x 1.15)
    expect(lineHeightFactor('Sakkal Majalla')).toBe(1.3965)
  })

  it('missing kufi/sans-class names substitute to Times like every missing Arabic name', () => {
    // Word probe 2026-09-11: a report whose list items declare Noto Kufi Arabic
    // rendered them in TimesNewRomanPSMT, same as its Noto Naskh body
    expect(cssFontFamily('Noto Kufi Arabic')).toBe(
      "'Noto Kufi Arabic','Times New Roman','Liberation Serif','Naskh Digits GO','Noto Naskh Arabic TNR','Geeza Pro','Al Bayan',serif",
    )
    expect(cssFontFamily('Noto Sans Arabic')).toBe(
      "'Noto Naskh Arabic W','Geeza Pro','Al Bayan',serif",
    )
  })

  it('an installed kufi/sans face keeps the Sans Arabic chain (no Times head)', () => {
    // a name no earlier case probed (availability is memoized per name)
    stubCanvas(['Noto Sans Arabic UI'])
    try {
      expect(cssFontFamily('Noto Sans Arabic UI')).toBe(
        "'Noto Sans Arabic UI','Noto Sans Arabic','Geeza Pro',sans-serif",
      )
    } finally {
      vi.restoreAllMocks()
    }
  })

  it('unknown Arabic names (by script in the name) default to the naskh chain', () => {
    expect(cssFontFamily('الخط الديواني')).toBe(
      "'الخط الديواني','Times New Roman','Liberation Serif','Naskh Digits GO','Noto Naskh Arabic TNR','Geeza Pro','Al Bayan',serif",
    )
    expect(cssFontFamily('Urdu Typesetting')).toContain("'Noto Naskh Arabic TNR'")
  })

  it('Iranian B/XB/IR faces take the naskh chain and factor (Word substitutes Times New Roman)', () => {
    for (const name of ['B Mitra', 'B Nazanin', 'B Titr', 'XB Zar', 'IRLotus', 'B Yekan']) {
      const chain = cssFontFamily(name)
      // Times before the subset: ASCII punctuation/digits take Times shapes as in Word
      expect(chain).toContain("'Times New Roman'")
      expect(chain).toContain("'Noto Naskh Arabic TNR'")
      expect(chain.indexOf("'Times New Roman'")).toBeLessThan(
        chain.indexOf("'Noto Naskh Arabic TNR'"),
      )
      expect(chain).toMatch(/,serif$/)
      expect(lineHeightFactor(name)).toBe(1.1499)
    }
  })

  it('does not capture CJK or Latin families', () => {
    expect(cssFontFamily('SimSun')).not.toContain('Arabic')
    expect(cssFontFamily('Calibri')).not.toMatch(/noto naskh|geeza/i)
    expect(cssFontFamily('Batang')).not.toContain('Arabic')
    expect(cssFontFamily('SomeCustomFont')).not.toContain('Arabic')
    expect(cssFontFamily('Bahnschrift')).not.toContain('Arabic')
    // unknown Western names substitute to Cambria (probe 2026-08-23); Bahnschrift
    // itself is an M365 cloud face Word renders real (hhea 1.2002)
    expect(lineHeightFactor('Squirrel Serif Probe')).toBe(1.1724)
    expect(lineHeightFactor('Bahnschrift')).toBe(1.2002)
  })
})

describe('textHasComplexScript', () => {
  it('detects Arabic, Hebrew and presentation forms', () => {
    expect(textHasComplexScript('مرحبا')).toBe(true)
    expect(textHasComplexScript('שלום')).toBe(true)
    expect(textHasComplexScript('ﻻ')).toBe(true)
  })

  it('detects Indic and Thai scripts (Word routes them through the cs slot)', () => {
    expect(textHasComplexScript('தமிழ்')).toBe(true)
    expect(textHasComplexScript('हिन्दी')).toBe(true)
    expect(textHasComplexScript('ไทย')).toBe(true)
  })

  it('is false for Latin and CJK', () => {
    expect(textHasComplexScript('hello 123')).toBe(false)
    expect(textHasComplexScript('\u4e2d\u6587')).toBe(false)
    expect(textHasComplexScript('かな한글')).toBe(false)
  })
})

describe('cssCsFontFamily', () => {
  it('cs="Calibri" keeps Arabic in the Calibri alias instead of the Geeza Pro system fallback', () => {
    const chain = cssCsFontFamily('Calibri', 'Calibri', 'Calibri')
    expect(chain).toBe("'Calibri','Carlito GO','Calibri Arabic GO','Noto Sans CJK SC',sans-serif")
    expect(chain).not.toMatch(/geeza/i)
  })

  it('cs chain leads; punct alias, ascii chain wins Latin letters, the system Times then the subset alias draw the Arabic', () => {
    expect(cssCsFontFamily('Arabic Typesetting', 'Calibri', 'Calibri')).toBe(
      "'Arabic Typesetting','Naskh Digits GO','Times Punct GO','Calibri','Carlito GO','Noto Sans CJK SC','Times New Roman','Liberation Serif','Noto Naskh Arabic TNR','Geeza Pro','Al Bayan','Calibri Arabic GO',sans-serif",
    )
  })

  it('Traditional Arabic cs run keeps the size-adjusted alias ahead of the Latin chain', () => {
    const chain = cssCsFontFamily('Traditional Arabic', 'Times New Roman')
    expect(chain.startsWith("'Traditional Arabic','Noto Naskh Arabic TA','Times New Roman'")).toBe(
      true,
    )
    expect(chain.indexOf("'Times New Roman'")).toBeLessThan(chain.indexOf("'Geeza Pro'"))
  })

  it('keeps a dual-slot base after the cs chain', () => {
    const chain = cssCsFontFamily('Amiri', 'Times New Roman', 'SimSun')
    expect(
      chain.startsWith(
        "'Amiri','Naskh Digits GO','Times Punct GO','Times New Roman','Liberation Serif'",
      ),
    ).toBe(true)
    expect(chain).toContain("'Times New Roman'")
    expect(chain).toContain("'SimSun'")
    expect(chain.indexOf("'SimSun'")).toBeLessThan(chain.indexOf("'Noto Naskh Arabic TNR'"))
    expect(chain.indexOf("'Times New Roman'")).toBeLessThan(chain.indexOf("'Geeza Pro'"))
  })

  it('non-Arabic cs font keeps head-then-base order', () => {
    const chain = cssCsFontFamily('David', 'Calibri', 'Calibri')
    expect(chain.startsWith("'David'")).toBe(true)
    expect(chain).toContain("'Calibri'")
  })

  it('cs-only run falls back to the plain cs chain', () => {
    expect(cssCsFontFamily('Noto Naskh Arabic')).toBe(
      "'Noto Naskh Arabic W','Geeza Pro','Al Bayan',serif",
    )
  })

  it('deduplicates shared families', () => {
    const chain = cssCsFontFamily('Noto Naskh Arabic', 'Noto Naskh Arabic')
    expect(chain.match(/'Noto Naskh Arabic W'/g)?.length).toBe(1)
  })
})

// ─── Footnote estimate model ──────────────────────────────────────────────

describe('noteRunStyle', () => {
  it('takes the leading text run font and the largest first-paragraph size', () => {
    expect(
      noteRunStyle([
        [
          { text: ' ' },
          { text: 'Source', sizeHalfPoints: 18, fontAscii: 'Times New Roman' },
          { text: ' 2023', sizeHalfPoints: 20 },
        ],
        [{ text: 'second para', sizeHalfPoints: 24, fontAscii: 'Arial' }],
      ]),
    ).toEqual({ fontFamily: 'Times New Roman', sizeHalfPoints: 20 })
  })

  it('leaves the style chain alone when the runs declare nothing', () => {
    expect(noteRunStyle([[{ text: 'plain' }]])).toEqual({})
    expect(noteRunStyle(undefined)).toEqual({})
  })

  it('a 9pt Times note reserves Times 9pt lines, not the 10pt Calibri style default', () => {
    const style = {
      sizeHalfPoints: 20,
      fontFamily: 'Calibri',
      ...noteRunStyle([[{ text: 'x', sizeHalfPoints: 18, fontAscii: 'Times New Roman' }]]),
    }
    expect(noteLineHeightPx(undefined, style)).toBeCloseTo(
      9 * (96 / 72) * lineHeightFactor('Times New Roman'),
      3,
    )
  })
})

describe('estimateFootnoteHeight / footnoteLineHeightPx', () => {
  it('footnoteLineHeightPx is the 10pt default-font single-line height', () => {
    expect(footnoteLineHeightPx(undefined)).toBeCloseTo(
      10 * (96 / 72) * lineHeightFactor('Calibri'),
      5,
    )
  })

  it('Latin estimate is a whole multiple of footnoteLineHeightPx (render line-height shares the value)', () => {
    const lineH = footnoteLineHeightPx(undefined)
    const short = estimateFootnoteHeight('note', 600, undefined)
    expect(short).toBeCloseTo(lineH, 5)
    const long = estimateFootnoteHeight('word '.repeat(80).trim(), 600, undefined)
    expect(long / lineH).toBeCloseTo(Math.round(long / lineH), 5)
    expect(long).toBeGreaterThan(short)
  })

  it('docGrid line pitch snaps estimate and line height together', () => {
    const docGrid = { type: 'lines' as const, linePitch: 312 }
    const lineH = footnoteLineHeightPx(docGrid)
    expect(lineH).toBeCloseTo(312 * TWIPS_TO_PX, 5)
    expect(estimateFootnoteHeight('note', 600, docGrid)).toBeCloseTo(lineH, 5)
  })
})

describe('justifySymbolRanges', () => {
  it('flags the non-CJK symbols Chromium justifies like ideographs', () => {
    expect(isChromiumCjkSymbol(0x2116)).toBe(true)
    expect(isChromiumCjkSymbol(0x2103)).toBe(true)
    expect(isChromiumCjkSymbol(0x2460)).toBe(true)
    expect(isChromiumCjkSymbol(0x2160)).toBe(true)
    expect(isChromiumCjkSymbol(0x2022)).toBe(false)
    expect(isChromiumCjkSymbol(0x41)).toBe(false)
    expect(isChromiumCjkSymbol(0x4e00)).toBe(false)
    expect(justifySymbolRanges('за № 470-EL')).toEqual([{ from: 3, to: 4 }])
    expect(justifySymbolRanges('plain text 12%')).toEqual([])
  })
})

describe('Latin faces probed 2026-09-17 (Word for Mac, 10/11/12pt single spacing)', () => {
  it('renders the M365 cloud faces real at their hhea totals', () => {
    expect(lineHeightFactor('Roboto')).toBe(1.1719)
    expect(lineHeightFactor('Montserrat')).toBe(1.219)
    expect(lineHeightFactor('Georgia Pro')).toBe(0.9731)
    expect(lineHeightFactor('Georgia')).toBe(1.1362)
    expect(lineHeightFactor('Calibri Light')).toBe(1.2207)
  })
})

describe('mixedLatinLineFactor', () => {
  it('unions the faces on a line at max ascent + max descent (Word probe 2026-11-07)', () => {
    // Century Gothic 10pt title + Calibri 10pt page number: 14.64 at 1.15 (CG alone 14.1)
    expect(mixedLatinLineFactor(['Century Gothic', 'Calibri'])).toBe(1.2745)
    // Calibri's box covers Times / Georgia entirely: stays Calibri's single line
    expect(mixedLatinLineFactor(['Times New Roman', 'Calibri'])).toBe(1.2207)
    expect(mixedLatinLineFactor(['Calibri', 'Georgia'])).toBe(1.2207)
    // Century Gothic + Cambria: 1.0059 + 0.2222 (Word 14.11 vs 14.1 alone)
    expect(mixedLatinLineFactor(['Century Gothic', 'Cambria'])).toBe(1.2281)
    // a single face keeps its own factor (line gap included)
    expect(mixedLatinLineFactor(['Times New Roman'])).toBe(lineHeightFactor('Times New Roman'))
  })
})

describe('symbolBulletLinePt', () => {
  it('lifts a bullet line to Symbol ascent + text descent (Word probe 2026-09-17)', () => {
    // Aptos 10pt text, Symbol bullet at the 10pt run size: 10.054 + 2.817
    expect(symbolBulletLinePt('Symbol', 10, 'Aptos', 10)).toBe(12.871)
    // Cambria 11pt text + Symbol 11pt: 11.059 + 2.444 (Word 15.36-15.6 at 1.15)
    expect(symbolBulletLinePt('Symbol', 11, 'Cambria', 11)).toBe(13.504)
    expect(symbolBulletLinePt('Symbol', 12, null, 12)).toBe(15.065)
  })
  it('stands an East Asian bullet face on its hhea ascent plus half its x1.3 leading (Word probe 2026-11-02)', () => {
    // Malgun Gothic bullet on Times New Roman 11pt: 1.2886 x 11 + 0.2163 x 11 (Word 16.56)
    expect(symbolBulletLinePt('\ub9d1\uc740 \uace0\ub515', 11, 'Times New Roman', 11)).toBe(16.546)
    expect(symbolBulletLinePt('Malgun Gothic', 11, 'Times New Roman', 11)).toBe(16.546)
    // Batang / Gulim 1.0098 x 11 + 2.38 (Word 13.44)
    expect(symbolBulletLinePt('\ubc14\ud0d5', 11, 'Times New Roman', 11)).toBe(13.472)
    expect(symbolBulletLinePt('Gulim', 11, 'Times New Roman', 11)).toBe(13.472)
    // the text already stands in the same face: no lift
    expect(symbolBulletLinePt('Malgun Gothic', 11, 'Malgun Gothic', 11)).toBeNull()
    expect(markerFaceLifts('Malgun Gothic')).toBe(true)
    expect(markerFaceLifts('Times New Roman')).toBe(false)
    expect(markerFaceLifts('Arial Unicode MS')).toBe(false)
  })
  it('leaves lines alone when the text face is as tall as the bullet face', () => {
    expect(symbolBulletLinePt('Wingdings', 11, 'Calibri', 11)).toBeNull()
    expect(symbolBulletLinePt('Webdings', 12, 'Times New Roman', 12)).toBeNull()
    expect(symbolBulletLinePt('Symbol', 11, 'Segoe UI', 11)).toBeNull()
    expect(symbolBulletLinePt('Courier New', 11, 'Calibri', 11)).toBeNull()
    expect(symbolBulletLinePt('Symbol', 0, 'Calibri', 11)).toBeNull()
  })
})

describe('wordMetricAliasFace', () => {
  it('names the Office-private CJK faces that carry a Word metric alias', () => {
    expect(wordMetricAliasFace('DengXian')).toBe('DengXian GO')
    expect(wordMetricAliasFace('\u7b49\u7ebf Light')).toBe('DengXian GO')
    expect(wordMetricAliasFace('PMingLiU')).toBe('PMingLiU GO')
    expect(wordMetricAliasFace('\u65b0\u7d30\u660e\u9ad4')).toBe('PMingLiU GO')
    expect(wordMetricAliasFace('MingLiU')).toBe('PMingLiU GO')
    expect(wordMetricAliasFace('SimSun')).toBeNull()
    expect(wordMetricAliasFace('Calibri')).toBeNull()
  })
})

describe('balancedSpaceOffsets', () => {
  const H = '\ud55c\uae00' // two hangul syllables
  const JAMO = '\u3131' // compatibility jamo

  it('flags a U+0020 with an East Asian neighbour on either side', () => {
    expect(balancedSpaceOffsets(`${H} ${H}`)).toEqual([2])
    expect(balancedSpaceOffsets(`${H} A`)).toEqual([2])
    expect(balancedSpaceOffsets(`A ${H}`)).toEqual([1])
    expect(balancedSpaceOffsets(`${JAMO} 1`)).toEqual([1])
    expect(balancedSpaceOffsets('\u6f22 \u5b57')).toEqual([1])
    expect(balancedSpaceOffsets('\u3042 \u3044 \u30a2')).toEqual([1, 3])
    expect(balancedSpaceOffsets('\u3002 A')).toEqual([1])
    expect(balancedSpaceOffsets('\uff08 A')).toEqual([1])
  })

  it('flags every space of a run of two or more, whatever surrounds it', () => {
    expect(balancedSpaceOffsets(`${H}  ${H}`)).toEqual([2, 3])
    expect(balancedSpaceOffsets('AB  CD')).toEqual([2, 3])
    expect(balancedSpaceOffsets('AB   CD')).toEqual([2, 3, 4])
    expect(balancedSpaceOffsets('A ', '', ' B')).toEqual([1])
    expect(balancedSpaceOffsets(' B', 'A ')).toEqual([0])
  })

  it('leaves a lone space between Latin letters, digits or ASCII punctuation alone', () => {
    expect(balancedSpaceOffsets('A B 1 2')).toEqual([])
    expect(balancedSpaceOffsets('a.b, c;d: e')).toEqual([])
    expect(balancedSpaceOffsets(`${H}, A`)).toEqual([])
    expect(balancedSpaceOffsets(`A (${H})`)).toEqual([])
    expect(balancedSpaceOffsets(`${H}\u00a0${H}`)).toEqual([])
  })

  it('reads the neighbour across the text edges', () => {
    expect(balancedSpaceOffsets(' A', H)).toEqual([0])
    expect(balancedSpaceOffsets('A ', '', H)).toEqual([1])
    expect(balancedSpaceOffsets(' A', 'B')).toEqual([])
    expect(balancedSpaceOffsets('A ', 'B', '')).toEqual([])
  })
})

describe('runLatinFactorFaces', () => {
  const arabic = 'كريم حسن'
  it('sizes a complex-script run by its cs face instead of the ascii face', () => {
    expect(runLatinFactorFaces(arabic, 'Calibri', 'Arial')).toEqual(['Arial'])
    const runs: Run[] = [{ text: arabic, fontAscii: 'Calibri', csFont: 'Arial' }]
    expect(latinParaFactor(layoutParaOfRuns(runs, arabic, null), 'var(--x)')).toBe('1.1499')
  })
  it('keeps the ascii face for Latin letters sharing the run and without a cs face', () => {
    expect(runLatinFactorFaces(`${arabic} J1`, 'Calibri', 'Arial')).toEqual(['Arial', 'Calibri'])
    expect(runLatinFactorFaces(arabic, 'Calibri', undefined)).toEqual(['Calibri'])
    expect(runLatinFactorFaces('plain', 'Calibri', 'Arial')).toEqual(['Calibri'])
  })
})

describe('charScaleEm', () => {
  it('shares the measured average advance of the face per character, the glyph-mix estimate without one', () => {
    // flat 0.52em estimate: 5% of 0.52
    expect(charScaleEm('to', 105)).toBe(0.026)
    // heuristic Times advances: t 0.32 + o 0.52 -> 0.42em average
    expect(charScaleEm('to', 105, { fontAscii: 'Times New Roman' })).toBe(0.021)
    expect(charScaleEm('to', 105, { font: 'Times New Roman', bold: true })).toBe(0.022)
    expect(charScaleEm('to', 90, { fontAscii: 'Times New Roman' })).toBe(-0.042)
    // a run that inherits its face from the style measures with the resolved one
    expect(
      charScaleEm('to', 105, {
        effective: { fonts: { ascii: 'Times New Roman' }, sizeHalfPoints: 21, bold: false },
      }),
    ).toBe(0.021)
    expect(
      runLetterSpacingCss({ text: 'to', charScalePct: 105, fontAscii: 'Times New Roman' }),
    ).toBe('0.021em')
  })
})

describe('character-scaled Times runs (w:w != 100) take the 1.107 hhea box', () => {
  it('scaledLatinLineFactor: Times / Liberation Serif only', () => {
    expect(scaledLatinLineFactor('Times New Roman')).toBe(1.107)
    expect(scaledLatinLineFactor('Liberation Serif')).toBe(1.107)
    expect(scaledLatinLineFactor('Arial')).toBe(latinLineFactor('Arial'))
    expect(scaledLatinLineFactor('Calibri')).toBe(latinLineFactor('Calibri'))
  })
  it('latinParaFactor: declared Times at 105% is 1.107, inherited runs take the scaled style var', () => {
    const scaled: Run[] = [
      { text: 'In Japan, a dedicated', fontAscii: 'Times New Roman', charScalePct: 105 },
    ]
    expect(
      latinParaFactor(layoutParaOfRuns(scaled, 'In Japan, a dedicated', null), 'var(--x)'),
    ).toBe('1.107')
    const plain: Run[] = [{ text: 'In Japan', fontAscii: 'Times New Roman', charScalePct: 100 }]
    expect(latinParaFactor(layoutParaOfRuns(plain, 'In Japan', null), 'var(--x)')).toBe('1.1499')
    const latin = 'var(--doc-line-factor-latin,1.2)'
    const inherited: Run[] = [
      { text: 'In Japan, ', charScalePct: 105 },
      { text: 'a dedicated', charScalePct: 105 },
    ]
    expect(latinParaFactor(layoutParaOfRuns(inherited, 'In Japan, a dedicated', null), latin)).toBe(
      'var(--doc-line-factor-latin-scaled,var(--doc-line-factor-latin,1.2))',
    )
    const mixed: Run[] = [{ text: 'In Japan, ', charScalePct: 105 }, { text: 'a dedicated' }]
    expect(latinParaFactor(layoutParaOfRuns(mixed, 'In Japan, a dedicated', null), latin)).toBe(
      latin,
    )
  })
})

describe('hangul under an empty EA slot resolved to a non-Korean face', () => {
  const msGothic = 'ＭＳ ゴシック'
  it('krLineFactor: a Japanese face lays hangul at the Malgun fallback height', () => {
    expect(krLineFactor(msGothic)).toBe(1.7291)
    expect(krLineFactor('MS Mincho')).toBe(1.7291)
    expect(krLineFactor('SimSun')).toBe(1.3)
  })
  it('emptyEaSlotHangulFactor applies to hangul text only, never to a Korean face', () => {
    expect(emptyEaSlotHangulFactor(msGothic, '\ud55c\uae00')).toBe(1.7291)
    expect(emptyEaSlotHangulFactor(msGothic, 'ひらがな')).toBeNull()
    expect(emptyEaSlotHangulFactor('SimSun', '\ud55c\uae00')).toBe(1.3)
    expect(emptyEaSlotHangulFactor('Malgun Gothic', '한글')).toBeNull()
    expect(emptyEaSlotHangulFactor('Calibri', '한글')).toBeNull()
  })
  it('paraLineFactor: an empty-slot MS Gothic run with hangul takes the fallback factor', () => {
    const text = '한글 테스트'
    const run: Run = { text, font: msGothic, fontAscii: 'Calibri', eaSlotEmpty: true }
    const factor = (runs: Run[], t: string) => paraLineFactor(layoutParaOfRuns(runs, t, null))
    expect(factor([run], text)).toBe('1.7291')
    const kana = 'ひらがな'
    expect(factor([{ ...run, text: kana }], kana)).toBe('var(--doc-line-factor-cjk,1.7)')
  })
})

describe('krNoBreakOffsets across run boundaries', () => {
  it('a seam on the run boundary is offset 0 when the previous run ends the pair', () => {
    expect(krNoBreakOffsets('이 다', '5,000원)')).toEqual([0])
    expect(krNoBreakOffsets('·무게', '색')).toEqual([0, 1])
    expect(krNoBreakOffsets('아내', '[3]')).toEqual([0])
  })
  it('no previous text or a space before leaves offset 0 alone', () => {
    expect(krNoBreakOffsets('이다')).toEqual([])
    expect(krNoBreakOffsets('이다', '원) ')).toEqual([])
  })
})

describe('note separator row', () => {
  it('is the separator paragraph line box plus its spacing (bare separator under Normal Cambria 11 line 288 after 140)', () => {
    const row = noteSeparatorRow(undefined, {
      sizeHalfPoints: 22,
      fontFamily: 'Cambria',
      lineRule: 'auto',
      lineRawTwips: 288,
      spaceBeforeTwips: 0,
      spaceAfterTwips: 140,
    })
    // Word probe 2026-11-07: 15.5pt line + 7pt after = 22.5pt
    expect(row.heightPx / (96 / 72)).toBeCloseTo(22.5, 0)
    expect(row.rulePx).toBeGreaterThan(0)
    expect(row.rulePx).toBeLessThan(row.heightPx)
  })

  it('falls back to the default row without a separator paragraph', () => {
    expect(noteSeparatorRow(undefined).heightPx).toBe(FOOTNOTE_SEPARATOR_H)
  })
})
