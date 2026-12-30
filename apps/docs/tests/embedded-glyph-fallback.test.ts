import { afterEach, describe, expect, it } from 'vitest'
import {
  embeddedFaceLoaded,
  fallbackGlyphLineFactor,
  fallbackGlyphRanges,
  setEmbeddedGlyphCoverage,
} from '../src/renderer/line-metrics'

const FACE = 'ABCDEF+Fixture Sans'

describe('symbols an embedded face carries (genoffice#3495)', () => {
  afterEach(() => setEmbeddedGlyphCoverage([]))

  it('stay in the run face instead of the symbol fallback', () => {
    expect(fallbackGlyphRanges('\u2611', FACE)).toEqual([{ from: 0, to: 1, kind: 'segoe' }])
    setEmbeddedGlyphCoverage([{ family: FACE, codePoints: [[0x2611, 0x2611]] }])
    expect(fallbackGlyphRanges('\u2611 \u2610', FACE.toLowerCase())).toEqual([
      { from: 2, to: 3, kind: 'segoe' },
    ])
    expect(fallbackGlyphLineFactor('\u2611', FACE)).toBeNull()
  })

  it('leave other faces and emoji presentation alone', () => {
    setEmbeddedGlyphCoverage([{ family: FACE, codePoints: [[0x2611, 0x2611]] }])
    expect(fallbackGlyphRanges('\u2611', 'Calibri')).toEqual([{ from: 0, to: 1, kind: 'segoe' }])
    expect(fallbackGlyphRanges('\u2611\ufe0f', FACE)).toEqual([{ from: 0, to: 2, kind: 'emoji' }])
  })

  it('stay in a face the run inherits', () => {
    setEmbeddedGlyphCoverage([{ family: FACE, codePoints: [[0x2611, 0x2611]] }])
    expect(fallbackGlyphRanges('\u2611', null, FACE)).toEqual([])
  })

  it('lend a line no fallback box in a face the run inherits', () => {
    expect(fallbackGlyphLineFactor('\u2611', null, FACE)).not.toBeNull()
    setEmbeddedGlyphCoverage([{ family: FACE, codePoints: [[0x2611, 0x2611]] }])
    expect(fallbackGlyphLineFactor('\u2611', null, FACE)).toBeNull()
  })

  it('fall back when one cut of the family lacks the glyph', () => {
    setEmbeddedGlyphCoverage([
      { family: FACE, codePoints: [[0x2610, 0x2611]] },
      { family: FACE, codePoints: [[0x2610, 0x2610]] },
    ])
    expect(fallbackGlyphRanges('\u2610\u2611', FACE)).toEqual([{ from: 1, to: 2, kind: 'segoe' }])
  })

  it('know a loaded face whose glyph table could not be read', () => {
    setEmbeddedGlyphCoverage([{ family: FACE }])
    expect(embeddedFaceLoaded(FACE.toUpperCase())).toBe(true)
    expect(embeddedFaceLoaded('Calibri')).toBe(false)
    expect(fallbackGlyphRanges('\u2611', FACE)).toEqual([{ from: 0, to: 1, kind: 'segoe' }])
  })
})
