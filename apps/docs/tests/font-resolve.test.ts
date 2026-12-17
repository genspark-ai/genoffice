import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'

import {
  prefetchFaces,
  resolveDeclaredFace,
  setFontMetricsPlatform,
  setFontMetricsProvider,
  setResolverFontTable,
} from '../src/renderer/font-resolve'
import {
  cjkDeclaredLineFactor,
  cssFontFamily,
  lineHeightFactor,
  setDocFontTable,
  tableLineHeightFactor,
} from '../src/renderer/text-layout/font-rules'

beforeEach(() => {
  setDocFontTable(null)
  globalThis.__fontResolveDiff = []
})

afterEach(() => {
  setFontMetricsProvider(undefined)
  setFontMetricsPlatform(undefined)
})

const flush = () => new Promise((r) => setTimeout(r, 0))

describe('Latin cutover', () => {
  it('derives the factors whose table entries were deleted from word-faces.json', () => {
    for (const [name, factor] of [
      ['Poppins', 1.5],
      ['Montserrat', 1.219],
      ['Montserrat Medium', 1.219],
      ['Segoe UI', 1.3301],
      ['Segoe UI Semibold', 1.3301],
      ['Merriweather', 1.257],
      ['Sakkal Majalla', 1.3965],
      ['Lucida Handwriting', 1.3794],
      ['Lucida Console', 1.0],
      ['DM Sans', 1.302],
      ['Lato', 1.2],
      ['Helvetica Neue', 1.193],
      ['Nirmala UI', 1.3301],
      ['Symbol', 1.2251],
      ['Wingdings', 1.1099],
      ['Wingdings 2', 1.0542],
      ['Wingdings 3', 1.1387],
      ['Webdings', 1.0],
    ] as const) {
      expect(lineHeightFactor(name), name).toBe(factor)
    }
  })

  it('lays out a face Word ships that the table never probed for real', () => {
    setDocFontTable([{ name: 'Mangal', panose: '00000400000000000000' }])
    expect(tableLineHeightFactor('Mangal')).toBe(1.2207)
    expect(lineHeightFactor('Mangal')).toBe(1.6797)
    expect(lineHeightFactor('Garamond')).toBe(1.125)
  })

  it('keeps a pinned table value the resolver disagrees with and records the diff', () => {
    // probe 2026-11-09: Georgia follows the resolver, Helvetica stays pinned at 1.2 (macOS hhea 1.0)
    expect(lineHeightFactor('Georgia')).toBe(1.1362)
    expect(lineHeightFactor('Helvetica')).toBe(1.2)
    expect(globalThis.__fontResolveDiff).toEqual(
      expect.arrayContaining([
        expect.objectContaining({ name: 'Helvetica', legacy: 1.2, resolver: 1 }),
      ]),
    )
  })

  it('East Asian faces take hhea (ascent + descent) x 1.3 (probe 2026-10-22)', () => {
    expect(lineHeightFactor('Malgun Gothic')).toBe(1.7291)
    expect(lineHeightFactor('SimSun')).toBe(1.3)
    expect(lineHeightFactor('Arial Unicode MS')).toBe(1.7417)
    setDocFontTable([{ name: 'Mont', panose: '00000700' }])
    expect(lineHeightFactor('Mont')).toBe(1.2207)
    expect(resolveDeclaredFace('Mont')?.substituted).toBe(true)
  })

  it('paces a kana-named face routed by its fontTable altName as the alias (corpus 2026-11-03)', () => {
    const hiragino = '\u30d2\u30e9\u30ae\u30ce\u89d2\u30b4 Pro W3'
    expect(lineHeightFactor(hiragino)).toBe(1.4327)
    setDocFontTable([{ name: hiragino, altName: 'Cambria', charset: '00', family: 'roman' }])
    expect(lineHeightFactor(hiragino)).toBe(1.1724)
    expect(resolveDeclaredFace(hiragino)?.family).toBe('Cambria')
  })

  it('leads David with the advance-matched stand-in', () => {
    expect(cssFontFamily('David')).toMatch(/^'David','David GO',/)
    expect(lineHeightFactor('David')).toBe(0.9839)
  })

  it('reads the fontTable through setDocFontTable', () => {
    setResolverFontTable([{ name: 'Montserrat-Bold', altName: 'Times New Roman' }])
    expect(resolveDeclaredFace('Montserrat-Bold')?.family).toMatch(/^times new roman$/i)
    setDocFontTable([{ name: 'Montserrat-Bold', altName: 'Georgia' }])
    expect(resolveDeclaredFace('Montserrat-Bold')?.family).toMatch(/^georgia$/i)
  })
})

describe('installed index failures', () => {
  // Helvetica Neue is only in the macOS snapshot: the chain must not reach it once the IPC failed
  const rejecting = (family: string) =>
    family === 'helvetica neue' ? Promise.reject(new Error('ipc down')) : Promise.resolve(null)

  it('a rejected lookup is cached as unknown and the table answers', async () => {
    const ipc = vi.fn(rejecting)
    setFontMetricsProvider(ipc)
    expect(lineHeightFactor('Helvetica Neue')).toBe(1.193) // snapshot stands in while in flight
    await flush()
    // once the index says "not installed" the name is missing: Word's Helvetica* -> Arial
    // prefix row (probe 2026-11-08) answers, not the snapshot and not the Calibri table
    expect(tableLineHeightFactor('Helvetica Neue')).not.toBe(1.193)
    for (let i = 0; i < 3; i++) expect(lineHeightFactor('Helvetica Neue')).toBe(1.1499)
    expect(resolveDeclaredFace('Helvetica Neue')).toMatchObject({
      family: 'Arial',
      substituted: true,
    })
    await prefetchFaces(['Helvetica Neue'])
    expect(ipc.mock.calls.filter(([f]) => f === 'helvetica neue')).toHaveLength(1)
  })

  it('an answer only drops the cached faces whose chain touched the family', async () => {
    setFontMetricsProvider(rejecting)
    resolveDeclaredFace('Verdana')
    await flush()
    const verdana = resolveDeclaredFace('Verdana')
    expect(verdana?.path).toEqual(['verdana'])
    resolveDeclaredFace('Helvetica Neue')
    await flush()
    expect(resolveDeclaredFace('Verdana')).toBe(verdana)
    expect(resolveDeclaredFace('Helvetica Neue')?.source).not.toBe('system')
  })
})

describe('installed Noto Han regional face', () => {
  // Noto Sans JP installed: hhea 1160/-288, EA code pages
  const notoJp = {
    unitsPerEm: 1000,
    hheaAscender: 1160,
    hheaDescender: -288,
    hheaLineGap: 0,
    typoAscender: 880,
    typoDescender: -120,
    typoLineGap: 0,
    winAscent: 1160,
    winDescent: 288,
    useTypoMetrics: false,
    xAvgCharWidth: 500,
    codePageRange1: 0x60060107,
  }

  it('lays out at its own hhea x 1.3 instead of the missing-face SimSun/Cambria pins', async () => {
    setFontMetricsProvider((f) => Promise.resolve(f === 'noto sans jp' ? notoJp : null))
    await prefetchFaces(['Noto Sans JP', 'Noto Sans SC'])
    expect(lineHeightFactor('Noto Sans JP')).toBe(1.8824)
    expect(cjkDeclaredLineFactor('Noto Sans JP')).toBe(1.8824)
    expect(cjkDeclaredLineFactor('Noto Sans SC')).toBe(1.3)
  })
})

describe('installed Latin OS/2 win metrics', () => {
  // Book Antiqua Regular (BKANT.TTF): hhea 1891/-578/0 (1.2056), win 1967/578 (1.2427)
  const bookAntiqua = {
    unitsPerEm: 2048,
    hheaAscender: 1891,
    hheaDescender: -578,
    hheaLineGap: 0,
    typoAscender: 1621,
    typoDescender: -570,
    typoLineGap: 0,
    winAscent: 1967,
    winDescent: 578,
    useTypoMetrics: false,
    xAvgCharWidth: 912,
    codePageRange1: 0x0000001f,
  }

  it('uses OS/2 win metrics on Windows when USE_TYPO_METRICS is off and win exceeds hhea', async () => {
    setFontMetricsPlatform('Win32')
    setFontMetricsProvider((f) => Promise.resolve(f === 'book antiqua' ? bookAntiqua : null))
    await prefetchFaces(['Book Antiqua'])
    expect(lineHeightFactor('Book Antiqua')).toBe(2545 / 2048)
  })

  it('keeps hhea metrics on non-Windows platforms and uses win metrics on Windows', async () => {
    setFontMetricsProvider((f) => Promise.resolve(f === 'book antiqua' ? bookAntiqua : null))

    setFontMetricsPlatform('MacIntel')
    await prefetchFaces(['Book Antiqua'])
    expect(lineHeightFactor('Book Antiqua')).toBe(2469 / 2048)

    setFontMetricsPlatform('Linux x86_64')
    await prefetchFaces(['Book Antiqua'])
    expect(lineHeightFactor('Book Antiqua')).toBe(2469 / 2048)

    setFontMetricsPlatform('Win32')
    await prefetchFaces(['Book Antiqua'])
    expect(lineHeightFactor('Book Antiqua')).toBe(2545 / 2048)
  })

  it('keeps hhea metrics on Windows when USE_TYPO_METRICS is set', async () => {
    setFontMetricsPlatform('Win32')
    setFontMetricsProvider((f) =>
      Promise.resolve(f === 'book antiqua' ? { ...bookAntiqua, useTypoMetrics: true } : null),
    )
    await prefetchFaces(['Book Antiqua'])
    expect(lineHeightFactor('Book Antiqua')).toBe(2469 / 2048)
  })

  it('keeps hhea metrics on Windows when hhea already equals or exceeds win', async () => {
    setFontMetricsPlatform('Win32')
    // Times New Roman: hhea (1825 + 443 + 87) / 2048 = 1.1499 > win (1825 + 443) / 2048 = 1.1074
    const tnr = {
      unitsPerEm: 2048,
      hheaAscender: 1825,
      hheaDescender: -443,
      hheaLineGap: 87,
      typoAscender: 1491,
      typoDescender: -431,
      typoLineGap: 307,
      winAscent: 1825,
      winDescent: 443,
      useTypoMetrics: false,
      xAvgCharWidth: 821,
      codePageRange1: 0x0000001f,
    }
    setFontMetricsProvider((f) => Promise.resolve(f === 'times new roman' ? tnr : null))
    await prefetchFaces(['Times New Roman'])
    // the exact total, not 1.1499: a cut factor lays a 12pt double line half a Blink unit short
    expect(lineHeightFactor('Times New Roman')).toBe(2355 / 2048)
  })
})
