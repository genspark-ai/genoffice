/** The samples Word draws in its dialogs follow the fields and never leave their sheet. */
import { describe, expect, it } from 'vitest'
import type { SectionSettings, StyleInfo } from '@genoffice/docx-engine'
import {
  pageNumberSide,
  pageSamples,
  paragraphSampleStyle,
  repeatPhrase,
  type ParagraphSample,
} from '../src/renderer/components/dialog-preview'
import { sampleLineStyle, tableSample } from '../src/renderer/components/table-preview'
import {
  authoritiesSpec,
  DEFAULT_SPECS,
  indexSpec,
  tocOptionsOf,
  tocSpec,
} from '../src/renderer/editor/index-tables'
import type { TFunc } from '../src/renderer/i18n/locale'

const PARA: ParagraphSample = {
  align: 'left',
  sizePt: 11,
  spaceBefore: 0,
  spaceAfter: 0,
  lineSpacing: null,
  pageWidth: 12240,
}
const look = (patch: Partial<ParagraphSample> = {}) => paragraphSampleStyle({ ...PARA, ...patch })
const num = (v: unknown) => parseFloat(String(v))

describe('paragraph sample', () => {
  it('takes the indents as shares of the text width', () => {
    const s = look({ indentLeft: 936, indentRight: 1872, firstLine: -468 })
    expect(num(s.marginInlineStart)).toBeCloseTo(10)
    expect(num(s.marginInlineEnd)).toBeCloseTo(20)
    expect(num(s.textIndent)).toBeCloseTo(-5)
  })

  it('spreads the lines and pushes the neighbours away', () => {
    const line = (patch: Partial<ParagraphSample>) => num(look(patch).lineHeight)
    expect(line({ lineSpacing: 1.5 })).toBeCloseTo(1.5 * line({}))
    expect(line({ lineSpacing: 2 })).toBeGreaterThan(line({ lineSpacing: 1.5 }))
    expect(line({ lineRule: 'exact', lineRawTwips: 480 })).toBeGreaterThan(line({}))
    expect(line({ lineRule: 'atLeast', lineRawTwips: 20 })).toBe(line({}))
    expect(look({ spaceBefore: 12 }).marginTop).toBeGreaterThan(0)
    expect(look({ spaceAfter: 400 }).marginBottom).toBeLessThanOrEqual(20)
  })

  it('keeps room for the text whatever the fields hold', () => {
    for (const v of [NaN, Infinity, -99999, 99999]) {
      const s = look({
        indentLeft: v,
        indentRight: v,
        firstLine: v,
        sizePt: v,
        spaceBefore: v,
        spaceAfter: v,
        lineSpacing: v,
        pageWidth: v,
      })
      const [start, end, first] = [s.marginInlineStart, s.marginInlineEnd, s.textIndent].map(num)
      expect(start + end + Math.max(0, first)).toBeLessThanOrEqual(85.001)
      expect(start + Math.min(0, first)).toBeGreaterThanOrEqual(-4.001)
      expect(num(s.lineHeight)).toBeGreaterThan(0)
      expect(num(s.fontSize)).toBeLessThanOrEqual(24)
    }
  })

  it('repeats a phrase with spaces only where the script has them', () => {
    expect(repeatPhrase('\u524d\u4e00\u6bb5\u843d', 8)).toBe('\u524d\u4e00\u6bb5\u843d'.repeat(2))
    expect(repeatPhrase('Sample text', 12)).toBe('Sample text Sample text')
  })
})

const LETTER: SectionSettings = {
  pageWidth: 12240,
  pageHeight: 15840,
  orientation: 'portrait',
  marginTop: 1440,
  marginRight: 1440,
  marginBottom: 1440,
  marginLeft: 1440,
  pageBorder: false,
  columns: 1,
}
const BOX = { width: 130, height: 130 }
const page = (patch: Partial<SectionSettings> = {}, pages = [1], mirror = false) =>
  pageSamples({ ...LETTER, ...patch }, pages, BOX, mirror)

describe('page sample', () => {
  it('follows the paper and its orientation', () => {
    expect(page()[0].h).toBeGreaterThan(page()[0].w)
    const [wide] = page({ pageWidth: 15840, pageHeight: 12240 })
    expect(wide.w).toBeGreaterThan(wide.h)
  })

  it('swaps the margins and the gutter on the facing page', () => {
    const [even, odd] = page({ marginLeft: 3600, marginRight: 720, gutter: 720 }, [2, 3], true)
    const inset = (p: typeof even) => p.lines[1].x - p.x
    expect(inset(odd)).toBeGreaterThan(inset(even))
    expect(even.gutter!.x + even.gutter!.w).toBe(even.x + even.w)
    expect(odd.gutter!.x).toBe(odd.x)
    expect(page({ gutter: 720, gutterAtTop: true })[0].gutter!.w).toBe(page()[0].w)
  })

  it('places a page that is not full by its vertical alignment', () => {
    const lines = (vAlign: SectionSettings['vAlign']) => page({ vAlign })[0].lines
    const top = lines('top')[0].y
    expect(lines('center')[0].y).toBeGreaterThan(top)
    expect(lines('bottom')[0].y).toBeGreaterThan(lines('center')[0].y)
    expect(lines('both')[0].y).toBe(top)
    expect(lines('both').at(-1)!.y).toBe(lines('bottom').at(-1)!.y)
  })

  it('draws the columns, their widths and the line between them', () => {
    const [two] = page({ columns: 2, colSep: true })
    expect(new Set(two.lines.map((l) => l.x)).size).toBeGreaterThan(2)
    expect(two.rules).toHaveLength(1)
    const [left] = page({ columns: 2, colWidths: [2640, 6000], colEqualWidth: false })
    const widest = (from: number, to: number) =>
      Math.max(...left.lines.filter((l) => l.x >= from && l.x < to).map((l) => l.w))
    const split = left.x + left.w * 0.35
    expect(widest(0, split)).toBeLessThan(widest(split, 999))
  })

  it('fills the columns with even lines when plain', () => {
    const [p] = pageSamples({ ...LETTER, columns: 2 }, [1], BOX, false, true)
    expect(new Set(p.lines.map((l) => l.x)).size).toBe(2)
    expect(p.lines.length).toBeGreaterThan(page({ columns: 2 })[0].lines.length)
  })

  it('draws every column asked for, however narrow', () => {
    const [p] = page({ columns: 12, colSep: true, pageWidth: 15840, pageHeight: 12240 })
    expect(p.rules).toHaveLength(11)
  })

  it('turns the lines of vertical text', () => {
    const [bar] = page({ textDirection: 'tbRl' })[0].lines
    expect(bar.h).toBeGreaterThan(bar.w)
  })

  it('stays on the paper whatever the fields hold', () => {
    const odd = [NaN, 0, -5000, 9000, 99999]
    for (const v of odd)
      for (const patch of [
        { marginLeft: v },
        { marginTop: v, vAlign: 'both' as const },
        { gutter: v },
        { columns: v },
        { columns: 12, colSep: true, colSpace: v },
        { pageWidth: v },
        { marginLeft: v, textDirection: 'btLr', columns: 3 },
      ])
        for (const p of page(patch, [2, 3], true))
          for (const b of [...p.lines, ...p.rules, ...(p.gutter ? [p.gutter] : [])]) {
            expect(b.x).toBeGreaterThanOrEqual(p.x - 1)
            expect(b.y).toBeGreaterThanOrEqual(p.y - 1)
            expect(b.x + b.w).toBeLessThanOrEqual(p.x + p.w + 1)
            expect(b.y + b.h).toBeLessThanOrEqual(p.y + p.h + 1)
          }
  })

  it('puts an inside number at the binding side', () => {
    expect(pageNumberSide('inside', 1)).toBe('left')
    expect(pageNumberSide('inside', 2)).toBe('right')
    expect(pageNumberSide('outside', 2)).toBe('left')
    expect(pageNumberSide('center', 2)).toBe('center')
  })
})

const t = ((key: string, vars?: { n?: number }) => key + (vars?.n ?? '')) as TFunc

describe('table samples', () => {
  it('list the levels of the table of contents and drop their pages', () => {
    const options = tocOptionsOf(DEFAULT_SPECS.toc)
    const levels = tableSample('toc', tocSpec({ ...options, levels: 5 }), t)
    expect(levels.lines.map((l) => l.level)).toEqual([1, 2, 3, 4, 5])
    expect(levels.pageSep).toBeUndefined()
    const bare = tableSample('toc', tocSpec({ ...options, pageNumbers: false }), t)
    expect(bare.lines.every((l) => l.noPage)).toBe(true)
    expect(tableSample('toc', tocSpec({ ...options, rightAlign: false }), t).pageSep).toBe(' ')
  })

  it('run the index subentries in and keep its columns', () => {
    const options = {
      runIn: true,
      accented: false,
      rightAlign: false,
      leader: 'dot' as const,
      columns: 3,
    }
    const run = tableSample('index', indexSpec(options), t)
    const indented = tableSample('index', indexSpec({ ...options, runIn: false }), t)
    expect(run.columns).toBe(3)
    expect(run.lines.length).toBeLessThan(indented.lines.length)
  })

  it('keep to one category and say passim', () => {
    const options = {
      category: 3,
      passim: true,
      keepFormatting: false,
      leader: 'dot' as const,
    }
    const { lines } = tableSample('authorities', authoritiesSpec(options), t)
    expect(lines.map((l) => l.style)).toEqual([
      'TOAHeading',
      'TableofAuthorities',
      'TableofAuthorities',
    ])
    expect(lines[2].pageNo).toBe('passim')
    expect(lines[1].textRuns).toBeUndefined()
  })

  it('look as the style does, or as the chosen format makes it', () => {
    const styles = new Map<string, StyleInfo>([
      ['TOC1', { styleId: 'TOC1', name: 'toc 1', type: 'paragraph', display: { italic: true } }],
    ])
    const line = { text: 'x', level: 1, style: 'TOC1' }
    expect(sampleLineStyle('toc', 'template', line, styles).fontStyle).toBe('italic')
    expect(sampleLineStyle('toc', 'classic', line, styles)).toMatchObject({
      fontStyle: 'normal',
      fontWeight: 700,
      textTransform: 'uppercase',
    })
    expect(sampleLineStyle('toc', 'fancy', line, styles).justifyContent).toBe('center')
  })
})
