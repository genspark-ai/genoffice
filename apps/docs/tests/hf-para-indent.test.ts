import { describe, expect, it } from 'vitest'
import {
  hfFloatZIndex,
  hfFlowRuns,
  hfIndentOverhangPx,
  hfParaBorderStyle,
  hfRowRightOverhangPx,
  hfRunFace,
  hfTabLines,
  makeGapHfEl,
} from '../src/renderer/editor/hf-dom'
import { estimateHfHeight } from '../src/renderer/line-metrics'

// header text indented beside a left logo (w:ind left=1134 right=119): Word
// narrows the text block; drawn from the margin it overlapped the logo and
// wrapped one line short
const para = (extra: object) =>
  ({ runs: [{ text: 'PROGRAM '.repeat(12).trim(), sizeHalfPoints: 24 }], ...extra }) as never

describe('header paragraph indent', () => {
  it('the strip paragraph indents by w:ind left/right (margins, clear of border padding)', () => {
    const el = makeGapHfEl({
      kind: 'header',
      value: {
        text: '',
        paras: [para({ indentLeft: 1134, indentRight: 119, indentFirstLine: 300 })],
      } as never,
      pageNo: 1,
      pageTotal: 1,
    })
    const p = el.querySelector<HTMLElement>('.page-hf-para')!
    expect(p.style.marginInlineStart).toBe('75.6px')
    expect(p.style.marginInlineEnd).toBe('7.9px')
    expect(p.style.textIndent).toBe('20px')
  })

  it('a bordered indented paragraph keeps both the indent and the border padding', () => {
    const el = makeGapHfEl({
      kind: 'header',
      value: {
        text: '',
        paras: [para({ indentLeft: 1134, borders: 'lb', borderLines: { l: { szPt: 0.5 } } })],
      } as never,
      pageNo: 1,
      pageTotal: 1,
    })
    const p = el.querySelector<HTMLElement>('.page-hf-para')!
    expect(p.style.marginInlineStart).toBe('75.6px')
    expect(p.style.paddingLeft).toBe('')
  })

  it('a tabbed paragraph keeps its column-relative tab layout (no indent margins)', () => {
    const el = makeGapHfEl({
      kind: 'header',
      value: {
        text: '',
        paras: [{ runs: [{ text: 'left\tright' }], indentLeft: 1134, indentRight: 119 }],
      } as never,
      pageNo: 1,
      pageTotal: 1,
    })
    const p = el.querySelector<HTMLElement>('.page-hf-para')!
    expect(p.style.marginInlineStart).toBe('')
    expect(p.style.marginInlineEnd).toBe('')
  })

  it('the height estimate wraps the indented paragraph in the narrower width', () => {
    const plain = estimateHfHeight({ text: '', paras: [para({})] }, 300)
    const indented = estimateHfHeight(
      { text: '', paras: [para({ indentLeft: 1134, indentRight: 119 })] },
      300,
    )
    expect(indented).toBeGreaterThan(plain)
    expect(indented).toBe(
      estimateHfHeight({ text: '', paras: [para({})] }, 300 - (1134 + 119) / 15),
    )
  })
})

// a shaded band style: w:ind left/right -360, side borders w:space 6, the fill
// and the white ink on the style; the footer label ends with a tab
describe('strip paragraph reaching past the column', () => {
  const band = (extra: object = {}) =>
    ({
      runs: [{ text: 'Annual report' }],
      indentLeft: -360,
      indentRight: -300,
      borders: 'tblr',
      borderLines: { l: { szPt: 0.25, spacePt: 6 }, r: { szPt: 0.25, spacePt: 3 } },
      ...extra,
    }) as never

  it('a side border stands its w:space out from the text, on the physical side', () => {
    const ltr = hfParaBorderStyle(band()).style
    expect(ltr.marginInlineStart).toBe('-32.0px')
    expect(ltr.paddingInlineStart).toBe('6pt')
    expect(ltr.marginInlineEnd).toBe('-24.0px')
    expect(ltr.paddingInlineEnd).toBe('3pt')
    const rtl = hfParaBorderStyle(band({ bidi: true })).style
    // the left side is the paragraph's end: w:ind right plus the left border's space
    expect(rtl.marginInlineEnd).toBe('-28.0px')
    expect(rtl.paddingInlineEnd).toBe('6pt')
    expect(rtl.marginInlineStart).toBe('-28.0px')
    expect(rtl.paddingInlineStart).toBe('3pt')
  })

  it('the strip clip widens by the overhang on each side', () => {
    expect(hfIndentOverhangPx([band()])).toBeCloseTo(24 + 8)
    expect(hfRowRightOverhangPx([band()])).toBeCloseTo(20 + 4)
    expect(hfIndentOverhangPx([band({ bidi: true })])).toBeCloseTo(20 + 8)
    expect(hfRowRightOverhangPx([band({ bidi: true })])).toBeCloseTo(24 + 4)
    expect(hfRowRightOverhangPx([band()], { columnPx: 600, marginRightPx: 10 } as never)).toBe(10)
    const plain = [{ runs: [{ text: 'x' }], indentLeft: 300 } as never]
    expect(hfIndentOverhangPx(plain)).toBe(0)
    expect(hfRowRightOverhangPx(plain)).toBe(0)
    const el = makeGapHfEl({
      kind: 'header',
      value: { text: '', paras: [band()] } as never,
      pageNo: 1,
      pageTotal: 1,
    })
    expect(el.style.getPropertyValue('--hf-ind-over')).toBe('32.0px')
    expect(el.style.getPropertyValue('--hf-tab-over')).toBe('24.0px')
  })

  it('a style fill and a style ink paint the band', () => {
    const styled = {
      text: 'Annual report',
      effective: { color: 'FFFFFF', source: { color: 'paraStyle' }, fonts: {} },
    }
    expect(hfRunFace(styled as never).color).toBe('FFFFFF')
    expect(hfRunFace({ ...styled, color: '112233' } as never).color).toBe('112233')
    const inherited = {
      text: 'x',
      effective: { color: '595959', source: { color: 'docDefaults' } },
    }
    expect(hfRunFace(inherited as never).color).toBeUndefined()
    const el = makeGapHfEl({
      kind: 'header',
      value: { text: '', paras: [{ runs: [styled], shadingDisplay: '7E97AD' }] } as never,
      pageNo: 1,
      pageTotal: 1,
    })
    const p = el.querySelector<HTMLElement>('.page-hf-para')!
    expect(p.style.backgroundColor).toBe('rgb(126, 151, 173)')
    expect(p.querySelector('span')!.style.color).toBe('rgb(255, 255, 255)')
  })
})

describe('right-to-left strip paragraph ending in a tab', () => {
  const label = (extra: object = {}) =>
    ({
      runs: [{ text: 'Page ' }, { text: '1' }, { text: '\t' }],
      indentLeft: -360,
      ...extra,
    }) as never

  it('flows from its start side: no tab layout, the indent stays', () => {
    expect(hfFlowRuns(label({ bidi: true })).map((r) => r.text)).toEqual(['Page ', '1'])
    expect(hfFlowRuns({ bidi: true, runs: [{ text: 'a\tb\t\t' }] }).map((r) => r.text)).toEqual([
      'a\tb',
    ])
    expect(hfTabLines(label({ bidi: true }))).toBeNull()
    const el = makeGapHfEl({
      kind: 'footer',
      value: { text: '', paras: [label({ bidi: true })] } as never,
      pageNo: 1,
      pageTotal: 1,
    })
    const p = el.querySelector<HTMLElement>('.page-hf-para')!
    expect(p.classList.contains('page-hf-tabbed')).toBe(false)
    expect(p.style.textAlign).toBe('')
    expect(p.style.marginInlineStart).toBe('-24px')
    expect(p.textContent).toBe('Page 1')
  })

  it('a left-to-right paragraph keeps its tab layout', () => {
    const para = label()
    expect(hfFlowRuns(para)).toBe((para as { runs: unknown }).runs)
    expect(hfTabLines(para)).toHaveLength(1)
    expect(hfTabLines({ bidi: true, runs: [{ text: 'a\tb' }] })).toHaveLength(1)
  })

  it('a tab before the dropped trailing one lays out as if the trailing tab were absent', () => {
    expect(hfTabLines({ bidi: true, runs: [{ text: 'a\tb\t' }] })).toEqual(
      hfTabLines({ bidi: true, runs: [{ text: 'a\tb' }] }),
    )
  })
})

describe('floating strip picture stacking', () => {
  it('in front of text sits above the strip paragraphs, a wrapped one level with them', () => {
    expect(hfFloatZIndex({ wrap: 'none' })).toBe(2)
    expect(hfFloatZIndex({ wrap: 'square' })).toBe(1)
    expect(hfFloatZIndex({})).toBe(1)
    expect(hfFloatZIndex({ wrap: 'none', behind: true })).toBeUndefined()
  })
})
