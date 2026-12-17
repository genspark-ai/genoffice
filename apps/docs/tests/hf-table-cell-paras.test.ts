import { describe, expect, it } from 'vitest'
import type { HeaderFooter, HfImage, HfTextBox, SectionSettings } from '@genoffice/docx-engine'
import {
  hfCellParaStyle,
  hfFloatPagePos,
  hfHasVisibleContent,
  hfImageHangsOnPara,
  hfRowBoxLeftPx,
  hfStripGeom,
  hfTextBoxStyle,
  hfWashoutFilter,
  makeGapHfEl,
  makeHfFloatImgEl,
} from '../src/renderer/editor/hf-dom'

const WASHOUT_PRESET = { gain: 0.3, blackLevel: 0.35 }
import { estimateHfHeight, hfHeaderGeom } from '../src/renderer/line-metrics'
import { effectiveTopPx } from '../src/renderer/pagination'

describe('header table cells keep per-paragraph lines', () => {
  const value: HeaderFooter = {
    text: 'Line one Line two',
    paras: [
      {
        runs: [],
        cells: [
          { paras: [[]], fill: 'C00000', widthPct: 10 },
          { paras: [[{ text: 'Line one', bold: true }], [{ text: 'Line two' }]], widthPct: 90 },
        ],
      },
    ],
  }

  it('renders one block line per cell paragraph', () => {
    const el = makeGapHfEl({ kind: 'header', value, pageNo: 1, pageTotal: 1 })
    const cells = el.querySelectorAll('.page-hf-cell')
    expect(cells).toHaveLength(2)
    const titleParas = cells[1].querySelectorAll('.page-hf-cell-para')
    expect(titleParas).toHaveLength(2)
    expect(titleParas[0].textContent).toBe('Line one')
    expect(titleParas[1].textContent).toBe('Line two')
    // the shaded cell keeps a line for its lone empty paragraph
    const shaded = cells[0] as HTMLElement
    expect(shaded.style.backgroundColor).toBeTruthy()
    expect(shaded.querySelectorAll('.page-hf-cell-para')).toHaveLength(1)
  })

  it('cell paragraph spacing collapses as margins, adds as padding under doNotUseHTMLParagraphAutoSpacing', () => {
    const props = { spaceBefore: 120, spaceAfter: 60, indentLeft: 150, indentFirstLine: 300 }
    expect(hfCellParaStyle(props)).toMatchObject({
      marginTop: '8.0px',
      marginBottom: '4.0px',
      paddingLeft: '10.0px',
      textIndent: '20.0px',
    })
    const additive = hfCellParaStyle(props, undefined, undefined, { additiveSpacing: true })
    expect(additive.paddingTop).toBe('8.0px')
    expect(additive.marginTop).toBeUndefined()
    // a tab-wrapped paragraph's middle line carries neither first- nor last-line props
    const middle = hfCellParaStyle(props, { first: false, last: false })
    expect(middle.marginTop).toBeUndefined()
    expect(middle.marginBottom).toBeUndefined()
    expect(middle.textIndent).toBeUndefined()
    expect(middle.paddingLeft).toBe('10.0px')
  })

  it('a cell paragraph without run sizes takes its paragraph style size', () => {
    expect(
      hfCellParaStyle({ styleId: 'Caption8', sizeHalfPoints: 16 }, undefined, [{ text: 'x' }]),
    ).toMatchObject({ fontSize: '8pt' })
    expect(
      hfCellParaStyle({ sizeHalfPoints: 16 }, undefined, [{ text: 'x', sizeHalfPoints: 20 }]),
    ).toMatchObject({ '--doc-strut': '10pt', fontSize: 'var(--doc-strut)' })
    // runs without their own size take the style size back (.doc-strut-mixed reads --doc-base-fs)
    expect(
      hfCellParaStyle({ sizeHalfPoints: 16 }, undefined, [
        { text: 'x', sizeHalfPoints: 20 },
        { text: 'y' },
      ]),
    ).toMatchObject({ '--doc-base-fs': '8pt', '--doc-strut': 'min(10pt,var(--doc-base-fs,10pt))' })
  })

  it('estimateHfHeight sizes a table row by its tallest cell paragraph stack', () => {
    const oneLine = estimateHfHeight(
      { text: '', paras: [{ runs: [], cells: [{ paras: [[{ text: 'only' }]] }] }] },
      600,
    )
    const twoLines = estimateHfHeight(
      {
        text: '',
        paras: [
          {
            runs: [],
            cells: [{ paras: [[]] }, { paras: [[{ text: 'one' }], [{ text: 'two' }]] }],
          },
        ],
      },
      600,
    )
    expect(oneLine).toBeGreaterThan(0)
    expect(twoLines).toBeGreaterThan(oneLine * 1.5)
  })

  it('cell paragraph line spacing (style chain or direct) sizes the row and the cell line box', () => {
    const rowOf = (lineSpacing: number) =>
      estimateHfHeight(
        {
          text: '',
          paras: [
            {
              runs: [],
              cells: [
                {
                  paras: [[{ text: 'Faculty name' }]],
                  paraProps: [{ lineRule: 'auto', lineRawTwips: lineSpacing * 240, lineSpacing }],
                },
              ],
            },
          ],
        },
        600,
      )
    const single = rowOf(1)
    const double = rowOf(2)
    expect(double).toBeGreaterThan(single * 1.8)
    expect(
      hfCellParaStyle({ lineRule: 'auto', lineRawTwips: 240, lineSpacing: 1 }).lineHeight,
    ).toBe('calc(var(--doc-line-factor,1.2) * 1)')
    expect(hfCellParaStyle({ align: 'right' }).lineHeight).toBe(
      'calc(var(--doc-line-factor, 1.2) * var(--doc-line-mult, 1))',
    )
  })
})

describe('vertically merged header table cells', () => {
  const value: HeaderFooter = {
    text: 'Tall cell b d',
    paras: [
      {
        runs: [],
        cells: [
          { paras: [[{ text: 'Tall' }], [{ text: 'cell' }]], vSpan: 2, widthPct: 30 },
          { paras: [[{ text: 'b' }]], widthPct: 70 },
        ],
      },
      {
        runs: [],
        cells: [
          { paras: [[]], vMergeContinue: true, widthPct: 30 },
          { paras: [[{ text: 'd' }]], widthPct: 70 },
        ],
      },
    ],
  }

  it('the spanning cell overlays its rows and the continuation holds nothing', () => {
    const el = makeGapHfEl({ kind: 'header', value, pageNo: 1, pageTotal: 1 })
    const rows = el.querySelectorAll('.page-hf-row')
    const span = rows[0].children[0]
    expect(span.classList.contains('page-hf-cell-vspan')).toBe(true)
    const body = span.querySelector('.page-hf-cell-vspan-body')
    expect(body?.querySelectorAll('.page-hf-cell-para')).toHaveLength(2)
    expect(rows[1].children[0].childNodes).toHaveLength(0)
    expect(rows[1].children[1].querySelectorAll('.page-hf-cell-para')).toHaveLength(1)
  })
})

describe('picture lines with only whitespace text', () => {
  const image = { dataUrl: 'data:image/png;base64,AA==', widthPx: 40, heightPx: 40, xml: '' }
  const strip = (text: string) =>
    makeGapHfEl({
      kind: 'header',
      value: { text, paras: [{ runs: [{ text }, { text: '', image }] }] },
      pageNo: 1,
      pageTotal: 1,
    })

  it('the pictures alone size the line; visible text keeps the baseline rule', () => {
    expect(strip('  ').querySelector('.page-hf-pic-line')).not.toBeNull()
    expect(strip('Logo').querySelector('.page-hf-pic-line')).toBeNull()
  })
})

describe('floating header image positioning', () => {
  const box = {
    pageW: 816,
    pageH: 1056,
    marginLeft: 96,
    marginRight: 96,
    marginTop: 96,
    marginBottom: 96,
    headerDist: 48,
    sectMarginTop: 80,
  }

  it('page-relative posOffsets measure from the page corner', () => {
    const img: HfImage = {
      dataUrl: 'data:,',
      posXPx: 10,
      posYPx: 20,
      posHRel: 'page',
      posVRel: 'page',
    }
    expect(hfFloatPagePos(img, box)).toEqual({ x: 10, y: 20, translateX: 0, translateY: 0 })
  })

  it('margin-relative posOffsets measure from the margin box', () => {
    const img: HfImage = {
      dataUrl: 'data:,',
      posXPx: 10,
      posYPx: 20,
      posHRel: 'margin',
      posVRel: 'margin',
    }
    expect(hfFloatPagePos(img, box)).toEqual({ x: 106, y: 116, translateX: 0, translateY: 0 })
  })

  it('margin-relative wrapped image reserves and places from the same raw sectPr margin', () => {
    const set = { marginTop: 1200, headerDist: 720 } as SectionSettings // 80px / 48px
    const img: HfImage = {
      dataUrl: 'data:,',
      floating: true,
      wrap: 'square',
      posXPx: 10,
      posYPx: 20,
      posHRel: 'margin',
      posVRel: 'margin',
      heightPx: 100,
    }
    const headerPx = estimateHfHeight({ text: '', paras: [] }, 600, [img], hfHeaderGeom(set))
    const effTop = effectiveTopPx(set, headerPx)
    expect(effTop).toBeCloseTo(80 + 20 + 100, 5)
    const pos = hfFloatPagePos(img, { ...box, marginTop: effTop, sectMarginTop: 80 })
    expect(pos.y).toBeCloseTo(100, 5) // raw margin + offset, not the pushed-down margin
    expect(pos.y + img.heightPx!).toBeCloseTo(effTop, 5) // bottom edge meets the body top
  })

  it('paragraph-relative posOffsets measure from the header strip top, not the pushed margin', () => {
    const img: HfImage = {
      dataUrl: 'data:,',
      posXPx: 10,
      posYPx: -14,
      posHRel: 'margin',
      posVRel: 'paragraph',
    }
    expect(hfFloatPagePos(img, box)).toEqual({ x: 106, y: 34, translateX: 0, translateY: 0 })
  })

  it('footer paragraph-relative offsets measure from the footer strip top', () => {
    const img: HfImage = {
      dataUrl: 'data:,',
      posXPx: 570,
      posYPx: 52,
      posHRel: 'margin',
      posVRel: 'paragraph',
      wrap: 'none',
    }
    // strip top = pageH - footerDist - reserved strip height
    const pos = hfFloatPagePos(img, { ...box, paraOriginY: 1056 - 48 - 88 })
    expect(pos).toEqual({ x: 666, y: 972, translateX: 0, translateY: 0 })
  })

  it('alignment fields reproduce the legacy margin-box anchors', () => {
    expect(hfFloatPagePos({ dataUrl: 'data:,' }, box)).toEqual({
      x: 96,
      y: 96,
      translateX: 0,
      translateY: 0,
    })
    expect(hfFloatPagePos({ dataUrl: 'data:,', posH: 'center', posV: 'bottom' }, box)).toEqual({
      x: 408,
      y: 960,
      translateX: -50,
      translateY: -100,
    })
  })

  it('gap-hosted element positions from the next page origin (gap bottom = marginTop above it)', () => {
    const img: HfImage = {
      dataUrl: 'data:,',
      posXPx: 0,
      posYPx: 0,
      posHRel: 'page',
      posVRel: 'page',
      widthPx: 816,
      heightPx: 1056,
      behind: true,
      washout: WASHOUT_PRESET,
    }
    const el = makeHfFloatImgEl(img, box, 'gap')
    expect(el.className).toBe('page-hf-float-img')
    expect(el.style.left).toBe('0px')
    expect(el.style.top).toBe('calc(100% - 96px)')
    expect(el.style.width).toBe('816px')
    expect(el.style.filter).toBe(hfWashoutFilter(WASHOUT_PRESET))
  })

  it('washout filter matches Word: black to 0.805, white from 1 - blacklevel up (preset out = 0.805 + 0.3*in)', () => {
    const steps = [...hfWashoutFilter(WASHOUT_PRESET).matchAll(/(invert|brightness)\(([\d.]+)\)/g)]
    expect(steps).toHaveLength(4)
    const apply = (v: number) =>
      steps.reduce((c, [, fn, amt]) => {
        const a = Number(amt)
        return fn === 'invert' ? c * (1 - a) + (1 - c) * a : Math.min(1, c * a)
      }, v)
    expect(apply(1)).toBeCloseTo(1, 3)
    expect(apply(0.65)).toBeCloseTo(1, 3)
    expect(apply(0)).toBeCloseTo(0.805, 3)
    expect(apply(0.3)).toBeCloseTo(0.895, 3)
  })

  it('rotated WordArt float renders inline SVG text stretched to the box, rotated about its center', () => {
    const img: HfImage = {
      dataUrl: '',
      widthPx: 400,
      heightPx: 200,
      floating: true,
      behind: true,
      posH: 'center',
      posV: 'center',
      posHRel: 'margin',
      posVRel: 'margin',
      rotationDeg: 315,
      wordArt: { text: 'DRAFT', colorHex: 'C0C0C0', opacity: 0.5, fontFamily: 'Calibri' },
    }
    const el = makeHfFloatImgEl(img, box, 'lead')
    expect(el.style.transform).toBe('translate(-50%, -50%) rotate(315deg)')
    expect(el.style.width).toBe('400px')
    expect(el.style.zIndex).toBe('')
    // jsdom has no canvas text metrics: the SVG stays empty instead of guessing glyph bounds
    expect(el.querySelector('img')).toBeNull()
  })

  it('lead-hosted element positions from the first page content origin', () => {
    const img: HfImage = {
      dataUrl: 'data:,',
      posXPx: 5,
      posYPx: 6,
      posHRel: 'page',
      posVRel: 'page',
    }
    const el = makeHfFloatImgEl(img, box, 'lead')
    expect(el.style.left).toBe('-91px')
    expect(el.style.top).toBe('-90px')
  })
})

describe('cell run images (header logo inside a layout-table cell)', () => {
  const value: HeaderFooter = {
    text: 'Title',
    paras: [
      {
        runs: [],
        cells: [
          {
            paras: [
              [
                {
                  text: '',
                  image: {
                    dataUrl: 'data:image/png;base64,x',
                    xml: '<w:drawing/>',
                    widthPx: 96,
                    heightPx: 48,
                  },
                },
              ],
            ],
            widthPct: 12,
          },
          { paras: [[{ text: 'Title' }]], widthPct: 88 },
        ],
      },
    ],
  }

  it('renders the image inside its cell paragraph', () => {
    const el = makeGapHfEl({ kind: 'header', value, pageNo: 1, pageTotal: 1 })
    const img = el.querySelector<HTMLImageElement>('.page-hf-cell .page-hf-cell-img')
    expect(img).not.toBeNull()
    expect(img!.style.width).toBe('96px')
    expect(img!.style.height).toBe('48px')
    // no part-level image strip involved
    expect(el.querySelector('.page-hf-images')).toBeNull()
  })

  it('estimateHfHeight grows the row to the cell image height', () => {
    const textOnly = estimateHfHeight(
      { text: '', paras: [{ runs: [], cells: [{ paras: [[{ text: 'Title' }]] }] }] },
      600,
    )
    const withLogo = estimateHfHeight(value, 600)
    expect(withLogo).toBeGreaterThanOrEqual(48)
    expect(withLogo).toBeLessThan(textOnly + 48) // image joins the row line box, no extra stacked band
  })
})

describe('empty header paragraphs', () => {
  it('height follows the paragraph mark run size, not the 10.5pt default', () => {
    const part = (runs: Array<{ text: string; sizeHalfPoints?: number }>): HeaderFooter => ({
      text: '',
      paras: [{ runs }],
    })
    const def = estimateHfHeight(part([{ text: '' }]), 600)
    expect(def).toBeCloseTo(10.5 * (96 / 72) * 1.2207, 3)
    const sized = estimateHfHeight(part([{ text: ' ', sizeHalfPoints: 36 }]), 600)
    expect(sized).toBeCloseTo(18 * (96 / 72) * 1.2207, 3)
  })
})

describe('empty header with only a floating watermark (sample-17 shape)', () => {
  it('estimateHfHeight reserves nothing', () => {
    const floating = [{ heightPx: 954, floating: true }]
    expect(estimateHfHeight(null, 600, floating)).toBe(0)
    expect(estimateHfHeight({ text: '', paras: [] }, 600, floating)).toBe(0)
  })

  it('hfHasVisibleContent is false for an empty part with an empty inline-image list', () => {
    expect(hfHasVisibleContent({ text: '', paras: [] }, [])).toBe(false)
    expect(hfHasVisibleContent(null, [])).toBe(false)
  })
})

describe('wrapped anchored header images push the body below their bottom edge', () => {
  const twipsToPx = (t: number) => (t / 1440) * 96

  it('page-relative offsets (prod_090 shape): body top clears the lower image bottom', () => {
    // header dist 720 twips, top margin 907 twips; two wrapTopAndBottom logos + one wrapNone
    const set = { marginTop: 907, headerDist: 720 } as SectionSettings
    const geom = hfHeaderGeom(set)
    const images: HfImage[] = [
      {
        dataUrl: 'x',
        floating: true,
        wrap: 'topBottom',
        posYPx: 35,
        posVRel: 'page',
        heightPx: 40,
      },
      {
        dataUrl: 'x',
        floating: true,
        wrap: 'topBottom',
        posYPx: 80,
        posVRel: 'page',
        heightPx: 34,
      },
      { dataUrl: 'x', floating: true, wrap: 'none', posYPx: 0, posVRel: 'page', heightPx: 300 },
    ]
    const headerPx = estimateHfHeight({ text: '', paras: [] }, 600, images, geom)
    expect(effectiveTopPx(set, headerPx)).toBeCloseTo(80 + 34, 5) // 114px ≈ Word's ~85pt
    expect(effectiveTopPx(set, 0)).toBeCloseTo(twipsToPx(907), 5) // without the push it was the raw margin
  })

  it('paragraph-relative offset (prod_004 shape): bottom measures from the header strip top', () => {
    // header dist 708 twips, top margin 1417 twips; wrapSquare logo, posOffset -14px, 101px tall
    const set = { marginTop: 1417, headerDist: 708 } as SectionSettings
    const geom = hfHeaderGeom(set)
    const images: HfImage[] = [
      {
        dataUrl: 'x',
        floating: true,
        wrap: 'square',
        posYPx: -14,
        posVRel: 'paragraph',
        heightPx: 101,
      },
    ]
    const headerPx = estimateHfHeight({ text: '', paras: [] }, 600, images, geom)
    expect(effectiveTopPx(set, headerPx)).toBeCloseTo(twipsToPx(708) - 14 + 101, 5) // ≈134px, was 94.5px
  })

  it('watermarks keep reserving nothing even with geometry supplied', () => {
    const set = { marginTop: 907, headerDist: 720 } as SectionSettings
    const geom = hfHeaderGeom(set)
    const images: HfImage[] = [
      { dataUrl: 'x', floating: true, posYPx: 0, posVRel: 'page', heightPx: 954 }, // no wrap
      {
        dataUrl: 'x',
        floating: true,
        wrap: 'square',
        behind: true,
        posYPx: 0,
        posVRel: 'page',
        heightPx: 954,
      },
    ]
    expect(estimateHfHeight(null, 600, images, geom)).toBe(0)
  })
})

// content surfaced from a floating textbox (wp:anchor / absolute VML shape)
// draws at its anchor, not in the strip flow: it must not push the body down
describe('boxAnchored paragraphs (floating-textbox content)', () => {
  const anchored: HeaderFooter = {
    text: 'Manuel : Croque-feuilles',
    paras: [
      { runs: [{ text: 'Manuel : Croque-feuilles' }], boxAnchored: true },
      { runs: [{ text: 'Niveau : CM1' }], boxAnchored: true },
    ],
  }

  it('estimateHfHeight reserves nothing for them', () => {
    expect(estimateHfHeight(anchored, 600)).toBe(0)
    const mixed: HeaderFooter = {
      text: 'x',
      paras: [...anchored.paras!, { runs: [{ text: 'in-flow line' }] }],
    }
    const inFlowOnly: HeaderFooter = { text: 'x', paras: [{ runs: [{ text: 'in-flow line' }] }] }
    expect(estimateHfHeight(mixed, 600)).toBeGreaterThan(0)
    expect(estimateHfHeight(mixed, 600)).toBe(estimateHfHeight(inFlowOnly, 600))
  })

  it('makeGapHfEl marks them so the DOM probe can exclude them', () => {
    const el = makeGapHfEl({ kind: 'header', value: anchored, pageNo: 1, pageTotal: 1 })
    const paras = el.querySelectorAll('.page-hf-para')
    expect(paras).toHaveLength(2)
    for (const p of paras) expect(p.classList.contains('page-hf-box-anchored')).toBe(true)
  })

  // A4 page, 720/800 twips body margins, header at 522 twips, footer at 607 (prod-sas 087)
  const geom = hfStripGeom({
    pageWidth: 11920,
    pageHeight: 16860,
    marginTop: 720,
    marginBottom: 800,
    marginLeft: 850,
    marginRight: 992,
    headerDist: 522,
    footerDist: 607,
  } as SectionSettings)
  const pageBox: HfTextBox = {
    id: 1,
    widthPx: 195,
    heightPx: 16,
    posXPx: 67,
    posHRel: 'page',
    posYPx: 33,
    posVRel: 'page',
    wrap: 'none',
    insets: [0, 0, 0, 0],
  }

  it('hfTextBoxStyle places a page-anchored box relative to the strip edges', () => {
    // header strip top = headerDist (34.8px): the box top at page y=33 is 1.8px above it
    const hdr = hfTextBoxStyle(pageBox, 'header', geom)!
    expect(parseFloat(hdr.left)).toBeCloseTo(67 - (850 / 1440) * 96, 1)
    expect(parseFloat(hdr.top)).toBeCloseTo(33 - (522 / 1440) * 96, 1)
    expect(hdr.width).toBe('195px')
    expect(hdr.height).toBe('16px')
    expect(hdr.padding).toBe('0px 0px 0px 0px')
    // footer strip bottom edge = pageH - footerDist: a box ending at page y=1085 sits (1124-40.5)-1085 above it
    const ftr = hfTextBoxStyle({ ...pageBox, posYPx: 1069 }, 'footer', geom)!
    expect(parseFloat(ftr.bottom)).toBeCloseTo(1124 - (607 / 1440) * 96 - 1085, 1)
    expect(ftr.top).toBeUndefined()
    // a centered strip on unequal side margins: offsets measure from the strip's real left edge
    const centered = hfTextBoxStyle(pageBox, 'header', { ...geom, stripLeft: 61.4 })!
    expect(parseFloat(centered.left)).toBeCloseTo(67 - 61.4, 1)
    // footer box without a height: pinned by its bottom edge, the anchor point
    // (top / center / bottom of the box) is restored by a downward translate
    const noH = { ...pageBox, heightPx: undefined, posYPx: 1069 }
    expect(hfTextBoxStyle(noH, 'footer', geom)!.transform).toBe('translate(0%, 100%)')
    expect(parseFloat(hfTextBoxStyle(noH, 'footer', geom)!.bottom)).toBeCloseTo(
      1124 - (607 / 1440) * 96 - 1069,
      1,
    )
    const centerNoH = { id: 4, posV: 'center' as const }
    expect(hfTextBoxStyle(centerNoH, 'footer', geom)!.transform).toBe('translate(0%, 50%)')
    expect(
      hfTextBoxStyle({ id: 5, posV: 'bottom' as const }, 'footer', geom)!.transform,
    ).toBeUndefined()
    // behindDoc boxes paint under the body; in-front boxes keep the strip's layer
    expect(hfTextBoxStyle({ ...pageBox, behind: true }, 'header', geom)!.zIndex).toBe('-1')
    expect(hfTextBoxStyle(pageBox, 'header', geom)!.zIndex).toBeUndefined()
    // no usable anchor position: the paragraphs stack in the strip flow
    expect(hfTextBoxStyle({ id: 2, widthPx: 10 }, 'header', geom)).toBeNull()
    // Word's default insets when bodyPr sets none; vertical anchor becomes flex alignment
    const dflt = hfTextBoxStyle(
      { id: 3, posYPx: 40, posVRel: 'page', vAlign: 'center' },
      'header',
      geom,
    )!
    expect(dflt.padding).toBe('4.8px 9.6px 4.8px 9.6px')
    expect(dflt.justifyContent).toBe('center')
  })

  it('makeGapHfEl hosts the paragraphs of one box in a positioned element (given geometry), else stacks them', () => {
    const value: HeaderFooter = {
      text: 'a b c',
      paras: [
        { runs: [{ text: 'a' }], boxAnchored: true, box: pageBox },
        { runs: [{ text: 'b' }], boxAnchored: true, box: pageBox },
        { runs: [{ text: 'c' }], boxAnchored: true, box: { ...pageBox, id: 9, posXPx: 512 } },
        { runs: [{ text: 'flow' }] },
      ],
    }
    const el = makeGapHfEl({ kind: 'header', value, pageNo: 1, pageTotal: 1, geom })
    expect(el.classList.contains('page-hf-has-boxes')).toBe(true)
    const boxes = el.querySelectorAll<HTMLElement>(':scope > .page-hf-textbox')
    expect(boxes).toHaveLength(2)
    expect(boxes[0].querySelectorAll('.page-hf-para')).toHaveLength(2)
    expect(boxes[1].querySelectorAll('.page-hf-para')).toHaveLength(1)
    expect(boxes[1].style.left).not.toBe(boxes[0].style.left)
    expect(el.querySelectorAll(':scope > .page-hf-para')).toHaveLength(1)
    const stacked = makeGapHfEl({ kind: 'header', value, pageNo: 1, pageTotal: 1 })
    expect(stacked.querySelectorAll('.page-hf-textbox')).toHaveLength(0)
    expect(stacked.querySelectorAll(':scope > .page-hf-para')).toHaveLength(4)
  })
})

describe('cell paragraph line factor and row-anchored pictures', () => {
  it('sizes a cell line by the declared face factor, not the substitute metrics', () => {
    const runs = [{ text: 'MONTEZ AZULEZ', fontAscii: 'Century Gothic', sizeHalfPoints: 32 }]
    const style = hfCellParaStyle(undefined, undefined, runs)
    expect(style['--doc-line-factor']).toBe('1.2261')
    expect(style.lineHeight).toContain('var(--doc-line-factor')
    expect(hfCellParaStyle(undefined, undefined, [{ text: 'plain' }])).toEqual({
      direction: 'ltr',
      '--doc-line-factor': 'var(--doc-line-factor-latin,1.2)',
      lineHeight: 'calc(var(--doc-line-factor, 1.2) * var(--doc-line-mult, 1))',
    })
  })

  it('hosts a row-anchored picture inside its anchor row at the paragraph offset', () => {
    const value: HeaderFooter = {
      text: '',
      paras: [
        { runs: [] },
        { runs: [], cells: [{ paras: [[{ text: 'Title' }]] }, { paras: [[]] }] },
      ],
    }
    const img: HfImage = {
      dataUrl: 'data:image/png;base64,AA==',
      widthPx: 58,
      heightPx: 49,
      floating: true,
      wrap: 'none',
      posHRel: 'margin',
      posXPx: 606,
      posVRel: 'paragraph',
      posYPx: 3,
      anchorPara: 1,
    }
    expect(hfImageHangsOnPara(img)).toBe(true)
    expect(hfImageHangsOnPara({ ...img, anchorPara: undefined })).toBe(false)
    const geom = hfStripGeom({
      pageWidth: 12240,
      pageHeight: 15840,
      marginLeft: 720,
      marginRight: 720,
      marginTop: 349,
      marginBottom: 720,
      headerDist: 283,
      footerDist: 57,
    } as SectionSettings)
    const el = makeGapHfEl({ kind: 'header', value, images: [img], pageNo: 1, pageTotal: 1, geom })
    const hosted = el.querySelector<HTMLElement>('.page-hf-row.page-hf-anchor > img')!
    expect(hosted).not.toBeNull()
    expect(hosted.style.top).toBe('3px')
    // margin band: x = marginLeft + posXPx, strip-relative = posXPx
    expect(hosted.style.left).toBe('606px')
    expect(el.querySelector('.page-hf-images')).toBeNull()
    // a row hung into the margin by its table indent carries the picture with it
    const hung: HeaderFooter = {
      text: '',
      paras: [{ runs: [] }, { ...value.paras![1], row: { indentTwips: -600 } }],
    }
    const moved = makeGapHfEl({
      kind: 'header',
      value: hung,
      images: [img],
      pageNo: 1,
      pageTotal: 1,
      geom,
    }).querySelector<HTMLElement>('.page-hf-row.page-hf-anchor > img')!
    expect(moved.style.left).toBe('646px')
    // a floated row keeps a cell-measured picture at its cell: only the baked indent comes off
    const floated = { indentTwips: -600, float: { xTwips: 1500 } }
    expect(hfRowBoxLeftPx(floated, { kind: 'header', columnPx: 600 }, true)).toBe(-40)
    expect(hfRowBoxLeftPx(floated, { kind: 'header', columnPx: 600 })).toBe(100)
  })
})

describe('header table cell paragraph with a border', () => {
  const line = { color: '000000', szPt: 1.5, spacePt: 1 }
  const boxed = {
    align: 'center' as const,
    indentLeft: 113,
    indentRight: 113,
    borders: 'tblr',
    borderLines: { t: line, b: line, l: line, r: line },
  }

  it('draws the four lines at the indents, the text one space inside them', () => {
    const style = hfCellParaStyle(boxed, undefined, [{ text: '1' }])
    for (const side of ['borderTop', 'borderBottom', 'borderLeft', 'borderRight'])
      expect(style[side]).toMatch(/solid/)
    expect(style.paddingTop).toBe('1pt')
    expect(style.paddingInlineStart).toBe('1pt')
    expect(style.paddingInlineEnd).toBe('1pt')
    // 113 twips less the 1pt the line stands out
    expect(parseFloat(style.marginInlineStart)).toBeCloseTo(6.2, 1)
    expect(parseFloat(style.marginInlineEnd)).toBeCloseTo(6.2, 1)
    expect(style.paddingLeft).toBeUndefined()
    expect(style['--dk-b-t']).toBeTruthy()
  })

  it('keeps the right indent of a paragraph without a border', () => {
    const style = hfCellParaStyle({ indentLeft: 113, indentRight: 226 }, undefined, [{ text: 'x' }])
    expect(parseFloat(style.marginInlineEnd)).toBeCloseTo(15.07, 1)
    expect(style.borderTop).toBeUndefined()
  })

  it('keeps the left indent of a bordered paragraph laid out by tabs', () => {
    const style = hfCellParaStyle(boxed, undefined, [{ text: 'a\tb' }])
    expect(parseFloat(style.paddingLeft)).toBeCloseTo(7.53, 1)
    expect(style.marginInlineStart).toBeUndefined()
    expect(style.marginInlineEnd).toBeUndefined()
    expect(style.borderTop).toMatch(/solid/)
  })

  it('renders the box in the strip', () => {
    const el = makeGapHfEl({
      kind: 'header',
      value: {
        text: '1',
        paras: [{ runs: [], cells: [{ paras: [[{ text: '1' }]], paraProps: [boxed] }] }],
      },
      pageNo: 1,
      pageTotal: 1,
    })
    const para = el.querySelector<HTMLElement>('.page-hf-cell-para')!
    expect(para.style.borderLeft).toMatch(/solid/)
    expect(para.style.borderBottom).toMatch(/solid/)
  })
})
