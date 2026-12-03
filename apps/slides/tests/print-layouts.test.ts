import { describe, expect, it } from 'vitest'
import {
  buildPrintDocumentHtml,
  defaultPrintOrientation,
  outlinePages,
  printPageCount,
  printPageSizeIn,
  type PrintLayout,
} from '../src/shared/print-html'

const SRCS = [
  'data:image/png;base64,AA==',
  'data:image/png;base64,AB==',
  'data:image/png;base64,AC==',
]
const LAYOUTS: PrintLayout[] = [
  'full',
  'handout2',
  'handout3',
  'handout4',
  'handout6',
  'handout9',
  'notes',
  'outline',
]
const item = (number: number, lines = 2) => ({
  number,
  title: `Title ${number}`,
  lines: Array.from({ length: lines }, (_v, k) => `Line ${k + 1} of <${number}>`),
})

describe('print layouts', () => {
  it('starts slides across the page and every other layout upright', () => {
    expect(LAYOUTS.map(defaultPrintOrientation)).toEqual([
      'landscape',
      'portrait',
      'portrait',
      'portrait',
      'portrait',
      'portrait',
      'portrait',
      'portrait',
    ])
  })

  it('gives each layout its page in both orientations', () => {
    expect(printPageSizeIn('full', 'landscape', 16 / 9)).toEqual({ width: 13.333, height: 7.5 })
    // upright slides go on the paper, the slide fitted inside it
    expect(printPageSizeIn('full', 'portrait', 16 / 9)).toEqual({ width: 8.27, height: 11.69 })
    for (const layout of LAYOUTS.slice(1)) {
      expect(printPageSizeIn(layout, 'portrait', 16 / 9)).toEqual({ width: 8.27, height: 11.69 })
      expect(printPageSizeIn(layout, 'landscape', 16 / 9)).toEqual({ width: 11.69, height: 8.27 })
      for (const orientation of ['portrait', 'landscape'] as const) {
        const html = buildPrintDocumentHtml({
          layout,
          orientation,
          srcs: SRCS,
          ratio: 16 / 9,
          outline: [item(1), item(2), item(3)],
        })
        const { width, height } = printPageSizeIn(layout, orientation, 16 / 9)
        expect(html).toContain(`@page { size: ${width}in ${height}in; margin: 0; }`)
        expect(html.match(/<div class="page/g)!.length).toBeGreaterThan(0)
      }
    }
    const upright = buildPrintDocumentHtml({
      layout: 'full',
      orientation: 'portrait',
      srcs: SRCS,
      ratio: 16 / 9,
    })
    expect(upright.match(/<div class="page full">/g)).toHaveLength(3)
    expect(upright).toContain('object-fit: contain')
  })

  it('frames full-page slides and handout thumbnails only when asked', () => {
    const border = 'border: 1px solid #bbb'
    const full = (frame: boolean) =>
      buildPrintDocumentHtml({ layout: 'full', srcs: SRCS, ratio: 16 / 9, frame })
    expect(full(false)).not.toContain('.page.full > img { border')
    expect(full(true)).toContain(`.page.full > img { ${border}`)
    const handout = (frame: boolean) =>
      buildPrintDocumentHtml({ layout: 'handout3', srcs: SRCS, ratio: 16 / 9, frame })
    expect(handout(false)).toContain('.page.handout .cell img { border: 0;')
    expect(handout(true)).toContain(`.page.handout .cell img { ${border};`)
    // the notes page's slide keeps its frame either way
    expect(buildPrintDocumentHtml({ layout: 'notes', srcs: SRCS, ratio: 16 / 9 })).toMatch(
      /\.page\.notes img \{[^}]*border: 1px solid #bbb/,
    )
  })

  it('prints the slide number under each handout thumbnail when asked', () => {
    const plain = buildPrintDocumentHtml({ layout: 'handout2', srcs: SRCS, ratio: 16 / 9 })
    expect(plain).not.toContain('class="num"')
    const html = buildPrintDocumentHtml({
      layout: 'handout2',
      srcs: SRCS,
      ratio: 16 / 9,
      numbers: [2, 5, 9],
    })
    expect(html.match(/<span class="num">(\d+)<\/span>/g)).toEqual([
      '<span class="num">2</span>',
      '<span class="num">5</span>',
      '<span class="num">9</span>',
    ])
    expect(html.match(/class="page handout h2"/g)).toHaveLength(2)
  })

  it('prints the outline as numbered titles with their text, a page after another', () => {
    const items = Array.from({ length: 40 }, (_v, k) => item(k + 1, 4))
    const pages = outlinePages(items, false)
    expect(pages.length).toBeGreaterThan(1)
    expect(pages.flat()).toEqual(items)
    expect(outlinePages(items, true).length).toBeGreaterThan(pages.length)
    expect(printPageCount(0, 'outline', { items, orientation: 'portrait' })).toBe(pages.length)
    expect(printPageCount(3, 'outline')).toBe(0)
    const html = buildPrintDocumentHtml({
      layout: 'outline',
      srcs: [],
      ratio: 16 / 9,
      outline: items,
    })
    expect(html.match(/<div class="page outline">/g)).toHaveLength(pages.length)
    expect(html).toContain(
      '<div class="ol"><span class="ol-num">1</span><div class="ol-text"><div class="ol-title">Title 1</div>' +
        '<div class="ol-line">Line 1 of &lt;1&gt;</div>',
    )
    expect(html).not.toContain('<img')
    // one slide with more text than a page still prints
    expect(outlinePages([item(1, 500)], false)).toHaveLength(1)
  })

  it('leaves out a picture that has no address instead of failing', () => {
    const srcs = [SRCS[0], undefined, SRCS[2]] as unknown as string[]
    for (const layout of ['full', 'handout2', 'notes'] as const) {
      const html = buildPrintDocumentHtml({ layout, srcs, ratio: 16 / 9 })
      expect(html.match(/<img /g)).toHaveLength(2)
      expect(html).not.toContain('undefined')
    }
  })

  it('puts the handout master texts on outline pages as on handouts', () => {
    const handoutTexts = {
      page: { cx: 6858000, cy: 9144000 },
      pages: [
        [
          {
            type: 'hdr' as const,
            text: 'Header',
            box: { x: 0, y: 0, cx: 2971800, cy: 458788 },
            align: 'l' as const,
            anchor: 't' as const,
            sizePt: 12,
          },
        ],
      ],
    }
    const html = buildPrintDocumentHtml({
      layout: 'outline',
      srcs: [],
      ratio: 16 / 9,
      outline: [item(1)],
      handoutTexts,
    })
    expect(html).toMatch(/<div class="page outline">.*<div class="pf"[^>]*>Header<\/div><\/div>/)
  })
})
