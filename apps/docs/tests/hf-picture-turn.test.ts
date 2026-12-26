import { describe, expect, it } from 'vitest'
import type { HfImage, HfParagraph, SectionSettings } from '@genoffice/docx-engine'
import {
  hfAnchoredImgStyle,
  hfBodyObstacles,
  hfPictureTurnDecls,
  hfSideWrapObstacles,
  hfStripGeom,
  hfStripImages,
  hfTabSegImageHeightPx,
  hfTabSegments,
  makeGapHfEl,
  makeHfFloatImgEl,
  type HfFloatBox,
} from '../src/renderer/editor/hf-dom'
import { pictureTurnDecls, turnOverhangPx } from '../src/renderer/editor/image-rotation'
import { estimateHfHeight, hfHeaderGeom } from '../src/renderer/line-metrics'

/**
 * A turned picture of a header or footer keeps the text off the upright box it
 * covers, as a turned picture of the body does: in a line of text, on a line
 * of its own and floating, in the strip as it is shown outside editing.
 */

// Letter, one inch margins, header and footer half an inch from the edge
const set = {
  pageWidth: 12240,
  pageHeight: 15840,
  marginLeft: 1440,
  marginRight: 1440,
  marginTop: 1440,
  marginBottom: 1440,
  headerDist: 720,
  footerDist: 720,
} as SectionSettings
const geom = hfStripGeom(set)
const COLUMN = 624

/** the upright box a 160 x 80 picture covers at 37 degrees */
const BOX = {
  w: 160 * Math.cos((37 * Math.PI) / 180) + 80 * Math.sin((37 * Math.PI) / 180),
  h: 160 * Math.sin((37 * Math.PI) / 180) + 80 * Math.cos((37 * Math.PI) / 180),
}

const runPicture = (rotDeg?: number) => ({
  dataUrl: 'data:image/png;base64,AA==',
  widthPx: 120,
  heightPx: 60,
  xml: '<w:drawing>orig</w:drawing>',
  ...(rotDeg ? { rotDeg } : {}),
})
const line = (rotDeg?: number): HfParagraph => ({
  runs: [{ text: 'Text before ' }, { text: '', image: runPicture(rotDeg) }, { text: ' after' }],
})
const alone = (rotationDeg?: number): HfImage => ({
  dataUrl: 'data:image/png;base64,AA==',
  widthPx: 160,
  heightPx: 80,
  ...(rotationDeg ? { rotationDeg } : {}),
})
const floating = (rotationDeg?: number, more: Partial<HfImage> = {}): HfImage => ({
  ...alone(rotationDeg),
  floating: true,
  wrap: 'square',
  posHRel: 'margin',
  posXPx: 0,
  posVRel: 'paragraph',
  posYPx: 20,
  ...more,
})
const strip = (kind: 'header' | 'footer', paras: HfParagraph[], images?: HfImage[]) =>
  makeGapHfEl({ kind, value: { text: '', paras }, images, pageNo: 1, pageTotal: 1, geom })
/** the room an element keeps above and below (y) and at its sides (x), px */
const marginOf = (el: HTMLElement) => ({
  y: parseFloat(el.style.marginTop),
  x: parseFloat(el.style.marginLeft),
})

describe('a turned picture in a line of a header or footer', () => {
  it('is drawn turned with the room of the box it covers, as in the editable line', () => {
    for (const kind of ['header', 'footer'] as const) {
      const img = strip(kind, [line(37)]).querySelector<HTMLElement>('.page-hf-run-img')!
      const over = turnOverhangPx(120, 60, 37)
      expect(img.style.transform).toBe('rotate(37deg)')
      expect(marginOf(img)).toEqual({ y: Number(over.y.toFixed(1)), x: Number(over.x.toFixed(1)) })
      expect(over.y).toBeGreaterThan(30)
      expect(over.x).toBeGreaterThan(5)
    }
  })

  it('leaves an upright picture as it was', () => {
    const img = strip('header', [line()]).querySelector<HTMLElement>('.page-hf-run-img')!
    expect(img.style.transform).toBe('')
    expect(img.style.margin).toBe('')
    expect(pictureTurnDecls(runPicture())).toEqual([])
  })

  it('stood on end keeps its height above and below and draws in at the sides', () => {
    const img = strip('header', [line(90)]).querySelector<HTMLElement>('.page-hf-run-img')!
    expect(img.style.transform).toBe('rotate(90deg)')
    expect(marginOf(img)).toEqual({ y: 30, x: -30 })
  })

  it('is as tall as that box for the strut of a tab segment', () => {
    const para: HfParagraph = {
      tabStops: [{ val: 'left', pos: 3000 }],
      runs: [{ text: 'Name' }, { text: '\t' }, { text: '', image: runPicture(37) }],
    }
    const layout = hfTabSegments(para)!
    expect(hfTabSegImageHeightPx(layout)).toBeCloseTo(60 + 2 * turnOverhangPx(120, 60, 37).y, 5)
  })

  it('reserves that height where no page is laid out', () => {
    const upright = estimateHfHeight({ text: '', paras: [line()] }, COLUMN, [])
    const turned = estimateHfHeight({ text: '', paras: [line(37)] }, COLUMN, [])
    expect(upright).toBeCloseTo(60, 5)
    expect(turned).toBeCloseTo(60 + 2 * turnOverhangPx(120, 60, 37).y, 5)
  })
})

describe('a turned picture on a line of its own in a header or footer', () => {
  it('is drawn turned with the room of the box it covers', () => {
    for (const kind of ['header', 'footer'] as const) {
      const img = strip(
        kind,
        [{ runs: [{ text: 'Under it' }] }],
        [alone(37)],
      ).querySelector<HTMLElement>('.page-hf-images img')!
      expect(img.style.transform).toBe('rotate(37deg)')
      expect(marginOf(img)).toEqual({
        y: Number(((BOX.h - 80) / 2).toFixed(1)),
        x: Number(((BOX.w - 160) / 2).toFixed(1)),
      })
    }
  })

  it('leaves an upright picture as it was', () => {
    const img = strip('header', [], [alone()]).querySelector<HTMLElement>('.page-hf-images img')!
    expect(img.style.transform).toBe('')
    expect(img.style.margin).toBe('')
    expect(hfPictureTurnDecls(alone())).toEqual([])
  })

  it('reserves the height of that box where no page is laid out', () => {
    expect(estimateHfHeight(null, COLUMN, [alone()])).toBeCloseTo(80, 5)
    expect(estimateHfHeight(null, COLUMN, [alone(37)])).toBeCloseTo(BOX.h, 5)
  })
})

describe('a turned floating picture of a header or footer', () => {
  it('keeps the lines of the strip off the box it covers', () => {
    const [upright] = hfSideWrapObstacles('header', [floating()], geom)
    expect(upright).toEqual({ side: 'left', top: 20, height: 80, width: 160 })
    const [turned] = hfSideWrapObstacles('header', [floating(37)], geom)
    expect(turned.side).toBe('left')
    // the same centre: the box reaches as far up as down, and past the right edge
    expect(turned.top).toBeCloseTo(Math.max(0, 20 - (BOX.h - 80) / 2), 5)
    expect(turned.top + turned.height).toBeCloseTo(20 + 80 + (BOX.h - 80) / 2, 5)
    expect(turned.width).toBeCloseTo(160 + (BOX.w - 160) / 2, 5)
  })

  it('does so in a footer for a picture placed from its paragraph', () => {
    const [turned] = hfSideWrapObstacles('footer', [floating(37, { posYPx: 60 })], geom)
    expect(turned.top).toBeCloseTo(60 - (BOX.h - 80) / 2, 5)
    expect(turned.height).toBeCloseTo(BOX.h, 5)
  })

  it('keeps the first lines of the body off that box where it reaches under the header', () => {
    const bodyTop = 96
    const at = { posVRel: 'page' as const, posYPx: 60 }
    const [upright] = hfBodyObstacles([floating(undefined, at)], geom, bodyTop)
    const [turned] = hfBodyObstacles([floating(37, at)], geom, bodyTop)
    expect(upright).toEqual({ left: 0, right: 160, top: -36, bottom: 44 })
    expect(turned.left).toBeCloseTo(-(BOX.w - 160) / 2, 5)
    expect(turned.right).toBeCloseTo(160 + (BOX.w - 160) / 2, 5)
    expect(turned.top).toBeCloseTo(-36 - (BOX.h - 80) / 2, 5)
    expect(turned.bottom).toBeCloseTo(44 + (BOX.h - 80) / 2, 5)
  })

  it('bands the height of that box under the header where text goes above and below', () => {
    const band = (rotationDeg?: number) =>
      estimateHfHeight(
        null,
        COLUMN,
        [floating(rotationDeg, { wrap: 'topBottom', posYPx: 40 })],
        hfHeaderGeom(set),
      )
    expect(band()).toBeCloseTo(40 + 80, 5)
    expect(band(37)).toBeCloseTo(40 + 80 + (BOX.h - 80) / 2, 5)
  })

  it('hung off a table row turns about its own centre after the anchor shift', () => {
    const hung = floating(37, { anchorPara: 0, posH: 'center', posXPx: undefined })
    expect(hfAnchoredImgStyle(hung, geom).transform).toBe('translateX(-50%) rotate(37deg)')
    expect(hfAnchoredImgStyle(floating(37, { anchorPara: 0 })).transform).toBe('rotate(37deg)')
    expect(hfAnchoredImgStyle(floating(undefined, { anchorPara: 0 })).transform).toBeUndefined()
  })
})

describe('the floating pictures a strip is handed', () => {
  const lineOnly: HfParagraph = { runs: [{ text: 'Northwind Traders quarterly review' }] }

  it('are the ones its lines keep off, not those behind or in front of the text', () => {
    const square = floating()
    const band = floating(undefined, { wrap: 'topBottom' })
    const inFront = floating(undefined, { wrap: 'none' })
    const behind = floating(undefined, { behind: true })
    const hung = floating(undefined, { wrap: 'none', anchorPara: 0 })
    const own = alone()
    expect(hfStripImages([square, band, inFront, behind, hung, own])).toEqual([
      square,
      band,
      hung,
      own,
    ])
    expect(hfStripImages(undefined)).toBeUndefined()
  })

  it('shape its lines without being drawn in it a second time', () => {
    for (const rot of [undefined, 37]) {
      const el = strip('header', [lineOnly], hfStripImages([floating(rot)]))
      const shapers = Array.from(el.querySelectorAll<HTMLElement>('.page-hf-obstacle'))
      // a spacer down to the box, then the box itself on the picture's side
      expect(shapers.map((s) => s.style.float)).toEqual(rot ? ['left'] : ['left', 'left'])
      expect(parseFloat(shapers[shapers.length - 1].style.width)).toBeCloseTo(
        rot ? 160 + (BOX.w - 160) / 2 : 160,
        1,
      )
      expect(el.querySelector('img')).toBeNull()
    }
  })

  it('keep its lines off by the distance the picture asks for at its sides', () => {
    const dist = { l: 12, r: 12, t: 0, b: 0 }
    for (const rot of [undefined, 37]) {
      const [box] = hfSideWrapObstacles('header', [floating(rot, { wrapDistPx: dist })], geom)
      const [bare] = hfSideWrapObstacles('header', [floating(rot)], geom)
      // at the left edge of the column the text runs on its right: that side's distance counts
      expect(box.side).toBe('left')
      expect(box.width - bare.width).toBeCloseTo(12, 5)
      expect([box.top, box.height]).toEqual([bare.top, bare.height])
    }
    // above and below it too
    const tall = hfSideWrapObstacles(
      'header',
      [floating(undefined, { wrapDistPx: { l: 0, r: 0, t: 6, b: 9 } })],
      geom,
    )[0]
    expect([tall.top, tall.height]).toEqual([20 - 6, 80 + 6 + 9])
    // a band from edge to edge keeps its own rule
    const band = floating(undefined, {
      wrap: 'topBottom',
      wrapDistPx: { l: 12, r: 12, t: 6, b: 9 },
    })
    expect(hfSideWrapObstacles('header', [band], geom)[0].height).toBe(80)
  })

  it('leave a strip without them as it was', () => {
    const inFront = floating(undefined, { wrap: 'none' })
    const el = strip('header', [lineOnly], hfStripImages([inFront]))
    expect(el.querySelector('.page-hf-obstacle')).toBeNull()
  })
})

describe('a floating picture of a footer on the pages', () => {
  // the footer strip is 100 px tall: its top is the origin of paragraph offsets
  const box: HfFloatBox = {
    pageW: 816,
    pageH: 1056,
    marginLeft: 96,
    marginRight: 96,
    marginTop: 96,
    marginBottom: 148,
    headerDist: 48,
    sectMarginTop: 96,
    sectMarginBottom: 96,
    paraOriginY: 1056 - 48 - 100,
  }

  it('hangs from the bottom edge of its page in the gap under it', () => {
    // the gap ends a 28 px band and the next page's 96 px top margin below that edge
    const el = makeHfFloatImgEl(floating(37), { ...box, belowPaperPx: 28 + 96 }, 'gapFoot')
    expect(el.className).toBe('page-hf-float-img')
    expect(el.style.left).toBe('96px')
    expect(el.dataset.paperX).toBe('96.0')
    expect(el.style.top).toBe(`calc(100% - ${1056 + 124 - (908 + 20)}px)`)
    expect(el.style.transform).toBe('rotate(37deg)')
  })

  it('hangs from the bottom edge of the pages on the last one', () => {
    const el = makeHfFloatImgEl(floating(), box, 'tail')
    expect(el.style.left).toBe('96px')
    expect(el.dataset.paperX).toBeUndefined()
    expect(el.style.top).toBe(`calc(100% - ${1056 - (908 + 20)}px)`)
  })

  it('is level with the text it shapes, as in a header', () => {
    expect(makeHfFloatImgEl(floating(), box, 'tail').style.zIndex).toBe('1')
    const behind = makeHfFloatImgEl(floating(undefined, { behind: true }), box, 'tail')
    expect(behind.style.zIndex).toBe('')
    expect(behind.dataset.hfBehind).toBe('true')
  })
})
