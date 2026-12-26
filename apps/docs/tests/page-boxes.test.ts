// @vitest-environment jsdom
/** The page boxes a pagination pass leaves, what reading them costs, and the gridlines and snapping laid page by page from them. */
import { afterEach, describe, expect, it, vi } from 'vitest'
import type { SectionSettings } from '@genoffice/docx-engine'
import type { PageCut, PageGapFacts } from '../src/renderer/pagination-cuts'
import {
  latestPageBoxes,
  onPageBoxes,
  pageBoxAt,
  pageBoxesOf,
  publishPageBoxes,
  type PageBox,
} from '../src/renderer/editor/page-boxes'
import {
  gridGeometry,
  setActiveDrawingGrid,
  setSnapsToGrid,
  showPageGrids,
  snappedDragPointer,
  snappedPoint,
  snappedResize,
  syncPageGrids,
} from '../src/renderer/editor/drawing-grid'

const portrait = {
  pageWidth: 12240,
  pageHeight: 15840,
  marginLeft: 1440,
  marginRight: 1440,
  marginTop: 1440,
  marginBottom: 1440,
} as SectionSettings
const landscape = {
  pageWidth: 15840,
  pageHeight: 12240,
  marginLeft: 720,
  marginRight: 1080,
  marginTop: 1080,
  marginBottom: 720,
} as SectionSettings

const gap = (facts: Partial<PageGapFacts>): PageGapFacts => ({
  kind: 'block',
  heightPx: 220,
  marginBottomPx: 96,
  marginTopPx: 96,
  marginLeftPx: 216,
  pullUpPx: 0,
  repeatHeaderPx: 0,
  ...facts,
})
const cut = (pageNo: number, section: number, more: Partial<PageCut>): PageCut =>
  ({ pageNo, section, start: 0, gapOffsetPx: 0, hf: { footerPx: 0 }, ...more }) as PageCut

/** two portrait pages centred on the paper of a landscape third */
const threePages = (): PageCut[] => [
  cut(1, 0, {}),
  cut(2, 0, { start: 864, gapOffsetPx: 220, gap: gap({ flowTopPx: 864 }) }),
  cut(3, 1, {
    start: 1728,
    gapOffsetPx: 416,
    gap: gap({
      flowTopPx: 1728,
      heightPx: 196,
      marginTopPx: 72,
      marginLeftPx: 48,
      pageBox: { left: 0, width: 1056 },
    }),
  }),
]
const input = {
  origin: { x: 10, y: 0 },
  height: 2984,
  // the editor box is padded by the first section's margin: the centring is not in it
  first: { marginTop: 96, marginLeft: 96, left: 120, width: 816 },
  settingsOf: (section: number) => (section === 0 ? portrait : landscape),
}
const boxesOf = (cuts = threePages()) => pageBoxesOf(cuts, input)

afterEach(() => {
  publishPageBoxes(null)
  setSnapsToGrid(false)
  setActiveDrawingGrid(null)
  document.body.innerHTML = ''
})

describe('page boxes of a pass', () => {
  it('gives every sheet its place and its own margins', () => {
    expect(boxesOf()).toEqual([
      {
        page: 0,
        section: 0,
        left: 130,
        top: 0,
        width: 816,
        height: 1056,
        margin: { left: 96, top: 96, right: 96, bottom: 96 },
      },
      {
        page: 1,
        section: 0,
        left: 130,
        top: 1084,
        width: 816,
        height: 1056,
        margin: { left: 96, top: 96, right: 96, bottom: 96 },
      },
      {
        page: 2,
        section: 1,
        left: 10,
        top: 2168,
        width: 1056,
        height: 816,
        margin: { left: 48, top: 72, right: 72, bottom: 48 },
      },
    ])
  })

  it('swaps the side margins of an even page when the margins mirror', () => {
    const set = { ...portrait, marginLeft: 1440, marginRight: 720 } as SectionSettings
    const cuts = threePages().slice(0, 2)
    cuts[1].gap!.marginLeftPx = 120 + 48
    const boxes = pageBoxesOf(cuts, { ...input, settingsOf: () => set, mirrorMargins: true })
    expect(boxes[0].margin).toMatchObject({ left: 96, right: 48 })
    expect(boxes[1].margin).toMatchObject({ left: 48, right: 96 })
  })

  it('ends the body of a page where a footer picture standing over it does', () => {
    const cuts = threePages().slice(0, 2)
    cuts[1].hf = { ...cuts[1].hf, footerRisePx: 196 }
    const boxes = pageBoxesOf(cuts, { ...input, settingsOf: () => portrait })
    expect(boxes.map((b) => b.margin.bottom)).toEqual([96, 196])
  })

  it('keeps one sheet across a turn drawn without a band', () => {
    const cuts = threePages()
    cuts[1].gap = gap({ kind: 'cut', heightPx: 0, marginBottomPx: 0, marginTopPx: 0 })
    cuts[1].gapOffsetPx = 0
    const boxes = boxesOf(cuts)
    expect(boxes.map((b) => b.page)).toEqual([0, 2])
    expect(boxes[0].height).toBe(96 + 1728 + 96)
    // joined at the end, the sheet runs to the end of the canvas
    cuts[2].gap = cuts[1].gap
    expect(boxesOf(cuts)).toMatchObject([{ page: 0, height: 2984 }])
  })

  it('ends a last sheet at its paper, not where the canvas ends', () => {
    const boxes = pageBoxesOf(threePages(), { ...input, height: 5000 })
    expect(boxes[2].height).toBe(816)
  })

  it('finds the sheet at a height, the band below going with the sheet above', () => {
    const boxes = boxesOf()
    expect(pageBoxAt(boxes, -5)?.page).toBe(0)
    expect(pageBoxAt(boxes, 1070)?.page).toBe(0)
    expect(pageBoxAt(boxes, 1084)?.page).toBe(1)
    expect(pageBoxAt(boxes, 2500)?.page).toBe(2)
    expect(pageBoxAt([], 0)).toBeUndefined()
  })
})

const canvas = () => {
  document.body.innerHTML =
    '<div class="doc-zoom"><div class="page-wrap"><div class="doc-page"><p id="p">x</p></div></div></div>'
  const wrap = document.querySelector('.page-wrap') as HTMLElement
  const page = document.querySelector('.doc-page') as HTMLElement
  page.style.padding = '96px'
  const rect = { left: 40, top: 50, right: 0, bottom: 0, width: 0, height: 0 } as DOMRect
  wrap.getBoundingClientRect = () => rect
  page.getBoundingClientRect = () => rect
  return { wrap, el: document.getElementById('p')! }
}

describe('what a pass costs', () => {
  it('reads nothing while nobody listens, and once per pass however many ask', () => {
    const { wrap } = canvas()
    const read = vi.fn(() => ({ wrap, boxes: boxesOf() }))
    for (let pass = 0; pass < 50; pass++) publishPageBoxes(read)
    expect(read).not.toHaveBeenCalled()

    expect(latestPageBoxes()?.boxes).toHaveLength(3)
    latestPageBoxes()
    expect(read).toHaveBeenCalledTimes(1)

    const seen: number[] = []
    const stop = onPageBoxes((pass) => seen.push(pass?.boxes.length ?? 0))
    const also = onPageBoxes(() => {})
    expect(read).toHaveBeenCalledTimes(1)
    publishPageBoxes(read)
    publishPageBoxes(read)
    expect(read).toHaveBeenCalledTimes(3)
    expect(seen).toEqual([3, 3, 3])
    stop()
    also()
    publishPageBoxes(read)
    expect(read).toHaveBeenCalledTimes(3)
  })

  it('writes only the layers of pages whose box changed', () => {
    const { wrap } = canvas()
    const g = gridGeometry(null)
    const pages = (n: number, lastHeight = 1056): PageBox[] =>
      Array.from({ length: n }, (_, i) => ({
        page: i,
        section: 0,
        left: 0,
        top: i * 1084,
        width: 816,
        height: i === n - 1 ? lastHeight : 1056,
        margin: { left: 96, top: 96, right: 96, bottom: 96 },
      }))
    expect(syncPageGrids(wrap, pages(200), g)).toBe(200)
    const layer = wrap.querySelector('.page-grids')!
    const kept = Array.from(layer.children)
    const styled = vi.fn()
    for (const el of kept) {
      const style = (el as HTMLElement).style
      const cssText = Object.getOwnPropertyDescriptor(Object.getPrototypeOf(style), 'cssText')!
      Object.defineProperty(style, 'cssText', {
        configurable: true,
        get: () => cssText.get!.call(style),
        set: (v: string) => {
          styled()
          cssText.set!.call(style, v)
        },
      })
    }
    // a pass that moved nothing
    expect(syncPageGrids(wrap, pages(200), g)).toBe(0)
    // the last page grew
    expect(syncPageGrids(wrap, pages(200, 1100), g)).toBe(1)
    // a page was added at the end, the old last one back at full height
    expect(syncPageGrids(wrap, pages(201), g)).toBe(2)
    expect(styled).toHaveBeenCalledTimes(2)
    expect(Array.from(layer.children).slice(0, 200)).toEqual(kept)
    expect(syncPageGrids(wrap, pages(3), g)).toBe(0)
    expect(layer.children).toHaveLength(3)
    // the wrap's class list is React's: the layer alone marks the wrap
    expect(wrap.className).toBe('page-wrap')
    expect(syncPageGrids(wrap, [], g)).toBe(0)
    expect(wrap.querySelector('.page-grids')).toBeNull()
  })
})

describe('gridlines page by page', () => {
  const layers = (wrap: HTMLElement) =>
    Array.from(wrap.querySelectorAll<HTMLElement>('.page-grids > .page-grid')).map((el) => ({
      page: el.dataset.page,
      left: el.style.left,
      top: el.style.top,
      width: el.style.width,
      height: el.style.height,
      at: el.style.backgroundPosition,
    }))

  it('starts over at the margin corner of every page and leaves the bands empty', () => {
    const { wrap } = canvas()
    publishPageBoxes(() => ({ wrap, boxes: boxesOf() }))
    const stop = showPageGrids(null)
    expect(layers(wrap)).toEqual([
      { page: '0', left: '226px', top: '96px', width: '624px', height: '864px', at: '' },
      { page: '1', left: '226px', top: '1180px', width: '624px', height: '864px', at: '' },
      { page: '2', left: '58px', top: '2240px', width: '936px', height: '696px', at: '' },
    ])
    stop()
    expect(wrap.querySelector('.page-grids')).toBeNull()
  })

  it('counts the lines from the origin of the grid on every page', () => {
    const { wrap } = canvas()
    publishPageBoxes(() => ({ wrap, boxes: boxesOf() }))
    // 0.5 in right of and 0.25 in below the page corner
    const stop = showPageGrids({ ownOrigin: true, horizontalOrigin: 720, verticalOrigin: 360 })
    expect(layers(wrap).map((l) => l.at)).toEqual(['-48px -72px', '-48px -72px', '0px -48px'])
    stop()
  })

  it('follows the passes while shown, and goes when the canvas shows no sheets', () => {
    const { wrap } = canvas()
    const stop = showPageGrids(null)
    expect(wrap.querySelector('.page-grids')).toBeNull()
    publishPageBoxes(() => ({ wrap, boxes: boxesOf().slice(0, 2) }))
    expect(layers(wrap)).toHaveLength(2)
    publishPageBoxes(() => ({ wrap, boxes: boxesOf() }))
    expect(layers(wrap)).toHaveLength(3)
    publishPageBoxes(null)
    expect(wrap.querySelector('.page-grids')).toBeNull()
    stop()
  })
})

describe('snapping on the page of the object', () => {
  const at = (clientX: number, clientY: number) => ({ clientX, clientY })

  it('snaps to the grid of the page under the pointer', () => {
    const { wrap, el } = canvas()
    setActiveDrawingGrid({ horizontalSpacing: 360, verticalSpacing: 360 })
    setSnapsToGrid(true)
    // before any pass: the first page's margin corner, (40 + 96, 50 + 96)
    expect(snappedPoint(el, at(300, 1300))).toEqual({ x: 304, y: 1298 })
    publishPageBoxes(() => ({ wrap, boxes: boxesOf() }))
    // the first page reads as before
    expect(snappedPoint(el, at(300, 200))).toEqual({ x: 304, y: 194 })
    // page 2: text area from (40 + 226, 50 + 1180)
    expect(snappedPoint(el, at(300, 1300))).toEqual({ x: 290, y: 1302 })
    // page 3, landscape: from (40 + 58, 50 + 2240)
    expect(snappedPoint(el, at(300, 2400))).toEqual({ x: 290, y: 2410 })
  })

  it('snaps on a first page centred on a wider paper to where its lines are', () => {
    const { wrap, el } = canvas()
    wrap.classList.add('paper-mixed')
    setActiveDrawingGrid({ horizontalSpacing: 360, verticalSpacing: 360 })
    setSnapsToGrid(true)
    publishPageBoxes(() => ({ wrap, boxes: boxesOf() }))
    const stop = showPageGrids(null)
    const first = wrap.querySelector<HTMLElement>('.page-grid')!
    expect([first.style.left, first.style.width]).toEqual(['226px', '624px'])
    // the layer's corner on screen is (40 + 226, 50 + 96)
    expect(snappedPoint(el, at(300, 200))).toEqual({ x: 290, y: 194 })
    stop()
  })

  it('takes the own origin from the corner of that page', () => {
    const { wrap, el } = canvas()
    setActiveDrawingGrid({
      horizontalSpacing: 360,
      verticalSpacing: 360,
      ownOrigin: true,
      horizontalOrigin: 150,
      verticalOrigin: 75,
    })
    setSnapsToGrid(true)
    publishPageBoxes(() => ({ wrap, boxes: boxesOf() }))
    // page 3's corner at (40 + 10, 50 + 2168), the origin 10 px right of and 5 px below it
    expect(snappedPoint(el, at(300, 2400))).toEqual({ x: 300, y: 2391 })
  })

  it('moves and resizes an object by the page its top is on', () => {
    const { wrap, el } = canvas()
    setActiveDrawingGrid({ horizontalSpacing: 360, verticalSpacing: 360 })
    setSnapsToGrid(true)
    publishPageBoxes(() => ({ wrap, boxes: boxesOf() }))
    // the corner comes to (283, 1307): page 2's points nearest are (290, 1302)
    const pointer = snappedDragPointer(
      el,
      { x: 500, y: 1400 },
      { left: 280, top: 1300 },
      at(503, 1407),
    )
    expect(pointer).toEqual({ x: 510, y: 1402 })
    const size = snappedResize(
      el,
      {
        box: { left: 290, top: 1302, right: 390, bottom: 1362 },
        zoom: 1,
        start: { w: 100, h: 60 },
        x: 'right',
        y: 'bottom',
        min: { w: 8, h: 8 },
      },
      { w: 111, h: 75 },
      at(0, 0),
    )
    // right side to 410 (5 steps from 290), bottom to 1374 (3 steps from 1302)
    expect(size).toEqual({ w: 120, h: 72 })
  })
})
