import { describe, expect, it } from 'vitest'
import {
  anchorBoxLift,
  computeSectionedSlicesF2,
  hoistWindow,
  measureBlocks,
  pinnedFloatPage,
} from '../src/renderer/pagination'
import {
  hoistPlan,
  hoistSlotOf,
  pinnedCloneCss,
} from '../src/renderer/components/PaginationPreview'
import type { FloatBox } from '../src/renderer/pagination-types'

const rectOf = (top: number, height: number) =>
  ({
    top,
    height,
    bottom: top + height,
    left: 0,
    right: 100,
    width: 100,
    x: 0,
    y: top,
    toJSON: () => ({}),
  }) as DOMRect

// paragraph, paragraph, then a wrapSquare textbox paragraph whose anchor offset
// (-150px) is painted as a wrapper translate: its rect sits 150px above its flow slot
function flow(zoom: number, shifted = true) {
  const pm = document.createElement('div')
  const add = (tag: string, top: number, height: number, html: string) => {
    const el = document.createElement(tag)
    el.innerHTML = html
    el.getBoundingClientRect = () => rectOf(top * zoom, height * zoom)
    pm.appendChild(el)
    return el
  }
  add('p', 0, 100, 'one')
  add('p', 100, 100, 'two')
  const box = add(
    'div',
    shifted ? 50 : 200,
    120,
    '<div class="doc-textbox-stray">anchor text</div><div class="doc-textbox">box</div>',
  )
  box.className = 'doc-protected doc-protected-passthrough doc-protected-textboxes'
  if (shifted) {
    box.style.transform = 'translate(40px,-150px)'
    box.dataset.anchorDy = '-150'
  }
  add('p', 320, 50, 'after')
  return pm
}

describe('measureBlocks — column breaks', () => {
  function flowWithColBreak(html: string) {
    const pm = document.createElement('div')
    const add = (top: number, height: number, inner: string) => {
      const el = document.createElement('p')
      el.innerHTML = inner
      el.getBoundingClientRect = () => rectOf(top, height)
      pm.appendChild(el)
    }
    add(0, 20, 'one')
    add(20, 20, html)
    add(40, 20, 'after')
    return pm
  }

  it('a leading (break-only) column break opens the next column with its own block', () => {
    const { blocks } = measureBlocks(flowWithColBreak('<br class="doc-col-br">'), 0, 1)
    expect(blocks[1].colBreakBefore).toBe(true)
    expect(blocks[1].colBreakAfter).toBeUndefined()
  })

  it('a trailing column break pushes the next block', () => {
    const { blocks } = measureBlocks(flowWithColBreak('text<br class="doc-col-br">'), 0, 1)
    expect(blocks[1].colBreakBefore).toBeUndefined()
    expect(blocks[1].colBreakAfter).toBe(true)
  })
})

describe('hoistWindow', () => {
  it('plain page: the page window, dy from the flow start', () => {
    expect(hoistWindow({ start: 100, end: 500 } as never, 160)).toEqual({
      start: 100,
      end: 500,
      dy: 60,
      multiCol: false,
    })
  })

  it('regioned page: the anchor column window, dy from the region top', () => {
    const slice = {
      start: 0,
      end: 300,
      regions: [
        { top: 0, height: 100, section: 0, columns: [{ start: 0, end: 100 }] },
        {
          top: 100,
          height: 200,
          section: 1,
          columns: [
            { start: 100, end: 200 },
            { start: 200, end: 300 },
          ],
        },
      ],
    } as never
    expect(hoistWindow(slice, 230)).toEqual({ start: 200, end: 300, dy: 130, multiCol: true })
    expect(hoistWindow(slice, 50)).toEqual({ start: 0, end: 100, dy: 50, multiCol: false })
    expect(hoistWindow(slice, 400)).toBeNull()
  })
})

describe('measureBlocks — anchor-shifted textbox wrapper', () => {
  it('measures the flow slot, not the translated paint rect', () => {
    const { blocks } = measureBlocks(flow(1), 0, 1)
    expect(blocks.map((b) => b.top)).toEqual([0, 100, 200, 320])
    expect(blocks[2].height).toBe(120)
  })

  it('scales the shift with the zoom factor', () => {
    const { blocks } = measureBlocks(flow(1.5), 0, 1.5)
    expect(blocks.map((b) => Math.round(b.top))).toEqual([0, 100, 200, 320])
  })

  it('leaves unshifted wrappers alone', () => {
    const { blocks } = measureBlocks(flow(1, false), 0, 1)
    expect(blocks[2].top).toBe(200)
  })

  it('slices the block on its own page instead of over the previous text', () => {
    const { blocks, totalHeight } = measureBlocks(flow(1), 0, 1)
    const slices = computeSectionedSlicesF2(
      blocks,
      [{ contentHeight: 250, forceBreak: false }],
      totalHeight,
    )
    expect(slices.map((s) => s.start)).toEqual([0, 200])
    for (let i = 1; i < slices.length; i++) {
      expect(slices[i].start).toBeGreaterThanOrEqual(slices[i - 1].end)
    }
  })
})

describe('pinnedCloneCss — anchor-shifted wrappers', () => {
  it('hides the ride-along copies on non-owning pages', () => {
    const css = pinnedCloneCss(2)
    expect(css).toContain(
      '.pv-page[data-pv-page="1"] [data-anchor-dy][data-pin-page]:not([data-pin-page="1"]){visibility:hidden;}',
    )
  })
})

describe('anchorBoxLift', () => {
  it('leaves a box inside the window alone', () => {
    expect(anchorBoxLift(1100, 1500, 1000, 1900)).toBe(0)
  })

  it('brings a box reaching above the window top down onto the page', () => {
    expect(anchorBoxLift(850, 1300, 1000, 1900)).toBe(150)
  })

  it('moves a box overrunning the window bottom back up', () => {
    expect(anchorBoxLift(1700, 2100, 1000, 1900)).toBe(-200)
  })

  it('never lifts a window-tall box above the top', () => {
    expect(anchorBoxLift(1200, 2300, 1000, 1900)).toBe(-200)
  })
})

describe('measureBlocks — first-block lead fold', () => {
  it('records the folded lead so the slot top can be recovered', () => {
    const pm = document.createElement('div')
    const el = document.createElement('div')
    el.className = 'doc-protected doc-protected-passthrough doc-protected-textboxes'
    el.innerHTML = '<div class="doc-textbox">box</div>'
    el.dataset.anchorDy = '-100'
    el.getBoundingClientRect = () => rectOf(-80, 120)
    pm.appendChild(el)
    const { blocks } = measureBlocks(pm, 0, 1)
    expect(blocks[0].top).toBe(0)
    expect(blocks[0].leadFoldPx).toBe(20)
    expect(blocks[0].height).toBe(140)
  })
})

describe('measureBlocks — zero-height pageBreakBefore carriers', () => {
  it('keeps each carrier and its floats on a distinct virtual slot', () => {
    const pm = document.createElement('div')
    const add = (tag: string, top: number, height: number, cls: string, html = '') => {
      const el = document.createElement(tag)
      el.className = cls
      el.innerHTML = html
      el.getBoundingClientRect = () => rectOf(top, height)
      pm.appendChild(el)
      return el
    }
    add('p', 0, 100, '')
    const box = '<div class="doc-textbox">a</div>'
    for (let i = 0; i < 3; i++) {
      const el = add(
        'div',
        100,
        0,
        'doc-protected doc-protected-passthrough doc-protected-floating page-break-before',
        box,
      )
      ;(el.firstElementChild as HTMLElement).getBoundingClientRect = () => rectOf(300, 50)
    }
    const { blocks, floats } = measureBlocks(pm, 0, 1)
    expect(blocks.length).toBe(4)
    const tops = blocks.slice(1).map((b) => b.top)
    expect(tops[0]).toBe(100)
    expect(tops[1]).toBeGreaterThan(tops[0])
    expect(tops[2]).toBeGreaterThan(tops[1])
    expect(blocks.slice(1).every((b) => b.breakBefore)).toBe(true)
    expect(floats.map((f) => f.anchorTop)).toEqual(tops)
    const slices = computeSectionedSlicesF2(
      blocks,
      [{ contentHeight: 800, forceBreak: false }],
      100,
    )
    expect(slices.length).toBe(4)
    expect(floats.map((f) => pinnedFloatPage(slices, f.anchorTop))).toEqual([1, 2, 3])
  })
})

describe('hoistPlan', () => {
  const f = (over: Partial<FloatBox>): FloatBox => ({
    el: null as unknown as HTMLElement,
    top: 0,
    height: 10,
    anchorTop: 0,
    pinned: false,
    pageRelV: false,
    ...over,
  })
  it('re-pins every box of an all anchor-relative wrapper', () => {
    const boxes = [f({ top: 5 }), f({ top: 30 })]
    expect(hoistPlan(boxes)).toEqual({ boxes, mixed: false })
  })
  it('skips wrappers that are pinned or entirely page-relative', () => {
    expect(hoistPlan([f({ pinned: true }), f({})])).toBeNull()
    expect(hoistPlan([f({ pageRelV: true }), f({ pageRelV: true })])).toBeNull()
  })
  it('hoists only the anchor-relative boxes of a mixed wrapper and flags it', () => {
    const anchored = f({ top: 12 })
    expect(hoistPlan([f({ pageRelV: true }), anchored])).toEqual({ boxes: [anchored], mixed: true })
  })
})

describe('hoistSlotOf', () => {
  const box = (style: string) => ({ el: { getAttribute: () => style } as unknown as HTMLElement })
  it('reads plain, paper-edge and paper-clamped left offsets as the left slot', () => {
    expect(hoistSlotOf(box('position:absolute;left:12.5px;top:3px'))).toBe('left')
    expect(hoistSlotOf(box('left:calc(40px - var(--doc-margin-left,0px));top:0px'))).toBe('left')
    expect(
      hoistSlotOf(
        box(
          'position:absolute;left:clamp(calc(0px - var(--doc-margin-left,0px)), -30.0px, calc(var(--doc-content-w,100%) - 200px + var(--doc-margin-right,0px)));top:4px',
        ),
      ),
    ).toBe('left')
  })
  it('keeps the centre and right slots and rejects unknown offsets', () => {
    expect(hoistSlotOf(box('left:50%;top:0px'))).toBe('center')
    expect(hoistSlotOf(box('right:0;top:0px'))).toBe('right')
    expect(hoistSlotOf(box('top:0px'))).toBeNull()
  })
})

it('retains an overlay picture anchor in the section flow without charging its height', () => {
  const pm = document.createElement('div')
  const picture = document.createElement('div')
  picture.className = 'doc-protected doc-protected-image doc-img-float img-wrap-front'
  picture.dataset.idx = '14'
  picture.getBoundingClientRect = () => rectOf(100, 0)
  const wrap = document.createElement('div')
  wrap.className = 'doc-img-wrap'
  wrap.getBoundingClientRect = () => rectOf(100, 80)
  picture.append(wrap)
  const before = document.createElement('p')
  before.textContent = 'Before the photograph'
  before.getBoundingClientRect = () => rectOf(0, 100)
  const after = document.createElement('p')
  after.textContent = 'Following the photograph'
  after.getBoundingClientRect = () => rectOf(100, 30)
  pm.append(before, picture, after)

  const { blocks, floats, totalHeight } = measureBlocks(pm, 0, 1)
  expect(blocks[1]).toMatchObject({ el: picture, docxIndex: 14, top: 100, height: 0 })
  expect(blocks[2]).toMatchObject({ el: after, top: 100, height: 30 })
  expect(floats[0]).toMatchObject({ el: wrap, anchorTop: 100, height: 80 })
  expect(totalHeight).toBe(130)
})
