import { describe, expect, it } from 'vitest'
import type { RenderSlide } from '@genoffice/pptx-render'
import type { SlideObjectRow } from '../src/shared/ipc'
import { alignedPositions, overlappingIds } from '../src/renderer/arrange-actions'
import { submenuPlacement } from '../src/renderer/components/RibbonSubmenu'
import { dropIndex, mergeLayerOrder, moveLayer } from '../src/renderer/reorder-view'
import {
  dropStackIndex,
  lockAllTargets,
  membersOf,
  paneLines,
} from '../src/renderer/selection-pane'
import { GUIDE_STEP_EMU, gridDrawStep, newGuidePosition } from '../src/renderer/use-grid-guides'

const SLIDE = { w: 1000, h: 500 }
const rect = (x: number, y: number, w = 100, h = 50) => ({ x, y, w, h })

describe('align to slide / align selected objects', () => {
  it('aligns several objects to their own bounds, or to the slide when told to', () => {
    const rects = [rect(100, 100), rect(300, 200, 200, 50)]
    expect(alignedPositions(rects, 'left', 'selection', SLIDE)).toEqual([
      { x: 100, y: 100 },
      { x: 100, y: 200 },
    ])
    expect(alignedPositions(rects, 'right', 'slide', SLIDE)).toEqual([
      { x: 900, y: 100 },
      { x: 800, y: 200 },
    ])
    expect(alignedPositions(rects, 'center-v', 'slide', SLIDE)).toEqual([
      { x: 100, y: 225 },
      { x: 300, y: 225 },
    ])
  })

  it('distributes three or more between the outermost two', () => {
    const rects = [rect(0, 0), rect(150, 0), rect(500, 0)]
    expect(alignedPositions(rects, 'distribute-h', 'selection', SLIDE)?.map((p) => p.x)).toEqual([
      0, 250, 500,
    ])
    expect(alignedPositions(rects.slice(0, 2), 'distribute-h', 'selection', SLIDE)).toBeNull()
  })

  it('distributes over the slide with equal gaps to its edges, down to one object', () => {
    expect(alignedPositions([rect(10, 10)], 'distribute-h', 'slide', SLIDE)).toEqual([
      { x: 450, y: 10 },
    ])
    const two = alignedPositions(
      [rect(700, 0, 200, 50), rect(10, 0, 200, 50)],
      'distribute-h',
      'slide',
      SLIDE,
    )
    expect(two?.map((p) => p.x)).toEqual([600, 200])
    expect(alignedPositions([rect(0, 0, 100, 100)], 'distribute-v', 'slide', SLIDE)).toEqual([
      { x: 0, y: 200 },
    ])
  })
})

describe('reorder objects', () => {
  const node = (sourceId: string, x: number, extra: object = {}) =>
    ({ sourceId, box: { x, y: 0, w: 100, h: 100 }, ...extra }) as unknown as RenderSlide['nodes'][0]

  it('finds what overlaps the picked object, leaving master decorations out', () => {
    const slide = {
      nodes: [node('a', 0), node('b', 50), node('c', 400), node('m', 0, { decoration: true })],
    }
    expect(overlappingIds(slide, 'a')).toEqual(['a', 'b'])
    expect(overlappingIds(slide, 'c')).toEqual(['c'])
    expect(overlappingIds(slide, 'zz')).toEqual([])
  })

  it('moves a layer and reads the drop slot from the drag distance', () => {
    expect(moveLayer(['a', 'b', 'c', 'd'], 0, 2)).toEqual(['b', 'c', 'a', 'd'])
    expect(moveLayer(['a', 'b', 'c'], 2, 0)).toEqual(['c', 'a', 'b'])
    expect(dropIndex(1, 160, 100, 4)).toBe(3)
    expect(dropIndex(1, -900, 100, 4)).toBe(0)
    expect(dropIndex(1, 40, 100, 4)).toBe(1)
    expect(dropIndex(1, 40, 0, 4)).toBe(1)
  })

  it('rearranged layers trade places among themselves; hidden and other objects keep theirs', () => {
    expect(mergeLayerOrder(['a', 'hidden', 'b', 'far', 'c'], ['c', 'a', 'b'])).toEqual([
      'c',
      'hidden',
      'a',
      'far',
      'b',
    ])
  })
})

describe('selection pane tree, lock and drag', () => {
  const row = (sourceId: string, over: Partial<SlideObjectRow> = {}): SlideObjectRow => ({
    sourceId,
    name: sourceId,
    hidden: false,
    kind: 'shape',
    locked: false,
    ...over,
  })
  const group = row('g', {
    kind: 'group',
    children: [
      { sourceId: 'g1', nvId: '11', name: 'one', kind: 'shape', hidden: false, locked: true },
      {
        sourceId: 'g2',
        nvId: '12',
        name: 'inner',
        kind: 'group',
        hidden: false,
        locked: false,
        children: [
          {
            sourceId: 'g2a',
            nvId: '13',
            name: 'deep',
            kind: 'shape',
            hidden: false,
            locked: false,
          },
          {
            sourceId: 'nv:14',
            nvId: '14',
            name: 'gone',
            kind: 'shape',
            hidden: true,
            locked: false,
          },
        ],
      },
    ],
  })
  const rows = [row('top'), group, row('back')]

  it('shows members only under expanded groups, each knowing the member the slide can pick', () => {
    expect(paneLines(rows, new Set()).map((l) => l.sourceId)).toEqual(['top', 'g', 'back'])
    // a group is remembered by what an edit does not renew: its own key, then its members' ids in the file
    const open = paneLines(rows, new Set(['g', 'g/12']))
    expect(open.map((l) => [l.sourceId, l.depth, l.memberId])).toEqual([
      ['top', 0, undefined],
      ['g', 0, undefined],
      ['g1', 1, 'g1'],
      ['g2', 1, 'g2'],
      ['g2a', 2, 'g2'],
      ['nv:14', 2, 'g2'],
      ['back', 0, undefined],
    ])
    // a member's own name, lock and visibility, with the id that names it to the main process
    expect(open.map((l) => [l.nvId, l.locked, l.hidden])).toEqual([
      [undefined, false, false],
      [undefined, false, false],
      ['11', true, false],
      ['12', false, false],
      ['13', false, false],
      ['14', false, true],
      [undefined, false, false],
    ])
    expect(open.find((l) => l.sourceId === 'g')?.expandable).toBe(true)
    expect(open.every((l) => l.top.sourceId === (l.depth ? 'g' : l.sourceId))).toBe(true)
  })

  it('Lock All locks what is still free; once nothing is, it becomes Unlock All', () => {
    expect(lockAllTargets([row('a'), row('b', { locked: true })])).toEqual({
      locked: true,
      sourceIds: ['a'],
    })
    expect(lockAllTargets([row('a', { locked: true })])).toEqual({
      locked: false,
      sourceIds: ['a'],
    })
  })

  it('turns a drop in the frontmost-first list into a place in the back-to-front stack', () => {
    // stack back to front: back, g, top
    expect(dropStackIndex(rows, 'back', 'top')).toBe(2)
    expect(dropStackIndex(rows, 'top', null)).toBe(0)
    expect(dropStackIndex(rows, 'top', 'back')).toBe(1)
    expect(dropStackIndex(rows, 'top', 'g')).toBeNull()
    expect(dropStackIndex(rows, 'back', null)).toBeNull()
    expect(dropStackIndex(rows, 'g', 'g')).toBeNull()
  })

  it('a member dropped among the members of its own group gets its place there', () => {
    expect(membersOf(rows, 'g').map((m) => m.sourceId)).toEqual(['g1', 'g2'])
    expect(membersOf(rows, 'g2').map((m) => m.sourceId)).toEqual(['g2a', 'nv:14'])
    expect(membersOf(rows, 'top')).toEqual([])
    // g holds, back to front: g2, g1
    expect(dropStackIndex(membersOf(rows, 'g'), 'g1', null)).toBe(0)
    expect(dropStackIndex(membersOf(rows, 'g'), 'g2', 'g1')).toBe(1)
    expect(dropStackIndex(membersOf(rows, 'g'), 'g1', 'g2')).toBeNull()
  })
})

describe('cascading submenu placement', () => {
  const size = { width: 200, height: 300 }
  it('opens to the right, flips left near the edge, and stays inside a narrow window', () => {
    const wide = { width: 1400, height: 800 }
    expect(submenuPlacement({ left: 100, right: 300, top: 200 }, size, wide)).toMatchObject({
      left: 300,
      top: 196,
    })
    expect(submenuPlacement({ left: 1100, right: 1300, top: 200 }, size, wide).left).toBe(900)
    const narrow = { width: 360, height: 800 }
    const p = submenuPlacement({ left: 120, right: 300, top: 200 }, size, narrow)
    expect(p.left).toBeGreaterThanOrEqual(0)
    expect(p.left + size.width).toBeLessThanOrEqual(narrow.width)
  })

  it('slides up in a short window and caps its height', () => {
    const p = submenuPlacement({ left: 0, right: 100, top: 380 }, size, { width: 900, height: 400 })
    expect(p.top).toBe(96)
    const tall = submenuPlacement(
      { left: 0, right: 100, top: 50 },
      { width: 200, height: 900 },
      { width: 900, height: 400 },
    )
    expect(tall.top).toBe(4)
    expect(tall.maxHeight).toBe(392)
  })
})

describe('guides and grid', () => {
  // PowerPoint, 4:3 deck: centre guides at 2880 / 2160, Add Vertical Guide gave 2980 then 3080,
  // Add Horizontal Guide 2260 then 2360 (eighths of a point; the slide is 5760 x 4320)
  it('a new guide lands 12.5 pt past the last one of its orientation, starting from the centre guide', () => {
    const stepV = GUIDE_STEP_EMU / 9144000
    const stepH = GUIDE_STEP_EMU / 6858000
    const guides: Array<{ axis: 'v' | 'h'; pos: number }> = [
      { axis: 'h', pos: 0.5 },
      { axis: 'v', pos: 0.5 },
    ]
    const units = (axis: 'v' | 'h') =>
      guides
        .filter((g) => g.axis === axis)
        .map((g) => Math.round(g.pos * (axis === 'v' ? 5760 : 4320)))
    for (const axis of ['v', 'v', 'h', 'h'] as const) {
      guides.push({ axis, pos: newGuidePosition(guides, axis, axis === 'v' ? stepV : stepH) })
    }
    expect(units('v')).toEqual([2880, 2980, 3080])
    expect(units('h')).toEqual([2160, 2260, 2360])
    expect(newGuidePosition([], 'v', stepV)).toBe(0.5)
    expect(newGuidePosition([{ axis: 'v', pos: 0.995 }], 'v', stepV)).toBe(1)
  })

  it('thins the drawn grid out when its lines would crowd the screen', () => {
    expect(gridDrawStep(48, 1)).toBe(48)
    expect(gridDrawStep(8, 0.5)).toBe(16)
    expect(gridDrawStep(2, 1)).toBe(8)
    expect(gridDrawStep(0, 1)).toBe(0)
  })
})
