// @vitest-environment jsdom
import { afterEach, describe, expect, it } from 'vitest'
import {
  gridGeometry,
  gridlinesCss,
  resizeDragOf,
  setActiveDrawingGrid,
  setSnapsToGrid,
  setSnapsToObjects,
  snapToStep,
  snappedDragPointer,
  snappedPoint,
  snappedResize,
  snapsToGrid,
} from '../src/renderer/editor/drawing-grid'
import {
  drawingGridChanges,
  drawingGridFieldsOf,
  drawingGridOfFields,
} from '../src/renderer/components/DrawingGridDialog'

const pageAt = (left: number, top: number, padding: number) => {
  document.body.innerHTML =
    '<div class="doc-zoom"><div class="doc-page"><p id="p">x</p></div></div>'
  const page = document.querySelector('.doc-page') as HTMLElement
  page.style.padding = `${padding}px`
  page.getBoundingClientRect = () =>
    ({ left, top, right: 0, bottom: 0, width: 0, height: 0 }) as DOMRect
  return document.getElementById('p')!
}
const at = (clientX: number, clientY: number) => ({ clientX, clientY })

const boxAt = (el: Element, left: number, top: number, width: number, height: number) => {
  el.getBoundingClientRect = () =>
    ({ left, top, width, height, right: left + width, bottom: top + height }) as DOMRect
  // jsdom lays nothing out: an unturned box is as large as it shows
  Object.defineProperty(el, 'offsetWidth', { value: width, configurable: true })
  Object.defineProperty(el, 'offsetHeight', { value: height, configurable: true })
  return el
}
/** another object on the page of `el`, showing at that box */
const objectAt = (el: Element, left: number, top: number, width: number, height: number) => {
  const other = document.createElement('div')
  other.className = 'doc-img-wrap'
  el.closest('.doc-page')!.appendChild(other)
  return boxAt(other, left, top, width, height)
}

afterEach(() => {
  setSnapsToGrid(false)
  setSnapsToObjects(false)
  setActiveDrawingGrid(null)
})

describe('the drawing grid', () => {
  it('draws a file without a grid as before: 24 px squares from the margins', () => {
    expect(gridGeometry(null)).toEqual({ stepX: 12, stepY: 12, everyX: 2, everyY: 2, origin: null })
    expect(gridlinesCss(null)).toBe('')
  })

  it('takes spacing, shown lines and origin from the file', () => {
    const grid = { verticalSpacing: 156, displayHorizontalEvery: 0, displayVerticalEvery: 2 }
    expect(gridGeometry(grid)).toMatchObject({ stepX: 12, stepY: 10.4, everyX: 0, everyY: 2 })
    expect(gridlinesCss(grid)).toBe(
      '--docs-grid-x:12px; --docs-grid-y:20.8px; --docs-grid-columns:none',
    )
    expect(
      gridlinesCss({
        horizontalSpacing: 360,
        ownOrigin: true,
        horizontalOrigin: 1800,
        verticalOrigin: 1440,
      }),
    ).toBe(
      '--docs-grid-x:48px; --docs-grid-y:24px; --docs-grid-box:padding-box; --docs-grid-at:120px 96px',
    )
  })

  it('reads a zero spacing as the default and keeps a horizontal line when the file says none', () => {
    expect(gridGeometry({ horizontalSpacing: 0, displayVerticalEvery: 0 })).toMatchObject({
      stepX: 12,
      everyY: 1,
    })
  })

  it('snaps to the nearest grid point from an origin', () => {
    expect(snapToStep(131, 100, 24)).toBe(124)
    expect(snapToStep(137, 100, 24)).toBe(148)
    expect(snapToStep(90, 100, 24)).toBe(100)
    expect(snapToStep(5, 0, 0)).toBe(5)
  })

  it('leaves the pointer alone until snapping is switched on, and remembers the switch', () => {
    const el = pageAt(10, 20, 96)
    setActiveDrawingGrid({ horizontalSpacing: 360, verticalSpacing: 360 })
    expect(snapsToGrid()).toBe(false)
    expect(snappedPoint(el, at(140, 150))).toEqual({ x: 140, y: 150 })
    setSnapsToGrid(true)
    expect(snapsToGrid()).toBe(true)
    // margin corner at (106, 116), 24 px steps
    expect(snappedPoint(el, at(140, 150))).toEqual({ x: 130, y: 140 })
  })

  it('moves the pointer of a drag so the corner of the object lands on the grid', () => {
    const el = pageAt(0, 0, 100)
    setActiveDrawingGrid({ horizontalSpacing: 300, verticalSpacing: 300 })
    setSnapsToGrid(true)
    const corner = { left: 113, top: 127 }
    const start = { x: 150, y: 150 }
    const pointer = snappedDragPointer(el, start, corner, at(161, 150))
    // the corner would be at 124: the 20 px grid from 100 puts it at 120
    expect(corner.left + pointer.x - start.x).toBe(120)
    expect(corner.top + pointer.y - start.y).toBe(120)
  })

  it('lets go of the grid while the override key is held', () => {
    const el = pageAt(0, 0, 100)
    setActiveDrawingGrid({ horizontalSpacing: 300, verticalSpacing: 300 })
    setSnapsToGrid(true)
    const held = { ...at(161, 150), metaKey: true, altKey: true }
    expect(snappedPoint(el, held)).toEqual({ x: 161, y: 150 })
    expect(snappedDragPointer(el, { x: 150, y: 150 }, { left: 113, top: 127 }, held)).toEqual({
      x: 161,
      y: 150,
    })
  })

  it('takes a side of a moved object to the side of another object before the grid', () => {
    const el = pageAt(0, 0, 100)
    setActiveDrawingGrid({ horizontalSpacing: 300, verticalSpacing: 300 })
    objectAt(el, 300, 400, 80, 50)
    const start = { x: 150, y: 150 }
    const box = { left: 100, top: 100, width: 60, height: 40 }
    // 137 px right: the right side comes to 297, 3 px short of the other object's left side
    const move = at(start.x + 137, start.y + 3)
    expect(snappedDragPointer(el, start, box, move)).toEqual({ x: move.clientX, y: move.clientY })
    setSnapsToObjects(true)
    const others = snappedDragPointer(el, start, box, move)
    expect(box.left + box.width + others.x - start.x).toBe(300)
    // no side of the other object is near on this axis, and the grid is off
    expect(others.y).toBe(move.clientY)
    setSnapsToGrid(true)
    const both = snappedDragPointer(el, start, box, move)
    expect(box.left + box.width + both.x - start.x).toBe(300)
    expect(box.top + both.y - start.y).toBe(100)
  })

  it('takes the side a handle moves to the grid, and the far side stays', () => {
    const el = pageAt(0, 0, 100)
    setActiveDrawingGrid({ horizontalSpacing: 300, verticalSpacing: 300 })
    const box = boxAt(document.createElement('div'), 120, 120, 50, 30)
    el.closest('.doc-page')!.appendChild(box)
    const start = { w: 50, h: 30 }
    const min = { w: 12, h: 12 }
    const east = resizeDragOf(box, 1, start, { east: true, south: true }, { floats: true, min })!
    expect(snappedResize(box, east, { w: 57, h: 44 }, at(0, 0))).toEqual({ w: 57, h: 44 })
    setSnapsToGrid(true)
    // right side at 177 goes to 180, bottom at 164 to 160
    expect(snappedResize(box, east, { w: 57, h: 44 }, at(0, 0))).toEqual({ w: 60, h: 40 })
    expect(
      snappedResize(box, east, { w: 57, h: 44 }, { ...at(0, 0), metaKey: true, altKey: true }),
    ).toEqual({ w: 57, h: 44 })
    // a west handle moves the left side: 170 - 57 = 113 goes to 120
    const west = resizeDragOf(box, 1, start, { west: true }, { floats: true, min })!
    expect(snappedResize(box, west, { w: 57, h: 30 }, at(0, 0))).toEqual({ w: 50, h: 30 })
    // about the centre the right side makes half of the growth: 175 goes to 180
    expect(snappedResize(box, east, { w: 60, h: 30 }, at(0, 0), true).w).toBe(70)
    // in the text flow the left side is not the one that moves on screen
    expect(resizeDragOf(box, 1, start, { west: true }, { floats: false, min })).toBeNull()
    // a corner that keeps the proportions snaps its width and the height follows
    const corner = resizeDragOf(
      box,
      1,
      start,
      { east: true, south: true },
      { floats: true, locked: true, min },
    )!
    expect(snappedResize(box, corner, { w: 75, h: 45 }, at(0, 0))).toEqual({ w: 80, h: 48 })
    // a turned box shows wider than it is laid out: its sides are not the grid's
    const turned = boxAt(document.createElement('div'), 120, 120, 30, 50)
    Object.defineProperty(turned, 'offsetWidth', { value: 50 })
    expect(resizeDragOf(turned, 1, start, { east: true }, { floats: true, min })).toBeNull()
    // a snap that would go under the smallest size is not taken
    const tight = resizeDragOf(
      box,
      1,
      start,
      { east: true },
      { floats: true, min: { w: 25, h: 1 } },
    )!
    expect(snappedResize(box, tight, { w: 29, h: 30 }, at(0, 0))).toEqual({ w: 29, h: 30 })
  })

  it('measures from the page edge when the file gives the grid its own origin', () => {
    const el = pageAt(0, 0, 100)
    setActiveDrawingGrid({
      horizontalSpacing: 300,
      ownOrigin: true,
      horizontalOrigin: 150,
      verticalOrigin: 0,
    })
    setSnapsToGrid(true)
    expect(snappedPoint(el, at(33, 0)).x).toBe(30)
  })
})

describe('the Drawing Grid dialog', () => {
  it('shows a file without a grid at the defaults', () => {
    expect(drawingGridFieldsOf(null)).toEqual({
      hSpacing: 9,
      vSpacing: 9,
      useMargins: true,
      hOrigin: 90,
      vOrigin: 72,
      verticalLines: true,
      vEvery: 2,
      hEvery: 2,
    })
  })

  it('keeps every field for new documents, the origin only when it is the grid’s own', () => {
    const fields = drawingGridFieldsOf(null)
    expect(drawingGridOfFields(fields)).toEqual({
      horizontalSpacing: 180,
      verticalSpacing: 180,
      displayHorizontalEvery: 2,
      displayVerticalEvery: 2,
    })
    expect(
      drawingGridOfFields({ ...fields, verticalLines: false, useMargins: false, hOrigin: 36 }),
    ).toMatchObject({
      displayHorizontalEvery: 0,
      ownOrigin: true,
      horizontalOrigin: 720,
      verticalOrigin: 1440,
    })
  })

  it('writes nothing when no grid field changed', () => {
    const grid = { verticalSpacing: 156, displayHorizontalEvery: 0 }
    const fields = drawingGridFieldsOf(grid)
    expect(drawingGridChanges(grid, fields, { ...fields })).toBeUndefined()
  })

  it('writes the changed fields over the ones the file has', () => {
    const grid = { verticalSpacing: 156, displayHorizontalEvery: 0, displayVerticalEvery: 2 }
    const fields = drawingGridFieldsOf(grid)
    expect(
      drawingGridChanges(grid, fields, { ...fields, hSpacing: 18, verticalLines: true, vEvery: 3 }),
    ).toEqual({
      horizontalSpacing: 360,
      verticalSpacing: 156,
      displayHorizontalEvery: 3,
      displayVerticalEvery: 2,
    })
  })

  it('writes the origin when the margins are given up and drops the flag when they come back', () => {
    const fields = drawingGridFieldsOf(null)
    const own = drawingGridChanges(null, fields, { ...fields, useMargins: false })
    expect(own).toEqual({ ownOrigin: true, horizontalOrigin: 1800, verticalOrigin: 1440 })
    const back = drawingGridChanges(own!, drawingGridFieldsOf(own!), {
      ...drawingGridFieldsOf(own!),
      useMargins: true,
    })
    expect(back).toEqual({ horizontalOrigin: 1800, verticalOrigin: 1440 })
  })
})
