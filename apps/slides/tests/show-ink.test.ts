import { describe, it, expect } from 'vitest'
import {
  DEFAULT_INK_COLOR,
  editorStrokes,
  eraseSlide,
  eraseStrokeAt,
  extendStroke,
  hasInk,
  inkObjectsOf,
  inkOf,
  isStroke,
  startStroke,
  strokesOf,
  type ShowInk,
  type ShowStroke,
} from '../src/renderer/show-ink'
import { slideClickDoes, slideClickPoint } from '../src/renderer/show-keys'

const line = (y: number, tool: ShowStroke['tool'] = 'pen'): ShowStroke => ({
  tool,
  color: '#e53935',
  points: [0.1, y, 0.5, y, 0.9, y],
})

describe('ink drawn in a slide show', () => {
  it('stays with the slide it was drawn on while the show moves between slides', () => {
    let ink: ShowInk = {}
    ink = startStroke(ink, 2, 'pen', '#1e88e5', 0.1, 0.1)
    ink = extendStroke(ink, 2, 0.2, 0.2)
    ink = startStroke(ink, 0, 'highlighter', '#ffff00', 0.5, 0.5)
    ink = extendStroke(ink, 0, 0.6, 0.5)
    expect(strokesOf(ink, 2)).toEqual([
      { tool: 'pen', color: '#1e88e5', points: [0.1, 0.1, 0.2, 0.2] },
    ])
    expect(strokesOf(ink, 0)[0]).toMatchObject({
      tool: 'highlighter',
      points: [0.5, 0.5, 0.6, 0.5],
    })
    expect(strokesOf(ink, 1)).toEqual([])
    expect(hasInk(ink)).toBe(true)
    // a point for a slide with no stroke begun changes nothing
    expect(extendStroke(ink, 1, 0.3, 0.3)).toBe(ink)
  })

  it('the eraser takes the whole stroke under it, the topmost first, and nothing when it misses', () => {
    const strokes = [line(0.2), line(0.5), line(0.5, 'highlighter')]
    expect(eraseStrokeAt(strokes, 0.3, 0.8, 0.5625)).toBe(strokes)
    const once = eraseStrokeAt(strokes, 0.3, 0.5, 0.5625)
    expect(once).toEqual([line(0.2), line(0.5)])
    expect(eraseStrokeAt(once, 0.3, 0.5, 0.5625)).toEqual([line(0.2)])
    // between two points of a stroke still counts as on it
    expect(eraseStrokeAt([line(0.2)], 0.7, 0.205, 0.5625)).toEqual([])
  })

  it('Erase All Ink on Slide clears that slide alone', () => {
    const ink: ShowInk = { 0: [line(0.2)], 3: [line(0.4)] }
    expect(eraseSlide(ink, 0)).toEqual({ 3: [line(0.4)] })
    expect(eraseSlide(ink, 1)).toBe(ink)
    expect(hasInk(eraseSlide(eraseSlide(ink, 0), 3))).toBe(false)
  })

  it("kept ink becomes the editor's strokes in the slide's own px", () => {
    const kept = editorStrokes([line(0.5), line(0.25, 'highlighter')], 1280, 720)
    expect(kept[0]).toEqual({
      tool: 'pen',
      color: 'e53935',
      // 1.5 pt on a 13.33 in slide drawn 1280 px wide
      width: 2,
      points: [
        { x: 128, y: 360 },
        { x: 640, y: 360 },
        { x: 1152, y: 360 },
      ],
    })
    // the highlighter's 10 pt tip height
    expect(kept[1]!.tool).toBe('highlighter')
    expect(kept[1]!.width).toBeCloseTo(13.333, 2)
    expect(kept[1]!.points[0]).toEqual({ x: 128, y: 180 })
  })

  it('Keep writes the highlighter and the pen as an ink object each, the highlighter underneath', () => {
    const [pen1, hl, pen2, dotless] = [
      line(0.2),
      line(0.4, 'highlighter'),
      line(0.6),
      { ...line(0.8), points: [] },
    ]
    expect(inkObjectsOf([pen1, hl, pen2, dotless])).toEqual([[hl], [pen1, pen2]])
    expect(inkObjectsOf([pen1, pen2])).toEqual([[pen1, pen2]])
    expect(inkObjectsOf([hl])).toEqual([[hl]])
    expect(inkObjectsOf([dotless])).toEqual([])
  })

  it('a click in the audience window is placed on the slide, or beside it', () => {
    const box = { left: 100, top: 50, width: 800, height: 450 }
    expect(slideClickPoint(box, 500, 275)).toEqual({ x: 0.5, y: 0.5 })
    expect(slideClickPoint(box, 100, 50)).toEqual({ x: 0, y: 0 })
    expect(slideClickPoint(box, 50, 275)).toBeNull()
    expect(slideClickPoint(box, 500, 600)).toBeNull()
    expect(slideClickPoint({ ...box, width: 0 }, 500, 275)).toBeNull()
  })

  // PowerPoint keeps a tap with the pen as an ink part with a one-point trace
  it('a press that never moved is a dot of ink: counted, erasable and kept', () => {
    const ink = startStroke({}, 1, 'pen', '#ff0000', 0.5, 0.5)
    expect(hasInk(ink)).toBe(true)
    const [dot] = strokesOf(ink, 1)
    expect(isStroke(dot!)).toBe(true)
    expect(inkOf(strokesOf(ink, 1))).toHaveLength(1)
    expect(eraseStrokeAt([dot!], 0.501, 0.501, 0.5625)).toEqual([])
    expect(eraseStrokeAt([dot!], 0.7, 0.7, 0.5625)).toHaveLength(1)
    expect(editorStrokes([dot!], 1280, 720)).toEqual([
      { tool: 'pen', color: 'ff0000', width: 2, points: [{ x: 640, y: 360 }] },
    ])
    // a stroke with no point at all is nothing
    expect(isStroke({ tool: 'pen', color: '#ff0000', points: [] })).toBe(false)
  })

  it("the pen starts red and the highlighter yellow, as PowerPoint's do", () => {
    expect(DEFAULT_INK_COLOR).toEqual({ pen: '#ff0000', highlighter: '#ffff00' })
  })

  it('a click on the slide does nothing while a pen tool or the laser is up, wherever it comes from', () => {
    expect(slideClickDoes(true, 'none')).toBe('nothing')
    expect(slideClickDoes(true, 'black')).toBe('nothing')
    expect(slideClickDoes(false, 'black')).toBe('restore')
    expect(slideClickDoes(false, 'white')).toBe('restore')
    expect(slideClickDoes(false, 'none')).toBe('act')
  })
})
