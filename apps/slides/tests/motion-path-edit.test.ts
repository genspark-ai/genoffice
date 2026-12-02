import { describe, expect, it } from 'vitest'
import { moveVertex, vertices } from '../src/renderer/edit-points'
import {
  canvasMotionPathOf,
  motionPathEnds,
  motionPathFromPx,
  motionPathToPx,
  moveMotionPath,
} from '../src/renderer/motion-path-edit'

const frame = { x: 200, y: 100, w: 1000, h: 500 }

describe('a motion path as the canvas edits it', () => {
  it('is in slide px from the middle of its object, relative commands made absolute', () => {
    expect(motionPathToPx('M 0 0 L 0.25 0 E', frame)).toEqual([
      { op: 'M', pts: [200, 100] },
      { op: 'L', pts: [450, 100] },
    ])
    expect(motionPathToPx('M 0 0 l 0.1 0.2 c 0.1 0 0.1 0.2 0 0.2 Z', frame)).toEqual([
      { op: 'M', pts: [200, 100] },
      { op: 'L', pts: [300, 200] },
      { op: 'C', pts: [400, 200, 400, 300, 300, 300] },
      { op: 'Z', pts: [] },
    ])
    expect(motionPathToPx('', frame)).toBeNull()
  })

  it('goes back to fractions of the slide', () => {
    const cmds = motionPathToPx('M 0 0 L 0.25 0 C 0.3 0.1 0.3 0.2 0.25 0.3 Z', frame)!
    expect(motionPathFromPx(cmds, frame)).toBe('M 0 0 L 0.25 0 C 0.3 0.1 0.3 0.2 0.25 0.3 Z')
  })

  it('moved as a whole starts away from its object', () => {
    const cmds = moveMotionPath(motionPathToPx('M 0 0 L 0.25 0', frame)!, 100, -50)
    expect(motionPathFromPx(cmds, frame)).toBe('M 0.1 -0.1 L 0.35 -0.1')
  })

  it('one point dragged leaves the others where they are', () => {
    const cmds = motionPathToPx('M 0 0 L 0.25 0 L 0.25 0.2', frame)!
    const next = moveVertex(cmds, vertices(cmds)[1]!, 0, 50)
    expect(motionPathFromPx(next, frame)).toBe('M 0 0 L 0.25 0.1 L 0.25 0.2')
  })

  it('knows where it starts and ends and which way it heads there', () => {
    const ends = motionPathEnds(motionPathToPx('M 0 0 L 0.25 0 L 0.25 0.2', frame)!)!
    expect(ends.start).toEqual({ x: 200, y: 100, angle: 0 })
    expect(ends.end.x).toBe(450)
    expect(ends.end.y).toBe(200)
    expect(ends.end.angle).toBeCloseTo(Math.PI / 2)
  })

  it('Edit Points belongs to the effect it was turned on for', () => {
    const a = { sourceId: 'a', effect: 'motionPath', motionPath: 'M 0 0 L 0.1 0' }
    const b = { sourceId: 'b', effect: 'motionPath', motionPath: 'M 0 0 L 0 0.1' }
    expect(canvasMotionPathOf(a, 0, true, 0)).toEqual({
      sourceId: 'a',
      path: a.motionPath,
      editing: true,
    })
    // another path effect picked while the first is being edited is drawn, not edited
    expect(canvasMotionPathOf(b, 1, true, 0)).toEqual({
      sourceId: 'b',
      path: b.motionPath,
      editing: false,
    })
    expect(canvasMotionPathOf(a, 0, false, 0)).toBeNull()
    expect(canvasMotionPathOf({ sourceId: 'a', effect: 'fade' }, 0, true, 0)).toBeNull()
    expect(canvasMotionPathOf(undefined, -1, true, null)).toBeNull()
  })
})
