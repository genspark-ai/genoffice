import { describe, expect, it } from 'vitest'
import { deleteVertex, moveVertex, vertices } from '../src/renderer/edit-points'
import {
  addMotionPathPoint,
  canvasMotionPathsOf,
  closeMotionPath,
  deleteMotionPathPoint,
  drawnMotionPath,
  motionPathClosed,
  motionPathEnds,
  motionPathFromPx,
  motionPathPointJoins,
  motionPathPointKind,
  motionPathToPx,
  moveMotionPath,
  moveMotionPathControl,
  openMotionPath,
  setMotionPathPointKind,
  stretchMotionPath,
} from '../src/renderer/motion-path-edit'
import { pathPointMenuItems } from '../src/renderer/path-point-menu'
import { t } from '../src/renderer/i18n/locale'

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

  it('every path effect of the slide is drawn, the one the tab is on last and alone active', () => {
    const a = { sourceId: 'a', effect: 'motionPath', motionPath: 'M 0 0 L 0.1 0' }
    const b = { sourceId: 'b', effect: 'motionPath', motionPath: 'M 0 0 L 0 0.1' }
    const a2 = { sourceId: 'a', effect: 'motionPath', motionPath: 'M 0.1 0 L 0.2 0' }
    const list = [a, { sourceId: 'a', effect: 'fade' }, b, a2]
    const drawn = (row: number, src: typeof a, active = false, editing = false) => ({
      row,
      sourceId: src.sourceId,
      path: src.motionPath,
      active,
      editing,
    })
    expect(canvasMotionPathsOf(list, 0, true, null)).toEqual([
      drawn(2, b),
      drawn(3, a2),
      drawn(0, a, true),
    ])
    // Edit Points belongs to the effect it was turned on for
    expect(canvasMotionPathsOf(list, 0, true, 0).at(-1)).toEqual(drawn(0, a, true, true))
    // another path effect picked while the first is being edited is drawn, not edited
    expect(canvasMotionPathsOf(list, 2, true, 0)).toEqual([
      drawn(0, a),
      drawn(3, a2),
      drawn(2, b, true),
    ])
    // no effect picked: the paths are there to be clicked
    expect(canvasMotionPathsOf(list, -1, true, null).map((p) => p.active)).toEqual([
      false,
      false,
      false,
    ])
    expect(canvasMotionPathsOf(list, 0, false, 0)).toEqual([])
  })

  it('the steps of one effect draw its path once, as the step the tab is on', () => {
    const step = { sourceId: 'a', effect: 'motionPath', motionPath: 'M 0 0 L 0.1 0' }
    expect(canvasMotionPathsOf([step, step, step], 1, true, null)).toEqual([
      { row: 1, sourceId: 'a', path: step.motionPath, active: true, editing: false },
    ])
    expect(canvasMotionPathsOf([step, step], -1, true, null).map((p) => p.row)).toEqual([0])
  })
})

describe('an end of a motion path dragged (genoffice#3520)', () => {
  const back = (cmds: ReturnType<typeof stretchMotionPath>) => motionPathFromPx(cmds, frame)

  it('the end of a line goes where it is dropped and the start stays', () => {
    const line = motionPathToPx('M 0 0 L 0.25 0', frame)!
    expect(back(stretchMotionPath(line, 'end', { x: 200, y: 350 }))).toBe('M 0 0 L 0 0.5')
    expect(back(stretchMotionPath(line, 'end', { x: 700, y: 100 }))).toBe('M 0 0 L 0.5 0')
  })

  it('the start of a line goes where it is dropped and the end stays', () => {
    const line = motionPathToPx('M 0 0 L 0.25 0', frame)!
    expect(back(stretchMotionPath(line, 'start', { x: 300, y: 150 }))).toBe('M 0.1 0.1 L 0.25 0')
  })

  it('a path of several points keeps its shape, turned and scaled about the other end', () => {
    const bent = motionPathToPx('M 0 0 L 0.1 0 C 0.1 0.1 0.2 0.1 0.2 0', frame)!
    // twice as long and a quarter turn: the end goes from 200px right of the start to 400px below it
    const next = stretchMotionPath(bent, 'end', { x: 200, y: 500 })
    expect(next.map((c) => c.pts.map((v) => Math.round(v)))).toEqual([
      [200, 100],
      [200, 300],
      [100, 300, 100, 500, 200, 500],
    ])
    const ends = motionPathEnds(next)!
    expect([ends.start.x, ends.start.y]).toEqual([200, 100])
  })

  it('a closed path has no other end to turn about: it is moved', () => {
    const loop = motionPathToPx('M 0 0 L 0.1 0 L 0.1 0.2 Z', frame)!
    expect(back(stretchMotionPath(loop, 'start', { x: 300, y: 50 }))).toBe(
      'M 0.1 -0.1 L 0.2 -0.1 L 0.2 0.1 Z',
    )
  })

  it('an end dropped onto the other end leaves the path as it was', () => {
    const line = motionPathToPx('M 0 0 L 0.25 0', frame)!
    expect(stretchMotionPath(line, 'end', { x: 200, y: 100 })).toEqual(line)
  })
})

describe('a motion path drawn on the slide', () => {
  // PowerPoint for Mac keeps the point the button went down at, also inside the object
  it('Line starts where the button went down, not at the middle of the object', () => {
    const cmds = drawnMotionPath(
      'line',
      [
        { x: 210, y: 103 },
        { x: 300, y: 120 },
        { x: 426, y: 175 },
      ],
      3,
    )!
    expect(cmds).toEqual([
      { op: 'M', pts: [210, 103] },
      { op: 'L', pts: [426, 175] },
    ])
    expect(motionPathFromPx(cmds, { x: 200, y: 100, w: 960, h: 540 })).toBe(
      'M 0.01042 0.00556 L 0.23542 0.13889',
    )
  })

  it('Freeform joins its corners where they were clicked; the two clicks of a double-click are one corner', () => {
    const cmds = drawnMotionPath(
      'freeform',
      [
        { x: 200, y: 100 },
        { x: 400, y: 100 },
        { x: 400, y: 300 },
        { x: 401, y: 300 },
      ],
      3,
    )!
    expect(motionPathFromPx(cmds, frame)).toBe('M 0 0 L 0.2 0 L 0.2 0.4')
  })

  it('Curve passes through every point it was given', () => {
    const pts = [
      { x: 200, y: 100 },
      { x: 300, y: 200 },
      { x: 400, y: 100 },
    ]
    const cmds = drawnMotionPath('curve', pts, 3)!
    expect(cmds.map((c) => c.op)).toEqual(['M', 'C', 'C'])
    expect(vertices(cmds).map((v) => [v.x, v.y])).toEqual(pts.map((p) => [p.x, p.y]))
  })

  it('Curve: the handle at each end lies halfway between the end and the other handle of its run', () => {
    // four clicks as PowerPoint for Mac saved them, and the path it wrote for them
    const slide = { x: 0, y: 0, w: 960, h: 540 }
    const clicks = [
      [0.13125, 0.07963],
      [0.28125, -0.05394],
      [0.43125, 0.21296],
      [0.58125, 0.07963],
    ].map(([x, y]) => ({ x: x! * 960, y: y! * 540 }))
    const saved =
      'M 0.13125 0.07963 C 0.18125 0.00162 0.23125 -0.07616 0.28125 -0.05394 C 0.33125 -0.03171 0.38125 0.19074 0.43125 0.21296 C 0.48125 0.23518 0.53125 0.15741 0.58125 0.07963'
    const numbers = (path: string) => (path.match(/-?\d+(?:\.\d+)?/g) ?? []).map(Number)
    const ours = numbers(motionPathFromPx(drawnMotionPath('curve', clicks, 3)!, slide))
    const theirs = numbers(saved)
    expect(ours).toHaveLength(theirs.length)
    ours.forEach((v, i) => expect(v).toBeCloseTo(theirs[i]!, 3))
  })

  it('Scribble keeps every sample of the trace, the ones along a straight run too', () => {
    const trace = [
      ...Array.from({ length: 17 }, (_, i) => ({ x: 200 + i, y: 100 })),
      { x: 216, y: 100 },
      { x: 216, y: 104 },
    ]
    const cmds = drawnMotionPath('scribble', trace, 3)!
    expect(cmds.map((c) => c.op).join('')).toBe(`M${'L'.repeat(17)}`)
    expect(cmds.at(-1)).toEqual({ op: 'L', pts: [216, 104] })
  })

  it('is nothing when the pointer did not go anywhere', () => {
    const still = [
      { x: 10, y: 10 },
      { x: 11, y: 10 },
    ]
    for (const kind of ['line', 'freeform', 'curve', 'scribble'] as const)
      expect(drawnMotionPath(kind, still, 3)).toBeNull()
  })
})

describe('Edit Points: deleting a point of a motion path', () => {
  it('takes the point out and joins its neighbours', () => {
    const cmds = motionPathToPx('M 0 0 L 0.1 0 L 0.1 0.2 L 0.3 0.2', frame)!
    expect(motionPathFromPx(deleteMotionPathPoint(cmds, 1)!, frame)).toBe(
      'M 0 0 L 0.1 0.2 L 0.3 0.2',
    )
    expect(motionPathFromPx(deleteMotionPathPoint(cmds, 3)!, frame)).toBe('M 0 0 L 0.1 0 L 0.1 0.2')
  })

  it('starts the path at the next point when the first one goes', () => {
    const cmds = motionPathToPx('M 0 0 L 0.1 0 L 0.1 0.2', frame)!
    expect(motionPathFromPx(deleteMotionPathPoint(cmds, 0)!, frame)).toBe('M 0.1 0 L 0.1 0.2')
  })

  it('on a curve shapes the joined run again, as PowerPoint for Mac saved it', () => {
    const drawn =
      'M 0.13125 0.07963 C 0.18125 0.00162 0.23125 -0.07616 0.28125 -0.05394 C 0.33125 -0.03171 0.38125 0.19074 0.43125 0.21296 C 0.48125 0.23518 0.53125 0.15741 0.58125 0.07963'
    const saved =
      'M 0.13125 0.07963 C 0.19375 0.10741 0.35625 0.21296 0.43125 0.21296 C 0.48125 0.23518 0.53125 0.15741 0.58125 0.07963'
    const numbers = (path: string) => (path.match(/-?\d+(?:\.\d+)?/g) ?? []).map(Number)
    const ours = numbers(
      motionPathFromPx(deleteMotionPathPoint(motionPathToPx(drawn, frame)!, 1)!, frame),
    )
    expect(ours).toHaveLength(numbers(saved).length)
    ours.forEach((v, i) => expect(v).toBeCloseTo(numbers(saved)[i]!, 4))
  })

  it('on a curve whose joined run is the last one, the far handle sits halfway to the near one', () => {
    const cmds = motionPathToPx('M 0 0 C 0.1 0 0.1 0 0.2 0 C 0.3 0 0.3 0.1 0.48 0.24', frame)!
    expect(motionPathFromPx(deleteMotionPathPoint(cmds, 1)!, frame)).toBe(
      'M 0 0 C 0.1 0.05 0.29 0.145 0.48 0.24',
    )
  })

  it('leaves a path of two points alone', () => {
    expect(deleteMotionPathPoint(motionPathToPx('M 0 0 L 0.25 0', frame)!, 1)).toBeNull()
  })

  it('still asks three points of a shape outline', () => {
    const tri = motionPathToPx('M 0 0 L 0.1 0 L 0.1 0.2 Z', frame)!
    expect(deleteVertex(tri, vertices(tri)[1]!)).toBeNull()
  })
})

describe("Edit Points: PowerPoint's menu on a motion path", () => {
  const path = (d: string) => motionPathToPx(d, frame)!
  const back = (cmds: ReturnType<typeof path> | null) => cmds && motionPathFromPx(cmds, frame)
  const open = path('M 0 0 L 0.1 0 L 0.1 0.2 L 0 0.2')

  it('Close Path joins the last point to the first; Open Path takes that run away again', () => {
    expect(motionPathClosed(open)).toBe(false)
    expect(openMotionPath(open)).toBeNull()
    const closed = closeMotionPath(open)!
    expect(back(closed)).toBe('M 0 0 L 0.1 0 L 0.1 0.2 L 0 0.2 Z')
    expect(motionPathClosed(closed)).toBe(true)
    expect(closeMotionPath(closed)).toBeNull()
    expect(back(openMotionPath(closed))).toBe('M 0 0 L 0.1 0 L 0.1 0.2 L 0 0.2')
    expect(closeMotionPath(path('M 0 0 L 0.25 0'))).toBeNull()
  })

  it('Open Path on a path whose last point lies on its first takes the last run away', () => {
    const loop = path('M 0 0 L 0.1 0 L 0.1 0.2 L 0 0 Z')
    expect(back(openMotionPath(loop))).toBe('M 0 0 L 0.1 0 L 0.1 0.2')
    const drawn = path('M 0 0 L 0.1 0 L 0.1 0.2 L 0 0')
    expect(motionPathClosed(drawn)).toBe(true)
    expect(back(openMotionPath(drawn))).toBe('M 0 0 L 0.1 0 L 0.1 0.2')
  })

  it('Add Point on a point puts a new one halfway along the run that leaves it', () => {
    expect(back(addMotionPathPoint(open, 0))).toBe('M 0 0 L 0.05 0 L 0.1 0 L 0.1 0.2 L 0 0.2')
    expect(back(addMotionPathPoint(open, 3))).toBe('M 0 0 L 0.1 0 L 0.1 0.2 L 0.05 0.2 L 0 0.2')
    const closed = closeMotionPath(open)!
    expect(back(addMotionPathPoint(closed, 3))).toBe('M 0 0 L 0.1 0 L 0.1 0.2 L 0 0.2 L 0 0.1 Z')
  })

  it('reads a point of a drawn curve as smooth, a point between straight runs as a corner', () => {
    const curve = drawnMotionPath(
      'curve',
      [
        { x: 0, y: 0 },
        { x: 100, y: 80 },
        { x: 200, y: 0 },
        { x: 300, y: 60 },
      ],
      3,
    )!
    expect(motionPathPointKind(curve, 1)).toBe('smooth')
    expect(motionPathPointKind(curve, 2)).toBe('smooth')
    expect(motionPathPointKind(curve, 0)).toBe('corner')
    expect(motionPathPointJoins(curve, 0)).toBe(false)
    expect(motionPathPointJoins(curve, 3)).toBe(false)
    expect(motionPathPointKind(open, 1)).toBe('corner')
    expect(motionPathPointJoins(open, 1)).toBe(true)
  })

  it('Smooth Point turns the runs on both sides into curves with handles in line and as long', () => {
    const smooth = setMotionPathPointKind(open, 1, 'smooth')
    expect(smooth.map((c) => c.op)).toEqual(['M', 'C', 'C', 'L'])
    expect(motionPathPointKind(smooth, 1)).toBe('smooth')
    const v = vertices(smooth)[1]!
    expect([v.x, v.y]).toEqual([300, 100])
    expect(v.cIn!.x - v.x).toBeCloseTo(-(v.cOut!.x - v.x))
    expect(v.cIn!.y - v.y).toBeCloseTo(-(v.cOut!.y - v.y))
    // the points themselves stay
    expect(vertices(smooth).map((p) => [p.x, p.y])).toEqual(vertices(open).map((p) => [p.x, p.y]))
    expect(setMotionPathPointKind(open, 0, 'smooth')).toBe(open)
    expect(setMotionPathPointKind(smooth, 1, 'corner')).toBe(smooth)
  })

  it('on a path closed by Z the first and the last point bend too: the closing run is written out', () => {
    const closed = closeMotionPath(open)!
    for (const index of [0, 3]) {
      expect(motionPathPointJoins(closed, index)).toBe(true)
      const smooth = setMotionPathPointKind(closed, index, 'smooth')
      expect(motionPathPointKind(smooth, index)).toBe('smooth')
      expect(smooth.at(-1)!.op).toBe('Z')
      expect(vertices(smooth).map((p) => [p.x, p.y])).toEqual(
        vertices(closed).map((p) => [p.x, p.y]),
      )
    }
    expect(motionPathPointJoins(open, 0)).toBe(false)
  })

  it('Straight Point keeps each handle as long as it was', () => {
    const bent = path('M 0 0 C 0.02 0 0.08 0 0.1 0 C 0.1 0.05 0.1 0.15 0.1 0.2')
    const straight = setMotionPathPointKind(bent, 1, 'straight')
    expect(motionPathPointKind(straight, 1)).toBe('straight')
    const before = vertices(bent)[1]!
    const after = vertices(straight)[1]!
    const len = (h: { x: number; y: number }, v: { x: number; y: number }) =>
      Math.hypot(h.x - v.x, h.y - v.y)
    expect(len(after.cIn!, after)).toBeCloseTo(len(before.cIn!, before))
    expect(len(after.cOut!, after)).toBeCloseTo(len(before.cOut!, before))
  })

  it('a handle dragged on a smooth point turns the one across with it; on a corner it moves alone', () => {
    const smooth = setMotionPathPointKind(open, 1, 'smooth')
    const v = vertices(smooth)[1]!
    const tied = vertices(moveMotionPathControl(smooth, 1, 'out', 30, 10, 'smooth'))[1]!
    expect(tied.cOut).toMatchObject({ x: v.cOut!.x + 30, y: v.cOut!.y + 10 })
    expect(tied.cIn!.x - v.x).toBeCloseTo(-(tied.cOut!.x - v.x))
    expect(tied.cIn!.y - v.y).toBeCloseTo(-(tied.cOut!.y - v.y))
    const free = vertices(moveMotionPathControl(smooth, 1, 'out', 30, 10, 'corner'))[1]!
    expect(free.cIn).toEqual(v.cIn)
    const straight = vertices(moveMotionPathControl(smooth, 1, 'out', 0, 40, 'straight'))[1]!
    expect(Math.hypot(straight.cIn!.x - v.x, straight.cIn!.y - v.y)).toBeCloseTo(
      Math.hypot(v.cIn!.x - v.x, v.cIn!.y - v.y),
    )
    expect(
      motionPathPointKind(moveMotionPathControl(smooth, 1, 'out', 0, 40, 'straight'), 1),
    ).not.toBe('corner')
  })

  it('lists the rows in the order PowerPoint has them, Exit Edit Point last', () => {
    const exit = () => {}
    const run = () => {}
    const items = pathPointMenuItems(
      [
        { id: 'add', run },
        { id: 'delete', disabled: true },
        { id: 'open', disabled: true },
        { id: 'close', run },
        { id: 'rule' },
        { id: 'smooth', checked: true, run },
        { id: 'straight', run },
        { id: 'corner', run },
      ],
      exit,
    )
    const row = (key: Parameters<typeof t>[0], disabled = false, checked = false) => [
      t(key),
      disabled,
      checked,
    ]
    expect(items.map((it) => it && [it.label, !!it.disabled, !!it.checked])).toEqual([
      row('appCtxPathAddPoint'),
      row('appCtxPathDeletePoint', true),
      row('appCtxPathOpen', true),
      row('appCtxPathClose'),
      null,
      row('appCtxPathSmoothPoint', false, true),
      row('appCtxPathStraightPoint'),
      row('appCtxPathCornerPoint'),
      null,
      row('appCtxPathExitEditPoint'),
    ])
    expect(items.at(-1)!.onClick).toBe(exit)
  })
})
