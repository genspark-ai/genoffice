import { describe, expect, it } from 'vitest'
import {
  addDiagram,
  createBlankPptx,
  openPptx,
  setDiagramNodeBranch,
  setDiagramRightToLeft,
  type PassthroughElement,
  type SmartArtItem,
} from '../src/index'
import type { DgmBranchChoice } from '../src/dgm-branch'

const FRAME = { x: 914400, y: 914400, cx: 10363200, cy: 4572000 }
const CHART: SmartArtItem[] = [
  {
    text: 'Lead',
    children: [
      { text: 'A', children: [{ text: 'A1' }, { text: 'A2' }, { text: 'A3' }] },
      { text: 'B', children: [{ text: 'B1' }] },
      { text: 'C' },
    ],
  },
]

type Places = Record<string, [number, number]>

// Where PowerPoint put each box (EMU) when it laid this chart out again from the definition
// this app writes; every box is 1368772 wide.
const POWERPOINT_W = 1368772
const POWERPOINT: Record<string, Places> = {
  leftHanging: {
    Lead: [4942064, 150],
    A: [3285850, 971978],
    A1: [2396148, 1943806],
    A2: [2396148, 2915635],
    A3: [2396148, 3887463],
    B: [4942064, 971978],
    B1: [4942064, 1943806],
    C: [6598279, 971978],
  },
  rightHanging: {
    Lead: [4497213, 150],
    A: [2396148, 971978],
    A1: [3285850, 1943806],
    A2: [3285850, 2915635],
    A3: [3285850, 3887463],
    B: [4942064, 971978],
    B1: [4942064, 1943806],
    C: [6598279, 971978],
  },
  rightHangingRightToLeft: {
    Lead: [4052362, 150],
    A: [5708577, 971978],
    A1: [6598279, 1943806],
    A2: [6598279, 2915635],
    A3: [6598279, 3887463],
    B: [4052362, 971978],
    B1: [4052362, 1943806],
    C: [2396148, 971978],
  },
}

const inBoxes = (at: Places, w: number): Places =>
  Object.fromEntries(
    Object.entries(at).map(([name, [x, y]]) => [
      name,
      [(x - at.Lead![0]) / w, (y - at.Lead![1]) / w],
    ]),
  )

async function drawn(choice: DgmBranchChoice, rightToLeft = false) {
  const opened = await openPptx(await createBlankPptx())
  addDiagram(opened, 0, { layout: 'organizationChart', items: CHART, offset: FRAME })
  const frame = () =>
    opened.deck.slides[0]!.elements.find(
      (e) => e.type === 'passthrough' && e.kind === 'smartart',
    ) as PassthroughElement
  setDiagramNodeBranch(opened, 0, frame().id, [0, 0], choice)
  if (rightToLeft) setDiagramRightToLeft(opened, 0, frame().id, true)
  const shapes = [...frame().diagram!.drawn.matchAll(/<dsp:sp modelId="[^"]*">.*?<\/dsp:sp>/g)].map(
    (m) => {
      const at = /<a:xfrm([^>]*)><a:off x="(-?\d+)" y="(-?\d+)"\/><a:ext cx="(\d+)"/.exec(m[0])!
      const [x, y, cx] = [Number(at[2]), Number(at[3]), Number(at[4])]
      const flipped = at[1]!.includes('flipH="1"')
      return {
        text: /<a:t>([^<]*)<\/a:t>/.exec(m[0])?.[1],
        x,
        y,
        cx,
        // where the line begins and ends, across the slide
        ends: [...m[0].matchAll(/<a:(?:moveTo|lnTo)><a:pt x="(-?\d+)" y="(-?\d+)"\/>/g)]
          .map((p) => x + (flipped ? cx - Number(p[1]) : Number(p[1])))
          .filter((_x, i, all) => i === 0 || i === all.length - 1),
      }
    },
  )
  const boxes = shapes.filter((s) => s.text)
  const w = boxes[0]!.cx
  const places: Places = Object.fromEntries(boxes.map((b) => [b.text!, [b.x, b.y]]))
  return { places, w, lines: shapes.filter((s) => !s.text) }
}

describe('hanging items of an Organization Chart, against PowerPoint’s layout of the same definition', () => {
  for (const [name, choice, rightToLeft, side] of [
    ['leftHanging', 'leftHanging', false, -1],
    ['rightHanging', 'rightHanging', false, 1],
    ['rightHangingRightToLeft', 'rightHanging', true, 1],
  ] as const) {
    it(`${name}: every box within a hundredth of a box of PowerPoint’s`, async () => {
      const d = await drawn(choice, rightToLeft)
      const ours = inBoxes(d.places, d.w)
      const theirs = inBoxes(POWERPOINT[name]!, POWERPOINT_W)
      for (const [box, [x, y]] of Object.entries(theirs)) {
        expect(Math.abs(ours[box]![0] - x), `${box} x ${ours[box]![0]} for ${x}`).toBeLessThan(0.01)
        expect(Math.abs(ours[box]![1] - y), `${box} y ${ours[box]![1]} for ${y}`).toBeLessThan(0.01)
      }
    })

    it(`${name}: items start 0.65 of a box in, on a line from the middle of the box`, async () => {
      const d = await drawn(choice, rightToLeft)
      const [a, a1] = [d.places.A![0], d.places.A1![0]]
      const edge = side > 0 ? a : a + d.w
      expect((a1 + (side > 0 ? 0 : d.w) - edge) / d.w).toBeCloseTo(side * 0.65, 2)
      const middle = a + d.w / 2
      const near = side > 0 ? a1 : a1 + d.w
      const hung = d.lines.filter((l) => Math.abs(l.ends[1]! - near) < 2)
      expect(hung).toHaveLength(3)
      for (const l of hung) expect(Math.abs(l.ends[0]! - middle)).toBeLessThan(2)
    })
  }
})
