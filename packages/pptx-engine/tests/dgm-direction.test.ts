import { describe, expect, it } from 'vitest'
import { validatePptx as validatePptxParts } from '../../../tools/ooxml-validate/validate-pptx.mjs'
import { dgmLayoutTakesDirection, dgmRightToLeft, setDgmRightToLeft } from '../src/dgm-direction'
import { readDgmDataTree } from '../src/dgm-model'
import { REAL_DIAGRAM_LAYOUTS } from '../src/smartart-layout'
import { DATA, DRAWING, foreignDiagramDeck, LAYOUT } from './dgm-foreign-fixture'
import {
  addDiagram,
  buildDgmLayoutXml,
  canEditDgmNode,
  DGM_NODE_ACTIONS,
  createBlankPptx,
  editDiagramNode,
  openPptx,
  resetDiagram,
  savePptx,
  setDiagramAccent,
  setDiagramNodeBranch,
  setDiagramFormat,
  setDiagramLayout,
  setDiagramRightToLeft,
  type DgmLayoutKey,
  type PassthroughElement,
  type SmartArtItem,
} from '../src/index'

const BOX = { x: 914400, y: 2057400, cx: 10363200, cy: 2743200 }
const THREE = ['One', 'Two', 'Three']
const LAYOUTS = [...new Set(Object.values(REAL_DIAGRAM_LAYOUTS))] as DgmLayoutKey[]
// the two that are their own mirror image say nothing of direction
const SAME_BOTH_WAYS: DgmLayoutKey[] = ['verticalBulletList', 'basicPyramid']
const TURNS = LAYOUTS.filter((l) => !SAME_BOTH_WAYS.includes(l))

async function deck(layout: DgmLayoutKey, items: SmartArtItem[] = THREE) {
  const opened = await openPptx(await createBlankPptx())
  addDiagram(opened, 0, { layout, items, offset: BOX })
  const frame = () =>
    opened.deck.slides[0]!.elements.find(
      (e) => e.type === 'passthrough' && e.kind === 'smartart',
    ) as PassthroughElement
  const data = () => opened.archive.readText('ppt/diagrams/data1.xml')!
  return { opened, frame, data }
}

interface Drawn {
  id: string
  prst: string
  x: number
  cx: number
  flipH: boolean
  rot: number
  text: string
}
const shapes = (drawing: string): Drawn[] =>
  [...drawing.matchAll(/<dsp:sp modelId="([^"]*)">.*?<\/dsp:sp>/g)].map((m) => {
    const xfrm = /<a:xfrm\b([^>]*)><a:off x="(-?\d+)" y="-?\d+"\/><a:ext cx="(\d+)"/.exec(m[0])!
    return {
      id: m[1]!,
      prst: /prst="([^"]+)"/.exec(m[0])![1]!,
      x: Number(xfrm[2]),
      cx: Number(xfrm[3]),
      flipH: /flipH="1"/.test(xfrm[1]!),
      rot: Number(/rot="(\d+)"/.exec(xfrm[1]!)?.[1] ?? 0),
      text: [...m[0].matchAll(/<a:t>([^<]*)<\/a:t>/g)].map((t) => t[1]).join(' '),
    }
  })

describe('Right to Left', () => {
  it('is something every layout but the two symmetric ones says something about', () => {
    expect(TURNS).toHaveLength(19)
    expect(LAYOUTS.filter(dgmLayoutTakesDirection).sort()).toEqual([...TURNS].sort())
    for (const layout of TURNS) {
      const xml = buildDgmLayoutXml(layout)
      expect(xml, layout).toContain('<dgm:dir/>')
      expect(xml, layout).toMatch(
        /<dgm:if name="leftToRight[^"]*" func="var" arg="dir" op="equ" val="norm">|name="clockwise"/,
      )
    }
  })

  it.each(TURNS)(
    '%s: the direction is on the root presentation point and the drawing is its mirror image',
    async (layout) => {
      const d = await deck(layout)
      const before = d.frame().diagram!
      const root = /<dgm:layoutNode name="([^"]+)"/.exec(buildDgmLayoutXml(layout))![1]
      expect(setDiagramRightToLeft(d.opened, 0, d.frame().id, true)).not.toBeNull()
      expect(dgmRightToLeft(d.data())).toBe(true)
      const doc = /<dgm:pt modelId="([^"]+)" type="doc"/.exec(d.data())![1]
      const pres = new RegExp(
        `<dgm:pt modelId="([^"]+)" type="pres"><dgm:prSet presAssocID="${doc}" presName="${root}" presStyleCnt="0"><dgm:presLayoutVars>.*?<dgm:dir val="rev"/>.*?</dgm:presLayoutVars></dgm:prSet><dgm:spPr/></dgm:pt>`,
      ).exec(d.data())
      expect(pres, d.data().slice(-900)).not.toBeNull()
      expect(d.data()).toContain(
        `type="presOf" srcId="${doc}" destId="${pres![1]}" srcOrd="0" destOrd="0" presId="urn:genoffice/officeart/layout/${layout}"`,
      )
      const now = d.frame().diagram!
      expect(now.rtl).toBe(true)
      const was = shapes(before.drawn)
      const is = shapes(now.drawn)
      expect(is.map((s) => s.id)).toEqual(was.map((s) => s.id))
      is.forEach((s, i) => {
        expect(s.x, `${layout} shape ${i}`).toBe(BOX.cx - was[i]!.x - was[i]!.cx)
        expect(s.text).toBe(was[i]!.text)
        expect(s.rot).toBe((21600000 - was[i]!.rot) % 21600000)
      })
      // where an item is found follows its shape
      expect(now.nodes!.map((n) => n.x)).toEqual(before.nodes!.map((n) => BOX.cx - n.x - n.cx))
      expect(d.opened.archive.readText('ppt/diagrams/drawing1.xml')).toBe(now.drawn)
      const bytes = Buffer.from(await savePptx(d.opened))
      expect(await validatePptxParts(bytes)).toEqual([])
      const again = (await openPptx(bytes)).deck.slides[0]!.elements[0] as PassthroughElement
      expect(again.diagram!.rtl).toBe(true)
      expect(again.diagram!.drawn).toBe(now.drawn)

      // and back: the point stays, without the direction, and the drawing is as it was
      expect(setDiagramRightToLeft(d.opened, 0, d.frame().id, true)).toBeNull()
      expect(setDiagramRightToLeft(d.opened, 0, d.frame().id, false)).not.toBeNull()
      expect(d.frame().diagram!.rtl).toBeUndefined()
      expect(d.frame().diagram!.drawn).toBe(before.drawn)
      expect(d.data()).not.toContain('val="rev"')
    },
  )

  it('Basic Process: the first step is at the right and the arrows point left', async () => {
    const d = await deck('basicProcess')
    setDiagramRightToLeft(d.opened, 0, d.frame().id, true)
    const drawn = shapes(d.frame().diagram!.drawn)
    const steps = drawn.filter((s) => s.prst === 'roundRect')
    expect(steps.map((s) => s.text)).toEqual(THREE)
    expect(steps[0]!.x).toBeGreaterThan(steps[2]!.x)
    expect(steps.every((s) => !s.flipH)).toBe(true)
    expect(drawn.filter((s) => s.prst === 'rightArrow').every((s) => s.flipH)).toBe(true)
  })

  it('is kept by a layout that is the same both ways, with its drawing as it was', async () => {
    // PowerPoint ticks the box on Basic Pyramid and Vertical Bullet List and moves nothing
    for (const layout of LAYOUTS.filter((l) => !TURNS.includes(l))) {
      const d = await deck(layout)
      const before = d.frame().diagram!
      const root = /<dgm:layoutNode name="([^"]+)"/.exec(buildDgmLayoutXml(layout))![1]
      expect(setDiagramRightToLeft(d.opened, 0, d.frame().id, true), layout).not.toBeNull()
      expect(d.data(), layout).toMatch(
        new RegExp(
          `presName="${root}" presStyleCnt="0"><dgm:presLayoutVars>.*?<dgm:dir val="rev"/>`,
        ),
      )
      const now = d.frame().diagram!
      expect(now.rtl, layout).toBe(true)
      expect(now.drawn).toBe(before.drawn)
      expect(now.nodes).toEqual(before.nodes)
      const bytes = Buffer.from(await savePptx(d.opened))
      expect(await validatePptxParts(bytes)).toEqual([])
      const again = (await openPptx(bytes)).deck.slides[0]!.elements[0] as PassthroughElement
      expect(again.diagram!.rtl).toBe(true)
      expect(setDiagramRightToLeft(d.opened, 0, d.frame().id, true)).toBeNull()
      expect(setDiagramRightToLeft(d.opened, 0, d.frame().id, false)).not.toBeNull()
      expect(d.frame().diagram!.rtl).toBeUndefined()
      expect(d.frame().diagram!.drawn).toBe(before.drawn)
    }
  })

  it('stays through edits of the nodes, a recolour and Reset Graphic', async () => {
    const d = await deck('basicProcess')
    const id = () => d.frame().id
    setDiagramRightToLeft(d.opened, 0, id(), true)
    editDiagramNode(d.opened, 0, id(), 'addAfter', [2], { text: 'Four' })
    editDiagramNode(d.opened, 0, id(), 'moveBefore', [1])
    setDiagramAccent(d.opened, 0, id(), 2)
    setDiagramFormat(d.opened, 0, id(), { text: { bold: true } })
    expect(resetDiagram(d.opened, 0, id())).not.toBeNull()
    expect(d.frame().diagram!.rtl).toBe(true)
    expect(d.data().match(/type="pres"/g)).toHaveLength(1)
    // with nothing but the direction on it, there is nothing more to take off
    expect(resetDiagram(d.opened, 0, id())).toBeNull()
    const steps = shapes(d.frame().diagram!.drawn).filter((s) => s.prst === 'roundRect')
    expect(steps.map((s) => s.text)).toEqual(['Two', 'One', 'Three', 'Four'])
    expect(steps[0]!.x).toBeGreaterThan(steps[3]!.x)
  })

  it('goes to the new layout with a change of layout', async () => {
    const d = await deck('basicProcess')
    const id = () => d.frame().id
    setDiagramRightToLeft(d.opened, 0, id(), true)
    setDiagramLayout(d.opened, 0, id(), 'basicCycle')
    expect(d.frame().diagram!.rtl).toBe(true)
    expect(d.data()).toContain('presName="ring"')
    expect(d.data()).not.toContain('presName="flow"')
    setDiagramLayout(d.opened, 0, id(), 'pyramidList')
    expect(d.frame().diagram!.rtl).toBe(true)
    setDiagramLayout(d.opened, 0, id(), 'verticalBulletList')
    expect(d.frame().diagram!.rtl).toBe(true)
    expect(d.data().match(/type="pres"/g)).toHaveLength(1)
    expect(d.data()).toContain('<dgm:dir val="rev"/>')
  })

  it('is set on the root point PowerPoint wrote, which keeps all else it says', () => {
    const doc = '<dgm:pt modelId="{D}" type="doc"><dgm:prSet/><dgm:spPr/></dgm:pt>'
    const root =
      '<dgm:pt modelId="{P}" type="pres"><dgm:prSet presAssocID="{D}" presName="flow" presStyleCnt="0" custScaleX="120000">' +
      '<dgm:presLayoutVars><dgm:dir/><dgm:resizeHandles val="exact"/></dgm:presLayoutVars></dgm:prSet><dgm:spPr/></dgm:pt>'
    const data = `<dgm:dataModel><dgm:ptLst>${doc}${root}</dgm:ptLst><dgm:cxnLst/></dgm:dataModel>`
    const turned = setDgmRightToLeft(data, buildDgmLayoutXml('basicProcess'), true)!
    expect(turned).toBe(data.replace('<dgm:dir/>', '<dgm:dir val="rev"/>'))
    expect(setDgmRightToLeft(turned, buildDgmLayoutXml('basicProcess'), false)).toBe(data)
    expect(setDgmRightToLeft(data, buildDgmLayoutXml('basicProcess'), false)).toBeNull()
  })
})

describe('an assistant in an Organization Chart', () => {
  const CHART: SmartArtItem[] = [{ text: 'Lead', children: [{ text: 'A' }, { text: 'B' }] }]

  it('is a point of its own kind under its item, set between the item and the row under it', async () => {
    const d = await deck('organizationChart', CHART)
    const r = editDiagramNode(d.opened, 0, d.frame().id, 'addAssistant', [0], { text: 'Aide' })!
    expect(r.path).toEqual([0, 2])
    expect(d.data()).toMatch(
      /<dgm:pt modelId="[^"]+" type="asst"><dgm:prSet\/><dgm:spPr\/><dgm:t>.*?>Aide</,
    )
    const tree = readDgmDataTree(d.data())
    expect(tree[0]!.children!.map((c) => [c.text, !!c.asst])).toEqual([
      ['A', false],
      ['B', false],
      ['Aide', true],
    ])
    const box = (text: string) =>
      [...d.frame().diagram!.drawn.matchAll(/<dsp:sp modelId="[^"]*">.*?<\/dsp:sp>/g)]
        .map((m) => m[0])
        .filter((sp) => sp.includes(`>${text}<`))
        .map((sp) => ({
          x: Number(/<a:off x="(-?\d+)"/.exec(sp)![1]),
          y: Number(/<a:off x="-?\d+" y="(-?\d+)"/.exec(sp)![1]),
        }))[0]!
    expect(box('Aide').y).toBeGreaterThan(box('Lead').y)
    expect(box('Aide').y).toBeLessThan(box('A').y)
    expect(box('A').y).toBe(box('B').y)
    expect(d.frame().diagram!.nodes!.some((n) => n.path.join() === '0,2')).toBe(true)
    // a second one stands at the other side of the line down, in the same row; a third below
    editDiagramNode(d.opened, 0, d.frame().id, 'addAssistant', [0], { text: 'Clerk' })
    editDiagramNode(d.opened, 0, d.frame().id, 'addAssistant', [0], { text: 'Third' })
    const mid = box('Lead').x
    expect(box('Aide').x).toBeLessThan(mid)
    expect(box('Clerk').x).toBeGreaterThan(mid)
    expect(box('Clerk').y).toBe(box('Aide').y)
    // as PowerPoint sets them: half the space between boxes from the line, a box 0.21 apart
    const width = box('Clerk').x - box('Aide').x
    expect(box('Lead').x - box('Aide').x).toBeCloseTo(width / 2, -1)
    expect(box('Third').y).toBeGreaterThan(box('Aide').y)
    expect(box('Third').x).toBe(box('Aide').x)
    expect(box('A').y).toBeGreaterThan(box('Third').y)
    editDiagramNode(d.opened, 0, d.frame().id, 'delete', [0, 4])
    editDiagramNode(d.opened, 0, d.frame().id, 'delete', [0, 3])
    // it stays an assistant when the nodes around it are edited
    editDiagramNode(d.opened, 0, d.frame().id, 'moveBefore', [0, 1])
    editDiagramNode(d.opened, 0, d.frame().id, 'setText', [0, 2], { text: 'Helper' })
    expect(d.data()).toMatch(/type="asst"><dgm:prSet\/><dgm:spPr\/><dgm:t>.*?>Helper</)
    expect(await validatePptxParts(Buffer.from(await savePptx(d.opened)))).toEqual([])
  })

  it('draws the bar over the items under the assistants, where PowerPoint draws it', async () => {
    // the chart and the frame PowerPoint laid out (one and two assistants): Lead's lower edge at
    // 696754, the row of items at 1974646, and the lines to Sales and Legal bent at 1752426
    const d = await deck('organizationChart', [
      {
        text: 'Lead',
        children: [
          { text: 'Sales', children: [{ text: 'East' }, { text: 'West' }] },
          { text: 'Ops' },
          { text: 'Legal' },
        ],
      },
    ])
    const resize = d.frame()
    resize.transform.offset = { x: 914400, y: 1600200, cx: 10363200, cy: 3657600 }
    editDiagramNode(d.opened, 0, d.frame().id, 'addAssistant', [0], { text: 'Aide' })
    // each line that bends twice: how wide it is and where its bar is
    const bent = () =>
      [...d.frame().diagram!.drawn.matchAll(/<dsp:sp modelId="[^"]*">.*?<\/dsp:sp>/g)]
        .map((m) => m[0])
        .filter((sp) => sp.includes('<a:custGeom>'))
        .map((sp) => ({
          y: Number(/<a:off x="-?\d+" y="(-?\d+)"/.exec(sp)![1]),
          cx: Number(/<a:ext cx="(\d+)"/.exec(sp)![1]),
          ys: [...sp.matchAll(/<a:pt x="-?\d+" y="(-?\d+)"\/>/g)].map((p) => Number(p[1])),
        }))
        .filter((l) => l.ys.length === 4)
        .map((l) => ({ cx: l.cx, bar: l.y + l.ys[1]! }))
    const bars = () =>
      bent()
        .filter((l) => l.cx > 1000000)
        .map((l) => l.bar)
    for (const y of bars()) expect(Math.abs(y - 1752426)).toBeLessThan(2000)
    expect(bars()).toHaveLength(2)
    editDiagramNode(d.opened, 0, d.frame().id, 'addAssistant', [0], { text: 'Clerk' })
    for (const y of bars()) expect(Math.abs(y - 1752426)).toBeLessThan(2000)
    // an item without assistants keeps its bar half way to the row under it
    const under = bent().filter((l) => l.cx > 500000 && l.cx < 1000000)
    for (const l of under) expect(Math.abs(l.bar - (2669152 + 145846))).toBeLessThan(2000)
    expect(under).toHaveLength(2)
    // a third assistant starts a second row: PowerPoint bends each line half the straight
    // distance between its ends down from the item (1.015 of a box for these)
    editDiagramNode(d.opened, 0, d.frame().id, 'addAssistant', [0], { text: 'Third' })
    const boxes = [
      ...d
        .frame()
        .diagram!.drawn.matchAll(
          /<a:ext cx="(\d+)" cy="(\d+)"\/><\/a:xfrm><a:prstGeom prst="rect"/g,
        ),
    ]
    const w = Number(boxes[0]![1])
    const top = Math.min(
      ...[
        ...d
          .frame()
          .diagram!.drawn.matchAll(
            /<a:off x="-?\d+" y="(-?\d+)"\/><a:ext cx="\d+" cy="\d+"\/><\/a:xfrm><a:prstGeom prst="rect"/g,
          ),
      ].map((m) => Number(m[1])),
    )
    expect(bars()).toHaveLength(2)
    for (const y of bars()) expect(Math.abs(y - (top + w / 2 + 1.01501 * w))).toBeLessThan(w / 500)
  })

  it('Add Assistant on an assistant puts one under it, and Add Shape After, Before and Above add assistants', async () => {
    const d = await deck('organizationChart', CHART)
    const act = (action: 'addAssistant' | 'addAfter' | 'addBefore' | 'addAbove', at: number[]) =>
      editDiagramNode(d.opened, 0, d.frame().id, action, at, { text: action })!.path
    const outline = (): string[] => {
      const lines: string[] = []
      const walk = (list: ReturnType<typeof readDgmDataTree>, level: number): void =>
        list.forEach((n) => {
          lines.push('>'.repeat(level) + n.text + (n.asst ? '*' : ''))
          walk(n.children ?? [], level + 1)
        })
      walk(readDgmDataTree(d.data()), 0)
      return lines
    }
    const aide = editDiagramNode(d.opened, 0, d.frame().id, 'addAssistant', [0], { text: 'Aide' })!
    expect(aide.path).toEqual([0, 2])
    // as PowerPoint: an assistant of the assistant, not a second assistant of Lead
    expect(act('addAssistant', aide.path)).toEqual([0, 2, 0])
    expect(act('addAfter', aide.path)).toEqual([0, 3])
    expect(act('addBefore', aide.path)).toEqual([0, 2])
    expect(outline()).toEqual([
      'Lead',
      '>A',
      '>B',
      '>addBefore*',
      '>Aide*',
      '>>addAssistant*',
      '>addAfter*',
    ])
    // above: a new assistant of Lead in its place, the old one an assistant under it
    expect(act('addAbove', [0, 3])).toEqual([0, 3])
    expect(outline().slice(3)).toEqual([
      '>addBefore*',
      '>addAbove*',
      '>>Aide*',
      '>>>addAssistant*',
      '>addAfter*',
    ])
    // beside an ordinary item the shape added is an ordinary item
    expect(act('addAfter', [0, 0])).toEqual([0, 1])
    expect(outline()[2]).toBe('>addAfter')
    expect(await validatePptxParts(Buffer.from(await savePptx(d.opened)))).toEqual([])
  })

  it('assistants of one item, added one after another, stand in the assistants\u2019 row', async () => {
    const d = await deck('organizationChart', CHART)
    for (const text of ['Aide', 'Clerk'])
      editDiagramNode(d.opened, 0, d.frame().id, 'addAssistant', [0], { text })
    const ys = (text: string) =>
      Number(
        /<a:off x="-?\d+" y="(-?\d+)"/.exec(
          [...d.frame().diagram!.drawn.matchAll(/<dsp:sp modelId="[^"]*">.*?<\/dsp:sp>/g)]
            .map((m) => m[0])
            .find((sp) => sp.includes(`>${text}<`))!,
        )![1],
      )
    expect(ys('Clerk')).toBe(ys('Aide'))
    expect(ys('Aide')).toBeLessThan(ys('A'))
  })

  it('with something under it stands in the assistants’ row, and what is under it in a box of its own below it', async () => {
    const d = await deck('organizationChart', CHART)
    editDiagramNode(d.opened, 0, d.frame().id, 'addAssistant', [0], { text: 'Aide' })
    expect(
      editDiagramNode(d.opened, 0, d.frame().id, 'addBelow', [0, 2], { text: 'Report' }),
    ).not.toBeNull()
    expect(readDgmDataTree(d.data())[0]!.children![2]).toMatchObject({
      text: 'Aide',
      asst: true,
      children: [{ text: 'Report' }],
    })
    const all = () =>
      [...d.frame().diagram!.drawn.matchAll(/<dsp:sp modelId="[^"]*">.*?<\/dsp:sp>/g)].map(
        (m) => m[0],
      )
    const box = (text: string) => {
      const found = all().filter((sp) => sp.includes(`>${text}<`))
      expect(found).toHaveLength(1)
      const at = /<a:off x="(-?\d+)" y="(-?\d+)"\/><a:ext cx="(\d+)" cy="(\d+)"/.exec(found[0]!)!
      return { x: Number(at[1]), y: Number(at[2]), cx: Number(at[3]), cy: Number(at[4]) }
    }
    expect(all().find((sp) => sp.includes('>Aide<'))).not.toContain('>Report<')
    // as PowerPoint draws it: Report straight under Aide, a row to itself, the items after
    const gap = () => Math.round(box('Aide').cx * 0.21)
    expect(box('Report').x).toBe(box('Aide').x)
    expect(box('Report').y - box('Aide').y - box('Aide').cy).toBeCloseTo(gap(), -1)
    expect(box('A').y - box('Report').y - box('Report').cy).toBeCloseTo(gap(), -1)
    expect(box('B').y).toBe(box('A').y)
    // the assistant ends half that space left of the line down from Lead
    const line = box('Lead').x + box('Lead').cx / 2
    expect(line - box('Aide').x - box('Aide').cx).toBeCloseTo(gap() / 2, -1)
    const boxes = d.frame().diagram!.nodes!
    expect(boxes.find((n) => n.path.join() === '0,2')!.more).toBeUndefined()
    expect(boxes.some((n) => n.path.join() === '0,2,0')).toBe(true)
    // an assistant of the assistant stands beside the line down from it
    editDiagramNode(d.opened, 0, d.frame().id, 'addAssistant', [0, 2], { text: 'Clerk' })
    const under = box('Aide').x + box('Aide').cx / 2
    expect(under - box('Clerk').x - box('Clerk').cx).toBeCloseTo(gap() / 2, -1)
    expect(box('Clerk').y).toBeLessThan(box('Report').y)
    const lead = box('Lead').x + box('Lead').cx / 2
    expect(lead - box('Aide').x - box('Aide').cx).toBeCloseTo(gap() / 2, -1)
    expect(await validatePptxParts(Buffer.from(await savePptx(d.opened)))).toEqual([])
  })

  it('right to left the rows turn round, and assistants and hanging items keep their side', async () => {
    const d = await deck('organizationChart', [
      {
        text: 'Lead',
        children: [{ text: 'A', children: [{ text: 'A1' }, { text: 'A2' }] }, { text: 'B' }],
      },
    ])
    const id = d.frame().id
    editDiagramNode(d.opened, 0, id, 'addAssistant', [0], { text: 'Aide' })
    setDiagramNodeBranch(d.opened, 0, id, [0, 0], 'rightHanging')
    const x = (text: string) =>
      Number(
        /<a:off x="(-?\d+)"/.exec(
          d
            .frame()
            .diagram!.drawn.match(/<dsp:sp modelId="[^"]*">.*?<\/dsp:sp>/g)!
            .find((sp) => sp.includes(`>${text}<`))!,
        )![1],
      )
    const sides = () => ({
      aide: x('Aide') - x('Lead'),
      hung: [x('A1') - x('A'), x('A2') - x('A')],
    })
    const before = sides()
    expect(before.aide).toBeLessThan(0)
    expect(before.hung[0]).toBeGreaterThan(0)
    expect(x('A')).toBeLessThan(x('B'))
    expect(setDiagramRightToLeft(d.opened, 0, id, true)).not.toBeNull()
    expect(x('A')).toBeGreaterThan(x('B'))
    expect(sides().aide).toBeCloseTo(before.aide, -1)
    sides().hung.forEach((dx, i) => expect(dx).toBeCloseTo(before.hung[i]!, -1))
    setDiagramNodeBranch(d.opened, 0, id, [0, 0], 'leftHanging')
    expect(sides().hung.every((dx) => dx < 0)).toBe(true)
    setDiagramNodeBranch(d.opened, 0, id, [0], 'both')
    // the first of a pair at the left, as left to right
    expect(x('A')).toBeLessThan(x('B'))
  })

  it('has a place in the definition: a row of its own in a branch, joined at its side, a branch itself', () => {
    const xml = buildDgmLayoutXml('organizationChart')
    expect(xml).toContain('<dgm:forEach name="assistants" axis="ch" ptType="asst">')
    // PowerPoint counts an assistant among the nodes: the row of items takes the rest
    expect(xml).toContain('<dgm:forEach name="branches" axis="ch" ptType="nonAsst">')
    expect(xml).toMatch(
      /<dgm:layoutNode name="branch">.*<dgm:layoutNode name="below">.*<dgm:layoutNode name="aides">/,
    )
    // at the top every item has its branch, one whose point kept an assistant's kind too
    expect(xml).toContain(
      '<dgm:forEach name="tops" axis="ch" ptType="node"><dgm:forEach name="oneBranch" axis="self">',
    )
    // an assistant is laid out as any item is, so what is under it has boxes of its own
    expect(xml).toContain(
      '<dgm:forEach name="oneBranch" axis="self"><dgm:layoutNode name="branch">',
    )
    expect(xml).toMatch(
      /<dgm:layoutNode name="aideLink".*?<\/dgm:layoutNode><\/dgm:forEach><dgm:forEach name="aideBranch" ref="oneBranch"\/>/,
    )
    expect(xml).not.toContain('desOrSelf')
    // an item with no assistant beside it has the line every chart had before
    const of = (name: string) =>
      new RegExp(`<dgm:layoutNode name="${name}"[^>]*>.*?</dgm:layoutNode>`).exec(xml)![0]
    expect(of('link')).not.toContain('bendPt')
    expect(xml).toContain(
      `<dgm:else name="noAide"><dgm:forEach name="links" axis="precedSib" ptType="parTrans" st="-1" cnt="1">${of('link')}</dgm:forEach></dgm:else>`,
    )
    // beside an assistant, before it or after it, the line bends elsewhere
    for (const name of ['linkAfterAide', 'linkBeforeAide'])
      expect(of(name)).toContain('<dgm:param type="bendPt" val="beg"/>')
    expect(xml).toContain(
      '<dgm:if name="aideBefore" axis="precedSib" ptType="asst" func="cnt" op="gte" val="1">',
    )
    expect(xml).toContain(
      '<dgm:if name="aideAfter" axis="followSib" ptType="asst" func="cnt" op="gte" val="1">',
    )
    expect(of('aideLink')).not.toContain('bendPt')
  })
})

describe('what a diagram says of its colours', () => {
  it('names the accent it is coloured in', async () => {
    const d = await deck('basicProcess')
    expect(d.frame().diagram!.accent).toBe(1)
    setDiagramAccent(d.opened, 0, d.frame().id, 5)
    expect(d.frame().diagram!.accent).toBe(5)
    const again = (await openPptx(Buffer.from(await savePptx(d.opened)))).deck.slides[0]!
      .elements[0] as PassthroughElement
    expect(again.diagram!.accent).toBe(5)
  })
})

describe('an Organization Chart PowerPoint made', () => {
  // PowerPoint's own layout part and its presentation points, the root one with its variables
  async function chart() {
    const bytes = await foreignDiagramDeck(
      'organizationChart',
      [{ text: 'Lead', children: [{ text: 'A' }, { text: 'B' }] }],
      { officeName: 'orgChart1' },
    )
    const opened = await openPptx(bytes)
    const data = opened.archive.readText(DATA)!
    const doc = /<dgm:pt modelId="([^"]+)" type="doc"/.exec(data)![1]
    const root =
      `<dgm:pt modelId="{CCCCCCCC-0000-4000-8000-000000000000}" type="pres"><dgm:prSet presAssocID="${doc}" presName="hierChild1" presStyleCnt="0">` +
      '<dgm:presLayoutVars><dgm:orgChart val="1"/><dgm:chPref val="1"/><dgm:dir/><dgm:animOne val="branch"/><dgm:animLvl val="lvl"/><dgm:resizeHandles/></dgm:presLayoutVars></dgm:prSet><dgm:spPr/></dgm:pt>'
    opened.archive.entries.set(
      DATA,
      Buffer.from(data.replace('</dgm:ptLst>', `${root}</dgm:ptLst>`)),
    )
    const again = await openPptx(Buffer.from(await savePptx(opened)))
    const frame = () =>
      again.deck.slides[0]!.elements.find(
        (e) => e.type === 'passthrough' && e.kind === 'smartart',
      ) as PassthroughElement
    return { opened: again, frame, data: () => again.archive.readText(DATA)! }
  }

  it('takes an assistant: a point of that kind, with the layout part left as PowerPoint wrote it', async () => {
    const d = await chart()
    expect(d.frame().diagram).toMatchObject({ layout: 'organizationChart', foreign: true })
    const layout = d.opened.archive.readText(LAYOUT)
    const r = editDiagramNode(d.opened, 0, d.frame().id, 'addAssistant', [0], { text: 'Aide' })!
    expect(r.path).toEqual([0, 2])
    expect(d.data()).toMatch(/type="asst"><dgm:prSet\/><dgm:spPr\/><dgm:t>.*?>Aide</)
    expect(d.opened.archive.readText(LAYOUT)).toBe(layout)
    expect(d.frame().diagram!.assts).toHaveLength(1)
    expect(d.frame().diagram!.drawn).toContain('>Aide<')
    // from the assistant, an assistant under it
    expect(
      editDiagramNode(d.opened, 0, d.frame().id, 'addAssistant', r.path, { text: 'Clerk' })!.path,
    ).toEqual([0, 2, 0])
    expect(await validatePptxParts(Buffer.from(await savePptx(d.opened)))).toEqual([])
  })

  it('runs right to left: the direction goes on the root point PowerPoint wrote', async () => {
    const d = await chart()
    const layout = d.opened.archive.readText(LAYOUT)
    const before = d.frame().diagram!.drawn
    const points = d.data().match(/type="pres"/g)!.length
    expect(setDiagramRightToLeft(d.opened, 0, d.frame().id, true)).not.toBeNull()
    expect(d.data()).toContain(
      'presName="hierChild1" presStyleCnt="0"><dgm:presLayoutVars><dgm:orgChart val="1"/><dgm:chPref val="1"/><dgm:dir val="rev"/>',
    )
    expect(d.data().match(/type="pres"/g)).toHaveLength(points)
    expect(d.opened.archive.readText(LAYOUT)).toBe(layout)
    expect(d.frame().diagram!.rtl).toBe(true)
    expect(d.frame().diagram!.foreign).toBe(true)
    expect(d.frame().diagram!.drawn).not.toBe(before)
    expect(setDiagramRightToLeft(d.opened, 0, d.frame().id, false)).not.toBeNull()
    expect(d.frame().diagram!.rtl).toBeUndefined()
  })
})

describe('the hanging rules of this app’s Organization Chart definition', () => {
  const xml = buildDgmLayoutXml('organizationChart')
  const when = (name: string, val: string) =>
    new RegExp(
      `<dgm:if name="${name}" func="var" arg="hierBranch" op="equ" val="${val}">(.*?)</dgm:if>`,
    ).exec(xml)![1]!

  it('an item states the choice, and one that states none has its row', () => {
    expect(xml).toContain(
      '<dgm:layoutNode name="branch"><dgm:varLst><dgm:hierBranch val="std"/></dgm:varLst>',
    )
    expect(xml).toMatch(/<dgm:else name="setRow"><dgm:choose name="directionBelow">/)
  })

  it('Left Hanging and Right Hanging set the items one under another at that side, in from the item', () => {
    expect(when('setLeft', 'l')).toBe(
      '<dgm:alg type="hierChild"><dgm:param type="linDir" val="fromT"/><dgm:param type="chAlign" val="r"/></dgm:alg>',
    )
    expect(when('setRight', 'r')).toContain('<dgm:param type="chAlign" val="l"/>')
    expect(when('standsRight', 'l')).toBe(
      '<dgm:alg type="hierRoot"><dgm:param type="hierAlign" val="tR"/></dgm:alg>',
    )
    expect(when('standsLeft', 'r')).toContain('<dgm:param type="hierAlign" val="tL"/>')
  })

  it('says how far in hanging items start on the branch node itself: PowerPoint drops a definition that says it inside a choice', () => {
    const stands = /<dgm:choose name="stands">(.*?)<\/dgm:choose>/.exec(xml)![1]!
    expect(stands).not.toContain('constrLst')
    expect(xml).toContain(
      '</dgm:choose><dgm:shape r:blip=""><dgm:adjLst/></dgm:shape><dgm:presOf/>' +
        '<dgm:constrLst><dgm:constr type="alignOff" val="0.65"/></dgm:constrLst><dgm:ruleLst/><dgm:layoutNode name="box"',
    )
    expect(xml.match(/type="alignOff"/g)).toHaveLength(1)
  })

  it('the root says it is an organisation chart, which is what PowerPoint offers Layout on', () => {
    expect(xml).toContain('<dgm:layoutNode name="chart"><dgm:varLst><dgm:orgChart val="1"/>')
  })

  it('Both sets them as assistants are set, and every hanging item is joined at its side', () => {
    const aides = /<dgm:layoutNode name="aides">(<dgm:alg type="hierChild">.*?<\/dgm:alg>)/.exec(
      xml,
    )![1]
    expect(when('setBoth', 'hang')).toBe(aides)
    for (const [name, val] of [
      ['hungLeft', 'l'],
      ['hungRight', 'r'],
      ['hungBoth', 'hang'],
    ] as const)
      expect(when(name, val)).toContain('<dgm:param type="endPts" val="midL midR"/>')
  })

  it('names no node, loop or choice twice: PowerPoint drops a definition that does', () => {
    const names = [
      ...xml.matchAll(/<dgm:(?:layoutNode|forEach|choose|if|else) name="([^"]+)"/g),
    ].map((m) => m[1])
    expect(new Set(names).size).toBe(names.length)
  })
})

describe('Right to Left on a diagram kept to its text', () => {
  // a definition this app has no geometry for, with the root point PowerPoint writes
  const kept = async (byDirection: boolean) => {
    const made = await openPptx(
      await foreignDiagramDeck('basicProcess', THREE, { officeName: 'radial9' }),
    )
    const data = made.archive.readText(DATA)!
    const doc = /<dgm:pt modelId="([^"]+)" type="doc"/.exec(data)![1]
    const root =
      `<dgm:pt modelId="{CCCCCCCC-0000-4000-8000-000000000000}" type="pres"><dgm:prSet presAssocID="${doc}" presName="stub" presStyleCnt="0">` +
      '<dgm:presLayoutVars><dgm:dir/><dgm:resizeHandles val="exact"/></dgm:presLayoutVars></dgm:prSet><dgm:spPr/></dgm:pt>'
    made.archive.entries.set(DATA, Buffer.from(data.replace('</dgm:ptLst>', `${root}</dgm:ptLst>`)))
    if (byDirection)
      made.archive.entries.set(
        LAYOUT,
        Buffer.from(
          made.archive
            .readText(LAYOUT)!
            .replace(
              '<dgm:alg type="sp"/>',
              '<dgm:choose name="way"><dgm:if name="ltr" func="var" arg="dir" op="equ" val="norm"><dgm:alg type="sp"/></dgm:if>' +
                '<dgm:else name="rtl"><dgm:alg type="sp"/></dgm:else></dgm:choose>',
            ),
        ),
      )
    const opened = await openPptx(Buffer.from(await savePptx(made)))
    const frame = () =>
      opened.deck.slides[0]!.elements.find(
        (e) => e.type === 'passthrough' && e.kind === 'smartart',
      ) as PassthroughElement
    expect(frame().diagram!.textOnly).toBe(true)
    return { opened, frame, drawing: () => opened.archive.readText(DRAWING)! }
  }

  it('is stated in the data part; the drawing is mirrored where the definition goes by the direction', async () => {
    const d = await kept(true)
    const layout = d.opened.archive.readText(LAYOUT)
    const before = d.drawing()
    expect(setDiagramRightToLeft(d.opened, 0, d.frame().id, true)).not.toBeNull()
    expect(d.opened.archive.readText(DATA)).toContain('<dgm:dir val="rev"/>')
    expect(d.opened.archive.readText(LAYOUT)).toBe(layout)
    expect(d.frame().diagram).toMatchObject({ rtl: true, textOnly: true, drawn: d.drawing() })
    const first = (xml: string) => shapes(xml).find((s) => s.text === 'One')!
    expect(first(d.drawing()).x).toBeGreaterThan(first(before).x)
    const again = await openPptx(Buffer.from(await savePptx(d.opened)))
    const el = again.deck.slides[0]!.elements[0] as PassthroughElement
    expect(el.diagram).toMatchObject({ rtl: true, textOnly: true })
    expect(setDiagramRightToLeft(d.opened, 0, d.frame().id, true)).toBeNull()
    expect(setDiagramRightToLeft(d.opened, 0, d.frame().id, false)).not.toBeNull()
    expect(d.drawing()).toBe(before)
    expect(d.frame().diagram!.rtl).toBeUndefined()
  })

  it('leaves the drawing where the definition says nothing of the direction', async () => {
    const d = await kept(false)
    const before = d.drawing()
    expect(setDiagramRightToLeft(d.opened, 0, d.frame().id, true)).not.toBeNull()
    expect(d.frame().diagram!.rtl).toBe(true)
    expect(d.drawing()).toBe(before)
  })
})

describe('whether an action applies, asked as the edit asks', () => {
  it('Add Assistant on an assistant at the deepest level is not offered: it would go under it', async () => {
    const deep: SmartArtItem[] = [
      {
        text: '1',
        children: [{ text: '2', children: [{ text: '3', children: [{ text: '4' }] }] }],
      },
    ]
    const d = await deck('organizationChart', deep)
    const at = editDiagramNode(d.opened, 0, d.frame().id, 'addAssistant', [0, 0, 0, 0], {
      text: 'Aide',
    })!.path
    expect(at).toEqual([0, 0, 0, 0, 0])
    const { items, ids, assts } = d.frame().diagram!
    // an item at that depth takes nothing under it, an assistant no more than a shape below
    expect(canEditDgmNode(items, 'addBelow', at, { ids, assts })).toBe(false)
    expect(canEditDgmNode(items, 'addAssistant', at, { ids, assts })).toBe(false)
    expect(editDiagramNode(d.opened, 0, d.frame().id, 'addAssistant', at)).toBeNull()
    // beside it the shape added is another assistant
    expect(editDiagramNode(d.opened, 0, d.frame().id, 'addAfter', at)?.path).toEqual([
      0, 0, 0, 0, 1,
    ])
    expect(d.data().match(/type="asst"/g)).toHaveLength(2)
    // and every action answers as the edit does, for every item of the chart
    const walk = (list: typeof items, prefix: number[]): number[][] =>
      list.flatMap((item, i) => [
        [...prefix, i],
        ...walk((item.children ?? []) as typeof items, [...prefix, i]),
      ])
    const now = d.frame().diagram!
    for (const path of walk(now.items, []))
      for (const action of DGM_NODE_ACTIONS) {
        if (action === 'setText') continue
        const copy = await openPptx(Buffer.from(await savePptx(d.opened)))
        const id = copy.deck.slides[0]!.elements[0]!.id
        expect(canEditDgmNode(now.items, action, path, now), `${action} at ${path.join('.')}`).toBe(
          editDiagramNode(copy, 0, id, action, path) != null,
        )
      }
  })
})
