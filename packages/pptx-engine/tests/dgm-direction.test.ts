import { describe, expect, it } from 'vitest'
import { validatePptx as validatePptxParts } from '../../../tools/ooxml-validate/validate-pptx.mjs'
import { dgmRightToLeft, setDgmRightToLeft } from '../src/dgm-direction'
import { readDgmDataTree } from '../src/dgm-model'
import { REAL_DIAGRAM_LAYOUTS } from '../src/smartart-layout'
import { DATA, foreignDiagramDeck, LAYOUT } from './dgm-foreign-fixture'
import {
  addDiagram,
  buildDgmLayoutXml,
  canEditDgmNode,
  DGM_NODE_ACTIONS,
  createBlankPptx,
  dgmLayoutTakesDirection,
  editDiagramNode,
  openPptx,
  resetDiagram,
  savePptx,
  setDiagramAccent,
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

  it('is refused by a layout that says nothing of direction', async () => {
    for (const layout of LAYOUTS.filter((l) => !TURNS.includes(l))) {
      const d = await deck(layout)
      const data = d.data()
      expect(setDiagramRightToLeft(d.opened, 0, d.frame().id, true), layout).toBeNull()
      expect(d.data()).toBe(data)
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

  it('goes to the new layout with a change of layout, where that layout takes it', async () => {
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
    expect(d.frame().diagram!.rtl).toBeUndefined()
    expect(d.data()).not.toContain('type="pres"')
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

  it('added one after another, the pick following each, they are assistants of the same item', async () => {
    const d = await deck('organizationChart', CHART)
    // what the ribbon does: each Add Assistant acts on the item the last one left picked
    let pick = [0]
    for (const text of ['Aide', 'Clerk', 'Third']) {
      pick = editDiagramNode(d.opened, 0, d.frame().id, 'addAssistant', pick, { text })!.path
    }
    expect(pick).toEqual([0, 4])
    const lead = readDgmDataTree(d.data())[0]!
    expect(lead.children!.map((c) => [c.text, !!c.asst, c.children?.length ?? 0])).toEqual([
      ['A', false, 0],
      ['B', false, 0],
      ['Aide', true, 0],
      ['Clerk', true, 0],
      ['Third', true, 0],
    ])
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

  it('stays in the assistants\u2019 row when it has something under it, which its box lists', async () => {
    const d = await deck('organizationChart', CHART)
    editDiagramNode(d.opened, 0, d.frame().id, 'addAssistant', [0], { text: 'Aide' })
    // a file from PowerPoint can have an assistant with reports; here one is put under it
    expect(
      editDiagramNode(d.opened, 0, d.frame().id, 'addBelow', [0, 2], { text: 'Report' }),
    ).not.toBeNull()
    const tree = readDgmDataTree(d.data())
    expect(tree[0]!.children![2]).toMatchObject({
      text: 'Aide',
      asst: true,
      children: [{ text: 'Report' }],
    })
    const shapes = [
      ...d.frame().diagram!.drawn.matchAll(/<dsp:sp modelId="[^"]*">.*?<\/dsp:sp>/g),
    ].map((m) => m[0])
    const y = (sp: string) => Number(/<a:off x="-?\d+" y="(-?\d+)"/.exec(sp)![1])
    const aide = shapes.filter((sp) => sp.includes('>Aide<'))
    // drawn once, between Lead and the row of A and B, with Report in the same box
    expect(aide).toHaveLength(1)
    expect(aide[0]).toContain('>Report<')
    expect(shapes.filter((sp) => sp.includes('>Report<'))).toHaveLength(1)
    const row = y(shapes.find((sp) => sp.includes('>A<'))!)
    expect(y(aide[0]!)).toBeLessThan(row)
    expect(y(shapes.find((sp) => sp.includes('>B<'))!)).toBe(row)
    // that box is flagged as listing more than its own line, so no prompt is laid over it;
    // the box of an item drawn alone is not
    const boxes = d.frame().diagram!.nodes!
    expect(boxes.find((n) => n.path.join() === '0,2')).toMatchObject({ own: true, more: true })
    expect(boxes.find((n) => n.path.join() === '0,0')!.more).toBeUndefined()
    // an item with no text is a paragraph with no run, as PowerPoint writes it
    editDiagramNode(d.opened, 0, d.frame().id, 'setText', [0, 2], { text: '' })
    const empty = d
      .frame()
      .diagram!.drawn.match(/<dsp:sp modelId="[^"]*">.*?<\/dsp:sp>/g)!
      .find((sp) => sp.includes('>Report<'))!
    expect(empty).toMatch(/<a:p><a:pPr[^>]*>.*?<\/a:pPr><a:endParaRPr sz="\d+"\/><\/a:p><a:p>/)
    expect(empty).not.toContain('<a:t></a:t>')
    expect(d.frame().diagram!.nodes!.find((n) => n.path.join() === '0,2')!.more).toBe(true)
    expect(buildDgmLayoutXml('organizationChart')).toMatch(
      /<dgm:layoutNode name="aideBox"[^>]*>.*?<dgm:presOf axis="desOrSelf" ptType="node"\/>/,
    )
  })

  it('has a place in the definition: a row of its own in a branch, joined at its side', () => {
    const xml = buildDgmLayoutXml('organizationChart')
    expect(xml).toContain('<dgm:forEach name="assistants" axis="ch" ptType="asst">')
    // PowerPoint counts an assistant among the nodes: the row of items takes the rest
    expect(xml).toContain('<dgm:forEach name="branches" axis="ch" ptType="nonAsst">')
    expect(xml).toMatch(
      /<dgm:layoutNode name="branch">.*<dgm:layoutNode name="below">.*<dgm:layoutNode name="aides">/,
    )
    expect(xml).toContain('<dgm:param type="dstNode" val="aideBox"/>')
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
    // from the assistant, another assistant of Lead
    expect(
      editDiagramNode(d.opened, 0, d.frame().id, 'addAssistant', r.path, { text: 'Clerk' })!.path,
    ).toEqual([0, 3])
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

describe('whether an action applies, asked as the edit asks', () => {
  it('Add Assistant on an assistant at the deepest level is offered, as the edit adds a sibling there', async () => {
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
    // an item at that depth takes nothing under it; the assistant takes a sibling
    expect(canEditDgmNode(items, 'addBelow', at, { ids, assts })).toBe(false)
    expect(canEditDgmNode(items, 'addAssistant', at, { ids, assts })).toBe(true)
    expect(editDiagramNode(d.opened, 0, d.frame().id, 'addAssistant', at)?.path).toEqual([
      0, 0, 0, 0, 1,
    ])
    // without knowing which items are assistants the answer was no
    expect(canEditDgmNode(items, 'addAssistant', at)).toBe(false)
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
