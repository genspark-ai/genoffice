import { describe, expect, it } from 'vitest'
import { validatePptx as validatePptxParts } from '../../../tools/ooxml-validate/validate-pptx.mjs'
import { DGM_BRANCH_CHOICES, setDgmHierBranch, type DgmBranchChoice } from '../src/dgm-branch'
import { readDgmDataTree } from '../src/dgm-model'
import {
  addDiagram,
  buildDiagramDrawingXml,
  createBlankPptx,
  editDiagramNode,
  openPptx,
  resetDiagram,
  savePptx,
  setDiagramNodeBranch,
  type PassthroughElement,
  type SmartArtItem,
} from '../src/index'

const PT = 12700
// the frame PowerPoint's own chart was measured in
const FRAME = { x: 0, y: 0, cx: 640 * PT, cy: Math.round(426.667 * PT) }
const CHART: SmartArtItem[] = [
  {
    text: 'Lead',
    children: [
      { text: 'A', children: [{ text: 'A1' }, { text: 'A2' }] },
      { text: 'B' },
      { text: 'C' },
    ],
  },
]

async function chart(items: SmartArtItem[] = CHART) {
  const opened = await openPptx(await createBlankPptx())
  addDiagram(opened, 0, { layout: 'organizationChart', items, offset: FRAME })
  const frame = () =>
    opened.deck.slides[0]!.elements.find(
      (e) => e.type === 'passthrough' && e.kind === 'smartart',
    ) as PassthroughElement
  const data = () => opened.archive.readText('ppt/diagrams/data1.xml')!
  const set = (path: number[], choice: DgmBranchChoice) =>
    setDiagramNodeBranch(opened, 0, frame().id, path, choice)
  /** where each box is, in points, by its text */
  const boxes = (): Record<string, [number, number]> =>
    Object.fromEntries(
      [...frame().diagram!.drawn.matchAll(/<dsp:sp modelId="[^"]*">.*?<\/dsp:sp>/g)]
        .filter((m) => m[0].includes('prst="rect"'))
        .map((m) => {
          const at = /<a:off x="(-?\d+)" y="(-?\d+)"/.exec(m[0])!
          return [
            /<a:t>([^<]*)<\/a:t>/.exec(m[0])?.[1] ?? '',
            [Number(at[1]) / PT, Number(at[2]) / PT],
          ]
        }),
    )
  return { opened, frame, data, set, boxes }
}

const near = (got: Record<string, [number, number]>, want: Record<string, [number, number]>) => {
  for (const [name, [x, y]] of Object.entries(want)) {
    expect(Math.abs(got[name]![0] - x), `${name} x ${got[name]![0]} for ${x}`).toBeLessThan(0.3)
    expect(Math.abs(got[name]![1] - y), `${name} y ${got[name]![1]} for ${y}`).toBeLessThan(0.3)
  }
}

describe('Layout of an Organization Chart', () => {
  it('is written as PowerPoint writes it, on the point that states the variable', () => {
    const pres = (id: string, of: string, name: string, branch: string): string =>
      `<dgm:pt modelId="${id}" type="pres"><dgm:prSet presAssocID="${of}" presName="${name}" presStyleCnt="0">` +
      `<dgm:presLayoutVars>${branch}</dgm:presLayoutVars></dgm:prSet><dgm:spPr/></dgm:pt>`
    const other =
      '<dgm:pt modelId="{T}" type="pres"><dgm:prSet presAssocID="{N}" presName="rootText" presStyleLbl="node2" presStyleIdx="0" presStyleCnt="3">' +
      '<dgm:presLayoutVars><dgm:chPref val="3"/></dgm:presLayoutVars></dgm:prSet><dgm:spPr/></dgm:pt>'
    const data = (branch: string): string =>
      '<dgm:dataModel><dgm:ptLst><dgm:pt modelId="{D}" type="doc"/><dgm:pt modelId="{N}"/>' +
      `${other}${pres('{P}', '{N}', 'hierRoot2', branch)}</dgm:ptLst><dgm:cxnLst/></dgm:dataModel>`
    const at = {
      layoutXml: '<dgm:layoutNode name="hierRoot1"/>',
      layoutId: 'urn:microsoft.com/office/officeart/2005/8/layout/orgChart1',
      kind: 'item' as const,
    }
    const init = data('<dgm:hierBranch val="init"/>')
    const written: Record<DgmBranchChoice, string> = {
      standard: '<dgm:hierBranch/>',
      both: '<dgm:hierBranch val="hang"/>',
      leftHanging: '<dgm:hierBranch val="l"/>',
      rightHanging: '<dgm:hierBranch val="r"/>',
    }
    expect(DGM_BRANCH_CHOICES).toEqual(Object.keys(written))
    for (const choice of DGM_BRANCH_CHOICES) {
      // nothing else of the part changes
      expect(setDgmHierBranch(init, '{N}', choice, at)).toBe(data(written[choice]))
      expect(setDgmHierBranch(data(written[choice]), '{N}', choice, at)).toBeNull()
    }
    expect(setDgmHierBranch(data('<dgm:hierBranch val="l"/>'), '{N}', 'standard', at)).toBe(
      data('<dgm:hierBranch/>'),
    )
    // an item PowerPoint has not presented yet gets the point of its kind
    let n = 0
    const made = setDgmHierBranch(init, '{D}', 'both', { ...at, kind: 'asst' }, () => `{NEW${n++}}`)
    expect(made).toContain(
      `${pres('{NEW0}', '{D}', 'hierRoot3', '<dgm:hierBranch val="hang"/>')}</dgm:ptLst>`,
    )
    expect(made).toContain(
      `<dgm:cxnLst><dgm:cxn modelId="{NEW1}" type="presOf" srcId="{D}" destId="{NEW0}" srcOrd="0" destOrd="0" presId="${at.layoutId}"/></dgm:cxnLst>`,
    )
  })

  it('replaces the variable however the element is closed, and the first point that states it is the one read', () => {
    const at = {
      layoutXml: '<dgm:layoutNode name="hierRoot1"/>',
      layoutId: 'urn:microsoft.com/office/officeart/2005/8/layout/orgChart1',
      kind: 'item' as const,
    }
    const pt = (id: string, vars: string): string =>
      `<dgm:pt modelId="${id}" type="pres"><dgm:prSet presAssocID="{N}" presName="hierRoot2" presStyleCnt="0">` +
      `${vars}</dgm:prSet><dgm:spPr/></dgm:pt>`
    const data = (...pts: string[]): string =>
      '<dgm:dataModel><dgm:ptLst><dgm:pt modelId="{D}" type="doc"/><dgm:pt modelId="{N}"/>' +
      `${pts.join('')}</dgm:ptLst><dgm:cxnLst><dgm:cxn modelId="{C}" srcId="{D}" destId="{N}" srcOrd="0" destOrd="0"/></dgm:cxnLst></dgm:dataModel>`
    const vars = (branch: string): string => `<dgm:presLayoutVars>${branch}</dgm:presLayoutVars>`
    const left = data(pt('{P}', vars('<dgm:hierBranch val="l"/>')))
    for (const open of [
      '<dgm:hierBranch val="init">\n  </dgm:hierBranch>',
      '<dgm:hierBranch val="init"></dgm:hierBranch >',
    ])
      expect(setDgmHierBranch(data(pt('{P}', vars(open))), '{N}', 'leftHanging', at)).toBe(left)
    for (const empty of ['<dgm:presLayoutVars/>', '<dgm:presLayoutVars />'])
      expect(setDgmHierBranch(data(pt('{P}', empty)), '{N}', 'leftHanging', at)).toBe(left)

    const two = data(
      pt('{P}', vars('<dgm:hierBranch val="init"/>')),
      pt('{Q}', vars('<dgm:hierBranch val="r"/>')),
    )
    expect(readDgmDataTree(two)[0]!.hierBranch).toBeUndefined()
    const set = setDgmHierBranch(two, '{N}', 'both', at)!
    expect(set).toContain(pt('{P}', vars('<dgm:hierBranch val="hang"/>')))
    expect(readDgmDataTree(set)[0]!.hierBranch).toBe('hang')
  })

  it('is read back as the choice, Standard being the element without a value', async () => {
    const d = await chart()
    const said = () => {
      const tree = readDgmDataTree(d.data())
      return [tree[0]!.hierBranch, tree[0]!.children![0]!.hierBranch]
    }
    expect(said()).toEqual([undefined, undefined])
    expect(d.set([0, 0], 'leftHanging')?.path).toEqual([0, 0])
    expect(d.set([0], 'standard')).not.toBeNull()
    expect(said()).toEqual(['std', 'l'])
    expect(d.data()).toMatch(
      /presName="branch" presStyleCnt="0"><dgm:presLayoutVars><dgm:hierBranch\/><\/dgm:presLayoutVars>/,
    )
    expect(d.set([0, 0], 'leftHanging')).toBeNull()
    // a leaf takes it too, and nothing moves
    const before = d.frame().diagram!.drawn
    expect(d.set([0, 1], 'both')).not.toBeNull()
    expect(d.frame().diagram!.drawn).toBe(before)
    expect(d.set([0, 9], 'both')).toBeNull()
    const bytes = Buffer.from(await savePptx(d.opened))
    expect(await validatePptxParts(bytes)).toEqual([])
    const again = (await openPptx(bytes)).deck.slides[0]!.elements[0] as PassthroughElement
    expect(again.diagram!.drawn).toBe(d.frame().diagram!.drawn)
  })

  it('stays with its item through an edit of the items and through Reset Graphic', async () => {
    const d = await chart()
    d.set([0, 0], 'rightHanging')
    const hung = d.boxes()
    editDiagramNode(d.opened, 0, d.frame().id, 'moveAfter', [0, 0])
    expect(readDgmDataTree(d.data())[0]!.children!.map((c) => [c.text, c.hierBranch])).toEqual([
      ['B', undefined],
      ['A', 'r'],
      ['C', undefined],
    ])
    editDiagramNode(d.opened, 0, d.frame().id, 'moveBefore', [0, 1])
    expect(d.boxes()).toEqual(hung)
    resetDiagram(d.opened, 0, d.frame().id)
    expect(readDgmDataTree(d.data())[0]!.children![0]!.hierBranch).toBe('r')
    expect(d.boxes()).toEqual(hung)
    // another layout has no such choice
    expect((await chartAs('hierarchyList')).set([0], 'both')).toBeNull()
  })

  // hanging items start 0.65 of a box in from the edge of the item they hang from, as this
  // app's definition says and PowerPoint lays it out; Both as PowerPoint's own chart has it
  it('draws Right Hanging and Left Hanging of an item under the top as the definition says', async () => {
    const d = await chart()
    editDiagramNode(d.opened, 0, d.frame().id, 'addAssistant', [0], { text: 'Aide' })
    d.set([0, 0], 'rightHanging')
    near(d.boxes(), {
      Lead: [256.1, 0],
      A: [101.6, 181.4],
      A1: [184.6, 272.1],
      A2: [184.6, 362.8],
      B: [256.1, 181.4],
      C: [410.7, 181.4],
      Aide: [178.9, 90.7],
    })
    d.set([0, 0], 'leftHanging')
    near(d.boxes(), {
      Lead: [297.6, 0],
      A: [143.1, 181.4],
      A1: [60.0, 272.1],
      A2: [60.0, 362.8],
      B: [297.6, 181.4],
      C: [452.2, 181.4],
      Aide: [220.4, 90.7],
    })
    d.set([0, 0], 'both')
    near(d.boxes(), {
      Lead: [288.6, 4.3],
      A: [96.2, 230.0],
      A1: [0, 342.9],
      A2: [192.4, 342.9],
      B: [288.6, 230.0],
      C: [481.0, 230.0],
      Aide: [192.4, 117.1],
    })
    // two items side by side are where Both has them
    const both = d.boxes()
    d.set([0, 0], 'standard')
    expect(d.boxes()).toEqual(both)
  })

  it('under PowerPoint\u2019s own definition an item that chooses nothing hangs its last level at the right', async () => {
    const d = await chart()
    editDiagramNode(d.opened, 0, d.frame().id, 'addAssistant', [0], { text: 'Aide' })
    const rows = d.boxes()
    const office = d
      .data()
      .replace(
        /loTypeId="[^"]*"/,
        'loTypeId="urn:microsoft.com/office/officeart/2005/8/layout/orgChart1"',
      )
    const at = (drawing: string, text: string): number[] =>
      /<a:off x="(-?\d+)" y="(-?\d+)"/
        .exec(drawing.split('<dsp:sp ').find((sp) => sp.includes(`>${text}<`))!)!
        .slice(1)
        .map((v) => Number(v) / PT)
    const drawn = buildDiagramDrawingXml('organizationChart', office, FRAME.cx, FRAME.cy)
    // as PowerPoint laid its own chart out before any choice: A1 and A2 under A, at its right
    for (const [text, x, y] of [
      ['Lead', 256.1, 0],
      ['A', 101.6, 181.4],
      ['A1', 133.5, 272.1],
      ['A2', 133.5, 362.8],
      ['B', 256.1, 181.4],
      ['Aide', 178.9, 90.7],
    ] as const) {
      expect(Math.abs(at(drawn, text)[0]! - x), text).toBeLessThan(0.3)
      expect(Math.abs(at(drawn, text)[1]! - y), text).toBeLessThan(0.3)
    }
    // the items under the top stay in a row, and a choice made is the choice drawn
    expect(at(drawn, 'B')[1]).toBe(at(drawn, 'C')[1])
    const chosen = setDgmHierBranch(
      office,
      readDgmDataTree(office)[0]!.children![0]!.modelId,
      'standard',
      {
        layoutXml: '<dgm:layoutNode name="hierRoot1"/>',
        layoutId: 'urn:microsoft.com/office/officeart/2005/8/layout/orgChart1',
        kind: 'item',
      },
    )!
    expect(chosen).toContain(
      'presName="hierRoot2" presStyleCnt="0"><dgm:presLayoutVars><dgm:hierBranch/>',
    )
    const row = buildDiagramDrawingXml('organizationChart', chosen, FRAME.cx, FRAME.cy)
    expect(at(row, 'A1')[1]).toBe(at(row, 'A2')[1])
    // this app's definition sets a row everywhere
    expect(rows.A1![1]).toBe(rows.A2![1])
  })

  it('draws each choice of the top item, whose line goes down from its middle past the assistant', async () => {
    const d = await chart()
    editDiagramNode(d.opened, 0, d.frame().id, 'addAssistant', [0], { text: 'Aide' })
    d.set([0, 0], 'rightHanging')
    d.set([0], 'both')
    // two to a row; the third starts the next row, under what the first has under it
    near(d.boxes(), {
      Lead: [301.6, 0],
      A: [169.3, 149.6],
      A1: [237.8, 224.4],
      A2: [237.8, 299.2],
      B: [365.3, 149.6],
      C: [169.3, 374.0],
      Aide: [237.8, 74.8],
    })
    d.set([0], 'leftHanging')
    // what is under an item is set against the line by its right edge
    near(d.boxes(), {
      Lead: [333.4, 0],
      A: [216.9, 127.3],
      A1: [275.2, 190.9],
      A2: [275.2, 254.6],
      B: [275.2, 318.2],
      C: [275.2, 381.8],
      Aide: [279.2, 63.6],
    })
    d.set([0], 'rightHanging')
    near(d.boxes(), {
      Lead: [244.0, 0],
      A: [302.3, 127.3],
      A1: [360.6, 190.9],
      A2: [360.6, 254.6],
      B: [302.3, 318.2],
      C: [302.3, 381.8],
      Aide: [189.8, 63.6],
    })
    // each item under another is still joined to it by one line
    expect(d.frame().diagram!.drawn.match(/<a:custGeom>/g)).toHaveLength(6)
  })
})

async function chartAs(layout: 'hierarchyList') {
  const opened = await openPptx(await createBlankPptx())
  addDiagram(opened, 0, { layout, items: CHART, offset: FRAME })
  const id = opened.deck.slides[0]!.elements[0]!.id
  return {
    set: (path: number[], choice: DgmBranchChoice) =>
      setDiagramNodeBranch(opened, 0, id, path, choice),
  }
}
