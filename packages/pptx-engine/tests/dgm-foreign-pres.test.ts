import { describe, expect, it } from 'vitest'
import { validatePptx as validatePptxParts } from '../../../tools/ooxml-validate/validate-pptx.mjs'
import { completeDgmPresentation, canCompleteDgmPresentation } from '../src/dgm-foreign-pres'
import { readDgmDataTree, type DgmDataNode } from '../src/dgm-model'
import { croppedPictureFillXml, imageAspect } from '../src/dgm-picture-edit'
import {
  addDiagram,
  buildDgmDataXml,
  createBlankPptx,
  editDiagramNode,
  openPptx,
  readDgmPictures,
  savePptx,
  setDiagramLayout,
  setDiagramPicture,
  solidPng,
  type DgmLayoutKey,
  type DgmNodeAction,
  type OpenedPptx,
  type PassthroughElement,
  type SmartArtItem,
} from '../src/index'
import { DATA, LAYOUT, OFFICE_LAYOUT } from './dgm-foreign-fixture'

const BOX = { x: 2032000, y: 719666, cx: 8128000, cy: 5418667 }
const frame = (opened: OpenedPptx): PassthroughElement =>
  opened.deck.slides[0]!.elements.at(-1) as PassthroughElement
const texts = (opened: OpenedPptx): string[] => frame(opened).diagram!.items.map((i) => i.text)
const filled = (opened: OpenedPptx): string[] => {
  const d = frame(opened).diagram!
  return (d.slots ?? []).filter((s) => s.filled).map((s) => d.items[s.path![0]!]!.text)
}

/** A diagram another application made in a picture list: this app's own, under that application's id */
async function officePictureList(layout: DgmLayoutKey, officeName: string): Promise<OpenedPptx> {
  const opened = await openPptx(await createBlankPptx())
  const added = addDiagram(opened, 0, { layout, items: ['One', 'Two', 'Three'], offset: BOX })!
  // a picture put in and taken out leaves... nothing: the presentation is written with one in
  setDiagramPicture(opened, 0, added.elementId, [2], {
    bytes: solidPng(8, 8, [9, 9, 9]),
    ext: 'png',
  })
  const own = `urn:genoffice/officeart/layout/${layout}`
  const office = OFFICE_LAYOUT + officeName
  for (const part of [DATA, LAYOUT])
    opened.archive.entries.set(
      part,
      Buffer.from(opened.archive.readText(part)!.split(own).join(office), 'utf8'),
    )
  return openPptx(Buffer.from(await savePptx(opened)))
}

/** PowerPoint's presentation of a Basic Venn: two points a circle, named by its place */
function vennData(texts: string[], pictureOn: number): string {
  const data = buildDgmDataXml(texts, { layout: 'basicVenn' })
  const nodes = [...data.matchAll(/<dgm:pt modelId="([^"]+)"><dgm:prSet\/>/g)].map((m) => m[1]!)
  const doc = /<dgm:pt modelId="([^"]+)" type="doc"/.exec(data)![1]!
  const id = (n: number) => `{CCCCCCCC-0000-4000-8000-${String(n).padStart(12, '0')}}`
  const presId = `${OFFICE_LAYOUT}venn1`
  let pts = `<dgm:pt modelId="${id(0)}" type="pres"><dgm:prSet presAssocID="${doc}" presName="compositeShape" presStyleCnt="0"/><dgm:spPr/></dgm:pt>`
  let cxns = `<dgm:cxn modelId="${id(900)}" type="presOf" srcId="${doc}" destId="${id(0)}" srcOrd="0" destOrd="0" presId="${presId}"/>`
  nodes.forEach((node, i) => {
    const [circ, tx] = [id(2 * i + 1), id(2 * i + 2)]
    pts +=
      `<dgm:pt modelId="${circ}" type="pres"><dgm:prSet presAssocID="${node}" presName="circ${i + 1}" presStyleLbl="vennNode1" presStyleIdx="${i}" presStyleCnt="${nodes.length}"/><dgm:spPr/></dgm:pt>` +
      `<dgm:pt modelId="${tx}" type="pres"><dgm:prSet presAssocID="${node}" presName="circ${i + 1}Tx" presStyleLbl="revTx" presStyleIdx="0" presStyleCnt="0"/><dgm:spPr/></dgm:pt>`
    cxns +=
      `<dgm:cxn modelId="${id(100 + 4 * i)}" type="presOf" srcId="${node}" destId="${circ}" srcOrd="0" destOrd="0" presId="${presId}"/>` +
      `<dgm:cxn modelId="${id(101 + 4 * i)}" type="presOf" srcId="${node}" destId="${tx}" srcOrd="1" destOrd="0" presId="${presId}"/>` +
      `<dgm:cxn modelId="${id(102 + 4 * i)}" type="presParOf" srcId="${id(0)}" destId="${circ}" srcOrd="${2 * i}" destOrd="0" presId="${presId}"/>` +
      `<dgm:cxn modelId="${id(103 + 4 * i)}" type="presParOf" srcId="${id(0)}" destId="${tx}" srcOrd="${2 * i + 1}" destOrd="0" presId="${presId}"/>`
  })
  const picture =
    '<dgm:spPr><a:blipFill><a:blip xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="rId1"/><a:stretch><a:fillRect l="-25000" r="-25000"/></a:stretch></a:blipFill></dgm:spPr>'
  return data
    .replace(
      new RegExp(`(<dgm:pt modelId="${nodes[pictureOn]}"><dgm:prSet/>)<dgm:spPr/>`),
      `$1${picture}`,
    )
    .replace('</dgm:ptLst>', `${pts}</dgm:ptLst>`)
    .replace('</dgm:cxnLst>', `${cxns}</dgm:cxnLst>`)
}

/**
 * PowerPoint's presentation of an Organization Chart, as its files have it: a box is a branch
 * that holds its two shapes, a place for the boxes under it and one for its assistants; a box
 * under another is led to by a line of its level. `pictureOn` has a picture on its own point.
 */
function orgChartData(items: SmartArtItem[], pictureOn: string): string {
  const data = buildDgmDataXml(items, { layout: 'organizationChart' })
  const tree = readDgmDataTree(data)
  const presId = `${OFFICE_LAYOUT}orgChart1`
  const lead = new Map(
    [...data.matchAll(/<dgm:cxn\b[^>]*destId="([^"]+)"[^>]*parTransId="([^"]+)"/g)].map((m) => [
      m[1]!,
      m[2]!,
    ]),
  )
  let n = 0
  const id = () => `{CCCCCCCC-0000-4000-8000-${String(++n).padStart(12, '0')}}`
  let pts = ''
  let cxns = ''
  const total = new Map<string, number>()
  const count = (list: readonly DgmDataNode[], depth: number): void =>
    list.forEach((node) => {
      total.set(`node${depth}`, (total.get(`node${depth}`) ?? 0) + 1)
      count(node.children ?? [], depth + 1)
    })
  count(tree, 0)
  const seen = new Map<string, number>()
  const point = (of: string, name: string, up: string | null, ord: number, label = '') => {
    const made = id()
    pts +=
      `<dgm:pt modelId="${made}" type="pres"><dgm:prSet presAssocID="${of}" presName="${name}"${label} presStyleCnt="${/presStyleCnt/.test(label) ? '' : '0'}"/><dgm:spPr/></dgm:pt>`.replace(
        ' presStyleCnt=""',
        '',
      )
    if (up)
      cxns += `<dgm:cxn modelId="${id()}" type="presParOf" srcId="${up}" destId="${made}" srcOrd="${ord}" destOrd="0" presId="${presId}"/>`
    return made
  }
  const shows = (src: string, dest: string) => {
    cxns += `<dgm:cxn modelId="${id()}" type="presOf" srcId="${src}" destId="${dest}" srcOrd="0" destOrd="0" presId="${presId}"/>`
  }
  const branch = (node: DgmDataNode, depth: number, up: string, ord: number): void => {
    const top = depth === 0
    const label = `node${top ? 0 : depth + 1}`
    const at = seen.get(label) ?? 0
    seen.set(label, at + 1)
    const numbered = ` presStyleLbl="${label}" presStyleIdx="${at}" presStyleCnt="${total.get(`node${depth}`)}"`
    const root = point(node.modelId, top ? 'hierRoot1' : 'hierRoot2', up, ord)
    const both = point(node.modelId, top ? 'rootComposite1' : 'rootComposite', root, 0)
    shows(node.modelId, point(node.modelId, top ? 'rootText1' : 'rootText', both, 0, numbered))
    shows(
      node.modelId,
      point(
        node.modelId,
        top ? 'rootConnector1' : 'rootConnector',
        both,
        1,
        top ? ' presStyleLbl="node1" presStyleIdx="0"' : numbered,
      ),
    )
    const under = point(node.modelId, top ? 'hierChild2' : 'hierChild4', root, 1)
    point(node.modelId, top ? 'hierChild3' : 'hierChild5', root, 2)
    const kids = node.children ?? []
    kids.forEach((kid, i) => {
      const line = `parChTrans1D${depth + 2}`
      const k = seen.get(line) ?? 0
      seen.set(line, k + 1)
      const all = tree.flatMap(function at(x: DgmDataNode, d = 0): number[] {
        return [
          ...(d === depth ? [(x.children ?? []).length] : []),
          ...(x.children ?? []).flatMap((c) => at(c, d + 1)),
        ]
      } as (x: DgmDataNode) => number[])
      const lines = all.reduce((a, b) => a + b, 0)
      shows(
        lead.get(kid.modelId)!,
        point(
          lead.get(kid.modelId)!,
          'Name37',
          under,
          2 * i,
          ` presStyleLbl="${line}" presStyleIdx="${k}" presStyleCnt="${lines}"`,
        ),
      )
      branch(kid, depth + 1, under, 2 * i + 1)
    })
  }
  const doc = /<dgm:pt modelId="([^"]+)" type="doc"/.exec(data)![1]!
  const holder = point(doc, 'hierChild1', null, 0)
  shows(doc, holder)
  tree.forEach((node, i) => branch(node, 0, holder, i))
  const picture =
    '<dgm:spPr><a:blipFill><a:blip xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></a:blipFill></dgm:spPr>'
  const on = new RegExp(
    `(<dgm:pt modelId="[^"]+"><dgm:prSet/>)<dgm:spPr/>(<dgm:t><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr[^>]*/><a:t>${pictureOn}<)`,
  )
  return data
    .replace(/loTypeId="[^"]*"/, `loTypeId="${presId}"`)
    .replace(on, `$1${picture}$2`)
    .replace('</dgm:ptLst>', `${pts}</dgm:ptLst>`)
    .replace('</dgm:cxnLst>', `${cxns}</dgm:cxnLst>`)
}

/** The presentation as an outline: each point's name, the text of what it is for, its label and count */
function outline(data: string): string[] {
  const text = new Map<string, string>()
  for (const m of data.matchAll(
    /<dgm:pt modelId="([^"]+)"(?: type="(\w+)")?>([\s\S]*?)<\/dgm:pt>/g,
  ))
    if (m[2] !== 'pres') text.set(m[1]!, /<a:t>([^<]*)</.exec(m[3]!)?.[1] ?? '')
  for (const m of data.matchAll(/<dgm:cxn\b[^>]*destId="([^"]+)"[^>]*parTransId="([^"]+)"/g))
    text.set(m[2]!, `>${text.get(m[1]!)}`)
  const points = new Map(
    [...data.matchAll(/<dgm:pt modelId="([^"]+)" type="pres"><dgm:prSet([^>]*)/g)].map((m) => {
      const a = (name: string) => new RegExp(`${name}="([^"]*)"`).exec(m[2]!)?.[1]
      const label = a('presStyleLbl')
      return [
        m[1]!,
        `${a('presName')} ${text.get(a('presAssocID')!)}${label ? ` ${label} ${a('presStyleIdx')}/${a('presStyleCnt')}` : ''}`,
      ]
    }),
  )
  const kids = new Map<string, Array<[number, string]>>()
  const held = new Set<string>()
  for (const m of data.matchAll(
    /type="presParOf" srcId="([^"]+)" destId="([^"]+)" srcOrd="(\d+)"/g,
  )) {
    kids.set(m[1]!, [...(kids.get(m[1]!) ?? []), [Number(m[3]), m[2]!]])
    held.add(m[2]!)
  }
  const out: string[] = []
  const walk = (id: string, depth: number): void => {
    out.push(`${'  '.repeat(depth)}${points.get(id)}`)
    const list = (kids.get(id) ?? []).sort((a, b) => a[0] - b[0])
    // the places are counted from nought without a gap
    expect(list.map((k) => k[0])).toEqual(list.map((_k, i) => i))
    list.forEach(([, kid]) => walk(kid, depth + 1))
  }
  for (const id of points.keys()) if (!held.has(id)) walk(id, 0)
  return out
}

/** A deck whose diagram is the given data under PowerPoint's Organization Chart */
async function officeChart(data: string): Promise<OpenedPptx> {
  const opened = await openPptx(await createBlankPptx())
  addDiagram(opened, 0, { layout: 'organizationChart', items: ['x'], offset: BOX })
  const own = 'urn:genoffice/officeart/layout/organizationChart'
  opened.archive.entries.set(DATA, Buffer.from(data, 'utf8'))
  opened.archive.entries.set(
    LAYOUT,
    Buffer.from(opened.archive.readText(LAYOUT)!.split(own).join(`${OFFICE_LAYOUT}orgChart1`)),
  )
  return openPptx(Buffer.from(await savePptx(opened)))
}

const pres = (data: string): Array<{ name: string; of: string; idx?: string; cnt?: string }> =>
  [...data.matchAll(/type="pres"><dgm:prSet presAssocID="([^"]+)" presName="(\w+)"([^>]*)/g)].map(
    (m) => ({
      of: m[1]!,
      name: m[2]!,
      idx: /presStyleIdx="(\d+)"/.exec(m[3]!)?.[1],
      cnt: /presStyleCnt="(\d+)"/.exec(m[3]!)?.[1],
    }),
  )

describe("another application's presentation, completed after an edit", () => {
  it('a new circle gets the two points a circle has, named and counted by its place', async () => {
    const before = vennData(['a', 'b', 'c'], 2)
    expect(canCompleteDgmPresentation(before)).toBe(true)
    // the same points again when nothing changed
    expect(pres(completeDgmPresentation(before)!)).toEqual(pres(before))
    const { editDgmDataNode } = await import('../src/dgm-nodes')
    const added = editDgmDataNode(before, 'addAfter', [0], { text: 'new' })!.xml
    const after = completeDgmPresentation(added)!
    const ids = [...after.matchAll(/<dgm:pt modelId="([^"]+)"><dgm:prSet/g)].map((m) => m[1]!)
    expect(pres(after).map((p) => p.name)).toEqual([
      'compositeShape',
      ...[1, 2, 3, 4].flatMap((n) => [`circ${n}`, `circ${n}Tx`]),
    ])
    expect(
      pres(after)
        .filter((p) => /^circ\d$/.test(p.name))
        .map((p) => [p.of, p.idx, p.cnt]),
    ).toEqual(ids.map((id, i) => [id, String(i), '4']))
    // a label the file leaves uncounted stays so
    expect(pres(after).find((p) => p.name === 'circ2Tx')).toMatchObject({ idx: '0', cnt: '0' })
    // each circle shows its own item, the holder holds them in the items' order
    for (const id of ids)
      expect(after).toMatch(
        new RegExp(`type="presOf" srcId="${id}" destId="[^"]+" srcOrd="0" destOrd="0"`),
      )
    expect([...after.matchAll(/type="presParOf"[^>]*srcOrd="(\d+)"/g)].map((m) => m[1])).toEqual([
      '0',
      '1',
      '2',
      '3',
      '4',
      '5',
      '6',
      '7',
    ])
    // the picture stays on the node it was on, and the new circle has none
    expect(after.split('<a:blipFill>').length - 1).toBe(1)
    expect(after).toMatch(
      new RegExp(`<dgm:pt modelId="${ids[3]}"><dgm:prSet/><dgm:spPr><a:blipFill>`),
    )
    // a deleted item's points go with it
    const fewer = completeDgmPresentation(editDgmDataNode(added, 'delete', [1])!.xml)!
    expect(pres(fewer).map((p) => p.name)).toEqual(pres(before).map((p) => p.name))
  })

  it('names are numbered by place whatever the edit left: one circle, the first gone, one to begin with', async () => {
    const { editDgmDataNode } = await import('../src/dgm-nodes')
    const edit = (data: string, action: 'addAfter' | 'delete', path: number[]) =>
      completeDgmPresentation(editDgmDataNode(data, action, path, { text: 'new' })!.xml)!
    const circles = (data: string) =>
      pres(data)
        .map((p) => p.name)
        .filter((name) => name !== 'compositeShape')
    const named = (n: number) =>
      Array.from({ length: n }, (_v, i) => [`circ${i + 1}`, `circ${i + 1}Tx`]).flat()
    const three = vennData(['a', 'b', 'c'], 2)
    // deleted down to the last circle, which was the third: it is the first now
    const one = edit(edit(three, 'delete', [0]), 'delete', [0])
    expect(circles(one)).toEqual(named(1))
    expect(one.split('<a:blipFill>').length - 1).toBe(1)
    // two added to it: no name twice, each in its place
    expect(circles(edit(edit(one, 'addAfter', [0]), 'addAfter', [1]))).toEqual(named(3))
    // the first of three deleted
    expect(circles(edit(three, 'delete', [0]))).toEqual(named(2))
    // a diagram that came with one circle
    expect(circles(edit(vennData(['a'], 0), 'addAfter', [0]))).toEqual(named(2))
    // names without a number are left alone, as are numbers that do not count the items
    const list = vennData(['a', 'b'], 0).replace(/presName="circ\d(Tx)?"/g, 'presName="part0$1"')
    expect(circles(edit(list, 'addAfter', [0]))).toEqual(Array(3).fill(['part0', 'part0Tx']).flat())
  })

  it('items under items with points of their own keep them: a new one gets the points its level has, in the place its item keeps for them', async () => {
    const { editDgmDataNode } = await import('../src/dgm-nodes')
    const chart: SmartArtItem[] = [
      { text: 'Lead', children: [{ text: 'A', children: [{ text: 'A1' }] }, { text: 'B' }] },
      { text: 'Other' },
    ]
    const before = orgChartData(chart, 'B')
    expect(canCompleteDgmPresentation(before)).toBe(true)
    expect(outline(completeDgmPresentation(before)!)).toEqual(outline(before))
    const edit = (data: string, action: DgmNodeAction, path: number[]) => {
      const edited = editDgmDataNode(data, action, path, { text: 'new' })
      return edited ? completeDgmPresentation(edited.xml) : null
    }
    // a third box under Lead, after A
    const added = edit(before, 'addAfter', [0, 0])!
    const lead = outline(added).filter((l) => l.startsWith('    ') && !l.startsWith('      '))
    expect(lead).toEqual([
      ...['Lead', 'Other'].flatMap((box) =>
        ['rootComposite1', 'hierChild2', 'hierChild3'].map((name) => `    ${name} ${box}`),
      ),
    ])
    expect(outline(added).filter((l) => /^ {6}\w/.test(l))).toEqual([
      '      rootText1 Lead node0 0/2',
      '      rootConnector1 Lead node1 0/0',
      '      Name37 >A parChTrans1D2 0/3',
      '      hierRoot2 A',
      '      Name37 >new parChTrans1D2 1/3',
      '      hierRoot2 new',
      '      Name37 >B parChTrans1D2 2/3',
      '      hierRoot2 B',
      '      rootText1 Other node0 1/2',
      '      rootConnector1 Other node1 0/0',
    ])
    // the two shapes of a box share its number, as the file has them
    expect(outline(added).filter((l) => / new node2/.test(l))).toEqual([
      '          rootText new node2 1/3',
      '          rootConnector new node2 1/3',
    ])
    // the new box shows its own item and the line to it its own transition
    const fresh =
      /<dgm:pt modelId="([^"]+)"><dgm:prSet\/><dgm:spPr\/><dgm:t><a:bodyPr\/><a:lstStyle\/><a:p><a:r><a:rPr[^>]*\/><a:t>new/.exec(
        added,
      )![1]!
    expect(added.split(`type="presOf" srcId="${fresh}"`).length - 1).toBe(2)
    // the picture stays on B's point and nowhere else
    expect(added.split('<a:blipFill>').length - 1).toBe(1)
    // deleted again, the presentation is what it was
    expect(outline(edit(added, 'delete', [0, 1])!)).toEqual(outline(before))
    // B moved before A: its points go with it, the line to it too
    const moved = outline(edit(before, 'moveBefore', [0, 1])!).filter((l) => /^ {6}\w/.test(l))
    expect(moved.slice(2, 6)).toEqual([
      '      Name37 >B parChTrans1D2 0/2',
      '      hierRoot2 B',
      '      Name37 >A parChTrans1D2 1/2',
      '      hierRoot2 A',
    ])
    // a second box at the third level, beside A1
    const deep = outline(edit(before, 'addAfter', [0, 0, 0])!)
    expect(deep.filter((l) => /rootText (A1|new) /.test(l)).map((l) => l.trim())).toEqual([
      'rootText A1 node3 0/2',
      'rootText new node3 1/2',
    ])
    // Other demoted under Lead takes that level's points
    const under = outline(edit(before, 'demote', [1])!)
    expect(under.filter((l) => /Other/.test(l)).map((l) => l.trim())).toEqual([
      'Name37 >Other parChTrans1D2 2/3',
      'hierRoot2 Other',
      'rootComposite Other',
      'rootText Other node2 2/3',
      'rootConnector Other node2 2/3',
      'hierChild4 Other',
      'hierChild5 Other',
    ])
  })

  it('an edit the presentation says nothing about is refused, and the file stays as it was', async () => {
    const { editDgmDataNode } = await import('../src/dgm-nodes')
    // nothing in the file is at a fourth level, and nothing under B says where its items go
    const data = orgChartData(
      [{ text: 'Lead', children: [{ text: 'A', children: [{ text: 'A1' }] }, { text: 'B' }] }],
      'B',
    )
    const below = editDgmDataNode(data, 'addBelow', [0, 0, 0], { text: 'new' })!.xml
    expect(completeDgmPresentation(below)).toBeNull()
    // a chart with one level: what a second level looks like is not guessed at
    const flat = orgChartData([{ text: 'One' }, { text: 'Two' }], 'Two')
    expect(canCompleteDgmPresentation(flat)).toBe(true)
    expect(completeDgmPresentation(editDgmDataNode(flat, 'demote', [1])!.xml)).toBeNull()
    expect(
      completeDgmPresentation(editDgmDataNode(flat, 'addAfter', [0], { text: 'x' })!.xml),
    ).not.toBeNull()
    // through the package: the edit says no and nothing is written
    const opened = await officeChart(data)
    const id = frame(opened).id
    expect(frame(opened).diagram!.layout).toBe('organizationChart')
    const was = opened.archive.readText(DATA)!
    expect(editDiagramNode(opened, 0, id, 'addBelow', [0, 0, 0], { text: 'new' })).toBeNull()
    expect(opened.archive.readText(DATA)).toBe(was)
    // one it can keep whole goes through, with the picture
    expect(editDiagramNode(opened, 0, id, 'addAfter', [0, 1], { text: 'C' })).not.toBeNull()
    const now = opened.archive.readText(DATA)!
    expect(
      outline(now)
        .filter((l) => /hierRoot2/.test(l))
        .map((l) => l.trim()),
    ).toEqual(['hierRoot2 A', 'hierRoot2 A1', 'hierRoot2 B', 'hierRoot2 C'])
    expect(now.split('<a:blipFill>').length - 1).toBe(1)
    expect(await validatePptxParts(Buffer.from(await savePptx(opened)))).toEqual([])
  })

  it('is not attempted where the items on top have no points', () => {
    const data = vennData(['a', 'b'], 0)
    const child = buildDgmDataXml([{ text: 'a', children: [{ text: 'x' }] }], {
      layout: 'basicVenn',
    })
    const kid = [...child.matchAll(/<dgm:pt modelId="([^"]+)"><dgm:prSet\/>/g)][1]![1]!
    const nested = child.replace(
      '</dgm:ptLst>',
      `<dgm:pt modelId="{DDDDDDDD-0000-4000-8000-000000000001}" type="pres"><dgm:prSet presAssocID="${kid}" presName="child" presStyleCnt="0"/><dgm:spPr/></dgm:pt></dgm:ptLst>`,
    )
    expect(canCompleteDgmPresentation(data)).toBe(true)
    expect(canCompleteDgmPresentation(nested)).toBe(false)
    expect(canCompleteDgmPresentation(buildDgmDataXml(['a'], { layout: 'basicVenn' }))).toBe(false)
  })
})

describe("a picture in another application's picture list", () => {
  it.each([
    ['verticalPictureAccentList', 'vList3'],
    ['continuousPictureList', 'hList7'],
  ] as const)(
    '%s (%s): filled on its own point, kept through edits, the definition untouched',
    async (layout, officeName) => {
      const opened = await officePictureList(layout, officeName)
      const id = () => frame(opened).id
      expect(frame(opened).diagram).toMatchObject({ layout, foreign: true })
      expect(frame(opened).diagram?.textOnly).toBeUndefined()
      // the places it has are offered, the one filled says so
      expect(frame(opened).diagram?.slots?.map((s) => s.filled)).toEqual([false, false, true])
      const points = (opened.archive.readText(DATA)!.match(/type="pres"/g) ?? []).length
      expect(
        setDiagramPicture(opened, 0, id(), [0], { bytes: solidPng(90, 30, [1, 2, 3]), ext: 'png' }),
      ).not.toBeNull()
      expect(filled(opened)).toEqual(['One', 'Three'])
      let data = opened.archive.readText(DATA)!
      // on the point that application made for the place, cut to fill it; no point added or renamed
      expect(data).toMatch(
        /presName="photo" presStyleLbl="fgImgPlace1" presStyleIdx="0"[^>]*\/><dgm:spPr><a:blipFill><a:blip [^>]*\/><a:srcRect\/><a:stretch><a:fillRect [lt]="-\d+" [rb]="-\d+"\/>/,
      )
      expect((data.match(/type="pres"/g) ?? []).length).toBe(points)
      expect(editDiagramNode(opened, 0, id(), 'addAfter', [0], { text: 'New' })).not.toBeNull()
      expect(editDiagramNode(opened, 0, id(), 'moveBefore', [3])).not.toBeNull()
      expect(texts(opened)).toEqual(['One', 'New', 'Three', 'Two'])
      expect(filled(opened)).toEqual(['One', 'Three'])
      data = opened.archive.readText(DATA)!
      expect(
        pres(data)
          .filter((p) => p.name === 'photo')
          .map((p) => [p.idx, p.cnt]),
      ).toEqual(['0', '1', '2', '3'].map((i) => [i, '4']))
      expect([...readDgmPictures(data).keys()]).toHaveLength(2)
      expect(opened.archive.readText(LAYOUT)).toContain(OFFICE_LAYOUT + officeName)
      expect(editDiagramNode(opened, 0, id(), 'delete', [0])).not.toBeNull()
      expect(filled(opened)).toEqual(['Three'])
      expect(setDiagramPicture(opened, 0, id(), [1], null)).not.toBeNull()
      expect(filled(opened)).toEqual([])
      expect(
        [...opened.archive.entries.keys()].filter((k) => /diagrams\/_rels|media/.test(k)),
      ).toEqual([])
      const again = await openPptx(Buffer.from(await savePptx(opened)))
      expect(texts(again)).toEqual(['New', 'Three', 'Two'])
      expect(await validatePptxParts(Buffer.from(await savePptx(again)))).toEqual([])
    },
  )
})

describe('a picture cut to fill its place', () => {
  it('reads the size of an image and states the cut as PowerPoint does', () => {
    expect(imageAspect(solidPng(90, 30, [0, 0, 0]))).toBe(3)
    expect(imageAspect(new Uint8Array([1, 2, 3]))).toBeUndefined()
    // a 3:2 image in a round place: a quarter of the place past it at each side
    expect(croppedPictureFillXml('rId1', 1.5, 1)).toContain('<a:fillRect l="-25000" r="-25000"/>')
    expect(croppedPictureFillXml('rId1', 1, 2)).toContain('<a:fillRect t="-50000" b="-50000"/>')
    expect(croppedPictureFillXml('rId1', 1, 1)).toContain('<a:fillRect/>')
  })

  it("this app's own layouts cut on insert, and a Radial List picture goes with the first item", async () => {
    const opened = await openPptx(await createBlankPptx())
    const added = addDiagram(opened, 0, {
      layout: 'radialList',
      items: ['One', 'Two'],
      offset: BOX,
    })!
    setDiagramPicture(opened, 0, added.elementId, undefined, {
      bytes: solidPng(90, 30, [1, 2, 3]),
      ext: 'png',
    })
    expect(opened.archive.readText(DATA)).toContain(
      'presName="hub" presStyleLbl="node1" presStyleIdx="0" presStyleCnt="3"/><dgm:spPr><a:blipFill>',
    )
    expect(opened.archive.readText(DATA)).toContain('<a:fillRect l="-100000" r="-100000"/>')
    expect(setDiagramLayout(opened, 0, frame(opened).id, 'bendingPictureAccentList')).not.toBeNull()
    expect(filled(opened)).toEqual(['One'])
    expect(setDiagramLayout(opened, 0, frame(opened).id, 'radialList')).not.toBeNull()
    expect(frame(opened).diagram?.slots).toMatchObject([{ filled: true }])
    expect(await validatePptxParts(Buffer.from(await savePptx(opened)))).toEqual([])
  })
})
