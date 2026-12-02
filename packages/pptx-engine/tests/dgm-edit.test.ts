import { describe, expect, it } from 'vitest'
import { validatePptx as validatePptxParts } from '../../../tools/ooxml-validate/validate-pptx.mjs'
import { readDgmDataTree } from '../src/dgm-model'
import { REAL_DIAGRAM_LAYOUTS } from '../src/smartart-layout'
import {
  addDiagram,
  canEditDgmNode,
  convertDiagramToShapes,
  convertDiagramToText,
  createBlankPptx,
  diagramAccent,
  diagramNodeLook,
  editDiagramNode,
  openPptx,
  ownDgmLayout,
  readDgmItems,
  resetDiagram,
  savePptx,
  setDiagramAccent,
  setDiagramFormat,
  setDiagramLayout,
  setDiagramNodeFormat,
  smartArtItemsFromParagraphs,
  type DgmLayoutKey,
  type DgmNodeAction,
  type GroupElement,
  type PassthroughElement,
  type SmartArtItem,
  type TextElement,
} from '../src/index'

const WIDE = { x: 914400, y: 2057400, cx: 10363200, cy: 2743200 }
const NESTED: SmartArtItem[] = [
  { text: 'One', children: [{ text: 'A' }, { text: 'B' }] },
  'Two',
  'Three',
]
const LAYOUTS = [...new Set(Object.values(REAL_DIAGRAM_LAYOUTS))] as DgmLayoutKey[]
const DATA = 'ppt/diagrams/data1.xml'

async function deck(layout: DgmLayoutKey = 'verticalBulletList', items: SmartArtItem[] = NESTED) {
  const opened = await openPptx(await createBlankPptx())
  addDiagram(opened, 0, { layout, items, offset: WIDE })
  const frame = () =>
    opened.deck.slides[0]!.elements.find(
      (e) => e.type === 'passthrough' && e.kind === 'smartart',
    ) as PassthroughElement
  const data = () => opened.archive.readText(DATA)!
  const outline = () => {
    const lines: string[] = []
    const walk = (items: ReturnType<typeof readDgmItems>, level: number): void => {
      for (const item of items) {
        lines.push('>'.repeat(level) + item.text)
        walk(item.children ?? [], level + 1)
      }
    }
    walk(readDgmItems(data()), 0)
    return lines.join(' ')
  }
  const act = (action: DgmNodeAction, path: number[], opts = {}) =>
    editDiagramNode(opened, 0, frame().id, action, path, opts)
  const idOf = (text: string): string | undefined => {
    const find = (nodes: ReturnType<typeof readDgmDataTree>): string | undefined => {
      for (const n of nodes) {
        const id = n.text === text ? n.modelId : find(n.children ?? [])
        if (id) return id
      }
      return undefined
    }
    return find(readDgmDataTree(data()))
  }
  return { opened, frame, data, outline, act, idOf }
}

describe('an action on one node of a diagram', () => {
  it('adds a shape after, before, above and below the node, and a bullet under it', async () => {
    const d = await deck()
    expect(d.act('addAfter', [0])?.path).toEqual([1])
    expect(d.outline()).toBe('One >A >B  Two Three')
    expect(d.act('addBefore', [0], { text: 'Zero' })?.path).toEqual([0])
    expect(d.outline()).toBe('Zero One >A >B  Two Three')
    expect(d.act('addBelow', [3], { text: 'Under' })?.path).toEqual([3, 0])
    expect(d.act('addBullet', [1], { text: 'C' })?.path).toEqual([1, 2])
    expect(d.act('addAbove', [4], { text: 'Over' })?.path).toEqual([4])
    expect(d.outline()).toBe('Zero One >A >B >C  Two >Under Over >Three')
    expect(await validatePptxParts(Buffer.from(await savePptx(d.opened)))).toEqual([])
  })

  it('keeps the point of every node that stays, with its transitions, when nodes move', async () => {
    const d = await deck()
    const [one, two, a] = [d.idOf('One')!, d.idOf('Two')!, d.idOf('A')!]
    expect(one && two && a).toBeTruthy()
    const before = d.data().match(/<dgm:pt\b/g)!.length
    expect(d.act('moveAfter', [0])?.path).toEqual([1])
    expect(d.outline()).toBe('Two One >A >B Three')
    expect(d.act('moveBefore', [1, 1])?.path).toEqual([1, 0])
    expect(d.outline()).toBe('Two One >B >A Three')
    expect([d.idOf('One'), d.idOf('Two'), d.idOf('A')]).toEqual([one, two, a])
    expect(d.data().match(/<dgm:pt\b/g)!.length).toBe(before)
    // every connection names points the part holds, and each parent's children count from 0
    const ids = new Set([...d.data().matchAll(/<dgm:pt modelId="([^"]+)"/g)].map((m) => m[1]))
    const orders = new Map<string, number[]>()
    for (const m of d.data().matchAll(/<dgm:cxn\b[^>]*>/g)) {
      const at = (name: string) => new RegExp(`\\s${name}="([^"]*)"`).exec(m[0])![1]!
      for (const name of ['srcId', 'destId', 'parTransId', 'sibTransId'])
        expect(ids.has(at(name)), name).toBe(true)
      orders.set(at('srcId'), [...(orders.get(at('srcId')) ?? []), Number(at('srcOrd'))])
    }
    for (const list of orders.values()) expect(list.sort()).toEqual(list.map((_v, i) => i))
    expect(d.act('moveBefore', [0])).toBeNull()
    expect(d.act('moveAfter', [2])).toBeNull()
  })

  it('promotes and demotes as an outline does', async () => {
    const d = await deck()
    expect(d.act('promote', [0, 0])?.path).toEqual([1])
    // what followed it under the same parent is under it now
    expect(d.outline()).toBe('One A >B Two Three')
    expect(d.act('demote', [2])?.path).toEqual([1, 1])
    expect(d.outline()).toBe('One A >B >Two Three')
    expect(d.act('demote', [0])).toBeNull()
    expect(d.act('promote', [0])).toBeNull()
    expect(d.act('demote', [1])?.path).toEqual([0, 0])
    expect(d.outline()).toBe('One >A >>B >>Two Three')
  })

  it('removes a node with what is under it, or alone, and never the last one', async () => {
    const d = await deck()
    expect(d.act('delete', [0], { keepChildren: true })?.path).toEqual([0])
    expect(d.outline()).toBe('A B Two Three')
    expect(d.act('delete', [3])?.path).toEqual([2])
    expect(d.act('delete', [0])).not.toBeNull()
    expect(d.act('delete', [0])).not.toBeNull()
    expect(d.outline()).toBe('Two')
    expect(d.act('delete', [0])).toBeNull()
    expect(d.data()).not.toContain('>Three<')
  })

  it('changes the text of one node and keeps the look of its runs', async () => {
    const d = await deck()
    setDiagramFormat(d.opened, 0, d.frame().id, { text: { bold: true } })
    expect(d.act('setText', [0, 1], { text: 'Bee & co' })?.path).toEqual([0, 1])
    expect(d.outline()).toBe('One >A >Bee & co Two Three')
    expect(d.data()).toContain('<a:r><a:rPr b="1"/><a:t>Bee &amp; co</a:t></a:r>')
    expect(d.act('setText', [0, 1], { text: 'Bee & co' })).toBeNull()
    // an item added empty takes the look of the first when its text is typed
    d.act('addAfter', [2])
    d.act('setText', [3], { text: 'Four' })
    expect(d.data()).toContain('<a:r><a:rPr b="1"/><a:t>Four</a:t></a:r>')
    expect(d.act('setText', [9], { text: 'x' })).toBeNull()
  })

  it('a line feed in the text is another paragraph of the same item, and a tab stays a tab', async () => {
    const d = await deck('basicProcess', ['Zero', 'One', 'Two', 'Three', 'Four'])
    const points = () => d.data().match(/<dgm:pt\b/g)!.length
    const cxns = () => d.data().match(/<dgm:cxn\b/g)!.length
    const [pts, links] = [points(), cxns()]
    expect(d.act('setText', [2], { text: 'Two\n' })?.path).toEqual([2])
    // as PowerPoint writes Return at the end of the item
    expect(d.data()).toContain(
      '<a:p><a:r><a:rPr/><a:t>Two</a:t></a:r></a:p><a:p><a:endParaRPr/></a:p></dgm:t>',
    )
    expect(readDgmItems(d.data()).map((n) => n.text)).toEqual([
      'Zero',
      'One',
      'Two\n',
      'Three',
      'Four',
    ])
    expect([points(), cxns()]).toEqual([pts, links])
    const shape = () =>
      new RegExp(
        `<dsp:sp modelId="${d.idOf('Two\n') ?? d.idOf('Tw\to\nmore')}">[\\s\\S]*?</dsp:sp>`,
      ).exec(d.opened.archive.readText('ppt/diagrams/drawing1.xml')!)![0]
    expect(shape().match(/<a:p>/g)).toHaveLength(2)
    expect(shape()).not.toContain('<a:br')
    // the shape is still the item's alone: nothing under it is listed there
    expect(d.frame().diagram!.nodes!.find((n) => n.path[0] === 2)).toMatchObject({ own: true })
    expect(d.frame().diagram!.nodes!.some((n) => n.more)).toBe(false)

    d.act('setText', [2], { text: 'Tw\to\nmore' })
    expect(d.data()).toContain('<a:t>Tw\to</a:t></a:r></a:p><a:p><a:r><a:rPr/><a:t>more</a:t>')
    expect(shape().match(/<a:p>/g)).toHaveLength(2)
    expect([points(), cxns()]).toEqual([pts, links])

    const bytes = Buffer.from(await savePptx(d.opened))
    expect(await validatePptxParts(bytes)).toEqual([])
    const again = await openPptx(bytes)
    expect(readDgmItems(again.archive.readText(DATA)!)[2]!.text).toBe('Tw\to\nmore')
    // an edit elsewhere leaves the item's two paragraphs as they are
    const el = again.deck.slides[0]!.elements.find((e) => e.type === 'passthrough')!
    editDiagramNode(again, 0, el.id, 'setText', [0], { text: 'Nil' })
    editDiagramNode(again, 0, el.id, 'addAfter', [4])
    expect(readDgmItems(again.archive.readText(DATA)!).map((n) => n.text)).toEqual([
      'Nil',
      'One',
      'Tw\to\nmore',
      'Three',
      'Four',
      '',
    ])
  })

  it('a break inside a paragraph stays one while the item keeps its lines', async () => {
    const d = await deck('basicProcess', ['One', 'Two'])
    const soft = d
      .data()
      .replace('<a:t>Two</a:t></a:r>', '<a:t>Two</a:t></a:r><a:br/><a:r><a:t>too</a:t></a:r>')
    d.opened.archive.entries.set(DATA, Buffer.from(soft, 'utf8'))
    expect(readDgmDataTree(d.data())[1]).toMatchObject({ text: 'Two\ntoo', softBreaks: [0] })
    d.act('setText', [1], { text: 'Two\nalso' })
    expect(d.data()).toContain(
      '<a:t>Two</a:t></a:r><a:br/><a:r><a:rPr/><a:t>also</a:t></a:r></a:p>',
    )
    expect(d.opened.archive.readText('ppt/diagrams/drawing1.xml')).toMatch(
      /<a:t>Two<\/a:t><\/a:r><a:br>.*?<\/a:br><a:r>.*?<a:t>also</,
    )
    // a line more is a paragraph more
    d.act('setText', [1], { text: 'Two\nalso\nthree' })
    expect(d.data()).not.toContain('<a:br')
    expect(readDgmDataTree(d.data())[1]).not.toHaveProperty('softBreaks')
  })

  it('says beforehand whether an action applies', () => {
    const items = [{ text: 'One', children: [{ text: 'A' }] }, { text: 'Two' }]
    expect(canEditDgmNode(items, 'promote', [0])).toBe(false)
    expect(canEditDgmNode(items, 'promote', [0, 0])).toBe(true)
    expect(canEditDgmNode(items, 'demote', [1])).toBe(true)
    expect(canEditDgmNode(items, 'demote', [0])).toBe(false)
    expect(canEditDgmNode(items, 'moveBefore', [1])).toBe(true)
    expect(canEditDgmNode(items, 'moveAfter', [1])).toBe(false)
    expect(canEditDgmNode(items, 'delete', [1])).toBe(true)
    expect(canEditDgmNode([{ text: 'Only' }], 'delete', [0])).toBe(false)
    expect(canEditDgmNode(items, 'setText', [0, 0])).toBe(true)
    expect(canEditDgmNode(items, 'addAfter', [2])).toBe(false)
  })

  it('redraws the diagram and its cached drawing after each action', async () => {
    const d = await deck('basicProcess', ['One', 'Two'])
    const shapes = () => d.frame().previewShapes!.length
    const before = shapes()
    d.act('addAfter', [1], { text: 'Three' })
    expect(shapes()).toBeGreaterThan(before)
    expect(d.opened.archive.readText('ppt/diagrams/drawing1.xml')).toBe(d.frame().diagram!.drawn)
    expect(d.frame().diagram!.nodes!.map((n) => n.path)).toEqual([[0], [1], [2]])
  })
})

describe('a look laid on one node', () => {
  it('fills and outlines the shape of that node alone, in the drawing and after a reopen', async () => {
    const d = await deck('basicProcess', ['One', 'Two', 'Three'])
    const id = d.frame().id
    expect(
      setDiagramNodeFormat(d.opened, 0, id, [1], { fill: '#FF0000', lineColor: '#00FF00' }),
    ).toBe(true)
    const two = d.idOf('Two')!
    const drawn = d.frame().diagram!.drawn
    const shape = (modelId: string) =>
      new RegExp(`<dsp:sp modelId="${modelId}">.*?</dsp:spPr>`).exec(drawn)![0]
    expect(shape(two)).toContain('<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>')
    expect(shape(two)).toMatch(/<a:ln w="\d+"><a:solidFill><a:srgbClr val="00FF00"\/>/)
    expect(shape(d.idOf('One')!)).not.toContain('FF0000')
    expect(diagramNodeLook(d.opened, 0, id, [1])).toEqual({
      fill: '#FF0000',
      line: '#00FF00',
      hasShape: true,
    })
    expect(setDiagramNodeFormat(d.opened, 0, id, [1], { fill: '#FF0000' })).toBe(false)
    const bytes = Buffer.from(await savePptx(d.opened))
    expect(await validatePptxParts(bytes)).toEqual([])
    const again = await openPptx(bytes)
    const frame = again.deck.slides[0]!.elements[0] as PassthroughElement
    expect(frame.diagram!.drawn).toBe(drawn)
    const fills = (frame.previewShapes as TextElement[]).map((s) =>
      s.fill?.type === 'solid' ? s.fill.color : undefined,
    )
    expect(fills.filter((c) => c?.toUpperCase().startsWith('#FF0000'))).toHaveLength(1)
  })

  it('goes with its node when the node moves, and stays off the others', async () => {
    const d = await deck('basicProcess', ['One', 'Two', 'Three'])
    setDiagramNodeFormat(d.opened, 0, d.frame().id, [0], { fill: '#123456' })
    d.act('moveAfter', [0])
    expect(diagramNodeLook(d.opened, 0, d.frame().id, [1])?.fill).toBe('#123456')
    expect(diagramNodeLook(d.opened, 0, d.frame().id, [0])?.fill).toBeUndefined()
  })

  it('sets the text of the node and of what is under it, and refuses a fill where no shape is', async () => {
    const d = await deck()
    const id = d.frame().id
    expect(setDiagramNodeFormat(d.opened, 0, id, [0], { text: { italic: true } })).toBe(true)
    const runs = [...d.data().matchAll(/<a:r>(<a:rPr[^>]*\/>)?<a:t>([^<]*)</g)]
    expect(runs.filter((m) => m[1]?.includes('i="1"')).map((m) => m[2])).toEqual(['One', 'A', 'B'])
    expect(setDiagramNodeFormat(d.opened, 0, id, [0, 0], { fill: '#FF0000' })).toBe(false)
    expect(setDiagramNodeFormat(d.opened, 0, id, [7], { text: { bold: true } })).toBe(false)
  })
})

describe('another layout for the same diagram', () => {
  it.each(LAYOUTS)(
    'every layout becomes %s and back, with its nodes and their look',
    async (to) => {
      const from: DgmLayoutKey = to === 'basicProcess' ? 'verticalBulletList' : 'basicProcess'
      const d = await deck(from)
      setDiagramNodeFormat(d.opened, 0, d.frame().id, [1], { fill: '#FF0000' })
      setDiagramFormat(d.opened, 0, d.frame().id, { text: { bold: true } })
      const ids = [d.idOf('One'), d.idOf('Two'), d.idOf('Three')]
      expect(setDiagramLayout(d.opened, 0, d.frame().id, to)).not.toBeNull()
      expect(d.frame().diagram!.layout).toBe(to)
      expect(ownDgmLayout(d.opened.archive.readText('ppt/diagrams/layout1.xml')!)).toBe(to)
      expect(d.data()).toContain(`loTypeId="urn:genoffice/officeart/layout/${to}"`)
      expect(d.outline()).toBe('One >A >B Two Three')
      expect([d.idOf('One'), d.idOf('Two'), d.idOf('Three')]).toEqual(ids)
      expect(d.frame().diagram!.drawn).toContain('<a:srgbClr val="FF0000"')
      expect(d.frame().diagram!.drawn).toContain(' b="1"')
      expect(d.opened.archive.readText('ppt/diagrams/drawing1.xml')).toBe(d.frame().diagram!.drawn)
      const bytes = Buffer.from(await savePptx(d.opened))
      expect(await validatePptxParts(bytes)).toEqual([])
      const again = await openPptx(bytes)
      expect((again.deck.slides[0]!.elements[0] as PassthroughElement).diagram?.layout).toBe(to)
      expect(setDiagramLayout(d.opened, 0, d.frame().id, to)).toBeNull()
    },
  )

  it('leaves no presentation point of the old layout and takes a picked fill along', async () => {
    const d = await deck('basicProcess', ['One', 'Two'])
    const pres =
      '<dgm:pt modelId="{P}" type="pres"><dgm:prSet presAssocID="X" presName="step"/><dgm:spPr/></dgm:pt>'
    d.opened.archive.entries.set(
      DATA,
      Buffer.from(
        d.data().replace('</dgm:ptLst>', `${pres.replace('X', d.idOf('One')!)}</dgm:ptLst>`),
      ),
    )
    setDiagramFormat(d.opened, 0, d.frame().id, { fill: '#00AA00' })
    setDiagramLayout(d.opened, 0, d.frame().id, 'horizontalBulletList')
    expect(d.data()).not.toContain('type="pres"')
    const colors = d.opened.archive.readText('ppt/diagrams/colors1.xml')!
    const label = (name: string) =>
      new RegExp(`<dgm:styleLbl name="${name}">.*?</dgm:styleLbl>`).exec(colors)![0]
    expect(label('alignNode1')).toContain('00AA00')
    expect(label('node1')).not.toContain('00AA00')
    expect(d.frame().diagram!.drawn).toContain('00AA00')
  })
})

describe('Reset Graphic', () => {
  it('takes every picked look off and keeps the nodes', async () => {
    const d = await deck('basicProcess', ['One', 'Two'])
    const plain = d.frame().diagram!.drawn
    const id = () => d.frame().id
    setDiagramFormat(d.opened, 0, id(), { fill: '#00AA00', text: { bold: true } })
    setDiagramNodeFormat(d.opened, 0, id(), [0], { fill: '#FF0000' })
    expect(d.frame().diagram!.drawn).not.toBe(plain)
    expect(resetDiagram(d.opened, 0, id())).not.toBeNull()
    expect(d.frame().diagram!.drawn).toBe(plain)
    expect(d.outline()).toBe('One Two')
    expect(resetDiagram(d.opened, 0, id())).toBeNull()
  })
})

describe('Convert', () => {
  it.each(LAYOUTS)(
    '%s to shapes is a group that draws the same and leaves no diagram part',
    async (layout) => {
      const d = await deck(layout)
      setDiagramNodeFormat(d.opened, 0, d.frame().id, [1], { fill: '#FF0000' })
      const was = d.frame()
      const before = was.previewShapes!.map((s) => ({
        box: s.transform.offset,
        rot: s.transform.rot,
        text: 'text' in s ? s.text?.paragraphs.map((p) => p.runs.map((r) => r.text).join('')) : [],
      }))
      const r = convertDiagramToShapes(d.opened, 0, was.id)!
      const group = d.opened.deck.slides[0]!.elements.find(
        (e) => e.id === r.elementId,
      ) as GroupElement
      expect(group.type).toBe('group')
      expect(group.transform.offset).toEqual(WIDE)
      const texts = (list: typeof before) => list.flatMap((s) => s.text ?? []).filter(Boolean)
      const after = group.children.map((s) => ({
        box: s.transform.offset,
        rot: s.transform.rot,
        text: 'text' in s ? s.text?.paragraphs.map((p) => p.runs.map((r) => r.text).join('')) : [],
      }))
      expect(texts(after)).toEqual(texts(before))
      // every shape of the drawing is there, where it was
      for (const s of before.filter((b) => !(b.text ?? []).some(Boolean)))
        expect(
          after.some((a) => JSON.stringify(a.box) === JSON.stringify(s.box) && a.rot === s.rot),
        ).toBe(true)
      const bytes = Buffer.from(await savePptx(d.opened))
      expect(await validatePptxParts(bytes)).toEqual([])
      const again = await openPptx(bytes)
      expect([...again.archive.entries.keys()].filter((p) => p.includes('diagrams'))).toEqual([])
      expect(again.archive.readText('ppt/slides/_rels/slide1.xml.rels') ?? '').not.toContain(
        'diagram',
      )
      expect(again.archive.readText('[Content_Types].xml')).not.toContain('diagram')
      const xml = again.archive.readText('ppt/slides/slide1.xml')!
      expect(xml).not.toContain('dsp:')
      const ids = [...xml.matchAll(/<p:cNvPr id="(\d+)"/g)].map((m) => m[1])
      expect(new Set(ids).size).toBe(ids.length)
    },
  )

  it('to text is a bulleted text box in the frame, a level for each level of the tree', async () => {
    const d = await deck()
    setDiagramFormat(d.opened, 0, d.frame().id, { text: { bold: true } })
    const r = convertDiagramToText(d.opened, 0, d.frame().id)!
    const box = d.opened.deck.slides[0]!.elements.find((e) => e.id === r.elementId) as TextElement
    expect(box.transform.offset).toEqual(WIDE)
    expect(smartArtItemsFromParagraphs(box.text!.paragraphs)).toEqual([
      { text: 'One', children: [{ text: 'A' }, { text: 'B' }] },
      { text: 'Two' },
      { text: 'Three' },
    ])
    expect(box.text!.paragraphs.every((p) => p.runs.every((run) => run.bold))).toBe(true)
    expect(box.text!.paragraphs.map((p) => p.level ?? 0)).toEqual([0, 1, 1, 0, 0])

    const two = await deck('basicProcess', ['One\nmore', 'Two'])
    const made = convertDiagramToText(two.opened, 0, two.frame().id)!
    const lines = two.opened.deck.slides[0]!.elements.find(
      (e) => e.id === made.elementId,
    ) as TextElement
    expect(lines.text!.paragraphs.map((p) => p.runs.map((run) => run.text).join(''))).toEqual([
      'One',
      'more',
      'Two',
    ])
    const bytes = Buffer.from(await savePptx(d.opened))
    expect(await validatePptxParts(bytes)).toEqual([])
    const again = await openPptx(bytes)
    expect([...again.archive.entries.keys()].filter((p) => p.includes('diagrams'))).toEqual([])
  })
})

describe('Change Colors', () => {
  it('colours the diagram in another accent of the theme and names the part it then has', async () => {
    const d = await deck('basicProcess', ['One', 'Two'])
    const id = () => d.frame().id
    expect(diagramAccent(d.opened, 0, id())).toBe(1)
    setDiagramNodeFormat(d.opened, 0, id(), [1], { fill: '#FF0000' })
    expect(setDiagramAccent(d.opened, 0, id(), 3)).not.toBeNull()
    expect(diagramAccent(d.opened, 0, id())).toBe(3)
    const colors = d.opened.archive.readText('ppt/diagrams/colors1.xml')!
    expect(colors).toContain('uniqueId="urn:genoffice/officeart/colors/accent3"')
    expect(colors).not.toContain('accent1')
    expect(d.data()).toContain(
      'csTypeId="urn:genoffice/officeart/colors/accent3" csCatId="accent3"',
    )
    const drawn = d.frame().diagram!.drawn
    expect(drawn).toContain('<a:schemeClr val="accent3"/>')
    expect(drawn).toContain('FF0000')
    expect(setDiagramAccent(d.opened, 0, id(), 3)).toBeNull()
    expect(await validatePptxParts(Buffer.from(await savePptx(d.opened)))).toEqual([])
    // the look goes, the accent stays
    expect(resetDiagram(d.opened, 0, id())).not.toBeNull()
    expect(diagramAccent(d.opened, 0, id())).toBe(3)
    expect(setDiagramAccent(d.opened, 0, id(), 1)).not.toBeNull()
    expect(d.opened.archive.readText('ppt/diagrams/colors1.xml')).toContain(
      'uniqueId="urn:genoffice/officeart/colors/accent1"',
    )
  })
})

describe('the definition a diagram has', () => {
  it.each(LAYOUTS)(
    'an edit of a %s leaves the layout part a new diagram of it has',
    async (layout) => {
      const d = await deck(layout)
      const part = 'ppt/diagrams/layout1.xml'
      const fresh = d.opened.archive.readText(part)!
      // an older definition of the same layout, as a file written before a change of it holds
      const older = fresh.replace('<dgm:layoutNode ', '<dgm:layoutNode chOrder="b" ')
      expect(older).not.toBe(fresh)
      d.opened.archive.entries.set(part, Buffer.from(older))
      expect(d.act('addAfter', [0], { text: 'New' })).not.toBeNull()
      expect(d.opened.archive.readText(part)).toBe(fresh)
    },
  )

  it('keeps the id PowerPoint gave the definition on its own save', async () => {
    const d = await deck('verticalBulletList')
    const part = 'ppt/diagrams/layout1.xml'
    const fresh = d.opened.archive.readText(part)!
    const renamed = (xml: string) =>
      xml.replace('layout/verticalBulletList"', 'layout/verticalBulletList#2"')
    d.opened.archive.entries.set(
      part,
      Buffer.from(renamed(fresh).replace('<dgm:layoutNode ', '<dgm:layoutNode chOrder="b" ')),
    )
    expect(d.act('moveAfter', [0])).not.toBeNull()
    expect(d.opened.archive.readText(part)).toBe(renamed(fresh))
  })
})

describe('the layouts whose items have more than one shape, or shapes for the items under them', () => {
  const MULTI: DgmLayoutKey[] = [
    'basicTimeline',
    'targetList',
    'basicTarget',
    'hierarchyList',
    'organizationChart',
  ]
  const fills = (drawn: string, hex: string) =>
    [...drawn.matchAll(/<dsp:sp modelId="([^"]*)">.*?<\/dsp:sp>/g)]
      .filter((m) => m[0].includes(`<a:solidFill><a:srgbClr val="${hex}"/></a:solidFill>`))
      .map((m) => m[1]!)

  it.each(MULTI)('%s takes a shape after an item, a demotion and a promotion', async (layout) => {
    const d = await deck(layout, ['One', 'Two', 'Three'])
    expect(d.act('addAfter', [1], { text: 'New' })?.path).toEqual([2])
    expect(d.act('demote', [2])?.path).toEqual([1, 0])
    expect(d.outline()).toBe('One Two >New Three')
    expect(d.frame().diagram!.drawn).toContain('>New<')
    expect(d.act('promote', [1, 0])?.path).toEqual([2])
    expect(d.outline()).toBe('One Two New Three')
    expect(d.frame().diagram!.nodes!.map((n) => n.path[0])).toEqual(
      expect.arrayContaining([0, 1, 2, 3]),
    )
    expect(d.opened.archive.readText('ppt/diagrams/drawing1.xml')).toBe(d.frame().diagram!.drawn)
    expect(await validatePptxParts(Buffer.from(await savePptx(d.opened)))).toEqual([])
  })

  it.each(MULTI)(
    '%s: a fill picked for one item is on a shape of that item alone, where the item is found',
    async (layout) => {
      const d = await deck(layout, ['One', 'Two', 'Three'])
      const id = d.frame().id
      const before = d.frame().diagram!.nodes!
      expect(setDiagramNodeFormat(d.opened, 0, id, [1], { fill: '#FF0000' })).toBe(true)
      const drawn = d.frame().diagram!.drawn
      const two = d.idOf('Two')!
      const painted = fills(drawn, 'FF0000')
      expect(painted.length).toBeGreaterThan(0)
      // every shape that took it is one of the second item's: none has the id of another item
      for (const other of [d.idOf('One')!, d.idOf('Three')!]) expect(painted).not.toContain(other)
      expect(diagramNodeLook(d.opened, 0, id, [1])).toMatchObject({
        fill: '#FF0000',
        hasShape: true,
      })
      // the pick does not move where the item is found, and it can be picked again
      expect(d.frame().diagram!.nodes).toEqual(before)
      expect(before.some((n) => n.path.join() === '1')).toBe(true)
      expect(setDiagramNodeFormat(d.opened, 0, id, [1], { fill: '#00FF00' })).toBe(true)
      expect(fills(d.frame().diagram!.drawn, '00FF00')).toHaveLength(painted.length)
      expect(two).toBeTruthy()
      const again = await openPptx(Buffer.from(await savePptx(d.opened)))
      expect((again.deck.slides[0]!.elements[0] as PassthroughElement).diagram!.drawn).toBe(
        d.frame().diagram!.drawn,
      )
    },
  )

  it('Target List: the fill is on the half circle, not on the panel that holds the text and the id', async () => {
    const d = await deck('targetList', ['One', 'Two', 'Three'])
    setDiagramNodeFormat(d.opened, 0, d.frame().id, [0], { fill: '#FF0000' })
    const drawn = d.frame().diagram!.drawn
    const shapes = drawn.match(/<dsp:sp modelId="[^"]*">.*?<\/dsp:sp>/g)!
    const red = shapes.filter((sp) => sp.includes('val="FF0000"'))
    expect(red).toHaveLength(1)
    expect(red[0]).toContain('prst="pie"')
    expect(red[0]).not.toContain('>One<')
    // both the half circle and the panel find the item
    expect(d.frame().diagram!.nodes!.filter((n) => n.path.join() === '0').length).toBeGreaterThan(1)
  })

  it.each(['organizationChart', 'hierarchyList'] as DgmLayoutKey[])(
    '%s: an item under another has a box of its own, which is found and filled',
    async (layout) => {
      const d = await deck(layout)
      const id = d.frame().id
      expect(d.frame().diagram!.nodes!.some((n) => n.path.join() === '0,1')).toBe(true)
      expect(setDiagramNodeFormat(d.opened, 0, id, [0, 1], { fill: '#FF0000' })).toBe(true)
      expect(fills(d.frame().diagram!.drawn, 'FF0000')).toEqual([d.idOf('B')])
      expect(d.act('addBelow', [0, 1], { text: 'Deep' })?.path).toEqual([0, 1, 0])
      expect(d.act('addAbove', [1], { text: 'Over' })?.path).toEqual([1])
      expect(d.outline()).toBe('One >A >B >>Deep Over >Two Three')
    },
  )
})
