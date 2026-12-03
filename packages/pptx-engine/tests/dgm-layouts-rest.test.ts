import { describe, expect, it } from 'vitest'
import { validatePptx as validatePptxParts } from '../../../tools/ooxml-validate/validate-pptx.mjs'
import {
  addDiagram,
  buildDgmDataXml,
  buildDgmDrawingXml,
  buildDgmLayoutXml,
  convertDiagramToShapes,
  createBlankPptx,
  openPptx,
  ownDgmLayout,
  readDgmItems,
  savePptx,
  setDiagramItems,
  setDiagramRightToLeft,
  type DgmLayoutKey,
  type SmartArtItem,
} from '../src/index'

// the frame PowerPoint's own captures of these layouts were taken in
const SMALL = { cx: 726674, cy: 923330 }
const WIDE = { x: 914400, y: 2057400, cx: 10363200, cy: 2743200 }
const THREE = ['One', 'Two', 'Three']
const UNEVEN: SmartArtItem[] = [
  { text: 'Plan', children: [{ text: 'Scope' }, { text: 'Budget' }] },
  { text: 'Build', children: [{ text: 'Prototype' }] },
  { text: 'Ship', children: [{ text: 'Beta' }, { text: 'Launch' }, { text: 'Review' }] },
]
const REST: DgmLayoutKey[] = [
  'basicTimeline',
  'targetList',
  'basicTarget',
  'hierarchyList',
  'organizationChart',
]
const STD = { cx: 8128000, cy: 5418667 }

interface Drawn {
  prst: string
  x: number
  y: number
  cx: number
  cy: number
  text?: { x: number; y: number; cx: number; cy: number }
  size?: number
  words: string[]
  xml: string
}

function draw(layout: DgmLayoutKey, items: SmartArtItem[], cx: number, cy: number): Drawn[] {
  const xml = buildDgmDrawingXml(layout, buildDgmDataXml(items, { layout }), cx, cy)
  return [...xml.matchAll(/<dsp:sp modelId="[^"]*">[\s\S]*?<\/dsp:sp>/g)].map(([sp]) => {
    const at = /<a:xfrm[^>]*><a:off x="(-?\d+)" y="(-?\d+)"\/><a:ext cx="(\d+)" cy="(\d+)"/.exec(
      sp,
    )!
    const tx =
      /<dsp:txXfrm[^>]*><a:off x="(-?\d+)" y="(-?\d+)"\/><a:ext cx="(\d+)" cy="(\d+)"/.exec(sp)
    const sz = / sz="(\d+)"/.exec(sp)
    return {
      prst: /prst="(\w+)"/.exec(sp)?.[1] ?? 'path',
      x: +at[1]!,
      y: +at[2]!,
      cx: +at[3]!,
      cy: +at[4]!,
      ...(tx ? { text: { x: +tx[1]!, y: +tx[2]!, cx: +tx[3]!, cy: +tx[4]! } } : {}),
      ...(sz ? { size: +sz[1]! / 100 } : {}),
      words: [...sp.matchAll(/<a:t>([^<]*)<\/a:t>/g)].map((m) => m[1]!),
      xml: sp,
    }
  })
}

const box = (d: Drawn): number[] => [d.x, d.y, d.cx, d.cy]

/** Each number within `within` EMU of what PowerPoint drew */
function near(got: number[], measured: number[], within: number): void {
  got.forEach((v, i) =>
    expect(Math.abs(v - measured[i]!), `${got} vs ${measured}`).toBeLessThanOrEqual(within),
  )
}

describe('the third set of layouts', () => {
  it.each(REST)('%s is written, read back, edited and stays valid', async (layout) => {
    const opened = await openPptx(await createBlankPptx())
    const added = addDiagram(opened, 0, { layout, items: UNEVEN, offset: WIDE })
    expect(added).not.toBeNull()
    const layoutPath = [...opened.archive.entries.keys()].find((p) => /layout\d+\.xml$/.test(p))!
    const dataPath = [...opened.archive.entries.keys()].find((p) => /data\d+\.xml$/.test(p))!
    expect(ownDgmLayout(opened.archive.readText(layoutPath)!)).toBe(layout)
    expect(opened.archive.readText(layoutPath)).toContain(
      `uniqueId="urn:genoffice/officeart/layout/${layout}"`,
    )
    expect(setDiagramItems(opened, 0, added!.elementId, [...THREE, 'Four'])).not.toBeNull()
    expect(readDgmItems(opened.archive.readText(dataPath)!).map((n) => n.text)).toEqual([
      ...THREE,
      'Four',
    ])
    expect(await validatePptxParts(Buffer.from(await savePptx(opened)))).toEqual([])
  })

  it.each(REST)('%s keeps every shape in its frame', (layout) => {
    for (const [cx, cy] of [
      [SMALL.cx, SMALL.cy],
      [WIDE.cx, WIDE.cy],
      [3657600, 5943600],
    ] as const)
      for (const items of [THREE, ['One'], UNEVEN, [...THREE, 'Four', 'Five', 'Six', 'Seven']]) {
        const drawn = draw(layout, items, cx, cy)
        expect(drawn.length).toBeGreaterThan(0)
        // a timeline's dots go by the frame's height, and may be wider than a crowded point
        const slack = layout === 'basicTimeline' ? cy / 10 : 1
        for (const d of drawn) {
          expect(d.x).toBeGreaterThanOrEqual(-slack)
          expect(d.y).toBeGreaterThanOrEqual(-1)
          expect(d.x + d.cx).toBeLessThanOrEqual(cx + slack)
          expect(d.y + d.cy).toBeLessThanOrEqual(cy + 1)
        }
      }
  })
})

describe('the layouts, against what PowerPoint draws', () => {
  it('Basic Timeline holds each point to its box, and its dots sit on the middle line', () => {
    expect(buildDgmLayoutXml('basicTimeline')).toContain(
      '<dgm:layoutNode name="spanAbove"><dgm:alg type="sp"/>',
    )
    const d = draw('basicTimeline', THREE, SMALL.cx, SMALL.cy)
    near(box(d[0]!), [0, 276999, 726673, 369332], 2)
    near(box(d[1]!), [319, 0, 210763, 369332], 330)
    near(box(d[2]!), [59534, 415498, 92333, 92333], 330)
    near(box(d[3]!), [221621, 553998, 210763, 369332], 330)
    expect(d[1]!.xml).toContain('lIns="35560" tIns="35560" rIns="35560" bIns="35560" anchor="b"')
  })

  it('Basic Timeline sets a name with something under it from the top, as PowerPoint does', () => {
    const d = draw(
      'basicTimeline',
      [{ text: 'Plan', children: [{ text: 'Scope' }, { text: 'Budget' }] }, 'Build', 'Ship'],
      STD.cx,
      STD.cy,
    )
    expect(d[1]!.words).toEqual(['Plan', 'Scope', 'Budget'])
    expect(d[1]!.xml).toContain('anchor="t"')
    expect(d[5]!.xml).toContain('anchor="b"')
    near(box(d[1]!), [3571, 0, 2357437, 2167466], 3600)
  })

  it('Target List is half circles on one line, each beside a panel under its text', () => {
    const xml = buildDgmLayoutXml('targetList')
    expect(xml).toContain('<dgm:chMax val="7"/>')
    expect(xml).toContain(
      '<dgm:shape type="pie" r:blip=""><dgm:adjLst><dgm:adj idx="1" val="90"/><dgm:adj idx="2" val="270"/></dgm:adjLst></dgm:shape>',
    )
    expect(xml).toContain('<dgm:presOf axis="ch desOrSelf" ptType="node node" st="7 1" cnt="1 0"/>')
    // what PowerPoint laid this definition out as, for five items
    const d = draw('targetList', ['Research', 'Design', 'Build', 'Test', 'Launch'], STD.cx, STD.cy)
    expect(d.map((s) => s.prst)).toEqual(Array(5).fill(['pie', 'rect', 'rect']).flat())
    near(box(d[0]!), [0, 270938, 4876800, 4876790], 40)
    near(box(d[4]!), [2438400, 1148758, 5689600, 3877056], 40)
    near(box(d[12]!), [1999488, 3782230, 877824, 877824], 40)
    expect(d[0]!.xml).toContain(
      '<a:gd name="adj1" fmla="val 5400000"/><a:gd name="adj2" fmla="val 16200000"/>',
    )
    expect(d.filter((s) => s.size).map((s) => s.size)).toEqual(Array(5).fill(40))
    // the eighth item and those after it are kept in the data and not drawn
    const nine = [...THREE, 'Four', 'Five', 'Six', 'Seven', 'Eight', 'Nine']
    expect(draw('targetList', nine, STD.cx, STD.cy)).toHaveLength(21)
    expect(readDgmItems(buildDgmDataXml(nine, { layout: 'targetList' }))).toHaveLength(9)
  })

  it('Basic Target is rings on one middle, the first item innermost, a bent line to each name', () => {
    const xml = buildDgmLayoutXml('basicTarget')
    expect(xml.indexOf('name="ring7"')).toBeLessThan(xml.indexOf('name="ring1"'))
    expect(xml).toContain('<dgm:layoutNode name="slant3" styleLbl="parChTrans1D2">')
    // what PowerPoint laid this definition out as, for three items
    const d = draw('basicTarget', THREE, STD.cx, STD.cy)
    expect(d.map((s) => s.prst)).toEqual([
      'ellipse',
      'ellipse',
      'ellipse',
      ...Array(3).fill(['rect', 'line', 'line']).flat(),
    ])
    near(box(d[0]!), [677333, 1354666, 4064000, 4064000], 2)
    near(box(d[2]!), [2302933, 2980266, 812800, 812800], 2)
    near(box(d[3]!), [5418666, 0, 2032000, 1185333], 2)
    near(box(d[8]!), [3284050, 1778027, 1626616, 2183397], 40)
    // the line PowerPoint draws from bottom left to top right is this app's line turned over
    expect(d[8]!.xml).toContain('<a:xfrm flipV="1">')
    expect(d[7]!.xml).toContain('<a:xfrm><a:off')
    expect(d[3]!.words).toEqual(['One'])
    expect(d[3]!.size).toBe(53)
  })

  it.each(['targetList', 'basicTarget'] as const)(
    "%s gives an item's id to the shape that holds its text",
    (layout) => {
      // PowerPoint asks to repair a file whose drawing has a point's id on a shape without text
      const data = buildDgmDataXml(THREE, { layout })
      const points = new Set([...data.matchAll(/<dgm:pt modelId="([^"]+)"/g)].map((m) => m[1]))
      const shapes = [
        ...buildDgmDrawingXml(layout, data, STD.cx, STD.cy).matchAll(
          /<dsp:sp modelId="([^"]*)">([\s\S]*?)<\/dsp:sp>/g,
        ),
      ]
      const named = shapes.filter((m) => points.has(m[1]!))
      expect(named).toHaveLength(3)
      expect(named.every((m) => m[2]!.includes('<dsp:txBody>'))).toBe(true)
      expect(new Set(shapes.map((m) => m[1])).size).toBe(shapes.length)
    },
  )

  it('Hierarchy List columns are trees, so one scale holds for all of them', () => {
    const xml = buildDgmLayoutXml('hierarchyList')
    expect(xml).toContain(
      '<dgm:alg type="hierRoot"><dgm:param type="hierAlign" val="tR"/></dgm:alg>',
    )
    expect(xml).toContain('<dgm:forEach name="twigs" axis="ch" ptType="parTrans">')
    // PowerPoint swaps in its default layout when a definition names a node twice
    expect(xml.match(/<dgm:layoutNode name="twig"/g)).toHaveLength(1)
    expect(xml).toContain('<dgm:param type="endPts" val="midL"/>')
    expect(xml).toContain('<dgm:param type="endPts" val="midR"/>')
    expect(xml).toContain(
      '<dgm:param type="srcNode" val="stem"/><dgm:param type="dstNode" val="leaf"/>',
    )
    // in a wide frame every head is one size, whatever is under it
    const heads = draw('hierarchyList', UNEVEN, WIDE.cx, WIDE.cy).filter((s) =>
      ['Plan', 'Build', 'Ship'].includes(s.words[0]!),
    )
    expect(new Set(heads.map((s) => `${s.cx}x${s.cy}`)).size).toBe(1)
    near([heads[0]!.cy], [WIDE.cy / (0.5 + 3 * 0.625) / 2], 2)
    // what PowerPoint laid this definition out as, in that frame
    near(box(heads[0]!), [3160383, 60, 1154980, 577490], 100)
    near(box(heads[2]!), [6047835, 60, 1154980, 577490], 100)
  })

  it('Organization Chart makes a line for every item under another, without arrowheads', () => {
    const xml = buildDgmLayoutXml('organizationChart')
    expect(xml).toContain(
      '<dgm:forEach name="links" axis="precedSib" ptType="parTrans" st="-1" cnt="1">',
    )
    expect(xml).toContain(
      '<dgm:param type="begSty" val="noArr"/><dgm:param type="endSty" val="noArr"/>',
    )
    const d = draw('organizationChart', UNEVEN, WIDE.cx, WIDE.cy)
    expect(d.filter((s) => s.prst === 'rect')).toHaveLength(9)
    // what PowerPoint laid this definition out as, in the frame of its own capture
    const small = draw(
      'organizationChart',
      [{ text: 'One', children: [{ text: 'A' }, { text: 'B' }] }, 'Two', 'Three'],
      779381,
      1477328,
    ).filter((s) => s.prst === 'rect')
    near(box(small[0]!), [117320, 621588, 193513, 96756], 260)
    near(box(small[1]!), [244, 758982, 193513, 96756], 260)
    near(box(small[4]!), [585622, 621588, 193513, 96756], 260)
    expect(small.map((s) => s.size)).toEqual([6, 6, 6, 6, 6])
  })

  /** The points of a connector, in the frame */
  const points = (d: Drawn): number[][] =>
    [...d.xml.matchAll(/<a:pt x="(-?\d+)" y="(-?\d+)"\/>/g)].map((m) => [
      d.x + +m[1]!,
      d.y + +m[2]!,
    ])

  it('Organization Chart draws one bent line for each item under another, as PowerPoint does', () => {
    // the chart and frame of a capture: PowerPoint's lines from Lead to Sales and to Ops
    const d = draw(
      'organizationChart',
      [
        {
          text: 'Lead',
          children: [
            { text: 'Sales', children: [{ text: 'East' }, { text: 'West' }] },
            { text: 'Ops' },
            { text: 'Legal' },
          ],
        },
      ],
      10363200,
      3657600,
    )
    const lines = d.filter((s) => s.prst === 'path')
    expect(lines).toHaveLength(5)
    expect(d.filter((s) => s.prst === 'line')).toHaveLength(0)
    for (const l of lines) {
      expect(l.xml).toContain('<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/>')
      expect(l.xml).toContain('<a:noFill/><a:ln w="12700">')
      expect(l.words).toEqual([])
    }
    const bent = lines.filter((l) => points(l).length === 4)
    expect(bent).toHaveLength(4)
    const toSales = bent.find((l) => l.cx > 2000000 && points(l)[3]![0]! < points(l)[0]![0]!)!
    near(
      points(toSales).flat(),
      [5757142, 953595, 5757142, 1153369, 3454974, 1153369, 3454974, 1353144],
      4000,
    )
    // the one straight down has the box PowerPoint gives a straight connector
    const straight = lines.find((l) => points(l).length === 2)!
    expect(straight.cx).toBe(91440)
    near(box(straight), [5711422, 953595, 91440, 399549], 4000)
    expect(points(straight)[0]![0]).toBe(straight.x + 45720)
  })

  it('the bent lines are mirrored right to left, and stay lines when converted to shapes', async () => {
    const opened = await openPptx(await createBlankPptx())
    const added = addDiagram(opened, 0, {
      layout: 'organizationChart',
      items: [{ text: 'Lead', children: [{ text: 'Sales' }, { text: 'Ops' }, { text: 'Legal' }] }],
      offset: WIDE,
    })!
    const drawing = (): string =>
      opened.archive.readText(
        [...opened.archive.entries.keys()].find((p) => /drawing\d+\.xml$/.test(p))!,
      )!
    const bentAt = (xml: string): string[] =>
      [
        ...xml.matchAll(
          /<a:xfrm([^>]*)><a:off x="(-?\d+)"[^>]*\/><a:ext cx="(\d+)"[^>]*\/><\/a:xfrm><a:custGeom>/g,
        ),
      ]
        .filter((m) => Number(m[3]) > 91440)
        .map((m) => `${m[2]}${m[1]}`)
    const before = bentAt(drawing())
    expect(before).toHaveLength(2)
    expect(setDiagramRightToLeft(opened, 0, added.elementId, true)).not.toBeNull()
    // the line that went to the left now goes to the right: the other's place, turned over
    expect(bentAt(drawing()).sort()).toEqual(before.map((at) => `${at} flipH="1"`).sort())
    expect(await validatePptxParts(Buffer.from(await savePptx(opened)))).toEqual([])
    const frame = opened.deck.slides[0]!.elements.find((e) => e.type === 'passthrough')!
    expect(convertDiagramToShapes(opened, 0, frame.id)).not.toBeNull()
    const bytes = Buffer.from(await savePptx(opened))
    expect(await validatePptxParts(bytes)).toEqual([])
    const slide = (await openPptx(bytes)).archive.readText('ppt/slides/slide1.xml')!
    expect(slide.match(/<a:custGeom>/g)).toHaveLength(3)
  })

  it('Hierarchy List draws one line to each item under an item: down, then across to it', () => {
    const d = draw(
      'hierarchyList',
      [{ text: 'Plan', children: [{ text: 'Scope' }, { text: 'Budget' }] }, 'Build'],
      WIDE.cx,
      WIDE.cy,
    )
    const lines = d.filter((s) => s.prst === 'path')
    expect(lines).toHaveLength(2)
    expect(d.filter((s) => s.prst === 'line')).toHaveLength(0)
    const [head, scope, budget] = ['Plan', 'Scope', 'Budget'].map((word) =>
      d.find((s) => s.words[0] === word)!,
    )
    for (const [i, leaf] of [scope!, budget!].entries()) {
      const pts = points(lines[i]!)
      expect(pts).toHaveLength(3)
      near(pts[0]!, [head!.x + head!.cx / 10, head!.y + head!.cy], 2)
      near(pts[1]!, [head!.x + head!.cx / 10, leaf.y + leaf.cy / 2], 2)
      near(pts[2]!, [leaf.x, leaf.y + leaf.cy / 2], 2)
    }
  })
})
