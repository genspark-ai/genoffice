import { describe, expect, it } from 'vitest'
import { validatePptx as validatePptxParts } from '../../../tools/ooxml-validate/validate-pptx.mjs'
import { dgmLayoutBoxes } from '../src/dgm-layouts'
import {
  addDiagram,
  buildDgmDataXml,
  buildDgmDrawingXml,
  buildDgmLayoutXml,
  createBlankPptx,
  diagramLook,
  openPptx,
  ownDgmLayout,
  readDgmItems,
  savePptx,
  setDiagramFormat,
  setDiagramItems,
  type DgmLayoutKey,
  type PassthroughElement,
  type SmartArtItem,
} from '../src/index'

const WIDE = { x: 914400, y: 2057400, cx: 10363200, cy: 2743200 }
const THREE = ['One', 'Two', 'Three']
const NESTED: SmartArtItem[] = [
  { text: 'One', children: [{ text: 'A' }, { text: 'B' }] },
  'Two',
  'Three',
]
const MORE: DgmLayoutKey[] = [
  'verticalBlockList',
  'horizontalBulletList',
  'chevronList',
  'verticalChevronList',
  'continuousBlockProcess',
  'pyramidList',
]

interface Drawn {
  prst: string
  x: number
  y: number
  cx: number
  cy: number
  rot: number
  text?: { x: number; y: number; cx: number; cy: number }
  size?: number
  words: string[]
  id: string
  xml: string
}

function draw(layout: DgmLayoutKey, items: SmartArtItem[], cx: number, cy: number): Drawn[] {
  const xml = buildDgmDrawingXml(layout, buildDgmDataXml(items, { layout }), cx, cy)
  return [...xml.matchAll(/<dsp:sp modelId="([^"]*)">[\s\S]*?<\/dsp:sp>/g)].map(([sp, id]) => {
    const at =
      /<a:xfrm(?: rot="(-?\d+)")?><a:off x="(-?\d+)" y="(-?\d+)"\/><a:ext cx="(\d+)" cy="(\d+)"/.exec(
        sp,
      )!
    const tx =
      /<dsp:txXfrm[^>]*><a:off x="(-?\d+)" y="(-?\d+)"\/><a:ext cx="(\d+)" cy="(\d+)"/.exec(sp)
    const sz = / sz="(\d+)"/.exec(sp)
    return {
      prst: /prst="(\w+)"/.exec(sp)![1]!,
      rot: Number(at[1] ?? 0) / 60000,
      x: +at[2]!,
      y: +at[3]!,
      cx: +at[4]!,
      cy: +at[5]!,
      ...(tx ? { text: { x: +tx[1]!, y: +tx[2]!, cx: +tx[3]!, cy: +tx[4]! } } : {}),
      ...(sz ? { size: +sz[1]! / 100 } : {}),
      words: [...sp.matchAll(/<a:t>([^<]*)<\/a:t>/g)].map((m) => m[1]!),
      id: id!,
      xml: sp,
    }
  })
}

const of = (shapes: Drawn[], prst: string): Drawn[] => shapes.filter((s) => s.prst === prst)

async function deck(layout: DgmLayoutKey, items: SmartArtItem[] = THREE) {
  const opened = await openPptx(await createBlankPptx())
  const r = addDiagram(opened, 0, { layout, items, offset: WIDE })!
  expect(r).not.toBeNull()
  const frame = () =>
    opened.deck.slides[0]!.elements.find(
      (e) => e.type === 'passthrough' && e.kind === 'smartart',
    ) as PassthroughElement
  return { opened, id: r.elementId, frame }
}

describe('the second set of layouts written as real diagrams', () => {
  it.each(MORE)('%s is a definition of this app with no name used twice', (layout) => {
    const xml = buildDgmLayoutXml(layout)
    expect(ownDgmLayout(xml)).toBe(layout)
    // a definition PowerPoint does not accept is replaced by its default layout without a word
    const names = [...xml.matchAll(/<dgm:(?:layoutNode|forEach|choose|if|else) name="([^"]+)"/g)]
    expect(new Set(names.map((m) => m[1])).size).toBe(names.length)
    for (const m of xml.matchAll(/for(?:Name)?="[^"]*" forName="([^"]+)"|refForName="([^"]+)"/g)) {
      expect(xml, m[0]).toContain(`<dgm:layoutNode name="${m[1] ?? m[2]}"`)
    }
  })

  it.each(MORE)(
    '%s is written, read back and valid, flat and with items under items',
    async (layout) => {
      for (const items of [THREE, NESTED]) {
        const { opened, frame } = await deck(layout, items)
        expect(frame().diagram?.layout).toBe(layout)
        expect(readDgmItems(opened.archive.readText('ppt/diagrams/data1.xml')!)).toEqual(
          items.map((it) => (typeof it === 'string' ? { text: it } : it)),
        )
        expect(await validatePptxParts(Buffer.from(await savePptx(opened)))).toEqual([])
        const ids = draw(layout, items, WIDE.cx, WIDE.cy).map((s) => s.id)
        expect(new Set(ids).size).toBe(ids.length)
      }
    },
  )

  it.each(MORE)('%s has a preview and a drawing for one item and for eight', (layout) => {
    expect(dgmLayoutBoxes(layout, 3, 4800000, 3000000).length).toBeGreaterThanOrEqual(3)
    for (const items of [['Alone'], 'abcdefgh'.split('')]) {
      for (const s of draw(layout, items, 6096000, 6096000)) {
        expect([s.x, s.y, s.cx, s.cy].every(Number.isFinite), s.xml.slice(0, 160)).toBe(true)
        expect(s.cx >= 0 && s.cy >= 0).toBe(true)
      }
    }
  })
})

// PowerPoint's own layouts, measured in the drawings it saved for a text box of One, Two,
// Three converted in place (frame 726674 x 923330). Its rows and columns come out about a thousandth short of the
// share these definitions state, so a place is held to 0.3% of the frame.
describe('in the frames PowerPoint was measured in, the second set is where its layouts put theirs', () => {
  const W = 726674
  const H = 923330
  const TOLERANCE = 0.003 * H
  const at = (s: Drawn): number[] => [s.x, s.y, s.cx, s.cy]
  const same = (ours: number[][], theirs: number[][]): void => {
    expect(ours).toHaveLength(theirs.length)
    ours.forEach((box, i) =>
      box.forEach((v, k) =>
        expect(
          Math.abs(v - theirs[i]![k]!),
          `shape ${i}: ${box} against ${theirs[i]}`,
        ).toBeLessThan(TOLERANCE),
      ),
    )
  }

  it('Vertical Block List: three blocks 0.36 of the frame wide in its middle, at 6 pt', () => {
    const shapes = draw('verticalBlockList', THREE, W, H)
    same(shapes.map(at), [
      [232535, 450, 261602, 297557],
      [232535, 312886, 261602, 297557],
      [232535, 625321, 261602, 297557],
    ])
    expect(shapes.map((s) => s.size)).toEqual([6, 6, 6])
    same([Object.values(shapes[0]!.text!)], [[245305, 13220, 236062, 272017]])
  })

  it('Horizontal Bullet List: three headings at 5 pt, each over a box', () => {
    const shapes = draw('horizontalBulletList', THREE, W, H)
    same(shapes.map(at), [
      [935, 307626, 220976, 88476],
      [935, 396103, 220976, 219600],
      [252848, 307626, 220976, 88476],
      [252848, 396103, 220976, 219600],
      [504761, 307626, 220976, 88476],
      [504761, 396103, 220976, 219600],
    ])
    expect(shapes.map((s) => s.size)).toEqual([5, undefined, 5, undefined, 5, undefined])
  })

  it('Vertical Chevron List: chevrons turned to point down that lap, a box beside each', () => {
    const shapes = draw('verticalChevronList', THREE, W, H)
    same(shapes.map(at), [
      [-49433, 49717, 329558, 230690],
      [230690, 284, 495983, 214212],
      [-49433, 346319, 329558, 230690],
      [230690, 296885, 495983, 214212],
      [-49433, 642921, 329558, 230690],
      [230690, 593487, 495983, 214212],
    ])
    expect(of(shapes, 'chevron').map((s) => s.rot)).toEqual([90, 90, 90])
    expect(of(shapes, 'chevron').map((s) => s.size)).toEqual([6, 6, 6])
    // the text stays upright, between the notch and the point
    expect(shapes[0]!.xml).toContain('<dsp:txXfrm rot="-5400000">')
    same([Object.values(shapes[0]!.text!)], [[1, 115628, 230690, 98868]])
  })

  it('Continuous Block Process: three blocks on an arrow as high as the frame, at 5 pt', () => {
    const shapes = draw('continuousBlockProcess', THREE, W, H)
    same(shapes.map(at), [
      [54500, 0, 617672, 923330],
      [24624, 276999, 218002, 369332],
      [254335, 276999, 218002, 369332],
      [484047, 276999, 218002, 369332],
    ])
    expect(shapes.map((s) => s.prst)).toEqual(['rightArrow', 'roundRect', 'roundRect', 'roundRect'])
    expect(shapes.slice(1).map((s) => s.size)).toEqual([5, 5, 5])
  })

  it('Pyramid List: a triangle and three boxes from its middle line to the right side, at 9 pt', () => {
    const shapes = draw('pyramidList', THREE, W, H)
    same(shapes.map(at), [
      [0, 0, 631890, 923330],
      [315945, 92828, 410728, 218569],
      [315945, 338719, 410728, 218569],
      [315945, 584610, 410728, 218569],
    ])
    expect(shapes.slice(1).map((s) => s.size)).toEqual([9, 9, 9])
  })
})

// What PowerPoint 16.108.1 wrote back for decks written with these definitions: the places it
// gave their shapes, held here to 0.15% of the frame, and the sizes it gave their text.
describe('where PowerPoint was seen to lay these definitions out', () => {
  const at = (s: Drawn): number[] => [s.x, s.y, s.cx, s.cy]
  const same = (ours: number[][], theirs: number[][], frame: { cx: number; cy: number }): void => {
    expect(ours).toHaveLength(theirs.length)
    ours.forEach((box, i) =>
      box.forEach((v, k) =>
        expect(
          Math.abs(v - theirs[i]![k]!) / (k % 2 ? frame.cy : frame.cx),
          `shape ${i}: ${box} against ${theirs[i]}`,
        ).toBeLessThan(0.0015),
      ),
    )
  }
  const SQUARE = { cx: 6096000, cy: 6096000 }
  const TALL = { cx: 3657600, cy: 5943600 }
  const SMALL = { cx: 726674, cy: 923330 }
  const ALL: SmartArtItem[] = [
    { text: 'Plan', children: [{ text: 'Scope' }, { text: 'Budget' }] },
    { text: 'Build', children: [{ text: 'Prototype' }] },
    { text: 'Ship', children: [{ text: 'Beta' }, { text: 'Launch' }, { text: 'Review' }] },
  ]

  it('Vertical Block List: an item with items under it has its block at the left and a list beside it', () => {
    const shapes = draw('verticalBlockList', ALL, SQUARE.cx, SQUARE.cy)
    same(
      shapes.map(at),
      [
        [0, 2976, 2194560, 1964531],
        [2194559, 199429, 3901440, 1571625],
        [0, 2065734, 2194560, 1964531],
        [2194559, 2262187, 3901440, 1571625],
        [0, 4128492, 2194560, 1964531],
        [2194559, 4324945, 3901440, 1571625],
      ],
      SQUARE,
    )
    expect(shapes.map((s) => s.prst)).toEqual([
      'roundRect',
      'rect',
      'roundRect',
      'rect',
      'roundRect',
      'rect',
    ])
    expect(shapes[1]!.words).toEqual(['Scope', 'Budget'])
    expect(shapes[1]!.xml).toContain('<a:buChar char="\u2022"/>')
    // PowerPoint kerns the text and came to 58 pt for the blocks
    expect(shapes[0]!.size).toBe(59)
    expect(of(shapes, 'rect').map((s) => s.size)).toEqual([27, 27, 27])
    // an item with nothing under it keeps its block in the middle
    const mixed = draw('verticalBlockList', NESTED, WIDE.cx, WIDE.cy)
    expect(mixed.map((s) => s.prst)).toEqual(['roundRect', 'rect', 'roundRect', 'roundRect'])
    expect(mixed[2]!.x + mixed[2]!.cx / 2).toBeCloseTo(WIDE.cx / 2, -1)
  })

  it('Horizontal Bullet List: a column taller than the frame is as tall as the frame and no narrower', () => {
    const shapes = draw('horizontalBulletList', NESTED, WIDE.cx, WIDE.cy)
    same(
      shapes.map(at),
      [
        [3238, 0, 3157537, 783759],
        [3238, 783759, 3157537, 1959440],
        [3602831, 0, 3157537, 783759],
        [3602831, 783759, 3157537, 1959440],
        [7202424, 0, 3157537, 783759],
        [7202424, 783759, 3157537, 1959440],
      ],
      WIDE,
    )
    expect(shapes.map((s) => s.words)).toEqual([['One'], ['A', 'B'], ['Two'], [], ['Three'], []])
    const short = draw('horizontalBulletList', THREE, WIDE.cx, 914400)
    same(
      [at(short[0]!), at(short[1]!)],
      [
        [3238, 0, 3157537, 261253],
        [3238, 261253, 3157537, 653146],
      ],
      {
        cx: WIDE.cx,
        cy: 914400,
      },
    )
    expect(short[0]!.size).toBe(14)
    expect(draw('horizontalBulletList', THREE, WIDE.cx, WIDE.cy)[0]!.size).toBe(44)
  })

  it('Chevron List: a chevron is two and a half times as long as high, or as long as the frame', () => {
    const wide = draw('chevronList', THREE, WIDE.cx, WIDE.cy)
    same(
      wide.map(at),
      [
        [4136826, 857, 2089546, 835818],
        [4136826, 953690, 2089546, 835818],
        [4136826, 1906524, 2089546, 835818],
      ],
      WIDE,
    )
    // two and a half times the frame's height is more than its width
    same(
      draw('chevronList', THREE, SMALL.cx, SMALL.cy).map(at),
      [
        [406, 288, 725860, 281327],
        [406, 321001, 725860, 281327],
        [406, 641714, 725860, 281327],
      ],
      SMALL,
    )
    expect(draw('chevronList', THREE, SMALL.cx, SMALL.cy).map((s) => s.size)).toEqual([14, 14, 14])
    const tall = draw('chevronList', THREE, TALL.cx, TALL.cy)
    expect(tall[0]!.x).toBe(0)
    expect(tall[0]!.cx).toBe(TALL.cx)
  })

  it('Chevron List: what is under an item is listed in its chevron', () => {
    const shapes = draw('chevronList', NESTED, WIDE.cx, WIDE.cy)
    expect(shapes.map((s) => s.words)).toEqual([['One', 'A', 'B'], ['Two'], ['Three']])
    expect(buildDgmLayoutXml('chevronList').match(/<dgm:layoutNode name="lead"/g)).toHaveLength(1)
  })

  it('Vertical Chevron List: five chevrons lap and the boxes beside them reach the right side', () => {
    const shapes = draw('verticalChevronList', ['a', 'b', 'c', 'd', 'e'], WIDE.cx, WIDE.cy)
    const boxes = of(shapes, 'rect')
    expect(boxes).toHaveLength(5)
    for (const b of boxes) expect(b.x + b.cx).toBe(WIDE.cx)
    const chevrons = of(shapes, 'chevron')
    expect((chevrons[1]!.y - chevrons[0]!.y) / chevrons[0]!.cx).toBeCloseTo(0.9, 3)
    expect(draw('verticalChevronList', NESTED, WIDE.cx, WIDE.cy).map((s) => s.words)).toEqual([
      ['One'],
      ['A', 'B'],
      ['Two'],
      [],
      ['Three'],
      [],
    ])
  })

  it('Continuous Block Process: more blocks than fit at 0.3 of the frame share its width', () => {
    const five = of(
      draw('continuousBlockProcess', 'abcde'.split(''), WIDE.cx, WIDE.cy),
      'roundRect',
    )
    expect(five[0]!.x).toBe(0)
    expect(five[4]!.x + five[4]!.cx).toBeCloseTo(WIDE.cx, -1)
    const one = of(draw('continuousBlockProcess', ['One'], WIDE.cx, WIDE.cy), 'roundRect')
    same([at(one[0]!)], [[3627120, 822960, 3108960, 1097280]], WIDE)
  })

  it("Pyramid List: in a tall frame the boxes keep to the right of the triangle's middle line", () => {
    const shapes = draw('pyramidList', THREE, TALL.cx, TALL.cy)
    same(
      shapes.map(at),
      [
        [0, 0, 3180648, 5943600],
        [1590324, 597552, 2067275, 1406961],
        [1590324, 2180384, 2067275, 1406961],
        [1590324, 3763215, 2067275, 1406961],
      ],
      TALL,
    )
  })
})

describe('editing a diagram of the second set', () => {
  it('its items are replaced and its drawing follows', async () => {
    const { opened, id, frame } = await deck('verticalBlockList')
    expect(setDiagramItems(opened, 0, id, NESTED)).not.toBeNull()
    expect(frame().diagram?.items).toEqual([
      { text: 'One', children: [{ text: 'A' }, { text: 'B' }] },
      { text: 'Two' },
      { text: 'Three' },
    ])
    expect(opened.archive.readText('ppt/diagrams/drawing1.xml')!.match(/<dsp:sp /g)).toHaveLength(4)
    expect(await validatePptxParts(Buffer.from(await savePptx(opened)))).toEqual([])
  })

  it.each([
    ['horizontalBulletList', 'alignNode1', 'rect', 3],
    ['pyramidList', 'fgAcc1', 'roundRect', 3],
    ['verticalChevronList', 'alignNode1', 'chevron', 3],
    ['chevronList', 'node1', 'chevron', 3],
  ] as const)(
    '%s: a fill and outline pick goes to the label of its nodes (%s)',
    async (layout, label, prst, count) => {
      const { opened, id, frame } = await deck(layout)
      expect(
        setDiagramFormat(opened, 0, id, {
          fill: '#1F7A4D',
          lineColor: '#0B3D26',
          text: { bold: true },
        }),
      ).toBe(true)
      const colors = opened.archive.readText('ppt/diagrams/colors1.xml')!
      expect(colors).toContain(
        `name="${label}"><dgm:fillClrLst meth="repeat"><a:srgbClr val="1F7A4D"/></dgm:fillClrLst><dgm:linClrLst meth="repeat"><a:srgbClr val="0B3D26"/>`,
      )
      expect(colors.match(/1F7A4D/g)).toHaveLength(1)
      const drawing = opened.archive.readText('ppt/diagrams/drawing1.xml')!
      const picked = [...drawing.matchAll(/<dsp:sp [\s\S]*?<\/dsp:sp>/g)].filter(([sp]) =>
        sp.includes('<a:solidFill><a:srgbClr val="1F7A4D"/></a:solidFill><a:ln'),
      )
      expect(picked).toHaveLength(count)
      for (const [sp] of picked) expect(sp).toContain(`prst="${prst}"`)
      expect(drawing.match(/<a:rPr b="1" sz="\d+"\/>/g)).toHaveLength(3)
      expect(diagramLook(frame()).fill?.toUpperCase()).toContain('1F7A4D')
      expect(await validatePptxParts(Buffer.from(await savePptx(opened)))).toEqual([])
    },
  )
})
