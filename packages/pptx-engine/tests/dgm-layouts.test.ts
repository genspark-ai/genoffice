import { describe, expect, it } from 'vitest'
import { validatePptx as validatePptxParts } from '../../../tools/ooxml-validate/validate-pptx.mjs'
import { dgmLayoutBoxes } from '../src/dgm-layouts'
import {
  addDiagram,
  buildDgmDataXml,
  buildDgmDrawingXml,
  buildDgmLayoutXml,
  createBlankPptx,
  dgmLayoutId,
  diagramLook,
  openPptx,
  ownDgmLayout,
  ownDgmLayoutVersion,
  readDgmItems,
  realDiagramLayout,
  savePptx,
  setDiagramFormat,
  setDiagramItems,
  type DgmLayoutKey,
  type OpenedPptx,
  type PassthroughElement,
  type SmartArtItem,
  type TextElement,
} from '../src/index'

const WIDE = { x: 914400, y: 2057400, cx: 10363200, cy: 2743200 }
const THREE = ['One', 'Two', 'Three']
const FIVE = ['One', 'Two', 'Three', 'Four', 'Five']
const NEW: DgmLayoutKey[] = [
  'verticalBulletList',
  'basicCycle',
  'basicMatrix',
  'basicVenn',
  'basicPyramid',
]
const NODE: Partial<Record<DgmLayoutKey, string>> = {
  basicCycle: 'ellipse',
  basicVenn: 'ellipse',
  basicPyramid: 'trapezoid',
}

interface Drawn {
  prst: string
  x: number
  y: number
  cx: number
  cy: number
  rot: number
  text?: { x: number; y: number; cx: number; cy: number }
  sizes: number[]
  words: string[]
  xml: string
}

function draw(layout: DgmLayoutKey, items: SmartArtItem[], cx: number, cy: number): Drawn[] {
  const xml = buildDgmDrawingXml(layout, buildDgmDataXml(items, { layout }), cx, cy)
  return [...xml.matchAll(/<dsp:sp [\s\S]*?<\/dsp:sp>/g)].map(([sp]) => {
    const at =
      /<a:xfrm(?: rot="(\d+)")?><a:off x="(-?\d+)" y="(-?\d+)"\/><a:ext cx="(\d+)" cy="(\d+)"/.exec(
        sp,
      )!
    const tx = /<dsp:txXfrm><a:off x="(-?\d+)" y="(-?\d+)"\/><a:ext cx="(\d+)" cy="(\d+)"/.exec(sp)
    return {
      prst: /prst="(\w+)"/.exec(sp)![1]!,
      rot: Number(at[1] ?? 0) / 60000,
      x: +at[2]!,
      y: +at[3]!,
      cx: +at[4]!,
      cy: +at[5]!,
      ...(tx ? { text: { x: +tx[1]!, y: +tx[2]!, cx: +tx[3]!, cy: +tx[4]! } } : {}),
      sizes: [...sp.matchAll(/ sz="(\d+)"/g)].map((m) => +m[1]! / 100),
      words: [...sp.matchAll(/<a:t>([^<]*)<\/a:t>/g)].map((m) => m[1]!),
      xml: sp,
    }
  })
}

const near = (ours: number, theirs: number, tolerance: number) =>
  expect(Math.abs(ours - theirs), `${ours} against ${theirs}`).toBeLessThanOrEqual(tolerance)

const frame = (o: OpenedPptx) =>
  o.deck.slides[0]!.elements.find(
    (e) => e.type === 'passthrough' && e.kind === 'smartart',
  ) as PassthroughElement

async function deck(layout: DgmLayoutKey, items: SmartArtItem[] = THREE) {
  const opened = await openPptx(await createBlankPptx())
  const r = addDiagram(opened, 0, { layout, items, offset: WIDE })!
  expect(r).not.toBeNull()
  return { opened, id: r.elementId }
}

describe('the layouts written as real diagrams', () => {
  it('each shape-group layout names the diagram it is, and no other name is one', () => {
    expect(
      ['list', 'process', 'cycle', 'matrix', 'venn', 'pyramid', 'hierarchy', 'spiral'].map(
        realDiagramLayout,
      ),
    ).toEqual([
      'verticalBulletList',
      'basicProcess',
      'basicCycle',
      'basicMatrix',
      'basicVenn',
      'basicPyramid',
      'organizationChart',
      null,
    ])
  })

  it.each(NEW)('%s is a definition of our own, under our own id and no version', (layout) => {
    const xml = buildDgmLayoutXml(layout)
    expect(xml).toContain(`uniqueId="urn:genoffice/officeart/layout/${layout}"`)
    expect(xml).not.toContain('microsoft')
    expect(ownDgmLayout(xml)).toBe(layout)
    expect(ownDgmLayout(xml.replace(`${layout}"`, `${layout}#4"`))).toBe(layout)
    expect(dgmLayoutId(layout)).toBe(`urn:genoffice/officeart/layout/${layout}`)
    // only Basic Process has an older definition to be told from
    expect(ownDgmLayoutVersion(xml)).toBe(2)
  })

  it('the definitions say what each layout is made of', () => {
    const list = buildDgmLayoutXml('verticalBulletList')
    expect(list).toContain('<dgm:alg type="lin"><dgm:param type="linDir" val="fromT"/>')
    expect(list).toContain(
      '<dgm:constr type="h" for="ch" forName="item" refType="primFontSz" refFor="ch" refForName="item" fact="0.67"/>',
    )
    expect(list).toContain('<dgm:layoutNode name="detail" styleLbl="revTx">')
    expect(list).toContain(
      '<dgm:constr type="primFontSz" for="ch" forName="detail" refType="primFontSz" refFor="ch" refForName="item" op="equ" fact="0.78"/>',
    )
    const cycle = buildDgmLayoutXml('basicCycle')
    expect(cycle).toContain('<dgm:alg type="cycle"><dgm:param type="stAng" val="0"/>')
    expect(cycle).toContain(
      '<dgm:constr type="sibSp" refType="w" refFor="ch" refForName="node" fact="0.5"/>',
    )
    // the arrow after the last node goes back to the first
    expect(cycle).toContain('ptType="sibTrans" hideLastTrans="0" cnt="1"')
    const matrix = buildDgmLayoutXml('basicMatrix')
    expect(matrix).toContain('<dgm:alg type="composite"><dgm:param type="ar" val="1"/></dgm:alg>')
    expect(matrix).toContain('<dgm:layoutNode name="backdrop" styleLbl="bgShp">')
    expect(matrix.match(/<dgm:layoutNode name="quarter\d" styleLbl="node1">/g)).toHaveLength(4)
    expect(matrix).toContain(
      '<dgm:presOf axis="ch desOrSelf" ptType="node node" st="3 1" cnt="1 0"/>',
    )
  })

  it.each(NEW)('a %s validates against the schema, nested items included', async (layout) => {
    const { opened } = await deck(layout, [
      'One',
      { text: 'Two', children: [{ text: 'detail', children: [{ text: 'deeper' }] }] },
      'Three',
    ])
    expect(await validatePptxParts(Buffer.from(await savePptx(opened)))).toEqual([])
  })
})

// PowerPoint's own layouts, measured in the drawings it saved for a text box of One, Two,
// Three (and of five words) converted in place: frame 726674 x 923330, and 726674 x 1477328
describe('in the frames PowerPoint was measured in, ours is where its own layout puts it', () => {
  const W = 726674

  it('Vertical Bullet List: three full-width boxes at 11 pt, 0.08 mm a point apart', () => {
    const shapes = draw('verticalBulletList', THREE, W, 923330)
    expect(shapes.map((s) => s.prst)).toEqual(['roundRect', 'roundRect', 'roundRect'])
    expect(shapes.map((s) => s.sizes)).toEqual([[11], [11], [11]])
    for (const [i, s] of shapes.entries()) {
      expect([s.x, s.cx]).toEqual([0, W])
      // PowerPoint's box is 263835 high; ours is a little higher, so one line always has room
      near(s.cy, 263835, 1500)
      near(s.y, 34232 + i * 295515, 2500)
      expect(s.xml).toContain('lIns="41910" tIns="41910" rIns="41910" bIns="41910" anchor="ctr"')
      expect(s.xml).toContain('<a:pPr algn="l">')
    }
    expect(shapes[1]!.y - shapes[0]!.y - shapes[0]!.cy).toBe(31680)
    near(shapes[0]!.text!.x, 12879, 100)
  })

  it('Basic Cycle: three circles and three arrows, within a quarter of a percent', () => {
    const shapes = draw('basicCycle', THREE, W, 923330)
    expect(shapes.map((s) => s.prst)).toEqual([
      'ellipse',
      'rightArrow',
      'ellipse',
      'rightArrow',
      'ellipse',
      'rightArrow',
    ])
    const theirs = [
      [218215, 127702, 290243, 290243, 0],
      [432615, 410791, 77308, 97957, 60],
      [436269, 505383, 290243, 290243, 0],
      [326870, 601526, 77308, 97957, 180],
      [160, 505383, 290243, 290243, 0],
      [214561, 414581, 77308, 97957, 300],
    ]
    for (const [i, s] of shapes.entries()) {
      const [x, y, cx, cy, rot] = theirs[i]!
      near(s.x, x!, 700)
      near(s.y, y!, 700)
      near(s.cx, cx!, 700)
      near(s.cy, cy!, 700)
      expect(s.rot).toBeCloseTo(rot!, 6)
    }
    expect(shapes[0]!.sizes).toEqual([6])
    // the text has the square inside the circle
    near(shapes[0]!.text!.cx, 205233, 400)
    expect(shapes[0]!.xml).toContain('lIns="7620"')
    expect(shapes[1]!.xml).toContain('<a:gd name="adj1" fmla="val 60000"/>')
  })

  // what PowerPoint laid out from our own definition in a frame 10363200 x 2743200
  it('Basic Cycle: ours is within a thousandth of the frame of what PowerPoint draws from it', () => {
    const theirs = [
      [4585766, 571, 1191666, 1191666],
      [5466048, 1162730, 317242, 402187],
      [5480884, 1550961, 1191666, 1191666],
      [5031957, 1945701, 317242, 402187],
      [3690648, 1550961, 1191666, 1191666],
      [4570930, 1178281, 317242, 402187],
    ]
    for (const [i, s] of draw('basicCycle', THREE, WIDE.cx, WIDE.cy).entries()) {
      for (const [k, v] of [s.x, s.y, s.cx, s.cy].entries()) near(v, theirs[i]![k]!, 2743)
    }
  })

  it('Basic Cycle: five circles and five arrows', () => {
    const shapes = draw('basicCycle', FIVE, W, 1477328)
    const circles = shapes.filter((s) => s.prst === 'ellipse')
    const arrows = shapes.filter((s) => s.prst === 'rightArrow')
    const theirs = [
      [257422, 388012],
      [514755, 574975],
      [416463, 877487],
      [98382, 877487],
      [90, 574975],
    ]
    for (const [i, s] of circles.entries()) {
      near(s.x, theirs[i]![0]!, 500)
      near(s.y, theirs[i]![1]!, 500)
      near(s.cx, 211828, 500)
    }
    expect(arrows.map((s) => Math.round(s.rot))).toEqual([36, 108, 180, 252, 324])
    for (const s of arrows) {
      near(s.cx, 56313, 200)
      near(s.cy, 71492, 200)
    }
    near(arrows[0]!.x, 462557, 300)
    near(arrows[0]!.y, 550724, 300)
    // five words do not fit at more than the smallest size
    expect(circles[0]!.sizes).toEqual([5])
  })

  it('Basic Matrix: a diamond and four quarters to the EMU, the fifth item not drawn', () => {
    const theirs = (top: number) => [
      ['diamond', 0, top, 726673, 726673],
      ['roundRect', 69034, top + 69034, 283402, 283402],
      ['roundRect', 374237, top + 69034, 283402, 283402],
      ['roundRect', 69034, top + 374237, 283402, 283402],
      ['roundRect', 374237, top + 374237, 283402, 283402],
    ]
    for (const [items, h, top] of [
      [THREE, 923330, 98328],
      [FIVE, 1477328, 375327],
    ] as const) {
      const shapes = draw('basicMatrix', [...items], W, h)
      for (const [i, s] of shapes.entries()) {
        const [prst, x, y, cx, cy] = theirs(top)[i]!
        expect(s.prst).toBe(prst)
        near(s.x, x as number, 1)
        near(s.y, y as number, 1)
        near(s.cx, cx as number, 1)
        near(s.cy, cy as number, 1)
      }
      expect(shapes.flatMap((s) => s.words)).toEqual(items.slice(0, 4))
      expect(shapes[1]!.sizes).toEqual([6])
      expect(shapes[1]!.xml).toContain('lIns="22860"')
      near(shapes[1]!.text!.x, 82869, 1)
      near(shapes[1]!.text!.cx, 255732, 2)
    }
    // three items leave the fourth quarter empty: a shape without text
    const empty = draw('basicMatrix', THREE, W, 923330)[4]!
    expect(empty.xml).not.toContain('<dsp:txBody>')
  })
})

describe('Vertical Bullet List as its definition states it', () => {
  const sizeOf = (items: SmartArtItem[], cx: number, cy: number) =>
    draw('verticalBulletList', items, cx, cy)[0]!.sizes[0]

  it('the text is as large as lets the whole list into the frame, and the list stands in its middle', () => {
    expect(sizeOf(THREE, WIDE.cx, WIDE.cy)).toBe(35)
    expect(sizeOf([...FIVE, 'Six', 'Seven', 'Eight'], WIDE.cx, WIDE.cy)).toBe(12)
    expect(sizeOf(THREE, 3657600, 5943600)).toBe(65)
    const shapes = draw('verticalBulletList', THREE, 3657600, 5943600)
    // 0.67 mm a point high, 0.08 mm a point apart
    expect(shapes.map((s) => s.cy)).toEqual([1567800, 1567800, 1567800])
    expect(shapes[1]!.y - shapes[0]!.y - shapes[0]!.cy).toBe(187200)
    const last = shapes.at(-1)!
    near(shapes[0]!.y, 5943600 - last.y - last.cy, 1)
  })

  it('a box whose text takes more than a line is as high as the text needs', () => {
    const [one, two, three] = draw(
      'verticalBulletList',
      ['One', 'Two\nand a half', 'Three'],
      WIDE.cx,
      WIDE.cy,
    )
    expect(one!.cy).toBe(three!.cy)
    expect(two!.cy).toBeGreaterThan(one!.cy * 1.5)
    expect(two!.words).toEqual(['Two', 'and a half'])
    // the list still fits the frame, at a smaller size than three single lines take
    expect(three!.y + three!.cy).toBeLessThanOrEqual(WIDE.cy)
    expect(one!.sizes[0]).toBeLessThan(35)
  })

  it('a list too long for its frame is drawn at the smallest size, about the middle of the frame', () => {
    const many = Array.from({ length: 40 }, (_v, i) => `Item ${i + 1}`)
    const shapes = draw('verticalBulletList', many, 3657600, 914400)
    expect(shapes).toHaveLength(40)
    expect(shapes[0]!.sizes).toEqual([5])
    expect(shapes[0]!.y).toBeLessThan(0)
    near(shapes[0]!.y, 914400 - shapes.at(-1)!.y - shapes.at(-1)!.cy, 2)
    // a word wider than the frame is drawn all the same
    const narrow = draw('verticalBulletList', ['Incomprehensibilities', 'Two'], 127000, 914400)
    expect(narrow.map((s) => s.words)).toEqual([['Incomprehensibilities'], ['Two']])
  })

  // what PowerPoint laid out from this definition, in a frame 10363200 x 2743200
  it('boxes and blocks that grow for their text are as high as PowerPoint makes them', () => {
    const rows = (items: SmartArtItem[], cx = WIDE.cx, cy = WIDE.cy) =>
      draw('verticalBulletList', items, cx, cy).map((s) => [s.y, s.cy, s.sizes[0]])
    // a second line: the box doubles and comes back to the first of 32 steps that holds it
    const two = rows(['One', 'Two\nand a half', 'Three'])
    const theirs = [
      [9343, 699480, 29],
      [792343, 1158513, 29],
      [2034376, 699480, 29],
    ]
    for (const [i, row] of two.entries()) {
      near(row[0]!, theirs[i]![0]!, 2)
      near(row[1]!, theirs[i]![1]!, 2)
      expect(row[2]).toBe(theirs[i]![2])
    }
    expect(two[1]![1]! / two[0]![1]!).toBeCloseTo(53 / 32, 5)
    // lines that wrap in a narrow frame
    const long = rows(
      ['Quarterly business review', 'Customer interviews and field research', 'Ship'],
      3657600,
      5943600,
    )
    expect(long.map((r) => Math.round(r[1]!))).toEqual([2286878, 2286878, 988920])
    expect(long.map((r) => r[2])).toEqual([41, 41, 41])
    near(long[0]![0]!, 72382, 2)
    // two items under the first: a block of 16 pt under items of 27 pt
    const nested = rows([
      { text: 'Plan', children: [{ text: 'Scope' }, { text: 'Budget' }] },
      'Build',
      'Ship',
    ])
    const theirNested = [
      [17178, 651240, 27],
      [668418, 599602, 16],
      [1345781, 651240, 27],
      [2074781, 651240, 27],
    ]
    for (const [i, row] of nested.entries()) {
      near(row[0]!, theirNested[i]![0]!, 2)
      near(row[1]!, theirNested[i]![1]!, 2)
      expect(row[2]).toBe(theirNested[i]![2])
    }
  })

  it('what is under an item is listed in a block below it, smaller, bulleted and dark', () => {
    const shapes = draw(
      'verticalBulletList',
      [
        {
          text: 'Plan',
          children: [{ text: 'Scope', children: [{ text: 'Must' }] }, { text: 'Budget' }],
        },
        'Build',
      ],
      6096000,
      6096000,
    )
    expect(shapes.map((s) => s.prst)).toEqual(['roundRect', 'rect', 'roundRect'])
    const [plan, under, build] = shapes
    expect(plan!.words).toEqual(['Plan'])
    expect(under!.words).toEqual(['Scope', 'Must', 'Budget'])
    expect(under!.y).toBe(plan!.y + plan!.cy)
    expect(build!.y).toBeGreaterThan(under!.y + under!.cy)
    // the block is 0.78 of the item's size and its paragraphs, a level down, 0.78 of that
    const block = Math.round(plan!.sizes[0]! * 0.78)
    const sub = Math.round(block * 0.78)
    expect(under!.sizes).toEqual([sub, sub, sub])
    const pt = (n: number) => Math.round(n * block * 12700)
    expect(under!.xml).toContain(
      `lIns="${pt(0.3)}" tIns="${pt(0.1)}" rIns="${pt(0.3)}" bIns="${pt(0.3)}" anchor="t"`,
    )
    expect(under!.xml).toContain('<a:noFill/><a:ln><a:noFill/></a:ln>')
    expect(under!.xml).toContain('<a:fontRef idx="minor"><a:schemeClr val="tx1"/></a:fontRef>')
    expect(under!.xml).toContain('anchor="t"')
    expect(under!.xml.match(/<a:buChar char="•"\/>/g)).toHaveLength(3)
    expect(under!.xml).toMatch(/<a:pPr marL="\d+" lvl="1" indent="-\d+" algn="l">/)
    expect(under!.xml).toMatch(/<a:pPr marL="\d+" lvl="2" indent="-\d+" algn="l">/)
  })
})

describe('Basic Cycle and Basic Matrix as their definitions state them', () => {
  it('one node is a circle as large as the frame allows; two stand one over the other', () => {
    const [only, ...rest] = draw('basicCycle', ['One'], WIDE.cx, WIDE.cy)
    expect(rest).toEqual([])
    expect([only!.x, only!.y, only!.cx, only!.cy]).toEqual([3810000, 0, 2743200, 2743200])
    const two = draw('basicCycle', ['One', 'Two'], 6096000, 6096000)
    expect(two.map((s) => s.prst)).toEqual(['ellipse', 'rightArrow', 'ellipse', 'rightArrow'])
    expect(two[0]!.x).toBe(two[2]!.x)
    expect(two[2]!.y - two[0]!.y).toBe(two[0]!.cy * 1.5)
    expect(two.filter((s) => s.prst === 'rightArrow').map((s) => s.rot)).toEqual([90, 270])
  })

  it.each([3, 4, 5, 6, 8])('%i nodes are a node and a half apart and inside the frame', (n) => {
    const shapes = draw('basicCycle', FIVE.concat(FIVE).slice(0, n), 6096000, 4572000)
    const circles = shapes.filter((s) => s.prst === 'ellipse')
    expect(circles).toHaveLength(n)
    expect(shapes.filter((s) => s.prst === 'rightArrow')).toHaveLength(n)
    const centre = (s: Drawn) => [s.x + s.cx / 2, s.y + s.cy / 2]
    const [ax, ay] = centre(circles[0]!)
    const [bx, by] = centre(circles[1]!)
    expect(Math.hypot(bx! - ax!, by! - ay!) / circles[0]!.cx).toBeCloseTo(1.5, 4)
    for (const s of circles) {
      expect(s.x).toBeGreaterThanOrEqual(0)
      expect(s.y).toBeGreaterThanOrEqual(0)
      expect(s.x + s.cx).toBeLessThanOrEqual(6096000 + 1)
      expect(s.y + s.cy).toBeLessThanOrEqual(4572000 + 1)
    }
    // the first node is at the top, in the middle of the frame's width
    near(ax!, 3048000, 1)
    expect(Math.min(...circles.map((s) => s.y))).toBe(circles[0]!.y)
  })

  it('items under a node are bullets in it, smaller and from the left', () => {
    for (const layout of ['basicCycle', 'basicMatrix'] as const) {
      const shapes = draw(
        layout,
        [{ text: 'Plan', children: [{ text: 'Scope' }, { text: 'Budget' }] }, 'Build', 'Ship'],
        6096000,
        6096000,
      )
      const plan = shapes.find((s) => s.words.includes('Plan'))!
      expect(plan.words).toEqual(['Plan', 'Scope', 'Budget'])
      expect(plan.sizes[1]).toBe(Math.round(plan.sizes[0]! * 0.78))
      expect(plan.xml).toContain('anchor="t"')
      expect(plan.xml.match(/<a:buChar char="•"\/>/g)).toHaveLength(2)
      const build = shapes.find((s) => s.words.includes('Build'))!
      expect(build.sizes[0]).toBe(plan.sizes[0])
      expect(build.xml).toContain('anchor="ctr"')
    }
  })

  it('the matrix is the largest square the frame holds, in its middle', () => {
    const [diamond, first] = draw('basicMatrix', THREE, WIDE.cx, WIDE.cy)
    expect([diamond!.x, diamond!.y, diamond!.cx, diamond!.cy]).toEqual([
      3810000, 0, 2743200, 2743200,
    ])
    expect(first!.cx / diamond!.cx).toBeCloseTo(0.39, 5)
    expect((first!.x - diamond!.x) / diamond!.cx).toBeCloseTo(0.095, 5)
  })

  it('a preview has the shapes without their text', () => {
    expect(dgmLayoutBoxes('basicMatrix', 4, 4800000, 3000000).map((b) => b.kind)).toEqual([
      'back',
      'node',
      'node',
      'node',
      'node',
    ])
    expect(dgmLayoutBoxes('basicCycle', 4, 4800000, 3000000).map((b) => b.prst)).toEqual(
      Array.from({ length: 4 }, () => ['ellipse', 'rightArrow']).flat(),
    )
    expect(dgmLayoutBoxes('verticalBulletList', 3, 4800000, 3000000)).toHaveLength(3)
    expect(dgmLayoutBoxes('basicProcess', 4, 4800000, 3000000).map((b) => b.kind)).toEqual([
      'node',
      'link',
      'node',
      'link',
      'node',
      'link',
      'node',
    ])
  })
})

// what PowerPoint laid out from these two definitions, in frames 10363200 x 2743200 and 6096000 square
describe('Basic Venn and Basic Pyramid as PowerPoint lays their definitions out', () => {
  const rows = (shapes: Drawn[]) =>
    shapes.map((s) => [s.x, s.y, s.cx, s.cy, s.text!.x, s.text!.y, s.text!.cx, s.text!.cy])
  const same = (ours: number[][], theirs: number[][]) => {
    expect(ours).toHaveLength(theirs.length)
    for (const [i, row] of ours.entries())
      for (const [k, v] of row.entries()) near(v, theirs[i]![k]!, 6)
  }

  it('three circles overlap round a ring, two stand side by side, each with the square inside it for text', () => {
    const three = draw('basicVenn', THREE, WIDE.cx, WIDE.cy)
    same(rows(three), [
      [4337546, 0, 1688107, 1688110, 4584764, 247218, 1193671, 1193674],
      [4946703, 1055089, 1688107, 1688110, 5193921, 1302307, 1193671, 1193674],
      [3728389, 1055089, 1688107, 1688110, 3975607, 1302307, 1193671, 1193674],
    ])
    expect(three.map((s) => [s.prst, s.sizes[0]])).toEqual(
      Array.from({ length: 3 }, () => ['ellipse', 36]),
    )
    expect(three[0]!.xml).toContain(
      '<a:solidFill><a:schemeClr val="accent1"><a:alpha val="50000"/></a:schemeClr></a:solidFill>',
    )
    expect(three[0]!.xml).toContain('<a:fontRef idx="minor"><a:schemeClr val="tx1"/></a:fontRef>')
    expect(three[0]!.xml).toContain('lIns="45720"')
    const two = draw('basicVenn', ['One', 'Two'], WIDE.cx, WIDE.cy)
    same(rows(two), [
      [2820116, 0, 2743193, 2743200, 3221847, 401732, 1939731, 1939736],
      [4799889, 0, 2743193, 2743200, 5201620, 401732, 1939731, 1939736],
    ])
    expect(two[0]!.sizes).toEqual([65])
  })

  it('five circles in a square frame, and no more than seven drawn', () => {
    const five = draw(
      'basicVenn',
      ['Research', 'Design', 'Build', 'Test', 'Launch'],
      6096000,
      6096000,
    )
    same(
      rows(five).map((r) => r.slice(0, 4)),
      [
        [1641896, 80363, 2812145, 2812132],
        [3283854, 1273294, 2812145, 2812132],
        [2656697, 3203504, 2812145, 2812132],
        [627156, 3203504, 2812145, 2812132],
        [0, 1273294, 2812145, 2812132],
      ],
    )
    expect(five[0]!.sizes).toEqual([40])
    const nine = draw('basicVenn', 'abcdefghi'.split(''), 6096000, 6096000)
    expect(nine.flatMap((s) => s.words)).toEqual('abcdefg'.split(''))
    expect(buildDgmLayoutXml('basicVenn').match(/<dgm:layoutNode name="circle\d"/g)).toHaveLength(7)
  })

  it('a pyramid is 0.67 of the frame wide, its levels equally high and the top one a point', () => {
    const three = draw('basicPyramid', THREE, WIDE.cx, WIDE.cy)
    same(rows(three), [
      [4024376, 0, 2314447, 914400, 4795858, 304800, 771483, 609600],
      [2867152, 914399, 4628895, 914400, 3638637, 1066800, 3085925, 761999],
      [1709928, 1828799, 6943343, 914400, 2481413, 1930399, 5400373, 812800],
    ])
    expect(three.map((s) => s.sizes[0])).toEqual([32, 32, 32])
    for (const s of three) {
      expect(s.xml).toContain(
        '<a:prstGeom prst="trapezoid"><a:avLst><a:gd name="adj" fmla="val 126556"/>',
      )
      expect(s.xml).toContain('lIns="40640"')
    }
    // a narrow top level: its adjustment is half its width, and a long word there holds every level to the smallest size
    const five = draw(
      'basicPyramid',
      ['Research', 'Design', 'Build', 'Test', 'Launch'],
      6096000,
      6096000,
    )
    expect(five.map((s) => /fmla="val (\d+)"/.exec(s.xml)![1])).toEqual([
      '50000',
      '33500',
      '33500',
      '33500',
      '33500',
    ])
    expect(five.map((s) => [s.x, s.cx])).toEqual([
      [2639568, 816864],
      [2231136, 1633728],
      [1822704, 2450592],
      [1414272, 3267456],
      [1005840, 4084320],
    ])
    expect(five[0]!.sizes).toEqual([5])
  })
})

describe('the new layouts in a deck', () => {
  const texts = (el: PassthroughElement) =>
    (el.previewShapes ?? []).flatMap((s) =>
      ((s as TextElement).text?.paragraphs ?? []).map((p) => p.runs.map((r) => r.text).join('')),
    )

  it.each(NEW)('%s is read back as a diagram with its items and its shapes', async (layout) => {
    const { opened } = await deck(layout, FIVE)
    const back = await openPptx(await savePptx(opened))
    const el = frame(back)
    expect(el.diagram?.layout).toBe(layout)
    // every item is in the data part, whether or not the layout draws it
    expect(el.diagram?.items.map((i) => i.text)).toEqual(FIVE)
    expect(texts(el).filter(Boolean)).toEqual(layout === 'basicMatrix' ? FIVE.slice(0, 4) : FIVE)
    expect(
      el.previewShapes!.filter(
        (s) => (s as TextElement).presetGeometry === (NODE[layout] ?? 'roundRect'),
      ).length,
    ).toBe(layout === 'basicMatrix' ? 4 : 5)
    const drawing = back.archive.readText('ppt/diagrams/drawing1.xml')!
    expect(drawing).toBe(el.diagram?.drawn)
  })

  it.each(NEW)('%s takes new items, nested ones too, and keeps its other parts', async (layout) => {
    const { opened, id } = await deck(layout)
    const before = ['layout1', 'quickStyle1', 'colors1'].map((p) =>
      opened.archive.readText(`ppt/diagrams/${p}.xml`),
    )
    const items = ['One', { text: 'Two', children: [{ text: 'half' }] }, 'Three', 'Four']
    expect(setDiagramItems(opened, 0, id, items)).not.toBeNull()
    expect(readDgmItems(opened.archive.readText('ppt/diagrams/data1.xml')!)).toEqual([
      { text: 'One' },
      { text: 'Two', children: [{ text: 'half' }] },
      { text: 'Three' },
      { text: 'Four' },
    ])
    expect(texts(frame(opened)).filter(Boolean)).toEqual(['One', 'Two', 'half', 'Three', 'Four'])
    expect(
      ['layout1', 'quickStyle1', 'colors1'].map((p) =>
        opened.archive.readText(`ppt/diagrams/${p}.xml`),
      ),
    ).toEqual(before)
    expect(opened.archive.readText('ppt/diagrams/drawing1.xml')).toContain('>half<')
  })

  it.each(NEW)('a format pick on a %s reaches its nodes and nothing else', async (layout) => {
    const { opened, id } = await deck(layout, [
      { text: 'One', children: [{ text: 'under' }] },
      'Two',
      'Three',
    ])
    expect(
      setDiagramFormat(opened, 0, id, {
        fill: '#1F7A4D',
        lineColor: '#0B3D26',
        text: { bold: true, color: '#FFE08A' },
      }),
    ).toBe(true)
    const colors = opened.archive.readText('ppt/diagrams/colors1.xml')!
    const label = layout === 'basicVenn' ? 'vennNode1' : 'node1'
    // circles that overlap keep showing each other through in the colour picked
    const picked =
      layout === 'basicVenn'
        ? '<a:srgbClr val="1F7A4D"><a:alpha val="50000"/></a:srgbClr>'
        : '<a:srgbClr val="1F7A4D"/>'
    expect(colors).toContain(
      `name="${label}"><dgm:fillClrLst meth="repeat">${picked}</dgm:fillClrLst><dgm:linClrLst meth="repeat"><a:srgbClr val="0B3D26"/>`,
    )
    // the arrows, the shape behind and the text below keep their own colours
    expect(colors.match(/1F7A4D/g)).toHaveLength(1)
    const drawing = opened.archive.readText('ppt/diagrams/drawing1.xml')!
    const node = NODE[layout] ?? 'roundRect'
    for (const [sp] of drawing.matchAll(/<dsp:sp [\s\S]*?<\/dsp:sp>/g)) {
      expect(sp.includes(`<a:solidFill>${picked}</a:solidFill>`), sp.slice(0, 200)).toBe(
        sp.includes(`prst="${node}"`),
      )
    }
    expect(
      drawing.match(/<a:rPr b="1" sz="\d+"><a:solidFill><a:srgbClr val="FFE08A"\/>/g),
    ).toHaveLength(4)
    const look = diagramLook(frame(opened))
    expect(look.fill?.toUpperCase()).toContain('1F7A4D')
    expect(look.line?.color?.toUpperCase()).toContain('0B3D26')
    expect(look.text.bold).toBe(true)
    // the same pick again changes nothing
    expect(setDiagramFormat(opened, 0, id, { fill: '#1F7A4D', text: { bold: true } })).toBe(false)
  })

  it('a resized frame is laid out again at its new size', async () => {
    const { opened } = await deck('basicCycle')
    const el = frame(opened)
    const before = el.diagram!.drawn
    el.transform = { ...el.transform, offset: { ...WIDE, cx: 4572000, cy: 4572000 } }
    el.dirtyTransform = true
    const back = await openPptx(await savePptx(opened))
    const drawn = frame(back).diagram!.drawn
    expect(drawn).not.toBe(before)
    expect(drawn).toBe(
      buildDgmDrawingXml(
        'basicCycle',
        back.archive.readText('ppt/diagrams/data1.xml')!,
        4572000,
        4572000,
        { colorsXml: back.archive.readText('ppt/diagrams/colors1.xml')!, face: 'Calibri' },
      ),
    )
  })
})
