/**
 * This app's diagram layouts that hold pictures. Each is written here from the diagram layout
 * language as ECMA-376 states it; its numbers are proportions measured on what PowerPoint draws
 * for the layout of the same name, and the cached drawing is what PowerPoint was seen to lay
 * these definitions out as.
 */
import {
  BULLETS,
  byDirection,
  constr,
  fitUnderPt,
  forEachItem,
  gapAfter,
  nodeText,
  oneSize,
  place,
  placesByDirection,
  plainNode,
  rootNode,
  shape,
  SHRINK,
  textNode,
  UNDER,
  underText,
  type Box,
  type Face,
  type LaidShape,
} from './dgm-layout-kit'
import {
  ACROSS,
  ACROSS_FROM_RIGHT,
  COMPOSITE,
  constrLst,
  holder,
  HOLDER,
  own,
  size,
} from './dgm-layouts-more'
import {
  compositeByCount,
  countedRoot,
  FULL,
  inFrame,
  itemText,
  LEFT,
  UNSEEN,
  whenItem,
  type Placed,
  type Places,
} from './dgm-layouts-rest'
import { fitTextPt, nodeLines, type DgmDataNode, type TextLine } from './dgm-model'

export type PictureLayoutKey =
  'radialList' | 'verticalPictureAccentList' | 'continuousPictureList' | 'bendingPictureAccentList'

/** A shape a picture goes in: the application that lays the diagram out offers to put one there */
const photoShape = (type: string): string =>
  `<dgm:shape type="${type}" r:blip="" blipPhldr="1"><dgm:adjLst/></dgm:shape>`

const under = (node: DgmDataNode): TextLine[] => nodeLines(node).slice(1)

const within = (b: Box, p: { l: number; t: number; w: number; h: number }): Box => ({
  x: b.x + p.l * b.cx,
  y: b.y + p.t * b.cy,
  cx: p.w * b.cx,
  cy: p.h * b.cy,
})

/** The square inside a circle, which is what a circle gives text */
const inscribed = (b: Box): Box => ({
  x: b.x + (b.cx * (1 - Math.SQRT1_2)) / 2,
  y: b.y + (b.cy * (1 - Math.SQRT1_2)) / 2,
  cx: b.cx * Math.SQRT1_2,
  cy: b.cy * Math.SQRT1_2,
})

// Radial List, by what PowerPoint's draws for three items: a round picture at the left, 0.29
// of the frame's width across, and the items as circles 0.56 of it across on an arc 1.8 of it
// from its middle, 37 degrees apart about the level line, each joined to it by a line from
// rim to rim. A node without a shape over the whole box holds the composite to it.
const RADIAL = { most: 5, wide: 3.448, arc: 1.8, item: 0.56, apart: 37, margin: 0.05 }

const radialAngle = (n: number, j: number): number =>
  ((j - (n - 1) / 2) * RADIAL.apart * Math.PI) / 180

function radialListPlaces(n: number): Places {
  // in hub widths, then as parts of the box
  const reach = RADIAL.arc * Math.sin(radialAngle(n, n - 1)) + RADIAL.item / 2
  const high = 2 * Math.max(0.5, reach)
  const mid = high / 2
  const box = (name: string, x: number, y: number, w: number, h: number): Placed => ({
    name,
    l: x / RADIAL.wide,
    t: y / high,
    w: w / RADIAL.wide,
    h: h / high,
  })
  const at: Placed[] = [{ name: 'reach', ...FULL }, box('hub', 0, mid - 0.5, 1, 1)]
  for (let j = 0; j < n; j++) {
    const a = radialAngle(n, j)
    const along = (r: number) => ({ x: 0.5 + r * Math.cos(a), y: mid + r * Math.sin(a) })
    const from = along(0.5)
    const to = along(RADIAL.arc - RADIAL.item / 2)
    at.push(
      box(
        `spoke${n}to${j + 1}`,
        from.x,
        Math.min(from.y, to.y),
        to.x - from.x,
        Math.abs(to.y - from.y),
      ),
    )
    const c = along(RADIAL.arc)
    at.push(
      box(`around${j + 1}`, c.x - RADIAL.item / 2, c.y - RADIAL.item / 2, RADIAL.item, RADIAL.item),
    )
  }
  return { ar: RADIAL.wide / high, at }
}

/** A spoke rises to an item over the level line and falls to one under it */
const spokeRises = (n: number, j: number): boolean => radialAngle(n, j) < -1e-9

function radialListLayoutNode(): string {
  const counts = Array.from({ length: RADIAL.most }, (_v, k) => k + 1)
  const spokes =
    '<dgm:choose name="spokes">' +
    counts
      .map(
        (n) =>
          `<dgm:if name="spokesOf${n}" axis="ch" ptType="node" func="cnt" op="${n === RADIAL.most ? 'gte' : 'equ'}" val="${n}">` +
          Array.from({ length: n }, (_v, j) =>
            plainNode(
              `spoke${n}to${j + 1}`,
              // a line that rises to the right falls to the right in a mirror
              byDirection(
                shape(spokeRises(n, j) ? 'lineInv' : 'line'),
                shape(spokeRises(n, j) ? 'line' : 'lineInv'),
                `Spoke${n}to${j + 1}`,
              ),
              'parChTrans1D2',
            ),
          ).join('') +
          '</dgm:if>',
      )
      .join('') +
    '</dgm:choose>'
  const items = counts.map((j) =>
    whenItem(
      'around',
      j,
      itemText(`around${j}`, j, RADIAL.margin, '', { label: 'node1', shape: shape('ellipse') }),
    ),
  )
  return countedRoot(
    'radial',
    RADIAL.most,
    compositeByCount(RADIAL.most, radialListPlaces) +
      plainNode('reach') +
      spokes +
      plainNode('hub', photoShape('ellipse'), 'node1') +
      items.join(''),
  )
}

function radialList(tree: readonly DgmDataNode[], cx: number, cy: number, face: Face): LaidShape[] {
  const shown = tree.slice(0, RADIAL.most)
  const n = shown.length
  const at = inFrame(radialListPlaces(n), cx, cy)
  const lines = shown.map(nodeLines)
  const around = (i: number): Box => at.get(`around${i + 1}`)!
  const sizePt = fitTextPt(lines, (_s, i) => size(inscribed(around(i))), RADIAL.margin, face)
  return [
    ...shown.map((_node, i): LaidShape => ({
      kind: 'line',
      prst: 'line',
      ...(spokeRises(n, i) ? { flipV: true } : {}),
      item: i,
      ...at.get(`spoke${n}to${i + 1}`)!,
    })),
    { kind: 'node', prst: 'ellipse', photo: 'doc', ...at.get('hub')! },
    ...shown.map((_node, i): LaidShape => ({
      kind: 'node',
      prst: 'ellipse',
      item: i,
      ...around(i),
      text: nodeText(lines[i]!, sizePt, inscribed(around(i)), RADIAL.margin),
    })),
  ]
}

// Vertical Picture Accent List, by what PowerPoint's draws for three items: rows 0.335 of the
// frame's width high and a tenth of it apart, in the middle of the frame's height; in each a
// bar 0.665 of the width long that points left, and a round picture as high as the row whose
// middle is on the bar's point. The bar's text keeps 0.44 of the row's height clear of the
// point, where the picture lies over the bar. PowerPoint reads a margin given by a length as
// points for millimetres, so the definition states that margin 2.835 times over; and it sets
// a row where its shapes are, so picture and bar together stand in the middle of the width.
const PLATES = {
  row: 0.335,
  gap: 0.1,
  point: 0.25125,
  plate: 0.665,
  clear: 0.44,
  margin: { l: 0, r: 0.56, t: 0.3, b: 0.3 },
}
const MM_PER_PT = 25.4 / 72
const CENTRED =
  '<dgm:param type="nodeVertAlign" val="mid"/><dgm:param type="vertAlign" val="mid"/>' +
  '<dgm:param type="horzAlign" val="ctr"/>'

function verticalPictureAccentListLayoutNode(): string {
  // the side the picture is on is kept clear by the row's height, the others go by the text
  const plateMargins = (clear: 'l' | 'r', far: 'l' | 'r'): string =>
    constrLst(
      constr(`${clear}Marg`, { ref: 'h', fact: PLATES.clear / MM_PER_PT }),
      constr(`${far}Marg`, { ref: 'primFontSz', fact: PLATES.margin.r }),
      ...(['t', 'b'] as const).map((s) =>
        constr(`${s}Marg`, { ref: 'primFontSz', fact: PLATES.margin[s] }),
      ),
    )
  const rowPlaces = (plate: number, photo: number): string =>
    constrLst(
      constr('l', { on: 'plate', ref: 'w', fact: plate }),
      constr('t', { on: 'plate', ref: 'h', fact: 0 }),
      constr('w', { on: 'plate', ref: 'w', fact: PLATES.plate }),
      constr('h', { on: 'plate', ref: 'h' }),
      constr('ctrX', { on: 'photo', ref: 'w', fact: photo }),
      constr('t', { on: 'photo', ref: 'h', fact: 0 }),
      constr('w', { on: 'photo', ref: 'h' }),
      constr('h', { on: 'photo', ref: 'h' }),
    )
  const plate =
    `<dgm:layoutNode name="plate" styleLbl="node1">${BULLETS}<dgm:alg type="tx"/>` +
    `${byDirection(shape('homePlate', [], 180), shape('homePlate'), 'Plate')}<dgm:presOf axis="desOrSelf" ptType="node"/>` +
    byDirection(plateMargins('l', 'r'), plateMargins('r', 'l'), 'PlateText') +
    `${SHRINK}</dgm:layoutNode>`
  const row = holder(
    'plateRow',
    COMPOSITE,
    byDirection(
      rowPlaces(PLATES.point, PLATES.point),
      rowPlaces(1 - PLATES.point - PLATES.plate, 1 - PLATES.point),
      'Row',
    ),
    plate + plainNode('photo', photoShape('ellipse'), 'fgImgPlace1'),
  )
  return rootNode(
    'plates',
    `<dgm:alg type="lin"><dgm:param type="linDir" val="fromT"/>${CENTRED}</dgm:alg>` +
      HOLDER +
      constrLst(
        constr('w', { on: 'plateRow', ref: 'w' }),
        constr('h', { on: 'plateRow', ref: 'w', fact: PLATES.row }),
        constr('h', { on: 'plateGap', ref: 'w', fact: PLATES.gap }),
        oneSize('plate'),
      ) +
      '<dgm:ruleLst/>' +
      forEachItem('items', row + gapAfter('plateGap')),
  )
}

function verticalPictureAccentList(
  tree: readonly DgmDataNode[],
  cx: number,
  cy: number,
  face: Face,
): LaidShape[] {
  const n = tree.length
  const stated = (n * PLATES.row + (n - 1) * PLATES.gap) * cx
  const part = Math.min(1, cy / stated)
  const h = PLATES.row * cx * part
  const y0 = (cy - stated * part) / 2
  const x0 = (cx - (h / 2 + PLATES.plate * cx)) / 2
  const at = tree.map((_node, i) => {
    const y = y0 + i * (PLATES.row + PLATES.gap) * cx * part
    const plate = { x: x0 + h / 2, y, cx: PLATES.plate * cx, cy: h }
    return {
      plate,
      // what the shape gives text: all of it but the quarter of its height at its point
      text: { x: plate.x + h / 4, y, cx: Math.max(plate.cx - h / 4, 0), cy: h },
      photo: { x: x0, y, cx: h, cy: h },
    }
  })
  const lines = tree.map(nodeLines)
  const clear = PLATES.clear * h
  const sizePt = fitTextPt(
    lines,
    (_s, i) => ({ cx: Math.max(at[i]!.text.cx - clear, 0), cy: h }),
    PLATES.margin,
    face,
  )
  return tree.flatMap((_node, i): LaidShape[] => {
    const text = nodeText(lines[i]!, sizePt, at[i]!.text, PLATES.margin)
    return [
      {
        kind: 'node',
        prst: 'homePlate',
        item: i,
        rot: 180,
        ...at[i]!.plate,
        text: { ...text, inset: { ...text.inset, l: Math.round(clear) }, rot: 180 },
      },
      {
        kind: 'node',
        prst: 'ellipse',
        item: i,
        label: 'fgImgPlace1',
        photo: 'item',
        ...at[i]!.photo,
      },
    ]
  })
}

// Continuous Picture List, by what PowerPoint's draws for three items: columns as high as the
// frame, 0.03 of a column apart, each a box with round corners that has its text in the 0.4 of
// its height that starts 0.4 down, and over its top a round picture 0.94 of its width and a
// third of its height; and over all of them an arrow that points both ways, 0.92 of the frame
// long and 0.15 of it high, 0.8 down.
const STRIP = {
  gap: 0.03,
  corner: 0.1,
  text: { l: 0, t: 0.4, w: 1, h: 0.4 },
  photo: { l: 0.03, t: 0.06, w: 0.94, h: 0.333 },
  arrow: { l: 0.04, t: 0.8, w: 0.92, h: 0.15 },
  margin: 0.56,
}

function continuousPictureListLayoutNode(): string {
  const pillar = holder(
    'pillar',
    COMPOSITE,
    constrLst(place('pillarBack', FULL), place('caption', STRIP.text), place('photo', STRIP.photo)),
    plainNode('pillarBack', shape('roundRect', [STRIP.corner]), 'node1') +
      textNode('caption', {
        label: 'node1',
        shape: UNSEEN,
        of: 'desOrSelf',
        margin: STRIP.margin,
      }) +
      plainNode('photo', photoShape('ellipse'), 'fgImgPlace1'),
  )
  const pillars = holder(
    'pillars',
    byDirection(ACROSS, ACROSS_FROM_RIGHT),
    constrLst(
      constr('w', { on: 'pillar', ref: 'w' }),
      constr('h', { on: 'pillar', ref: 'h' }),
      constr('w', { on: 'pillarGap', ref: 'w', of: 'pillar', fact: STRIP.gap }),
    ),
    forEachItem('items', pillar + gapAfter('pillarGap')),
  )
  return rootNode(
    'strip',
    COMPOSITE +
      HOLDER +
      constrLst(place('pillars', FULL), place('bothWays', STRIP.arrow), oneSize('caption')) +
      '<dgm:ruleLst/>' +
      pillars +
      plainNode('bothWays', shape('leftRightArrow'), 'fgShp'),
  )
}

function continuousPictureList(
  tree: readonly DgmDataNode[],
  cx: number,
  cy: number,
  face: Face,
): LaidShape[] {
  const n = tree.length
  const w = cx / (n + STRIP.gap * (n - 1))
  const pillars = tree.map((_node, i) => ({ x: i * w * (1 + STRIP.gap), y: 0, cx: w, cy }))
  const lines = tree.map(nodeLines)
  const text = (i: number): Box => within(pillars[i]!, STRIP.text)
  const sizePt = fitTextPt(lines, (_s, i) => size(text(i)), STRIP.margin, face)
  return [
    ...pillars.flatMap((pillar, i): LaidShape[] => [
      {
        kind: 'node',
        prst: 'roundRect',
        item: i,
        adj: Math.round(STRIP.corner * 100000),
        ...pillar,
        text: nodeText(lines[i]!, sizePt, text(i), STRIP.margin),
      },
      {
        kind: 'node',
        prst: 'ellipse',
        item: i,
        label: 'fgImgPlace1',
        photo: 'item',
        ...within(pillar, STRIP.photo),
      },
    ]),
    {
      kind: 'back',
      prst: 'leftRightArrow',
      label: 'fgShp',
      ...within({ x: 0, y: 0, cx, cy }, STRIP.arrow),
    },
  ]
}

// Bending Picture Accent List, by what PowerPoint's draws for three items: tiles 1.06 as high
// as wide, 0.08 of a tile apart in a row and 0.16 between rows, as many to a row as makes them
// largest, the last row in the middle. In a tile: a box with its top corners rounded for what
// is under the item, a bar under it with the item's text from the left, and a round picture
// on the bar's right end that reaches past the bar's right and bottom.
const TILES = {
  aspect: 1.06,
  gap: 0.08,
  rowGap: 0.16,
  box: { l: 0, t: 0, w: 0.92377, h: 0.65054 },
  bar: { l: 0, t: 0.65054, w: 0.92377, h: 0.27973 },
  title: { l: 0, t: 0.65054, w: 0.65055, h: 0.27973 },
  photo: { l: 0.67668, t: 0.69498, w: 0.32332, h: 0.30502 },
  corner: 0.08,
  margin: { l: 0.3, r: 0.1, t: 0, b: 0 },
  underMargin: 0.3,
}

function bendingPictureAccentListLayoutNode(): string {
  const snake = (corner: 'tL' | 'tR'): string =>
    `<dgm:alg type="snake"><dgm:param type="grDir" val="${corner}"/><dgm:param type="flowDir" val="row"/>` +
    '<dgm:param type="contDir" val="sameDir"/><dgm:param type="off" val="ctr"/></dgm:alg>'
  const tile = holder(
    'tile',
    COMPOSITE,
    placesByDirection(
      { listedIn: TILES.box, bar: TILES.bar, title: TILES.title, corner: TILES.photo },
      '',
      'Tile',
    ),
    textNode('listedIn', {
      label: 'fgAcc1',
      shape: shape('round2SameRect', [TILES.corner, 0]),
      of: 'des',
      margin: TILES.underMargin,
      params: UNDER,
    }) +
      plainNode('bar', shape('rect'), 'alignNode1') +
      textNode('title', {
        label: 'alignNode1',
        shape: UNSEEN,
        of: 'self',
        margin: TILES.margin,
        params: LEFT,
        turn: 'Title',
      }) +
      plainNode('corner', photoShape('ellipse'), 'alignAccFollowNode1'),
  )
  return rootNode(
    'tiles',
    byDirection(snake('tL'), snake('tR')) +
      HOLDER +
      constrLst(
        constr('w', { on: 'tile', ref: 'w' }),
        constr('h', { on: 'tile', ref: 'w', of: 'tile', fact: TILES.aspect }),
        constr('w', { on: 'tileGap', ref: 'w', of: 'tile', fact: TILES.gap }),
        `<dgm:constr type="sp" refType="w" refFor="ch" refForName="tile" fact="${TILES.rowGap}"/>`,
        oneSize('title'),
        oneSize('listedIn'),
      ) +
      '<dgm:ruleLst/>' +
      forEachItem('items', tile + gapAfter('tileGap')),
  )
}

function bendingPictureAccentList(
  tree: readonly DgmDataNode[],
  cx: number,
  cy: number,
  face: Face,
): LaidShape[] {
  const n = tree.length
  const span = (k: number, gap: number, each = 1): number => k * each + (k - 1) * gap
  const widthFor = (perRow: number): number =>
    Math.min(
      cx / span(perRow, TILES.gap),
      cy / span(Math.ceil(n / perRow), TILES.rowGap, TILES.aspect),
    )
  let perRow = 1
  for (let m = 2; m <= n; m++) if (widthFor(m) > widthFor(perRow) + 1e-6) perRow = m
  const w = widthFor(perRow)
  const rows = Math.ceil(n / perRow)
  const y0 = (cy - span(rows, TILES.rowGap, TILES.aspect) * w) / 2
  const tiles = tree.map((_node, i): Box => {
    const row = Math.floor(i / perRow)
    const inRow = row === rows - 1 ? n - row * perRow : perRow
    return {
      x: (cx - span(inRow, TILES.gap) * w) / 2 + (i - row * perRow) * w * (1 + TILES.gap),
      y: y0 + row * w * (TILES.aspect + TILES.rowGap),
      cx: w,
      cy: w * TILES.aspect,
    }
  })
  // what the box gives text: clear of its round corners at the top and the sides
  const listed = (i: number): Box => {
    const box = within(tiles[i]!, TILES.box)
    const in_ = TILES.corner * Math.min(box.cx, box.cy) * (1 - Math.SQRT1_2)
    return { x: box.x + in_, y: box.y + in_, cx: box.cx - 2 * in_, cy: box.cy - in_ }
  }
  const titlePt = fitTextPt(
    tree.map(own),
    (_s, i) => size(within(tiles[i]!, TILES.title)),
    TILES.margin,
    face,
  )
  const underPt = fitUnderPt(
    tree.map((node, i) => ({ lines: under(node), box: listed(i) })),
    TILES.underMargin,
    face,
  )
  return tree.flatMap((node, i): LaidShape[] => [
    {
      kind: 'light',
      prst: 'round2SameRect',
      item: i,
      adjs: { adj1: Math.round(TILES.corner * 100000), adj2: 0 },
      ...within(tiles[i]!, TILES.box),
      ...(node.children?.length
        ? { text: underText(under(node), underPt, listed(i), TILES.underMargin) }
        : {}),
    },
    {
      kind: 'node',
      prst: 'rect',
      item: i,
      ...within(tiles[i]!, TILES.bar),
      text: {
        ...nodeText(own(node), titlePt, within(tiles[i]!, TILES.title), TILES.margin),
        fromLeft: true,
        anchor: 'ctr',
      },
    },
    {
      kind: 'node',
      prst: 'ellipse',
      item: i,
      label: 'alignAccFollowNode1',
      photo: 'item',
      ...within(tiles[i]!, TILES.photo),
    },
  ])
}

export const PICTURE_LAYOUT_NODES: Record<PictureLayoutKey, () => string> = {
  radialList: radialListLayoutNode,
  verticalPictureAccentList: verticalPictureAccentListLayoutNode,
  continuousPictureList: continuousPictureListLayoutNode,
  bendingPictureAccentList: bendingPictureAccentListLayoutNode,
}

const LAY_OUT: Record<
  PictureLayoutKey,
  (tree: readonly DgmDataNode[], cx: number, cy: number, face: Face) => LaidShape[]
> = {
  radialList,
  verticalPictureAccentList,
  continuousPictureList,
  bendingPictureAccentList,
}

export const isPictureLayout = (key: string): key is PictureLayoutKey => key in LAY_OUT

export const layOutPictures = (
  layout: PictureLayoutKey,
  tree: readonly DgmDataNode[],
  cx: number,
  cy: number,
  face: Face,
): LaidShape[] => LAY_OUT[layout](tree, cx, cy, face)

/** A node of the presentation a layout makes of a diagram's points */
export interface PresNode {
  name: string
  /** the point it is made for */
  of: string
  label?: string
  vars?: string
  /** the points whose text it shows, in order */
  shows?: string[]
  /** a picture goes in it */
  photo?: boolean
  children?: PresNode[]
}

const ROOT = '<dgm:dir/><dgm:resizeHandles val="exact"/>'
const BULLET = '<dgm:bulletEnabled val="1"/>'
const all = (node: DgmDataNode): string[] => [node.modelId, ...(node.children ?? []).flatMap(all)]

/** One of the rows a layout makes for each item, with a space after each but the last */
const rows = (tree: readonly DgmDataNode[], gap: string, row: (n: DgmDataNode) => PresNode) =>
  tree.flatMap((node, i): PresNode[] => [
    row(node),
    ...(i < tree.length - 1 && node.sibTransId ? [{ name: gap, of: node.sibTransId }] : []),
  ])

/**
 * The presentation PowerPoint makes of a diagram's points under one of these definitions,
 * node for node: the form in which it keeps a picture when it reads the file.
 */
export function pictureLayoutPresTree(
  layout: PictureLayoutKey,
  tree: readonly DgmDataNode[],
  doc: string,
): PresNode {
  if (layout === 'verticalPictureAccentList')
    return {
      name: 'plates',
      of: doc,
      vars: ROOT,
      shows: [doc],
      children: rows(tree, 'plateGap', (n) => ({
        name: 'plateRow',
        of: n.modelId,
        children: [
          { name: 'plate', of: n.modelId, label: 'node1', vars: BULLET, shows: all(n) },
          { name: 'photo', of: n.modelId, label: 'fgImgPlace1', photo: true },
        ],
      })),
    }
  if (layout === 'continuousPictureList')
    return {
      name: 'strip',
      of: doc,
      vars: ROOT,
      shows: [doc],
      children: [
        {
          name: 'pillars',
          of: doc,
          children: rows(tree, 'pillarGap', (n) => ({
            name: 'pillar',
            of: n.modelId,
            children: [
              { name: 'pillarBack', of: n.modelId, label: 'node1' },
              { name: 'caption', of: n.modelId, label: 'node1', vars: BULLET, shows: all(n) },
              { name: 'photo', of: n.modelId, label: 'fgImgPlace1', photo: true },
            ],
          })),
        },
        { name: 'bothWays', of: doc, label: 'fgShp' },
      ],
    }
  if (layout === 'bendingPictureAccentList')
    return {
      name: 'tiles',
      of: doc,
      vars: ROOT,
      shows: [doc],
      children: rows(tree, 'tileGap', (n) => ({
        name: 'tile',
        of: n.modelId,
        children: [
          {
            name: 'listedIn',
            of: n.modelId,
            label: 'fgAcc1',
            vars: BULLET,
            shows: (n.children ?? []).flatMap(all),
          },
          { name: 'bar', of: n.modelId, label: 'alignNode1' },
          { name: 'title', of: n.modelId, label: 'alignNode1', vars: BULLET, shows: [n.modelId] },
          { name: 'corner', of: n.modelId, label: 'alignAccFollowNode1', photo: true },
        ],
      })),
    }
  const shown = tree.slice(0, RADIAL.most)
  return {
    name: 'radial',
    of: doc,
    vars: `<dgm:chMax val="${RADIAL.most}"/>${ROOT}`,
    shows: [doc],
    children: [
      { name: 'reach', of: doc },
      ...shown.map((_n, j) => ({
        name: `spoke${shown.length}to${j + 1}`,
        of: doc,
        label: 'parChTrans1D2',
      })),
      { name: 'hub', of: doc, label: 'node1', photo: true },
      ...shown.map((n, j) => ({
        name: `around${j + 1}`,
        of: doc,
        label: 'node1',
        vars: BULLET,
        shows: all(n),
      })),
    ],
  }
}
