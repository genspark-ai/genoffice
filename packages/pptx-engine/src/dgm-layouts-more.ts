/**
 * The second set of this app's diagram layouts. Each is written here from the diagram layout
 * language as ECMA-376 states it; its numbers are proportions measured on what PowerPoint draws
 * for the layout of the same name with three items. What those measurements do not cover (more
 * items, items under items, other frames) is this app's own choice, and the geometry here is
 * what PowerPoint was then seen to lay these definitions out as.
 */
import {
  blank,
  byDirection,
  constr,
  fitUnderPt,
  forEachItem,
  gapAfter,
  ifHasUnder,
  nodeText,
  NO_SHAPE,
  oneSize,
  place,
  placesByDirection,
  plainNode,
  rootNode,
  ROUND,
  shape,
  textNode,
  UNDER,
  underText,
  type Box,
  type Face,
  type LaidShape,
} from './dgm-layout-kit'
import type { RestLayoutKey } from './dgm-layouts-rest'
import {
  fitTextPt,
  nodeLines,
  textBox,
  type DgmDataNode,
  type DgmLayoutKey,
  type TextLine,
} from './dgm-model'

export type MoreLayoutKey = Exclude<
  DgmLayoutKey,
  | 'basicProcess'
  | 'verticalBulletList'
  | 'basicCycle'
  | 'basicMatrix'
  | 'basicVenn'
  | 'basicPyramid'
  | RestLayoutKey
>

// nodes and the row of them in the middle of their box, as Basic Process has them
const CENTRED =
  '<dgm:param type="nodeVertAlign" val="mid"/><dgm:param type="vertAlign" val="mid"/>' +
  '<dgm:param type="horzAlign" val="ctr"/>'
const DOWN = '<dgm:alg type="lin"><dgm:param type="linDir" val="fromT"/></dgm:alg>'
export const ACROSS = `<dgm:alg type="lin">${CENTRED}</dgm:alg>`
export const ACROSS_FROM_RIGHT = `<dgm:alg type="lin"><dgm:param type="linDir" val="fromR"/>${CENTRED}</dgm:alg>`
export const HOLDER = `${NO_SHAPE}<dgm:presOf/>`

export const constrLst = (...c: string[]): string => `<dgm:constrLst>${c.join('')}</dgm:constrLst>`

/** A node that holds others, laid out by `alg` */
export const holder = (name: string, alg: string, constraints: string, body: string): string =>
  `<dgm:layoutNode name="${name}">${alg}${HOLDER}${constraints}<dgm:ruleLst/>${body}</dgm:layoutNode>`

export const COMPOSITE = '<dgm:alg type="composite"/>'

export const own = (node: DgmDataNode): TextLine[] => [nodeLines(node)[0]!]
const under = (node: DgmDataNode): TextLine[] => nodeLines(node).slice(1)
export const size = (b: Box): { cx: number; cy: number } => ({ cx: b.cx, cy: b.cy })

// Vertical Block List, by what PowerPoint's draws: the items share the frame's height with
// 0.05 of an item between two, and an item's block is 0.36 of the frame wide, in the middle
// when nothing is under the item. Here what is under it is listed in a box beside the block.
const BLOCKS = {
  gap: 0.05,
  block: 0.36,
  alone: 0.32,
  under: { l: 0.36, t: 0.1, w: 0.64, h: 0.8 },
  margin: { l: 0.3, r: 0.3, t: 0.15, b: 0.15 },
  underMargin: 0.3,
}

function verticalBlockListLayoutNode(): string {
  const row = holder(
    'row',
    COMPOSITE,
    ifHasUnder(
      'rowPlaces',
      placesByDirection(
        { block: { l: 0, t: 0, w: BLOCKS.block, h: 1 }, beside: BLOCKS.under },
        '',
        'Row',
      ),
      constrLst(place('block', { l: BLOCKS.alone, t: 0, w: BLOCKS.block, h: 1 })),
    ),
    textNode('block', {
      label: 'node1',
      shape: shape('roundRect'),
      of: 'self',
      margin: BLOCKS.margin,
    }) +
      ifHasUnder(
        'rowBeside',
        textNode('beside', {
          label: 'alignAccFollowNode1',
          shape: shape('rect'),
          of: 'des',
          margin: BLOCKS.underMargin,
          params: UNDER,
        }),
      ),
  )
  return rootNode(
    'blocks',
    DOWN +
      HOLDER +
      constrLst(
        constr('w', { on: 'row', ref: 'w' }),
        constr('h', { on: 'row', ref: 'h' }),
        constr('h', { on: 'rowGap', ref: 'h', of: 'row', fact: BLOCKS.gap }),
        oneSize('block'),
        oneSize('beside'),
      ) +
      '<dgm:ruleLst/>' +
      forEachItem('rows', row + gapAfter('rowGap')),
  )
}

function verticalBlockList(
  tree: readonly DgmDataNode[],
  cx: number,
  cy: number,
  face: Face,
): LaidShape[] {
  const n = tree.length
  const h = cy / (n + BLOCKS.gap * (n - 1))
  const rows = tree.map((node, i) => {
    const y = i * h * (1 + BLOCKS.gap)
    const has = !!node.children?.length
    return {
      block: { x: (has ? 0 : BLOCKS.alone) * cx, y, cx: BLOCKS.block * cx, cy: h },
      beside: {
        x: BLOCKS.under.l * cx,
        y: y + BLOCKS.under.t * h,
        cx: BLOCKS.under.w * cx,
        cy: BLOCKS.under.h * h,
      },
    }
  })
  const blockPt = fitTextPt(
    tree.map(own),
    (_s, i) => size(textBox(rows[i]!.block, ROUND)),
    BLOCKS.margin,
    face,
  )
  const besidePt = fitUnderPt(
    tree.map((node, i) => ({ lines: under(node), box: rows[i]!.beside })),
    BLOCKS.underMargin,
    face,
  )
  return tree.flatMap((node, i): LaidShape[] => [
    {
      kind: 'node',
      prst: 'roundRect',
      item: i,
      ...rows[i]!.block,
      text: nodeText(own(node), blockPt, textBox(rows[i]!.block, ROUND), BLOCKS.margin),
    },
    ...(node.children?.length
      ? [
          {
            kind: 'pale' as const,
            prst: 'rect',
            item: i,
            ...rows[i]!.beside,
            text: underText(under(node), besidePt, rows[i]!.beside, BLOCKS.underMargin),
          },
        ]
      : []),
  ])
}

// Horizontal Bullet List, by what PowerPoint's draws: columns side by side, 0.14 of a column
// apart, each a heading 0.4 of its width high over a box as high as the column is wide. A
// column that would be taller than the frame is as tall as the frame, and as wide as before.
const COLUMNS = {
  gap: 0.14,
  aspect: 1.4,
  heading: 0.4 / 1.4,
  margin: { l: 0.3, r: 0.3, t: 0.15, b: 0.15 },
  underMargin: 0.3,
}

function horizontalBulletListLayoutNode(): string {
  const column = holder(
    'column',
    COMPOSITE,
    constrLst(
      constr('h', { ref: 'w', fact: COLUMNS.aspect }),
      place('heading', { l: 0, t: 0, w: 1, h: COLUMNS.heading }),
      place('listed', { l: 0, t: COLUMNS.heading, w: 1, h: 1 - COLUMNS.heading }),
    ),
    textNode('heading', {
      label: 'alignNode1',
      shape: shape('rect'),
      of: 'self',
      margin: COLUMNS.margin,
    }) +
      textNode('listed', {
        label: 'alignAccFollowNode1',
        shape: shape('rect'),
        of: 'des',
        margin: COLUMNS.underMargin,
        params: UNDER,
      }),
  )
  return rootNode(
    'columns',
    byDirection(ACROSS, ACROSS_FROM_RIGHT) +
      HOLDER +
      constrLst(
        constr('w', { on: 'column', ref: 'w' }),
        constr('w', { on: 'columnGap', ref: 'w', of: 'column', fact: COLUMNS.gap }),
        oneSize('heading'),
        oneSize('listed'),
      ) +
      '<dgm:ruleLst/>' +
      forEachItem('items', column + gapAfter('columnGap')),
  )
}

function horizontalBulletList(
  tree: readonly DgmDataNode[],
  cx: number,
  cy: number,
  face: Face,
): LaidShape[] {
  const n = tree.length
  const w = cx / (n + COLUMNS.gap * (n - 1))
  const h = Math.min(w * COLUMNS.aspect, cy)
  const y0 = (cy - h) / 2
  const headH = h * COLUMNS.heading
  const at = tree.map((_node, i) => {
    const x = i * w * (1 + COLUMNS.gap)
    return {
      heading: { x, y: y0, cx: w, cy: headH },
      listed: { x, y: y0 + headH, cx: w, cy: h - headH },
    }
  })
  const headPt = fitTextPt(tree.map(own), (_s, i) => size(at[i]!.heading), COLUMNS.margin, face)
  const listPt = fitUnderPt(
    tree.map((node, i) => ({ lines: under(node), box: at[i]!.listed })),
    COLUMNS.underMargin,
    face,
  )
  return tree.flatMap((node, i): LaidShape[] => [
    {
      kind: 'node',
      prst: 'rect',
      item: i,
      ...at[i]!.heading,
      text: nodeText(own(node), headPt, at[i]!.heading, COLUMNS.margin),
    },
    {
      kind: 'pale',
      prst: 'rect',
      item: i,
      ...at[i]!.listed,
      ...(node.children?.length
        ? { text: underText(under(node), listPt, at[i]!.listed, COLUMNS.underMargin) }
        : {}),
    },
  ])
}

// Chevron List, by what PowerPoint's draws: the items share the frame's height with 0.14 of
// an item between two, and an item's chevron is two and a half times as long as it is high,
// in the middle of its row. PowerPoint gives a chevron its length by the frame's whole height
// before the rows share it: one that would then be longer than the frame is as long as the
// frame. What is under an item is listed in its chevron.
const CHEVRONS = { gap: 0.14, length: 2.5, margin: { l: 0.1, r: 0, t: 0.05, b: 0.05 } }

function chevronListLayoutNode(): string {
  const row = holder(
    'chevronRow',
    ACROSS,
    constrLst(
      constr('h', { on: 'lead', ref: 'h' }),
      constr('w', { on: 'lead', ref: 'h', fact: CHEVRONS.length }),
    ),
    textNode('lead', {
      label: 'node1',
      shape: byDirection(shape('chevron'), shape('chevron', [], 180), 'Lead'),
      of: 'desOrSelf',
      margin: CHEVRONS.margin,
      turn: 'LeadText',
    }),
  )
  return rootNode(
    'chevronRows',
    DOWN +
      HOLDER +
      constrLst(
        constr('w', { on: 'chevronRow', ref: 'w' }),
        constr('h', { on: 'chevronRow', ref: 'h' }),
        constr('h', { on: 'chevronRowGap', ref: 'h', of: 'chevronRow', fact: CHEVRONS.gap }),
        oneSize('lead'),
      ) +
      '<dgm:ruleLst/>' +
      forEachItem('items', row + gapAfter('chevronRowGap')),
  )
}

/** What a chevron gives text: its box less the depth of its point at each end */
const chevronText = (b: Box): Box => {
  const depth = Math.min(b.cx, b.cy) / 2
  return b.cx > b.cy ? { x: b.x + depth, y: b.y, cx: b.cx - 2 * depth, cy: b.cy } : b
}

function chevronList(
  tree: readonly DgmDataNode[],
  cx: number,
  cy: number,
  face: Face,
): LaidShape[] {
  const n = tree.length
  const h = cy / (n + CHEVRONS.gap * (n - 1))
  const w = CHEVRONS.length * cy > cx ? cx : CHEVRONS.length * h
  const boxes = tree.map((_node, i) => ({
    x: (cx - w) / 2,
    y: i * h * (1 + CHEVRONS.gap),
    cx: w,
    cy: h,
  }))
  const lines = tree.map(nodeLines)
  const sizePt = fitTextPt(lines, (_s, i) => size(chevronText(boxes[i]!)), CHEVRONS.margin, face)
  return boxes.map((box, i): LaidShape => ({
    kind: 'node',
    prst: 'chevron',
    item: i,
    ...box,
    text: nodeText(lines[i]!, sizePt, chevronText(box), CHEVRONS.margin),
  }))
}

// Vertical Chevron List, by what PowerPoint's draws: chevrons that point down, 0.7 as wide as
// high, each lapping the next by a tenth of its height, and beside each a box 0.65 of its
// height that reaches the frame's right side. The text of a chevron has the 0.3 of its height
// between its notch and its point.
const POINTERS = { lap: 0.1, width: 0.7, beside: 0.65, text: 0.3, margin: 0.05, underMargin: 0.3 }

function verticalChevronListLayoutNode(): string {
  const upright = [
    constr('t', { on: 'pointer', ref: 'h', fact: 0 }),
    constr('w', { on: 'pointer', ref: 'h', fact: POINTERS.width }),
    constr('h', { on: 'pointer', ref: 'h' }),
    constr('t', { on: 'alongside', ref: 'h', fact: 0 }),
    constr('h', { on: 'alongside', ref: 'h', fact: POINTERS.beside }),
  ]
  const step = holder(
    'step',
    COMPOSITE,
    byDirection(
      constrLst(
        constr('l', { on: 'pointer', ref: 'w', fact: 0 }),
        ...upright,
        constr('l', { on: 'alongside', ref: 'h', fact: POINTERS.width }),
        constr('r', { on: 'alongside', ref: 'w' }),
      ),
      // the chevron's width goes by the step's height, so the box ends where the chevron begins
      constrLst(
        constr('r', { on: 'pointer', ref: 'w' }),
        ...upright,
        constr('l', { on: 'alongside', ref: 'w', fact: 0 }),
        constr('r', { on: 'alongside', ref: 'l', of: 'pointer' }),
      ),
      'Step',
    ),
    textNode('pointer', {
      label: 'alignNode1',
      shape: shape('chevron', [], 90),
      of: 'self',
      margin: POINTERS.margin,
    }) +
      textNode('alongside', {
        label: 'fgAcc1',
        shape: shape('rect'),
        of: 'des',
        margin: POINTERS.underMargin,
        params: UNDER,
      }),
  )
  return rootNode(
    'pointers',
    DOWN +
      HOLDER +
      constrLst(
        constr('w', { on: 'step', ref: 'w' }),
        constr('h', { on: 'step', ref: 'h' }),
        constr('h', { on: 'stepLap', ref: 'h', of: 'step', fact: -POINTERS.lap }),
        oneSize('pointer'),
        oneSize('alongside'),
      ) +
      '<dgm:ruleLst/>' +
      forEachItem('items', step + gapAfter('stepLap')),
  )
}

function verticalChevronList(
  tree: readonly DgmDataNode[],
  cx: number,
  cy: number,
  face: Face,
): LaidShape[] {
  const n = tree.length
  const h = cy / (n - POINTERS.lap * (n - 1))
  const w = POINTERS.width * h
  const at = tree.map((_node, i) => {
    const y = i * h * (1 - POINTERS.lap)
    return {
      // the chevron's box before it is turned a quarter round its middle
      pointer: { x: w / 2 - h / 2, y: y + h / 2 - w / 2, cx: h, cy: w },
      text: { x: 0, y: y + (h * (1 - POINTERS.text)) / 2, cx: w, cy: h * POINTERS.text },
      beside: { x: w, y, cx: Math.max(cx - w, 0), cy: h * POINTERS.beside },
    }
  })
  const pointerPt = fitTextPt(tree.map(own), (_s, i) => size(at[i]!.text), POINTERS.margin, face)
  const besidePt = fitUnderPt(
    tree.map((node, i) => ({ lines: under(node), box: at[i]!.beside })),
    POINTERS.underMargin,
    face,
  )
  return tree.flatMap((node, i): LaidShape[] => [
    {
      kind: 'node',
      prst: 'chevron',
      item: i,
      rot: 90,
      ...at[i]!.pointer,
      text: { ...nodeText(own(node), pointerPt, at[i]!.text, POINTERS.margin), rot: -90 },
    },
    {
      kind: 'light',
      prst: 'rect',
      item: i,
      ...at[i]!.beside,
      ...(node.children?.length
        ? { text: underText(under(node), besidePt, at[i]!.beside, POINTERS.underMargin) }
        : {}),
    },
  ])
}

// Continuous Block Process, by what PowerPoint's draws: an arrow 0.85 of the frame wide and
// all of it high, and on it blocks 0.3 of the frame wide and 0.4 of it high, 0.0537 of a block
// apart. Here more blocks than fit at that width share the frame's width.
const BAND = {
  arrow: { l: 0.075, t: 0, w: 0.85, h: 1 },
  flow: { l: 0, t: 0.3, w: 1, h: 0.4 },
  block: 0.3,
  gap: 0.0537,
  margin: 0.3,
}

function continuousBlockProcessLayoutNode(): string {
  const flow = holder(
    'flow',
    byDirection(ACROSS, ACROSS_FROM_RIGHT, 'Flow'),
    constrLst(
      constr('w', { on: 'stage', ref: 'w', fact: BAND.block }),
      constr('h', { on: 'stage', ref: 'h' }),
      constr('w', { on: 'stageGap', ref: 'w', of: 'stage', fact: BAND.gap }),
    ),
    forEachItem(
      'stages',
      textNode('stage', {
        label: 'node1',
        shape: shape('roundRect'),
        of: 'desOrSelf',
        margin: BAND.margin,
      }) + gapAfter('stageGap'),
    ),
  )
  return rootNode(
    'band',
    COMPOSITE +
      HOLDER +
      constrLst(place('sweep', BAND.arrow), place('flow', BAND.flow), oneSize('stage')) +
      '<dgm:ruleLst/>' +
      plainNode('sweep', byDirection(shape('rightArrow'), shape('leftArrow')), 'bgShp') +
      flow,
  )
}

function continuousBlockProcess(
  tree: readonly DgmDataNode[],
  cx: number,
  cy: number,
  face: Face,
): LaidShape[] {
  const n = tree.length
  const w = Math.min(BAND.block * cx, cx / (n + BAND.gap * (n - 1)))
  const x0 = (cx - w * (n + BAND.gap * (n - 1))) / 2
  const boxes = tree.map((_node, i) => ({
    x: x0 + i * w * (1 + BAND.gap),
    y: BAND.flow.t * cy,
    cx: w,
    cy: BAND.flow.h * cy,
  }))
  const lines = tree.map(nodeLines)
  const sizePt = fitTextPt(lines, (_s, i) => size(textBox(boxes[i]!, ROUND)), BAND.margin, face)
  return [
    {
      kind: 'back',
      prst: 'rightArrow',
      x: BAND.arrow.l * cx,
      y: 0,
      cx: BAND.arrow.w * cx,
      cy,
    },
    ...boxes.map((box, i): LaidShape => ({
      kind: 'node',
      prst: 'roundRect',
      item: i,
      ...box,
      text: nodeText(lines[i]!, sizePt, textBox(box, ROUND), BAND.margin),
    })),
  ]
}

// Pyramid List, by what PowerPoint's draws: a triangle 0.8696 of the frame wide and all of it
// high, and from its middle line to the frame's right side a box for each item, in the 0.8 of
// the height that starts 0.1 down, each followed by a space an eighth of its height.
const PYRAMID_LIST = {
  triangle: { l: 0, t: 0, w: 0.8696, h: 1 },
  stack: { l: 0.4348, t: 0.1, w: 0.5652, h: 0.8 },
  gap: 0.125,
  margin: 0.3,
}

function pyramidListLayoutNode(): string {
  const stack = holder(
    'stack',
    DOWN,
    constrLst(
      constr('w', { on: 'shelf', ref: 'w' }),
      constr('h', { on: 'shelf', ref: 'h' }),
      constr('h', { on: 'shelfGap', ref: 'h', of: 'shelf', fact: PYRAMID_LIST.gap }),
    ),
    forEachItem(
      'shelves',
      textNode('shelf', {
        label: 'fgAcc1',
        shape: shape('roundRect'),
        of: 'desOrSelf',
        margin: PYRAMID_LIST.margin,
      }) + plainNode('shelfGap'),
    ),
  )
  return rootNode(
    'pyramidList',
    COMPOSITE +
      HOLDER +
      placesByDirection(
        { triangle: PYRAMID_LIST.triangle, stack: PYRAMID_LIST.stack },
        oneSize('shelf'),
      ) +
      '<dgm:ruleLst/>' +
      plainNode('triangle', shape('triangle'), 'node1') +
      stack,
  )
}

function pyramidList(
  tree: readonly DgmDataNode[],
  cx: number,
  cy: number,
  face: Face,
): LaidShape[] {
  const n = tree.length
  const s = PYRAMID_LIST.stack
  const h = (s.h * cy) / (n * (1 + PYRAMID_LIST.gap))
  const boxes = tree.map((_node, i) => ({
    x: s.l * cx,
    y: s.t * cy + i * h * (1 + PYRAMID_LIST.gap),
    cx: s.w * cx,
    cy: h,
  }))
  const lines = tree.map(nodeLines)
  const sizePt = fitTextPt(
    lines,
    (_s, i) => size(textBox(boxes[i]!, ROUND)),
    PYRAMID_LIST.margin,
    face,
  )
  return [
    {
      kind: 'node',
      prst: 'triangle',
      label: 'node1',
      x: 0,
      y: 0,
      cx: PYRAMID_LIST.triangle.w * cx,
      cy,
    },
    ...boxes.map((box, i): LaidShape => ({
      kind: 'light',
      prst: 'roundRect',
      item: i,
      ...box,
      text: nodeText(lines[i]!, sizePt, textBox(box, ROUND), PYRAMID_LIST.margin),
    })),
  ]
}

export const MORE_LAYOUT_NODES: Record<MoreLayoutKey, () => string> = {
  verticalBlockList: verticalBlockListLayoutNode,
  horizontalBulletList: horizontalBulletListLayoutNode,
  chevronList: chevronListLayoutNode,
  verticalChevronList: verticalChevronListLayoutNode,
  continuousBlockProcess: continuousBlockProcessLayoutNode,
  pyramidList: pyramidListLayoutNode,
}

const LAY_OUT: Record<
  MoreLayoutKey,
  (tree: readonly DgmDataNode[], cx: number, cy: number, face: Face) => LaidShape[]
> = {
  verticalBlockList,
  horizontalBulletList,
  chevronList,
  verticalChevronList,
  continuousBlockProcess,
  pyramidList,
}

export const isMoreLayout = (key: DgmLayoutKey): key is MoreLayoutKey => key in LAY_OUT

export const layOutMore = (
  layout: MoreLayoutKey,
  tree: readonly DgmDataNode[],
  cx: number,
  cy: number,
  face: Face,
): LaidShape[] => LAY_OUT[layout](tree.length ? tree : blank(1), cx, cy, face)
