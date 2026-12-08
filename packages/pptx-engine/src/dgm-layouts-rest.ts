/**
 * The third set of this app's diagram layouts. Each is written here from the diagram layout
 * language as ECMA-376 states it; its numbers are proportions measured on what PowerPoint draws
 * for the layout of the same name. What those measurements do not cover (more items, items
 * under items, other frames) is this app's own choice.
 */
import { layoutHierTree, type HierTreeNode } from './dgm-hier'
import {
  blank,
  constr,
  forEachItem,
  gapAfter,
  BULLETS,
  fact,
  linkShape,
  nodeText,
  NO_SHAPE,
  ONE_SIZE_FOR_ALL,
  oneSize,
  place,
  plainNode,
  rootNode,
  shape,
  SHRINK,
  textNode,
  type Box,
  type Face,
  type LaidShape,
  type Sides,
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
import { byDirection, mirrored, placesByDirection, turnedMargins } from './dgm-layout-kit'
import type { PictureLayoutKey } from './dgm-layouts-pics'
import {
  fitTextPt,
  nodeLines,
  textBox,
  type DgmStyleLabel,
  type DgmDataNode,
  type TextLine,
} from './dgm-model'

export type RestLayoutKey =
  | PictureLayoutKey
  | 'basicTimeline'
  | 'targetList'
  | 'basicTarget'
  | 'hierarchyList'
  | 'organizationChart'

type OwnRestKey = Exclude<RestLayoutKey, PictureLayoutKey>

export const FULL = { l: 0, t: 0, w: 1, h: 1 }
export const LEFT =
  '<dgm:param type="parTxLTRAlign" val="l"/><dgm:param type="parTxRTLAlign" val="r"/>'

/** A box that is not drawn: only its text is */
export const UNSEEN = '<dgm:shape type="rect" r:blip="" hideGeom="1"><dgm:adjLst/></dgm:shape>'

// Basic Timeline, by what PowerPoint's draws: a notched arrow across the frame, 0.4 of it
// high, and along the first 0.9 of it a point for each item, 0.05 of a point apart: a dot a
// tenth of the frame's height on the middle line, and the item's text over the arrow for the
// odd items and under it for the even ones, in a box 0.4 of the frame high. PowerPoint puts a
// composite where the shapes in it are, so each point has a node without a shape over the
// whole of it, which holds the text and the dot to their places.
const TIMELINE = {
  arrow: { l: 0, t: 0.3, w: 1, h: 0.4 },
  points: 0.9,
  gap: 0.05,
  text: 0.4,
  dot: 0.1,
  margin: 0.56,
}

function basicTimelineLayoutNode(): string {
  const point = (side: 'Above' | 'Below'): string =>
    holder(
      `point${side}`,
      COMPOSITE,
      constrLst(
        place(`span${side}`, FULL),
        place(`name${side}`, {
          l: 0,
          t: side === 'Above' ? 0 : 1 - TIMELINE.text,
          w: 1,
          h: TIMELINE.text,
        }),
        constr('w', { on: `dot${side}`, ref: 'h', fact: TIMELINE.dot }),
        constr('h', { on: `dot${side}`, ref: 'h', fact: TIMELINE.dot }),
        constr('ctrX', { on: `dot${side}`, ref: 'w', fact: 0.5 }),
        constr('ctrY', { on: `dot${side}`, ref: 'h', fact: 0.5 }),
      ),
      plainNode(`span${side}`) +
        textNode(`name${side}`, {
          label: 'revTx',
          shape: shape('rect'),
          of: 'desOrSelf',
          margin: TIMELINE.margin,
          params: `<dgm:param type="txAnchorVert" val="${side === 'Above' ? 'b' : 't'}"/>`,
        }) +
        plainNode(`dot${side}`, shape('ellipse'), 'node1'),
    )
  const points = holder(
    'points',
    byDirection(ACROSS, ACROSS_FROM_RIGHT, 'Points'),
    constrLst(
      ...(['Above', 'Below'] as const).flatMap((side) => [
        constr('w', { on: `point${side}`, ref: 'w' }),
        constr('h', { on: `point${side}`, ref: 'h' }),
      ]),
      constr('w', { on: 'pointGap', ref: 'w', of: 'pointAbove', fact: TIMELINE.gap }),
    ),
    forEachItem(
      'items',
      '<dgm:choose name="side"><dgm:if name="odd" axis="self" ptType="node" func="posOdd" op="equ" val="1">' +
        `${point('Above')}</dgm:if><dgm:else name="even">${point('Below')}</dgm:else></dgm:choose>` +
        gapAfter('pointGap'),
    ),
  )
  return rootNode(
    'timeline',
    COMPOSITE +
      HOLDER +
      placesByDirection(
        { line: TIMELINE.arrow, points: { l: 0, t: 0, w: TIMELINE.points, h: 1 } },
        ONE_SIZE_FOR_ALL,
      ) +
      '<dgm:ruleLst/>' +
      plainNode(
        'line',
        byDirection(shape('notchedRightArrow'), shape('notchedRightArrow', [], 180), 'Line'),
        'bgShp',
      ) +
      points,
  )
}

function basicTimeline(
  tree: readonly DgmDataNode[],
  cx: number,
  cy: number,
  face: Face,
): LaidShape[] {
  const n = tree.length
  const w = (TIMELINE.points * cx) / (n + TIMELINE.gap * (n - 1))
  const boxes = tree.map((_node, i) => ({
    x: i * w * (1 + TIMELINE.gap),
    y: i % 2 ? (1 - TIMELINE.text) * cy : 0,
    cx: w,
    cy: TIMELINE.text * cy,
  }))
  const lines = tree.map(nodeLines)
  const sizePt = fitTextPt(lines, (_s, i) => size(boxes[i]!), TIMELINE.margin, face)
  const d = TIMELINE.dot * cy
  return [
    {
      kind: 'back',
      prst: 'notchedRightArrow',
      x: 0,
      y: TIMELINE.arrow.t * cy,
      cx,
      cy: TIMELINE.arrow.h * cy,
    },
    ...boxes.flatMap((box, i): LaidShape[] => [
      {
        kind: 'detail',
        prst: 'rect',
        item: i,
        ...box,
        text: {
          ...nodeText(lines[i]!, sizePt, box, TIMELINE.margin),
          // PowerPoint sets a name with something under it from the top on either side
          anchor: i % 2 || lines[i]!.length > 1 ? 't' : 'b',
        },
      },
      {
        kind: 'node',
        prst: 'ellipse',
        item: i,
        x: box.x + (w - d) / 2,
        y: (cy - d) / 2,
        cx: d,
        cy: d,
      },
    ]),
  ]
}

// Target List and Basic Target place every shape by the number of items, which the layout
// language has no arithmetic for: each count up to `most` has its own places.
export interface Placed {
  name: string
  l: number
  t: number
  w: number
  h: number
}
export interface Places {
  /** width over height */
  ar: number
  at: Placed[]
}

/** A composite whose shape and places go by the number of items: in a mirror right to left */
export function compositeByCount(most: number, places: (n: number) => Places): string {
  const placed = (n: number): string => {
    const { ar, at } = places(n)
    const list = (turn: boolean): string =>
      `<dgm:constrLst>${at.map((p) => place(p.name, turn ? mirrored(p) : p)).join('')}${ONE_SIZE_FOR_ALL}</dgm:constrLst>`
    return (
      `<dgm:alg type="composite"><dgm:param type="ar" val="${fact(ar)}"/></dgm:alg>${NO_SHAPE}<dgm:presOf/>` +
      `${byDirection(list(false), list(true), String(n))}<dgm:ruleLst/>`
    )
  }
  const counts = Array.from({ length: most - 1 }, (_v, i) => i + 1)
  return (
    '<dgm:choose name="count">' +
    counts
      .map(
        (n) =>
          `<dgm:if name="has${n}" axis="ch" ptType="node" func="cnt" op="equ" val="${n}">${placed(n)}</dgm:if>`,
      )
      .join('') +
    `<dgm:else name="has${most}">${placed(most)}</dgm:else></dgm:choose>`
  )
}

/** What is drawn only when the `i`th item is there */
export const whenItem = (group: string, i: number, body: string): string =>
  `<dgm:choose name="${group}Shown${i}"><dgm:if name="${group}Item${i}" axis="ch" ptType="node" func="cnt" op="gte" val="${i}">` +
  `${body}</dgm:if></dgm:choose>`

/** The text of the `i`th item and of what is under it */
export const itemText = (
  name: string,
  i: number,
  margin: number | Sides,
  params = '',
  look: { label: DgmStyleLabel; shape: string } = { label: 'revTx', shape: shape('rect') },
  turn?: string,
): string =>
  `<dgm:layoutNode name="${name}" styleLbl="${look.label}">${BULLETS}` +
  `${params ? `<dgm:alg type="tx">${params}</dgm:alg>` : '<dgm:alg type="tx"/>'}${look.shape}` +
  `<dgm:presOf axis="ch desOrSelf" ptType="node node" st="${i} 1" cnt="1 0"/>` +
  `${turnedMargins(margin, '', turn)}${SHRINK}</dgm:layoutNode>`

export const countedRoot = (name: string, most: number, body: string): string =>
  `<dgm:layoutNode name="${name}"><dgm:varLst><dgm:chMax val="${most}"/>` +
  `<dgm:dir/><dgm:resizeHandles val="exact"/></dgm:varLst>${body}</dgm:layoutNode>`

/** The places of a count in a frame, which holds the composite in its middle */
export function inFrame(places: Places, cx: number, cy: number): Map<string, Box> {
  const h = Math.min(cy, cx / places.ar)
  const w = h * places.ar
  const x0 = (cx - w) / 2
  const y0 = (cy - h) / 2
  return new Map(
    places.at.map((p) => [p.name, { x: x0 + p.l * w, y: y0 + p.t * h, cx: p.w * w, cy: p.h * h }]),
  )
}

// Target List, by what PowerPoint's draws for three items: a box five wide and three high;
// the left halves of circles, the largest as high as the box and the smallest 0.3 of it, each
// starting 0.3 of the box lower than the one before and all on one upright line; and from that
// line to the right side a panel for each, as high as its half circle, with the item's text
// in the top 0.3. Here the rows of any count share 0.9 of the box and the smallest half
// circle is one row high.
const TARGET_LIST = { most: 7, ar: 5 / 3, rows: 0.9, margin: 0.3 }

function targetListPlaces(n: number): Places {
  const wide = TARGET_LIST.ar
  const row = TARGET_LIST.rows / n
  const l = 0.5 / wide
  const at = Array.from({ length: n }, (_v, i): Placed[] => {
    const d = n > 1 ? 1 - (i * (1 - row)) / (n - 1) : 1
    const t = i * row
    return [
      { name: `band${i + 1}`, l: (1 - d) / 2 / wide, t, w: d / wide, h: d },
      { name: `panel${i + 1}`, l, t, w: 1 - l, h: d },
      { name: `title${i + 1}`, l, t, w: 1 - l, h: row },
    ]
  }).flat()
  return { ar: wide, at }
}

function targetListLayoutNode(): string {
  const rows = Array.from({ length: TARGET_LIST.most }, (_v, k) =>
    whenItem(
      'row',
      k + 1,
      plainNode(
        `band${k + 1}`,
        byDirection(shape('pie', [90, 270]), shape('pie', [270, 90]), `Band${k + 1}`),
        'node1',
      ) +
        plainNode(`panel${k + 1}`, shape('rect'), 'fgAcc1') +
        itemText(`title${k + 1}`, k + 1, TARGET_LIST.margin),
    ),
  )
  return countedRoot(
    'targetList',
    TARGET_LIST.most,
    compositeByCount(TARGET_LIST.most, targetListPlaces) + rows.join(''),
  )
}

function targetList(tree: readonly DgmDataNode[], cx: number, cy: number, face: Face): LaidShape[] {
  const shown = tree.slice(0, TARGET_LIST.most)
  const at = inFrame(targetListPlaces(shown.length), cx, cy)
  const lines = shown.map(nodeLines)
  const title = (i: number): Box => at.get(`title${i + 1}`)!
  const sizePt = fitTextPt(lines, (_s, i) => size(title(i)), TARGET_LIST.margin, face)
  return shown.flatMap((_node, i): LaidShape[] => [
    {
      kind: 'node',
      prst: 'pie',
      item: i,
      adjs: { adj1: 5400000, adj2: 16200000 },
      ...at.get(`band${i + 1}`)!,
    },
    { kind: 'light', prst: 'rect', item: i, ...at.get(`panel${i + 1}`)! },
    {
      kind: 'detail',
      prst: 'rect',
      item: i,
      ...title(i),
      text: nodeText(lines[i]!, sizePt, title(i), TARGET_LIST.margin),
    },
  ])
}

// Basic Target, by what PowerPoint's draws for three and for five items: a box five wide and
// four high; rings on one middle, 0.3 of the width from the left and 0.625 of the height
// down, the largest 0.6 of the width across and each next one smaller by two parts of as many
// as there are rings, less one; the first item is the innermost. The items' texts are in the
// last 0.3 of the width, one under another from the top, in 0.65625 of the height; from the
// middle of each a line 0.075 of the width long runs left, and on from there to the middle of
// the item's band, down and to the right of the rings' middle.
const TARGET = {
  most: 7,
  ar: 1.25,
  rings: 0.6,
  middle: { x: 0.3, y: 0.625 },
  names: { l: 0.7, w: 0.3, h: 0.65625 },
  lead: { l: 0.625, w: 0.075 },
  margin: { l: 0.56, r: 0.1, t: 0.1, b: 0.1 },
}

function basicTargetPlaces(n: number): Places {
  const high = 1 / TARGET.ar
  const at: Placed[] = []
  const nameH = TARGET.names.h / n
  for (let k = 1; k <= n; k++) {
    // widths are parts of the box's width, heights of its height
    const d = (TARGET.rings * (2 * k - 1)) / (2 * n - 1)
    const mid = (k - 0.5) * nameH
    const reach = ((TARGET.rings / 2) * (2 * k - 2)) / (2 * n - 1) / Math.SQRT2
    const x = TARGET.middle.x + reach
    const y = TARGET.middle.y + reach / high
    at.push(
      {
        name: `ring${k}`,
        l: TARGET.middle.x - d / 2,
        t: TARGET.middle.y - d / 2 / high,
        w: d,
        h: d / high,
      },
      { name: `name${k}`, l: TARGET.names.l, t: (k - 1) * nameH, w: TARGET.names.w, h: nameH },
      { name: `lead${k}`, l: TARGET.lead.l, t: mid, w: TARGET.lead.w, h: 0 },
      { name: `slant${k}`, l: x, t: mid, w: TARGET.lead.l - x, h: y - mid },
    )
  }
  return { ar: TARGET.ar, at }
}

function basicTargetLayoutNode(): string {
  const each = Array.from({ length: TARGET.most }, (_v, k) => k + 1)
  // the largest ring first, so that the smaller lie over it
  const rings = [...each]
    .reverse()
    .map((k) => whenItem('ring', k, plainNode(`ring${k}`, shape('ellipse'), 'node1')))
  const names = each.map((k) =>
    whenItem(
      'name',
      k,
      itemText(`name${k}`, k, TARGET.margin, LEFT, undefined, `Name${k}`) +
        plainNode(`lead${k}`, shape('line'), 'parChTrans1D2') +
        plainNode(
          `slant${k}`,
          byDirection(shape('lineInv'), shape('line'), `Slant${k}`),
          'parChTrans1D2',
        ),
    ),
  )
  return countedRoot(
    'target',
    TARGET.most,
    compositeByCount(TARGET.most, basicTargetPlaces) + rings.join('') + names.join(''),
  )
}

function basicTarget(
  tree: readonly DgmDataNode[],
  cx: number,
  cy: number,
  face: Face,
): LaidShape[] {
  const shown = tree.slice(0, TARGET.most)
  const at = inFrame(basicTargetPlaces(shown.length), cx, cy)
  const lines = shown.map(nodeLines)
  const name = (i: number): Box => at.get(`name${i + 1}`)!
  const sizePt = fitTextPt(lines, (_s, i) => size(name(i)), TARGET.margin, face)
  const rings = shown
    .map((_node, i): LaidShape => ({
      kind: 'node',
      prst: 'ellipse',
      item: i,
      ...at.get(`ring${i + 1}`)!,
    }))
    .reverse()
  return [
    ...rings,
    ...shown.flatMap((_node, i): LaidShape[] => [
      {
        kind: 'detail',
        prst: 'rect',
        item: i,
        ...name(i),
        text: { ...nodeText(lines[i]!, sizePt, name(i), TARGET.margin), fromLeft: true },
      },
      { kind: 'line', prst: 'line', item: i, ...at.get(`lead${i + 1}`)! },
      // the definition's shape is the line that rises; this app's renderer has only the one
      // that falls, so the drawing turns that one over
      { kind: 'line', prst: 'line', flipV: true, item: i, ...at.get(`slant${i + 1}`)! },
    ]),
  ]
}

// Hierarchy List, by what PowerPoint's draws: columns a quarter of a column apart; an item's
// box half as high as the column is wide; under it a box for each item under it, 0.8 of the
// column wide at its right, as high as the item's and a quarter of that below the one before;
// a line from a tenth of the column in, down and across to the middle of each of them. A
// column is laid out as a tree, so one scale holds for all the columns of a frame.
const HIERARCHY_LIST = {
  gap: 0.25,
  head: 0.5,
  // in column widths
  row: 0.625,
  leaf: { l: 0.2, w: 0.8, h: 0.5 },
  trunk: 0.1,
  corner: 0.1,
  margin: { l: 0.15, r: 0.15, t: 0.1, b: 0.1 },
}

const columnHeight = (under: number): number => HIERARCHY_LIST.head + HIERARCHY_LIST.row * under

const HIER_VARS =
  '<dgm:chPref val="1"/><dgm:dir/><dgm:animOne val="branch"/><dgm:animLvl val="lvl"/><dgm:resizeHandles/>'
const hierRow = (from: 'fromL' | 'fromR'): string =>
  `<dgm:alg type="hierChild"><dgm:param type="linDir" val="${from}"/><dgm:param type="chAlign" val="t"/></dgm:alg>`
const HIER_ROW = hierRow('fromL')
/** A row of items that starts at the right when the diagram runs right to left */
const hierRowByDirection = (tag: string): string => byDirection(HIER_ROW, hierRow('fromR'), tag)

interface Joint {
  from: string
  to: string
  begin: string
  end: string
  /** where the line bends, when not half way between the two nodes */
  bend?: 'beg'
}

/** A line that bends from one node to another, drawn under them */
const connectorAlg = (j: Joint, end: string): string =>
  '<dgm:alg type="conn"><dgm:param type="dim" val="1D"/><dgm:param type="connRout" val="bend"/>' +
  (j.bend ? `<dgm:param type="bendPt" val="${j.bend}"/>` : '') +
  `<dgm:param type="begPts" val="${j.begin}"/><dgm:param type="endPts" val="${end}"/>` +
  '<dgm:param type="begSty" val="noArr"/><dgm:param type="endSty" val="noArr"/>' +
  `<dgm:param type="srcNode" val="${j.from}"/><dgm:param type="dstNode" val="${j.to}"/></dgm:alg>`

// PowerPoint drops a layout that names a node twice, so a direction choice goes inside the node
const connector = (name: string, j: Joint, rtlEnd?: string): string =>
  `<dgm:layoutNode name="${name}" styleLbl="parChTrans1D2">` +
  (rtlEnd
    ? byDirection(
        connectorAlg(j, j.end),
        connectorAlg(j, rtlEnd),
        name[0]!.toUpperCase() + name.slice(1),
      )
    : connectorAlg(j, j.end)) +
  '<dgm:shape type="conn" r:blip="" zOrderOff="-99999"><dgm:adjLst/></dgm:shape>' +
  '<dgm:presOf axis="self"/><dgm:constrLst><dgm:constr type="begPad"/><dgm:constr type="endPad"/></dgm:constrLst>' +
  '<dgm:ruleLst/></dgm:layoutNode>'

function hierarchyListLayoutNode(): string {
  const H = HIERARCHY_LIST
  const box = shape('roundRect', [H.corner])
  // the line leaves the middle of a narrow box that is not drawn, at the item's left
  const top = holder(
    'top',
    COMPOSITE,
    placesByDirection(
      { head: FULL, stem: { l: 0, t: 0, w: 2 * H.trunk, h: 1 } },
      constr('h', { ref: 'w', fact: H.head }),
      'Top',
    ),
    textNode('head', { label: 'node1', shape: box, of: 'self', margin: H.margin }) +
      plainNode('stem', UNSEEN, 'node1'),
  )
  const twig = connector('twig', { from: 'stem', to: 'leaf', begin: 'bCtr', end: 'midL' }, 'midR')
  const leaf = textNode('leaf', {
    label: 'fgAcc1',
    shape: box,
    of: 'desOrSelf',
    margin: H.margin,
    own: constr('h', { ref: 'w', fact: H.leaf.h / H.leaf.w }),
  })
  const hung = (side: 'l' | 'r'): string =>
    `<dgm:alg type="hierChild"><dgm:param type="linDir" val="fromT"/><dgm:param type="chAlign" val="${side}"/></dgm:alg>`
  const rooted = (corner: 'tL' | 'tR'): string =>
    `<dgm:alg type="hierRoot"><dgm:param type="hierAlign" val="${corner}"/></dgm:alg>`
  const hang = holder(
    'hang',
    byDirection(hung('r'), hung('l'), 'Hang'),
    '<dgm:constrLst/>',
    `<dgm:forEach name="twigs" axis="ch" ptType="parTrans">${twig}</dgm:forEach>` +
      forEachItem('leaves', leaf),
  )
  const column = holder(
    'column',
    byDirection(rooted('tR'), rooted('tL'), 'Column'),
    '<dgm:constrLst/>',
    top + hang,
  )
  const byTop = (type: string, on: string, part: number): string =>
    `<dgm:constr type="${type}"${on ? ` for="des" forName="${on}"` : ''} refType="w" refFor="des" refForName="top" fact="${part}"/>`
  return (
    `<dgm:layoutNode name="hierarchyList"><dgm:varLst>${HIER_VARS}</dgm:varLst>${hierRowByDirection('')}${HOLDER}` +
    constrLst(
      '<dgm:constr type="w" for="des" forName="top" refType="w"/>',
      byTop('w', 'leaf', H.leaf.w),
      byTop('sibSp', '', H.gap),
      byTop('sibSp', 'hang', H.row - H.leaf.h),
      byTop('sp', 'column', H.row - H.leaf.h),
      ONE_SIZE_FOR_ALL,
    ) +
    `<dgm:ruleLst/>${forEachItem('columns', column)}</dgm:layoutNode>`
  )
}

function hierarchyList(
  tree: readonly DgmDataNode[],
  cx: number,
  cy: number,
  face: Face,
): LaidShape[] {
  const H = HIERARCHY_LIST
  const n = tree.length
  const kids = tree.map((node) => node.children ?? [])
  const tallest = Math.max(...kids.map((k) => columnHeight(k.length)))
  const w = Math.min(cx / (n + H.gap * (n - 1)), cy / tallest)
  const x0 = (cx - w * (n + H.gap * (n - 1))) / 2
  const y0 = (cy - tallest * w) / 2
  const head = (i: number): Box => ({
    x: x0 + i * w * (1 + H.gap),
    y: y0,
    cx: w,
    cy: H.head * w,
  })
  const leaf = (i: number, k: number): Box => ({
    x: head(i).x + H.leaf.l * w,
    y: y0 + H.row * (k + 1) * w,
    cx: H.leaf.w * w,
    cy: H.leaf.h * w,
  })
  const texts = tree.flatMap((node, i) => [
    { lines: own(node), box: head(i) },
    ...kids[i]!.map((child, k) => ({ lines: nodeLines(child), box: leaf(i, k) })),
  ])
  const sizePt = fitTextPt(
    texts.map((t) => t.lines),
    (_s, i) => size(textBox(texts[i]!.box, H.corner)),
    H.margin,
    face,
  )
  const boxed = (lines: TextLine[], box: Box) => ({
    ...box,
    adj: Math.round(H.corner * 100000),
    text: nodeText(lines, sizePt, textBox(box, H.corner), H.margin),
  })
  // a line to each item under an item, as PowerPoint draws them: down from a tenth of the
  // column in, then across to the middle of the item's left side
  return tree.flatMap((node, i): LaidShape[] => {
    const x = head(i).x + H.trunk * w
    const top = y0 + H.head * w
    return [
      { kind: 'node', prst: 'roundRect', item: i, ...boxed(own(node), head(i)) },
      ...kids[i]!.flatMap((child, k): LaidShape[] => {
        const to = leaf(i, k)
        const mid = to.y + to.cy / 2
        return [
          {
            ...linkShape([
              [x, top],
              [x, mid],
              [to.x, mid],
            ]),
            item: i,
            label: 'parChTrans1D2',
          },
          {
            kind: 'light',
            prst: 'roundRect',
            item: i,
            point: child,
            ...boxed(nodeLines(child), to),
          },
        ]
      }),
    ]
  })
}

// Organization Chart, by what PowerPoint's draws: boxes half as high as wide, 0.21 of a box
// from the next beside them and from the row below; an item stands over the middle of the
// row of items under it and is joined to each by a line that bends half way down.
const ORG = { aspect: 0.5, apart: 0.21, margin: 0.05 }

// Assistants are set by the hierarchy algorithm's second arrangement: two to a row, left and
// right of the line down. PowerPoint draws them so: the first half the space between boxes
// left of the line, the second as far right of it. Items set on both sides hang the same way.
const ORG_PAIRS =
  '<dgm:alg type="hierChild"><dgm:param type="chAlign" val="l"/><dgm:param type="linDir" val="fromL"/>' +
  '<dgm:param type="secChAlign" val="t"/><dgm:param type="secLinDir" val="fromT"/></dgm:alg>'

// Where the items under an item hang at one side, one under another: the side of the item
// they hang from that they are aligned to, and how far in from it they start
const ORG_HUNG = { l: { align: 'r', corner: 'tR' }, r: { align: 'l', corner: 'tL' } } as const
const ORG_HUNG_IN = 0.65

const whenBranch = (name: string, val: string, body: string): string =>
  `<dgm:if name="${name}" func="var" arg="hierBranch" op="equ" val="${val}">${body}</dgm:if>`

function organizationChartLayoutNode(): string {
  const box = textNode('box', {
    label: 'node1',
    shape: shape('rect'),
    of: 'self',
    margin: ORG.margin,
    own: constr('h', { ref: 'w', fact: ORG.aspect }),
  })
  const line = connector('link', { from: 'box', to: 'box', begin: 'bCtr', end: 'tCtr' })
  // Where the item it hangs from has assistants, a line that bent half way would run its bar
  // through their row: there it bends at its beginning, which PowerPoint draws under them.
  // An item with no assistant beside it gets the line every chart had before.
  const pastAides = (name: string): string =>
    connector(name, { from: 'box', to: 'box', begin: 'bCtr', end: 'tCtr', bend: 'beg' })
  // to the side of a box that faces the line down: an assistant's, or a hanging item's
  const toSide = (name: string): string =>
    connector(name, { from: 'box', to: 'box', begin: 'bCtr', end: 'midL midR' })
  const lastTransition = (name: string, body: string): string =>
    `<dgm:forEach name="${name}" axis="precedSib" ptType="parTrans" st="-1" cnt="1">${body}</dgm:forEach>`
  const besideAide = (name: string, axis: string, links: string, link: string): string =>
    `<dgm:if name="${name}" axis="${axis}" ptType="asst" func="cnt" op="gte" val="1">${lastTransition(links, pastAides(link))}</dgm:if>`
  // The transitions before an item are listed from the first, so the one that leads to the item
  // itself is the last of them, taken by starting the list from its end. The choice of the
  // item above is still the one in force here, before the item's own branch begins.
  const toParent =
    '<dgm:choose name="pastAides">' +
    whenBranch('hungLeft', 'l', lastTransition('linksLeft', toSide('linkLeft'))) +
    whenBranch('hungRight', 'r', lastTransition('linksRight', toSide('linkRight'))) +
    whenBranch('hungBoth', 'hang', lastTransition('linksBoth', toSide('linkBoth'))) +
    besideAide('aideBefore', 'precedSib', 'linksAfterAide', 'linkAfterAide') +
    besideAide('aideAfter', 'followSib', 'linksBeforeAide', 'linkBeforeAide') +
    `<dgm:else name="noAide">${lastTransition('links', line)}</dgm:else>` +
    '</dgm:choose>'
  const hung = (side: 'l' | 'r'): string =>
    `<dgm:alg type="hierChild"><dgm:param type="linDir" val="fromT"/><dgm:param type="chAlign" val="${ORG_HUNG[side].align}"/></dgm:alg>`
  const below = holder(
    'below',
    '<dgm:choose name="set">' +
      whenBranch('setLeft', 'l', hung('l')) +
      whenBranch('setRight', 'r', hung('r')) +
      whenBranch('setBoth', 'hang', ORG_PAIRS) +
      `<dgm:else name="setRow">${hierRowByDirection('Below')}</dgm:else></dgm:choose>`,
    '<dgm:constrLst/>',
    // the items that are not assistants: an assistant has its row in its item's branch
    `<dgm:forEach name="branches" axis="ch" ptType="nonAsst">${toParent}<dgm:forEach name="deeper" ref="oneBranch"/></dgm:forEach>`,
  )
  // An assistant stands between its item and the row under it, beside the line that goes
  // down to that row: the second row of a branch, set down its sides in turn. Its box is
  // joined at the side that faces the line, and it is a branch like any item's, with what
  // is under it and its own assistants.
  const aides = holder(
    'aides',
    ORG_PAIRS,
    '<dgm:constrLst/>',
    '<dgm:forEach name="assistants" axis="ch" ptType="asst">' +
      lastTransition('aideLinks', toSide('aideLink')) +
      '<dgm:forEach name="aideBranch" ref="oneBranch"/>' +
      '</dgm:forEach>',
  )
  const rooted = (corner: string): string =>
    `<dgm:alg type="hierRoot"><dgm:param type="hierAlign" val="${corner}"/></dgm:alg>`
  // An item chooses how what is under it is set; one that chooses nothing has its row. How far
  // in hanging items start is said once, on the node: PowerPoint drops the whole definition,
  // without a word, when a choice of this node holds a constraint list.
  const branch =
    '<dgm:layoutNode name="branch"><dgm:varLst><dgm:hierBranch val="std"/></dgm:varLst>' +
    '<dgm:choose name="stands">' +
    whenBranch('standsRight', 'l', rooted(ORG_HUNG.l.corner)) +
    whenBranch('standsLeft', 'r', rooted(ORG_HUNG.r.corner)) +
    `<dgm:else name="standsOver">${rooted('tCtrCh')}</dgm:else></dgm:choose>` +
    `${HOLDER}<dgm:constrLst><dgm:constr type="alignOff" val="${ORG_HUNG_IN}"/></dgm:constrLst>` +
    `<dgm:ruleLst/>${box + below + aides}</dgm:layoutNode>`
  const apart = (type: string, on: string): string =>
    `<dgm:constr type="${type}"${on ? ` for="des" forName="${on}"` : ''} refType="w" refFor="des" refForName="box" fact="${ORG.apart}"/>`
  return (
    // PowerPoint offers Layout only where the root says the diagram is an organisation chart
    `<dgm:layoutNode name="chart"><dgm:varLst><dgm:orgChart val="1"/>${HIER_VARS}</dgm:varLst>` +
    hierRowByDirection('') +
    HOLDER +
    constrLst(
      '<dgm:constr type="w" for="des" forName="box" refType="w"/>',
      apart('sibSp', ''),
      apart('sibSp', 'below'),
      apart('secSibSp', 'below'),
      apart('sibSp', 'aides'),
      apart('secSibSp', 'aides'),
      apart('sp', 'branch'),
      oneSize('box'),
    ) +
    // every item at the top, one that kept an assistant's kind too: nothing else would show it
    '<dgm:ruleLst/><dgm:forEach name="tops" axis="ch" ptType="node">' +
    `<dgm:forEach name="oneBranch" axis="self">${branch}</dgm:forEach></dgm:forEach></dgm:layoutNode>`
  )
}

function organizationChart(
  tree: readonly DgmDataNode[],
  cx: number,
  cy: number,
  face: Face,
  mirrored = false,
  officeMade = false,
): LaidShape[] {
  const points = new Map<HierTreeNode, DgmDataNode>()
  const toHier = (node: DgmDataNode): HierTreeNode => {
    const h: HierTreeNode = {
      texts: [node.text],
      children: (node.children ?? []).map(toHier),
      ...(node.asst ? { asst: true } : {}),
      // an item that chooses nothing has its row, as this app's definition sets it
      hierBranch: node.hierBranch ?? 'std',
    }
    points.set(h, node)
    return h
  }
  const laid = layoutHierTree(
    tree.map(toHier),
    {
      boxAspect: ORG.aspect,
      sibSp: ORG.apart,
      sp: ORG.apart,
      // This app's definition has the line down leave the middle of the box (`begPts bCtr`)
      // and hanging items start ORG_HUNG_IN in; PowerPoint's own lays its charts out nearer
      trunkOff: officeMade ? 0.1 : 0.5,
      hangIndent: officeMade ? 0.25 : ORG_HUNG_IN,
      fontMax: 65,
      asstPairs: true,
      // right to left only the rows turn round: PowerPoint leaves assistants and hanging
      // items at the side they have, so they are set at the other one before the mirror
      swapSides: mirrored,
    },
    cx,
    cy,
  )
  if (!laid) return []
  const top = new Map(tree.map((node, i) => [node, i]))
  const texts = laid.boxes.map((b) => own(points.get(b.node)!))
  const sizePt = fitTextPt(
    texts,
    (_s, i) => ({ cx: laid.boxes[i]!.w, cy: laid.boxes[i]!.h }),
    ORG.margin,
    face,
  )
  return [
    // one line for each item under another, as PowerPoint draws them
    ...laid.links.map((l): LaidShape => ({ ...linkShape(l.pts), label: 'parChTrans1D2' })),
    ...laid.boxes.map((b, i): LaidShape => {
      const point = points.get(b.node)!
      const box = { x: b.x, y: b.y, cx: b.w, cy: b.h }
      return {
        kind: 'node',
        prst: 'rect',
        ...(top.has(point) ? { item: top.get(point)! } : { point }),
        ...box,
        text: nodeText(texts[i]!, sizePt, box, ORG.margin),
      }
    }),
  ]
}

export const REST_LAYOUT_NODES: Record<OwnRestKey, () => string> = {
  basicTimeline: basicTimelineLayoutNode,
  targetList: targetListLayoutNode,
  basicTarget: basicTargetLayoutNode,
  hierarchyList: hierarchyListLayoutNode,
  organizationChart: organizationChartLayoutNode,
}

const LAY_OUT: Record<
  OwnRestKey,
  (
    tree: readonly DgmDataNode[],
    cx: number,
    cy: number,
    face: Face,
    mirrored?: boolean,
    officeMade?: boolean,
  ) => LaidShape[]
> = {
  basicTimeline,
  targetList,
  basicTarget,
  hierarchyList,
  organizationChart,
}

/** What a preview of `n` items shows: the layouts of levels with something under their items */
export function restPreviewTree(layout: OwnRestKey, n: number): DgmDataNode[] {
  if (layout === 'organizationChart' && n > 1)
    return [{ ...blank(1)[0]!, children: blank(n).slice(1) }]
  if (layout === 'hierarchyList')
    return blank(n).map((node, i) => ({
      ...node,
      children: [0, 1].map((k) => ({ modelId: `${i}.${k}`, text: '' })),
    }))
  return blank(n)
}

export const isRestLayout = (key: string): key is OwnRestKey => key in LAY_OUT

export const layOutRest = (
  layout: OwnRestKey,
  tree: readonly DgmDataNode[],
  cx: number,
  cy: number,
  face: Face,
  /** the drawing is then shown as its mirror image */
  mirrored = false,
  /** the diagram has PowerPoint's own definition of the layout */
  officeMade = false,
): LaidShape[] => LAY_OUT[layout](tree.length ? tree : blank(1), cx, cy, face, mirrored, officeMade)
