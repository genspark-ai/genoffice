/**
 * This app's layouts beyond Basic Process: each one's definition in the diagram layout
 * language, and the geometry that definition gives in a frame, which the cached drawing and
 * the shapes shown here follow.
 *
 * The definitions are written from the layout language as ECMA-376 states it. Their numbers
 * are proportions measured on what PowerPoint draws for the layout of the same name.
 */
import {
  dgmLabelText,
  basicProcessBoxes,
  basicProcessLayoutNode,
  buildBasicProcessDrawingXml,
  dgmDrawingXml,
  dgmLayoutDefXml,
  dgmNodeLabel,
  DGM_MAX_FONT_PT,
  DGM_MIN_FONT_PT,
  DSP_NV,
  EMU_PER_PT,
  fitTextPt,
  labelStyleXml,
  levelSizePt,
  nodeLines,
  paragraphXml,
  readDgmColors,
  readDgmLabelColors,
  readDgmDataTree,
  textBox,
  textHeightPt,
  bulletBlockHeightPt,
  xfrm,
  type DgmColors,
  type DgmDataNode,
  type DgmDrawingOptions,
  type DgmLayoutKey,
  type DgmStyleLabel,
} from './dgm-model'
import {
  byDirection,
  blank,
  fact,
  GROW,
  margins,
  nodeText,
  NO_SHAPE,
  ROOT_VARS,
  ROUND,
  shape,
  SHRINK,
  type Box,
  type DgmShapeBox,
  type Face,
  type LaidShape,
  type TextBlock,
} from './dgm-layout-kit'
import { isMoreLayout, layOutMore, MORE_LAYOUT_NODES } from './dgm-layouts-more'
import { isPictureLayout, layOutPictures, PICTURE_LAYOUT_NODES } from './dgm-layouts-pics'
import { isOfficeChart, withOfficeChartBranches } from './dgm-branch'
import { isRestLayout, layOutRest, REST_LAYOUT_NODES, restPreviewTree } from './dgm-layouts-rest'
import { dgmDocId, readDgmPictures } from './dgm-picture-fill'
import { escapeXmlAttr } from './xml-utils'

export type { DgmShapeBox } from './dgm-layout-kit'

const EMU_PER_MM = 36000

// Vertical Bullet List, by what PowerPoint's draws: an item is as wide as the frame and its
// height goes by the size of its text (0.666 mm a point for one line; here a little more, so
// that one line always has room), with 0.08 mm a point between two items. The text is a
// margin of 0.3 of its size from the box and set from the left. What is under an item is
// listed in a block of its own below it. The block's size is tied to the item's by `equ`:
// PowerPoint was seen to leave a `lte` tie at the largest size.
const LIST = {
  itemH: 0.67,
  gapH: 0.08,
  detailH: 0.42,
  margin: 0.3,
  detailSize: 0.78,
  detailMargin: { l: 0.3, r: 0.3, t: 0.1, b: 0.3 },
}

function verticalBulletListLayoutNode(): string {
  const item =
    '<dgm:layoutNode name="item" styleLbl="node1">' +
    '<dgm:varLst><dgm:bulletEnabled val="1"/></dgm:varLst>' +
    '<dgm:alg type="tx"><dgm:param type="parTxLTRAlign" val="l"/><dgm:param type="parTxRTLAlign" val="r"/></dgm:alg>' +
    shape('roundRect') +
    '<dgm:presOf axis="self"/>' +
    `<dgm:constrLst>${margins(LIST.margin)}</dgm:constrLst>${GROW}` +
    '</dgm:layoutNode>'
  const detail =
    '<dgm:layoutNode name="detail" styleLbl="revTx">' +
    '<dgm:varLst><dgm:bulletEnabled val="1"/></dgm:varLst>' +
    '<dgm:alg type="tx"><dgm:param type="stBulletLvl" val="1"/><dgm:param type="txAnchorVert" val="t"/>' +
    '<dgm:param type="parTxLTRAlign" val="l"/><dgm:param type="parTxRTLAlign" val="r"/></dgm:alg>' +
    shape('rect') +
    '<dgm:presOf axis="des" ptType="node"/>' +
    `<dgm:constrLst>${margins(LIST.detailMargin)}</dgm:constrLst>${GROW}` +
    '</dgm:layoutNode>'
  const gap =
    `<dgm:layoutNode name="gap"><dgm:alg type="sp"/>${NO_SHAPE}<dgm:presOf/>` +
    '<dgm:constrLst/><dgm:ruleLst/></dgm:layoutNode>'
  return (
    '<dgm:layoutNode name="list">' +
    ROOT_VARS +
    '<dgm:alg type="lin"><dgm:param type="linDir" val="fromT"/><dgm:param type="vertAlign" val="mid"/></dgm:alg>' +
    NO_SHAPE +
    '<dgm:presOf/>' +
    '<dgm:constrLst>' +
    '<dgm:constr type="w" for="ch" forName="item" refType="w"/>' +
    `<dgm:constr type="h" for="ch" forName="item" refType="primFontSz" refFor="ch" refForName="item" fact="${LIST.itemH}"/>` +
    `<dgm:constr type="primFontSz" for="ch" forName="item" op="equ" val="${DGM_MAX_FONT_PT}"/>` +
    '<dgm:constr type="w" for="ch" forName="detail" refType="w"/>' +
    `<dgm:constr type="h" for="ch" forName="detail" refType="primFontSz" refFor="ch" refForName="item" fact="${LIST.detailH}"/>` +
    `<dgm:constr type="primFontSz" for="ch" forName="detail" refType="primFontSz" refFor="ch" refForName="item" op="equ" fact="${LIST.detailSize}"/>` +
    `<dgm:constr type="h" for="ch" forName="gap" refType="primFontSz" refFor="ch" refForName="item" fact="${LIST.gapH}"/>` +
    '</dgm:constrLst>' +
    // the text is as large as lets the whole list into the frame
    `<dgm:ruleLst><dgm:rule type="primFontSz" for="ch" forName="item" val="${DGM_MIN_FONT_PT}" fact="NaN" max="NaN"/></dgm:ruleLst>` +
    '<dgm:forEach name="items" axis="ch" ptType="node">' +
    item +
    '<dgm:choose name="under">' +
    `<dgm:if name="hasUnder" axis="ch" ptType="node" func="cnt" op="gte" val="1">${detail}</dgm:if>` +
    '</dgm:choose>' +
    `<dgm:forEach name="gaps" axis="followSib" ptType="sibTrans" cnt="1">${gap}</dgm:forEach>` +
    '</dgm:forEach>' +
    '</dgm:layoutNode>'
  )
}

// Basic Cycle, by what PowerPoint's draws: round nodes whose centres are a node and a half
// apart, the first at the top and the rest clockwise; in the half node between two an arrow
// 0.53 of that space long, 0.22 of it from the node it leaves, and 0.3375 of a node thick.
// The text has the square inside the circle, a margin of 0.1 of its size from it.
const CYCLE = {
  spacing: 0.5,
  linkWidth: 0.27,
  linkThickness: 1.25,
  linkBegPad: 0.22,
  linkEndPad: 0.25,
  margin: 0.1,
}

function basicCycleLayoutNode(): string {
  const node =
    '<dgm:layoutNode name="node" styleLbl="node1">' +
    '<dgm:varLst><dgm:bulletEnabled val="1"/></dgm:varLst>' +
    '<dgm:alg type="tx"/>' +
    shape('ellipse') +
    '<dgm:presOf axis="desOrSelf" ptType="node"/>' +
    `<dgm:constrLst><dgm:constr type="h" refType="w"/>${margins(CYCLE.margin)}</dgm:constrLst>${SHRINK}` +
    '</dgm:layoutNode>'
  const link =
    '<dgm:layoutNode name="link" styleLbl="sibTrans2D1">' +
    '<dgm:alg type="conn"><dgm:param type="begPts" val="auto"/><dgm:param type="endPts" val="auto"/></dgm:alg>' +
    '<dgm:shape type="conn" r:blip=""><dgm:adjLst/></dgm:shape>' +
    '<dgm:presOf axis="self"/>' +
    '<dgm:constrLst>' +
    `<dgm:constr type="h" refType="w" fact="${CYCLE.linkThickness}"/>` +
    '<dgm:constr type="connDist"/>' +
    `<dgm:constr type="begPad" refType="connDist" fact="${CYCLE.linkBegPad}"/>` +
    `<dgm:constr type="endPad" refType="connDist" fact="${CYCLE.linkEndPad}"/>` +
    '</dgm:constrLst><dgm:ruleLst/>' +
    '<dgm:layoutNode name="linkText">' +
    '<dgm:alg type="tx"><dgm:param type="autoTxRot" val="grav"/></dgm:alg>' +
    '<dgm:shape type="conn" r:blip="" hideGeom="1"><dgm:adjLst/></dgm:shape>' +
    '<dgm:presOf axis="self"/>' +
    '<dgm:constrLst><dgm:constr type="lMarg"/><dgm:constr type="rMarg"/><dgm:constr type="tMarg"/><dgm:constr type="bMarg"/></dgm:constrLst>' +
    SHRINK +
    '</dgm:layoutNode></dgm:layoutNode>'
  const around = (span: number): string =>
    `<dgm:alg type="cycle"><dgm:param type="stAng" val="0"/><dgm:param type="spanAng" val="${span}"/></dgm:alg>`
  return (
    '<dgm:layoutNode name="ring">' +
    ROOT_VARS +
    '<dgm:choose name="direction">' +
    `<dgm:if name="clockwise" func="var" arg="dir" op="equ" val="norm">${around(360)}</dgm:if>` +
    `<dgm:else name="counterclockwise">${around(-360)}</dgm:else>` +
    '</dgm:choose>' +
    NO_SHAPE +
    '<dgm:presOf/>' +
    '<dgm:constrLst>' +
    '<dgm:constr type="w" for="ch" forName="node" refType="w"/>' +
    `<dgm:constr type="w" for="ch" forName="link" refType="w" refFor="ch" refForName="node" fact="${CYCLE.linkWidth}"/>` +
    `<dgm:constr type="sibSp" refType="w" refFor="ch" refForName="node" fact="${CYCLE.spacing}"/>` +
    `<dgm:constr type="primFontSz" for="ch" forName="node" op="equ" val="${DGM_MAX_FONT_PT}"/>` +
    `<dgm:constr type="primFontSz" for="des" forName="linkText" op="equ" val="${DGM_MAX_FONT_PT}"/>` +
    '</dgm:constrLst><dgm:ruleLst/>' +
    '<dgm:forEach name="nodes" axis="ch" ptType="node">' +
    node +
    `<dgm:forEach name="links" axis="followSib" ptType="sibTrans" hideLastTrans="0" cnt="1">${link}</dgm:forEach>` +
    '</dgm:forEach>' +
    '</dgm:layoutNode>'
  )
}

// Basic Matrix, by what PowerPoint's draws: the largest square the frame holds, a diamond
// over all of it, and on it four round rectangles 0.39 of the square, 0.095 from its sides
// and 0.03 apart. The first four items have one each; a quarter without an item stays empty.
const MATRIX = { quarter: 0.39, near: 0.095, far: 0.515, margin: 0.3 }
const QUARTERS = [
  { col: 0, row: 0 },
  { col: 1, row: 0 },
  { col: 0, row: 1 },
  { col: 1, row: 1 },
] as const

function basicMatrixLayoutNode(): string {
  const at = (i: 0 | 1): number => (i ? MATRIX.far : MATRIX.near)
  const placed = (mirrored: boolean): string =>
    '<dgm:constrLst>' +
    '<dgm:constr type="w" for="ch" forName="backdrop" refType="w"/>' +
    '<dgm:constr type="h" for="ch" forName="backdrop" refType="h"/>' +
    QUARTERS.map((q, i) => {
      const name = `quarter${i + 1}`
      const col = (mirrored ? 1 - q.col : q.col) as 0 | 1
      return (
        `<dgm:constr type="l" for="ch" forName="${name}" refType="w" fact="${at(col)}"/>` +
        `<dgm:constr type="t" for="ch" forName="${name}" refType="h" fact="${at(q.row)}"/>` +
        `<dgm:constr type="w" for="ch" forName="${name}" refType="w" fact="${MATRIX.quarter}"/>` +
        `<dgm:constr type="h" for="ch" forName="${name}" refType="h" fact="${MATRIX.quarter}"/>`
      )
    }).join('') +
    `<dgm:constr type="primFontSz" for="des" ptType="node" op="equ" val="${DGM_MAX_FONT_PT}"/>` +
    '</dgm:constrLst>'
  const quarter = (i: number): string =>
    `<dgm:layoutNode name="quarter${i + 1}" styleLbl="node1">` +
    '<dgm:varLst><dgm:bulletEnabled val="1"/></dgm:varLst>' +
    '<dgm:alg type="tx"/>' +
    shape('roundRect') +
    `<dgm:presOf axis="ch desOrSelf" ptType="node node" st="${i + 1} 1" cnt="1 0"/>` +
    `<dgm:constrLst>${margins(MATRIX.margin)}</dgm:constrLst>${SHRINK}` +
    '</dgm:layoutNode>'
  return (
    '<dgm:layoutNode name="matrix">' +
    '<dgm:varLst><dgm:chMax val="4"/><dgm:dir/><dgm:resizeHandles val="exact"/></dgm:varLst>' +
    '<dgm:alg type="composite"><dgm:param type="ar" val="1"/></dgm:alg>' +
    NO_SHAPE +
    '<dgm:presOf/>' +
    '<dgm:choose name="direction">' +
    `<dgm:if name="leftToRight" func="var" arg="dir" op="equ" val="norm">${placed(false)}</dgm:if>` +
    `<dgm:else name="rightToLeft">${placed(true)}</dgm:else>` +
    '</dgm:choose>' +
    '<dgm:ruleLst/>' +
    `<dgm:layoutNode name="backdrop" styleLbl="bgShp"><dgm:alg type="sp"/>${shape('diamond')}<dgm:presOf/>` +
    '<dgm:constrLst/><dgm:ruleLst/></dgm:layoutNode>' +
    QUARTERS.map((_q, i) => quarter(i)).join('') +
    '</dgm:layoutNode>'
  )
}

// Basic Venn: up to seven circles whose centres are 0.7217 of a circle apart, as PowerPoint's
// own three are: two side by side, more round a ring from the top. Each count has its own
// places in a composite whose shape is that of the circles together, and a circle is drawn
// only when its item is there. The text has the square inside the circle.
const VENN = { apart: 0.7217, most: 7, margin: 0.1 }

/** The circles of `n` items in a box `width` wide and 1 high, as the composite places them */
function vennPlaces(n: number): { ar: number; at: Array<Record<'l' | 't' | 'w' | 'h', number>> } {
  const r = n === 1 ? 0 : VENN.apart / (2 * Math.sin(Math.PI / n))
  const c = Array.from({ length: n }, (_v, i) => {
    const a = n === 2 ? Math.PI * (i + 1.5) : (2 * Math.PI * i) / n
    return { x: r * Math.sin(a), y: -r * Math.cos(a) }
  })
  const left = Math.min(...c.map((p) => p.x)) - 0.5
  const top = Math.min(...c.map((p) => p.y)) - 0.5
  const bw = Math.max(...c.map((p) => p.x)) + 0.5 - left
  const bh = Math.max(...c.map((p) => p.y)) + 0.5 - top
  return {
    ar: fact(bw / bh),
    at: c.map((p) => ({
      l: fact((p.x - 0.5 - left) / bw),
      t: fact((p.y - 0.5 - top) / bh),
      w: fact(1 / bw),
      h: fact(1 / bh),
    })),
  }
}

function basicVennLayoutNode(): string {
  const placed = (n: number): string => {
    const { ar, at } = vennPlaces(n)
    // right to left the circles stand as in a mirror
    const constrLst = (mirrored: boolean): string =>
      '<dgm:constrLst>' +
      at
        .map(
          (p, i) =>
            `<dgm:constr type="l" for="ch" forName="circle${i + 1}" refType="w" fact="${mirrored ? fact(1 - p.l - p.w) : p.l}"/>` +
            `<dgm:constr type="t" for="ch" forName="circle${i + 1}" refType="h" fact="${p.t}"/>` +
            `<dgm:constr type="w" for="ch" forName="circle${i + 1}" refType="w" fact="${p.w}"/>` +
            `<dgm:constr type="h" for="ch" forName="circle${i + 1}" refType="h" fact="${p.h}"/>`,
        )
        .join('') +
      `<dgm:constr type="primFontSz" for="des" ptType="node" op="equ" val="${DGM_MAX_FONT_PT}"/></dgm:constrLst>`
    return (
      `<dgm:alg type="composite"><dgm:param type="ar" val="${ar}"/></dgm:alg>${NO_SHAPE}<dgm:presOf/>` +
      `${byDirection(constrLst(false), constrLst(true), String(n))}<dgm:ruleLst/>`
    )
  }
  const counts = Array.from({ length: VENN.most }, (_v, i) => i + 1)
  const byCount =
    '<dgm:choose name="count">' +
    counts
      .slice(0, -1)
      .map(
        (n) =>
          `<dgm:if name="has${n}" axis="ch" ptType="node" func="cnt" op="equ" val="${n}">${placed(n)}</dgm:if>`,
      )
      .join('') +
    `<dgm:else name="has${VENN.most}">${placed(VENN.most)}</dgm:else></dgm:choose>`
  const circle = (i: number): string =>
    `<dgm:choose name="show${i}"><dgm:if name="item${i}" axis="ch" ptType="node" func="cnt" op="gte" val="${i}">` +
    `<dgm:layoutNode name="circle${i}" styleLbl="vennNode1"><dgm:varLst><dgm:bulletEnabled val="1"/></dgm:varLst>` +
    `<dgm:alg type="tx"/>${shape('ellipse')}` +
    `<dgm:presOf axis="ch desOrSelf" ptType="node node" st="${i} 1" cnt="1 0"/>` +
    `<dgm:constrLst>${margins(VENN.margin)}</dgm:constrLst>${SHRINK}</dgm:layoutNode></dgm:if></dgm:choose>`
  return (
    `<dgm:layoutNode name="venn"><dgm:varLst><dgm:chMax val="${VENN.most}"/><dgm:dir/><dgm:resizeHandles val="exact"/></dgm:varLst>` +
    byCount +
    counts.map(circle).join('') +
    '</dgm:layoutNode>'
  )
}

// Basic Pyramid: the pyramid algorithm over one trapezoid a level, from the bottom up. As
// PowerPoint lays this out, the pyramid is 0.67 of the frame wide and all of it high, in the
// middle; every level is as high as the others and the top one comes to a point. The text
// has what the trapezoid gives text: a third of the top level, more of each one below.
const PYRAMID = { width: 0.67, margin: 0.1 }

const basicPyramidLayoutNode = (): string =>
  `<dgm:layoutNode name="pyramid">${ROOT_VARS}` +
  '<dgm:alg type="pyra"><dgm:param type="linDir" val="fromB"/><dgm:param type="txDir" val="fromT"/></dgm:alg>' +
  `${NO_SHAPE}<dgm:presOf/><dgm:constrLst>` +
  '<dgm:constr type="w" for="ch" forName="level" refType="w"/>' +
  `<dgm:constr type="primFontSz" for="ch" forName="level" op="equ" val="${DGM_MAX_FONT_PT}"/>` +
  '</dgm:constrLst><dgm:ruleLst/>' +
  '<dgm:forEach name="levels" axis="ch" ptType="node">' +
  '<dgm:layoutNode name="level" styleLbl="node1"><dgm:varLst><dgm:bulletEnabled val="1"/></dgm:varLst>' +
  `<dgm:alg type="tx"/>${shape('trapezoid')}<dgm:presOf axis="desOrSelf" ptType="node"/>` +
  `<dgm:constrLst>${margins(PYRAMID.margin)}</dgm:constrLst>${SHRINK}</dgm:layoutNode>` +
  '</dgm:forEach></dgm:layoutNode>'

const LAYOUT_NODES: Record<DgmLayoutKey, () => string> = {
  ...MORE_LAYOUT_NODES,
  ...REST_LAYOUT_NODES,
  ...PICTURE_LAYOUT_NODES,
  basicVenn: basicVennLayoutNode,
  basicPyramid: basicPyramidLayoutNode,
  basicProcess: basicProcessLayoutNode,
  verticalBulletList: verticalBulletListLayoutNode,
  basicCycle: basicCycleLayoutNode,
  basicMatrix: basicMatrixLayoutNode,
}

/**
 * This app's current definition of a layout, in the diagram layout language; under `id` when
 * it replaces a part that has that one.
 */
export const buildDgmLayoutXml = (key: DgmLayoutKey, id?: string): string =>
  dgmLayoutDefXml(key, LAYOUT_NODES[key](), id)

/**
 * The height PowerPoint gives a box that may grow for its text: the stated one when the text
 * fits it; else it doubles until the text fits, and takes the first of the 32 steps between
 * the last two that still holds the text.
 */
function grownHeight(stated: number, fits: (height: number) => boolean): number {
  if (fits(stated)) return stated
  let low = stated
  for (let doubling = 0; doubling < 16 && !fits(low * 2); doubling++) low *= 2
  for (let step = 1; step < 32; step++) {
    if (fits(low * (1 + step / 32))) return low * (1 + step / 32)
  }
  return low * 2
}

/** A list's items at one size: null when the list does not fit the frame at it */
function listAt(
  tree: readonly DgmDataNode[],
  cx: number,
  cy: number,
  size: number,
  face: Face,
  /** at the smallest size the list is laid out as it comes: nothing sends it back for a smaller one */
  last = false,
): LaidShape[] | null {
  const pad = LIST.margin * size
  const gap = LIST.gapH * size * EMU_PER_MM
  // a word wider than the box cannot be helped at the smallest size: it counts as one line
  const oneLine = textHeightPt([{ text: '', level: 0 }], size, 1, face) ?? 0
  const out: LaidShape[] = []
  let y = 0
  for (const [i, node] of tree.entries()) {
    const [own, ...under] = nodeLines(node)
    let wide = false
    const h = grownHeight(LIST.itemH * size * EMU_PER_MM, (cy) => {
      const area = textBox({ x: 0, y: 0, cx, cy }, ROUND)
      const need = textHeightPt([own!], size, area.cx / EMU_PER_PT - 2 * pad, face)
      if (need == null) wide = true
      return ((need ?? oneLine) + 2 * pad) * EMU_PER_PT <= area.cy
    })
    if (wide && !last) return null
    const area = textBox({ x: 0, y: 0, cx, cy: h }, ROUND)
    if (i > 0) y += gap
    const inset = Math.round(pad * EMU_PER_PT)
    out.push({
      kind: 'node',
      prst: 'roundRect',
      item: i,
      x: 0,
      y,
      cx,
      cy: h,
      text: {
        lines: [own!],
        sizePt: size,
        topLevel: 0,
        area: { ...area, y: y + area.y },
        inset: { l: inset, t: inset, r: inset, b: inset },
        fromLeft: true,
      },
    })
    y += h
    if (!under.length) continue
    // the block's own size is 0.78 of the item's, and its paragraphs, a level down, 0.78 of that
    const block = levelSizePt(size, 1)
    const sub = levelSizePt(block, 1)
    const m = LIST.detailMargin
    const need = bulletBlockHeightPt(under, sub, cx / EMU_PER_PT - (m.l + m.r) * block, face)
    if (need == null && !last) return null
    const needEmu = ((need ?? under.length * oneLine) + (m.t + m.b) * block) * EMU_PER_PT
    const dh = grownHeight(LIST.detailH * size * EMU_PER_MM, (cy) => needEmu <= cy)
    const emu = (fact: number) => Math.round(fact * block * EMU_PER_PT)
    out.push({
      kind: 'detail',
      prst: 'rect',
      item: i,
      x: 0,
      y,
      cx,
      cy: dh,
      text: {
        lines: under,
        sizePt: sub,
        topLevel: 1,
        oneSize: true,
        area: { x: 0, y, cx, cy: dh },
        inset: { l: emu(m.l), t: emu(m.t), r: emu(m.r), b: emu(m.b) },
        anchor: 't',
      },
    })
    y += dh
  }
  if (y > cy && !last) return null
  // the list stands in the middle of the frame's height
  const top = (cy - y) / 2
  for (const s of out) {
    s.y += top
    if (s.text) s.text.area = { ...s.text.area, y: s.text.area.y + top }
  }
  return out
}

function verticalBulletList(
  tree: readonly DgmDataNode[],
  cx: number,
  cy: number,
  face: Face,
): LaidShape[] {
  for (let size = DGM_MAX_FONT_PT; size > DGM_MIN_FONT_PT; size--) {
    const laid = listAt(tree, cx, cy, size, face)
    if (laid) return laid
  }
  return listAt(tree, cx, cy, DGM_MIN_FONT_PT, face, true) ?? []
}

function basicCycle(tree: readonly DgmDataNode[], cx: number, cy: number, face: Face): LaidShape[] {
  const n = tree.length
  // in units of a node's width, round the centre of the ring
  const radius = n > 1 ? (1 + CYCLE.spacing) / (2 * Math.sin(Math.PI / n)) : 0
  const centres = tree.map((_node, i) => {
    const a = (2 * Math.PI * i) / n
    return { x: radius * Math.sin(a), y: -radius * Math.cos(a) }
  })
  const xs = centres.map((c) => c.x)
  const ys = centres.map((c) => c.y)
  const left = Math.min(...xs) - 0.5
  const top = Math.min(...ys) - 0.5
  const width = Math.max(...xs) + 0.5 - left
  const height = Math.max(...ys) + 0.5 - top
  // as large as the frame lets the whole ring be, and in its middle
  const d = Math.min(cx / width, cy / height)
  const x0 = (cx - width * d) / 2 - left * d
  const y0 = (cy - height * d) / 2 - top * d
  const side = d * Math.SQRT1_2
  const lines = tree.map(nodeLines)
  const sizePt = fitTextPt(lines, () => ({ cx: side, cy: side }), CYCLE.margin, face)
  const out: LaidShape[] = []
  for (const [i, c] of centres.entries()) {
    const px = x0 + c.x * d
    const py = y0 + c.y * d
    out.push({
      kind: 'node',
      prst: 'ellipse',
      item: i,
      x: px - d / 2,
      y: py - d / 2,
      cx: d,
      cy: d,
      text: nodeText(
        lines[i]!,
        sizePt,
        { x: px - side / 2, y: py - side / 2, cx: side, cy: side },
        CYCLE.margin,
      ),
    })
    if (n < 2) continue
    const next = centres[(i + 1) % n]!
    const dx = next.x - c.x
    const dy = next.y - c.y
    const chord = Math.hypot(dx, dy)
    const space = chord - 1
    const length = space * (1 - CYCLE.linkBegPad - CYCLE.linkEndPad)
    const along = 0.5 + space * CYCLE.linkBegPad + length / 2
    const thickness = CYCLE.linkWidth * CYCLE.linkThickness
    out.push({
      kind: 'link',
      prst: 'rightArrow',
      item: i,
      x: x0 + (c.x + (dx / chord) * along - length / 2) * d,
      y: y0 + (c.y + (dy / chord) * along - thickness / 2) * d,
      cx: length * d,
      cy: thickness * d,
      rot: ((Math.atan2(dy, dx) * 180) / Math.PI + 360) % 360,
    })
  }
  return out
}

function basicMatrix(
  tree: readonly DgmDataNode[],
  cx: number,
  cy: number,
  face: Face,
): LaidShape[] {
  const side = Math.min(cx, cy)
  const x0 = (cx - side) / 2
  const y0 = (cy - side) / 2
  const q = MATRIX.quarter * side
  const boxes = QUARTERS.map(({ col, row }) => ({
    x: x0 + (col ? MATRIX.far : MATRIX.near) * side,
    y: y0 + (row ? MATRIX.far : MATRIX.near) * side,
    cx: q,
    cy: q,
  }))
  const shown = tree.slice(0, QUARTERS.length)
  const lines = shown.map(nodeLines)
  const area = textBox(boxes[0]!, ROUND)
  const sizePt = fitTextPt(lines, () => area, MATRIX.margin, face)
  return [
    { kind: 'back', prst: 'diamond', x: x0, y: y0, cx: side, cy: side },
    ...boxes.map((box, i): LaidShape => ({
      kind: 'node',
      prst: 'roundRect',
      item: i,
      ...box,
      ...(lines[i] ? { text: nodeText(lines[i], sizePt, textBox(box, ROUND), MATRIX.margin) } : {}),
    })),
  ]
}

function basicVenn(tree: readonly DgmDataNode[], cx: number, cy: number, face: Face): LaidShape[] {
  const shown = tree.slice(0, VENN.most)
  const { ar, at } = vennPlaces(shown.length)
  // the composite is the largest box of its shape the frame holds, in its middle
  const h = Math.min(cy, cx / ar)
  const w = h * ar
  const x0 = (cx - w) / 2
  const y0 = (cy - h) / 2
  const boxes = at.map((p) => ({ x: x0 + p.l * w, y: y0 + p.t * h, cx: p.w * w, cy: p.h * h }))
  const inside = (b: Box): Box => ({
    x: b.x + (b.cx * (1 - Math.SQRT1_2)) / 2,
    y: b.y + (b.cy * (1 - Math.SQRT1_2)) / 2,
    cx: b.cx * Math.SQRT1_2,
    cy: b.cy * Math.SQRT1_2,
  })
  const lines = shown.map(nodeLines)
  const sizePt = fitTextPt(lines, () => inside(boxes[0]!), VENN.margin, face)
  return boxes.map((box, i): LaidShape => ({
    kind: 'node',
    prst: 'ellipse',
    item: i,
    ...box,
    text: nodeText(lines[i]!, sizePt, inside(box), VENN.margin),
  }))
}

function basicPyramid(
  tree: readonly DgmDataNode[],
  cx: number,
  cy: number,
  face: Face,
): LaidShape[] {
  const n = tree.length
  const base = PYRAMID.width * cx
  const h = cy / n
  // each level is wider than the one above by the same step, half of it on each side
  const step = base / n
  const levels = tree.map((_node, i) => {
    const w = step * (i + 1)
    const box = { x: (cx - w) / 2, y: i * h, cx: w, cy: h }
    // what the trapezoid gives text: a third of the slant in from each side and from the top
    const text = {
      x: box.x + step / 3,
      y: box.y + h / (3 * (i + 1)),
      cx: w - (2 * step) / 3,
      cy: h - h / (3 * (i + 1)),
    }
    return { box, text, adj: Math.round((100000 * (step / 2)) / Math.min(w, h)) }
  })
  const lines = tree.map(nodeLines)
  const sizePt = fitTextPt(lines, (_size, i) => levels[i]!.text, PYRAMID.margin, face)
  return levels.map((level, i): LaidShape => ({
    kind: 'node',
    prst: 'trapezoid',
    item: i,
    adj: level.adj,
    ...level.box,
    text: nodeText(lines[i]!, sizePt, level.text, PYRAMID.margin),
  }))
}

function layOut(
  layout: Exclude<DgmLayoutKey, 'basicProcess'>,
  tree: readonly DgmDataNode[],
  cx: number,
  cy: number,
  face: Face,
  mirrored = false,
  officeMade = false,
): LaidShape[] {
  if (isMoreLayout(layout)) return layOutMore(layout, tree, cx, cy, face)
  if (isPictureLayout(layout)) return layOutPictures(layout, tree, cx, cy, face)
  if (isRestLayout(layout)) return layOutRest(layout, tree, cx, cy, face, mirrored, officeMade)
  if (layout === 'verticalBulletList') return verticalBulletList(tree, cx, cy, face)
  if (layout === 'basicCycle') return basicCycle(tree, cx, cy, face)
  if (layout === 'basicVenn') return basicVenn(tree, cx, cy, face)
  if (layout === 'basicPyramid') return basicPyramid(tree, cx, cy, face)
  return basicMatrix(tree, cx, cy, face)
}

/** The shapes a layout draws for `n` items in a frame, without their text: what a preview shows */
export function dgmLayoutBoxes(
  layout: DgmLayoutKey,
  n: number,
  cx: number,
  cy: number,
): DgmShapeBox[] {
  if (layout === 'basicProcess') {
    return basicProcessBoxes(n, cx, cy).map((b) => ({
      kind: b.kind === 'step' ? 'node' : 'link',
      prst: b.kind === 'step' ? 'roundRect' : 'rightArrow',
      x: b.x,
      y: b.y,
      cx: b.cx,
      cy: b.cy,
    }))
  }
  const shown = Math.max(n, 1)
  const tree = isRestLayout(layout) ? restPreviewTree(layout, shown) : blank(shown)
  return layOut(layout, tree, cx, cy, undefined).map(({ text: _text, ...box }) => box)
}

/** A place for a picture in a laid-out diagram: an item's, or the diagram's one (no item) */
export interface DgmPictureSlot extends Box {
  item?: number
  filled: boolean
}

/** Where a layout draws its places for pictures, and which hold one */
export function dgmPictureSlots(
  layout: DgmLayoutKey,
  dataXml: string,
  cx: number,
  cy: number,
): DgmPictureSlot[] {
  if (!isPictureLayout(layout)) return []
  const tree = readDgmDataTree(dataXml)
  const pictures = readDgmPictures(dataXml)
  const docId = dgmDocId(dataXml)
  return layOut(layout, tree.length ? tree : blank(1), cx, cy, undefined)
    .filter((s) => s.photo)
    .map((s) => ({
      x: s.x,
      y: s.y,
      cx: s.cx,
      cy: s.cy,
      ...(s.photo === 'item' && s.item != null ? { item: s.item } : {}),
      filled: pictures.has((s.photo === 'doc' ? docId : tree[s.item ?? -1]?.modelId) ?? ''),
    }))
}

const ARROW_SHAFT =
  '<a:avLst><a:gd name="adj1" fmla="val 60000"/><a:gd name="adj2" fmla="val 50000"/></a:avLst>'

const LABEL: Record<DgmShapeBox['kind'], DgmStyleLabel> = {
  node: 'node1',
  link: 'sibTrans2D1',
  back: 'bgShp',
  detail: 'revTx',
  pale: 'alignAccFollowNode1',
  light: 'fgAcc1',
  line: 'parChTrans1D2',
}

const SOLID_FILL = /^<a:solidFill>[\s\S]*?<\/a:solidFill>/

const HEX = /^(\{[0-9A-Fa-f-]{32})([0-9A-Fa-f]{4})\}$/

/** A model id for a shape that presents no point of its own, told from the id of one that does */
export function besideId(id: string, n: number): string {
  const m = HEX.exec(id)
  if (!m) return `${id}-${n}`
  const tail = ((parseInt(m[2]!, 16) + n) & 0xffff).toString(16).toUpperCase().padStart(4, '0')
  return `${m[1]}${tail}}`
}

function paintXml(
  kind: DgmShapeBox['kind'],
  colors: DgmColors,
  own?: { fill: string; line: string | null },
): string {
  const none = '<a:ln><a:noFill/></a:ln>'
  if (kind === 'detail') return `<a:noFill/>${none}`
  if (own) {
    const outline = own.line
      ? `<a:ln w="12700"><a:solidFill>${own.line}</a:solidFill></a:ln>`
      : none
    return kind === 'line'
      ? `<a:noFill/>${outline}`
      : `<a:solidFill>${own.fill}</a:solidFill>${outline}`
  }
  if (kind === 'link') return `<a:solidFill>${colors.linkFill}</a:solidFill>${none}`
  if (kind === 'back') return `<a:solidFill>${colors.backFill}</a:solidFill>${none}`
  const outline = colors.line
    ? `<a:ln w="12700"><a:solidFill>${colors.line}</a:solidFill></a:ln>`
    : none
  return `<a:solidFill>${colors.fill}</a:solidFill>${outline}`
}

const pathGeometry = (pts: ReadonlyArray<readonly [number, number]>): string =>
  '<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="0" b="0"/><a:pathLst><a:path>' +
  pts
    .map(([x, y], i) => {
      const tag = i ? 'a:lnTo' : 'a:moveTo'
      return `<${tag}><a:pt x="${x}" y="${y}"/></${tag}>`
    })
    .join('') +
  '</a:path></a:pathLst></a:custGeom>'

const turn = (deg: number | undefined): string => (deg ? ` rot="${Math.round(deg * 60000)}"` : '')

function textXml(t: TextBlock): string {
  const alone = t.lines.length === 1 && !t.fromLeft
  const anchor = t.anchor ?? (t.lines.length === 1 ? 'ctr' : 't')
  const paragraphs = t.lines
    .map((l) => paragraphXml(l, t.sizePt, alone, t.oneSize ? l.level : t.topLevel))
    .join('')
  return (
    `<dsp:txBody><a:bodyPr wrap="square" lIns="${t.inset.l}" tIns="${t.inset.t}" rIns="${t.inset.r}" bIns="${t.inset.b}" anchor="${anchor}">` +
    `<a:noAutofit/></a:bodyPr><a:lstStyle/>${paragraphs}</dsp:txBody>` +
    (t.rot
      ? xfrm('dsp:txXfrm', t.area).replace('<dsp:txXfrm>', `<dsp:txXfrm${turn(t.rot)}>`)
      : xfrm('dsp:txXfrm', t.area))
  )
}

/**
 * The drawing of a diagram in one of this app's layouts, in a frame of the
 * given size (EMU): the picture a reader that does not lay diagrams out shows.
 * It is a pure function of the data part, the colours part, the theme's face and the frame.
 */
export function buildDgmDrawingXml(
  layout: DgmLayoutKey,
  dataXml: string,
  cx: number,
  cy: number,
  opts: DgmDrawingOptions = {},
): string {
  if (layout === 'basicProcess') return buildBasicProcessDrawingXml(dataXml, cx, cy, opts)
  const nodeLabel = dgmNodeLabel(layout)
  const colors = readDgmColors(opts.colorsXml, nodeLabel)
  const read = readDgmDataTree(dataXml)
  const officeMade = layout === 'organizationChart' && isOfficeChart(dataXml)
  const tree = officeMade ? withOfficeChartBranches(dataXml, read) : read
  const shapes = layOut(
    layout,
    tree.length ? tree : blank(1),
    cx,
    cy,
    opts.face,
    opts.mirrored,
    officeMade,
  )
  const first = tree[0]?.modelId ?? '0'
  let spare = 0
  const used = new Set<string>()
  // An item's id goes to the shape that holds its text, else to its first shape: PowerPoint
  // asks to repair a file whose drawing gives a point's id to a shape without text while
  // another shape of the drawing has that point's text.
  const named = new Map<number, LaidShape>()
  for (const s of shapes) {
    if (s.item == null || s.point || s.kind === 'link' || s.kind === 'line') continue
    const held = named.get(s.item)
    if (!held || (!held.text && s.text)) named.set(s.item, s)
  }
  const pictures = readDgmPictures(dataXml)
  const docId = pictures.size ? dgmDocId(dataXml) : undefined
  const xml = shapes.map((s) => {
    const node = s.item == null ? undefined : tree[s.item]
    const picture = s.photo && pictures.get((s.photo === 'doc' ? docId : node?.modelId) ?? '')
    // the arrow after an item has the transition's id
    const shown = s.point ?? (s.item != null && named.get(s.item) === s ? node : undefined)
    const modelId =
      shown && !used.has(shown.modelId)
        ? shown.modelId
        : s.kind === 'link' && node?.sibTransId
          ? node.sibTransId
          : besideId(node?.modelId ?? first, ++spare)
    used.add(modelId)
    const at =
      `<a:xfrm${turn(s.rot)}${s.flipV ? ' flipV="1"' : ''}><a:off x="${Math.round(s.x)}" y="${Math.round(s.y)}"/>` +
      `<a:ext cx="${Math.round(s.cx)}" cy="${Math.round(s.cy)}"/></a:xfrm>`
    const guides = Object.entries(s.adjs ?? (s.adj == null ? {} : { adj: s.adj }))
    const adjusted = guides.length
      ? `<a:avLst>${guides.map(([name, val]) => `<a:gd name="${name}" fmla="val ${val}"/>`).join('')}</a:avLst>`
      : '<a:avLst/>'
    const geometry = s.path
      ? pathGeometry(s.path)
      : `<a:prstGeom prst="${s.prst}">${s.kind === 'link' ? ARROW_SHAFT : adjusted}</a:prstGeom>`
    const label = s.label ?? (s.kind === 'node' ? nodeLabel : LABEL[s.kind])
    const own =
      s.label || s.kind === 'pale' || s.kind === 'light' || s.kind === 'line'
        ? readDgmLabelColors(opts.colorsXml, label)
        : undefined
    const paint = paintXml(s.kind, colors, own)
    return (
      `<dsp:sp modelId="${escapeXmlAttr(modelId)}">${DSP_NV}<dsp:spPr>` +
      `${at}${geometry}${picture ? paint.replace(SOLID_FILL, () => picture) : paint}</dsp:spPr>` +
      labelStyleXml('dsp', label, dgmLabelText(opts.colorsXml, label)) +
      `${s.text ? textXml(s.text) : ''}</dsp:sp>`
    )
  })
  return dgmDrawingXml(xml.join(''))
}
