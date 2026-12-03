/** What this app's diagram layouts share: the pieces of a definition and of a laid-out drawing. */
import {
  bulletBlockHeightPt,
  DGM_MAX_FONT_PT,
  DGM_MIN_FONT_PT,
  EMU_PER_PT,
  levelSizePt,
  type DgmDataNode,
  type DgmStyleLabel,
  type TextLine,
} from './dgm-model'

/** A round rectangle's corner over its shorter side, as the preset has it unadjusted */
export const ROUND = 0.16667

export const SHRINK =
  '<dgm:ruleLst><dgm:rule type="primFontSz" val="5" fact="NaN" max="NaN"/></dgm:ruleLst>'
export const GROW = '<dgm:ruleLst><dgm:rule type="h" val="INF" fact="NaN" max="NaN"/></dgm:ruleLst>'
export const NO_SHAPE = '<dgm:shape r:blip=""><dgm:adjLst/></dgm:shape>'
export const ROOT_VARS = '<dgm:varLst><dgm:dir/><dgm:resizeHandles val="exact"/></dgm:varLst>'
export const BULLETS = '<dgm:varLst><dgm:bulletEnabled val="1"/></dgm:varLst>'

export type Sides = Record<'l' | 'r' | 't' | 'b', number>

export const margins = (fact: number | Sides): string =>
  (['l', 'r', 't', 'b'] as const)
    .map(
      (side) =>
        `<dgm:constr type="${side}Marg" refType="primFontSz" fact="${typeof fact === 'number' ? fact : fact[side]}"/>`,
    )
    .join('')

/** A preset shape; `adj` are its adjustments in the definition's own units, `rot` degrees clockwise */
export const shape = (type: string, adj: readonly number[] = [], rot?: number): string =>
  `<dgm:shape${rot ? ` rot="${rot}"` : ''} type="${type}" r:blip="">` +
  (adj.length
    ? `<dgm:adjLst>${adj.map((val, i) => `<dgm:adj idx="${i + 1}" val="${val}"/>`).join('')}</dgm:adjLst>`
    : '<dgm:adjLst/>') +
  '</dgm:shape>'

export const fact = (v: number): number => Number(v.toFixed(5))

interface Constraint {
  /** the child it is laid on, by name; the node itself when left out */
  on?: string
  /** a descendant it is laid on, by name */
  des?: string
  ref?: string
  /** the child the reference is read from; the node itself when left out */
  of?: string
  fact?: number
  val?: number
  op?: 'equ'
}

export const constr = (type: string, c: Constraint = {}): string =>
  `<dgm:constr type="${type}"` +
  (c.on ? ` for="ch" forName="${c.on}"` : c.des ? ` for="des" forName="${c.des}"` : '') +
  (c.ref ? ` refType="${c.ref}"` : '') +
  (c.of ? ` refFor="ch" refForName="${c.of}"` : '') +
  (c.op ? ` op="${c.op}"` : '') +
  (c.fact == null ? '' : ` fact="${fact(c.fact)}"`) +
  (c.val == null ? '' : ` val="${c.val}"`) +
  '/>'

/** One size for every node of a name: the largest at which the fullest of them still fits */
export const oneSize = (name: string): string =>
  constr('primFontSz', { des: name, op: 'equ', val: DGM_MAX_FONT_PT })

/** One size for the text of every item, whatever shape shows it */
export const ONE_SIZE_FOR_ALL = `<dgm:constr type="primFontSz" for="des" ptType="node" op="equ" val="${DGM_MAX_FONT_PT}"/>`

/** A child's place in a composite, as parts of the composite's width and height */
export const place = (name: string, at: Record<'l' | 't' | 'w' | 'h', number>): string =>
  constr('l', { on: name, ref: 'w', fact: at.l }) +
  constr('t', { on: name, ref: 'h', fact: at.t }) +
  constr('w', { on: name, ref: 'w', fact: at.w }) +
  constr('h', { on: name, ref: 'h', fact: at.h })

interface TextNode {
  label: DgmStyleLabel
  shape: string
  /** which points it shows */
  of: 'self' | 'desOrSelf' | 'des'
  margin: number | Sides
  params?: string
  /** constraints on the node itself, before its margins */
  own?: string
  /** right to left the side margins change places; names the choice */
  turn?: string
}

const PRES_OF = {
  self: '<dgm:presOf axis="self"/>',
  desOrSelf: '<dgm:presOf axis="desOrSelf" ptType="node"/>',
  des: '<dgm:presOf axis="des" ptType="node"/>',
}

/** Bulleted paragraphs from the top, set from the left: what is under an item */
export const UNDER =
  '<dgm:param type="stBulletLvl" val="1"/><dgm:param type="txAnchorVert" val="t"/>' +
  '<dgm:param type="parTxLTRAlign" val="l"/><dgm:param type="parTxRTLAlign" val="r"/>'

/** A text node's constraints: with `turn`, its side margins change places right to left */
export function turnedMargins(margin: number | Sides, own = '', turn?: string): string {
  const list = (m: number | Sides): string => `<dgm:constrLst>${own}${margins(m)}</dgm:constrLst>`
  if (turn == null || typeof margin === 'number') return list(margin)
  return byDirection(list(margin), list({ ...margin, l: margin.r, r: margin.l }), turn)
}

/** A shape that holds text, shrunk until the text fits it */
export const textNode = (name: string, n: TextNode): string =>
  `<dgm:layoutNode name="${name}" styleLbl="${n.label}">${BULLETS}` +
  `${n.params ? `<dgm:alg type="tx">${n.params}</dgm:alg>` : '<dgm:alg type="tx"/>'}${n.shape}` +
  PRES_OF[n.of] +
  `${turnedMargins(n.margin, n.own, n.turn)}${SHRINK}</dgm:layoutNode>`

/** A shape without text, or with `NO_SHAPE` a space */
export const plainNode = (name: string, shapeXml = NO_SHAPE, label?: DgmStyleLabel): string =>
  `<dgm:layoutNode name="${name}"${label ? ` styleLbl="${label}"` : ''}><dgm:alg type="sp"/>${shapeXml}` +
  '<dgm:presOf/><dgm:constrLst/><dgm:ruleLst/></dgm:layoutNode>'

/** A space after every item but the last */
export const gapAfter = (name: string): string =>
  `<dgm:forEach name="${name}s" axis="followSib" ptType="sibTrans" cnt="1">${plainNode(name)}</dgm:forEach>`

export const forEachItem = (name: string, body: string): string =>
  `<dgm:forEach name="${name}" axis="ch" ptType="node">${body}</dgm:forEach>`

/** `then` where the item at hand has something under it, `otherwise` where it has not */
export const ifHasUnder = (name: string, then: string, otherwise?: string): string =>
  `<dgm:choose name="${name}"><dgm:if name="${name}Yes" axis="ch" ptType="node" func="cnt" op="gte" val="1">${then}</dgm:if>` +
  (otherwise == null ? '' : `<dgm:else name="${name}No">${otherwise}</dgm:else>`) +
  '</dgm:choose>'

/** One thing left to right and another right to left; `tag` keeps the names apart in a definition */
export const byDirection = (ltr: string, rtl: string, tag = ''): string =>
  `<dgm:choose name="direction${tag}"><dgm:if name="leftToRight${tag}" func="var" arg="dir" op="equ" val="norm">${ltr}</dgm:if>` +
  `<dgm:else name="rightToLeft${tag}">${rtl}</dgm:else></dgm:choose>`

type At = Record<'l' | 't' | 'w' | 'h', number>

/** A place as it stands in a mirror */
export const mirrored = <T extends At>(at: T): T => ({ ...at, l: fact(1 - at.l - at.w) })

/** Children's places in a composite, and the same in a mirror when the diagram runs right to left */
export const placesByDirection = (at: Record<string, At>, rest = '', tag = ''): string => {
  const list = (turn: boolean): string =>
    `<dgm:constrLst>${Object.entries(at)
      .map(([name, p]) => place(name, turn ? mirrored(p) : p))
      .join('')}${rest}</dgm:constrLst>`
  return byDirection(list(false), list(true), tag)
}

export const rootNode = (name: string, body: string): string =>
  `<dgm:layoutNode name="${name}">${ROOT_VARS}${body}</dgm:layoutNode>`

export interface Box {
  x: number
  y: number
  cx: number
  cy: number
}

/** One shape of a laid-out diagram */
export interface DgmShapeBox extends Box {
  kind: 'node' | 'link' | 'back' | 'detail' | 'pale' | 'light' | 'line'
  prst: string
  /** clockwise, in degrees */
  rot?: number
  /** the preset's adjustment, where the layout sets it */
  adj?: number
  /** drawn upside down: a line that rises to the right */
  flipV?: boolean
  /** the preset's adjustments by name, where it has more than one */
  adjs?: Record<string, number>
  /** which top-level item it shows, or follows */
  item?: number
  /** a line of its own shape: its points in order, from the box's corner */
  path?: ReadonlyArray<readonly [number, number]>
  /** a picture goes in it: its item's, or with 'doc' the diagram's one */
  photo?: 'item' | 'doc'
}

export interface TextBlock {
  lines: TextLine[]
  /** the size of the shallowest level in the block */
  sizePt: number
  topLevel: number
  area: Box
  inset: Sides
  /** every level is of `sizePt` */
  oneSize?: boolean
  /** every paragraph from the left, whatever the block holds */
  fromLeft?: boolean
  anchor?: 't' | 'ctr' | 'b'
  /** the text's own turn, clockwise in degrees, where its shape is turned and it is not */
  rot?: number
}

export interface LaidShape extends DgmShapeBox {
  text?: TextBlock
  /** the label it takes its look from, where its kind does not say */
  label?: DgmStyleLabel
  /** the point it shows, when that is not the top-level item */
  point?: DgmDataNode
}

export type Face = string | undefined

// PowerPoint gives a connector that runs straight down or across a box this wide about it
const STRAIGHT = 91440

/** A connector drawn as PowerPoint draws one: a single line through its points (EMU) */
export function linkShape(pts: ReadonlyArray<readonly [number, number]>): DgmShapeBox {
  const xs = pts.map((p) => p[0])
  const ys = pts.map((p) => p[1])
  let [x, y] = [Math.round(Math.min(...xs)), Math.round(Math.min(...ys))]
  let cx = Math.round(Math.max(...xs)) - x
  let cy = Math.round(Math.max(...ys)) - y
  if (!cx && cy) [x, cx] = [x - STRAIGHT / 2, STRAIGHT]
  else if (!cy && cx) [y, cy] = [y - STRAIGHT / 2, STRAIGHT]
  return {
    kind: 'line',
    prst: 'line',
    x,
    y,
    cx,
    cy,
    path: pts.map((p) => [Math.round(p[0]) - x, Math.round(p[1]) - y] as const),
  }
}

export const blank = (n: number): DgmDataNode[] =>
  Array.from({ length: n }, (_v, i) => ({ modelId: String(i), text: '' }))

const sides = (m: number | Sides): Sides => (typeof m === 'number' ? { l: m, r: m, t: m, b: m } : m)

/** The text of a shape in the area it gives text, a margin of parts of its size from it */
export const nodeText = (
  lines: TextLine[],
  sizePt: number,
  area: Box,
  margin: number | Sides,
): TextBlock => {
  const m = sides(margin)
  const emu = (part: number) => Math.round(part * sizePt * EMU_PER_PT)
  return {
    lines,
    sizePt,
    topLevel: 0,
    area,
    inset: { l: emu(m.l), t: emu(m.t), r: emu(m.r), b: emu(m.b) },
  }
}

/**
 * The size shared by every block of what is under an item: the largest at which each block's
 * bulleted paragraphs, which are 0.78 of it, fit their box less a margin of `margin` of it.
 */
export function fitUnderPt(
  blocks: ReadonlyArray<{ lines: readonly TextLine[]; box: Box }>,
  margin: number,
  face: Face,
): number {
  for (let size = DGM_MAX_FONT_PT; size > DGM_MIN_FONT_PT; size--) {
    const fits = blocks.every(({ lines, box }) => {
      if (!lines.length) return true
      const inner = (emu: number) => emu / EMU_PER_PT - 2 * margin * size
      const need = bulletBlockHeightPt(lines, levelSizePt(size, 1), inner(box.cx), face)
      return need != null && need <= inner(box.cy)
    })
    if (fits) return size
  }
  return DGM_MIN_FONT_PT
}

/** What is under an item, as bullets from the top of a box, at the size the blocks share */
export const underText = (
  lines: TextLine[],
  sizePt: number,
  box: Box,
  margin: number,
): TextBlock => {
  const inset = Math.round(margin * sizePt * EMU_PER_PT)
  return {
    lines,
    sizePt: levelSizePt(sizePt, 1),
    topLevel: 1,
    oneSize: true,
    area: box,
    inset: { l: inset, t: inset, r: inset, b: inset },
    anchor: 't',
  }
}
