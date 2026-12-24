import type { Node as PmNode } from '@tiptap/pm/model'
import { isDrawnBorder } from './border-metrics'

/**
 * Table formatting one row states for itself (w:tblPrEx): what the rows of a
 * table joined under another need to keep their borders, shading and cell
 * margins, the table properties being the upper table's from then on.
 */

type Line = { style: string; szEighths?: number; color?: string }
const BORDER_SIDES = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'] as const
const MARGIN_SIDES = ['top', 'left', 'bottom', 'right'] as const
type BorderSide = (typeof BORDER_SIDES)[number]
type MarginSide = (typeof MARGIN_SIDES)[number]
const WORD_CELL_MARGIN: Record<MarginSide, number> = { top: 0, left: 108, bottom: 0, right: 108 }

export interface RowLook {
  borders?: Record<BorderSide, Line>
  fill?: string
  cellMar?: Record<MarginSide, number>
}

const lineKey = (line: Line | undefined): string =>
  line && isDrawnBorder(line)
    ? `${line.style}/${line.szEighths ?? 4}/${(line.color ?? 'auto').toLowerCase()}`
    : ''

const marginsOf = (table: PmNode): Record<MarginSide, number> => ({
  ...WORD_CELL_MARGIN,
  ...((table.attrs.cellMar as Partial<Record<MarginSide, number>> | null) ?? {}),
})

/**
 * What the lower table's rows must state to look as they did under their own
 * table properties: null when both tables agree, false when a row exception
 * cannot say it (no shading over a shaded upper table, another cell spacing).
 */
export function rowLookUnder(upper: PmNode, lower: PmNode): RowLook | null | false {
  if ((upper.attrs.cellSpacingTwips ?? 0) !== (lower.attrs.cellSpacingTwips ?? 0)) return false
  const look: RowLook = {}
  const ours = (lower.attrs.borders ?? {}) as Partial<Record<BorderSide, Line>>
  const theirs = (upper.attrs.borders ?? {}) as Partial<Record<BorderSide, Line>>
  if (BORDER_SIDES.some((side) => lineKey(ours[side]) !== lineKey(theirs[side])))
    look.borders = Object.fromEntries(
      BORDER_SIDES.map((side) => [side, ours[side] ?? { style: 'nil' }]),
    ) as Record<BorderSide, Line>
  const fill = (lower.attrs.tblFill as string | null) ?? null
  if (fill !== ((upper.attrs.tblFill as string | null) ?? null)) {
    if (!fill) return false
    look.fill = fill
  }
  const margins = marginsOf(lower)
  const upperMargins = marginsOf(upper)
  if (MARGIN_SIDES.some((side) => margins[side] !== upperMargins[side])) look.cellMar = margins
  return Object.keys(look).length > 0 ? look : null
}

const attr = (value: string | number): string =>
  String(value)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')

function lineXml(side: BorderSide, line: Line): string {
  if (!isDrawnBorder(line)) return `<w:${side} w:val="nil"/>`
  return `<w:${side} w:val="${attr(line.style)}" w:sz="${line.szEighths ?? 4}" w:space="0" w:color="${attr(line.color ?? 'auto')}"/>`
}

interface XmlChild {
  name: string
  xml: string
}

/** the child elements of `<w:tag>` element; null when the bytes are not that */
function childrenOf(xml: string, tag: string): XmlChild[] | null {
  const outer = new RegExp(`^<w:${tag}(?:\\s[^>]*)?>([\\s\\S]*)</w:${tag}>$`).exec(xml.trim())
  if (!outer) return null
  const inner = outer[1]
  const child = /\s*<w:([A-Za-z0-9]+)\b[^>]*?(?:\/>|>[\s\S]*?<\/w:\1>)\s*/y
  const out: XmlChild[] = []
  while (child.lastIndex < inner.length) {
    const match = child.exec(inner)
    if (!match) return null
    out.push({ name: match[1], xml: match[0].trim() })
  }
  return out
}

/** `added` children the element does not state yet, each at its place in the schema's sequence */
function withChildren(existing: XmlChild[], added: XmlChild[], order: string[][]): XmlChild[] {
  const rank = (name: string) => {
    const at = order.findIndex((names) => names.includes(name))
    return at < 0 ? order.length : at
  }
  const stated = new Set(existing.map((child) => rank(child.name)))
  return [...existing, ...added.filter((child) => !stated.has(rank(child.name)))]
    .map((child, i) => ({ child, i }))
    .sort((a, b) => rank(a.child.name) - rank(b.child.name) || a.i - b.i)
    .map(({ child }) => child)
}

const SIDE_ORDER = [
  ['top'],
  ['left', 'start'],
  ['bottom'],
  ['right', 'end'],
  ['insideH'],
  ['insideV'],
]
const EXCEPTION_ORDER = [
  ['tblW'],
  ['jc'],
  ['tblCellSpacing'],
  ['tblInd'],
  ['tblBorders'],
  ['shd'],
  ['tblLayout'],
  ['tblCellMar'],
  ['tblLook'],
  ['tblPrExChange'],
]

/**
 * The row's w:tblPrEx bytes stating `look`. What the row already states for
 * itself stays: only the sides and properties it leaves open are added. Null
 * when the row's existing bytes cannot be read.
 */
export function tblPrExWith(raw: string | null, look: RowLook): string | null {
  const existing = raw ? childrenOf(raw, 'tblPrEx') : []
  if (!existing) return null
  const added: XmlChild[] = []
  const container = (name: string, sides: XmlChild[]): boolean => {
    const at = existing.findIndex((child) => child.name === name)
    if (at < 0) {
      added.push({ name, xml: `<w:${name}>${sides.map((s) => s.xml).join('')}</w:${name}>` })
      return true
    }
    const stated = childrenOf(existing[at].xml, name)
    if (!stated) return false
    const merged = withChildren(stated, sides, SIDE_ORDER)
    existing[at] = { name, xml: `<w:${name}>${merged.map((s) => s.xml).join('')}</w:${name}>` }
    return true
  }
  if (look.borders) {
    const lines = look.borders
    const sides = BORDER_SIDES.map((side) => ({ name: side, xml: lineXml(side, lines[side]) }))
    if (!container('tblBorders', sides)) return null
  }
  if (look.fill)
    added.push({
      name: 'shd',
      xml: `<w:shd w:val="clear" w:color="auto" w:fill="${attr(look.fill)}"/>`,
    })
  if (look.cellMar) {
    const margins = look.cellMar
    const sides = MARGIN_SIDES.map((side) => ({
      name: side,
      xml: `<w:${side} w:w="${Math.max(0, Math.round(margins[side]))}" w:type="dxa"/>`,
    }))
    if (!container('tblCellMar', sides)) return null
  }
  const children = withChildren(existing, added, EXCEPTION_ORDER)
  return `<w:tblPrEx>${children.map((child) => child.xml).join('')}</w:tblPrEx>`
}

/** where a cell sits for the exception's lines: on the table's edge or inside it */
export interface CellPlace {
  firstInRow: boolean
  lastInRow: boolean
  firstRow: boolean
  lastRow: boolean
}

/**
 * The cell's attrs with the row's exception resolved onto them the way the
 * document reader does it: outer sides take the table-edge lines, inner ones
 * insideH / insideV, and what the cell states itself stays on top.
 */
export function cellAttrsUnder(
  attrs: Record<string, unknown>,
  look: RowLook,
  place: CellPlace,
): Record<string, unknown> {
  const out = { ...attrs }
  const b = look.borders
  if (b) {
    out.borders = {
      top: place.firstRow ? b.top : b.insideH,
      left: place.firstInRow ? b.left : b.insideV,
      bottom: place.lastRow ? b.bottom : b.insideH,
      right: place.lastInRow ? b.right : b.insideV,
      ...((attrs.borders as Record<string, Line> | null) ?? {}),
    }
  }
  if (look.cellMar)
    out.cellMar = { ...look.cellMar, ...((attrs.cellMar as Record<string, number> | null) ?? {}) }
  if (look.fill && !attrs.fill) out.fill = look.fill
  return out
}
