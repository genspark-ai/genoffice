import type { DOMOutputSpec, Node as PmNode } from '@tiptap/pm/model'
import {
  holdsNoMarkup,
  holdsOnly,
  pastedWordElements,
  wordNames,
  type AllowedChildren,
} from './pasted-values'

type AttrKind = 'string' | 'number' | 'boolean' | 'record' | 'numbers'
type AttrKinds = Record<string, AttrKind>

/**
 * Table formatting that rides the clipboard HTML (the drawn CSS is never
 * parsed back). Identity and revision attrs stay out, as for paragraphs: a
 * pasted table is new content. So does continuationCells, keyed by positions
 * a partial copy no longer has.
 */
const TABLE_KINDS: AttrKinds = {
  colWidthsPct: 'numbers',
  widthPx: 'number',
  widthPct: 'number',
  tblWidth: 'record',
  tblWidthEdited: 'boolean',
  cellMar: 'record',
  cellSpacingTwips: 'number',
  tblFill: 'string',
  cellMarEdited: 'boolean',
  borders: 'record',
  tblAlign: 'string',
  tblFloat: 'string',
  tblFloatSource: 'string',
  tblFloatSuppressed: 'boolean',
  tblFloatXTwips: 'number',
  tblFloatYTwips: 'number',
  tblFloatHorzAnchor: 'string',
  tblFloatVertAnchor: 'string',
  tblFloatXSpec: 'string',
  tblFloatYSpec: 'string',
  tblFloatDistance: 'record',
  tblFloatWidthPx: 'number',
  tblFloatEdited: 'boolean',
  tblAutoFit: 'string',
  tblAutoFitEdited: 'boolean',
  tblFixedLayout: 'boolean',
  tblDrawFixed: 'boolean',
  tblDxaWidth: 'boolean',
  tblOverWide: 'boolean',
  indentTwips: 'number',
  tblIndentEdited: 'boolean',
  tblStyleId: 'string',
  tblLook: 'record',
  tblLookEdited: 'boolean',
  bordersFromStyle: 'boolean',
  tblRowBandSize: 'number',
  bidiVisual: 'boolean',
  bidiVisualEdited: 'boolean',
  tblCaption: 'string',
  tblDescription: 'string',
  tblAltEdited: 'boolean',
}

const ROW_KINDS: AttrKinds = {
  heightTwips: 'number',
  heightRule: 'string',
  repeatHeader: 'boolean',
  repeatHeaderEdited: 'boolean',
  cantSplit: 'boolean',
  cantSplitEdited: 'boolean',
  rawTrPr: 'string',
  rawTblPrEx: 'string',
}

const CELL_KINDS: AttrKinds = {
  vAlign: 'string',
  borders: 'record',
  rawTcPr: 'string',
  cellMar: 'record',
  collapsedBw: 'record',
  textDirection: 'string',
  noWrap: 'boolean',
  fitText: 'boolean',
  tcPrEdited: 'boolean',
  hideMark: 'boolean',
  widthPct: 'boolean',
  clipHeightTwips: 'number',
  gridGap: 'boolean',
  mergeGap: 'boolean',
  colwidth: 'numbers',
  fill: 'string',
  styleFill: 'string',
  styleBorders: 'record',
  color: 'string',
  bold: 'boolean',
  align: 'string',
}

const KINDS: Record<string, AttrKinds> = {
  docTable: TABLE_KINDS,
  docTableRow: ROW_KINDS,
  docTableCell: CELL_KINDS,
  docTableHeader: CELL_KINDS,
}

export const TABLE_CLIP_ATTR = 'data-tbl-clip'

const isRecord = (v: unknown): v is Record<string, unknown> =>
  typeof v === 'object' && v !== null && !Array.isArray(v)

function matches(v: unknown, kind: AttrKind): boolean {
  if (kind === 'record') return isRecord(v)
  if (kind === 'numbers') return Array.isArray(v) && v.every((n) => Number.isFinite(n))
  if (kind === 'number') return Number.isFinite(v)
  return typeof v === kind
}

const RAW_TAGS: Record<string, string> = {
  rawTcPr: 'w:tcPr',
  rawTrPr: 'w:trPr',
  rawTblPrEx: 'w:tblPrEx',
}
const RAW_KEYS = new Set(Object.keys(RAW_TAGS))
// a save escapes these
const TEXT_KEYS = new Set(['tblCaption', 'tblDescription'])

const SIDES = 'top left start bottom right end insideH insideV tl2br tr2bl'
/** what Word puts inside each property element; one not listed holds nothing */
const PROPERTY_CHILDREN: AllowedChildren = Object.fromEntries(
  Object.entries({
    'w:tcPr':
      'tcW gridSpan hMerge vMerge tcBorders shd noWrap tcMar textDirection tcFitText vAlign hideMark headers cnfStyle',
    'w:trPr':
      'cnfStyle divId gridBefore gridAfter wBefore wAfter cantSplit trHeight tblHeader tblCellSpacing jc hidden',
    'w:tblPrEx': 'tblW jc tblCellSpacing tblInd tblBorders shd tblLayout tblCellMar tblLook',
    'w:tcBorders': SIDES,
    'w:tblBorders': SIDES,
    'w:tcMar': SIDES,
    'w:tblCellMar': SIDES,
    'w:headers': 'header',
  }).map(([parent, names]) => [parent, wordNames(names)]),
)

/**
 * Raw property bytes land in the saved file as they are, and the clipboard
 * may be anybody's: one element of that name, holding only the properties
 * Word puts there.
 */
function isPropertyXml(xml: string, tag: string): boolean {
  const elements = pastedWordElements(xml)
  return (
    elements?.length === 1 &&
    elements[0].nodeName === tag &&
    holdsOnly(elements[0], PROPERTY_CHILDREN)
  )
}
const isPlain = (key: string, value: unknown) => TEXT_KEYS.has(key) || holdsNoMarkup(value)
const REVISION_MARKUP =
  /<w:(cellIns|cellDel|cellMerge|ins|del|tcPrChange|trPrChange|tblPrExChange)\b(?:[^>]*\/>|[\s\S]*?<\/w:\1>)/g

function clipPayload(node: PmNode): string | null {
  const kinds = KINDS[node.type.name]
  if (!kinds) return null
  const clip: Record<string, unknown> = {}
  for (const key of Object.keys(kinds)) {
    const v = node.attrs[key]
    if (v == null || v === node.type.spec.attrs?.[key]?.default) continue
    // the raw property bytes still hold the revisions the attrs leave behind
    clip[key] = RAW_KEYS.has(key) ? String(v).replace(REVISION_MARKUP, '') : v
  }
  return Object.keys(clip).length > 0 ? JSON.stringify(clip) : null
}

/** parseHTML getAttrs of a table, row or cell: the copied formatting, typed; null for foreign HTML */
export function clipboardTableAttrs(
  el: HTMLElement,
  nodeName: keyof typeof KINDS,
): Record<string, unknown> | null {
  const raw = el.getAttribute?.(TABLE_CLIP_ATTR)
  if (!raw) return null
  let parsed: unknown
  try {
    parsed = JSON.parse(raw)
  } catch {
    return null
  }
  if (!isRecord(parsed)) return null
  const attrs: Record<string, unknown> = {}
  for (const [key, kind] of Object.entries(KINDS[nodeName])) {
    const value = parsed[key]
    if (!matches(value, kind)) continue
    if (RAW_TAGS[key] ? !isPropertyXml(value as string, RAW_TAGS[key]) : !isPlain(key, value))
      continue
    attrs[key] = value
  }
  return Object.keys(attrs).length > 0 ? attrs : null
}

type NodeSpecs = Record<string, (node: PmNode) => DOMOutputSpec>

/** clipboard serializers of the table nodes: the page's own elements plus the formatting payload */
export function tableClipboardNodes(nodes: NodeSpecs): NodeSpecs {
  const out: NodeSpecs = {}
  for (const name of Object.keys(KINDS)) {
    const shown = nodes[name]
    if (!shown) continue
    out[name] = (node) => {
      const spec = shown(node)
      const payload = clipPayload(node)
      if (!payload || !Array.isArray(spec) || !isRecord(spec[1])) return spec
      const [tag, attrs, ...rest] = spec as [string, Record<string, unknown>, ...unknown[]]
      return [tag, { ...attrs, [TABLE_CLIP_ATTR]: payload }, ...rest] as unknown as DOMOutputSpec
    }
  }
  return out
}
