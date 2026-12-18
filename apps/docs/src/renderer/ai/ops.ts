import {
  OP_CONTRACTS,
  FONT_KEYS,
  PARA_KEYS,
  IMAGE_KEYS,
  IMAGE_POSITION_BASES,
  IMAGE_WRAP_MODES,
} from '../../shared/op-contracts'
import { checkPlaceholders, placeholderSource, REDACT_MARK } from './redact'
import type { Editor } from '@tiptap/core'
import type { Node as PmDocNode, Schema } from '@tiptap/pm/model'
import type { Transaction } from '@tiptap/pm/state'
import { TableMap } from '@tiptap/pm/tables'
import { generateTocFieldXml, type TabStop, type TocEntry } from '@genoffice/docx-engine'
import { isEastAsianFontName } from '../font-list'
import { t } from '../i18n/locale'
import { blockRangePositions, hasDeletionRevision, isTrackedDeleted, liveText } from './doc-utils'
import { tabSpecsToStops, validateTabs, type TabSpec } from './tab-stops'
import { styleOpDefs, type AiStyleAccess } from './style-ops'
import { fieldOpDefs } from './field-ops'
import { tableOpDefs } from './table-ops'
import { compileFind, findInDoc } from '../editor/find'
import type { DocsEngineTarget } from '../../shared/document-query'
import { describeStructureDeletion, inventoryStructures } from './structure-inventory'
import type { DocsStructurePlan } from '../../shared/structure-plan'
import { EMU_PER_PX } from '../editor/anchor-geometry'
import {
  canEditBodyPicture,
  inlineParagraphOf,
  runPictureWrapPatch,
  mapPictureRange,
  replacePictureRepresentation,
  standaloneFloatOf,
  standalonePictureOffsetPatch,
  standalonePictureWrapPatch,
} from '../editor/picture-layout'

/**
 * Canonical edit ops for the document. The model (apply_ops) and, later, the
 * ribbon issue the same flat `{ op, target, ...fields }` records: a registry
 * validates the whole batch up front and applies it as one ProseMirror
 * transaction, so one undo reverts the batch. Fields are patches: a present
 * key sets the property, null clears it, an absent key leaves it untouched.
 * The docx round trip is untouched — changed nodes become dirty via the normal
 * signature comparison and regenerate on save; docxIndex anchors are never
 * modified here.
 */

// ---- target ----

/** All given conditions filter with AND; at least one condition is required */
export interface Target {
  engine?: DocsEngineTarget
  /** 'image' matches picture blocks; 'table' matches editable tables. */
  nodeType?: 'docHeading' | 'docParagraph' | 'docListItem' | 'image' | 'table'
  /** Restrict heading level (only with nodeType: 'docHeading') */
  headingLevel?: number
  /** The block's plain text contains this substring (case-sensitive unless matchCase: false) */
  containsText?: string
  matchCase?: boolean
  /** By block index (the index output by buildDocumentContext, 0-based, current PM doc top-level order) */
  blockIndexes?: number[]
  /** 'selection' = only blocks covered by the current selection (run-level ops narrow to the selected characters); default = whole document */
  scope?: 'selection' | 'document'
  /** explicit ProseMirror range standing in for the selection (UI callers that captured a range earlier) */
  range?: { from: number; to: number }
}

export interface FontFields {
  bold?: boolean
  italic?: boolean
  underline?: boolean
  strike?: boolean
  color?: string | null
  highlight?: string | null
  /** points */
  fontSize?: number | null
  fontFamily?: string | null
  baseline?: 'superscript' | 'subscript' | 'none' | null
  link?: { url: string } | null
}

export interface ParagraphFields {
  align?: 'left' | 'center' | 'right' | 'justify' | null
  lineSpacing?: number | null
  indentLeft?: number | null
  indentRight?: number | null
  /** twips; positive = first-line indent, negative = hanging indent */
  indentFirstLine?: number | null
  spaceBefore?: number | null
  spaceAfter?: number | null
  pageBreakBefore?: boolean
  shadingFill?: string | null
  /** Paragraph borders, a subset of "tblr" */
  borders?: string | null
  /** the paragraph's own tab stops; [] or null clears them, a `clear` entry cancels a style stop */
  tabs?: TabSpec[] | null
}

export interface Op {
  op: string
  target?: Target
  [key: string]: unknown
}

export interface OpContext {
  engineEpoch?: { documentId: string; revision: number }
  /** numbering context so converted list items join real docx numbering on save */
  numIds?: { bullet: string | null; ordered: string | null } | null
  /** record the batch's changes as tracked revisions under this author */
  track?: { author: string } | null
  /**
   * Selection frozen when the model last saw the doc. scope:'selection'
   * resolves against this instead of the live selection, so the user clicking
   * elsewhere mid-run cannot retarget the op. from/to (PM positions) keep a
   * partial selection character-precise; without them the block range is used.
   */
  selection?: { startIndex: number; endIndex: number; from?: number; to?: number } | null
  /** who issues the batch: the model (default) or the app's own UI (ribbon, shortcuts, dialogs) */
  source?: 'ai' | 'ui'
  /** flag changed blocks with the yellow AI highlight (default: only for source 'ai') */
  markAi?: boolean
  /** Build and validate the full transaction, then discard it without dispatch. */
  dryRun?: boolean
  /** style catalog for applyStyle (ids, heading levels, pending define_style entries) */
  styles?: AiStyleAccess
}

/** the changed-block highlight belongs to AI edits only */
const wantsAiMark = (ctx: OpContext): boolean => ctx.markAi ?? ctx.source !== 'ui'

export interface OpResult {
  structurePlan?: DocsStructurePlan
  structuralEffectCount?: number
  structuralEffectsComplete?: boolean
  structuralEffects?: Array<{
    reference: string
    kind: string
    effect: 'removed' | 'marked-for-deletion'
  }>
  op: string
  matched: number
  changed: number
  skippedProtected: number
  /** targets skipped because the text is a pending tracked deletion */
  skippedDeleted?: number
  /** Exact occurrence/cell counts, separate from the legacy block totals. */
  matchCount?: number
  changeCount?: number
  detail?: string
}

export interface ExecuteOutcome {
  structurePlan?: DocsStructurePlan
  previewResults?: OpResult[]
  ok: boolean
  results: OpResult[]
  summary: string
  error?: string
  /** one line per op, in order (always on success, alone on dryRun) */
  plan?: string[]
  /** Whether the validated provisional document differs; previews never dispatch it. */
  wouldChange?: boolean
}

// ---- registry ----

export interface SelRange {
  from: number
  to: number
}

export interface RunEnv {
  tr: Transaction
  schema: Schema
  sel: SelRange
  ctx: OpContext
  editor: Editor
}

export interface OpDef {
  name: string
  /** one-line usage: listed in the tool description, appended to validation errors */
  signature: string
  /** keys allowed besides op / target */
  keys: readonly string[]
  /** target is required (default), optional, or not accepted */
  target: 'required' | 'optional' | 'none'
  /** UI-only: never listed for the model, rejected as unknown when the source is the model */
  hidden?: boolean
  validate(op: Op, where: string): string | null
  apply(op: Op, env: RunEnv): OpResult
}

const REGISTRY = new Map<string, OpDef>()

function register(def: OpDef): void {
  REGISTRY.set(def.name, def)
}

const callable = () => [...REGISTRY.values()].filter((d) => !d.hidden)

/** ops the model may call */
export function opNames(): string[] {
  return callable().map((d) => d.name)
}

export function opSignatures(): string[] {
  return callable().map((d) => d.signature)
}

// ---- validation ----

const NODE_TYPES = ['docHeading', 'docParagraph', 'docListItem', 'image', 'table'] as const
const BASELINES = ['superscript', 'subscript', 'none'] as const
const ALIGNS = ['left', 'center', 'right', 'justify'] as const

function validateTarget(target: unknown, where: string): string | null {
  if (!target || typeof target !== 'object') return `${where}: missing target`
  const tg = target as Target
  if (tg.nodeType !== undefined && !NODE_TYPES.includes(tg.nodeType)) {
    return `${where}: unknown nodeType "${String(tg.nodeType)}"`
  }
  if (
    tg.headingLevel !== undefined &&
    (!Number.isInteger(tg.headingLevel) || tg.headingLevel < 1 || tg.headingLevel > 6)
  ) {
    return `${where}: headingLevel must be an integer between 1 and 6`
  }
  if (
    tg.blockIndexes !== undefined &&
    (!Array.isArray(tg.blockIndexes) || tg.blockIndexes.some((i) => !Number.isInteger(i) || i < 0))
  ) {
    return `${where}: blockIndexes must be an array of non-negative integers`
  }
  if (tg.range !== undefined) {
    const r = tg.range as { from?: unknown; to?: unknown } | null
    if (!r || typeof r.from !== 'number' || typeof r.to !== 'number' || r.from > r.to) {
      return `${where}: range must be { from, to } positions with from ≤ to`
    }
  }
  const hasCondition =
    tg.engine !== undefined ||
    tg.nodeType !== undefined ||
    tg.headingLevel !== undefined ||
    typeof tg.containsText === 'string' ||
    (Array.isArray(tg.blockIndexes) && tg.blockIndexes.length > 0) ||
    tg.scope === 'selection' ||
    tg.scope === 'document' ||
    tg.range !== undefined
  if (!hasCondition)
    return `${where}: target requires at least one condition (use {"scope":"document"} for the whole document)`
  return null
}

const isEmptyTarget = (v: unknown): boolean =>
  !!v && typeof v === 'object' && !Array.isArray(v) && Object.keys(v).length === 0

function validateShape(op: Op, def: OpDef, where: string): string | null {
  if (def.target === 'none' && op.target !== undefined) {
    return `${where}: does not take a target`
  }
  if (def.target === 'optional' && isEmptyTarget(op.target)) delete op.target
  if (def.target === 'required' || op.target !== undefined) {
    const error = validateTarget(op.target, where)
    if (error) return error
  }
  const unknown = Object.keys(op).filter(
    (k) => k !== 'op' && k !== 'target' && k !== 'deleteStructures' && !def.keys.includes(k),
  )
  if (unknown.length > 0) {
    return `${where}: unknown field(s) ${unknown.join(', ')}; allowed: ${def.keys.join(', ')}`
  }
  return null
}

const present = (op: Op, keys: readonly string[]): string[] =>
  keys.filter((k) => op[k] !== undefined)

const HEX = /^#?([0-9a-f]{6})$/i

/** "#RRGGBB" or "RRGGBB" -> "RRGGBB"; null passes through */
function normalizeHex(value: unknown, where: string, field: string): string | null {
  if (value === null) return null
  const m = typeof value === 'string' ? HEX.exec(value.trim()) : null
  if (!m)
    throw new Error(
      `${where}: ${field} must be a 6-digit hex color like "#1A73E8" (or null to clear)`,
    )
  return m[1].toUpperCase()
}

function checkHex(value: unknown, where: string, field: string): string | null {
  try {
    normalizeHex(value, where, field)
    return null
  } catch (e) {
    return e instanceof Error ? e.message : String(e)
  }
}

const isNumberOrNull = (v: unknown) => v === null || (typeof v === 'number' && Number.isFinite(v))
/** a present number must be positive; null (= clear) passes */
const isPositiveOrNull = (v: unknown) =>
  v === null || (typeof v === 'number' && Number.isFinite(v) && v > 0)
/** Word's w:sz range is 2..3276 half-points. */
export const MIN_FONT_SIZE_PT = 1
export const MAX_FONT_SIZE_PT = 1638
const isFontSizeOrNull = (v: unknown) =>
  v === null ||
  (typeof v === 'number' && Number.isFinite(v) && v >= MIN_FONT_SIZE_PT && v <= MAX_FONT_SIZE_PT)
const isStringOrNull = (v: unknown) => v === null || typeof v === 'string'

function validateFontFields(op: Op, where: string): string | null {
  for (const k of ['bold', 'italic', 'underline', 'strike'] as const) {
    if (op[k] !== undefined && typeof op[k] !== 'boolean') return `${where}: ${k} must be a boolean`
  }
  if (op.color !== undefined) {
    const error = checkHex(op.color, where, 'color')
    if (error) return error
  }
  if (op.highlight !== undefined && !isStringOrNull(op.highlight)) {
    return `${where}: highlight must be a color name / hex string or null`
  }
  if (op.fontSize !== undefined && !isFontSizeOrNull(op.fontSize)) {
    return `${where}: fontSize must be ${MIN_FONT_SIZE_PT}-${MAX_FONT_SIZE_PT}pt (or null to clear)`
  }
  if (op.fontFamily !== undefined && !isStringOrNull(op.fontFamily)) {
    return `${where}: fontFamily must be a string or null`
  }
  if (
    op.baseline !== undefined &&
    op.baseline !== null &&
    !(BASELINES as readonly string[]).includes(String(op.baseline))
  ) {
    return `${where}: baseline must be superscript / subscript / none (or null)`
  }
  if (op.link !== undefined && op.link !== null) {
    const link = op.link as { url?: unknown }
    if (!link || typeof link !== 'object' || typeof link.url !== 'string') {
      return `${where}: link must be { url } or null`
    }
  }
  if (present(op, FONT_KEYS).length === 0) {
    return `${where}: give at least one font field (${FONT_KEYS.join(', ')})`
  }
  return null
}

function validateParagraphFields(op: Op, where: string): string | null {
  if (
    op.align !== undefined &&
    op.align !== null &&
    !(ALIGNS as readonly string[]).includes(String(op.align))
  ) {
    return `${where}: align must be left / center / right / justify (or null)`
  }
  for (const k of [
    'lineSpacing',
    'indentLeft',
    'indentRight',
    'indentFirstLine',
    'spaceBefore',
    'spaceAfter',
  ] as const) {
    if (op[k] !== undefined && !isNumberOrNull(op[k]))
      return `${where}: ${k} must be a number or null`
  }
  if (op.pageBreakBefore !== undefined && typeof op.pageBreakBefore !== 'boolean') {
    return `${where}: pageBreakBefore must be a boolean`
  }
  if (op.shadingFill !== undefined) {
    const error = checkHex(op.shadingFill, where, 'shadingFill')
    if (error) return error
  }
  if (op.borders !== undefined && op.borders !== null) {
    if (typeof op.borders !== 'string' || !/^[tblr]*$/.test(op.borders)) {
      return `${where}: borders must be a subset of "tblr" (or null)`
    }
  }
  if (op.tabs !== undefined) {
    const error = validateTabs(op.tabs, where)
    if (error) return error
  }
  if (present(op, PARA_KEYS).length === 0) {
    return `${where}: give at least one paragraph field (${PARA_KEYS.join(', ')})`
  }
  return null
}

/** the paragraph's tabStops attr with its own stops replaced; display-only (style-inherited,
 *  w:ptab) entries survive except where a new stop or a clear sits at their position */
function mergeTabStopsAttr(existing: unknown, direct: TabStop[]): string {
  let displayOnly: TabStop[] = []
  if (typeof existing === 'string') {
    try {
      const parsed: unknown = JSON.parse(existing)
      if (Array.isArray(parsed))
        displayOnly = (parsed as TabStop[]).filter((s) => s.inherited || s.rel)
    } catch {
      /* malformed attr: no display-only stops */
    }
  }
  const taken = new Set(direct.map((s) => s.pos))
  const kept = displayOnly.filter((s) => !taken.has(s.pos))
  return JSON.stringify([...direct, ...kept].sort((a, b) => a.pos - b.pos))
}

function validateAfterBlockIndex(op: Op, where: string): string | null {
  if (!Number.isInteger(op.afterBlockIndex) || Number(op.afterBlockIndex) < -1) {
    return `${where}: afterBlockIndex must be an integer ≥ -1 (-1 = start of document)`
  }
  return null
}

// ---- target matching ----

export interface TopBlock {
  index: number
  pos: number
  node: PmDocNode
  /** absolute range of the selected characters inside this block (partial selection); run-level ops stay inside it */
  clip?: SelRange
}

function topLevelBlocks(doc: PmDocNode): TopBlock[] {
  const out: TopBlock[] = []
  let index = 0
  doc.forEach((node, offset) => {
    out.push({ index, pos: offset, node })
    index++
  })
  return out
}

function blockText(node: PmDocNode): string {
  if (node.type.name === 'docProtected') {
    return [node.attrs.label, node.attrs.previewText].filter(Boolean).join(' ')
  }
  // match against current content only, or targets would hit already-deleted revision text
  return liveText(node)
}

function matchTarget(
  doc: PmDocNode,
  target: Target,
  sel: SelRange,
  includeMixedPictures = false,
): TopBlock[] {
  return topLevelBlocks(doc).filter((b) => {
    if (target.blockIndexes && !target.blockIndexes.includes(b.index)) return false
    let embeddedPictures: PmDocNode[] = []
    if (target.nodeType === 'image') {
      if (b.node.isTextblock && (includeMixedPictures || b.node.childCount === 1))
        embeddedPictures = b.node.content.content.filter((node) => canEditBodyPicture(node, 1))
      if (
        !embeddedPictures.length &&
        (b.node.type.name !== 'docProtected' || b.node.attrs.blockType !== 'image')
      )
        return false
    } else if (target.nodeType === 'table') {
      if (b.node.type.name !== 'docTable') return false
    } else if (target.nodeType && b.node.type.name !== target.nodeType) {
      return false
    }
    if (target.headingLevel !== undefined) {
      if (b.node.type.name !== 'docHeading') return false
      if (Number(b.node.attrs.level) !== target.headingLevel) return false
    }
    if (target.containsText) {
      const text = [blockText(b.node), ...embeddedPictures.map((node) => node.attrs.label)]
        .filter(Boolean)
        .join(' ')
      const hit =
        target.matchCase === false
          ? text.toLowerCase().includes(target.containsText.toLowerCase())
          : text.includes(target.containsText)
      if (!hit) return false
    }
    const scoped = scopedRange(target, sel)
    if (scoped) {
      const from = b.pos
      const to = b.pos + b.node.nodeSize
      const overlaps = to > scoped.from && from < scoped.to
      const caretInside = scoped.from === scoped.to && scoped.from >= from && scoped.from <= to
      if (!overlaps && !caretInside) return false
      if (overlaps && scoped.from < scoped.to && b.node.isTextblock) {
        const contentFrom = from + 1
        const contentTo = contentFrom + b.node.content.size
        const clipFrom = Math.max(scoped.from, contentFrom)
        const clipTo = Math.min(scoped.to, contentTo)
        if (clipFrom > contentFrom || clipTo < contentTo) b.clip = { from: clipFrom, to: clipTo }
      }
    }
    return true
  })
}

/** the range a selection-style target resolves against: an explicit range, else the (frozen or live) selection */
function scopedRange(target: Target, sel: SelRange): SelRange | null {
  if (target.range) return target.range
  return target.scope === 'selection' ? sel : null
}

const PARAGRAPH_TYPES = new Set(['docParagraph', 'docHeading', 'docListItem'])

interface ParagraphHit {
  node: PmDocNode
  pos: number
}

/**
 * Paragraph-like nodes an op formats inside a matched block: the block itself
 * when it is a text block; for containers (tables) the nested paragraphs, kept
 * to the scoped range when the target is selection-based — the ribbon's
 * "align" inside a table cell must reach that cell's paragraph only.
 */
function paragraphsIn(b: TopBlock, scoped: SelRange | null): ParagraphHit[] {
  if (b.node.type.name === 'docProtected') return []
  if (b.node.isTextblock) return [{ node: b.node, pos: b.pos }]
  const hits: ParagraphHit[] = []
  b.node.descendants((node, offset) => {
    if (!PARAGRAPH_TYPES.has(node.type.name)) return true
    const pos = b.pos + 1 + offset
    const end = pos + node.nodeSize
    if (scoped) {
      const overlaps = end > scoped.from && pos < scoped.to
      const caretInside = scoped.from === scoped.to && scoped.from >= pos && scoped.from <= end
      if (!overlaps && !caretInside) return false
    }
    hits.push({ node, pos })
    return false
  })
  return hits
}

/** true when [from, to) lies inside the block's selected span (no clip = whole block is fair game) */
/** Text blocks a character-level scan visits inside a top block: the block itself, or the paragraphs nested in a container such as a table (kept to the scoped range) */
function scanParagraphs(b: TopBlock, scoped: SelRange | null): ParagraphHit[] {
  return paragraphsIn(b, scoped)
}

/** a character span is in play when it lies inside the top block's clip and, for nested paragraphs, inside the scoped range (a caret-only scope leaves the block whole, as matchTarget does) */
function insideScope(b: TopBlock, scoped: SelRange | null, from: number, to: number): boolean {
  if (!insideClip(b, from, to)) return false
  if (!scoped || b.node.isTextblock || scoped.from === scoped.to) return true
  return from >= scoped.from && to <= scoped.to
}

function insideClip(b: TopBlock, from: number, to: number): boolean {
  return !b.clip || (from >= b.clip.from && to <= b.clip.to)
}

const targetOf = (op: Op): Target => op.target as Target

// ---- executors (each reads tr.doc fresh, so sequential ops compose) ----

const BOOL_MARK_TYPES: Record<string, string> = {
  bold: 'bold',
  italic: 'italic',
  underline: 'underline',
  strike: 'strike',
}

/** attrs for a block the op changed: the AI highlight rides along unless the caller opted out */
function changedAttrs(ctx: OpContext, attrs: Record<string, unknown>): Record<string, unknown> {
  return wantsAiMark(ctx) ? { ...attrs, aiChanged: true } : attrs
}

function markChanged(tr: Transaction, pos: number, ctx: OpContext): void {
  if (!wantsAiMark(ctx)) return
  const node = tr.doc.nodeAt(pos)
  if (node) tr.setNodeMarkup(pos, undefined, { ...node.attrs, aiChanged: true })
}

/**
 * Patch paragraph attrs on every paragraph the matched blocks contain. The one
 * implementation behind the model's setParagraphFormat and the ribbon's
 * setParagraphAttrs; `imageAlign` (UI alignment) also lands on matched image
 * blocks as their w:jc. An explicit spacing value turns Word's "Auto" spacing off.
 */
function applyParagraphPatch(
  env: RunEnv,
  op: Op,
  patch: Record<string, unknown>,
  imageAlign?: unknown,
): OpResult {
  const { tr, ctx, sel } = env
  const target = targetOf(op)
  const matched = matchTarget(tr.doc, target, sel)
  const scoped = scopedRange(target, sel)
  if ('spaceBefore' in patch && !('spaceBeforeAuto' in patch)) patch.spaceBeforeAuto = false
  if ('spaceAfter' in patch && !('spaceAfterAuto' in patch)) patch.spaceAfterAuto = false
  let changed = 0
  let skippedProtected = 0
  for (const b of matched) {
    if (b.node.type.name === 'docProtected') {
      if (imageAlign !== undefined && b.node.attrs.blockType === 'image') {
        const align = imageAlign ?? null
        if (b.node.attrs.imageAlign !== align) {
          tr.setNodeMarkup(b.pos, undefined, { ...b.node.attrs, imageAlign: align })
          changed++
        }
      } else {
        skippedProtected++
      }
      continue
    }
    for (const p of paragraphsIn(b, scoped)) {
      const attrs = { ...p.node.attrs, ...patch }
      if (Array.isArray(patch.tabStops))
        attrs.tabStops = mergeTabStopsAttr(p.node.attrs.tabStops, patch.tabStops as TabStop[])
      const dirty = Object.keys(patch).some((k) => attrs[k] !== p.node.attrs[k])
      if (!dirty) continue
      tr.setNodeMarkup(p.pos, undefined, changedAttrs(ctx, attrs))
      changed++
    }
  }
  return { op: op.op, matched: matched.length, changed, skippedProtected }
}

/** patch applied onto each text node's existing docTextStyle attrs (fonts route to their rFonts slot) */
function buildTextMarkPatch(op: Op): Record<string, unknown> {
  const patch: Record<string, unknown> = {}
  if (op.fontFamily !== undefined) {
    // route to the matching rFonts slot; clearing clears both
    const v = op.fontFamily as string | null
    if (!v) Object.assign(patch, { font: null, fontAscii: null, eastAsiaFont: null })
    else if (isEastAsianFontName(v))
      Object.assign(patch, { font: v, eastAsiaFont: v, eaSlotEmpty: false })
    else patch.fontAscii = v
  }
  if (op.color !== undefined) patch.color = normalizeHex(op.color, op.op, 'color')
  if (op.highlight !== undefined) patch.highlight = op.highlight ?? null
  if (op.fontSize !== undefined) {
    patch.sizeHalfPoints = op.fontSize === null ? null : Math.round((op.fontSize as number) * 2)
  }
  if (op.baseline !== undefined) {
    const v = op.baseline
    patch.vertAlign = v === 'superscript' || v === 'subscript' ? v : null
  }
  return patch
}

/** apply the op's mark-level font fields to [from, to) of a block's text nodes */
function applyFontRange(
  env: RunEnv,
  op: Op,
  boolKeys: string[],
  markPatch: Record<string, unknown>,
  from: number,
  to: number,
  node: PmDocNode,
  contentFrom: number,
): void {
  const { tr, schema } = env
  for (const k of boolKeys) {
    const markType = schema.marks[BOOL_MARK_TYPES[k]]
    if (op[k]) tr.addMark(from, to, markType.create())
    else tr.removeMark(from, to, markType)
  }
  if (op.link !== undefined) {
    const url = (op.link as { url?: string } | null)?.url
    if (url) tr.addMark(from, to, schema.marks.link.create({ href: url, rId: null }))
    else tr.removeMark(from, to, schema.marks.link)
  }
  if (Object.keys(markPatch).length === 0) return
  // merge per text node: only the given attrs change, the rest survive
  node.descendants((child, offset) => {
    if (!child.isText) return
    const childFrom = Math.max(contentFrom + offset, from)
    const childTo = Math.min(contentFrom + offset + child.nodeSize, to)
    if (childFrom >= childTo) return
    const existing = child.marks.find((m) => m.type.name === 'docTextStyle')?.attrs ?? {}
    // spread keeps every non-listed attr (fontAscii/styleId/rawRPr…) alive
    const merged: Record<string, unknown> = { ...existing, ...markPatch }
    const empty = Object.values(merged).every((v) => v === null)
    if (empty) tr.removeMark(childFrom, childTo, schema.marks.docTextStyle)
    else tr.addMark(childFrom, childTo, schema.marks.docTextStyle.create(merged))
  })
}

function runSetFont(op: Op, env: RunEnv): OpResult {
  const { tr, ctx, sel } = env
  const matched = matchTarget(tr.doc, targetOf(op), sel)
  const boolKeys = present(op, Object.keys(BOOL_MARK_TYPES))
  const markPatch = buildTextMarkPatch(op)
  let changed = 0
  let skippedProtected = 0
  for (const b of matched) {
    if (b.node.type.name === 'docProtected') {
      skippedProtected++
      continue
    }
    const before = b.node
    const contentFrom = b.pos + 1
    const from = b.clip?.from ?? contentFrom
    const to = b.clip?.to ?? contentFrom + b.node.content.size
    if (from < to) applyFontRange(env, op, boolKeys, markPatch, from, to, b.node, contentFrom)
    const after = tr.doc.nodeAt(b.pos)
    if (after && !after.eq(before)) {
      changed++
      markChanged(tr, b.pos, ctx)
    }
  }
  return { op: 'setFont', matched: matched.length, changed, skippedProtected }
}

function runSetParagraphFormat(op: Op, env: RunEnv): OpResult {
  const patch: Record<string, unknown> = {}
  for (const k of present(op, PARA_KEYS)) {
    if (k === 'shadingFill') patch.shadingFill = normalizeHex(op.shadingFill, op.op, 'shadingFill')
    else if (k === 'pageBreakBefore') patch.pageBreakBefore = op.pageBreakBefore === true
    else if (k === 'tabs') patch.tabStops = tabSpecsToStops(op.tabs as TabSpec[] | null)
    else patch[k] = op[k] ?? null
  }
  return applyParagraphPatch(env, op, patch)
}

/** UI: raw paragraph attrs (any schema attr, e.g. lineRule / tabStops / dropCap); align also lands on images */
function runSetParagraphAttrs(op: Op, env: RunEnv): OpResult {
  const attrs = { ...(op.attrs as Record<string, unknown>) }
  return applyParagraphPatch(env, op, attrs, 'align' in attrs ? attrs.align : undefined)
}

/** Word's ribbon indent step: half an inch, in twips */
const INDENT_STEP = 720

/** UI: ribbon increase/decrease indent — list items change level, paragraphs and headings snap to the next half-inch stop */
function runStepIndent(op: Op, env: RunEnv): OpResult {
  const { tr, ctx, sel } = env
  const delta = Number(op.delta)
  const target = targetOf(op)
  const matched = matchTarget(tr.doc, target, sel)
  const scoped = scopedRange(target, sel)
  let changed = 0
  for (const b of matched) {
    for (const p of paragraphsIn(b, scoped)) {
      if (p.node.type.name === 'docListItem') {
        const ilvl = Number(p.node.attrs.ilvl) || 0
        const next = Math.min(Math.max(ilvl + delta, 0), 8)
        if (next === ilvl) continue
        tr.setNodeMarkup(p.pos, undefined, changedAttrs(ctx, { ...p.node.attrs, ilvl: next }))
        changed++
        continue
      }
      const cur = Number(p.node.attrs.indentLeft) || 0
      const next =
        delta > 0
          ? Math.floor(cur / INDENT_STEP) * INDENT_STEP + INDENT_STEP
          : Math.max(Math.ceil(cur / INDENT_STEP) * INDENT_STEP - INDENT_STEP, 0)
      if (next === cur) continue
      tr.setNodeMarkup(
        p.pos,
        undefined,
        changedAttrs(ctx, { ...p.node.attrs, indentLeft: next || null }),
      )
      changed++
    }
  }
  return { op: 'stepIndent', matched: matched.length, changed, skippedProtected: 0 }
}

/**
 * UI: Word's Ctrl+T / Ctrl+Shift+T — a hanging indent moves the left indent one
 * stop right while pulling the first line back by the same amount, so
 * continuation lines sit under the body text; the reverse walks it back and
 * only clears the negative first line once the left indent is home.
 */
function runStepHangingIndent(op: Op, env: RunEnv): OpResult {
  const { tr, ctx, sel } = env
  const delta = Number(op.delta)
  const target = targetOf(op)
  const matched = matchTarget(tr.doc, target, sel)
  const scoped = scopedRange(target, sel)
  let changed = 0
  for (const b of matched) {
    for (const p of paragraphsIn(b, scoped)) {
      const left = Number(p.node.attrs.indentLeft) || 0
      const nextLeft = Math.max(
        delta > 0
          ? Math.floor(left / INDENT_STEP) * INDENT_STEP + INDENT_STEP
          : Math.ceil(left / INDENT_STEP) * INDENT_STEP - INDENT_STEP,
        0,
      )
      const nextHanging = nextLeft > 0 ? -Math.min(nextLeft, INDENT_STEP) : 0
      if (nextLeft === left && nextHanging === (Number(p.node.attrs.indentFirstLine) || 0)) continue
      tr.setNodeMarkup(
        p.pos,
        undefined,
        changedAttrs(ctx, {
          ...p.node.attrs,
          indentLeft: nextLeft || null,
          indentFirstLine: nextHanging || null,
        }),
      )
      changed++
    }
  }
  return { op: 'stepHangingIndent', matched: matched.length, changed, skippedProtected: 0 }
}

function runSetHeadingLevel(op: Op, env: RunEnv): OpResult {
  const { tr, schema, ctx, sel } = env
  const level = Number(op.level)
  const matched = matchTarget(tr.doc, targetOf(op), sel)
  let changed = 0
  let skippedProtected = 0
  for (const b of matched) {
    if (b.node.type.name === 'docProtected') {
      skippedProtected++
      continue
    }
    const isHeading = b.node.type.name === 'docHeading'
    if (level === 0 && b.node.type.name === 'docParagraph') continue
    if (level > 0 && isHeading && Number(b.node.attrs.level) === level) continue
    const type = level === 0 ? schema.nodes.docParagraph : schema.nodes.docHeading
    // styleId is tied to the old block role; generate.ts picks heading styles by level
    const attrs: Record<string, unknown> = { ...b.node.attrs, styleId: null }
    if (level > 0) attrs.level = level
    tr.setNodeMarkup(b.pos, type, changedAttrs(ctx, attrs))
    changed++
  }
  return { op: 'setHeadingLevel', matched: matched.length, changed, skippedProtected }
}

/** UI: Paragraph dialog outline level — a direct w:outlineLvl, the style stays (Word never restyles for it) */
function runSetOutlineLevel(op: Op, env: RunEnv): OpResult {
  const { tr, schema, ctx, sel } = env
  const level = Number(op.level)
  const target = targetOf(op)
  const matched = matchTarget(tr.doc, target, sel)
  const scoped = scopedRange(target, sel)
  let changed = 0
  let skippedProtected = 0
  for (const b of matched) {
    if (b.node.type.name === 'docProtected') {
      skippedProtected++
      continue
    }
    for (const p of paragraphsIn(b, scoped)) {
      const name = p.node.type.name
      const isHeading = name === 'docHeading'
      // a styled heading's level belongs to its style; list items have no level slot
      if (isHeading ? !p.node.attrs.outlineOnly : name !== 'docParagraph') continue
      if (level === 0) {
        if (!isHeading) continue
        const { level: _l, outlineOnly: _o, ...rest } = p.node.attrs
        tr.setNodeMarkup(p.pos, schema.nodes.docParagraph, changedAttrs(ctx, rest))
      } else {
        if (isHeading && Number(p.node.attrs.level) === level) continue
        const attrs = { ...p.node.attrs, level, outlineOnly: true }
        tr.setNodeMarkup(p.pos, schema.nodes.docHeading, changedAttrs(ctx, attrs))
      }
      changed++
    }
  }
  return { op: 'setOutlineLevel', matched: matched.length, changed, skippedProtected }
}

/**
 * The block as the model reads it — withheld spans already replaced by their
 * markers, so a before/after comparison is in one coordinate system — together
 * with the markers that produced, one per withheld span.
 *
 * The markers are returned rather than recovered from the text because a
 * `{{...}}` in a document is not necessarily ours. A mail-merge template is
 * full of them, and a model asked to fill one in is doing exactly what it was
 * asked; only the markers standing in for withheld spans have to survive an
 * edit untouched, because nothing else in the document promises that.
 */
function modelViewOf(node: PmDocNode): { text: string; markers: string[] } {
  const markers: string[] = []
  let out = ''
  const visit = (n: PmDocNode) => {
    const mark = n.marks.find((m) => m.type.name === REDACT_MARK)
    if (mark) {
      const label = mark.attrs?.label
      const source = placeholderSource(typeof label === 'string' ? label : 'private')
      markers.push(source)
      out += source
      return
    }
    if (n.isText) {
      out += n.text ?? ''
      return
    }
    if (n.isLeaf) return
    n.forEach(visit)
  }
  node.forEach(visit)
  return { text: out, markers }
}

/**
 * Document ranges a withheld span covers in a block, in the same coordinates
 * the replacements are collected in.
 *
 * This is what catches an edit aimed at the span itself. Placeholder spelling
 * cannot: `find` matches the real text, so a model that never saw the words
 * cannot name them, and an edit that did reach them is a range collision
 * rather than a marker the model spelled wrong.
 */
function redactionRangesOf(node: PmDocNode, base: number): Array<{ from: number; to: number }> {
  const out: Array<{ from: number; to: number }> = []
  node.descendants((child, pos) => {
    if (!child.isText || !child.text) return
    if (!child.marks.some((m) => m.type.name === REDACT_MARK)) return
    out.push({ from: base + pos, to: base + pos + child.text.length })
  })
  return out
}

function runFindReplace(op: Op, env: RunEnv): OpResult {
  const { tr, schema, ctx, sel } = env
  const find = String(op.find)
  const replace = String(op.replace ?? '')
  const matchCase = op.matchCase !== false
  const blocks = op.target ? matchTarget(tr.doc, targetOf(op), sel) : topLevelBlocks(tr.doc)
  const scoped = op.target ? scopedRange(targetOf(op), sel) : null
  const replacements: Array<{ from: number; to: number; marks: PmDocNode['marks'] }> = []
  const touchedIndexes = new Set<number>()
  let skippedProtected = 0
  let skippedDeleted = 0

  for (const b of blocks) {
    if (b.node.type.name === 'docProtected') {
      if (blockText(b.node).includes(find)) skippedProtected++
    }
  }
  const options = { mode: 'literal' as const, matchCase, wholeWord: false, matchWidth: true }
  // The operation takes literal text; native Word-style caret codes remain literal too.
  const compiled = compileFind(find.replaceAll('^', '^^'), options)
  if (!compiled.ok) throw new Error(`findReplace: invalid search (${compiled.error})`)
  const include = (node: PmDocNode): boolean =>
    !hasDeletionRevision(node) &&
    !node.marks.some(
      (mark) =>
        mark.type.name === 'del' ||
        (ctx.source !== 'ui' &&
          ['instrField', 'refField', 'ctrlCheckbox', 'docSym'].includes(mark.type.name)),
    )
  // Preserve the deleted-hit diagnostic without allowing a match to bridge
  // excluded text. Both scans use the same native matcher and coordinates.
  const deletedAt = (from: number, to: number): boolean => {
    const $from = tr.doc.resolve(from)
    let deleted = false
    for (let depth = 1; depth <= $from.depth; depth++) {
      if (isTrackedDeleted($from.node(depth))) deleted = true
    }
    tr.doc.nodesBetween(from, to, (node) => {
      if (hasDeletionRevision(node) || node.marks.some((mark) => mark.type.name === 'del'))
        deleted = true
    })
    return deleted
  }
  for (const match of findInDoc(tr.doc, compiled.query, options)) {
    const b = blocks.find((block) => block.index === tr.doc.resolve(match.from).index(0))
    if (b && insideScope(b, scoped, match.from, match.to) && deletedAt(match.from, match.to))
      skippedDeleted++
  }
  for (const match of findInDoc(tr.doc, compiled.query, options, include)) {
    const $from = tr.doc.resolve(match.from)
    const b = blocks.find((block) => block.index === $from.index(0))
    if (!b || !insideScope(b, scoped, match.from, match.to)) continue
    const first = $from.parent.childAfter($from.parentOffset).node
    replacements.push({ from: match.from, to: match.to, marks: first?.marks ?? [] })
    touchedIndexes.add(b.index)
  }

  const matchCount = replacements.length
  const matchedBlocks = touchedIndexes.size
  const matchMode = op.match ?? (ctx.source === 'ui' ? 'all' : 'one')
  if (matchMode === 'all' && ctx.source !== 'ui' && !op.target)
    throw new Error('findReplace: match="all" requires an explicit target scope')
  if (matchMode === 'one' && matchCount !== 1)
    throw new Error(
      `findReplace: expected exactly one match, found ${matchCount}; narrow the target or explicitly use match="all" within a target scope`,
    )
  // An identical literal value is a successful match, not a document edit.
  for (let index = replacements.length - 1; index >= 0; index--) {
    const match = replacements[index]
    if (tr.doc.textBetween(match.from, match.to) === replace) replacements.splice(index, 1)
  }
  touchedIndexes.clear()
  replacements.forEach((match) => touchedIndexes.add(tr.doc.resolve(match.from).index(0)))

  // A rewrite is refused only when it would actually touch a withheld span: the
  // collected replacements are exactly the text the model is about to
  // overwrite, so a batch that edits a different paragraph — or the words
  // beside a marker — is left alone, while one that eats a span is stopped
  // before anything is dispatched.
  if (replacements.length > 0) {
    // 1. no replacement may overlap the words the model was never shown
    let overlaps = 0
    for (const b of blocks) {
      if (!touchedIndexes.has(b.index)) continue
      for (const span of redactionRangesOf(b.node, b.pos + 1)) {
        for (const r of replacements) {
          if (r.from < span.to && r.to > span.from) overlaps++
        }
      }
    }
    if (overlaps > 0) {
      throw new Error(
        `this edit would overwrite ${overlaps} private placeholder(s) — those words are withheld from the model, so rewrite around them instead of replacing them`,
      )
    }

    // 2. and whatever the model wrote must leave every marker it was given
    //    standing. Both sides are the model's own view: comparing markers
    //    against raw text would report every batch as a deletion.
    //
    //    A block is policed only when it actually holds a withheld span. A
    //    block with none is the document's own text, and a `{{token}}` in it
    //    is content to be filled in rather than a marker of ours — a mail
    //    merge template is the normal case, and policing it is what stopped
    //    `genoffice merge` from filling a docx at all. Where a block is
    //    policed, the whole `{{...}}` bag has to match, so a marker cannot be
    //    renamed, split, or shadowed by a token the model invented.
    //
    //    The "after" side is read off the transaction *after* applying the
    //    replacements, rather than computed by shifting offsets. A withheld
    //    span is longer or shorter than the marker that stands in for it, so
    //    any arithmetic between the two coordinate systems drifts; replaying
    //    the real steps cannot. executeOps discards the transaction when this
    //    throws, so nothing reaches the document.
    const before = new Map<number, { text: string; markers: string[] }>()
    for (const b of blocks) {
      if (touchedIndexes.has(b.index)) before.set(b.index, modelViewOf(b.node))
    }

    // the redaction mark belongs to the reader, so a rewrite never inherits it
    for (const r of [...replacements].reverse()) {
      const marks = r.marks.filter((m) => m.type.name !== REDACT_MARK)
      if (replace) tr.replaceWith(r.from, r.to, schema.text(replace, marks))
      else tr.delete(r.from, r.to)
    }

    let damaged = 0
    for (const b of topLevelBlocks(tr.doc)) {
      const was = before.get(b.index)
      if (was === undefined || was.markers.length === 0) continue
      damaged += checkPlaceholders(was.text, modelViewOf(b.node).text).length
    }
    if (damaged > 0) {
      throw new Error(
        `this edit would damage ${damaged} private placeholder(s) (dropped, renamed, split or duplicated) — reproduce each {{...}} exactly and rephrase around them instead`,
      )
    }
  }

  if (touchedIndexes.size > 0) {
    for (const b of topLevelBlocks(tr.doc)) {
      if (touchedIndexes.has(b.index)) markChanged(tr, b.pos, ctx)
    }
  }
  return {
    op: 'findReplace',
    matched: matchedBlocks,
    changed: touchedIndexes.size,
    skippedProtected,
    skippedDeleted,
    matchCount,
    changeCount: replacements.length,
    detail: t('aiCmdReplacedCount', { count: replacements.length }),
  }
}

/** does this text node currently carry the color / size the op asks to match? */
function runStyleMatches(child: PmDocNode, op: Op): boolean {
  const ts = child.marks.find((m) => m.type.name === 'docTextStyle')
  if (op.matchColor !== undefined) {
    const raw = ts?.attrs.color
    const have = typeof raw === 'string' && raw && raw !== 'auto' ? raw.toUpperCase() : null
    const want = op.matchColor === 'auto' ? null : normalizeHex(op.matchColor, op.op, 'matchColor')
    if (have !== want) return false
  }
  if (op.matchFontSize !== undefined) {
    const have = typeof ts?.attrs.sizeHalfPoints === 'number' ? ts.attrs.sizeHalfPoints : null
    const want =
      op.matchFontSize === 'default' ? null : Math.round((op.matchFontSize as number) * 2)
    if (have !== want) return false
  }
  return true
}

function runSetMatchedFont(op: Op, env: RunEnv): OpResult {
  const { tr, ctx, sel } = env
  const text = typeof op.text === 'string' ? op.text : null
  const matchCase = op.matchCase !== false
  const needle = text === null ? null : matchCase ? text : text.toLowerCase()
  const blocks = op.target ? matchTarget(tr.doc, targetOf(op), sel) : topLevelBlocks(tr.doc)
  const scoped = op.target ? scopedRange(targetOf(op), sel) : null
  const boolKeys = present(op, Object.keys(BOOL_MARK_TYPES))
  const markPatch = buildTextMarkPatch(op)
  const touched = new Set<number>()
  let styledCount = 0
  let skippedProtected = 0
  let skippedDeleted = 0

  for (const b of blocks) {
    if (b.node.type.name === 'docProtected') {
      if (text === null || blockText(b.node).includes(text)) skippedProtected++
      continue
    }
    const blockDeleted = isTrackedDeleted(b.node)
    for (const p of scanParagraphs(b, scoped)) {
      const paraDeleted = blockDeleted || isTrackedDeleted(p.node)
      const contentFrom = p.pos + 1
      p.node.forEach((child, offset) => {
        if (!child.isText || !child.text) return
        if (!runStyleMatches(child, op)) return
        const struck = paraDeleted || child.marks.some((m) => m.type.name === 'del')
        // no text to match: the whole run is one match
        const ranges: Array<[number, number]> = []
        if (needle === null) {
          ranges.push([0, child.text.length])
        } else {
          const hay = matchCase ? child.text : child.text.toLowerCase()
          let at = hay.indexOf(needle)
          while (at !== -1) {
            ranges.push([at, at + needle.length])
            at = hay.indexOf(needle, at + needle.length)
          }
        }
        for (const [start, end] of ranges) {
          let from = contentFrom + offset + start
          let to = contentFrom + offset + end
          if (needle === null) {
            // a style match is the whole run; a selection may cut into it, so clip instead of skipping
            if (b.clip) [from, to] = [Math.max(from, b.clip.from), Math.min(to, b.clip.to)]
            if (scoped && !b.node.isTextblock && scoped.from !== scoped.to)
              [from, to] = [Math.max(from, scoped.from), Math.min(to, scoped.to)]
            if (from >= to) continue
          }
          if (struck) {
            skippedDeleted++
          } else if (insideScope(b, scoped, from, to)) {
            applyFontRange(env, op, boolKeys, markPatch, from, to, p.node, contentFrom)
            styledCount++
            touched.add(b.index)
          }
        }
      })
    }
  }
  // mark steps never shift positions, so block offsets are still valid here
  for (const b of topLevelBlocks(tr.doc)) {
    if (touched.has(b.index)) markChanged(tr, b.pos, ctx)
  }
  return {
    op: 'setMatchedFont',
    matched: touched.size,
    changed: touched.size,
    skippedProtected,
    skippedDeleted,
    detail: String(styledCount),
  }
}

function runDeleteBlocks(op: Op, env: RunEnv): OpResult {
  const { tr, schema, sel } = env
  const blocks = topLevelBlocks(tr.doc)
  const matchedAll = matchTarget(tr.doc, targetOf(op), sel)
  // a block that is already a pending deletion cannot be deleted again;
  // skip and report so the model does not retry forever
  const matched = matchedAll.filter((b) => !isTrackedDeleted(b.node))
  const skippedDeleted = matchedAll.length - matched.length
  if (matched.length === blocks.length && matched.length > 0) {
    // doc requires block+: deleting everything leaves one empty paragraph
    tr.replaceWith(0, tr.doc.content.size, schema.nodes.docParagraph.create())
  } else {
    for (const b of [...matched].sort((a, z) => z.pos - a.pos)) {
      tr.delete(b.pos, b.pos + b.node.nodeSize)
    }
  }
  return {
    op: 'deleteBlocks',
    matched: matchedAll.length,
    changed: matched.length,
    skippedProtected: 0,
    skippedDeleted,
  }
}

function runMoveBlocks(op: Op, env: RunEnv): OpResult {
  const { tr, ctx } = env
  const blockIndexes = op.blockIndexes as number[]
  const afterBlockIndex = Number(op.afterBlockIndex)
  const blocks = topLevelBlocks(tr.doc)
  const movedSet = new Set(blockIndexes)
  const outOfRange = blockIndexes.filter((i) => i >= blocks.length)
  if (outOfRange.length > 0) {
    throw new Error(`moveBlocks: block indexes out of range ${outOfRange.join(', ')}`)
  }
  if (afterBlockIndex >= blocks.length) {
    throw new Error(`moveBlocks: afterBlockIndex out of range ${afterBlockIndex}`)
  }
  if (movedSet.has(afterBlockIndex)) {
    throw new Error('moveBlocks: afterBlockIndex must not be one of the moved blocks')
  }

  // moved blocks keep document order; aiChanged marks the landing highlight
  const moved = [...movedSet]
    .sort((a, z) => a - z)
    .map((i) => {
      const node = blocks[i].node
      if (node.type.name === 'docProtected' || !wantsAiMark(ctx)) return node
      return node.type.create({ ...node.attrs, aiChanged: true }, node.content, node.marks)
    })
  const rest = blocks.filter((b) => !movedSet.has(b.index))
  let insertAt = 0
  if (afterBlockIndex >= 0) {
    insertAt = rest.findIndex((b) => b.index === afterBlockIndex) + 1
  }
  const children = [
    ...rest.slice(0, insertAt).map((b) => b.node),
    ...moved,
    ...rest.slice(insertAt).map((b) => b.node),
  ]
  tr.replaceWith(0, tr.doc.content.size, children)
  return { op: 'moveBlocks', matched: moved.length, changed: moved.length, skippedProtected: 0 }
}

function runSetList(op: Op, env: RunEnv): OpResult {
  const { tr, schema, ctx, sel } = env
  const matched = matchTarget(tr.doc, targetOf(op), sel)
  const kind = op.kind === 'number' ? 'ordered' : 'bullet'
  const numId = ctx.numIds?.[kind] ?? null
  let changed = 0
  let skippedProtected = 0
  for (const b of matched) {
    if (b.node.type.name === 'docProtected') {
      skippedProtected++
      continue
    }
    // headings keep their role; converting them to list items would drop the level
    if (b.node.type.name === 'docHeading') continue
    if (b.node.type.name !== 'docParagraph' && b.node.type.name !== 'docListItem') {
      throw new Error(
        `setList cannot target ${b.node.type.name}; only paragraphs and list items are supported`,
      )
    }
    if (b.node.type.name === 'docListItem') {
      if (b.node.attrs.kind === kind) continue
      tr.setNodeMarkup(
        b.pos,
        undefined,
        changedAttrs(ctx, { ...b.node.attrs, kind, numId: numId ?? b.node.attrs.numId }),
      )
      changed++
      continue
    }
    tr.setNodeMarkup(
      b.pos,
      schema.nodes.docListItem,
      changedAttrs(ctx, { ...b.node.attrs, styleId: null, kind, numId, ilvl: 0 }),
    )
    changed++
  }
  return { op: 'setList', matched: matched.length, changed, skippedProtected }
}

function runClearList(op: Op, env: RunEnv): OpResult {
  const { tr, schema, ctx, sel } = env
  const matched = matchTarget(tr.doc, targetOf(op), sel)
  let changed = 0
  let skippedProtected = 0
  for (const b of matched) {
    if (b.node.type.name === 'docProtected') {
      skippedProtected++
      continue
    }
    if (b.node.type.name !== 'docListItem') continue
    tr.setNodeMarkup(
      b.pos,
      schema.nodes.docParagraph,
      changedAttrs(ctx, { ...b.node.attrs, styleId: null }),
    )
    changed++
  }
  return { op: 'clearList', matched: matched.length, changed, skippedProtected }
}

const IMAGE_TARGET_OPS = ['setImageProperties', 'setImageWrap', 'setImagePosition']
function mappedPictureKind(kind: string, type: string): string {
  return type === 'docInlineImage' ? 'image' : type === 'docProtected' ? 'protected' : kind
}

function applyPictureAttrs(
  tr: Transaction,
  pos: number,
  node: PmDocNode,
  attrs: Record<string, unknown>,
): boolean {
  let changed = false
  for (const [key, value] of Object.entries(attrs)) {
    if (value === node.attrs[key]) continue
    // Attr steps keep the exact image identity addressable by later ops in the batch.
    tr.setNodeAttribute(pos, key, value)
    changed = true
  }
  return changed
}

function runSetImageProperties(op: Op, env: RunEnv): OpResult {
  const { tr, sel } = env
  const target = targetOf(op)
  const range = target.range
  const image = range && tr.doc.nodeAt(range.from)
  const matched =
    image?.type.name === 'docInlineImage' &&
    range &&
    range.to === range.from + image.nodeSize &&
    canEditBodyPicture(image, tr.doc.resolve(range.from).depth)
      ? [{ node: image, pos: range.from }]
      : matchTarget(tr.doc, target, sel, true).flatMap((block) => {
          const { node, pos, clip } = block
          if (node.type.name === 'docProtected' && node.attrs.blockType === 'image')
            return [{ node, pos }]
          const pictures: Array<{ node: PmDocNode; pos: number }> = []
          if (node.isTextblock) {
            node.forEach((child, offset) => {
              const from = pos + 1 + offset
              if ((!clip || (clip.from <= from && from < clip.to)) && canEditBodyPicture(child, 1))
                pictures.push({ node: child, pos: from })
            })
          }
          return pictures
        })
  let changed = 0
  for (const { node, pos } of matched) {
    const inline = node.type.name === 'docInlineImage'
    const width = inline ? 'widthPx' : 'imageWidthPx'
    const height = inline ? 'heightPx' : 'imageHeightPx'
    const attrs: Record<string, unknown> = {}
    let paragraphChanged = false
    if (op.align !== undefined) {
      if (inline) {
        const $image = tr.doc.resolve(pos)
        paragraphChanged = applyPictureAttrs(tr, $image.before(), $image.parent, {
          align: op.align ?? null,
        })
      } else attrs.imageAlign = op.align ?? null
    }
    const wantW = (op.widthPx as number | null | undefined) ?? null
    const wantH = (op.heightPx as number | null | undefined) ?? null
    const curW = Number(node.attrs[width]) || null
    const curH = Number(node.attrs[height]) || null
    const pixel = (value: number) => Math.max(1, Math.round(value))
    if (wantW && wantH) {
      attrs[width] = pixel(wantW)
      attrs[height] = pixel(wantH)
    } else if (wantW && curW && curH) {
      attrs[width] = pixel(wantW)
      attrs[height] = pixel((wantW * curH) / curW)
    } else if (wantH && curW && curH) {
      attrs[height] = pixel(wantH)
      attrs[width] = pixel((wantH * curW) / curH)
    }
    if (applyPictureAttrs(tr, pos, node, attrs) || paragraphChanged) changed++
  }
  return { op: 'setImageProperties', matched: matched.length, changed, skippedProtected: 0 }
}

function runPictureLayout(op: Op, { tr }: RunEnv): OpResult {
  const pos = targetOf(op).range!.from
  const node = tr.doc.nodeAt(pos)!
  const inline = node.type.name === 'docInlineImage'
  let attrs: Record<string, unknown>
  let detail: string
  if (op.op === 'setImageWrap') {
    const wrap = op.wrap as string | null
    const $image = tr.doc.resolve(pos)
    const float =
      inline && wrap && $image.depth === 1 ? standaloneFloatOf($image.parent) : undefined
    const paragraph = !inline && !wrap ? inlineParagraphOf(node) : undefined
    if (float || paragraph) {
      if (float) {
        const placed = float.type.create({ ...float.attrs, imageWrap: wrap })
        replacePictureRepresentation(tr, $image.before(), $image.after(), placed)
      } else if (paragraph) replacePictureRepresentation(tr, pos, pos + node.nodeSize, paragraph)
      return {
        op: op.op,
        matched: 1,
        changed: 1,
        skippedProtected: 0,
        detail: String(wrap ?? 'inline'),
      }
    }
    attrs = inline
      ? runPictureWrapPatch(node.attrs.wrap, op.wrap as string | null)
      : standalonePictureWrapPatch(op.wrap as string | null)
    detail = String(op.wrap ?? 'inline')
  } else {
    if (!(inline ? node.attrs.wrap : node.attrs.imageWrap))
      throw new Error('Positioning requires a floating image. Set its wrap first if allowed.')
    const x = Math.round(Number(op.xPx) * EMU_PER_PX)
    const y = Math.round(Number(op.yPx) * EMU_PER_PX)
    attrs = inline
      ? { offsetXEmu: x, offsetYEmu: y, posH: null, posV: null, lineCenterV: false }
      : standalonePictureOffsetPatch(x, y)
    if (op.relativeTo !== undefined) {
      const basis = op.relativeTo === 'paragraph' ? null : op.relativeTo
      attrs[inline ? 'relH' : 'imageRelH'] = basis
      attrs[inline ? 'relV' : 'imageRelV'] = basis
    }
    detail = `${String(op.xPx)}, ${String(op.yPx)} px (${String(op.relativeTo ?? 'current bases')})`
  }
  return {
    op: op.op,
    matched: 1,
    changed: Number(applyPictureAttrs(tr, pos, node, attrs)),
    skippedProtected: 0,
    detail,
  }
}

function validateExactImageTarget(op: Op, where: string): string | null {
  const target = op.target
  if (!target || Object.keys(target).length !== 1 || target.engine?.kind !== 'image')
    return `${where}: use only target.engine from a fresh image query`
  return null
}

function runInsertToc(op: Op, env: RunEnv): OpResult {
  const { tr, schema } = env
  const afterBlockIndex = Number(op.afterBlockIndex)
  const blocks = topLevelBlocks(tr.doc)
  const entries: TocEntry[] = []
  for (const b of blocks) {
    if (b.node.type.name === 'docHeading' && b.node.textContent.trim()) {
      entries.push({ level: Number(b.node.attrs.level) || 1, text: b.node.textContent })
    }
  }
  if (entries.length === 0) {
    throw new Error(
      'insertToc: the document has no headings (levels 1-6), cannot generate a table of contents',
    )
  }
  if (afterBlockIndex >= blocks.length) {
    throw new Error(`insertToc: afterBlockIndex out of range ${afterBlockIndex}`)
  }
  // one protected block per TOC line (same shape as the ribbon's TOC button);
  // the begin fldChar is dirty so Word recalculates page numbers on open
  const nodes = generateTocFieldXml(entries).map((xml, i) =>
    schema.nodes.docProtected.create({
      docxIndex: null,
      blockType: 'passthrough',
      label: 'TOC field',
      genXml: xml,
      fieldDisplay: { kind: 'tocLine', left: entries[i].text, right: '', level: entries[i].level },
    }),
  )
  const pos =
    afterBlockIndex === -1 ? 0 : blocks[afterBlockIndex].pos + blocks[afterBlockIndex].node.nodeSize
  tr.insert(pos, nodes)
  return { op: 'insertToc', matched: entries.length, changed: nodes.length, skippedProtected: 0 }
}

// ---- op definitions ----

register({
  ...OP_CONTRACTS.setFont,
  validate(op, where) {
    return validateShape(op, this, where) ?? validateFontFields(op, where)
  },
  apply: runSetFont,
})

register({
  ...OP_CONTRACTS.setMatchedFont,
  validate(op, where) {
    const shape = validateShape(op, this, where)
    if (shape) return shape
    if (op.text !== undefined && (typeof op.text !== 'string' || op.text === ''))
      return `${where}: text must not be empty`
    if (op.matchCase !== undefined && typeof op.matchCase !== 'boolean') {
      return `${where}: matchCase must be a boolean`
    }
    if (op.matchColor !== undefined && op.matchColor !== 'auto') {
      const error = checkHex(op.matchColor, where, 'matchColor')
      if (error) return error
    }
    if (
      op.matchFontSize !== undefined &&
      op.matchFontSize !== 'default' &&
      !(typeof op.matchFontSize === 'number' && isFontSizeOrNull(op.matchFontSize))
    ) {
      return `${where}: matchFontSize must be ${MIN_FONT_SIZE_PT}-${MAX_FONT_SIZE_PT}pt or "default" (runs without an explicit size)`
    }
    if (op.text === undefined && op.matchColor === undefined && op.matchFontSize === undefined) {
      return `${where}: give text, matchColor or matchFontSize (what to match)`
    }
    return validateFontFields(op, where)
  },
  apply: runSetMatchedFont,
})

register({
  ...OP_CONTRACTS.setParagraphFormat,
  validate(op, where) {
    return validateShape(op, this, where) ?? validateParagraphFields(op, where)
  },
  apply: runSetParagraphFormat,
})

register({
  ...OP_CONTRACTS.setHeadingLevel,
  validate(op, where) {
    const shape = validateShape(op, this, where)
    if (shape) return shape
    if (!Number.isInteger(op.level) || Number(op.level) < 0 || Number(op.level) > 6) {
      return `${where}: level must be an integer between 0 and 6`
    }
    return null
  },
  apply: runSetHeadingLevel,
})

register({
  ...OP_CONTRACTS.findReplace,
  validate(op, where) {
    const shape = validateShape(op, this, where)
    if (shape) return shape
    if (typeof op.find !== 'string' || op.find === '') return `${where}: find must not be empty`
    if (typeof op.replace !== 'string')
      return `${where}: replace must be a string (empty deletes the match)`
    if (op.matchCase !== undefined && typeof op.matchCase !== 'boolean') {
      return `${where}: matchCase must be a boolean`
    }
    if (op.match !== undefined && op.match !== 'one' && op.match !== 'all')
      return `${where}: match must be "one" or "all"`
    return null
  },
  apply: runFindReplace,
})

register({
  ...OP_CONTRACTS.deleteBlocks,
  validate(op, where) {
    return validateShape(op, this, where)
  },
  apply: runDeleteBlocks,
})

register({
  ...OP_CONTRACTS.moveBlocks,
  validate(op, where) {
    const shape = validateShape(op, this, where)
    if (shape) return shape
    const indexes = op.blockIndexes
    if (
      !Array.isArray(indexes) ||
      indexes.length === 0 ||
      indexes.some((i) => !Number.isInteger(i) || Number(i) < 0)
    ) {
      return `${where}: blockIndexes must be a non-empty array of non-negative integers`
    }
    return validateAfterBlockIndex(op, where)
  },
  apply: runMoveBlocks,
})

register({
  ...OP_CONTRACTS.setList,
  validate(op, where) {
    const shape = validateShape(op, this, where)
    if (shape) return shape
    if (op.kind !== undefined && op.kind !== 'bullet' && op.kind !== 'number') {
      return `${where}: kind must be "bullet" or "number"`
    }
    return null
  },
  apply: runSetList,
})

register({
  ...OP_CONTRACTS.clearList,
  validate(op, where) {
    return validateShape(op, this, where)
  },
  apply: runClearList,
})

register({
  ...OP_CONTRACTS.setImageProperties,
  validate(op, where) {
    const shape = validateShape(op, this, where)
    if (shape) return shape
    if (op.target?.engine?.kind === 'image') {
      const targetError = validateExactImageTarget(op, where)
      if (targetError) return targetError
    }
    for (const k of ['widthPx', 'heightPx'] as const) {
      if (op[k] !== undefined && !isPositiveOrNull(op[k])) {
        return `${where}: ${k} must be a positive number (or null)`
      }
    }
    if (
      op.align !== undefined &&
      op.align !== null &&
      !['left', 'center', 'right'].includes(String(op.align))
    ) {
      return `${where}: align must be left / center / right (or null)`
    }
    if (present(op, IMAGE_KEYS).length === 0) {
      return `${where}: give at least one of ${IMAGE_KEYS.join(', ')}`
    }
    return null
  },
  apply: runSetImageProperties,
})

register({
  ...OP_CONTRACTS.setImageWrap,
  validate(op, where) {
    return (
      validateShape(op, this, where) ??
      validateExactImageTarget(op, where) ??
      (op.wrap === null || IMAGE_WRAP_MODES.some((mode) => mode === op.wrap)
        ? null
        : `${where}: unsupported wrap mode`)
    )
  },
  apply: runPictureLayout,
})

register({
  ...OP_CONTRACTS.setImagePosition,
  validate(op, where) {
    const targetError = validateShape(op, this, where) ?? validateExactImageTarget(op, where)
    if (targetError) return targetError
    // OOXML posOffset is a signed 32-bit coordinate in EMUs.
    for (const key of ['xPx', 'yPx'] as const) {
      const value = op[key]
      const emu = typeof value === 'number' ? Math.round(value * EMU_PER_PX) : NaN
      if (!Number.isInteger(emu) || emu < -2147483648 || emu > 2147483647)
        return `${where}: ${key} must be a finite CSS px offset within the DOCX coordinate range`
    }
    if (
      op.relativeTo !== undefined &&
      !IMAGE_POSITION_BASES.some((basis) => basis === op.relativeTo)
    )
      return `${where}: unsupported positioning basis`
    return null
  },
  apply: runPictureLayout,
})

register({
  ...OP_CONTRACTS.insertToc,
  validate(op, where) {
    return validateShape(op, this, where) ?? validateAfterBlockIndex(op, where)
  },
  apply: runInsertToc,
})

for (const def of fieldOpDefs({ validateShape, matchTarget, markChanged })) {
  register(def)
}

for (const def of tableOpDefs({
  validateShape,
  matchTarget,
  markChanged,
  normalizeHex,
  checkHex,
})) {
  register(def)
}

// ---- UI-only ops (same executor, same target resolution, never offered to the model) ----

const validDelta = (op: Op, where: string): string | null =>
  op.delta === 1 || op.delta === -1 ? null : `${where}: delta must be 1 or -1`

register({
  ...OP_CONTRACTS.setParagraphAttrs,
  validate(op, where) {
    const shape = validateShape(op, this, where)
    if (shape) return shape
    if (!op.attrs || typeof op.attrs !== 'object' || Object.keys(op.attrs).length === 0) {
      return `${where}: attrs must be a non-empty object`
    }
    return null
  },
  apply: runSetParagraphAttrs,
})

register({
  ...OP_CONTRACTS.setOutlineLevel,
  validate(op, where) {
    const shape = validateShape(op, this, where)
    if (shape) return shape
    if (!Number.isInteger(op.level) || Number(op.level) < 0 || Number(op.level) > 9) {
      return `${where}: level must be an integer between 0 and 9`
    }
    return null
  },
  apply: runSetOutlineLevel,
})

register({
  ...OP_CONTRACTS.stepIndent,
  validate(op, where) {
    return validateShape(op, this, where) ?? validDelta(op, where)
  },
  apply: runStepIndent,
})

register({
  ...OP_CONTRACTS.stepHangingIndent,
  validate(op, where) {
    return validateShape(op, this, where) ?? validDelta(op, where)
  },
  apply: runStepHangingIndent,
})

for (const def of styleOpDefs({
  validateShape,
  matchTarget,
  changedAttrs,
  paragraphsIn,
  scopedRange,
})) {
  register(def)
}

// ---- entry point ----

/** frozen scope -> current PM positions: exact positions when captured, else the block range (indexes clamped: AI edits earlier in the run may have shrunk the doc) */
function frozenSelectionRange(editor: Editor, frozen: OpContext['selection']): SelRange | null {
  if (!frozen) return null
  if (frozen.from !== undefined && frozen.to !== undefined) {
    const size = editor.state.doc.content.size
    const from = Math.min(Math.max(frozen.from, 0), size)
    return { from, to: Math.min(Math.max(frozen.to, from), size) }
  }
  const last = editor.state.doc.childCount - 1
  const start = Math.min(Math.max(frozen.startIndex, 0), last)
  const end = Math.min(Math.max(frozen.endIndex, start), last)
  return blockRangePositions(editor, start, end)
}

function summarize(results: OpResult[]): string {
  const total = results.reduce((sum, r) => sum + r.changed, 0)
  if (total === 0) {
    const skipped = results.reduce((sum, r) => sum + r.skippedProtected, 0)
    if (skipped > 0) return t('aiCmdNoneSkipped', { count: skipped })
    // blocks were found but needed no edit: say so, or the model retries other selectors.
    // deleteBlocks is the only op whose `matched` includes its tracked-deleted targets;
    // elsewhere skippedDeleted counts hits already left out of `matched`, hence the clamp.
    const unchanged = results.reduce(
      (sum, r) => sum + Math.max(0, r.matched - (r.skippedDeleted ?? 0)),
      0,
    )
    return unchanged > 0 ? t('aiCmdNoneUnchanged', { count: unchanged }) : t('aiCmdNone')
  }
  const parts = results.map((r) => {
    let part: string
    switch (r.op) {
      case 'setFont':
        part = t('aiCmdTextStyle', { count: r.changed })
        break
      case 'setMatchedFont':
        part = t('aiCmdMatchedStyle', { count: r.detail ?? '0', blocks: r.changed })
        break
      case 'setParagraphFormat':
        part = t('aiCmdParaStyle', { count: r.changed })
        break
      case 'setHeadingLevel':
        part = t('aiCmdHeading', { count: r.changed })
        break
      case 'findReplace':
        part = t('aiCmdReplaceAll', {
          count: r.changed,
          detail: r.detail ?? t('aiCmdReplaceFallback'),
        })
        break
      case 'deleteBlocks':
        part = t('aiCmdDeleted', { count: r.changed })
        break
      case 'moveBlocks':
        part = t('aiCmdMoved', { count: r.changed })
        break
      case 'setList':
        part = t('aiCmdToList', { count: r.changed })
        break
      case 'clearList':
        part = t('aiCmdToBody', { count: r.changed })
        break
      case 'setImageProperties':
      case 'setImageWrap':
      case 'setImagePosition':
        part = t('aiCmdImages', { count: r.changed })
        break
      case 'insertToc':
        part = t('aiCmdToc', { count: r.matched })
        break
      default:
        part = `${r.op}: ${r.changed}`
    }
    if (r.skippedProtected > 0) part += t('aiCmdSkipped', { count: r.skippedProtected })
    return part
  })
  return parts.join(';')
}

const failure = (error: string): ExecuteOutcome => ({ ok: false, results: [], summary: '', error })

/**
 * Validate every op, then apply the batch as one transaction. Any invalid op
 * rejects the whole batch (atomic) with every error listed, each followed by
 * the op's usage line; dryRun validates the same provisional transaction without dispatch.
 */
export function executeOps(editor: Editor, ops: unknown, ctx: OpContext = {}): ExecuteOutcome {
  if (!Array.isArray(ops) || ops.length === 0) return failure('ops must be a non-empty array')
  const plan: string[] = []
  const errors: string[] = []
  const planned: Array<[Op, OpDef]> = []
  ops.forEach((raw, i) => {
    const where = `op #${i}`
    if (!raw || typeof raw !== 'object' || typeof (raw as Op).op !== 'string') {
      errors.push(`${where}: must be an object with an "op" name field`)
      return
    }
    const input = raw as Op
    const op =
      input.op === 'setTableCellText' && input.range === undefined && input.target?.engine?.cell
        ? { ...input, range: input.target.engine.cell }
        : input
    const def = REGISTRY.get(op.op)
    if (!def || (def.hidden && ctx.source !== 'ui')) {
      errors.push(`${where}: unknown op "${op.op}". Supported ops: [${opNames().join(', ')}]`)
      return
    }
    const error = def.validate(op, `${where} ${op.op}`)
    if (error) {
      errors.push(`${error}\n  usage: ${def.signature}`)
      return
    }
    planned.push([op, def])
    plan.push(`#${i} ${op.op}${op.target ? ` ${JSON.stringify(op.target)}` : ''}`)
  })
  if (errors.length > 0) {
    return failure(
      `${errors.join('\n')}\nNothing was applied (atomic): fix the op(s) and resend the whole batch.`,
    )
  }
  const tr = editor.state.tr
  const schema = editor.schema
  const selection = frozenSelectionRange(editor, ctx.selection) ?? editor.state.selection
  const results: OpResult[] = []
  const sourceStructures = ctx.source === 'ui' ? [] : inventoryStructures(tr.before)
  let rejectedPlan: DocsStructurePlan | undefined
  try {
    for (const [op, def] of planned) {
      rejectedPlan = undefined
      let resolved = op
      let mappedIntent: string[] | undefined
      if (op.deleteStructures !== undefined) {
        if (
          !Array.isArray(op.deleteStructures) ||
          op.deleteStructures.some((id) => typeof id !== 'string')
        )
          throw new Error('deleteStructures must contain exact structure references')
        const originalStructures = inventoryStructures(tr.before)
        mappedIntent = op.deleteStructures.map((id: string) => {
          const original = originalStructures.find((item) => item.id === id)
          if (!original)
            throw new Error('Structure reference is not present in the initial document')
          const from = tr.mapping.mapResult(original.from, 1)
          const to = tr.mapping.mapResult(original.to, -1)
          if (from.deletedAcross || to.deletedAcross || from.pos >= to.pos)
            throw new Error('Structure reference was removed by an earlier operation')
          return `${original.kind}:${from.pos}:${to.pos}`
        })
      }
      if (op.target?.engine) {
        const target = op.target.engine
        const imageTarget = target.kind === 'image'
        if (imageTarget && (!IMAGE_TARGET_OPS.includes(op.op) || target.address || target.cell))
          throw new Error('Image targets support image layout operations only.')
        if ((target.cell || target.kind === 'cell') && op.op !== 'setTableCellText')
          throw new Error(
            'Cell targets support setTableCellText only; query a block target for structural operations.',
          )
        if (
          target.address ||
          (target.kind && target.kind !== 'block' && target.kind !== 'cell' && !imageTarget)
        )
          throw new Error('This target kind does not support apply_ops')
        const epoch = ctx.engineEpoch
        if (!epoch || target.documentId !== epoch.documentId || target.revision !== epoch.revision)
          throw new Error('Stale engine target; use query_document for a fresh target.')
        const range = target.range
        if (
          !range ||
          !Number.isSafeInteger(range.from) ||
          !Number.isSafeInteger(range.to) ||
          range.from < 0 ||
          range.to > tr.before.content.size ||
          range.from >= range.to
        )
          throw new Error('Invalid engine target range')
        const original = tr.before.nodeAt(range.from)
        if (
          !original ||
          original.type.name !== target.expectedType ||
          range.to !== range.from + original.nodeSize
        )
          throw new Error('Engine target type or extent does not match the document')
        if (imageTarget && !canEditBodyPicture(original, tr.before.resolve(range.from).depth))
          throw new Error('Only editable body pictures support this operation.')
        const mapped = mapPictureRange(tr, range, original.type.name, imageTarget)
        if (!mapped) throw new Error('Engine target was removed by an earlier operation')
        const current = tr.doc.nodeAt(mapped.from)
        if (
          !current ||
          current.type.name !== mapped.type ||
          current.nodeSize !== mapped.to - mapped.from
        )
          throw new Error('Engine target no longer resolves to its expected object')
        if (imageTarget && !canEditBodyPicture(current, tr.doc.resolve(mapped.from).depth))
          throw new Error('The image target is no longer an editable body picture.')
        resolved = { ...op, target: { ...op.target, range: { from: mapped.from, to: mapped.to } } }
        if (target.cell) {
          const originalMap = TableMap.get(original)
          const { row, col } = target.cell
          if (
            !Number.isInteger(row) ||
            !Number.isInteger(col) ||
            row < 0 ||
            col < 0 ||
            row >= originalMap.height ||
            col >= originalMap.width
          )
            throw new Error('Invalid engine cell address')
          const owner = originalMap.map[row * originalMap.width + col]
          const explicit = op.range as {
            row: number
            col: number
            rowEnd?: number
            colEnd?: number
          }
          if (
            (explicit.rowEnd ?? explicit.row) < explicit.row ||
            (explicit.colEnd ?? explicit.col) < explicit.col
          )
            throw new Error('Explicit cell range is reversed')
          for (let r = explicit.row; r <= (explicit.rowEnd ?? explicit.row); r++)
            for (let c = explicit.col; c <= (explicit.colEnd ?? explicit.col); c++)
              if (
                r >= originalMap.height ||
                c >= originalMap.width ||
                originalMap.map[r * originalMap.width + c] !== owner
              )
                throw new Error(
                  'Explicit cell range disagrees with or widens the engine cell target',
                )
          const mappedOwner = tr.mapping.mapResult(range.from + 1 + owner, 1)
          const currentMap = TableMap.get(current)
          const relative = mappedOwner.pos - mapped.from - 1
          if (mappedOwner.deleted || !currentMap.map.includes(relative))
            throw new Error('The targeted physical cell was removed by an earlier operation')
          const rect = currentMap.findCell(relative)
          resolved.range = { row: rect.top, col: rect.left }
        }
      }
      // selection positions mapped through the steps applied so far
      const sel: SelRange = {
        from: tr.mapping.map(selection.from),
        to: tr.mapping.map(selection.to),
      }
      const structures = ctx.source === 'ui' ? [] : inventoryStructures(tr.doc)
      const targeted = resolved.target ? matchTarget(tr.doc, resolved.target, sel) : []
      const scopedStructures = structures.filter((item) =>
        targeted.some(
          (block) => item.from < block.pos + block.node.nodeSize && item.to > block.pos,
        ),
      )
      const stepStart = tr.steps.length
      const result = def.apply(resolved, { tr, schema, sel, ctx, editor })
      if (ctx.source !== 'ui') {
        const after = inventoryStructures(tr.doc)
        const removed =
          op.op === 'moveBlocks'
            ? []
            : structures.filter((item) => {
                const mapped = mapPictureRange(
                  tr,
                  item,
                  '',
                  item.kind === 'image' || item.kind === 'protected',
                  stepStart,
                )
                return (
                  !mapped ||
                  !after.some(
                    (next) =>
                      next.kind === mappedPictureKind(item.kind, mapped.type) &&
                      next.from === mapped.from &&
                      next.to === mapped.to,
                  )
                )
              })
        const actual = removed.map((item) => item.id).sort()
        const toSource = (item: (typeof structures)[number]) =>
          sourceStructures.find((source) => {
            const mapped = mapPictureRange(
              tr,
              source,
              '',
              source.kind === 'image' || source.kind === 'protected',
              0,
              stepStart,
            )
            return (
              mapped &&
              mappedPictureKind(source.kind, mapped.type) === item.kind &&
              mapped.from === item.from &&
              mapped.to === item.to
            )
          })
        const sourceRemoved = removed.map(toSource)
        if (sourceRemoved.some((item) => !item))
          throw new Error(
            'Structure identities cannot be proven after an earlier rewrite or insertion. Apply that edit separately, query_document again, then declare the observed deletion targets.',
          )
        if (removed.length || scopedStructures.length || mappedIntent?.length) {
          const sourceAffected = scopedStructures.flatMap((item) => {
            const source = toSource(item)
            return source ? [source] : []
          })
          rejectedPlan = describeStructureDeletion(
            sourceAffected,
            sourceRemoved.filter((item) => item !== undefined),
            (op.deleteStructures ?? []) as string[],
          )
          if (sourceAffected.length !== scopedStructures.length) {
            rejectedPlan.complete = false
            rejectedPlan.counts.wouldPreserve += scopedStructures.length - sourceAffected.length
          }
          result.structurePlan = rejectedPlan
        }
        if (JSON.stringify([...(mappedIntent ?? [])].sort()) !== JSON.stringify(actual))
          throw new Error(
            'This operation would delete protected structures without exact deleteStructures intent. Query the current targets and declare the exact structures to delete.',
          )
        if (removed.length) {
          result.structuralEffectCount = removed.length
          result.structuralEffectsComplete = removed.length <= 64
          result.structuralEffects = removed.slice(0, 64).map((item) => ({
            reference: (op.deleteStructures as string[])[mappedIntent!.indexOf(item.id)],
            kind: item.kind,
            effect: ctx.track ? 'marked-for-deletion' : 'removed',
          }))
        }
      }
      results.push(result)
    }
  } catch (e) {
    return {
      ...failure(e instanceof Error ? e.message : String(e)),
      ...(rejectedPlan ? { structurePlan: rejectedPlan } : {}),
    }
  }

  // Build the complete transaction even for a preview: schema and target checks
  // must agree with execution, but no document or history state is dispatched.
  if (ctx.dryRun)
    return {
      ok: true,
      results: [],
      previewResults: results,
      summary: '',
      plan,
      wouldChange: !tr.doc.eq(editor.state.doc),
    }

  if (tr.steps.length > 0) {
    // intent record for consumers downstream of the Step stream (journal, analytics)
    tr.setMeta('docsOps', { source: ctx.source ?? 'ai', ops: planned.map(([op]) => op.op) })
    // route through the TrackChanges recorder so AI format/text edits become
    // reviewable revisions under the AI author (same pipeline as manual edits)
    const storage = editor.storage.trackChanges as { enabled: boolean; author: string } | undefined
    if (ctx.track && storage) {
      const prev = { enabled: storage.enabled, author: storage.author }
      storage.enabled = true
      storage.author = ctx.track.author
      try {
        editor.view.dispatch(tr)
      } finally {
        storage.enabled = prev.enabled
        storage.author = prev.author
      }
    } else {
      editor.view.dispatch(tr)
    }
  }
  return { ok: true, results, summary: summarize(results), plan }
}

/**
 * The app's own UI (ribbon, shortcuts, dialogs) issues ops through here: no AI
 * highlight, UI-only ops allowed, focus restored like a tiptap chain would.
 * Returns true when something changed. A validation failure is a programming
 * error in the caller, so it is logged rather than surfaced.
 */
export function runUiOps(editor: Editor, ops: Op[], opts: { focus?: boolean } = {}): boolean {
  const outcome = executeOps(editor, ops, { source: 'ui' })
  if (!outcome.ok) {
    console.error('runUiOps rejected', outcome.error)
    return false
  }
  if (opts.focus !== false) editor.commands.focus()
  return outcome.results.some((r) => r.changed > 0)
}
