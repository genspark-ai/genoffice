/**
 * Format ▸ Font…, Paragraph… and Columns…: what each dialog opens with, the
 * patch its OK makes (only what the reader changed), and how the patch lands —
 * on the text selection while a text edit is open, on the selected text shapes
 * otherwise.
 */
import type { ThemeColorPick } from '@genoffice/ui'
import { fontTargets, hasTextBody, selectionNodes } from './selection-targets'
import type { ElementTarget } from '../shared/ipc'
import type { ParaFormat, RenderNode, ShapeRenderNode } from '@genoffice/pptx-render'
import { editCommitted, flushActiveEdit } from './active-edit'
import type { ActionCtx } from './action-context'
import { typedNumber, wrongNumber, type FieldRange } from './field-reason'
import * as styleActions from './style-actions'
import { targetCellRefs } from './table-actions'
import {
  applySelectionFontFamily,
  applySelectionRunMarks,
  markSelectionColorScheme,
  restoreEditSelection,
  selectWholeEdit,
  selectionRunMarks,
  selectionSourceParagraphs,
  setSelectionFontSizePt,
  type RunMarks,
} from './TextEditOverlay'

export type ParaAlign = 'left' | 'center' | 'right' | 'justify'
export type FontStyle = 'regular' | 'bold' | 'italic' | 'boldItalic'
export type FontScript = 'none' | 'super' | 'sub'
export type FontCap = 'none' | 'small' | 'all'
export type FontSpacing = 'normal' | 'expanded' | 'condensed'
export type FontStrike = 'none' | 'single' | 'double'

/** PowerPoint's starting offsets for a superscript and a subscript, percent of the text size */
export const SCRIPT_OFFSET = { none: 0, super: 30, sub: -25 } as const

/** '' and null stand for "mixed or unknown": the control starts blank and stays untouched unless picked */
export interface FontDialogValues {
  family: string
  /** the East Asian face, when the text names one of its own */
  asianFamily: string
  style: FontStyle | ''
  size: string
  color: string | null
  /** the theme colour `color` was picked as */
  colorScheme?: ThemeColorPick | undefined
  /** 'none' or the file's underline value (a:rPr u) */
  underlineStyle: string
  /** '' = the text's own colour */
  underlineColor: string | null
  strike: FontStrike | ''
  /** percent the baseline is raised by; negative lowers it */
  offset: string
  cap: FontCap | ''
  spacing: FontSpacing | ''
  /** points the spacing is expanded or condensed by */
  spacingBy: string
  /** "Use kerning for fonts": '' when the text is mixed */
  kerning: boolean | ''
  /** the size in points from which pairs are kerned */
  kernFrom: string
}

/** PowerPoint kerns from 12 pt up when the text states nothing. */
export const DEFAULT_KERN_PT = 12

/** `kern`: undefined = the text states none, null = mixed, 0 = off, else the threshold in points */
export function kerningValues(
  kern: number | null | undefined,
): Pick<FontDialogValues, 'kerning' | 'kernFrom'> {
  if (kern === null) return { kerning: '', kernFrom: '' }
  return { kerning: kern !== 0, kernFrom: String(kern || DEFAULT_KERN_PT) }
}

export interface FontDialogPatch {
  family?: string
  asianFamily?: string
  sizePt?: number
  bold?: boolean
  italic?: boolean
  underline?: boolean
  underlineStyle?: string
  underlineColor?: string
  strike?: boolean
  strikeStyle?: 'sngStrike' | 'dblStrike'
  color?: string
  /** goes with `color`: the text follows the theme */
  colorScheme?: ThemeColorPick
  baselinePct?: number
  cap?: FontCap
  letterSpacingPt?: number
  /** a:rPr kern in points; 0 = no kerning */
  kernPt?: number
}

const numberOf = typedNumber

/** what the number fields of Font take: points, and percent for the offset */
export const FONT_LIMITS = {
  size: { min: 1, max: 4000 },
  offset: { min: -100, max: 100 },
  spacingBy: { min: 0, max: 4000 },
  // PowerPoint's field takes 1 to 1000
  kernFrom: { min: 1, max: 1000 },
} as const satisfies Record<string, FieldRange>

/** the number fields of Font that hold a value OK could not apply; one not in use is never wrong */
export function fontFieldsWrong(
  initial: FontDialogValues,
  now: FontDialogValues,
): Record<keyof typeof FONT_LIMITS, boolean> {
  const by = now.spacing === 'expanded' || now.spacing === 'condensed'
  return {
    size: wrongNumber(now.size, initial.size, FONT_LIMITS.size),
    offset: wrongNumber(now.offset, initial.offset, FONT_LIMITS.offset),
    // what stood in a field before its list or box was changed does not count as left alone
    spacingBy:
      by &&
      wrongNumber(
        now.spacingBy,
        now.spacing === initial.spacing ? initial.spacingBy : '1',
        FONT_LIMITS.spacingBy,
      ),
    kernFrom:
      now.kerning === true &&
      wrongNumber(
        now.kernFrom,
        initial.kerning === true ? initial.kernFrom : String(DEFAULT_KERN_PT),
        FONT_LIMITS.kernFrom,
      ),
  }
}

export function fontStyleOf(bold: boolean | null, italic: boolean | null): FontStyle | '' {
  if (bold === null || italic === null) return ''
  return bold ? (italic ? 'boldItalic' : 'bold') : italic ? 'italic' : 'regular'
}

export function fontDialogPatch(initial: FontDialogValues, now: FontDialogValues): FontDialogPatch {
  const patch: FontDialogPatch = {}
  const family = now.family.trim()
  if (family && family !== initial.family) patch.family = family
  const size = numberOf(now.size)
  if (size !== null && !wrongNumber(now.size, initial.size, FONT_LIMITS.size))
    if (now.size.trim() !== initial.size.trim()) patch.sizePt = size
  if (now.style && now.style !== initial.style) {
    patch.bold = now.style === 'bold' || now.style === 'boldItalic'
    patch.italic = now.style === 'italic' || now.style === 'boldItalic'
  }
  const asian = now.asianFamily.trim()
  if (asian && asian !== initial.asianFamily) patch.asianFamily = asian
  const styleChanged = !!now.underlineStyle && now.underlineStyle !== initial.underlineStyle
  const colorChanged =
    now.underlineColor !== null &&
    now.underlineColor.toLowerCase() !== initial.underlineColor?.toLowerCase()
  if (styleChanged && now.underlineStyle === 'none') patch.underline = false
  else if (styleChanged || colorChanged) {
    // style and colour go together: the editor redraws the whole line
    if (now.underlineStyle) {
      patch.underline = true
      patch.underlineStyle = now.underlineStyle
    }
    if (now.underlineColor !== null) patch.underlineColor = now.underlineColor
  }
  if (now.strike && now.strike !== initial.strike) {
    patch.strike = now.strike !== 'none'
    if (patch.strike) patch.strikeStyle = now.strike === 'double' ? 'dblStrike' : 'sngStrike'
  }
  if (now.color && (now.colorScheme || now.color.toLowerCase() !== initial.color?.toLowerCase())) {
    patch.color = now.color
    if (now.colorScheme) patch.colorScheme = now.colorScheme
  }
  const offset = numberOf(now.offset.replace('%', ''))
  if (offset !== null && Math.abs(offset) <= 100 && now.offset.trim() !== initial.offset.trim())
    patch.baselinePct = Math.round(offset)
  if (now.cap && now.cap !== initial.cap) patch.cap = now.cap
  if (now.spacing) {
    const by = now.spacing === 'normal' ? 0 : numberOf(now.spacingBy)
    const changed =
      now.spacing !== initial.spacing ||
      (now.spacing !== 'normal' && now.spacingBy.trim() !== initial.spacingBy)
    if (changed && by !== null && by >= 0 && by <= 4000)
      patch.letterSpacingPt = now.spacing === 'condensed' ? -by : by
  }
  if (now.kerning !== '') {
    const from = now.kerning ? numberOf(now.kernFrom) : 0
    const changed = now.kerning !== initial.kerning || now.kernFrom.trim() !== initial.kernFrom
    // PowerPoint's field takes 1 to 1000
    if (changed && from !== null && (!now.kerning || (from >= 1 && from <= 1000)))
      patch.kernPt = from
  }
  return patch
}

export const scriptOf = (offset: string): FontScript | '' => {
  const n = numberOf(offset.replace('%', ''))
  return n === null ? '' : n > 0 ? 'super' : n < 0 ? 'sub' : 'none'
}

export function spacingValues(pt: number | null): Pick<FontDialogValues, 'spacing' | 'spacingBy'> {
  if (pt === null) return { spacing: '', spacingBy: '' }
  if (!pt) return { spacing: 'normal', spacingBy: '' }
  return { spacing: pt > 0 ? 'expanded' : 'condensed', spacingBy: String(Math.abs(pt)) }
}

const textRuns = (node: RenderNode | undefined) =>
  node && (node.type === 'text' || node.type === 'shape')
    ? ((node as ShapeRenderNode).text?.lines ?? [])
        .flatMap((l) => l.runs)
        .filter((r) => !r.isBullet && r.text.trim())
    : []

const paraFormats = (node: RenderNode | undefined): ParaFormat[] =>
  node?.type === 'group'
    ? node.children.flatMap(paraFormats)
    : node && (node.type === 'text' || node.type === 'shape')
      ? ((node as ShapeRenderNode).text?.lines ?? []).flatMap((l) => (l.para ? [l.para] : []))
      : []

const shared = <T>(values: T[]): T | null =>
  values.length && values.every((v) => v === values[0]) ? values[0]! : null

const cssHex = (css: string): string | null => {
  if (/^#[0-9a-f]{6}$/i.test(css)) return css
  const m = /^rgba?\((\d+),\s*(\d+),\s*(\d+)/.exec(css)
  return m
    ? '#' + [m[1], m[2], m[3]].map((c) => Number(c).toString(16).padStart(2, '0')).join('')
    : null
}

/** undefined = no run states a threshold; null = they differ, or nothing is known */
const sharedKern = (paras: ParaFormat[]): number | null | undefined => {
  if (!paras.length || paras.some((p) => p.kernPt === null)) return null
  const kern = shared(paras.map((p) => p.kernPt ?? -1))
  return kern === -1 ? undefined : kern
}

export function readFontValues(
  ctx: ActionCtx,
  font: { family: string; sizePt: number; sizeMixed?: boolean } | null,
): FontDialogValues {
  const family = font?.family ?? ''
  const size = font && !font.sizeMixed ? String(font.sizePt) : ''
  if (ctx.editing || ctx.editingCell) {
    const on = (cmd: string) => document.queryCommandState(cmd)
    const marks = selectionRunMarks()
    const strikeStyle = marks ? marks.strikeStyle : 'sngStrike'
    const offset = marks ? marks.baselinePct : 0
    return {
      family,
      asianFamily: marks?.eaFont ?? '',
      size,
      style: fontStyleOf(on('bold'), on('italic')),
      underlineStyle: on('underline') ? (marks ? (marks.underlineStyle ?? '') : 'sng') : 'none',
      underlineColor: marks ? marks.underlineColor : '',
      strike: !on('strikeThrough')
        ? 'none'
        : strikeStyle === null
          ? ''
          : strikeStyle === 'dblStrike'
            ? 'double'
            : 'single',
      color: cssHex(document.queryCommandValue('foreColor')),
      offset: offset === null ? '' : String(offset),
      cap: marks ? (marks.cap ?? '') : 'none',
      ...spacingValues(marks ? marks.letterSpacingPt : 0),
      ...kerningValues(!marks ? undefined : marks.kernPt === -1 ? undefined : marks.kernPt),
    }
  }
  const runs = ctx.selectedIds.flatMap((id) => textRuns(ctx.findNodeCtx(id)?.node))
  const paras = ctx.selectedIds.flatMap((id) => paraFormats(ctx.findNodeCtx(id)?.node))
  const cap = shared(paras.map((p) => p.cap))
  const offset = shared(runs.map((r) => r.baselinePct ?? 0))
  return {
    cap: cap === null || cap === 'mixed' ? '' : cap,
    ...spacingValues(paras.length ? shared(paras.map((p) => p.letterSpacingPt)) : null),
    ...kerningValues(sharedKern(paras)),
    family,
    asianFamily: shared(runs.map((r) => r.eaFont ?? '')) ?? '',
    size,
    style: fontStyleOf(shared(runs.map((r) => r.bold)), shared(runs.map((r) => r.italic))),
    underlineStyle:
      shared(runs.map((r) => (r.underline ? (r.underlineStyle ?? 'sng') : 'none'))) ?? '',
    underlineColor: shared(
      runs.map((r) => (r.underline ? (cssHex(r.underlineColor ?? '') ?? '') : '')),
    ),
    strike:
      shared(
        runs.map((r): FontStrike => (!r.strike ? 'none' : r.strikeDouble ? 'double' : 'single')),
      ) ?? '',
    color: cssHex(shared(runs.map((r) => r.color)) ?? ''),
    offset: offset === null ? '' : String(offset),
  }
}

export function applyFontPatch(ctx: ActionCtx, patch: FontDialogPatch): void {
  const empty = !Object.keys(patch).length
  if (ctx.editing || ctx.editingCell) {
    // an OK that changes nothing still hands the selection back, as Cancel does
    if (!restoreEditSelection() || empty) return
    const set = (cmd: string, want: boolean | undefined) => {
      if (want !== undefined && document.queryCommandState(cmd) !== want) document.execCommand(cmd)
    }
    // Off over the whole selection, a part that had it included: a line an enclosing element
    // draws cannot be restyled from inside, and the new one would be drawn on top of it
    const clear = (cmd: string) => {
      if (!document.queryCommandState(cmd)) document.execCommand(cmd)
      document.execCommand(cmd)
    }
    if (patch.family) applySelectionFontFamily(patch.family)
    if (patch.sizePt) setSelectionFontSizePt(patch.sizePt)
    set('bold', patch.bold)
    set('italic', patch.italic)
    const marks: RunMarks = {}
    if (patch.underlineStyle) {
      clear('underline')
      marks.underlineStyle = patch.underlineStyle
    } else set('underline', patch.underline)
    if (patch.underlineColor !== undefined) marks.underlineColor = patch.underlineColor
    if (patch.strikeStyle) {
      clear('strikeThrough')
      marks.strikeStyle = patch.strikeStyle
    } else set('strikeThrough', patch.strike)
    if (patch.baselinePct !== undefined) {
      clear('superscript')
      marks.baselinePct = patch.baselinePct
    }
    if (patch.color) {
      document.execCommand('styleWithCSS', false, 'true')
      document.execCommand('foreColor', false, patch.color)
      if (patch.colorScheme) markSelectionColorScheme(patch.color, patch.colorScheme)
    }
    if (patch.cap) marks.cap = patch.cap
    if (patch.letterSpacingPt !== undefined) marks.letterSpacingPt = patch.letterSpacingPt
    if (patch.kernPt !== undefined) marks.kernPt = patch.kernPt
    if (patch.asianFamily) marks.eaFont = patch.asianFamily
    if (Object.keys(marks).length) applySelectionRunMarks(marks)
    return
  }
  if (empty || !ctx.selectedIds.length) return
  const groupId = ctx.groupIdOf(ctx.selectedIds[0]!)
  const cells = targetCellRefs(ctx)
  void window.slidesApi
    .setElementFont({
      slideIndex: ctx.current,
      ...fontTargets(ctx),
      ...(patch.family ? { fontFamily: patch.family } : {}),
      ...(patch.sizePt ? { fontSizePt: patch.sizePt } : {}),
      ...(patch.bold !== undefined ? { bold: patch.bold } : {}),
      ...(patch.italic !== undefined ? { italic: patch.italic } : {}),
      ...(patch.underline !== undefined ? { underline: patch.underline } : {}),
      ...(patch.underlineStyle ? { underlineStyle: patch.underlineStyle } : {}),
      ...(patch.underlineColor !== undefined
        ? { underlineColor: patch.underlineColor || null }
        : {}),
      ...(patch.strike !== undefined ? { strike: patch.strike } : {}),
      ...(patch.strikeStyle ? { strikeStyle: patch.strikeStyle } : {}),
      ...(patch.baselinePct !== undefined ? { baselinePct: patch.baselinePct } : {}),
      ...(patch.asianFamily ? { eaFontFamily: patch.asianFamily } : {}),
      ...(patch.colorScheme
        ? { colorScheme: patch.colorScheme }
        : patch.color
          ? { color: patch.color }
          : {}),
      ...(patch.cap ? { cap: patch.cap } : {}),
      ...(patch.letterSpacingPt !== undefined ? { letterSpacingPt: patch.letterSpacingPt } : {}),
      ...(patch.kernPt !== undefined ? { kernPt: patch.kernPt } : {}),
      ...(groupId ? { groupId } : {}),
      ...(cells ? { cells } : {}),
    })
    .then((r) => r && ctx.applySlide(ctx.current, r))
}

/** Tools > Set Proofing Language…: '' = not marked, or marked as more than one language */
export interface ProofingValues {
  lang: string
  noProof: boolean
}

export function readProofing(ctx: ActionCtx): ProofingValues {
  if (ctx.editing || ctx.editingCell) {
    const marks = selectionRunMarks()
    return { lang: marks?.lang ?? '', noProof: marks?.noProof === true }
  }
  const runs = ctx.selectedIds.flatMap((id) => textRuns(ctx.findNodeCtx(id)?.node))
  return {
    lang: shared(runs.map((r) => r.lang ?? '')) ?? '',
    noProof: runs.length > 0 && runs.every((r) => r.noProof),
  }
}

/** The selected text is marked; a caret marks all the text being edited, selected objects all of theirs. */
export function applyProofing(
  ctx: ActionCtx,
  lang: string | undefined,
  noProof: boolean | undefined,
): void {
  if (lang === undefined && noProof === undefined) return
  if (ctx.editing || ctx.editingCell) {
    if (!restoreEditSelection()) return
    if (window.getSelection()?.isCollapsed) selectWholeEdit()
    applySelectionRunMarks({
      ...(lang ? { lang } : {}),
      ...(noProof === undefined ? {} : { noProof }),
    })
    return
  }
  if (!ctx.selectedIds.length) return
  const groupId = ctx.groupIdOf(ctx.selectedIds[0]!)
  const cells = targetCellRefs(ctx)
  void window.slidesApi
    .setElementFont({
      slideIndex: ctx.current,
      ...fontTargets(ctx),
      ...(lang ? { lang } : {}),
      ...(noProof === undefined ? {} : { noProof }),
      ...(groupId ? { groupId } : {}),
      ...(cells ? { cells } : {}),
    })
    .then((r) => r && ctx.applySlide(ctx.current, r))
}

export type ProofingScope = 'document' | 'slide' | 'selected'

const leafRuns = (node: RenderNode): ReturnType<typeof textRuns> =>
  node.type === 'group' ? node.children.flatMap(leafRuns) : textRuns(node)

const proofingOf = (runs: ReturnType<typeof textRuns>): ProofingValues => ({
  lang: shared(runs.map((r) => r.lang ?? '')) ?? '',
  noProof: runs.length > 0 && runs.every((r) => r.noProof),
})

/** What each scope of the dialog starts from; `selected` is null when no text or object is picked */
export function readProofingScopes(ctx: ActionCtx): Record<
  Exclude<ProofingScope, 'selected'>,
  ProofingValues
> & {
  selected: ProofingValues | null
} {
  const picked = !!ctx.editing || !!ctx.editingCell || ctx.selectedIds.length > 0
  return {
    selected: picked ? readProofing(ctx) : null,
    slide: proofingOf((ctx.slide?.nodes ?? []).flatMap(leafRuns)),
    document: proofingOf(ctx.slides.flatMap((s) => s.nodes.flatMap(leafRuns))),
  }
}

/** Marks every text shape of one slide, group members included; resolves to whether anything changed */
async function markSlide(
  ctx: ActionCtx,
  slideIndex: number,
  marks: { lang?: string; noProof?: boolean },
): Promise<boolean> {
  const nodes = ctx.slides[slideIndex]?.nodes ?? []
  const targets = fontTargets({
    selectedIds: nodes.map((n) => n.sourceId),
    findNodeCtx: (id) => {
      const node = nodes.find((n) => n.sourceId === id)
      return node ? { node } : null
    },
  })
  if (!targets.sourceIds.length && !targets.members?.length) return false
  const r = await window.slidesApi.setElementFont({ slideIndex, ...targets, ...marks })
  if (r) ctx.applySlide(slideIndex, r)
  return !!r
}

/**
 * Set Proofing Language on the scope picked: the selection, the slide shown, or
 * every slide as one undo step. The slide and the document take in text being
 * typed: it is committed first, as Columns does, so its runs are marked too.
 */
export async function applyProofingScope(
  getCtx: () => ActionCtx,
  scope: ProofingScope,
  lang: string | undefined,
  noProof: boolean | undefined,
): Promise<void> {
  if (scope === 'selected') return applyProofing(getCtx(), lang, noProof)
  if (lang === undefined && noProof === undefined) return
  const marks = { ...(lang ? { lang } : {}), ...(noProof === undefined ? {} : { noProof }) }
  if (getCtx().editing || getCtx().editingCell) restoreEditSelection()
  await flushActiveEdit(getCtx())
  await editCommitted(getCtx())
  if (scope === 'slide') {
    await markSlide(getCtx(), getCtx().current, marks)
    return
  }
  const batch = await window.slidesApi.beginHistoryBatch()
  try {
    for (let i = 0; i < getCtx().slides.length; i++) await markSlide(getCtx(), i, marks)
  } finally {
    if (batch) await window.slidesApi.endHistoryBatch()
  }
}

export type LineSpacingRule = 'single' | 'onePointFive' | 'double' | 'exactly' | 'multiple'
export type SpecialIndent = 'none' | 'firstLine' | 'hanging'

/** Blank fields stand for "mixed or unknown" and stay untouched unless filled in */
export interface ParagraphDialogValues {
  align: ParaAlign | ''
  /** left indent of the text and the special indent's amount, in EMU (null = mixed) */
  beforeTextEmu: number | null
  special: SpecialIndent | ''
  byEmu: number | null
  before: string
  after: string
  line: LineSpacingRule | ''
  /** lines for Multiple (1.15 = 115%), points for Exactly */
  at: string
}

export interface ParagraphDialogPatch {
  align?: ParaAlign
  spaceBeforePt?: number
  spaceAfterPt?: number
  lineSpacingPct?: number
  lineSpacingPt?: number
  marLEmu?: number
  indentEmu?: number
}

const LINE_PCT: Record<'single' | 'onePointFive' | 'double', number> = {
  single: 100,
  onePointFive: 150,
  double: 200,
}

/**
 * PowerPoint's three indentation fields over a:pPr marL / indent: a hanging
 * paragraph keeps its first line at Before text and pushes the rest out by By.
 */
export function indentToFile(
  beforeTextEmu: number,
  special: SpecialIndent,
  byEmu: number,
): { marLEmu: number; indentEmu: number } {
  if (special === 'hanging') return { marLEmu: beforeTextEmu + byEmu, indentEmu: -byEmu }
  return { marLEmu: beforeTextEmu, indentEmu: special === 'firstLine' ? byEmu : 0 }
}

export function indentFromFile(
  marLEmu: number,
  indentEmu: number,
): { beforeTextEmu: number; special: SpecialIndent; byEmu: number } {
  if (indentEmu < 0)
    return { beforeTextEmu: marLEmu + indentEmu, special: 'hanging', byEmu: -indentEmu }
  return {
    beforeTextEmu: marLEmu,
    special: indentEmu > 0 ? 'firstLine' : 'none',
    byEmu: indentEmu,
  }
}

const trimNum = (n: number) => String(Math.round(n * 100) / 100)

/** What the dialog opens with, from the paragraphs' own formats (a field they differ in is blank). */
export function paragraphValuesOf(
  paras: ParaFormat[],
  align: ParaAlign | '',
): ParagraphDialogValues {
  const blank: ParagraphDialogValues = {
    align,
    beforeTextEmu: null,
    special: '',
    byEmu: null,
    before: '',
    after: '',
    line: '',
    at: '',
  }
  if (!paras.length) return blank
  const indents = paras.map((p) => indentFromFile(p.marLEmu, p.indentEmu))
  const special = shared(indents.map((i) => i.special))
  const before = shared(paras.map((p) => p.spaceBeforePt))
  const after = shared(paras.map((p) => p.spaceAfterPt))
  const exact = shared(paras.map((p) => p.lineExactPt ?? null))
  const pct = shared(paras.map((p) => p.lineSpacingPct ?? null))
  const rule = Object.entries(LINE_PCT).find(([, v]) => v === pct)?.[0] as
    LineSpacingRule | undefined
  return {
    ...blank,
    beforeTextEmu: shared(indents.map((i) => i.beforeTextEmu)),
    special: special ?? '',
    byEmu: special === null ? null : shared(indents.map((i) => i.byEmu)),
    before: before === null ? '' : trimNum(before),
    after: after === null ? '' : trimNum(after),
    ...(exact !== null
      ? { line: 'exactly' as const, at: trimNum(exact) }
      : pct !== null
        ? rule
          ? { line: rule }
          : { line: 'multiple' as const, at: trimNum(pct / 100) }
        : {}),
  }
}

export function readParagraphValues(ctx: ActionCtx, align: ParaAlign | ''): ParagraphDialogValues {
  const ids = ctx.editing ? [ctx.editing.sourceId] : ctx.editingCell ? [] : ctx.selectedIds
  const all = ids.flatMap((id) => paraFormats(ctx.findNodeCtx(id)?.node))
  // while typing the dialog acts on the paragraphs the selection is in, so it opens with theirs
  const picked = ctx.editing ? selectionSourceParagraphs() : null
  const own = picked?.map((i) => all[i])
  return paragraphValuesOf(own?.length && own.every((p) => p) ? (own as ParaFormat[]) : all, align)
}

/**
 * At: counts lines for Multiple and points for Exactly, so a number never
 * carries over when the kind changes: the kind the dialog opened with gets its
 * own value back, another one PowerPoint's starting value.
 */
export function lineAtFor(kind: LineSpacingRule | '', initial: ParagraphDialogValues): string {
  if (kind === initial.line) return initial.at
  return kind === 'multiple' ? '3' : kind === 'exactly' ? '12' : ''
}

/**
 * A typed length: EMU, null for a field left blank that opened blank (mixed),
 * NaN for an entry that cannot be read.
 */
export function lengthEntry(
  text: string,
  shown: string,
  initialEmu: number | null,
  parse: (text: string) => number | null,
): number | null {
  if (text === shown) return initialEmu
  if (!text.trim()) return initialEmu === null ? null : NaN
  return parse(text) ?? NaN
}

/** the widest indent a paragraph can have in the file (ST_TextMargin) */
const MAX_INDENT_EMU = 51206400
/** points above and below a paragraph, and between lines set exactly */
export const PARA_SPACE: FieldRange = { min: 0, max: 1584 }
/** lines, for Multiple: the file has hundredths */
export const LINE_MULTIPLE: FieldRange = { min: 0.01, max: 9.99 }

export type ParagraphField = 'beforeText' | 'by' | 'before' | 'after' | 'at'

/** What Before text and By take, in EMU: a hanging line's two indents add up to one in the file */
export const indentRange = (
  field: 'beforeText' | 'by',
  special: SpecialIndent | '',
  beforeTextEmu: number | null,
): FieldRange => ({
  min: 0,
  max:
    field === 'by' && special === 'hanging'
      ? MAX_INDENT_EMU - Math.min(MAX_INDENT_EMU, Math.max(0, beforeTextEmu || 0))
      : MAX_INDENT_EMU,
})

export const lineAtRange = (line: LineSpacingRule | ''): FieldRange =>
  line === 'multiple' ? LINE_MULTIPLE : PARA_SPACE

const indentChanged = (initial: ParagraphDialogValues, now: ParagraphDialogValues): boolean =>
  now.beforeTextEmu !== initial.beforeTextEmu ||
  now.special !== initial.special ||
  now.byEmu !== initial.byEmu

/** the fields of Paragraph that hold a value OK could not apply; one left as it opened is not wrong */
export function paragraphFieldsWrong(
  initial: ParagraphDialogValues,
  now: ParagraphDialogValues,
): Record<ParagraphField, boolean> {
  const indent = (emu: number | null, opened: number | null, range: FieldRange) =>
    emu !== null && emu !== opened && !(emu >= range.min && emu <= range.max!)
  const hasBy = now.special === 'firstLine' || now.special === 'hanging'
  const hasAt = now.line === 'multiple' || now.line === 'exactly'
  // the file's two values take all three fields: a change to one cannot leave another blank
  const placed = !!now.special && indentChanged(initial, now)
  return {
    beforeText:
      (placed && now.beforeTextEmu === null) ||
      indent(
        now.beforeTextEmu,
        initial.beforeTextEmu,
        indentRange('beforeText', now.special, null),
      ),
    by:
      hasBy &&
      ((placed && now.byEmu === null) ||
        indent(now.byEmu, initial.byEmu, indentRange('by', now.special, now.beforeTextEmu))),
    before: wrongNumber(now.before, initial.before, PARA_SPACE),
    after: wrongNumber(now.after, initial.after, PARA_SPACE),
    at: hasAt && wrongNumber(now.at, lineAtFor(now.line, initial), lineAtRange(now.line)),
  }
}

export function paragraphDialogPatch(
  initial: ParagraphDialogValues,
  now: ParagraphDialogValues,
): ParagraphDialogPatch {
  const patch: ParagraphDialogPatch = {}
  if (now.align && now.align !== initial.align) patch.align = now.align
  const points = (text: string) => {
    const n = numberOf(text)
    return n !== null && n >= 0 && n <= 1584 ? n : undefined
  }
  const before = points(now.before)
  if (before !== undefined && now.before !== initial.before) patch.spaceBeforePt = before
  const after = points(now.after)
  if (after !== undefined && now.after !== initial.after) patch.spaceAfterPt = after
  const lineChanged = now.line !== initial.line || now.at.trim() !== initial.at.trim()
  if (now.line === 'multiple') {
    const at = numberOf(now.at)
    if (lineChanged && at !== null && at > 0 && at <= 9.99)
      patch.lineSpacingPct = Math.round(at * 100)
  } else if (now.line === 'exactly') {
    const at = points(now.at)
    if (lineChanged && at !== undefined) patch.lineSpacingPt = at
  } else if (now.line && now.line !== initial.line) {
    patch.lineSpacingPct = LINE_PCT[now.line]
  }
  // all three fields are needed to place the two file values
  if (indentChanged(initial, now) && now.beforeTextEmu !== null && now.special) {
    const by = now.special === 'none' ? 0 : now.byEmu
    if (now.beforeTextEmu >= 0 && by !== null && by >= 0)
      Object.assign(patch, indentToFile(now.beforeTextEmu, now.special, by))
  }
  return patch
}

export function applyParagraphPatch(ctx: ActionCtx, patch: ParagraphDialogPatch): void {
  const empty = !Object.keys(patch).length
  const { align, ...rest } = patch
  if (ctx.editing || ctx.editingCell) {
    if (!restoreEditSelection() || empty) return
    if (align) styleActions.onAlign(ctx, align)
    if (Object.keys(rest).length) styleActions.onParagraphFormat(ctx, rest)
    return
  }
  if (empty || !ctx.selectedIds.length) return
  const groupId = ctx.groupIdOf(ctx.selectedIds[0]!)
  const cells = targetCellRefs(ctx)
  void window.slidesApi
    .setElementParagraphFormat({
      slideIndex: ctx.current,
      ...fontTargets(ctx),
      ...patch,
      ...(groupId ? { groupId } : {}),
      ...(cells ? { cells } : {}),
    })
    .then((r) => r && ctx.applySlide(ctx.current, r))
}

export interface ColumnsValues {
  count: number
  gapEmu: number
}

type ColumnTarget = ElementTarget & { now: ColumnsValues }

/** The text shapes Columns acts on: the one being typed in, else the selected ones and the members of a selected group. */
export function columnTargets(ctx: ActionCtx): ColumnTarget[] {
  return selectionNodes(
    ctx.editing ? { ...ctx, selectedIds: [ctx.editing.sourceId] } : ctx,
    hasTextBody,
  ).map(({ node, ...target }) => {
    const columns = (node.type === 'text' || node.type === 'shape') && node.text?.columns
    return {
      ...target,
      now: columns ? { count: columns.count, gapEmu: columns.gapEmu } : { count: 1, gapEmu: 0 },
    }
  })
}

export function readColumns(ctx: ActionCtx): ColumnsValues {
  return columnTargets(ctx)[0]?.now ?? { count: 1, gapEmu: 0 }
}

async function setColumns(ctx: ActionCtx, targets: ElementTarget[], cols: Partial<ColumnsValues>) {
  if (!targets.length) return
  const r = await window.slidesApi.setTextBodyProps({
    slideIndex: ctx.current,
    sourceId: targets[0]!.sourceId,
    targets,
    props: {
      ...(cols.count !== undefined ? { numCol: cols.count } : {}),
      ...(cols.gapEmu !== undefined ? { spcCol: cols.gapEmu } : {}),
    },
  })
  if (r) ctx.applySlide(ctx.current, r)
}

/**
 * The text editor lays text out in one column, so text being typed is committed
 * and the edit closed first: the columns then show on the slide at once.
 */
export function applyColumns(getCtx: () => ActionCtx, cols: Partial<ColumnsValues>): void {
  const ctx = getCtx()
  // nothing to change: the text being typed stays open, and no undo step is made
  const targets = columnTargets(ctx)
    .filter(
      ({ now }) =>
        (cols.count !== undefined && cols.count !== now.count) ||
        (cols.gapEmu !== undefined && cols.gapEmu !== now.gapEmu && (cols.count ?? now.count) > 1),
    )
    .map(({ now: _now, ...target }) => target)
  if (!targets.length) return
  void flushActiveEdit(getCtx())
    .then(() => editCommitted(getCtx()))
    .then(() => setColumns(getCtx(), targets, cols))
}
