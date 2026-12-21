import { Fragment } from 'react'
import type { CSSProperties, ReactNode } from 'react'
import { pdfRectToCss, pdfToView } from './annotations'
import type { PageGeom } from './annotations'
import {
  colorRunsEqual,
  colorsToRuns,
  decodeStyle,
  encodeStyle,
  mapCharColors,
  runsToColors,
} from './color-runs'
import type { CharStyle } from './color-runs'
import type { DocFontStyle } from './doc-font'
import { EDIT_FONTS, SYNTHETIC_BOLD_STROKE_EM, systemFontFamily } from '../shared/ipc'
import type { TextEditInput, TextEditValidation, TextInsertInput } from '../shared/ipc'
import { reflowOverflows, type TextBlock } from './text-block'
import { repairUnread } from '../shared/unread-chars'
import { mirrorSegments, parseSeedLookKey, seedLookCss, spliceSeedLooks } from './seed-looks'
import { blockText, joinBlockLines, layoutBoxParagraphs, measurePt, wrapText } from './text-wrap'
import type { BoxParagraph } from './text-wrap'

export const EDIT_FONT_BY_ID = new Map<string, (typeof EDIT_FONTS)[number]>(
  EDIT_FONTS.map((f) => [f.id, f]),
)

/** CSS family stack of an edit font id: an EDIT_FONTS face, or an installed family
    by its own name (the browser draws every installed face, variable ones included) */
export function editFontCss(id: string | undefined): string | undefined {
  if (!id) return undefined
  const family = systemFontFamily(id)
  if (family) return `"${family.replace(/["\\]/g, '')}", sans-serif`
  return EDIT_FONT_BY_ID.get(id)?.css
}

/** Menu label of an edit font id */
export const editFontLabel = (id: string): string =>
  systemFontFamily(id) ?? EDIT_FONT_BY_ID.get(id)?.label ?? id

let measureCtx: CanvasRenderingContext2D | null = null
/** Width of text in the given CSS font (shared hidden canvas) */
export function measureTextWidth(text: string, font: string): number {
  measureCtx ??= document.createElement('canvas').getContext('2d')
  if (!measureCtx) return 0
  measureCtx.font = font
  return measureCtx.measureText(text).width
}

export const rgbToHex = (c: readonly [number, number, number]): string =>
  `#${c
    .map((v) =>
      Math.round(v * 255)
        .toString(16)
        .padStart(2, '0'),
    )
    .join('')}`
export const hexToRgb = (hex: string): [number, number, number] => [
  parseInt(hex.slice(1, 3), 16) / 255,
  parseInt(hex.slice(3, 5), 16) / 255,
  parseInt(hex.slice(5, 7), 16) / 255,
]

/** Text-edit colors travel as 0-255 RGB (PDFium fill color), unlike markups' 0-1 floats */
export const hexTo255 = (hex: string): [number, number, number] => [
  parseInt(hex.slice(1, 3), 16),
  parseInt(hex.slice(3, 5), 16),
  parseInt(hex.slice(5, 7), 16),
]
const luminance = ([r, g, b]: readonly [number, number, number]): number =>
  (0.2126 * r + 0.7152 * g + 0.0722 * b) / 255
export const rgb255ToHex = (c: readonly [number, number, number]): string =>
  `#${c
    .map((v) =>
      Math.max(0, Math.min(255, Math.round(v)))
        .toString(16)
        .padStart(2, '0'),
    )
    .join('')}`

/** Committed IPC style runs → encoded-key runs over newText (the draft/preview form) */
export const styleRunsToKeyRuns = (
  runs: NonNullable<TextEditInput['styleRuns']>,
): { start: number; end: number; color: string }[] =>
  runs.map((r) => ({
    start: r.start,
    end: r.end,
    color: encodeStyle({
      color: r.color ? rgb255ToHex(r.color) : undefined,
      font: r.font,
      size: r.size,
      bold: r.bold,
      italic: r.italic,
    }),
  }))

/** Preview of a bold toggle, mirroring the engine: an explicit edit font draws its real
    bold face; the document's own face is stroked in place (same advances), unless its
    name already says it is bold — then the engine leaves it alone. */
export const boldCss = (
  bold: boolean | undefined,
  explicitFont: boolean,
  baseWeight?: number,
): CSSProperties => {
  if (bold === undefined) return {}
  if (!bold) return { fontWeight: 400, WebkitTextStroke: '0' }
  if (explicitFont) return { fontWeight: 700 }
  if (baseWeight && baseWeight >= 600) return { fontWeight: baseWeight }
  return { WebkitTextStroke: `${SYNTHETIC_BOLD_STROKE_EM}em currentColor` }
}

/** Weight token for canvas font shorthands: synthetic bold keeps regular advances */
export const boldToken = (bold: boolean | undefined, explicitFont: boolean, baseWeight?: number) =>
  bold && explicitFont ? 'bold' : baseWeight ? String(baseWeight) : ''

/** CSS of one styled segment in the editor mirror / pending preview. Explicit on/off
    overrides the inherited draft-level weight/slant; size scales like the host text.
    `baseWeight` is the weight of the face under the segment (a bold face stays). */
export const styleSegCss = (
  s: CharStyle,
  scale: number,
  draftFont?: string,
  baseWeight?: number,
): CSSProperties => ({
  ...(s.color ? { color: s.color } : {}),
  ...(s.font ? { fontFamily: editFontCss(s.font) } : {}),
  ...(s.size !== undefined ? { fontSize: s.size * scale } : {}),
  ...boldCss(s.bold, !!(s.font ?? draftFont), baseWeight),
  ...(s.italic !== undefined ? { fontStyle: s.italic ? 'italic' : 'normal' } : {}),
})

/** Encoded-key runs → the IPC styleRuns the engine consumes */
export const keyRunsToStyleRuns = (
  runs: { start: number; end: number; color: string }[],
): NonNullable<TextEditInput['styleRuns']> =>
  runs.map((r) => {
    const s = decodeStyle(r.color)
    return {
      start: r.start,
      end: r.end,
      color: s.color ? hexTo255(s.color) : undefined,
      font: s.font,
      size: s.size,
      bold: s.bold,
      italic: s.italic,
    }
  })

export interface LocalTextEdit {
  id: string
  input: TextEditInput
  /** Matched run's ink bounds from validation (PDF user space). The edit rect is a pdf.js
      layout box; glyph ink can poke out of it, so the preview covers this instead */
  cover?: [number, number, number, number]
  /** The run's base ink (display-only, from the draft's probe): the pending preview
      shows the document's real color when the edit doesn't change it */
  baseInk?: string
  /** Local look-alike of the run's own font (display-only, from the PostScript
      name): the pending preview reads like the document. Never sent to the engine. */
  baseFont?: DocFontStyle
  /** Page color sampled around the run when the draft opened (CSS). Backs the preview
      until the live render has erased the original ink; display-only. */
  paper?: string
  /** Accumulated block-move delta (PDF user space). Renderer metadata only: the preview
      and hover box draw at rect + moveBy while input.rect stays at the original position
      (it is the save-time match key). The engine-side position rides in input.translate
      (pure moves) or the shifted input.origin (moved rebuild edits). */
  moveBy?: [number, number]
  /** The matched run drew nothing at commit time (the OCR bake layer's invisible
      form, from the draft's probe). Renderer metadata only: reopening the edit
      keeps offering the reveal toggle. Kept like cover/baseInk. */
  invisible?: true
  /** The box's width after a handle resize (PDF pt). Renderer metadata only, like
      moveBy: input.rect keeps the original width (it is the save-time match key),
      the reflow already sits in newText/lineXOffsets, and a reopened edit wraps
      at this width. Absent = the rect's own width. */
  boxWidth?: number
  /** A box of mixed faces (a SemiBold "Bill to" over a Regular address), carried
      from the draft's seed looks: `at` holds one seed look key per code unit of
      input.newText, `faces` the look-alike of each pdf.js font id they name. The
      preview draws every line in its own face and size, as the engine keeps them.
      Display-only like baseFont; never sent to the engine. */
  baseLooks?: { at: string[]; faces: Record<string, DocFontStyle> }
}

/** Seed looks of a draft carried onto the newText it commits (see
    LocalTextEdit.baseLooks). undefined when the box has one look, or when a
    draft-level face, size, weight or slant restyles the whole box (the engine
    redraws every line in it then). */
export const commitLooks = (
  d: Pick<TextDraft, 'value' | 'seedLooks' | 'font' | 'size' | 'bold' | 'italic'>,
  newText: string,
  faces: ReadonlyMap<string, DocFontStyle> | undefined,
): LocalTextEdit['baseLooks'] => {
  const looks = d.seedLooks
  if (!looks || looks.length !== d.value.length || !newText) return undefined
  if (d.font || d.size !== undefined || d.bold || d.italic) return undefined
  // newText is value re-wrapped: same non-whitespace chars in the same order
  const at = mapCharColors(d.value, looks, newText)
  // Whitespace the wrap added takes the look before it (the first one: after it)
  const first = at.find((k) => k) ?? ''
  for (let i = 0, prev = first; i < at.length; i++) {
    if (at[i]) prev = at[i]!
    else at[i] = prev
  }
  if (at.every((k) => k === at[0])) return undefined
  const out: Record<string, DocFontStyle> = {}
  for (const k of new Set(at)) {
    const font = parseSeedLookKey(k)?.font
    const face = font ? faces?.get(font) : undefined
    if (font && face) out[font] = face
  }
  return { at, faces: out }
}

/** Width tolerance (PDF pt) under which a box counts as not resized */
const WIDTH_EPS = 0.01

const withoutBoxWidth = ({ boxWidth: _w, ...rest }: LocalTextEdit): LocalTextEdit => rest

/** Stable per-render key for a clustered block's rect (same idea as imageRectKey) */
export const blockRectKey = (r: readonly number[]): string => r.map((v) => v.toFixed(2)).join(',')

/** Probe the live page render erases a run with (same shape the open validation sends) */
export const textEraseProbe = (
  pageIndex: number,
  rect: [number, number, number, number],
  oldText: string,
  fontSize: number,
): TextEditInput => ({ pageIndex, rect, oldText, newText: '', fontSize })

/** Identity of an erase probe across draft → pending edit (both address the same run) */
export const textEraseKey = (p: TextEditInput): string =>
  `${p.pageIndex}|${blockRectKey(p.rect)}|${p.oldText}`

/** Background for a run's editor/preview box: transparent once the live render has
    erased the original ink, the sampled page color until then, paper as the last resort */
export const paperCss = (erased: boolean, paper: string | undefined): CSSProperties =>
  erased ? { background: 'transparent' } : paper ? { background: paper } : {}

export const shiftRect = (
  r: readonly [number, number, number, number],
  d: readonly [number, number],
): [number, number, number, number] => [r[0] + d[0], r[1] + d[1], r[2] + d[0], r[3] + d[1]]

/** Pure move of an untouched block: the engine translates the original text objects
    as-is (fonts/kerning/leading survive byte-identical); newText keeps the document's
    own visual lines so the pending preview stacks them the way the page draws them
    (a box of several paragraphs also keeps each line's own baseline and x, so a
    later edit of the moved box keeps its untouched paragraphs where they sit) */
export const blockMoveInput = (
  origIdx: number,
  block: TextBlock,
  d: readonly [number, number],
): TextEditInput => {
  const lines = block.lines.map((l) => joinBlockLines([l.text]))
  const oldText = blockText(block)
  return {
    pageIndex: origIdx,
    rect: [...block.rect],
    oldText,
    newText: lines.join('\n'),
    fontSize: block.fontSize,
    origin: [block.rect[0] + d[0], block.lines[0]!.y + d[1]],
    lineLeading: block.lineHeight,
    align: block.align !== 'left' ? block.align : undefined,
    blockSource: oldText,
    translate: [d[0], d[1]],
    ...(block.breaks?.length
      ? {
          lineBaselines: block.lines.map((l) => l.y + d[1]),
          lineXOffsets: block.lines.map((l) => l.rect[0] - block.rect[0]),
        }
      : {}),
  }
}

/** lineBaselines moved by dy along with the edit's origin */
const shiftBaselines = (input: TextEditInput, dy: number): TextEditInput =>
  input.lineBaselines ? { ...input, lineBaselines: input.lineBaselines.map((y) => y + dy) } : input

/** Shift a pending edit that owns `block` by d: block rebuilds move their origin, pure
    moves their translate. A line edit carries no position of its own (the rebuild sits
    at the matched objects), so moving it converts it to an origin-anchored rebuild at
    its own shifted line start — a restyled/edited line cannot take the pure-translate
    path, that would discard its pending changes. */
export const shiftPendingEdit = (
  te: LocalTextEdit,
  block: TextBlock,
  d: readonly [number, number],
): LocalTextEdit => {
  const input = shiftBaselines({ ...te.input }, d[1])
  if (input.origin) {
    input.origin = [input.origin[0] + d[0], input.origin[1] + d[1]]
  } else if (!input.translate) {
    // Anchor at the edit's own rect, not the block corner: the edit's visual line
    // can start left of the block (the DOM line grouping joins runs the clustering
    // split off). Baseline comes from the block row containing the edit; buildLine
    // puts the row bottom 0.2 font sizes under the baseline, hence the fallback.
    const cy = (input.rect[1] + input.rect[3]) / 2
    const row = block.lines.find((l) => cy >= l.rect[1] && cy <= l.rect[3])
    input.origin = [input.rect[0] + d[0], (row?.y ?? input.rect[1] + input.fontSize * 0.2) + d[1]]
    input.lineLeading ??= block.lineHeight
  }
  if (input.translate) input.translate = [input.translate[0] + d[0], input.translate[1] + d[1]]
  return {
    ...te,
    input,
    moveBy: [(te.moveBy?.[0] ?? 0) + d[0], (te.moveBy?.[1] ?? 0) + d[1]],
  }
}

/** Paragraph-level pending edit (rewrite or pure move): the editor and the AI tools
    always record the logical paragraph text on those, while a line edit never gets one —
    even after a block move gives it an origin */
const isBlockEdit = (e: LocalTextEdit): boolean => e.input.blockSource !== undefined

/** Block-level pending edit of exactly this block (its objects were validated when it
    was queued, so shifting it needs no new dry-run) */
export const isBlockEditOf = (te: LocalTextEdit, block: TextBlock): boolean =>
  isBlockEdit(te) && blockRectKey(te.input.rect) === blockRectKey(block.rect)

/** Whether a pending edit moves `block` as a whole: a block-level edit of it, or a line
    edit whose text is the entire block (single-line blocks). A line edit inside a
    longer paragraph only drags its own row along. */
export const editCarriesBlock = (te: LocalTextEdit, block: TextBlock): boolean => {
  const squash = (t: string) => t.replace(/\s+/g, '')
  return isBlockEditOf(te, block) || squash(te.input.oldText) === squash(blockText(block))
}

/** Where a new AI text edit lands among the pending edits. A paragraph rewrite
    supersedes the pending edits that claim its objects — the block-level edit of the
    same block and any line edits inside it — and rebuilds at the block's pending
    displacement: the engine cannot translate and rebuild in one edit, so this is what
    reopening a moved block in the editor does. A line edit inside a pending block-level
    edit cannot fold (that edit still claims its objects), so it is refused. */
export const resolveTextEdit = (
  edits: LocalTextEdit[],
  input: TextEditInput,
):
  | {
      input: TextEditInput
      replaces: LocalTextEdit[]
      moveBy?: [number, number]
      prior?: LocalTextEdit
    }
  | { reason: string } => {
  const key = blockRectKey(input.rect)
  const inside = (r: readonly number[], of: readonly number[]) => {
    const cx = (r[0]! + r[2]!) / 2
    const cy = (r[1]! + r[3]!) / 2
    return cx >= of[0]! && cx <= of[2]! && cy >= of[1]! && cy <= of[3]!
  }
  const onPage = edits.filter((e) => e.input.pageIndex === input.pageIndex)
  const sameRun =
    input.blockSource === undefined
      ? onPage.find((e) => !isBlockEdit(e) && blockRectKey(e.input.rect) === key)
      : undefined
  if (sameRun) {
    const at = sameRun.input
    return {
      input:
        at.origin && !input.origin
          ? { ...input, origin: at.origin, lineLeading: input.lineLeading ?? at.lineLeading }
          : input,
      replaces: [sameRun],
      moveBy: sameRun.moveBy,
      prior: sameRun,
    }
  }
  if (input.origin === undefined) {
    const blocker = onPage.find(
      (e) =>
        isBlockEdit(e) && (blockRectKey(e.input.rect) === key || inside(input.rect, e.input.rect)),
    )
    if (blocker) {
      return {
        reason:
          'the paragraph containing this text already has a pending move or rewrite; use edit_block on the whole paragraph (its pending position is kept)',
      }
    }
    return { input, replaces: [] }
  }
  const owner = onPage.find((e) => isBlockEdit(e) && blockRectKey(e.input.rect) === key)
  const embedded = onPage.filter((e) => !isBlockEdit(e) && inside(e.input.rect, input.rect))
  const replaces = owner ? [owner, ...embedded] : embedded
  const moveBy = replaces.find((e) => e.moveBy)?.moveBy
  return {
    input: moveBy
      ? {
          ...shiftBaselines(input, moveBy[1]),
          origin: [input.origin[0] + moveBy[0], input.origin[1] + moveBy[1]],
        }
      : input,
    replaces,
    moveBy,
    prior: owner,
  }
}

/** Compared by id, input and move: a background dry-run re-creates an edit only to attach `cover` */
export const resolvesAs = (
  edits: LocalTextEdit[],
  input: TextEditInput,
  replaces: readonly LocalTextEdit[],
): boolean => {
  const now = resolveTextEdit(edits, input)
  return (
    !('reason' in now) &&
    now.replaces.length === replaces.length &&
    now.replaces.every((e, i) => {
      const was = replaces[i]!
      return (
        e.id === was.id &&
        e.input === was.input &&
        e.moveBy?.[0] === was.moveBy?.[0] &&
        e.moveBy?.[1] === was.moveBy?.[1]
      )
    })
  )
}

/** Land `te` on the live pending list: replace it in place by id and drop the edits it
    superseded. A functional patch — never a snapshot written back — so edits queued or
    dropped while an async validation ran survive. 'upsert' appends a new edit; 'replace'
    (a shifted or folded owner) leaves the list untouched when that owner is gone, so a
    background dry-run that dropped it is not undone by resurrecting the edit. */
export const patchPendingEdits = (
  prev: LocalTextEdit[],
  te: LocalTextEdit,
  remove: ReadonlySet<string> = new Set(),
  mode: 'upsert' | 'replace' = 'upsert',
): LocalTextEdit[] => {
  const present = prev.some((e) => e.id === te.id)
  if (!present && mode === 'replace') return prev
  const kept = prev.filter((e) => e.id === te.id || !remove.has(e.id))
  return present ? kept.map((e) => (e.id === te.id ? te : e)) : [...kept, te]
}

export interface LocalTextInsert {
  id: string
  input: TextInsertInput
}

/** Area a pending edit must blank: the edit rect grown to the validated ink bounds */
export const unionCover = (
  rect: readonly [number, number, number, number],
  cover: readonly [number, number, number, number] | undefined,
): [number, number, number, number] =>
  cover
    ? [
        Math.min(rect[0], cover[0]),
        Math.min(rect[1], cover[1]),
        Math.max(rect[2], cover[2]),
        Math.max(rect[3], cover[3]),
      ]
    : [rect[0], rect[1], rect[2], rect[3]]

/** Expand a CSS box by p px on every side (antialiasing bleeds past exact ink bounds) */
export const inflateCss = (
  b: { left: number; top: number; width: number; height: number },
  p: number,
) => ({
  left: b.left - p,
  top: b.top - p,
  width: b.width + 2 * p,
  height: b.height + 2 * p,
})

/** Pending text-insert preview style; shared by the canvas overlay and the thumbnail mirror */
export const textInsertPreviewStyle = (
  insert: LocalTextInsert,
  geom: PageGeom,
  scale: number,
): CSSProperties => {
  const [vx, vy] = pdfToView(geom, insert.input.origin[0], insert.input.origin[1])
  const align = insert.input.align ?? 'left'
  const style: CSSProperties = {
    left: vx * scale,
    top: (vy - insert.input.fontSize) * scale,
    fontSize: insert.input.fontSize * scale,
    lineHeight: insert.input.lineLeading ? `${insert.input.lineLeading * scale}px` : 1.2,
    color: `rgb(${insert.input.color.join(', ')})`,
    whiteSpace: 'pre',
    transform:
      align === 'center' ? 'translateX(-50%)' : align === 'right' ? 'translateX(-100%)' : undefined,
    textAlign: align,
  }
  if (insert.input.font) style.fontFamily = editFontCss(insert.input.font)
  if (insert.input.bold) Object.assign(style, boldCss(true, !!insert.input.font))
  if (insert.input.italic) style.fontStyle = 'italic'
  return style
}

/** Per-line baselines (PDF y) of a pending edit's newText when it carries
    lineBaselines (a box of several paragraphs): a missing entry steps one
    lineLeading below the previous line, like the engine. undefined = uniform
    leading from the origin. */
export const editLineBaselines = (input: TextEditInput): number[] | undefined => {
  if (!input.lineBaselines?.length || !input.origin) return undefined
  const lead = input.lineLeading ?? (input.newFontSize ?? input.fontSize) * 1.2
  const out: number[] = []
  for (let i = 0; i < input.newText.split('\n').length; i++)
    out.push(input.lineBaselines[i] ?? (i === 0 ? input.origin[1] : out[i - 1]! - lead))
  return out
}

/** Where a pending edit's box draws (PDF space): its rect moved by moveBy and, once
    resized by a handle, as wide as boxWidth from its left edge */
export const editDrawRect = (te: LocalTextEdit): [number, number, number, number] => {
  const r: [number, number, number, number] = te.moveBy
    ? shiftRect(te.input.rect, te.moveBy)
    : [...te.input.rect]
  return te.boxWidth !== undefined ? [r[0], r[1], r[0] + te.boxWidth, r[3]] : r
}

/** The box a resized block edit fills (PDF space): editDrawRect from the top down
    to its last line, whose bottom sits 0.2 font sizes under the baseline like the
    clustered lines (buildLine). undefined = not a resized block edit. */
export const resizedEditRect = (
  te: LocalTextEdit,
): [number, number, number, number] | undefined => {
  if (te.boxWidth === undefined || !te.input.origin) return undefined
  const r = editDrawRect(te)
  const size = te.input.newFontSize ?? te.input.fontSize
  const lead = te.input.lineLeading ?? size * 1.2
  const n = Math.max(1, te.input.newText.split('\n').length)
  const last = editLineBaselines(te.input)?.at(-1) ?? te.input.origin[1] - (n - 1) * lead
  return [r[0], Math.min(r[3] - size, last - size * 0.2), r[2], r[3]]
}

/** Pending text-edit preview style + original-run cover; shared with the thumbnail mirror */
export const textEditPreviewParts = (
  te: LocalTextEdit,
  geom: PageGeom,
  scale: number,
  erased = false,
): { style: CSSProperties; coverStyle: CSSProperties | null } => {
  const fs = (te.input.newFontSize ?? te.input.fontSize) * scale
  const lineCount = te.input.newText.split('\n').length
  const leadPx = te.input.lineLeading ? te.input.lineLeading * scale : fs * 1.2
  const style: CSSProperties = {
    // A moved block previews at its new position; input.rect stays at the original
    // (it is the save-time match key, and the cover below must hide the original ink)
    ...pdfRectToCss(geom, editDrawRect(te), scale),
    fontSize: fs,
    ...(te.input.lineLeading ? { lineHeight: `${leadPx}px` } : {}),
    ...paperCss(erased, te.paper),
  }
  if (te.input.newColor) {
    style.color = `rgb(${te.input.newColor.join(', ')})`
  } else if (te.baseInk) {
    style.color = te.baseInk
  }
  const baseF = te.input.newFont ? undefined : te.baseFont
  if (te.input.newFont) {
    style.fontFamily = editFontCss(te.input.newFont)
  } else if (baseF) {
    // Look-alike of the document's own face
    style.fontFamily = baseF.css
  }
  if (te.input.newBold) Object.assign(style, boldCss(true, !!te.input.newFont, baseF?.weight))
  else if (baseF?.weight) style.fontWeight = baseF.weight
  if (te.input.newItalic) style.fontStyle = 'italic'
  else if (baseF?.italic) style.fontStyle = 'italic'
  if (lineCount > 1) {
    // Grow below the original rect, same leading the engine writes
    // (block edits carry the paragraph's own leading; a box of several
    // paragraphs reaches down to its last line's own baseline)
    const baselines = editLineBaselines(te.input)
    style.height = baselines
      ? (baselines[0]! - baselines[baselines.length - 1]!) * scale + leadPx
      : lineCount * leadPx
    style.lineHeight = te.input.lineLeading ? `${leadPx}px` : 1.2
    style.alignItems = 'flex-start'
  } else if (typeof style.height === 'number' && fs + 2 > style.height) {
    // Enlarged single line: the engine keeps the run's baseline, so glyphs grow
    // upward past the original rect — extend the box up and bottom-align, or the
    // preview clips the taller glyphs (overflow: hidden)
    const grown = Math.ceil(fs) + 2
    style.top = (style.top as number) - (grown - style.height)
    style.height = grown
    style.alignItems = 'flex-end'
  }
  // The rebuilt run grows right past the original rect when the replacement is
  // longer; the preview must too, or the extra characters look cut off until
  // the save (overflow: hidden)
  const previewFont = [
    te.input.newItalic || baseF?.italic ? 'italic' : '',
    boldToken(te.input.newBold, !!te.input.newFont, baseF?.weight),
    `${fs}px`,
    editFontCss(te.input.newFont) || baseF?.css || getComputedStyle(document.body).fontFamily,
  ]
    .filter(Boolean)
    .join(' ')
  // A stacked box places each line at its own x offset (kept indents, alignment)
  const stackXs = stackLineXs(te.input)
  const widest = Math.max(
    ...te.input.newText
      .split('\n')
      .map((l, i) => measureTextWidth(l, previewFont) + (stackXs?.[i] ?? 0) * scale),
  )
  if (typeof style.width === 'number' && widest > style.width) {
    style.width = widest + 2
  }
  if (te.input.align && !stackXs) {
    // The preview is a flex container and its text is one shrink-to-fit anonymous
    // item: textAlign only aligns lines within that item, justifyContent moves
    // the item itself off main-start
    style.textAlign = te.input.align
    if (te.input.align === 'center') style.justifyContent = 'center'
    if (te.input.align === 'right') style.justifyContent = 'flex-end'
  }
  const coverStyle =
    te.cover && !erased
      ? {
          ...inflateCss(pdfRectToCss(geom, unionCover(te.input.rect, te.cover), scale), 1.5),
          ...paperCss(false, te.paper),
        }
      : null
  return { style, coverStyle }
}

/** Styled-run children of a text-edit preview; shared with the thumbnail mirror */
export const textEditPreviewContent = (te: LocalTextEdit, scale: number): ReactNode => {
  const baselines = editLineBaselines(te.input)
  return baselines ? textEditPreviewStack(te, scale, baselines) : textEditPreviewFlow(te, scale)
}

/** One run of newText drawn alike: its selection style key and its seed look key */
interface PreviewSeg {
  text: string
  style: string
  look: string
}

/** newText in runs of equal selection style and equal seed look (baseLooks) */
const previewSegments = (te: LocalTextEdit): PreviewSeg[] => {
  const text = te.input.newText
  const runs = te.input.styleRuns ?? te.input.colorRuns
  const styles = runs?.length ? runsToColors(text.length, styleRunsToKeyRuns(runs)) : undefined
  const looks = te.baseLooks?.at.length === text.length ? te.baseLooks.at : undefined
  return mirrorSegments(text, styles, looks)
}

/** Styled segments of newText, cut into its '\n' lines */
const styledLines = (te: LocalTextEdit): PreviewSeg[][] => {
  const lines: PreviewSeg[][] = [[]]
  for (const seg of previewSegments(te)) {
    for (const [i, part] of seg.text.split('\n').entries()) {
      if (i > 0) lines.push([])
      if (part) lines[lines.length - 1]!.push({ ...seg, text: part })
    }
  }
  return lines
}

/** CSS of one preview run over the preview's base look: the line's own face and
    size (seed look), then the selection style on top */
const previewSegCss = (te: LocalTextEdit, seg: PreviewSeg, scale: number): CSSProperties => {
  let css: CSSProperties = {}
  let weight = te.baseFont?.weight
  if (seg.look && te.baseLooks) {
    const faces = new Map(Object.entries(te.baseLooks.faces))
    css = seedLookCss(seg.look, faces, { face: te.baseFont, fontSize: te.input.fontSize }, scale)
    const font = parseSeedLookKey(seg.look)?.font
    weight = (font ? faces.get(font)?.weight : undefined) ?? weight
  }
  return seg.style
    ? { ...css, ...styleSegCss(decodeStyle(seg.style), scale, te.input.newFont, weight) }
    : css
}

const previewRun = (te: LocalTextEdit, seg: PreviewSeg, scale: number, key: number) => {
  const css = previewSegCss(te, seg, scale)
  return Object.keys(css).length ? (
    <span key={key} style={css}>
      {seg.text}
    </span>
  ) : (
    <Fragment key={key}>{seg.text}</Fragment>
  )
}

/** Per-line x offsets (PDF pt) a stacked preview indents its lines by: a box of
    several paragraphs with lineXOffsets (kept indents, or alignment). undefined =
    not stacked or no offsets — the preview aligns with textAlign. */
const stackLineXs = (input: TextEditInput): number[] | undefined =>
  input.lineXOffsets?.length && editLineBaselines(input) ? input.lineXOffsets : undefined

/** A box of several paragraphs: each line is its own row, pushed off the uniform
    leading by the difference between its baseline step and lineLeading, and in
    by its own x offset */
const textEditPreviewStack = (te: LocalTextEdit, scale: number, baselines: number[]): ReactNode => {
  const lead = te.input.lineLeading ?? (te.input.newFontSize ?? te.input.fontSize) * 1.2
  const xs = stackLineXs(te.input)
  return (
    <span style={{ display: 'block' }}>
      {styledLines(te).map((line, i) => (
        <span
          key={i}
          style={{
            display: 'block',
            ...(i > 0 ? { marginTop: (baselines[i - 1]! - baselines[i]! - lead) * scale } : {}),
            ...(xs?.[i] ? { paddingLeft: xs[i]! * scale } : {}),
          }}
        >
          {line.length === 0 ? '\u200b' : line.map((seg, j) => previewRun(te, seg, scale, j))}
        </span>
      ))}
    </span>
  )
}

const textEditPreviewFlow = (te: LocalTextEdit, scale: number): ReactNode => {
  const segs = previewSegments(te)
  return segs.some((seg) => seg.style || seg.look) ? (
    // One wrapper span = one flex item: the preview is a row flex container, and
    // bare segments would become separate items laid out horizontally, breaking
    // '\n' stacking in multi-line previews
    <span>{segs.map((seg, i) => previewRun(te, seg, scale, i))}</span>
  ) : (
    te.input.newText
  )
}

/** Editor state for the floating text-edit box; editId set when re-opening a pending edit */
export interface TextDraft {
  origIdx: number
  rect: [number, number, number, number]
  oldText: string
  fontSize: number
  value: string
  /** Style overrides; undefined = keep the run's original size/color */
  size?: number
  /** CSS hex like '#d32f2f' */
  color?: string
  /** Selection-level styles, one encoded key per code unit of value (see encodeStyle);
      '' = base (the draft-level overrides ?? original). undefined/all-'' = uniform
      draft (the pre-existing whole-run behavior). */
  charStyles?: string[]
  /** Colors the document already draws the run with (async, from the open probe),
      pre-seeded into charStyles as color-only keys. A commit whose styles still equal
      these carries no *change* — they only ride along so a rebuild repaints them. */
  seedStyleRuns?: { start: number; end: number; color: string }[]
  /** The run's base ink in the document (async, from the open probe). Display-only:
      the editor/preview text shows the real color; never committed as a change. */
  seedInk?: string
  /** Local look-alike of the run's own font (async, from the dominant run's
      PostScript name). Display + reflow measurement only; never committed. */
  seedFont?: DocFontStyle
  /** Each char's original line look (seedLookKey: size + pdf.js font id), aligned
      with value like charStyles (see seed-looks.ts): the editor draws a box of mixed
      faces the way the page does. Display-only; never committed, never a change. */
  seedLooks?: string[]
  /** Page color sampled around the run at open (CSS); see LocalTextEdit.paper */
  paper?: string
  /** EDIT_FONTS id; undefined = automatic rebuild font */
  font?: string
  /** Style toggles; true = on, undefined = off (resolved via font variants at save) */
  bold?: true
  italic?: true
  /** Rebuild the replaced run as visible text (scanned-page OCR bake layer only;
      see TextEditInput.reveal). Off = keep the run's invisible rendering. */
  reveal?: true
  /** The reveal state the fold seeded (a folded line edit that is revealed): an
      untouched commit keeps the folded edits even with the eye showing on */
  foldReveal?: true
  /** The matched run draws nothing (render mode 3) — the OCR bake layer's
      invisible form, from the open probe. It gates the reveal toggle: a scan
      that was recognized, saved and reopened still carries the layer. */
  invisible?: true
  editId?: string
  /** Further pending edits folded into this block draft (besides editId); the
      commit replaces editId and removes these — they would overlap the block
      edit at save otherwise */
  foldedIds?: string[]
  /** The value the editor opened with when pending edits were folded in: an
      unmodified commit must keep those edits instead of converting them */
  foldBase?: string
  /** charStyles the fold seeded (styles of the folded line edits); an unmodified
      commit compares against these, not against empty */
  foldStyles?: string[]
  /** Ink bounds of the run being edited (async, from a dry-run validate) */
  cover?: [number, number, number, number]
  /** Present for paragraph (block) edits: the geometry the commit reflows into.
      lineHeight is the block's original leading at the original font size;
      bottomPt is the block's bottom edge in firstBaseline's (possibly moved)
      frame — the overflow guard measures growth against it. paraGaps, for a box
      of several paragraphs, holds the baseline distance from each paragraph's
      last line to the next paragraph's first (blockParagraphGaps), at the
      original font size like lineHeight; absent = one paragraph. paras, beside
      paraGaps, holds the box's paragraphs as drawn (blockParagraphs: text, and
      each line's text, x offset from leftPt and drop inside its paragraph, at the
      original font size): a paragraph the commit leaves untouched comes back on
      those lines, and the paragraphs are matched to them by content. */
  block?: {
    leftPt: number
    firstBaseline: number
    widthPt: number
    lineHeight: number
    align: 'left' | 'center' | 'right'
    bottomPt: number
    paraGaps?: number[]
    paras?: BoxParagraph[]
  }
  /** Carried from a reopened moved edit: the floating editor draws at rect + moveBy
      (where the preview sits) while rect itself stays the save-time match key */
  moveBy?: [number, number]
}

/** Fold a floating-editor draft into the pending-edit list; null = nothing changed,
    'overflow' = a block reflow would spill onto occupied space below (not merged —
    the caller notifies and keeps the draft). With `onOverflow` such a reflow is
    merged anyway, the box growing over what sits below, and `onOverflow` is called
    so the caller can say so. `pageBlocks` carries the neighbors the overflow guard
    measures against; `newId` mints pending-edit ids. */
export function mergeTextDraft(
  edits: LocalTextEdit[],
  d: TextDraft,
  ctx: {
    pageBlocks: Map<number, TextBlock[]>
    newId: () => string
    /** Look-alikes by pdf.js font id, for the preview of a box of mixed faces */
    faces?: ReadonlyMap<string, DocFontStyle>
    /** Merge a reflow that runs onto occupied space below instead of refusing it */
    onOverflow?: () => void
  },
): LocalTextEdit[] | null | 'overflow' {
  const existing = d.editId ? edits.find((e) => e.id === d.editId) : undefined
  // A handle resize: the box's width against the original rect (resized) and
  // against the width the pending edit already wraps at (widthChanged). A new
  // width is a change in itself and re-wraps every paragraph of the box.
  const rectWidth = d.rect[2] - d.rect[0]
  const resized = !!d.block && Math.abs(d.block.widthPt - rectWidth) > WIDTH_EPS
  const widthChanged =
    !!d.block && Math.abs(d.block.widthPt - (existing?.boxWidth ?? rectWidth)) > WIDTH_EPS
  // Block drafts commit their reflowed form: greedy-wrap each paragraph to the
  // block width in the same face/size the editor previews with, and anchor the
  // rebuilt lines at the block corner with the block's original leading
  let newText = d.value
  let origin: [number, number] | undefined
  let lineLeading: number | undefined
  let lineXOffsets: number[] | undefined
  let lineBaselines: number[] | undefined
  let overflowed = false
  // An emptied box commits as a deletion: newText '' tells the save to remove the
  // matched run instead of rebuilding it (Escape still discards the draft)
  if (d.value.trim() === '') newText = ''
  if (d.block && d.value.trim() !== '') {
    const size = d.size ?? d.fontSize
    // Measure the reflow in the document's look-alike face when the user
    // didn't pick one — it tracks the save-time advances better than the app font
    const seedF = d.font ? undefined : d.seedFont
    const css = editFontCss(d.font) ?? seedF?.css ?? getComputedStyle(document.body).fontFamily
    const cssStyle = `${d.italic || seedF?.italic ? 'italic ' : ''}${boldToken(
      d.bold,
      !!d.font,
      seedF?.weight,
    )}`.trim()
    const scale = size / d.fontSize
    lineLeading = d.block.lineHeight * scale
    const wrap = (p: string) => wrapText(p, d.block!.widthPt, size, css, cssStyle)
    let wrapped: string[]
    // Kept lines' own x offsets; null = a wrapped line, aligned below
    let xs: (number | null)[] | undefined
    if (d.block.paraGaps?.length) {
      // A box of several paragraphs keeps each where it sits, moved only by the
      // lines the paragraphs above it gained or lost; one whose text is unchanged
      // keeps its own lines. A new size, face or weight for the whole box
      // re-wraps them all: a wider face would push a kept line past the edge.
      // A selection set in another size, face or weight counts too: its line may
      // no longer fit the measure it was broken to
      const selectionRestyled = (d.charStyles ?? []).some((k) => {
        if (!k) return false
        const cs = decodeStyle(k)
        return (
          cs.size !== undefined ||
          cs.font !== undefined ||
          cs.bold !== undefined ||
          cs.italic !== undefined
        )
      })
      const restyled =
        widthChanged ||
        scale !== 1 ||
        d.font !== undefined ||
        d.bold !== undefined ||
        d.italic !== undefined ||
        selectionRestyled
      const paras = d.block.paras
      const texts = paras?.map((p) => p.text) ?? d.oldText.split('\n')
      const value = d.value.split('\n')
      const laid = layoutBoxParagraphs(
        value,
        {
          texts,
          gaps: d.block.paraGaps.map((g) => g * scale),
          lines: restyled ? undefined : paras?.map((p) => p.lines),
        },
        wrap,
        d.block.firstBaseline,
        lineLeading,
        // Texts that do not line up with the gaps: paragraph k takes gap k-1
        texts.length === d.block.paraGaps.length + 1 ? undefined : value.map((_, k) => k),
      )
      wrapped = laid.lines
      xs = laid.xs
      lineBaselines = laid.baselines
    } else {
      wrapped = d.value.split('\n').flatMap((p) => (p.trim() ? wrap(p) : []))
    }
    // Checked only after the no-op early returns below: a re-wrap in the
    // fallback face can grow a tight block even when nothing was edited,
    // and an untouched dismiss must never be refused
    overflowed = reflowOverflows(
      d.block,
      wrapped.length,
      lineLeading,
      size,
      ctx.pageBlocks.get(d.origIdx),
      d.rect,
      lineBaselines,
    )
    newText = wrapped.join('\n')
    origin = [d.block.leftPt, d.block.firstBaseline]
    const align = d.block.align
    if (align !== 'left' || xs?.some((x) => x)) {
      lineXOffsets = wrapped.map((l, i) => {
        const kept = xs?.[i]
        if (kept !== undefined && kept !== null) return kept
        if (align === 'left') return 0
        const slack = d.block!.widthPt - measurePt(l, size, css, cssStyle)
        return Math.max(0, align === 'center' ? slack / 2 : slack)
      })
    }
  }
  // Selection-level styles: draft-space per-char keys carried onto the committed
  // newText (wrapping only rearranges whitespace, so non-ws chars align in order)
  const draftStyles = d.charStyles?.some((c) => c) ? d.charStyles : undefined
  const keyRuns = draftStyles
    ? colorsToRuns(newText === d.value ? draftStyles : mapCharColors(d.value, draftStyles, newText))
    : []
  const styleRuns = keyRuns.length ? keyRunsToStyleRuns(keyRuns) : undefined
  const prevValue = existing ? existing.input.newText : d.oldText
  const cmpValue = existing && d.block ? newText : d.value
  const prevSize = existing?.input.newFontSize
  const prevColor = existing?.input.newColor && rgb255ToHex(existing.input.newColor)
  const prevFont = existing?.input.newFont
  const prevBold = existing?.input.newBold ? true : undefined
  const prevItalic = existing?.input.newItalic ? true : undefined
  // Baseline for "did the styles change": the pending edit's committed runs
  // (newText offsets, same space as keyRuns), or — for a fresh draft — the
  // document's own colors the probe seeded (oldText offsets: compare in draft
  // space, the wrap may shift words and move newText offsets without any
  // style changing). Seeded colors alone are not a change — they only ride
  // along so a rebuild repaints them.
  const prevRuns = existing
    ? styleRunsToKeyRuns(existing.input.styleRuns ?? existing.input.colorRuns ?? [])
    : (d.seedStyleRuns ?? [])
  const cmpRuns = existing ? keyRuns : draftStyles ? colorsToRuns(draftStyles) : []
  // Folded paragraph draft committed untouched: keep the folded line edits as
  // they are instead of converting them into a whole-paragraph rebuild (the
  // fold-seeded styles of those edits are not a change either; the eye state
  // the fold seeded is not one — only a toggle past it is)
  if (
    d.foldBase !== undefined &&
    !widthChanged &&
    d.value === d.foldBase &&
    d.size === undefined &&
    d.color === undefined &&
    d.font === undefined &&
    d.bold === undefined &&
    d.italic === undefined &&
    !!d.reveal === !!d.foldReveal &&
    colorRunsEqual(
      draftStyles ? colorsToRuns(draftStyles) : [],
      d.foldStyles ? colorsToRuns(d.foldStyles) : [],
    )
  )
    return null
  // The eye toggle is a change in itself: reveal is the invisible -> visible edit,
  // and comparing it away would swallow a pure reveal (fresh draft or reopened)
  if (
    !widthChanged &&
    cmpValue === prevValue &&
    d.size === prevSize &&
    d.color === prevColor &&
    d.font === prevFont &&
    d.bold === prevBold &&
    d.italic === prevItalic &&
    !!d.reveal === !!existing?.input.reveal &&
    colorRunsEqual(cmpRuns, prevRuns)
  )
    return null
  const dropFolded = (list: LocalTextEdit[]) =>
    d.foldedIds && d.foldedIds.length > 0 ? list.filter((e) => !d.foldedIds!.includes(e.id)) : list
  // A pure move reopened and closed untouched must stay a pure move: its stored
  // newText keeps the document's own line breaks (which a DOM re-wrap would not
  // reproduce), and "unchanged text" must not read as "revert" below — that
  // would silently delete the pending move
  if (
    existing?.input.translate &&
    !widthChanged &&
    d.value === d.oldText &&
    d.size === undefined &&
    d.color === undefined &&
    d.font === undefined &&
    d.bold === undefined &&
    d.italic === undefined &&
    keyRuns.length === 0
  ) {
    if (!!d.reveal === !!existing.input.reveal) return null
    // only the eye changed: the move stays as stored and takes the new eye state
    const { reveal: _was, ...moved } = existing.input
    const input = d.reveal ? { ...moved, reveal: true as const } : moved
    return dropFolded(edits).map((e) => (e.id === existing.id ? { ...e, input } : e))
  }
  if (
    d.value === d.oldText &&
    !resized &&
    // A moved box sized back to its own width keeps its move (rebuilt in place)
    !(widthChanged && existing?.moveBy) &&
    d.size === undefined &&
    d.color === undefined &&
    d.font === undefined &&
    d.bold === undefined &&
    d.italic === undefined &&
    !d.reveal &&
    keyRuns.length === 0
  ) {
    // Reverted back to the original — the pending edit(s) are moot. An active
    // reveal is itself a change: invisible -> visible is the edit.
    return dropFolded(edits.filter((e) => e.id !== d.editId))
  }
  if (overflowed) {
    if (!ctx.onOverflow) return 'overflow'
    // with the page's boxes not read yet nothing is known to sit below
    if (ctx.pageBlocks.has(d.origIdx)) ctx.onOverflow()
  }
  const input: TextEditInput = {
    pageIndex: d.origIdx,
    rect: d.rect,
    oldText: d.oldText,
    newText,
    fontSize: d.fontSize,
    newFontSize: d.size,
    newColor: d.color === undefined ? undefined : hexTo255(d.color),
    styleRuns,
    newFont: d.font,
    newBold: d.bold,
    newItalic: d.italic,
    ...(d.reveal ? { reveal: true } : {}),
    origin,
    lineLeading,
    lineXOffsets,
    ...(lineBaselines ? { lineBaselines } : {}),
    align: d.block && d.block.align !== 'left' ? d.block.align : undefined,
    blockSource: d.block ? d.value : undefined,
  }
  const baseLooks = commitLooks(d, newText, ctx.faces)
  return d.editId
    ? dropFolded(edits).map((e) =>
        e.id === d.editId
          ? {
              ...withoutBoxWidth(e),
              baseLooks,
              input,
              cover: d.cover ?? e.cover,
              baseInk: d.seedInk ?? e.baseInk,
              baseFont: d.seedFont ?? e.baseFont,
              paper: d.paper ?? e.paper,
              invisible: d.invisible ?? e.invisible,
              ...(resized ? { boxWidth: d.block!.widthPt } : {}),
            }
          : e,
      )
    : [
        ...edits,
        {
          id: ctx.newId(),
          input,
          cover: d.cover,
          baseInk: d.seedInk,
          baseFont: d.seedFont,
          ...(baseLooks ? { baseLooks } : {}),
          paper: d.paper,
          invisible: d.invisible,
          ...(resized ? { boxWidth: d.block!.widthPt } : {}),
        },
      ]
}

export const draftOwnedEditIds = (
  d: Pick<TextDraft, 'editId' | 'foldedIds'> | null,
): ReadonlySet<string> =>
  new Set(d ? [d.editId, ...(d.foldedIds ?? [])].filter((id) => id !== undefined) : [])

export const previewsTextEdit = (
  te: LocalTextEdit,
  pageIndex: number,
  draftOwned: ReadonlySet<string>,
): boolean => te.input.pageIndex === pageIndex && !draftOwned.has(te.id)

/** Seed a fresh draft's colors from the open probe's report of what the document
    already draws: the run's base ink (display-only) plus earlier saved selection
    colors. Selection colors only while the draft is pristine — the runs are offsets
    into oldText, and once typing starts they no longer align (the engine-side
    rebuild still preserves the colors on save). */
/** A draft whose text the page view could not fully read (glyphs as U+0000, or
    dropped) takes the engine's reading of the run before anything is typed, so the
    editor shows "Tax (0% on $5.00)" rather than blanks and the edit then matches its
    run exactly. Selection styles pin the draft's char positions: with those, only a
    same-length repair (blanks filled) applies. */
export const repairDraftFromEngine = (d: TextDraft, v: TextEditValidation): TextDraft => {
  if (v.engineText === undefined) return d
  if (d.value !== (d.foldBase ?? d.oldText)) return d
  const fixed = repairUnread(d.oldText, v.engineText)
  if (!fixed || fixed === d.oldText) return d
  if (d.charStyles && fixed.length !== d.oldText.length) return d
  return {
    ...d,
    oldText: fixed,
    value: fixed,
    ...(d.foldBase !== undefined ? { foldBase: fixed } : {}),
    // The display looks follow the chars put back (each takes its neighbour's)
    ...(d.seedLooks ? { seedLooks: spliceSeedLooks(d.value, d.seedLooks, fixed) } : {}),
  }
}

export const seedDraftColors = (d: TextDraft, v: TextEditValidation): TextDraft => {
  let next = d
  // Ink indistinguishable from the box behind it would vanish; keep default ink then
  if (v.baseColor && !next.color && !next.seedInk) {
    const paper = next.paper ? hexTo255(next.paper) : ([255, 255, 255] as const)
    if (Math.abs(luminance(v.baseColor) - luminance(paper)) > 0.15)
      next = { ...next, seedInk: rgb255ToHex(v.baseColor) }
  }
  if (!v.colorRuns || v.colorRuns.length === 0) return next
  if (next.charStyles || next.seedStyleRuns || next.value !== next.oldText) return next
  const keyRuns = v.colorRuns.map((r) => ({
    start: r.start,
    end: r.end,
    color: encodeStyle({ color: rgb255ToHex(r.color) }),
  }))
  return {
    ...next,
    charStyles: runsToColors(next.oldText.length, keyRuns),
    seedStyleRuns: keyRuns,
  }
}
