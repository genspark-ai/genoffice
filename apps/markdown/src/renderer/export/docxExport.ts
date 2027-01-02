import type { JSONContent } from '@tiptap/core'
import {
  BLANK_BULLET_NUM_ID,
  NEW_PICTURE_TOKEN_PREFIX,
  TABLE_HEADER_FILL,
  buildBlankDocx,
  generateTableModelXml,
  inlinePictureDrawingXml,
  latexToOmml,
  mathParagraphXml,
  parseDocx,
  saveDocx,
  setPictureHyperlink,
} from '@genoffice/docx-engine'
import type {
  GeneratedBlock,
  NewImage,
  ParaFormat,
  Run,
  SaveBlock,
  SaveOptions,
  TableCell,
  TableModel,
  TableParagraph,
} from '@genoffice/docx-engine'
import { diagramLanguage } from '../editor/diagrams'
import type { DiagramLanguage } from '../editor/diagrams'

/**
 * Resolve an authored image src to embeddable bytes; null → fall back to alt text.
 * `displayWidthPx` is the widest the document shows it when that is authored.
 */
export type ImageLoader = (src: string, displayWidthPx?: number) => Promise<NewImage | null>

/** Rasterize a diagram code block; null → the source is exported as code */
export type DiagramRenderer = (
  source: string,
  language: DiagramLanguage,
) => Promise<NewImage | null>

/** widest image that fits the A4 text column */
export const DOCX_MAX_IMAGE_PX = 620

export interface DocxMapping {
  blocks: SaveBlock[]
  options: SaveOptions
}

const MAX_LIST_LEVEL = 4
const INDENT_STEP = 360
const TWIPS_PER_PX = 15
/** text indent of one list level in the blank template's numbering */
const LIST_LEVEL_INDENT = 720
/** left and right cell margins a picture has to fit between */
const CELL_PADDING_PX = 16
const MIN_FIT_WIDTH_PX = 48
/** decimal abstractNum of the blank template (numbering.xml: 0 = bullet, 1 = decimal) */
const DECIMAL_ABSTRACT_NUM_ID = '1'
const CODE_FONT = 'Consolas'
const CODE_FILL = 'F2F3F5'

// ── inline content → Run[] ──

function fitWidthPx(indentTwips = 0): number {
  return Math.max(MIN_FIT_WIDTH_PX, DOCX_MAX_IMAGE_PX - Math.round(indentTwips / TWIPS_PER_PX))
}

/** The size the editor shows: an authored width/height wins, the column caps it */
function pictureSize(
  image: NewImage,
  attrs: JSONContent['attrs'],
  maxWidthPx: number,
): { widthPx: number; heightPx: number } {
  const ratio = image.heightPx / image.widthPx
  const authoredWidth = Number(attrs?.width)
  const authoredHeight = Number(attrs?.height)
  let width = image.widthPx
  let height = image.heightPx
  if (authoredWidth > 0) {
    width = authoredWidth
    height = authoredHeight > 0 ? authoredHeight : authoredWidth * ratio
  } else if (authoredHeight > 0) {
    height = authoredHeight
    width = authoredHeight / ratio
  }
  if (width > maxWidthPx) {
    height = (height * maxWidthPx) / width
    width = maxWidthPx
  }
  return { widthPx: Math.max(1, Math.round(width)), heightPx: Math.max(1, Math.round(height)) }
}

function altTextRun(image: JSONContent): Run {
  const alt = String(image.attrs?.alt ?? '') || String(image.attrs?.src ?? '')
  return { text: `[${alt}]`, italic: true, color: '888888' }
}

/** A picture stays in its run, so it keeps its place in a line, a list item or a table cell */
function pictureRun(ctx: WalkContext, node: JSONContent, maxWidthPx: number): Run {
  const image = ctx.pictures.get(String(node.attrs?.src ?? ''))
  if (!image) return altTextRun(node)
  const token = `${NEW_PICTURE_TOKEN_PREFIX}${Object.keys(ctx.newPictures).length + 1}`
  ctx.newPictures[token] = { base64: image.base64, mime: image.mime }
  let xml = inlinePictureDrawingXml({
    rId: token,
    docPrId: token,
    ...pictureSize(image, node.attrs, maxWidthPx),
    altText: String(node.attrs?.alt ?? '') || undefined,
  })
  const link = node.marks?.find((mark) => mark.type === 'link')
  if (typeof link?.attrs?.href === 'string')
    xml = setPictureHyperlink(xml, { href: link.attrs.href })
  return { text: '', image: { dataUrl: '', xml } }
}

function mathRun(latex: string): Run {
  try {
    return { text: latex, math: { omml: `<m:oMath>${latexToOmml(latex)}</m:oMath>` } }
  } catch {
    // LaTeX outside the OMML converter's subset: keep the source visible
    return { text: `$${latex}$`, font: CODE_FONT }
  }
}

function runsFromInline(
  ctx: WalkContext,
  content: JSONContent[] | undefined,
  maxWidthPx = fitWidthPx(),
): Run[] {
  const runs: Run[] = []
  for (const child of content ?? []) {
    if (child.type === 'hardBreak') {
      runs.push({ text: '\n' })
      continue
    }
    if (child.type === 'inlineMath') {
      const latex = String(child.attrs?.latex ?? '')
      if (latex) runs.push(mathRun(latex))
      continue
    }
    if (child.type === 'image') {
      runs.push(pictureRun(ctx, child, maxWidthPx))
      continue
    }
    if (child.type === 'footnoteReference') {
      runs.push({ text: `[^${String(child.attrs?.label ?? '')}]` })
      continue
    }
    if (child.type !== 'text' || !child.text) continue
    const run: Run = { text: child.text }
    for (const mark of child.marks ?? []) {
      if (mark.type === 'bold') run.bold = true
      else if (mark.type === 'italic') run.italic = true
      else if (mark.type === 'strike') run.strike = true
      else if (mark.type === 'code') run.font = CODE_FONT
      else if (mark.type === 'link' && typeof mark.attrs?.href === 'string') {
        run.link = { href: mark.attrs.href }
      }
    }
    runs.push(run)
  }
  return runs
}

function plainText(node: JSONContent): string {
  if (node.type === 'text') return node.text ?? ''
  return (node.content ?? []).map(plainText).join('')
}

// ── right-to-left text ──

const RTL_LETTER =
  /[\p{Script=Hebrew}\p{Script=Arabic}\p{Script=Syriac}\p{Script=Thaana}\p{Script=Nko}\p{Script=Samaritan}\p{Script=Mandaic}]/u

/** The first letter decides, as it does for a paragraph without a direction in Docs */
function startsRtl(node: JSONContent, withoutLetters = false): boolean {
  const letter = /\p{L}/u.exec(plainText(node))?.[0]
  return letter === undefined ? withoutLetters : RTL_LETTER.test(letter)
}

const OPENER: Record<string, string> = { ')': '(', ']': '[', '}': '{' }

/** Closing bracket to its opening one, and the opening ones of pairs with right-to-left letters */
function bracketPairs(text: string): { opener: Map<number, number>; rtl: Set<number> } {
  const opener = new Map<number, number>()
  const rtl = new Set<number>()
  let open: Array<{ char: string; index: number; rtl: boolean }> = []
  for (const { 0: char, index } of text.matchAll(/[\p{L}()[\]{}]/gu)) {
    if (RTL_LETTER.test(char)) open.forEach((bracket) => (bracket.rtl = true))
    else if ('([{'.includes(char)) open.push({ char, index, rtl: false })
    else if (char in OPENER) {
      const at = open.map((bracket) => bracket.char).lastIndexOf(OPENER[char])
      if (at < 0) continue
      opener.set(index, open[at].index)
      if (open[at].rtl) rtl.add(open[at].index)
      open = open.slice(0, at)
    }
  }
  return { opener, rtl }
}

/**
 * Start and end of each left-to-right phrase: its first letter to its last letter, digit
 * or the bracket that closes one inside it. Other pairs of brackets end it.
 */
function ltrPhrases(text: string): Array<[number, number]> {
  const pairs = bracketPairs(text)
  const phrases: Array<[number, number]> = []
  let open: [number, number] | null = null
  for (const { 0: char, index } of text.matchAll(/[\p{L}\p{Nd}()[\]{}]/gu)) {
    const end = index + char.length
    if (RTL_LETTER.test(char) || pairs.rtl.has(index)) open = null
    else if (/[\p{L}\p{Nd}]/u.test(char)) {
      if (open) open[1] = end
      else if (/\p{L}/u.test(char)) phrases.push((open = [index, end]))
    } else if (open && pairs.opener.has(index)) {
      if (pairs.opener.get(index)! >= open[0]) open[1] = end
      else open = null
    }
  }
  return phrases
}

/**
 * Word lays out a run without w:rtl as left-to-right even in a w:bidi paragraph, which
 * moves its punctuation to the wrong side: mark everything but the left-to-right phrases.
 */
function rtlRuns(runs: Run[]): Run[] {
  const phrases = ltrPhrases(runs.map((run) => run.text).join(''))
  let start = 0
  return runs.flatMap((run) => {
    const from = start
    const to = (start += run.text.length)
    if (!run.text || run.math || run.font === CODE_FONT) return [run]
    const pieces: Run[] = []
    const push = (a: number, b: number, rtl: boolean) => {
      if (a < b)
        pieces.push({ ...run, text: run.text.slice(a - from, b - from), ...(rtl && { rtl }) })
    }
    let at = from
    for (const [a, b] of phrases) {
      if (b <= from || a >= to) continue
      push(at, a, true)
      push(Math.max(a, from), (at = Math.min(b, to)), false)
    }
    push(at, to, true)
    return pieces
  })
}

// ── mapping walker ──

interface WalkContext {
  blocks: SaveBlock[]
  restartNums: NonNullable<NonNullable<SaveOptions['numbering']>['restartNums']>
  nextOrderedNumId: number
  renderDiagram?: DiagramRenderer
  /** every picture of the document by authored src, loaded before the walk; null = alt text */
  pictures: Map<string, NewImage | null>
  newPictures: NonNullable<SaveOptions['newPictures']>
  pendingDiagrams: Array<{ index: number; source: string; language: DiagramLanguage }>
}

function mergeFormat(base: ParaFormat | undefined, extra: ParaFormat): ParaFormat {
  return { ...base, ...extra, indentLeft: (base?.indentLeft ?? 0) + (extra.indentLeft ?? 0) }
}

function pushParagraph(ctx: WalkContext, block: GeneratedBlock): void {
  ctx.blocks.push({ kind: 'generated', block })
}

/** A paragraph of the document's own text, in the direction `source` is written in */
function pushText(
  ctx: WalkContext,
  source: JSONContent,
  block: GeneratedBlock,
  withoutLetters = false,
): void {
  if (!startsRtl(source, withoutLetters)) return pushParagraph(ctx, block)
  const format: ParaFormat = { ...block.format, bidi: true }
  // the bar of a quote stands where its lines start
  if (format.borders === 'l') format.borders = 'r'
  pushParagraph(ctx, { ...block, runs: rtlRuns(block.runs ?? []), format })
}

function walkList(
  ctx: WalkContext,
  node: JSONContent,
  kind: 'bullet' | 'ordered',
  ilvl: number,
  numId: string,
  base?: ParaFormat,
): void {
  // an item of numbers lines up with the rest of its list
  const rtl = startsRtl(node)
  for (const item of node.content ?? []) {
    if (item.type !== 'listItem' && item.type !== 'taskItem') continue
    let firstPara = true
    for (const child of item.content ?? []) {
      if (child.type === 'paragraph') {
        const runs = runsFromInline(
          ctx,
          child.content,
          fitWidthPx((base?.indentLeft ?? 0) + LIST_LEVEL_INDENT * (ilvl + 1)),
        )
        if (item.type === 'taskItem') {
          runs.unshift({ text: item.attrs?.checked ? '☑ ' : '☐ ' })
        }
        if (firstPara && item.type !== 'taskItem') {
          const list = { kind, numId, ilvl: Math.min(ilvl, MAX_LIST_LEVEL) }
          pushText(ctx, child, { type: 'listItem', list, runs, format: base }, rtl)
        } else {
          // task items and continuation paragraphs indent under the marker
          const format = mergeFormat(base, { indentLeft: INDENT_STEP * (ilvl + 1) })
          pushText(ctx, child, { type: 'paragraph', runs, format }, rtl)
        }
        firstPara = false
      } else if (child.type === 'bulletList' || child.type === 'taskList') {
        walkList(ctx, child, 'bullet', ilvl + 1, BLANK_BULLET_NUM_ID, base)
      } else if (child.type === 'orderedList') {
        walkList(ctx, child, 'ordered', ilvl + 1, allocOrderedNumId(ctx, child, ilvl + 1), base)
      } else {
        walkBlock(ctx, child, mergeFormat(base, { indentLeft: INDENT_STEP * (ilvl + 1) }))
      }
    }
  }
}

function allocOrderedNumId(ctx: WalkContext, list: JSONContent, ilvl: number): string {
  const start = Number(list.attrs?.start ?? 1)
  const numId = String(ctx.nextOrderedNumId++)
  ctx.restartNums.push({
    numId,
    abstractNumId: DECIMAL_ABSTRACT_NUM_ID,
    startOverrides: { 0: 1, 1: 1, 2: 1, 3: 1, 4: 1, [Math.min(ilvl, MAX_LIST_LEVEL)]: start },
  })
  return numId
}

function tableParagraphs(
  ctx: WalkContext,
  cell: JSONContent,
  maxWidthPx: number,
  rtlTable: boolean,
): TableParagraph[] {
  const paras: TableParagraph[] = []
  const align: TableParagraph['align'] = cell.attrs?.align ?? undefined
  for (const child of cell.content ?? []) {
    if (child.type === 'paragraph') {
      const runs = runsFromInline(ctx, child.content, maxWidthPx)
      // a cell of numbers lines up with the rest of its column
      const bidi = startsRtl(child, rtlTable)
      paras.push(bidi ? { runs: rtlRuns(runs), align, bidi } : { runs, align })
    }
  }
  return paras.length > 0 ? paras : [{ runs: [] }]
}

const isCell = (node: JSONContent) => node.type === 'tableCell' || node.type === 'tableHeader'

function columnCount(table: JSONContent): number {
  let columns = 1
  for (const row of table.content ?? []) {
    let span = 0
    for (const cell of row.content ?? []) {
      if (isCell(cell)) span += Math.max(1, Number(cell.attrs?.colspan) || 1)
    }
    columns = Math.max(columns, span)
  }
  return columns
}

function mapTable(ctx: WalkContext, node: JSONContent): TableModel {
  const rows: TableCell[][] = []
  const rtl = startsRtl(node)
  // the generated table splits the text column evenly
  const columnPx = DOCX_MAX_IMAGE_PX / columnCount(node)
  for (const row of node.content ?? []) {
    if (row.type !== 'tableRow') continue
    const cells: TableCell[] = []
    for (const cell of row.content ?? []) {
      if (!isCell(cell)) continue
      const isHeader = cell.type === 'tableHeader'
      const span = Math.max(1, Number(cell.attrs?.colspan) || 1)
      const rich = tableParagraphs(
        ctx,
        cell,
        Math.max(MIN_FIT_WIDTH_PX, Math.floor(columnPx * span) - CELL_PADDING_PX),
        rtl,
      )
      cells.push({
        paras: rich.map((p) => p.runs.map((r) => r.text).join('')),
        richParas: rich,
        ...(Number(cell.attrs?.colspan) > 1 ? { colSpan: Number(cell.attrs?.colspan) } : {}),
        ...(isHeader ? { bold: true, fill: TABLE_HEADER_FILL } : {}),
      })
    }
    if (cells.length > 0) rows.push(cells)
  }
  return { rows, ...(rtl ? { bidiVisual: true } : {}) }
}

function walkBlock(ctx: WalkContext, node: JSONContent, base?: ParaFormat): void {
  switch (node.type) {
    case 'paragraph':
      pushText(ctx, node, {
        type: 'paragraph',
        runs: runsFromInline(ctx, node.content, fitWidthPx(base?.indentLeft)),
        format: base,
      })
      break
    case 'heading': {
      const level = Math.min(Math.max(Number(node.attrs?.level) || 1, 1), 6) as number
      pushText(ctx, node, {
        type: 'heading',
        level,
        runs: runsFromInline(ctx, node.content, fitWidthPx(base?.indentLeft)),
        format: base,
      })
      break
    }
    case 'bulletList':
      walkList(ctx, node, 'bullet', 0, BLANK_BULLET_NUM_ID, base)
      break
    case 'orderedList':
      walkList(ctx, node, 'ordered', 0, allocOrderedNumId(ctx, node, 0), base)
      break
    case 'taskList':
      walkList(ctx, node, 'bullet', 0, BLANK_BULLET_NUM_ID, base)
      break
    case 'blockquote':
      for (const child of node.content ?? []) {
        walkBlock(ctx, child, mergeFormat(base, { indentLeft: INDENT_STEP, borders: 'l' }))
      }
      break
    case 'codeBlock': {
      const source = plainText(node)
      const code: GeneratedBlock = {
        type: 'paragraph',
        runs: [{ text: source, font: CODE_FONT, sizeHalfPoints: 19 }],
        format: mergeFormat(base, { shadingFill: CODE_FILL }),
      }
      const language = diagramLanguage(node.attrs?.language)
      if (language && ctx.renderDiagram && source.trim()) {
        ctx.pendingDiagrams.push({ index: ctx.blocks.length, source, language })
      }
      pushParagraph(ctx, code)
      break
    }
    case 'horizontalRule':
      pushParagraph(ctx, {
        type: 'paragraph',
        runs: [],
        format: mergeFormat(base, { borders: 'b' }),
      })
      break
    case 'table':
      ctx.blocks.push({ kind: 'xml', xml: generateTableModelXml(mapTable(ctx, node)) })
      break
    case 'blockMath': {
      const latex = String(node.attrs?.latex ?? '')
      try {
        ctx.blocks.push({ kind: 'xml', xml: mathParagraphXml(latexToOmml(latex)) })
      } catch {
        // LaTeX outside the OMML converter's subset: keep the source visible
        pushParagraph(ctx, {
          type: 'paragraph',
          runs: [{ text: `$$${latex}$$`, font: CODE_FONT }],
          format: base,
        })
      }
      break
    }
    case 'footnoteDefinition': {
      // docx has its own footnote model; until it is mapped, the note stays a
      // visible paragraph in the label's own `[^label]: ` form
      const label = String(node.attrs?.label ?? '')
      const runs: Run[] = [{ text: `[^${label}]: ` }]
      let first = true
      for (const child of node.content ?? []) {
        if (!first) runs.push({ text: ' ' })
        first = false
        runs.push(
          ...runsFromInline(ctx, child.content, fitWidthPx((base?.indentLeft ?? 0) + INDENT_STEP)),
        )
      }
      pushText(ctx, node, {
        type: 'paragraph',
        runs,
        format: mergeFormat(base, { indentLeft: INDENT_STEP }),
      })
      break
    }
    default: {
      // unknown block: keep its text so nothing silently disappears
      const text = plainText(node)
      if (text.trim()) pushText(ctx, node, { type: 'paragraph', runs: [{ text }], format: base })
    }
  }
}

/** Each picture source with the widest authored display width among its uses (0 = none) */
function collectPictureSources(node: JSONContent, sources: Map<string, number>): void {
  if (node.type === 'image') {
    const src = String(node.attrs?.src ?? '')
    const width = Number(node.attrs?.width)
    // a height alone scales the width by a ratio only the loaded picture knows
    const authored = width > 0 ? width : Number(node.attrs?.height) > 0 ? DOCX_MAX_IMAGE_PX : 0
    sources.set(src, Math.max(sources.get(src) ?? 0, Math.min(authored, DOCX_MAX_IMAGE_PX)))
  }
  for (const child of node.content ?? []) collectPictureSources(child, sources)
}

/** Map a ProseMirror document to docx-engine SaveBlocks (pure except image loading) */
export async function mapDocToSaveBlocks(
  doc: JSONContent,
  loadImage: ImageLoader,
  renderDiagram?: DiagramRenderer,
): Promise<DocxMapping> {
  const sources = new Map<string, number>()
  collectPictureSources(doc, sources)
  const pictures = new Map<string, NewImage | null>()
  for (const [src, displayWidthPx] of sources) {
    pictures.set(src, await loadImage(src, displayWidthPx || undefined).catch(() => null))
  }

  const ctx: WalkContext = {
    blocks: [],
    restartNums: [],
    nextOrderedNumId: 100,
    renderDiagram,
    pictures,
    newPictures: {},
    pendingDiagrams: [],
  }
  for (const node of doc.content ?? []) walkBlock(ctx, node)

  for (const pending of ctx.pendingDiagrams) {
    const image = await ctx.renderDiagram!(pending.source, pending.language).catch(() => null)
    if (image) ctx.blocks[pending.index] = { kind: 'image', image }
  }

  const options: SaveOptions = {
    ...(ctx.restartNums.length > 0 ? { numbering: { restartNums: ctx.restartNums } } : {}),
    ...(Object.keys(ctx.newPictures).length > 0 ? { newPictures: ctx.newPictures } : {}),
  }
  return { blocks: ctx.blocks, options }
}

/** md document (PM JSON) → brand-new .docx bytes, fully local */
export async function exportDocxBytes(
  doc: JSONContent,
  loadImage: ImageLoader,
  renderDiagram?: DiagramRenderer,
  blankOptions?: { omitGeneratorFields?: boolean },
): Promise<Uint8Array> {
  const mapping = await mapDocToSaveBlocks(doc, loadImage, renderDiagram)
  const parsed = await parseDocx(await buildBlankDocx(blankOptions))
  return saveDocx(parsed, mapping.blocks, mapping.options)
}
