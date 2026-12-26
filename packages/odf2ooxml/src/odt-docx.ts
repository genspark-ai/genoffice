/**
 * .odt → .docx import filter (Tier 1). The ODF body is walked into
 * docx-engine SaveBlocks and rebuilt as a fresh .docx — the same
 * buildBlankDocx → parseDocx → saveDocx assembly pdf2docx uses, so the output
 * is an ordinary editable Word file, not a byte-preserving edit (ODF has no
 * editable representation here at all).
 *
 * Scope of the first cut, chosen by the same "prove it or drop it" rule the
 * .ods formula translator follows: headings, paragraphs, character formatting,
 * hyperlinks, lists, simple tables (with spans and fills), inline and framed
 * images, and the page geometry. Footnotes, comments, shapes, and unrecognized
 * blocks are counted into `dropped` instead of guessed at.
 */

import {
  buildBlankDocx,
  generateParagraphXml,
  parseDocx,
  saveDocx,
  type CustomNumberingLevel,
  PAGE_MARK,
  type GeneratedBlock,
  type HeaderFooter,
  type NewImage,
  type ParaFormat,
  type Run,
  type SaveBlock,
  type SectionSettings,
} from '../../docx-engine/src/index'
import { intrinsicImageSize } from './images'
import { OdfConvertError, childElements, loadOdfPackage, odfBody, type OdfPackage } from './odf'
import { OdfStyles, type CellBorder, type CellSide } from './styles'
import {
  Drops,
  firstDescendant,
  imageRefOfFrame,
  runsFromParagraph,
  type InlineImageRef,
  type NeutralRun,
  type WalkContext,
} from './text'
import { emuToTwips, sniffImageMime } from './units'
import { XNode, attr, firstChild, nodeChildren, nodeName } from './xml'

// The error class lives with the package loader, which both converters reach
// for; re-exported here so the public entry point is unchanged.
export { OdfConvertError }

export interface OdtToDocxResult {
  docx: Uint8Array
  blocks: number
  /** constructs the filter could not represent, with how often each occurred */
  dropped: Array<{ what: string; count: number }>
}

type Draft =
  | { kind: 'generated'; block: GeneratedBlock }
  | { kind: 'xml'; xml: string }
  | { kind: 'image'; ref: InlineImageRef }

interface ListFrame {
  /** w:numId values are integers in OOXML; keep them clear of template ids */
  numId: string
  styleName?: string
  /** deepest 1-based level any item used */
  maxDepth: number
  /** depth -> value an item's `text:start-value` restarts the sequence at */
  starts?: Map<number, number>
}

interface BlockContext {
  list: ListFrame | null
  continuation?: boolean
  /** 1-based depth inside the current list (0 outside one) */
  depth: number
}

const HEADING_MAX = 6

export async function convertOdtToDocx(odt: Uint8Array): Promise<OdtToDocxResult> {
  const pack = await loadOdfPackage(odt)
  if (!pack) throw new OdfConvertError('unreadable')
  const body = odfBody(pack, 'office:text')
  if (!body) throw new OdfConvertError('not-a-text-document')

  const styles = new OdfStyles(pack.contentRoots, pack.stylesRoots)
  const drops = new Drops()
  const ctx: WalkContext = {
    styles,
    families: ['text'],
    drops,
    images: [],
    repeatBudget: { slots: MAX_DOCUMENT_REPEAT_SLOTS },
  }
  const drafts: Draft[] = []
  const listFrames: ListFrame[] = []
  /** top-level lists by xml:id, and the last one of each list style, for
   *  lists that continue an earlier one */
  const listsById = new Map<string, ListFrame>()
  const lastListByStyle = new Map<string, ListFrame>()
  let listCounter = 0

  const walkElements = (nodes: XNode[], context: BlockContext): void => {
    for (const element of elements(nodes)) {
      switch (element.name) {
        case 'text:h':
          emitParagraph(element.node, ctx, drafts, context, {
            type: 'heading',
            level: clampHeadingLevel(attr(element.node, 'text:outline-level')),
          })
          break
        case 'text:p':
          emitParagraph(element.node, ctx, drafts, context, { type: 'paragraph' })
          break
        case 'text:list':
          walkList(element.node, null, 0, context)
          break
        case 'table:table':
          drafts.push(tableDraft(element.node, ctx))
          break
        case 'text:section':
          if (attr(element.node, 'text:display') !== 'none') {
            walkElements(nodeChildren(element.node), context)
          }
          break
        case 'text:table-of-content':
        case 'text:illustration-index':
        case 'text:table-index':
        case 'text:object-index':
        case 'text:user-index':
        case 'text:alphabetical-index': {
          const indexBody = firstChild(element.node, 'text:index-body')
          if (indexBody) walkElements(nodeChildren(indexBody), context)
          else drops.add('stale-indexes')
          break
        }
        case 'text:sequence-decls':
        case 'text:soft-page-break':
          break
        case 'draw:frame':
          emitFrame(element.node, context)
          break
        case 'draw:rect':
        case 'draw:line':
        case 'draw:circle':
        case 'draw:ellipse':
        case 'draw:custom-shape':
        case 'draw:connector':
        case 'draw:control':
        case 'draw:object':
        case 'math:math':
          drops.add('shapes')
          break
        default:
          drops.add('unhandled-blocks')
          break
      }
    }
  }

  // -- lists ----------------------------------------------------------------

  function walkList(
    list: XNode,
    parent: ListFrame | null,
    parentDepth: number,
    context: BlockContext,
  ): void {
    const depth = parent ? parentDepth + 1 : 1
    // A nested list counts on its parent's numbering definition, which is what
    // makes the levels of one multilevel list share a sequence. An item's
    // `text:start-value` asks for a sequence of its own, so it cannot ride on
    // that definition: two sibling sub-lists starting at 3 and 7 would both
    // write into the same level, and only the last value would survive. Each
    // restart gets a fresh definition instead.
    const freshFrame = (start: number | null): ListFrame => {
      const created: ListFrame = {
        numId: String(5000 + ++listCounter),
        styleName: parent ? parent.styleName : attr(list, 'text:style-name'),
        maxDepth: 0,
        ...(start !== null ? { starts: new Map([[depth, start]]) } : {}),
      }
      listFrames.push(created)
      return created
    }
    const firstStart = firstItemStart(list)
    // a top-level list that continues another (`text:continue-list` names its
    // xml:id, `text:continue-numbering` the last list of the same style) keeps
    // counting on that list's definition instead of restarting at 1
    const continued =
      parent || firstStart !== null
        ? undefined
        : (listsById.get(attr(list, 'text:continue-list') ?? '') ??
          (attr(list, 'text:continue-numbering') === 'true'
            ? lastListByStyle.get(attr(list, 'text:style-name') ?? '')
            : undefined))
    let frame: ListFrame =
      continued ?? (parent && firstStart === null ? parent : freshFrame(firstStart))
    if (!parent) {
      const id = attr(list, 'xml:id')
      if (id) listsById.set(id, frame)
      const style = attr(list, 'text:style-name')
      if (style) lastListByStyle.set(style, frame)
    }
    let seenItem = false
    for (const { name, node } of childElements(list)) {
      if (name === 'text:list-item') {
        const start = itemStart(node)
        // the first item's value already shaped the frame above
        if (start !== null && seenItem) frame = freshFrame(start)
        seenItem = true
        frame.maxDepth = Math.max(frame.maxDepth, depth)
        let firstParagraph = true
        for (const inner of childElements(node)) {
          if (inner.name === 'text:p') {
            emitParagraph(
              inner.node,
              ctx,
              drafts,
              { list: frame, depth, continuation: !firstParagraph },
              { type: 'paragraph' },
            )
            firstParagraph = false
          } else if (inner.name === 'text:h') {
            emitParagraph(
              inner.node,
              ctx,
              drafts,
              { list: frame, depth, continuation: !firstParagraph },
              {
                type: 'heading',
                level: clampHeadingLevel(attr(inner.node, 'text:outline-level')),
              },
            )
            firstParagraph = false
          } else if (inner.name === 'text:list') {
            walkList(inner.node, frame, depth, context)
          } else if (inner.name === 'table:table') {
            drafts.push(tableDraft(inner.node, ctx))
          } else if (inner.name === 'draw:frame') {
            emitFrame(inner.node, context)
          }
        }
      } else if (name === 'text:list-header') {
        // an untitled lead-in paragraph: keep the text without a marker
        for (const inner of childElements(node)) {
          if (inner.name === 'text:p') {
            emitParagraph(inner.node, ctx, drafts, { list: null, depth }, { type: 'paragraph' })
          } else if (inner.name === 'text:h') {
            emitParagraph(
              inner.node,
              ctx,
              drafts,
              { list: null, depth },
              {
                type: 'heading',
                level: clampHeadingLevel(attr(inner.node, 'text:outline-level')),
              },
            )
          }
        }
      }
    }
  }

  // -- frames at block level --------------------------------------------------

  function emitFrame(frame: XNode, context: BlockContext): void {
    const textBox = firstDescendant(frame, 'draw:text-box')
    if (textBox) {
      // a floating text frame flattens into the flow: the text survives, the
      // box geometry does not
      drops.add('textboxes-flattened')
      walkElements(nodeChildren(textBox), context)
      return
    }
    const ref = imageRefOfFrame(frame)
    if (ref) {
      drafts.push({ kind: 'image', ref })
      return
    }
    drops.add('shapes')
  }

  // -- paragraphs -------------------------------------------------------------

  function emitParagraph(
    node: XNode,
    walkCtx: WalkContext,
    out: Draft[],
    blockContext: BlockContext,
    base: { type: 'paragraph' | 'heading'; level?: number },
  ): void {
    const imagesBefore = walkCtx.images.length
    const runs = runsFromParagraph(node, walkCtx)
    const inlineImages = walkCtx.images.slice(imagesBefore)
    // these belong to this paragraph alone; leaving them behind would have the
    // next table cell report them as its own dropped images
    walkCtx.images.length = imagesBefore
    const block: GeneratedBlock = { type: base.type, runs: runs.map((run) => toDocxRun(run, true)) }
    if (base.type === 'heading') block.level = base.level
    const format = paraFormat(walkCtx.styles, attr(node, 'text:style-name'))
    if (format) block.format = format
    if (blockContext.list && blockContext.continuation) {
      const level = walkCtx.styles.listLevels(blockContext.list.styleName)?.get(blockContext.depth)
      block.format = {
        ...block.format,
        indentLeft: level?.indentLeftTw ?? 720 * blockContext.depth,
      }
    } else if (blockContext.list) {
      const frame = blockContext.list
      if (base.type === 'heading') block.type = 'heading'
      else block.type = 'listItem'
      // the List Paragraph style carries Word's contextual spacing; ODF has
      // none unless the paragraph asks, so its before/after spacing between
      // list items survives
      if (block.type === 'listItem') {
        const props = walkCtx.styles.paraProps(attr(node, 'text:style-name'), ['paragraph'])
        block.format = { ...block.format, contextualSpacing: props?.contextualSpacing === true }
      }
      block.list = {
        kind: listLevelKind(walkCtx.styles, frame, blockContext.depth),
        numId: frame.numId,
        ilvl: blockContext.depth - 1,
      }
    }
    out.push({ kind: 'generated', block })
    for (const ref of inlineImages) out.push({ kind: 'image', ref })
  }

  walkElements(nodeChildren(body), { list: null, depth: 0 })

  // -- assembly ---------------------------------------------------------------

  const numbering = numberingDefs(listFrames, ctx)
  const page = styles.pageSetup(pack.stylesRoots)
  const section: SectionSettings | undefined = page
    ? {
        pageWidth: page.widthTw,
        pageHeight: page.heightTw,
        orientation: page.widthTw >= page.heightTw ? 'landscape' : 'portrait',
        marginTop: page.marginTopTw,
        marginRight: page.marginRightTw,
        marginBottom: page.marginBottomTw,
        marginLeft: page.marginLeftTw,
        pageBorder: false,
        columns: 1,
      }
    : undefined

  const blocks: SaveBlock[] = []
  for (const draft of drafts) {
    if (draft.kind === 'generated') blocks.push({ kind: 'generated', block: draft.block })
    else if (draft.kind === 'xml') blocks.push({ kind: 'xml', xml: draft.xml })
    else {
      const image = await resolveImage(draft.ref, pack)
      if (image) blocks.push({ kind: 'image', image })
      else drops.add('images')
    }
  }
  // a document that ends on a table needs a paragraph after it (Word merges
  // two adjacent tables and swallows a trailing one into the sectPr otherwise)
  if (blocks.length > 0 && blocks[blocks.length - 1].kind === 'xml') {
    blocks.push({ kind: 'generated', block: { type: 'paragraph', runs: [] } })
  }

  // ODF's own defaults for what no style states: single spacing with no gap
  // between paragraphs (fo:line-height 100%, fo:margin-bottom 0), and the
  // default paragraph style's face and size; the blank template's Word
  // defaults (1.15 lines, 6pt after, Calibri 11) are not the source's
  const baseText = styles.textProps(undefined, ['paragraph'])
  const parsed = await parseDocx(
    await buildBlankDocx({
      plainHeadings: true,
      spacingDefault: { after: 0, line: 240 },
      // a document whose default paragraph style keeps no widow/orphan lines
      // leaves them free (ODF states fo:widows / fo:orphans when it wants them)
      widowControlDefault: styles.paraProps(undefined, ['paragraph'])?.widowControl ?? false,
      ...(baseText?.font
        ? {
            fontDefault: {
              name: baseText.font,
              halfPoints: Math.round((baseText.sizePt ?? 12) * 2),
            },
          }
        : {}),
    }),
  )
  const header = headerFooterPart(pack.stylesRoots, 'style:header', ctx)
  const footer = headerFooterPart(pack.stylesRoots, 'style:footer', ctx)
  const docx = await saveDocx(parsed, blocks, {
    ...(section ? { section } : {}),
    ...(numbering.length > 0 ? { numbering: { newDefs: numbering } } : {}),
    ...(header ? { header } : {}),
    ...(footer ? { footer } : {}),
  })
  return { docx, blocks: blocks.length, dropped: drops.list() }
}

/**
 * The running header or footer of the first master page (the page style the
 * body opens on) as the engine's default part: its paragraphs with their
 * styles' formatting, page number and count as live fields. Absent, hidden
 * (`style:display="false"`) or empty: none.
 */
function headerFooterPart(
  stylesRoots: XNode[] | null,
  partName: 'style:header' | 'style:footer',
  ctx: WalkContext,
): HeaderFooter | undefined {
  let master: XNode | null = null
  const find = (node: XNode): void => {
    if (master) return
    if (nodeName(node) === 'style:master-page') {
      master = node
      return
    }
    for (const child of nodeChildren(node)) find(child)
  }
  for (const root of stylesRoots ?? []) find(root)
  if (!master) return undefined
  const part = nodeChildren(master).find((child) => nodeName(child) === partName)
  if (!part || attr(part, 'style:display') === 'false') return undefined
  const fieldCtx: WalkContext = { ...ctx, pageFields: true }
  const paras = nodeChildren(part)
    .filter((child) => nodeName(child) === 'text:p' || nodeName(child) === 'text:h')
    .map((paragraph) => ({
      ...(paraFormat(ctx.styles, attr(paragraph, 'text:style-name')) ?? {}),
      runs: runsFromParagraph(paragraph, fieldCtx).map((run) => toDocxRun(run, false)),
    }))
  const text = paras.map((para) => para.runs.map((run) => run.text).join('')).join('\n')
  if (text.trim() === '') return undefined
  return {
    text,
    paras,
    ...(text.includes(PAGE_MARK) ? { pageNumber: true } : {}),
  }
}

// -- runs and formatting ----------------------------------------------------

/** element children of a node list, skipping text and comments — the array form of odf.ts's childElements */
function elements(nodes: XNode[]): Array<{ name: string; node: XNode }> {
  const out: Array<{ name: string; node: XNode }> = []
  for (const child of nodes) {
    const name = nodeName(child)
    if (name && name !== '#comment') out.push({ name, node: child })
  }
  return out
}

function clampHeadingLevel(text: string | undefined): number {
  const level = Number(text ?? '1')
  if (!Number.isInteger(level) || level < 1) return 1
  return Math.min(level, HEADING_MAX)
}

function paraFormat(styles: OdfStyles, styleName: string | undefined): ParaFormat | undefined {
  const props = styles.paraProps(styleName, ['paragraph'])
  if (!props) return undefined
  const out: ParaFormat = {}
  if (props.align) out.align = props.align
  if (props.spaceBeforeTw !== undefined) out.spaceBefore = props.spaceBeforeTw
  if (props.spaceAfterTw !== undefined) out.spaceAfter = props.spaceAfterTw
  if (props.lineSpacing !== undefined && props.lineSpacing > 0) out.lineSpacing = props.lineSpacing
  if (props.lineAtLeastTw !== undefined) {
    out.lineRule = 'atLeast'
    out.lineRawTwips = props.lineAtLeastTw
  } else if (props.lineExactTw !== undefined) {
    out.lineRule = 'exact'
    out.lineRawTwips = props.lineExactTw
  }
  if (props.indentLeftTw !== undefined) out.indentLeft = props.indentLeftTw
  if (props.indentRightTw !== undefined) out.indentRight = props.indentRightTw
  if (props.indentFirstLineTw !== undefined) out.indentFirstLine = props.indentFirstLineTw
  if (props.pageBreakBefore) out.pageBreakBefore = true
  if (props.background) out.shadingFill = props.background
  if (props.keepNext) out.keepNext = true
  if (props.keepLines) out.keepLines = true
  if (props.widowControl !== undefined) out.widowControl = props.widowControl
  return Object.keys(out).length > 0 ? out : undefined
}

function toDocxRun(run: NeutralRun, allowLinks: boolean): Run {
  const out: Run = { text: run.text }
  if (run.bold) out.bold = true
  if (run.italic) out.italic = true
  if (run.underline) out.underline = true
  if (run.strike) out.strike = true
  if (run.sizePt !== undefined) out.sizeHalfPoints = Math.round(run.sizePt * 2)
  if (run.color) out.color = run.color
  if (run.font) {
    out.font = run.font
    out.fontAscii = run.font
  }
  if (run.vertAlign) out.vertAlign = run.vertAlign
  if (run.caps) out.caps = run.caps
  if (run.shading) out.shading = run.shading
  if (run.letterSpacingTw !== undefined) out.charSpacingTwips = run.letterSpacingTw
  if (run.scalePct !== undefined) out.charScalePct = run.scalePct
  if (run.href && allowLinks) out.link = { href: run.href }
  return out
}

const NUM_FORMATS: Record<string, string> = {
  '1': 'decimal',
  a: 'lowerLetter',
  A: 'upperLetter',
  i: 'lowerRoman',
  I: 'upperRoman',
}

/**
 * `text:start-value` on a list item restarts that list's numbering at the given
 * number. Anything that is not a non-negative integer is ignored, and so is a
 * value past a sane ceiling: six digits already draw a marker wider than the
 * page.
 */
const MAX_LIST_START = 1_000_000

function itemStart(item: XNode): number | null {
  const raw = attr(item, 'text:start-value')
  if (raw === undefined) return null
  const value = Number(raw.trim())
  return Number.isSafeInteger(value) && value >= 0 && value <= MAX_LIST_START ? value : null
}

/** the start value of a list's first item: it shapes the list's own definition */
function firstItemStart(list: XNode): number | null {
  for (const { name, node } of childElements(list)) {
    if (name === 'text:list-item') return itemStart(node)
  }
  return null
}

function listLevelKind(styles: OdfStyles, frame: ListFrame, depth: number): 'bullet' | 'ordered' {
  const level = styles.listLevels(frame.styleName)?.get(depth)
  return level?.kind === 'ordered' ? 'ordered' : 'bullet'
}

/** one abstractNum per list actually used, covering every level it reached */
function numberingDefs(
  frames: ListFrame[],
  ctx: WalkContext,
): Array<{ numId: string; kind: 'bullet' | 'ordered'; levels?: CustomNumberingLevel[] }> {
  const out: Array<{ numId: string; kind: 'bullet' | 'ordered'; levels?: CustomNumberingLevel[] }> =
    []
  for (const frame of frames) {
    if (frame.maxDepth < 1) continue
    const levels = ctx.styles.listLevels(frame.styleName)
    const defs: CustomNumberingLevel[] = []
    let kind: 'bullet' | 'ordered' = 'bullet'
    for (let depth = 1; depth <= frame.maxDepth; depth++) {
      const level = levels?.get(depth)
      const indentLeft = level?.indentLeftTw ?? 720 * depth
      const hanging = level?.hangingTw ?? 360
      if (level?.kind === 'ordered') {
        if (depth === 1) kind = 'ordered'
        const format = NUM_FORMATS[level.numFormat ?? '1'] ?? 'decimal'
        defs.push({
          numFmt: format,
          lvlText: `${level.numPrefix ?? ''}%${depth}${level.numSuffix ?? '.'}`,
          start: frame.starts?.get(depth) ?? level.start,
          indentLeft,
          hanging,
        })
      } else {
        defs.push({ numFmt: 'bullet', lvlText: level?.bulletChar ?? '•', indentLeft, hanging })
      }
    }
    out.push({ numId: frame.numId, kind, levels: defs.length > 0 ? defs : undefined })
  }
  return out
}

// -- tables -----------------------------------------------------------------

interface ColumnSpec {
  widthEmu: number | null
}

interface GridCell {
  row: number
  column: number
  colSpan: number
  rowSpan: number
  /** built paragraph XML (links stripped: relationships live with generated blocks only) */
  contentXml: string
  fill: string | null
  /** style:vertical-align of the cell style, in docx's vocabulary */
  vAlign: 'center' | 'bottom' | null
  /** the cell style's edges (null edge: none); null when the style states none */
  borders: Record<CellSide, CellBorder | null> | null
  /** the cell style's padding in twips per edge; null when unstated */
  padding: Record<CellSide, number> | null
}

const CELL_GEN_CTX = {
  headingStyleIds: new Map(
    Array.from({ length: HEADING_MAX }, (_, index) => [index + 1, `Heading${index + 1}`] as const),
  ),
  allocateHyperlinkRel: (href: string): string => {
    throw new Error(`hyperlink reached table cell XML: ${href}`)
  },
}

/** Grid width ceiling: clampRepeat's own 1024, so rows × repeats cannot grow without bound. */
const MAX_GRID_COLUMNS = 1024

function tableDraft(node: XNode, ctx: WalkContext): Draft {
  const columns = readColumns(node, ctx)
  const sources = rowNodes(node)
  // ODF lets the column list be narrower than the grid positions a row paints
  // (it is optional, and the fallback is a single column). placeCells stops at
  // the grid's last column, so the excess cells used to disappear without a
  // tally. Size the grid to the widest row, using the same placement rules.
  const painted = Math.min(
    MAX_GRID_COLUMNS,
    sources.reduce((widest, row) => Math.max(widest, rowGridWidth(row)), 0),
  )
  while (columns.length < painted) columns.push({ widthEmu: null })
  const rows = expandRows(sources, columns.length, ctx)
  // a repeated row is the same node several times: build its cells once
  const grid = placeCells(rows, columns.length, ctx, new WeakMap())
  const header = headerRows(node)
  return {
    kind: 'xml',
    xml: tableXml(
      columns,
      grid,
      rows.map((row) => header.has(row)),
      ctx.styles.tableAlign(attr(node, 'table:style-name')),
    ),
  }
}

/**
 * The grid positions one row names, as placeCells lays them out. A cell's span
 * does not add positions of its own: ODF writes the span's non-anchor slots as
 * `table:covered-table-cell` placeholders, so a 3-wide merged cell followed by
 * its two covered cells is three positions, not five. Covered cells that do not
 * follow a span in this row (a position covered from an earlier row's row span)
 * each name one position of their own.
 */
function rowGridWidth(row: XNode): number {
  let column = 0
  /** span slots already advanced over, still waiting for their placeholders */
  let reserved = 0
  for (const { name, node } of childElements(row)) {
    const repeat = clampRepeat(attr(node, 'table:number-columns-repeated'), 64)
    if (name === 'table:covered-table-cell') {
      for (let index = 0; index < repeat; index++) {
        if (reserved > 0) reserved--
        else column++
      }
      continue
    }
    if (name !== 'table:table-cell') continue
    const span = Math.max(1, Number(attr(node, 'table:number-columns-spanned') ?? '1') || 1)
    for (let index = 0; index < repeat; index++) {
      column += span
      reserved += span - 1
    }
  }
  return column
}

function readColumns(table: XNode, ctx: WalkContext): ColumnSpec[] {
  const out: ColumnSpec[] = []
  const push = (node: XNode): void => {
    const width = ctx.styles.columnWidthEmu(attr(node, 'table:style-name'))
    const repeat = clampRepeat(attr(node, 'table:number-columns-repeated'))
    for (let index = 0; index < repeat; index++) out.push({ widthEmu: width })
  }
  const walk = (node: XNode): void => {
    for (const { name, node: child } of childElements(node)) {
      if (name === 'table:table-column') push(child)
      else if (
        name === 'table:table-header-columns' ||
        name === 'table:table-columns' ||
        name === 'table:table-column-group'
      )
        walk(child)
    }
  }
  walk(table)
  // a grid needs at least one column or the row parser cannot place cells
  if (out.length === 0) out.push({ widthEmu: null })
  return out
}

/**
 * Ceilings on what `table:number-rows-repeated` may add to one table. The
 * attribute is per row element, so small elements multiply without bound: 50
 * rows each claiming 1048576 copies over a 64-column grid came out as 51,200
 * rows / 3.3M cells / a 380 MB document.xml from a 578-byte .odt. Only the
 * copies a repeat adds are budgeted (an explicit row is linear in the file's
 * own size); the table shares the budget, and the copies it cannot hold are
 * reported through `ctx.drops` instead of vanishing.
 *
 * The count keeps a narrow table's repeats cheap; the slot ceiling bounds the
 * cells painted by a wide one (64 columns stop at 1024 rows, not 4096).
 */
const MAX_REPEATED_ROWS = 4096
const MAX_TABLE_SLOTS = 65_536
// tables multiply too: 40 of them at the table ceiling were a 305 MB document.xml
const MAX_DOCUMENT_REPEAT_SLOTS = 4 * MAX_TABLE_SLOTS

/** every `table:table-row` under a table, in document order; repeats not expanded yet */
function rowNodes(table: XNode): XNode[] {
  const out: XNode[] = []
  const walk = (node: XNode): void => {
    for (const { name, node: child } of childElements(node)) {
      if (name === 'table:table-row') out.push(child)
      else if (
        name === 'table:table-header-rows' ||
        name === 'table:table-rows' ||
        name === 'table:table-row-group'
      )
        walk(child)
    }
  }
  walk(table)
  return out
}

function expandRows(sources: XNode[], columnCount: number, ctx: WalkContext): XNode[] {
  const out: XNode[] = []
  const rowBudget = Math.min(
    MAX_REPEATED_ROWS,
    Math.floor(MAX_TABLE_SLOTS / Math.max(1, columnCount)),
  )
  const columns = Math.max(1, columnCount)
  const shared = ctx.repeatBudget
  let repeated = 0
  const push = (row: XNode): void => {
    const text = attr(row, 'table:number-rows-repeated')
    const repeat = clampRepeat(text)
    // what the file asked for, before the per-element cap and the table budget
    const asked = Number(text ?? '1')
    const claimed = Number.isFinite(asked) && asked > 1 ? Math.floor(asked) : 1
    // the row itself is never a repeat: only the copies after it spend budget
    const left = shared ? Math.floor(shared.slots / columns) : Infinity
    const budget = Math.max(0, Math.min(rowBudget - repeated, left))
    const copies = 1 + Math.min(repeat - 1, budget)
    repeated += copies - 1
    if (shared) shared.slots -= (copies - 1) * columns
    for (let index = 0; index < copies; index++) out.push(row)
    if (copies < claimed) ctx.drops.add('repeated-table-rows', claimed - copies)
  }
  for (const row of sources) push(row)
  return out
}

/**
 * Rows ODF asks a renderer to repeat at the top of every page:
 * `table:table-header-rows` wraps them, while `table:table-rows` holds the
 * ordinary ones. `rowNodes` flattens both containers into one list, so the
 * header nodes are collected here and marked when the grid is written — docx
 * carries the same instruction per row, as `w:tblHeader` in `w:trPr`.
 */
function headerRows(table: XNode): Set<XNode> {
  const out = new Set<XNode>()
  const walk = (node: XNode, inHeader: boolean): void => {
    for (const { name, node: child } of childElements(node)) {
      if (name === 'table:table-row') {
        if (inHeader) out.add(child)
      } else if (name === 'table:table-header-rows') walk(child, true)
      else if (name === 'table:table-rows') walk(child, inHeader)
    }
  }
  walk(table, false)
  return out
}

function clampRepeat(text: string | undefined, cap = 1024): number {
  const value = Number(text ?? '1')
  if (!Number.isInteger(value) || value < 1) return 1
  return Math.min(value, cap)
}

/** what a cell node paints; identical for every copy a repeat asks for */
interface CellContent {
  contentXml: string
  fill: string | null
}

/** resolve the occupancy grid: every (row, column) slot names the cell that paints it */
function placeCells(
  rows: XNode[],
  columnCount: number,
  ctx: WalkContext,
  built: WeakMap<XNode, CellContent>,
): Array<Array<GridCell | null>> {
  const occupancy: Array<Array<GridCell | null>> = []
  /** a row's cells in order; null marks a table:covered-table-cell placeholder */
  const cellsOfRow = (row: XNode): Array<GridCell | null> => {
    const out: Array<GridCell | null> = []
    for (const { name, node } of childElements(row)) {
      if (name === 'table:table-cell') {
        const repeat = clampRepeat(attr(node, 'table:number-columns-repeated'), 64)
        for (let index = 0; index < repeat; index++) out.push(makeCell(node, ctx, built))
      } else if (name === 'table:covered-table-cell') {
        const repeat = clampRepeat(attr(node, 'table:number-columns-repeated'), 64)
        for (let index = 0; index < repeat; index++) out.push(null)
      }
    }
    return out
  }
  let rowIndex = 0
  for (const row of rows) {
    while (occupancy.length <= rowIndex) occupancy.push(new Array(columnCount).fill(null))
    const slotRow = occupancy[rowIndex]
    let column = 0
    /** span slots already advanced over, still waiting for their placeholders */
    let reserved = 0
    for (const cell of cellsOfRow(row)) {
      if (!cell) {
        // A covered cell names a position that is already painted: the span
        // anchor just advanced over it, or an earlier row covers it vertically.
        // It is not a cell to place at the next free slot.
        if (reserved > 0) reserved--
        else column++
        continue
      }
      while (column < columnCount && slotRow[column]) column++
      if (column >= columnCount) break
      const colSpan = Math.max(1, Math.min(cell.colSpan, columnCount - column))
      // spans are the file's word, but they cannot reach past the rows that
      // exist: one cell claiming 200000 rows allocated that many empty ones
      // (13.8 s), and "Infinity" never ended — a quarter-megabyte file could
      // hang the import
      const rowSpan = Math.max(1, Math.min(cell.rowSpan, rows.length - rowIndex))
      for (let dr = 0; dr < rowSpan; dr++) {
        while (occupancy.length <= rowIndex + dr) occupancy.push(new Array(columnCount).fill(null))
        const slot = occupancy[rowIndex + dr]
        for (let dc = 0; dc < colSpan; dc++) slot[column + dc] = cell
      }
      cell.row = rowIndex
      cell.column = column
      cell.colSpan = colSpan
      cell.rowSpan = rowSpan
      reserved += colSpan - 1
      column += colSpan
    }
    rowIndex++
  }
  return occupancy
}

function makeCell(node: XNode, ctx: WalkContext, built: WeakMap<XNode, CellContent>): GridCell {
  let content = built.get(node)
  if (!content) {
    content = buildCellContent(node, ctx)
    built.set(node, content)
  }
  return {
    row: -1,
    column: -1,
    colSpan: Math.max(1, Number(attr(node, 'table:number-columns-spanned') ?? '1') || 1),
    rowSpan: Math.max(1, Number(attr(node, 'table:number-rows-spanned') ?? '1') || 1),
    contentXml: content.contentXml,
    fill: content.fill,
    vAlign: ctx.styles.cellAlign(attr(node, 'table:style-name')),
    borders: ctx.styles.cellBorders(attr(node, 'table:style-name')),
    padding: ctx.styles.cellPadding(attr(node, 'table:style-name')),
  }
}

/** CT_TcBorders / CT_TcMar child order */
const CELL_EDGE_ORDER: readonly CellSide[] = ['top', 'left', 'bottom', 'right']

function buildCellContent(node: XNode, ctx: WalkContext): CellContent {
  const blocks: GeneratedBlock[] = []
  const emitInto = (
    child: XNode,
    base: { type: 'paragraph' | 'heading'; level?: number },
  ): void => {
    const block: GeneratedBlock = {
      type: base.type,
      runs: runsFromParagraph(child, ctx).map((run) => toDocxRun(run, false)),
    }
    if (base.type === 'heading') block.level = base.level
    const format = paraFormat(ctx.styles, attr(child, 'text:style-name'))
    if (format) block.format = format
    blocks.push(block)
  }
  const emitListFlat = (list: XNode): void => {
    // lists inside cells keep their text as indented paragraphs; a private
    // numbering definition per cell would multiply abstractNums for little gain
    for (const { name, node: item } of childElements(list)) {
      if (name !== 'text:list-item' && name !== 'text:list-header') continue
      for (const inner of childElements(item)) {
        if (inner.name === 'text:p' || inner.name === 'text:h') {
          emitInto(
            inner.node,
            inner.name === 'text:h'
              ? {
                  type: 'heading',
                  level: clampHeadingLevel(attr(inner.node, 'text:outline-level')),
                }
              : { type: 'paragraph' },
          )
          const block = blocks[blocks.length - 1]
          if (name === 'text:list-item')
            block.format = { ...block.format, indentLeft: (block.format?.indentLeft ?? 0) + 720 }
        } else if (inner.name === 'text:list') {
          emitListFlat(inner.node)
        }
      }
    }
  }
  const emitChildren = (container: XNode): void => {
    for (const { name, node: child } of childElements(container)) {
      if (name === 'text:p') emitInto(child, { type: 'paragraph' })
      else if (name === 'text:h') {
        emitInto(child, {
          type: 'heading',
          level: clampHeadingLevel(attr(child, 'text:outline-level')),
        })
      } else if (name === 'text:list') emitListFlat(child)
      else if (name === 'text:section') {
        if (attr(child, 'text:display') !== 'none') emitChildren(child)
      } else if (name === 'table:table') ctx.drops.add('nested-tables')
    }
  }
  emitChildren(node)
  // whatever inline images the cell paragraphs referenced cannot live inside
  // the flat cell XML — dropped and counted
  if (ctx.images.length > 0) {
    ctx.drops.add('images')
    ctx.images.length = 0
  }
  const contentXml =
    blocks.map((block) => generateParagraphXml(block, CELL_GEN_CTX)).join('') || '<w:p/>'
  return { contentXml, fill: ctx.styles.cellFill(attr(node, 'table:style-name')) }
}

function tableXml(
  columns: ColumnSpec[],
  grid: Array<Array<GridCell | null>>,
  /** one flag per grid row: does the source repeat it as a page header? */
  headerFlags: boolean[],
  /** `table:align`, when the source table is not flush with the margins */
  align: 'center' | 'right' | null,
): string {
  // unknown column widths share the usable width of a Letter page with 1in
  // margins; fixed layout plus real gridCols keeps the spans honest
  const known = columns.filter((column) => column.widthEmu !== null)
  const DEFAULT_USABLE_EMU = 914_400 * 6.5
  const knownSum = known.reduce((sum, column) => sum + (column.widthEmu ?? 0), 0)
  const unknownCount = columns.length - known.length
  const unknownWidth =
    unknownCount > 0
      ? Math.max(Math.round((DEFAULT_USABLE_EMU - knownSum) / unknownCount), 100_000)
      : 0
  const colTw = columns.map((column) => Math.max(1, emuToTwips(column.widthEmu ?? unknownWidth)))

  const border =
    '<w:top w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:left w:val="single" w:sz="4" w:space="0" w:color="auto"/>' +
    '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:right w:val="single" w:sz="4" w:space="0" w:color="auto"/>' +
    '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:insideV w:val="single" w:sz="4" w:space="0" w:color="auto"/>'
  const parts: string[] = []
  parts.push(
    `<w:tbl><w:tblPr><w:tblW w:w="${colTw.reduce((a, b) => a + b, 0)}" w:type="dxa"/>` +
      // w:jc sits between tblW and tblBorders in CT_TblPrBase
      (align ? `<w:jc w:val="${align}"/>` : '') +
      `<w:tblBorders>${border}</w:tblBorders><w:tblLayout w:type="fixed"/></w:tblPr>`,
  )
  parts.push(
    `<w:tblGrid>${colTw.map((width) => `<w:gridCol w:w="${width}"/>`).join('')}</w:tblGrid>`,
  )
  grid.forEach((row, rowIndex) => {
    parts.push('<w:tr>')
    // w:trPr opens the row; `w:tblHeader` repeats it at the top of each page,
    // which is what `table:table-header-rows` asked the source renderer for
    if (headerFlags[rowIndex]) parts.push('<w:trPr><w:tblHeader/></w:trPr>')
    row.forEach((cell, columnIndex) => {
      if (!cell) {
        // an empty slot in an irregular table keeps the row's column count
        parts.push(
          `<w:tc><w:tcPr><w:tcW w:w="${colTw[columnIndex]}" w:type="dxa"/></w:tcPr><w:p/></w:tc>`,
        )
        return
      }
      const isOrigin = cell.row === rowIndex && cell.column === columnIndex
      if (!isOrigin) {
        if (columnIndex !== cell.column) return // a horizontal span's shadow slot: gridSpan already covers it
        // vertical continuation: carry the merge (and its span) forward; under
        // a gridSpan the tcW is the whole spanned width, like the origin cell
        const span = cell.colSpan > 1 ? `<w:gridSpan w:val="${cell.colSpan}"/>` : ''
        const widthTw = colTw
          .slice(cell.column, cell.column + cell.colSpan)
          .reduce((sum, width) => sum + width, 0)
        parts.push(
          `<w:tc><w:tcPr><w:tcW w:w="${widthTw}" w:type="dxa"/>${span}<w:vMerge/></w:tcPr><w:p/></w:tc>`,
        )
        return
      }
      const widthTw = colTw
        .slice(cell.column, cell.column + cell.colSpan)
        .reduce((sum, width) => sum + width, 0)
      const tcPr: string[] = [`<w:tcW w:w="${widthTw}" w:type="dxa"/>`]
      if (cell.colSpan > 1) tcPr.push(`<w:gridSpan w:val="${cell.colSpan}"/>`)
      if (cell.rowSpan > 1) tcPr.push('<w:vMerge w:val="restart"/>')
      // CT_TcPr order: tcBorders, shd, tcMar, vAlign
      if (cell.borders) {
        const edge = (side: CellSide): string => {
          const border = cell.borders![side]
          return border
            ? `<w:${side} w:val="${border.val}" w:sz="${border.sz}" w:space="0" w:color="${border.color}"/>`
            : `<w:${side} w:val="nil"/>`
        }
        tcPr.push(`<w:tcBorders>${CELL_EDGE_ORDER.map(edge).join('')}</w:tcBorders>`)
      }
      if (cell.fill) tcPr.push(`<w:shd w:val="clear" w:color="auto" w:fill="${cell.fill}"/>`)
      if (cell.padding) {
        tcPr.push(
          `<w:tcMar>${CELL_EDGE_ORDER.map(
            (side) => `<w:${side} w:w="${cell.padding![side]}" w:type="dxa"/>`,
          ).join('')}</w:tcMar>`,
        )
      }
      if (cell.vAlign) tcPr.push(`<w:vAlign w:val="${cell.vAlign}"/>`)
      parts.push(`<w:tc><w:tcPr>${tcPr.join('')}</w:tcPr>${cell.contentXml}</w:tc>`)
    })
    parts.push('</w:tr>')
  })
  parts.push('</w:tbl>')
  return parts.join('')
}

// -- images -----------------------------------------------------------------

/** fall back to 400×300 CSS px when neither the frame nor the bytes declare a size */
const IMAGE_FALLBACK_PX = { width: 400, height: 300 }

async function resolveImage(ref: InlineImageRef, pack: OdfPackage): Promise<NewImage | null> {
  let bytes: Uint8Array | null = null
  let path = ''
  if (ref.base64) {
    try {
      bytes = Uint8Array.from(atob(ref.base64), (character) => character.charCodeAt(0))
    } catch {
      // a payload that is not valid base64 is unrepresentable, not fatal
      return null
    }
  } else if (ref.href) {
    path = ref.href
    bytes = await pack.read(ref.href)
  }
  if (!bytes || bytes.length === 0) return null
  const mime = sniffImageMime(bytes, path)
  if (!mime) return null
  let widthPx = ref.widthEmu !== undefined ? Math.max(1, Math.round(ref.widthEmu / 9525)) : 0
  let heightPx = ref.heightEmu !== undefined ? Math.max(1, Math.round(ref.heightEmu / 9525)) : 0
  if (!widthPx || !heightPx) {
    const intrinsic = intrinsicImageSize(bytes, mime)
    widthPx = widthPx || intrinsic?.width || IMAGE_FALLBACK_PX.width
    heightPx = heightPx || intrinsic?.height || IMAGE_FALLBACK_PX.height
  }
  return {
    base64: Buffer.from(bytes).toString('base64'),
    mime,
    widthPx,
    heightPx,
  }
}
