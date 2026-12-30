import {
  EMPTY_PICTURE_FORMAT,
  formatKey,
  hasPictureFormatting,
  imgEffectsKey,
  pictureEffectExtent,
  writeEffectExtent,
  type EffectExtent,
  type PictureFormat,
} from '@genoffice/docx-engine/picture-fx'
import { runPictureFormat } from './picture-fx-view'

const EMU_PER_PX_IMAGE = 9525

/** what a run picture's own formatting was when loaded: a change rewrites its extent and bytes */
function runFileFormatAttrs(xml: string): Record<string, string | null> {
  const format = runPictureFormat(xml)
  return format
    ? { fileImgFx: imgEffectsKey(format) || null, fileFormatKey: formatKey(format) }
    : {}
}
import { typedFieldCode } from './field-codes'
import { inlineDrawingRun, pictureParagraphAttrs } from './inline-drawing-run'
import { citationRuns } from './citations'
import {
  liveTextOfDeletedBlock,
  mergePPrFormat,
  parseLazyMediaUrl,
  setPPrChange,
  stripPPrChange,
  paraMarkRevisionXml,
  setParaMarkRevision,
  stripParaMarkRevision,
  resolveParaMarkRPrChange,
  paraMarkColor,
  stripParaMarkColor,
  ommlToLatex,
  patchFieldParagraphXml,
  patchFieldTablePageXml,
  rewriteSeqResultsXml,
  applyImageWrap,
  applyImageZOrder,
  anchorFramesOf,
  setAnchorWrapDistances,
  swapAnchorWrap,
  type AnchorWrapDistances,
  applyShapeWrapAt,
  applyShapeZOrderAt,
  moveShapeAnchorAt,
  patchImageParagraphXml,
  patchMathTokens,
  patchTableCellTexts,
  type CellParaPatch,
  type CellParagraphPropertiesPatch,
  type CellTextsPatch,
  patchDrawingExtent,
  patchTextboxSizes,
  patchShapeStyles,
  type ShapeStylePatch,
  type RelSize,
  type TextboxSizePatch,
  patchTextboxParas,
  textboxParaTexts,
  generateTableModelXml,
  bookmarkNamesOf,
  nextBookmarkIdAllocator,
  resolvePropChangeXml,
  inlinePictureDrawingXml,
  patchRunPictureXml,
  pictureLinkToken,
  samePictureHyperlink,
  setPictureHyperlink,
  setRunPictureAlt,
  withPictureLink,
  type PictureHyperlink,
  type RunPictureGeometry,
  NEW_PICTURE_SVG_SUFFIX,
  NEW_PICTURE_TOKEN_PREFIX,
  symbolGlyph,
  symbolPuaChar,
  type Block,
  type ChartDisplay,
  type ChartPatch,
  type ChartSeriesPatch,
  type FieldDisplay,
  type FieldTextPatch,
  type FormulaDisplay,
  type GeneratedBlock,
  type ImageEffects,
  type ImageWrap,
  type NewChart,
  type DrawingGroup,
  type EncloseStyle,
  type GroupMember,
  type NewImage,
  type ParaFormat,
  type PropChangeInfo,
  type Run,
  type SaveBlock,
  type ShapeAnchorMove,
  type SdtShell,
  type SectionInfo,
  type TableCell,
  type TableModel,
  type TableParagraph,
  type TextboxDisplay,
  type TextboxParaPatch,
  type TextboxParasPatchSet,
  type AutoSpace,
  type EffectivePPr,
  type EffectiveRPr,
  applyRevisionResolutions,
  isWhollyDeletedParagraph,
  countTrackedChangesXml,
  effectiveCellBorders,
  effectiveCellFill,
  type RevisionResolution,
  rawPPrOf,
  dropPictureParagraphRevision,
} from '@genoffice/docx-engine'
import { t } from '../i18n/locale'
import { defaultNoteNumFmt } from '../note-format'
import { symbolFontCovers } from '../font-check'
import { charScaleEm, textHasCjk, textHasComplexScript, wordKerns } from '../line-metrics'
import { wordKernsFace } from '../text-layout/font-rules'
import { blockFingerprint } from './carried-nodes'
import { textEditedInPlace, type RunIdentity } from './text-in-place'
import type { SeqRenumber } from './field-results'
import { inferredBidi } from './direction'
import { splitCellBoxGroup } from './protected-render'
import { inlineMathML } from './equation'
import { isStraightLineKind } from './shape-svg'
import { borderDrawnPx, collapsedEdgePx } from './border-metrics'
import { REDACT_RPR_RE, redactLabelIn } from './redact-rpr'
import { parseRunBorderAttr } from './run-border'
import { parseEaLayoutAttr, twoLinesWidthEm } from './asian-layout'
import { parseOtfAttr } from './run-typography'
import { parseLangAttr } from './proofing-language'
import { parseTextOutlineAttr } from './text-outline'
import {
  charScaleXAttr,
  charScaleXFits,
  liveTextFill,
  parseFxOwnAttr,
  parseGlowAttr,
  parseReflectionAttr,
  textFillAttr,
  parseTextShadowAttr,
  parseTextEffectAttr,
} from './text-effects'
import { SHAPE_INLINE_WRAP, shapeWrapOf } from './floating-z-order'
import type { GroupMemberSource } from './object-multi-select'
import { holdsDeclaredWidth, resolveTableWidth } from './table-geometry'
import {
  DEFAULT_CELL_MAR,
  gridFromEditorColumns,
  savedPreferredWidth,
  budgetAvail,
  sectionWidthBudget,
  type RunDefaults,
} from '../table-layout'
import type { TableWidthBudget } from '../table-layout'

// column-width algorithm: apps/docs/src/renderer/table-layout/ (tests import the old names from here)
export {
  clampTableColWidths,
  distributeContentAutofit,
  expandAutofitColWidths,
  budgetAvail,
  sectionWidthBudget,
  type RunDefaults,
  type TableWidthBudget,
} from '../table-layout'
import type { PictureLayer } from './image-rotation'
import { tableFloatSideRoom } from './anchor-geometry'
import { frameTextSide } from './para-frame'
import {
  pictureVectorAltOf,
  pictureVectorAttr,
  pictureVectorOf,
  type PictureVector,
} from './picture-vectors'

export { holdsDeclaredWidth }

/** minimal ProseMirror JSON shapes */
export interface PmMark {
  type: string
  attrs?: Record<string, unknown>
}
export interface PmNode {
  type: string
  attrs?: Record<string, unknown>
  content?: PmNode[]
  text?: string
  marks?: PmMark[]
}

// ---- Block[] -> ProseMirror doc ----

/** document-level layout switches for the display models built here */
export interface PmDocOptions {
  /** settings.xml compatibilityMode < 15: w:tblInd measures to the cell text, so
   *  the table border sits one left cell margin further out (Word 2013+ measures
   *  to the border) */
  legacyTableIndent?: boolean
  /** rPrDefault size and Latin face: runs inheriting them carry neither */
  defaultRun?: RunDefaults
  /** Optional anchor epoch stamped onto top-level anchored blocks for stale-undo detection. */
  anchorEpoch?: number | null
}

let nextAnchorEpochSeq = 1
const blocksAnchorEpoch = new WeakMap<Block[], number>()

/** Allocate (or return) a monotonic anchor epoch for a parsed block array. */
export function allocateAnchorEpoch(blocks: Block[]): number {
  const existing = blocksAnchorEpoch.get(blocks)
  if (existing !== undefined) return existing
  const epoch = nextAnchorEpochSeq++
  blocksAnchorEpoch.set(blocks, epoch)
  return epoch
}

/** Tag a parsed block array with a specific anchor epoch (used when carrying an unchanged epoch across saves). */
export function setAnchorEpoch(blocks: Block[], epoch: number): void {
  blocksAnchorEpoch.set(blocks, epoch)
}

/** Current anchor epoch of a parsed block array, or null when unversioned. */
export function anchorEpochOf(blocks: Block[]): number | null {
  return blocksAnchorEpoch.get(blocks) ?? null
}

/** Return a copy of `doc` with `docxEpoch: epoch` stamped on every top-level anchored block. */
export function stampAnchorEpoch(doc: PmNode, epoch: number): PmNode {
  return {
    ...doc,
    content: (doc.content ?? []).map((node) =>
      typeof node.attrs?.docxIndex === 'number'
        ? { ...node, attrs: { ...node.attrs, docxEpoch: epoch } }
        : node,
    ),
  }
}

export function pmDocOptions(parsed: {
  compatibilityMode?: number
  docDefaults?: { sizeHalfPoints?: number; asciiFont?: string; eastAsiaLang?: string }
}): PmDocOptions {
  const { sizeHalfPoints, asciiFont, eastAsiaLang } = parsed.docDefaults ?? {}
  return {
    legacyTableIndent: (parsed.compatibilityMode ?? 0) < 15,
    defaultRun: {
      ...(sizeHalfPoints ? { sizeHalfPoints } : {}),
      ...(asciiFont ? { font: asciiFont } : {}),
      ...(eastAsiaLang ? { eastAsiaLang } : {}),
    },
  }
}

export function blocksToPmDoc(
  blocks: Block[],
  sections?: SectionInfo[],
  options: PmDocOptions = {},
): PmNode {
  const content: PmNode[] = []
  rangeEndsRead = 0
  rangeOpening = []
  rangeShutting = []
  for (const [i, block] of blocks.entries()) {
    if (block.hidden) continue
    const budget = sectionWidthBudget(sections, block.docxIndex)
    const node = blockToPmNode(
      block,
      sectionRowCapTwips(sections, block.docxIndex),
      budget,
      options,
      block.type === 'table' ? blocks.slice(i + 1) : [],
    )
    const frame = block.type === 'table' ? undefined : block.format?.frame
    if (frame && budget && node.attrs)
      node.attrs.frameTextSide = frameTextSide(frame, {
        widthTwips: budget.fit,
        marginLeftTwips: budget.paper - budget.avail,
      })
    content.push(node)
  }
  if (rangeEndsRead > 0) markBookmarkRanges(content)
  // the trailing sectPr has no node of its own: its tracked change rides on the last
  // paragraph that carries no section record itself (none → the record stays pending)
  const trailingChange = blocks.find((b) => b.hidden && b.sectPrChange)?.sectPrChange
  const host = trailingChange
    ? [...content].reverse().find((n) => n.type !== 'docTable' && n.attrs && !n.attrs.sectPrChange)
    : undefined
  if (host)
    host.attrs = {
      ...host.attrs,
      sectPrChange: JSON.stringify({ ...trailingChange, trailing: true }),
    }
  if (content.length === 0) {
    content.push({
      type: 'docParagraph',
      attrs: { docxIndex: null, styleId: null, aiChanged: false },
    })
  }
  const doc: PmNode = { type: 'doc', content }
  return options.anchorEpoch != null ? stampAnchorEpoch(doc, options.anchorEpoch) : doc
}

/** Display-only: the cell-paragraph properties the table style (whole table or a
 * tblStylePr condition) resolves and no other layer sets. blockAttrs paints them
 * inline; the save path never reads them (the `td p` style CSS stays as the
 * fallback for paragraphs typed or pasted into a cell). */
function tableStyleParaAttr(eff: EffectivePPr | undefined): string | null {
  if (!eff) return null
  const by = (k: string) => eff.source[k] === 'tableStyle'
  const t: Record<string, unknown> = {}
  if (by('align') && eff.align) t.align = eff.align
  if (by('spaceBefore')) t.spaceBefore = eff.spacing.before
  if (by('spaceAfter')) t.spaceAfter = eff.spacing.after
  if (by('line') && eff.spacing.line) t.line = eff.spacing.line
  return Object.keys(t).length > 0 ? JSON.stringify(t) : null
}

function styleAutoUnderLiteral(
  format: ParaFormat | undefined,
  side: 'Before' | 'After',
): true | null {
  if (!format || format[`space${side}Auto`] != null || format[`space${side}`] == null) return null
  return format.effective?.spacing[side === 'Before' ? 'beforeAuto' : 'afterAuto'] ? true : null
}

/** Display-only twin for runs: non-toggle rPr the table style resolves (size, face,
 * caps, spacing); bold/colour stay on the cell (styleBold/styleColor) and the style CSS */
function tableStyleRunAttr(eff: EffectiveRPr | undefined): string | null {
  if (!eff) return null
  const by = (k: string) => eff.source[k] === 'tableStyle'
  const t: Record<string, unknown> = {}
  if (by('sizeHalfPoints')) t.sizeHalfPoints = eff.sizeHalfPoints
  if (by('ascii') && eff.fonts.ascii) t.fontAscii = eff.fonts.ascii
  if (by('caps')) t.caps = eff.caps
  if (by('charSpacingTwips')) t.charSpacingTwips = eff.charSpacingTwips
  return Object.keys(t).length > 0 ? JSON.stringify(t) : null
}

function formatAttrs(format: ParaFormat | undefined, runs?: Run[]): Record<string, unknown> {
  return {
    tblPara: tableStyleParaAttr(format?.effective),
    align: format?.align ?? null,
    lineSpacing: format?.lineSpacing ?? null,
    lineRule: format?.lineRule ?? null,
    lineRawTwips: format?.lineRawTwips ?? null,
    indentLeft: format?.indentLeft ?? null,
    indentRight: format?.indentRight ?? null,
    indentFirstLine: format?.indentFirstLine ?? null,
    // only the paragraph's OWN character unit becomes direct formatting — a
    // a character-unit indent inherited from the style chain shows through and
    // must not be copied onto the pPr as direct formatting
    indentFirstLineChars: format?.directCharIndents?.firstLine ?? null,
    spaceBefore: format?.spaceBefore ?? null,
    spaceAfter: format?.spaceAfter ?? null,
    spaceBeforeAuto: format?.spaceBeforeAuto ?? null,
    spaceAfterAuto: format?.spaceAfterAuto ?? null,
    styleSpaceBeforeAuto: styleAutoUnderLiteral(format, 'Before'),
    styleSpaceAfterAuto: styleAutoUnderLiteral(format, 'After'),
    contextualSpacing: format?.contextualSpacing ?? null,
    suppressAutoHyphens: format?.suppressAutoHyphens ?? null,
    mirrorIndents: format?.mirrorIndents ?? null,
    collapsed: format?.collapsed ?? null,
    adjustRightInd: format?.adjustRightInd ?? null,
    keepNext: format?.keepNext ?? null,
    keepLines: format?.keepLines ?? null,
    widowControl: format?.widowControl ?? null,
    suppressLineNumbers: format?.suppressLineNumbers ?? null,
    pageBreakBefore: format?.pageBreakBefore ?? false,
    shadingFill: format?.shadingFill ?? null,
    shadingDisplay: format?.shadingDisplay ?? null,
    shadingClear: format?.shadingClear ?? null,
    shadingPattern: format?.shadingPattern ? JSON.stringify(format.shadingPattern) : null,
    borderReset: format?.borderReset ?? null,
    borders: format?.borders ?? null,
    borderLines: format?.borderLines ? JSON.stringify(format.borderLines) : null,
    borderPad: format?.borderPad ? JSON.stringify(format.borderPad) : null,
    tabStops: format?.tabStops ? JSON.stringify(format.tabStops) : null,
    dropCap: format?.dropCap ? JSON.stringify(format.dropCap) : null,
    frame: format?.frame ? JSON.stringify(format.frame) : null,
    frameBox: format?.frameBox ? JSON.stringify(format.frameBox) : null,
    textDirection: format?.textDirection ?? null,
    bidi: format?.bidi ?? false,
    bidiInherited: format?.bidiInherited ?? false,
    bidiOff: format?.bidi === false,
    bidiInferred: inferredBidi(format, runs) || format?.bidiInherited === true,
    autoSpace: format?.autoSpace ?? null,
    wordWrap: format?.wordWrap ?? null,
    overflowPunct: format?.overflowPunct ?? null,
    overflowPunctDirect: format?.overflowPunctDirect ?? null,
    wordWrapDirect: format?.wordWrapDirect ?? null,
    autoSpaceDE: format?.autoSpaceDE ?? null,
    autoSpaceDN: format?.autoSpaceDN ?? null,
    kinsoku: format?.kinsoku ?? null,
    topLinePunct: format?.topLinePunct ?? null,
    textAlignment: format?.textAlignment ?? null,
    eaLang: format?.eastAsiaLang ?? null,
    snapToGrid: format?.snapToGrid ?? null,
    emptyRunSize: format?.emptyRunSizeHalfPoints ?? null,
    emptyRunFont: format?.emptyRunFontFamily ?? null,
    markSize: format?.markSizeHalfPoints ?? null,
    markColor: format?.markColor ?? null,
    markHighlight: format?.markHighlight ?? null,
  }
}

/** Effective row-height ceiling: one page of section content (Word truncates taller rows within the page) */
function sectionRowCapTwips(
  sections: SectionInfo[] | undefined,
  docxIndex: number | null,
): number | null {
  if (!sections?.length || docxIndex == null) return null
  const sec =
    sections.find((s) => docxIndex >= s.firstBlockIndex && docxIndex <= s.lastBlockIndex) ??
    sections[sections.length - 1]
  const cap = sec.settings.pageHeight - sec.settings.marginTop - sec.settings.marginBottom
  return cap > 0 ? cap : null
}

/** table width budget: Word fixed layout lets over-wide tables overflow the
 * text column — left-aligned ones spill right up to the paper edge (avail =
 * left page margin to the paper's right edge), centered ones spill both
 * margins symmetrically (paper = full page width, the hard compression cap);
 * fit = text column width, the target autofit growth is reclaimed back to */
/** Cap declared row heights (incl. nested tables); returns the input model when nothing exceeds the cap */
export function capTableRowHeights(model: TableModel, capTwips: number): TableModel {
  let changed = false
  const rowHeightsTwips = model.rowHeightsTwips?.map((h) => {
    if (h != null && h > capTwips) {
      changed = true
      return capTwips
    }
    return h
  })
  const rows = model.rows.map((row) =>
    row.map((cell) => {
      if (!cell.nestedTables?.length) return cell
      const nested = cell.nestedTables.map((nt) => capTableRowHeights(nt, capTwips))
      if (nested.every((nt, i) => nt === cell.nestedTables![i])) return cell
      changed = true
      return { ...cell, nestedTables: nested }
    }),
  )
  return changed ? { ...model, rows, rowHeightsTwips } : model
}

/** w:tblCellSpacing: the table spans its w:tblGrid and the (n + 1) gaps of 2s come
 * out of the columns as 2s each plus s more on the two outer ones (Word-saved grids:
 * 45/30/30/45 for s = 15, 60 for a single column) */
export function cellSpacingGridSharesTwips(colCount: number, spacingTwips: number): number[] {
  const n = Math.max(1, colCount)
  return Array.from(
    { length: n },
    (_, i) => 2 * spacingTwips + (i === 0 ? spacingTwips : 0) + (i === n - 1 ? spacingTwips : 0),
  )
}

/** drawn px of the vertical cell borders per column of a w:tblCellSpacing table: Word
 * draws them outside the cell box (probe: centre lines 0.25 pt out), so the text keeps
 * its full margin inset and the box grows by the border on each side */
export function cellSpacingBorderPx(colCount: number, borders: TableModel['borders']): number[] {
  const n = Math.max(1, colCount)
  const inside = borderDrawnPx(borders?.insideV)
  return Array.from(
    { length: n },
    (_, i) =>
      (i === 0 ? borderDrawnPx(borders?.left) : inside) +
      (i === n - 1 ? borderDrawnPx(borders?.right) : inside),
  )
}

/** a floating table hung on the left margin without an offset: Word places
 *  its cell text at the margin like an inline table (compat < 15 probe) */
function marginHungFloat(model: TableModel): boolean {
  const pos = model.floatPos
  return model.floatSide === 'left' && pos?.horzAnchor === 'margin' && !pos.xSpec && !pos.xTwips
}

/** legacy tblInd (measured to the cell text) as a border-edge indent; display-only */
export function legacyIndentTable(model: TableModel): TableModel {
  if (model.align === 'center' || model.align === 'right') return model
  if (model.floatSide && !marginHungFloat(model)) return model
  // measured to the first cell's text: its own w:tcMar, then the 2s gap and
  // the whole (uncollapsed) border a w:tblCellSpacing table draws before it
  const first = model.rows[0]?.[0]
  const spacing = model.cellSpacingTwips ?? 0
  const shift =
    // table-layout: allow — the table's indent, not a column width
    (first?.cellMarTwips?.left ?? model.cellMarTwips?.left ?? DEFAULT_CELL_MAR) +
    (spacing > 0
      ? 2 * spacing + borderDrawnPx(first?.borders?.left ?? model.borders?.left) * 15
      : 0)
  if (shift <= 0) return model
  // w:tblpPr supersedes w:tblInd, so a float hangs by the cell margin alone
  return { ...model, indentTwips: (model.floatSide ? 0 : (model.indentTwips ?? 0)) - shift }
}

function displayTable(
  table: TableModel | null,
  rowCapTwips: number | null,
  budget: TableWidthBudget | null,
  options: PmDocOptions = {},
): TableModel | null {
  if (!table) return null
  let t = table
  if (rowCapTwips != null) t = capTableRowHeights(t, rowCapTwips)
  return resolveTableWidth(t, budget, {
    legacyIndent: options.legacyTableIndent ?? false,
    defaults: options.defaultRun,
  }).model
}

function blockToPmNode(
  block: Block,
  rowCapTwips: number | null = null,
  budget: TableWidthBudget | null = null,
  options: PmDocOptions = {},
  followers: Block[] = [],
): PmNode {
  if (block.altChunk && options.legacyTableIndent)
    options = { ...options, legacyTableIndent: false }
  switch (block.type) {
    case 'heading':
      return {
        type: 'docHeading',
        attrs: {
          docxIndex: block.docxIndex,
          styleId: block.styleId ?? null,
          aiChanged: false,
          level: block.level ?? 1,
          outlineOnly: block.outlineOnly ?? null,
          bookmarks: block.bookmarks ?? null,
          hiddenBookmarks: block.hiddenBookmarks ?? null,
          permEditable: block.permEditable ?? false,
          commentStarts: block.commentStarts ?? null,
          commentEnds: block.commentEnds ?? null,
          pPrChange: block.pPrChangeInfo ? JSON.stringify(block.pPrChangeInfo) : null,
          paraMarkDel: block.paraMarkDel ? JSON.stringify(block.paraMarkDel) : null,
          paraMarkIns: block.paraMarkIns ? JSON.stringify(block.paraMarkIns) : null,
          paraMarkRPrChange: block.paraMarkRPrChange
            ? JSON.stringify(block.paraMarkRPrChange)
            : null,
          numberingChange: block.numberingChange ? JSON.stringify(block.numberingChange) : null,
          sectPrChange: block.sectPrChange ? JSON.stringify(block.sectPrChange) : null,
          blockRevision: block.blockRevision ?? null,
          ...formatAttrs(block.format, block.runs),
        },
        content: runsToInline(block.runs ?? []),
      }
    case 'listItem':
      return {
        type: 'docListItem',
        attrs: {
          docxIndex: block.docxIndex,
          styleId: block.styleId ?? null,
          aiChanged: false,
          kind: block.list?.kind ?? 'bullet',
          numId: block.list?.numId ?? null,
          ilvl: block.list?.ilvl ?? 0,
          bookmarks: block.bookmarks ?? null,
          hiddenBookmarks: block.hiddenBookmarks ?? null,
          permEditable: block.permEditable ?? false,
          commentStarts: block.commentStarts ?? null,
          commentEnds: block.commentEnds ?? null,
          pPrChange: block.pPrChangeInfo ? JSON.stringify(block.pPrChangeInfo) : null,
          paraMarkDel: block.paraMarkDel ? JSON.stringify(block.paraMarkDel) : null,
          paraMarkIns: block.paraMarkIns ? JSON.stringify(block.paraMarkIns) : null,
          paraMarkRPrChange: block.paraMarkRPrChange
            ? JSON.stringify(block.paraMarkRPrChange)
            : null,
          numberingChange: block.numberingChange ? JSON.stringify(block.numberingChange) : null,
          sectPrChange: block.sectPrChange ? JSON.stringify(block.sectPrChange) : null,
          blockRevision: block.blockRevision ?? null,
          ...formatAttrs(block.format, block.runs),
        },
        content: runsToInline(block.runs ?? []),
      }
    case 'paragraph':
      return {
        type: 'docParagraph',
        attrs: {
          docxIndex: block.docxIndex,
          styleId: block.styleId ?? null,
          aiChanged: false,
          bookmarks: block.bookmarks ?? null,
          hiddenBookmarks: block.hiddenBookmarks ?? null,
          permEditable: block.permEditable ?? false,
          commentStarts: block.commentStarts ?? null,
          commentEnds: block.commentEnds ?? null,
          sdtShell: block.sdtShell ? JSON.stringify(block.sdtShell) : null,
          moveRevision: block.moveRevision ?? null,
          pPrChange: block.pPrChangeInfo ? JSON.stringify(block.pPrChangeInfo) : null,
          paraMarkDel: block.paraMarkDel ? JSON.stringify(block.paraMarkDel) : null,
          paraMarkIns: block.paraMarkIns ? JSON.stringify(block.paraMarkIns) : null,
          paraMarkRPrChange: block.paraMarkRPrChange
            ? JSON.stringify(block.paraMarkRPrChange)
            : null,
          numberingChange: block.numberingChange ? JSON.stringify(block.numberingChange) : null,
          sectPrChange: block.sectPrChange ? JSON.stringify(block.sectPrChange) : null,
          blockRevision: block.blockRevision ?? null,
          ruleOverlays: block.ruleOverlays ?? null,
          ...formatAttrs(block.format, block.runs),
        },
        content: runsToInline(block.runs ?? []),
      }
    case 'table': {
      const table = block.table ?? { rows: [[{ paras: [''] }]] }
      const node = tableModelToPmNode(
        table,
        block.docxIndex,
        block.blockRevision ?? null,
        rowCapTwips,
        budget ? budgetAvail(table, budget) : null,
        budget?.fit ?? null,
        budget?.paper ?? null,
        options.legacyTableIndent ?? false,
        options.defaultRun,
        followers,
      )
      // content-control member tables need the shell for chrome hit-testing
      if (block.sdtShell) node.attrs = { ...node.attrs, sdtShell: JSON.stringify(block.sdtShell) }
      return node
    }
    default:
      // image / passthrough: protected whole-unit blocks
      return {
        type: 'docProtected',
        attrs: {
          docxIndex: block.docxIndex,
          blockRevision: block.blockRevision ?? null,
          sectPrChange: block.sectPrChange ? JSON.stringify(block.sectPrChange) : null,
          // a passthrough block's tracked-change records (a deleted field): the
          // listing reads them and accept / reject writes resolution steps
          revisionRecords: block.revisionRecords ? JSON.stringify(block.revisionRecords) : null,
          revisionResolutions: null,
          blockType: block.type,
          styleId: block.styleId ?? null,
          pageBreakBefore: block.format?.pageBreakBefore ?? false,
          label: block.label ?? block.type,
          previewText: block.previewText ?? '',
          imageDataUrl: block.imageDataUrl ?? null,
          vmlExtraPictures: block.vmlExtraPictures ?? null,
          imageVector: pictureVectorAttr(block.imageDataUrl, block.imageVectorUrl),
          imageDrawingRun:
            block.type === 'image' && !block.imageWrap && block.originalXml
              ? inlineDrawingRun(
                  block.originalXml,
                  block.imageAlt ?? null,
                  block.imageLink ?? null,
                  block.imageHlink ?? null,
                )
              : null,
          imageMetafile: block.imageMetafile ?? false,
          oleProgId: block.oleProgId ?? null,
          imageWidthPx: block.imageWidthPx ?? null,
          imageHeightPx: block.imageHeightPx ?? null,
          imageCrop: block.imageCrop ?? null,
          imageEffects: block.imageEffects ?? null,
          pictureFormat: block.pictureFormat ?? null,
          pictureFileImgFx: imgEffectsKey(block.pictureFormat) || null,
          imageLayerDataUrl: block.imageLayerDataUrl ?? null,
          imageFillRect: block.imageFillRect ?? null,
          imageLeadingText: block.imageLeadingText ?? null,
          imageLeadingFont: block.imageLeadingFont ?? null,
          imageLeadingExplicitSpaceWidthPx: block.imageLeadingExplicitSpaceWidthPx ?? null,
          imageLeadingImplicitSpaceCount: block.imageLeadingImplicitSpaceCount ?? null,
          imageParagraphIndentLeft: block.imageParagraphIndentLeft ?? null,
          imageParagraphIndentRight: block.imageParagraphIndentRight ?? null,
          imageParagraphIndentFirstLine: block.imageParagraphIndentFirstLine ?? null,
          imageParagraphSpaceBefore: block.imageParagraphSpaceBefore ?? null,
          imageParagraphSpaceAfter: block.imageParagraphSpaceAfter ?? null,
          imageParagraphSpaceBeforeAuto: block.imageParagraphSpaceBeforeAuto ?? null,
          imageParagraphSpaceAfterAuto: block.imageParagraphSpaceAfterAuto ?? null,
          imageParagraphAdditiveSpacing: block.imageParagraphAdditiveSpacing ?? null,
          imageParagraphLineTwips: block.imageParagraphLineTwips ?? null,
          imageParagraphLineRule: block.imageParagraphLineRule ?? null,
          imageMarkFont: block.imageMarkFont ?? null,
          imageMarkFontEastAsia: block.imageMarkFontEastAsia ?? null,
          imageMarkSizeHalfPoints: block.imageMarkSizeHalfPoints ?? null,
          imageEffectExtentTopPx: block.imageEffectExtentTopPx ?? null,
          imageEffectExtentBottomPx: block.imageEffectExtentBottomPx ?? null,
          imageAlign: block.imageAlign ?? null,
          imageIndentLeftTwips: block.imageIndentLeftTwips ?? null,
          imageWrap: block.imageWrap ?? null,
          imageBand: block.imageBand ?? false,
          imageWrapDistTopEmu: block.imageWrapDistTopEmu ?? null,
          imageWrapDistBottomEmu: block.imageWrapDistBottomEmu ?? null,
          imageWrapDistLeftEmu: block.imageWrapDistLeftEmu ?? null,
          imageWrapDistRightEmu: block.imageWrapDistRightEmu ?? null,
          imageZOrder: block.imageZOrder ?? null,
          imageOffsetXEmu: block.imageOffsetXEmu ?? null,
          imageOffsetYEmu: block.imageOffsetYEmu ?? null,
          imageRelV: block.imageRelV ?? null,
          imageRelH: block.imageRelH ?? null,
          imageFileFrame:
            block.type === 'image' && block.originalXml ? anchorFramesOf(block.originalXml) : null,
          imageAnchorLocked: block.imageAnchorLocked ?? false,
          imagePosH: block.imagePosH ?? null,
          imagePosV: block.imagePosV ?? null,
          imageRotDeg: block.imageRotDeg ?? null,
          imageAlt: block.imageAlt ?? null,
          imageLink: block.imageLink ?? null,
          imageHlink: block.imageHlink ?? null,
          imageNoHlink: block.imageNoHlink ?? false,
          imageFlipH: block.imageFlipH ?? false,
          imageFlipV: block.imageFlipV ?? false,
          imageBorder: block.imageBorder ?? null,
          table: displayTable(block.table ?? null, rowCapTwips, budget, options),
          fieldDisplay: block.fieldDisplay ?? null,
          diagramDisplay: block.diagramDisplay ?? null,
          decorative: block.decorative ?? false,
          ruleColorHex: block.ruleColorHex ?? null,
          ruleThicknessPx: block.ruleThicknessPx ?? null,
          ruleWidthPx: block.ruleWidthPx ?? null,
          brokenImage: block.brokenImage ?? false,
          invisibleMarker: block.invisibleMarker ?? false,
          anchorLine: block.anchorLine
            ? {
                styleId: block.anchorLine.styleId ?? null,
                ...formatAttrs(block.anchorLine.format),
                ...(block.anchorLine.clear ? { clear: block.anchorLine.clear } : {}),
              }
            : null,
          textboxes: block.textboxes ?? null,
          anchorSnapToGrid: block.anchorSnapToGrid ?? null,
          strayRuns: block.strayRuns ?? null,
          strayStyleId: block.strayStyleId ?? null,
          strayIndent: block.strayIndent ?? null,
          strayAlign: block.strayAlign ?? null,
          strayBidi: block.strayBidi ?? null,
          strayList: block.strayList ?? null,
          formulaDisplay: block.formulaDisplay ?? null,
          chartDisplay: block.chartDisplay ?? null,
        },
      }
  }
}

function cellRowSpan(model: TableModel, row: number, cell: number, positions: number[][]): number {
  const current = model.rows[row][cell]
  if (current.vMerge !== 'restart') return 1
  const gridColumn = positions[row][cell]
  let span = 1
  for (let r = row + 1; r < model.rows.length; r++) {
    const index = positions[r].indexOf(gridColumn)
    if (index === -1 || model.rows[r][index].vMerge !== 'continue') break
    span++
  }
  return span
}

const cellBorderPx = borderDrawnPx

/** Inner clip-box height (twips) for cells of hRule="exact" rows — Word clips overflow
 *  instead of growing the row. null = not exact, or the cell spans rows (its clip height
 *  would be the sum of the spanned rows; not handled yet). */
/** collapsed left/right line widths (drawn px) a cell's text inset must absorb, the
 *  neighbours' lines included; null when both sides fall back to the table-level default */
export function collapsedCellBw(
  row: TableModel['rows'][number],
  index: number,
): { l?: number; r?: number } | null {
  const cell = row[index]
  const own = effectiveCellBorders(cell)
  const l = collapsedEdgePx(own?.left, effectiveCellBorders(row[index - 1] ?? {})?.right)
  const r = collapsedEdgePx(own?.right, effectiveCellBorders(row[index + 1] ?? {})?.left)
  if (l === undefined && r === undefined) return null
  return { ...(l !== undefined ? { l } : {}), ...(r !== undefined ? { r } : {}) }
}

export function cellClipTwips(
  model: TableModel,
  rowIndex: number,
  cell: TableCell,
  rowSpan: number,
): number | null {
  if (rowSpan > 1 || model.rowHeightRules?.[rowIndex] !== 'exact') return null
  const h = model.rowHeightsTwips?.[rowIndex]
  if (!h) return null
  // the bottom margin sits below the declared height (rowHeightCss), the top one inside
  const padTop = cell.cellMarTwips?.top ?? model.cellMarTwips?.top ?? 0
  // collapsed borders straddle the row edges: half of each eats into the row height
  const lines = effectiveCellBorders(cell)
  const bTop = lines?.top ?? (rowIndex === 0 ? model.borders?.top : model.borders?.insideH)
  const bBottom =
    lines?.bottom ??
    (rowIndex === model.rows.length - 1 ? model.borders?.bottom : model.borders?.insideH)
  const borderTwips = Math.round(((cellBorderPx(bTop) + cellBorderPx(bBottom)) / 2) * 15)
  return Math.max(0, h - padTop - borderTwips)
}

/** free side beside a text-anchored float below which Word's side text is only word fragments */
const FLOAT_SIDE_MIN_TWIPS = 1440
/** a w:tblpY band under one 12pt line hosts no anchor line (probe 2026-11-26: w:tblpY="1") */
const FLOAT_BAND_MIN_TWIPS = 240
/** side room under 0.25in takes no word; with more, a fitting word sits beside a w:tblpY="1" table (truths L853) */
const FLOAT_WORD_ROOM_MIN_TWIPS = 360

/** Word's per-line "next word fits" test beside a float (truths L858) passes
 *  trivially when the flow up to the next table has no words — blank or
 *  whitespace paragraphs and pictures narrower than the room — so the float
 *  keeps wrapping them; the 1in minimum only approximates the word test.
 *  Blank lines alone do not qualify: nothing visible sits beside the float and
 *  the inline flow places the next table where Word does (corpus gate) */
function floatSideWordless(followers: Block[], roomTwips: number): boolean {
  const fits = (widthPx: number | undefined) => (widthPx ?? Infinity) * 15 <= roomTwips
  let picture = false
  for (const b of followers) {
    if (b.hidden) continue
    if (b.type === 'table') {
      // a floating table is no flow stop: the paragraphs after it still wrap
      if (b.table?.floatPos) continue
      return picture
    }
    if (b.type === 'image') {
      if (!fits(b.imageWidthPx)) return false
      picture = true
      continue
    }
    if (b.type === 'passthrough') return false
    for (const r of b.runs ?? []) {
      if (r.text.trim() !== '') return false
      if (r.image && !r.image.rule) {
        if (!fits(r.image.widthPx)) return false
        picture = true
      }
    }
  }
  return picture
}

export function tableModelToPmNode(
  model: TableModel,
  docxIndex: number | null = null,
  blockRevision: Block['blockRevision'] | null = null,
  rowCapTwips: number | null = null,
  availTwips: number | null = null,
  fitTwips: number | null = null,
  paperTwips: number | null = null,
  legacyIndent = false,
  defaults?: RunDefaults,
  followers: Block[] = [],
): PmNode {
  if (rowCapTwips != null) model = capTableRowHeights(model, rowCapTwips)
  const resolved = resolveTableWidth(
    model,
    availTwips != null
      ? { avail: availTwips, fit: fitTwips ?? availTwips, paper: paperTwips ?? availTwips }
      : null,
    { legacyIndent, defaults },
  )
  model = resolved.model
  const positions = model.rows.map((row) => {
    let column = 0
    return row.map((cell) => {
      const at = column
      column += cell.colSpan ?? 1
      return at
    })
  })
  // The restart cells' rowspans occupy their columns in the rows below; a
  // merged-away cell a rowspan already accounts for needs no node (the
  // rowspan stands in for it), while any other merged-away cell is a grid
  // hole the editor's table plugin would otherwise "repair" by appending a
  // cell — shifting every later cell of the row. Those holes become inert
  // placeholders instead (see the cell emission below).
  const rowSpans = model.rows.map((row, rowIndex) =>
    row.map((_, cellIndex) => cellRowSpan(model, rowIndex, cellIndex, positions)),
  )
  const rowspanCovered = model.rows.map(() => new Set<number>())
  model.rows.forEach((row, rowIndex) => {
    row.forEach((cell, cellIndex) => {
      const span = rowSpans[rowIndex]![cellIndex]!
      if (span <= 1) return
      const start = positions[rowIndex]![cellIndex]!
      const width = cell.colSpan ?? 1
      for (let below = rowIndex + 1; below < rowIndex + span; below++) {
        for (let column = start; column < start + width; column++) {
          rowspanCovered[below]?.add(column)
        }
      }
    })
  })
  // Every merged-away cell's own model, so pmTableToModel can rebuild it
  // instead of inheriting the restart cell's style (which lost its rawTcPr,
  // textDirection and hidden text)
  const continuationRecords: Array<{ row: number; column: number; cell: TableCell }> = []
  // 1 px = 15 twips (96dpi); use real values when absolute grid widths exist, fall back to percentage approximation otherwise.
  // No px floor on real grids: form grids hold dozens of sliver columns that only sit inside spanned cells
  const widthPx = model.colWidthsTwips
    ? model.colWidthsTwips.map((width) => Math.max(1, Math.round(width / 15)))
    : model.colWidthsPct?.map((width) => Math.max(24, Math.round(width * 6.24)))
  const hasHeaderRow =
    model.rows.length > 1 &&
    model.rows[0].every((cell) => cell.bold || effectiveCellFill(cell) !== undefined)
  // w:tblpPr tables taller than any single page cannot float: Word flows/splits
  // them across pages, while the zero-flow-height float model collapses the
  // whole document to one page (137-row glossary, LO batch2 sample 0219).
  // Minimum height = one 12pt line per row; 12960 twips ≈ the shortest common
  // usable page (Letter, 1in margins).
  const minHeightTwips = model.rows.reduce(
    (sum, _row, i) => sum + Math.max(model.rowHeightsTwips?.[i] ?? 0, 240),
    0,
  )
  const tblFloatSource = model.floatSide ?? null
  // Word splits text-anchored floating tables across page boundaries instead of
  // pushing them whole; a float that leaves less than ~1in beside it hosts a
  // few word fragments at most (Word probe 2026-09-04), so flowing it inline
  // reproduces the split and stops the push from opening a near-blank page
  // (prod100r4/68). It also keeps the next block's line boxes, which CSS drops
  // below a float they cannot sit beside, from turning that block into one
  // float-spanning over-page line that clips away a page of content (SAS
  // batch 2 sample 028). Only the subset that STARTS at the column's left edge
  // (within ~1in of the paper edge for page anchors, at the margin otherwise):
  // inline flow reproduces its geometry, while a mid-page X keeps the
  // clamped-float rendering (#1111 cap-table corpus).
  const sideRoom = tableFloatSideRoom(
    model.floatPos,
    model.colWidthsTwips?.reduce((a, b) => a + b, 0) ?? 0,
    fitTwips,
  )
  // a short table hung a positive w:tblpY below its anchor keeps floating: Word
  // fills that band with the anchor paragraph's lines, which only the float
  // (shape-outside inset) reproduces. Not a band under one line above a
  // numeric-X table that leaves no word room: nothing sits above or beside it
  const bandTwips = model.floatPos?.yTwips ?? 0
  const lineless =
    bandTwips < FLOAT_BAND_MIN_TWIPS &&
    model.floatPos?.xSpec == null &&
    sideRoom != null &&
    sideRoom.roomTwips < FLOAT_WORD_ROOM_MIN_TWIPS
  const bandFloat = bandTwips > 0 && !lineless && minHeightTwips <= 6480
  const floatNoSideRoom =
    (model.floatPos?.vertAnchor ?? 'text') === 'text' &&
    sideRoom != null &&
    sideRoom.leftEdge &&
    sideRoom.roomTwips < FLOAT_SIDE_MIN_TWIPS &&
    !bandFloat &&
    !floatSideWordless(followers, sideRoom.roomTwips)
  const tblFloatSuppressed = tblFloatSource !== null && (minHeightTwips > 12960 || floatNoSideRoom)
  const tblFloat = tblFloatSuppressed ? null : tblFloatSource
  const table: PmNode = {
    type: 'docTable',
    attrs: {
      docxIndex,
      blockRevision,
      // table-layout: allow — the model's grid carried to the node as is
      colWidthsPct: model.colWidthsPct ?? null,
      // never narrower than the grid: Word's autofit columns hold their widest
      // line with zero slack, so rounding the table down wraps that line
      widthPx:
        !model.widthPct && model.colWidthsTwips && widthPx
          ? Math.max(
              widthPx.length,
              Math.ceil(model.colWidthsTwips.reduce((sum, width) => sum + width, 0) / 15 - 1e-6),
            )
          : null,
      widthPct: model.widthPct ?? null,
      tblWidth: model.preferredWidth ?? null,
      tblWidthEdited: false,
      cellMar: model.cellMarTwips ?? null,
      cellSpacingTwips: model.cellSpacingTwips ?? null,
      tblFill: model.fill ?? null,
      cellMarEdited: false,
      borders: model.borders ?? null,
      bordersFromStyle: model.bordersFromStyle ?? false,
      tblRowBandSize: model.rowBandSize ?? null,
      tblAlign: model.align ?? null,
      tblFloat,
      tblFloatSource,
      tblFloatSuppressed,
      tblFloatXTwips: model.floatPos?.xTwips ?? null,
      tblFloatYTwips: model.floatPos?.yTwips ?? null,
      tblFloatHorzAnchor: model.floatPos?.horzAnchor ?? null,
      tblFloatVertAnchor: model.floatPos?.vertAnchor ?? null,
      tblFloatXSpec: model.floatPos?.xSpec ?? null,
      tblFloatYSpec: model.floatPos?.ySpec ?? null,
      tblFloatDistance: model.floatPos?.distanceTwips ?? null,
      tblFloatWidthPx:
        tblFloatSource && widthPx ? widthPx.reduce((sum, width) => sum + width, 0) : null,
      tblFloatEdited: false,
      tblAutoFit: model.autoFit ?? (model.autoLayout ? 'contents' : 'fixed'),
      tblAutoFitEdited: false,
      tblFixedLayout: model.fixedLayout ?? false,
      tblDrawFixed: model.drawFixed ?? false,
      tblDxaWidth: model.dxaWidth ?? false,
      tblOverWide: resolved.overWide,
      // w:tblpPr supersedes w:tblInd: a float keeps only the legacy cell-margin hang
      indentTwips:
        tblFloat && !(legacyIndent && marginHungFloat(model)) ? null : (model.indentTwips ?? null),
      tblStyleId: model.tblStyleId ?? null,
      tblLook: model.tableLook ?? null,
      tblLookEdited: false,
      bidiVisual: model.bidiVisual ?? false,
      tblCaption: model.caption ?? null,
      tblDescription: model.description ?? null,
      tblAltEdited: false,
      tblPrChange: model.tblPrChange ?? null,
      tblGridChange: model.tblGridChange ?? null,
      originalStructure: null,
      originalFormatting: null,
      // merged-away (vMerge continue) cells have no node of their own: their
      // own tcPr bytes and hidden text ride here, keyed row:column
      continuationCells: null,
    },
    content: model.rows.map((row, rowIndex) => ({
      type: 'docTableRow',
      attrs: {
        heightTwips: model.rowHeightsTwips?.[rowIndex] ?? null,
        heightRule: model.rowHeightRules?.[rowIndex] ?? null,
        repeatHeader: model.repeatHeaderRows?.[rowIndex] ?? false,
        repeatHeaderEdited: false,
        cantSplit: model.rowCantSplit?.[rowIndex] ?? false,
        cantSplitEdited: false,
        rawTrPr: model.rawTrPrs?.[rowIndex] ?? null,
        rowRevision: model.rowRevisions?.[rowIndex] ?? null,
        trPrChange: model.rowPrChanges?.[rowIndex] ?? null,
        rawTblPrEx: model.rawTblPrExs?.[rowIndex] ?? null,
        tblPrExChange: model.rowTblPrExChanges?.[rowIndex] ?? null,
      },
      content: row.flatMap((cell, cellIndex): PmNode[] => {
        const start = positions[rowIndex][cellIndex]
        if (cell.vMerge === 'continue') {
          continuationRecords.push({ row: rowIndex, column: start, cell })
          // a rowspan already stands in for this column: no node needed
          if (rowspanCovered[rowIndex]?.has(start)) return []
          // the grid hole needs an inert placeholder so the editor's table
          // plugin keeps the row's columns aligned instead of appending a
          // cell at the row's end and regenerating the table
          return [
            {
              type: hasHeaderRow && rowIndex === 0 ? 'docTableHeader' : 'docTableCell',
              attrs: {
                colspan: cell.colSpan ?? 1,
                rowspan: 1,
                // the column-resize plugin fills a missing colwidth from the
                // rendered grid, so the build must spell it the same way or the
                // signature never matches after load
                colwidth: widthPx ? widthPx.slice(start, start + (cell.colSpan ?? 1)) : null,
                mergeGap: true,
                gridGap: true,
              },
              content: cellContentNodes({ ...cell, paras: [''], richParas: undefined }),
            },
          ]
        }
        const colspan = cell.colSpan ?? 1
        const rowspan = cellRowSpan(model, rowIndex, cellIndex, positions)
        return [
          {
            type: hasHeaderRow && rowIndex === 0 ? 'docTableHeader' : 'docTableCell',
            attrs: {
              colspan,
              rowspan,
              clipHeightTwips: cellClipTwips(model, rowIndex, cell, rowspan),
              colwidth: widthPx ? widthPx.slice(start, start + colspan) : null,
              gridGap: cell.gridGap ?? false,
              cellMar: cell.cellMarTwips ?? null,
              textDirection: cell.textDirection ?? null,
              noWrap: cell.noWrap ?? null,
              fitText: cell.fitText ?? null,
              hideMark: cell.hideMark ?? false,
              widthPct: cell.widthPct ?? false,
              tcPrEdited: false,
              fill: cell.fill ?? null,
              styleFill: cell.styleFill ?? null,
              styleBorders: cell.styleBorders ?? null,
              color: cell.styleColor ?? null,
              bold: cell.styleBold ?? false,
              align: cell.align ?? null,
              vAlign: cell.vAlign ?? null,
              borders: cell.borders ?? null,
              collapsedBw: collapsedCellBw(row, cellIndex),
              rawTcPr: cell.rawTcPr ?? null,
              permEditable: cell.permEditable ?? false,
              cellRevision: cell.cellRevision ?? null,
              tcPrChange: cell.tcPrChange ?? null,
              // a merged-away cell has no node: its merge record moves up to the restart cell
              cellMerge: cell.cellMerge ?? mergedAwayRecord(model, rowIndex, cellIndex, positions),
            },
            content: cellContentNodes(cell),
          },
        ]
      }),
    })),
  }
  table.attrs!.continuationCells =
    continuationRecords.length > 0 ? JSON.stringify(continuationRecords) : null
  table.attrs!.originalStructure = tableStructureSignature(table)
  table.attrs!.originalFormatting = tableFormattingSignature(table)
  return table
}

/** cell paragraphs with nested tables (read-only atoms) spliced in at their anchors */
function cellContentNodes(cell: TableCell): PmNode[] {
  const paraNodes: PmNode[] = (
    cell.richParas?.length
      ? cell.richParas
      : (cell.paras.length > 0 ? cell.paras : ['']).map((text) => ({
          align: cell.align,
          runs: text === '' ? [] : [{ text, bold: cell.bold, color: cell.color }],
        }))
  ).map((paragraph) => {
    const list = 'list' in paragraph ? paragraph.list : undefined
    const styleId = ('styleId' in paragraph ? paragraph.styleId : undefined) ?? null
    // bookmark names ride the paragraph attrs so pmTableToModel can carry them
    // back into the save model (the regenerated cell XML re-emits the anchors)
    const bookmarks = 'bookmarks' in paragraph ? paragraph.bookmarks : undefined
    const hiddenBookmarks = 'hiddenBookmarks' in paragraph ? paragraph.hiddenBookmarks : undefined
    const commentStarts = 'commentStarts' in paragraph ? paragraph.commentStarts : undefined
    const commentEnds = 'commentEnds' in paragraph ? paragraph.commentEnds : undefined
    const bookmarkAttrs = {
      ...(bookmarks?.length ? { bookmarks } : {}),
      ...(hiddenBookmarks?.length ? { hiddenBookmarks } : {}),
      ...(commentStarts?.length ? { commentStarts } : {}),
      ...(commentEnds?.length ? { commentEnds } : {}),
      ...('pPrChange' in paragraph && paragraph.pPrChange
        ? { pPrChange: paragraph.pPrChange }
        : {}),
    }
    return list
      ? {
          type: 'docListItem',
          attrs: {
            ...formatAttrs(paragraph, paragraph.runs),
            styleId,
            ...bookmarkAttrs,
            kind: list.kind,
            numId: list.numId,
            ilvl: list.ilvl,
          },
          content: runsToInline(paragraph.runs),
        }
      : {
          type: 'docParagraph',
          attrs: { ...formatAttrs(paragraph, paragraph.runs), styleId, ...bookmarkAttrs },
          content: runsToInline(paragraph.runs),
        }
  })
  // fidelity on save comes from the outer table's bytes; reverse insertion keeps anchors valid
  const inserts: Array<{ at: number; node: PmNode }> = []
  const nested = cell.nestedTables ?? []
  for (let i = 0; i < nested.length; i++) {
    inserts.push({
      at: Math.min(cell.nestedTableAnchors?.[i] ?? paraNodes.length, paraNodes.length),
      node: { type: 'docNestedTable', attrs: { model: nested[i] } },
    })
  }
  // anchored shapes/textboxes (display-only): a zero-width float strut before
  // each group's anchor paragraph, so the boxes' positionV offsets resolve from
  // that paragraph like Word and the row grows to max(text, boxes)
  const boxes = cell.anchoredBoxes ?? []
  const boxXml = new Map(boxes.map((box, i) => [box, cell.anchoredBoxXml?.[i] ?? null]))
  const boxGroups = new Map<number, TextboxDisplay[]>()
  for (let i = 0; i < boxes.length; i++) {
    const at = Math.min(cell.anchoredBoxAnchors?.[i] ?? 0, paraNodes.length)
    const group = boxGroups.get(at)
    if (group) group.push(boxes[i])
    else boxGroups.set(at, [boxes[i]])
  }
  for (const [at, group] of boxGroups) {
    const split = splitCellBoxGroup(group)
    for (const boxes of split) {
      // the source is the paragraph's drawings together: boxes parted from each other have none
      const xml = boxes.map((box) => (split.length === 1 ? (boxXml.get(box) ?? null) : null))
      inserts.push({
        at,
        node: {
          type: 'docCellBoxes',
          attrs: xml.some((source) => source !== null) ? { boxes, xml } : { boxes },
        },
      })
    }
  }
  const content = [...paraNodes]
  inserts.sort((a, b) => a.at - b.at)
  for (let i = inserts.length - 1; i >= 0; i--) {
    content.splice(inserts[i].at, 0, inserts[i].node)
  }
  return content
}

export function tableStructureSignature(table: PmNode): string {
  return JSON.stringify({
    widths: table.attrs?.colWidthsPct ?? null,
    widthPx: table.attrs?.widthPx ?? null,
    widthPct: table.attrs?.widthPct ?? null,
    tblWidth: table.attrs?.tblWidth ?? null,
    tblWidthEdited: table.attrs?.tblWidthEdited ?? false,
    autoFit: table.attrs?.tblAutoFit ?? null,
    autoFitEdited: table.attrs?.tblAutoFitEdited ?? false,
    cellMar: table.attrs?.cellMar ?? null,
    cellMarEdited: table.attrs?.cellMarEdited ?? false,
    tblStyle: table.attrs?.tblStyleId ?? null,
    tblAlign: table.attrs?.tblAlign ?? null,
    tblFloat: table.attrs?.tblFloat ?? null,
    tblFloatXTwips: table.attrs?.tblFloatXTwips ?? null,
    tblFloatYTwips: table.attrs?.tblFloatYTwips ?? null,
    tblFloatHorzAnchor: table.attrs?.tblFloatHorzAnchor ?? null,
    tblFloatVertAnchor: table.attrs?.tblFloatVertAnchor ?? null,
    tblFloatDistance: table.attrs?.tblFloatDistance ?? null,
    tblFloatEdited: table.attrs?.tblFloatEdited ?? false,
    tblLook: table.attrs?.tblLook ?? null,
    tblLookEdited: table.attrs?.tblLookEdited ?? false,
    bidiVisual: table.attrs?.bidiVisual ?? false,
    bidiVisualEdited: table.attrs?.bidiVisualEdited ?? false,
    tblCaption: table.attrs?.tblCaption ?? null,
    tblDescription: table.attrs?.tblDescription ?? null,
    tblAltEdited: table.attrs?.tblAltEdited ?? false,
    tblPrChange: table.attrs?.tblPrChange ?? null,
    tblGridChange: table.attrs?.tblGridChange ?? null,
    rows: (table.content ?? []).map((row) => [
      row.attrs?.heightTwips ?? null,
      row.attrs?.heightRule ?? null,
      row.attrs?.repeatHeader ?? false,
      row.attrs?.repeatHeaderEdited ?? false,
      row.attrs?.cantSplit ?? false,
      row.attrs?.cantSplitEdited ?? false,
      // accepting/rejecting revisions strips records from trPr/tcPr: include them in the signature to trigger regeneration (works for empty rows too)
      row.attrs?.rawTrPr ?? null,
      row.attrs?.rowRevision ?? null,
      row.attrs?.trPrChange ?? null,
      row.attrs?.rawTblPrEx ?? null,
      row.attrs?.tblPrExChange ?? null,
      ...(row.content ?? []).map((cell) => [
        cell.type,
        cell.attrs?.colspan ?? 1,
        cell.attrs?.rowspan ?? 1,
        cell.attrs?.colwidth ?? null,
        cell.attrs?.fill ?? null,
        cell.attrs?.color ?? null,
        cell.attrs?.bold ?? false,
        cell.attrs?.align ?? null,
        cell.attrs?.vAlign ?? null,
        cell.attrs?.borders ?? null,
        cell.attrs?.rawTcPr ?? null,
        cell.attrs?.cellRevision ?? null,
        cell.attrs?.tcPrChange ?? null,
        cell.attrs?.cellMerge ?? null,
        cell.attrs?.textDirection ?? null,
        cell.attrs?.cellMar ?? null,
        cell.attrs?.noWrap ?? null,
        cell.attrs?.fitText ?? null,
        cell.attrs?.tcPrEdited ?? false,
        cell.attrs?.widthPct ?? false,
      ]),
    ]),
  })
}

function inlineFormattingSignature(content: PmNode[] | undefined): string[] {
  const styles: string[] = []
  for (const node of content ?? []) {
    // the schema re-sorts marks by rank on load, so the parse-side order must not count
    // a picture adds no text, so one placed next to another must count on its
    // own, and a resized one must regenerate the cell (its drawing carries the size)
    const atom = node.type === 'docInlineImage'
    const style =
      node.type === 'text'
        ? JSON.stringify(
            [...(node.marks ?? [])]
              .sort((a, b) => a.type.localeCompare(b.type))
              .map((mark) => [mark.type, mark.attrs ?? null]),
          )
        : atom
          ? JSON.stringify([
              node.type,
              node.attrs?.widthPx ?? null,
              node.attrs?.heightPx ?? null,
              // a link made, renamed or broken, and bytes read again, rewrite the drawing
              node.attrs?.link ?? null,
              String(node.attrs?.xml ?? '').length,
              String(node.attrs?.dataUrl ?? '').length,
            ])
          : node.type
    if (atom || styles[styles.length - 1] !== style) styles.push(style)
  }
  return styles
}

export function tableFormattingSignature(table: PmNode): string {
  return JSON.stringify(
    (table.content ?? []).map((row) =>
      (row.content ?? []).map((cell) =>
        (cell.content ?? []).map((paragraph) => [
          normalizedFormat(nodeFormat(paragraph)),
          // a style-only edit must regenerate too: without this the
          // unchanged-formatting path would freeze the paragraph's old style
          paragraph.attrs?.styleId ?? null,
          nodeBookmarks(paragraph, 'bookmarks') ?? null,
          nodeBookmarks(paragraph, 'hiddenBookmarks') ?? null,
          nodeBookmarks(paragraph, 'commentStarts') ?? null,
          nodeBookmarks(paragraph, 'commentEnds') ?? null,
          // list toggles must force regeneration (the text patch keeps old pPr)
          paragraph.type === 'docListItem'
            ? [paragraph.attrs?.kind, paragraph.attrs?.numId, paragraph.attrs?.ilvl]
            : null,
          inlineFormattingSignature(paragraph.content),
        ]),
      ),
    ),
  )
}

function paragraphText(node: PmNode): string {
  return inlineToRuns(node.content ?? [])
    .map((run) => run.text)
    .join('')
}

/** the block's bytes with its whole-block revision dropped: a w:ins / w:del
 *  wrapper around the block unwraps; a picture paragraph whose runs and mark
 *  carry the change (Word's form) loses the markers, its content kept */
function unwrapBlockRevisionXml(xml: string, kind?: 'ins' | 'del'): string {
  const match = /^<w:(ins|del)\b[^>]*>([\s\S]*)<\/w:\1>$/.exec(xml)
  if (match) {
    if (match[1] === 'ins') return match[2]
    // a deletion that stays is text again
    return liveTextOfDeletedBlock(match[2])
  }
  return kind ? dropPictureParagraphRevision(xml, kind) : xml
}

/** Convert native table cells back to the physical OOXML-style TableModel grid. */
export function pmTableToModel(table: PmNode): TableModel {
  type ActiveSpan = {
    remaining: number
    span: number
    cell: Omit<TableModel['rows'][number][number], 'paras'>
    // tracked-change records live on the restart cell (the merged-away cells
    // have no node the editor could accept or reject)
    trackedCellMerge: unknown
    trackedTcPrChange: unknown
    // the hoisted merge record is written once, on the first merged-away cell
    first: boolean
  }
  const rangeEnds = { commentStarts: new Set<string>(), commentEnds: new Set<string>() }
  let active = new Map<number, ActiveSpan>()
  const rows: TableModel['rows'] = []
  let maximumColumns = 0

  // the merged-away cells the build carried (row:column -> their own model):
  // rebuilding them from the restart cell's style lost their tcPr bytes,
  // textDirection and hidden text
  const continuationCells = new Map<string, TableCell>()
  const serializedContinuations = table.attrs?.continuationCells
  if (typeof serializedContinuations === 'string') {
    try {
      const records = JSON.parse(serializedContinuations) as Array<{
        row?: unknown
        column?: unknown
        cell?: unknown
      }>
      for (const record of records) {
        if (
          typeof record?.row === 'number' &&
          typeof record.column === 'number' &&
          record.cell &&
          typeof record.cell === 'object'
        ) {
          continuationCells.set(record.row + ':' + record.column, record.cell as TableCell)
        }
      }
    } catch {
      // a malformed record only costs the continuation styles, not the table
    }
  }
  // A structural edit makes the row/column positions the records are keyed by
  // stale: rebuild the merged-away cells the old way (restart-cell style) rather
  // than injecting one into a row the edit moved it out of.
  const layoutUntouched =
    typeof table.attrs?.originalStructure !== 'string' ||
    table.attrs.originalStructure === tableStructureSignature(table)
  if (!layoutUntouched) continuationCells.clear()
  const rowHeightsTwips: Array<number | null> = []
  const rowHeightRules: NonNullable<TableModel['rowHeightRules']> = []
  const repeatHeaderRows: Array<boolean | null> = []
  const rowCantSplit: Array<boolean | null> = []
  const rawTrPrs: Array<string | null> = []
  const rowRevisions: TableModel['rowRevisions'] = []
  const rowPrChanges: Array<PropChangeInfo | null> = []
  const rawTblPrExs: Array<string | null> = []
  const rowTblPrExChanges: Array<PropChangeInfo | null> = []
  for (const [rowIndex, rowNode] of (table.content ?? []).entries()) {
    rowHeightsTwips.push((rowNode.attrs?.heightTwips as number | null) ?? null)
    rowHeightRules.push(
      (rowNode.attrs?.heightRule as NonNullable<TableModel['rowHeightRules']>[number]) ?? null,
    )
    repeatHeaderRows.push(
      rowNode.attrs?.repeatHeaderEdited || table.attrs?.docxIndex == null
        ? !!rowNode.attrs?.repeatHeader
        : null,
    )
    rowCantSplit.push(
      rowNode.attrs?.cantSplitEdited || table.attrs?.docxIndex == null
        ? !!rowNode.attrs?.cantSplit
        : null,
    )
    rawTrPrs.push((rowNode.attrs?.rawTrPr as string | null) ?? null)
    rowRevisions.push(
      (rowNode.attrs?.rowRevision as NonNullable<TableModel['rowRevisions']>[number]) ?? null,
    )
    rowPrChanges.push((rowNode.attrs?.trPrChange as PropChangeInfo | null) ?? null)
    rawTblPrExs.push((rowNode.attrs?.rawTblPrEx as string | null) ?? null)
    rowTblPrExChanges.push((rowNode.attrs?.tblPrExChange as PropChangeInfo | null) ?? null)
    const entries: Array<{ column: number; cell: TableModel['rows'][number][number] }> = []
    const occupied = new Set<number>()
    for (const [column, span] of active) {
      const original = continuationCells.get(rowIndex + ':' + column)
      const merged = original && (original.colSpan ?? 1) === span.span ? original : undefined
      // null = the editor accepted (strip the record), an object = still pending;
      // only an absent attr leaves the build-time record in place
      const tracked = (value: unknown, fallback: unknown): unknown =>
        value === null ? null : value !== undefined ? value : fallback
      entries.push({
        column,
        cell: {
          ...(merged ?? span.cell),
          paras: merged?.paras?.length ? merged.paras : [''],
          ...(merged?.richParas?.length ? { richParas: merged.richParas } : {}),
          // tracked-change records of a merged-away cell live on the restart
          // cell (it is the only one with a node the editor can accept or
          // reject): follow the restart cell's current state, never the
          // build-time snapshot
          ...(merged
            ? {
                cellMerge: (span.first
                  ? tracked(span.trackedCellMerge, merged.cellMerge)
                  : null) as TableCell['cellMerge'],
                tcPrChange: tracked(
                  span.trackedTcPrChange,
                  merged.tcPrChange,
                ) as TableCell['tcPrChange'],
              }
            : {}),
          colSpan: span.span > 1 ? span.span : undefined,
          vMerge: 'continue',
        },
      })
      for (let i = 0; i < span.span; i++) occupied.add(column + i)
    }

    const added = new Map<number, ActiveSpan>()
    let cursor = 0
    for (const cellNode of rowNode.content ?? []) {
      if (cellNode.attrs?.mergeGap) {
        // the inert stand-in for a merged-away cell: emit its column as a
        // vMerge continuation so a formatting edit (which clears the positional
        // records, see layoutUntouched) can never make the row lose a column
        // and shift the cells after it. On an untouched layout the original
        // record restores the orphan's own tcPr and hidden text; after an edit
        // the empty cell keeps the grid width, as Word keeps the row.
        while (occupied.has(cursor)) cursor++
        const gap = Math.max(1, Number(cellNode.attrs?.colspan) || 1)
        const record = continuationCells.get(rowIndex + ':' + cursor)
        const merged = record && (record.colSpan ?? 1) === gap ? record : undefined
        entries.push({
          column: cursor,
          cell: {
            ...(merged ?? {}),
            paras: merged?.paras?.length ? merged.paras : [''],
            ...(merged?.richParas?.length ? { richParas: merged.richParas } : {}),
            colSpan: gap > 1 ? gap : undefined,
            vMerge: 'continue',
          },
        })
        for (let i = 0; i < gap; i++) occupied.add(cursor + i)
        cursor += gap
        continue
      }
      while (occupied.has(cursor)) cursor++
      const colspan = Math.max(1, Number(cellNode.attrs?.colspan) || 1)
      const rowspan = Math.max(1, Number(cellNode.attrs?.rowspan) || 1)
      const style = {
        fill: (cellNode.attrs?.fill as string | null) ?? undefined,
        color: (cellNode.attrs?.color as string | null) ?? undefined,
        bold: cellNode.attrs?.bold ? true : undefined,
        align: (cellNode.attrs?.align as TableModel['rows'][number][number]['align']) ?? undefined,
        vAlign: (cellNode.attrs?.vAlign as TableCell['vAlign'] | null) ?? undefined,
        borders: (cellNode.attrs?.borders as TableCell['borders'] | null) ?? undefined,
        rawTcPr: (cellNode.attrs?.rawTcPr as string | null) ?? undefined,
        // null reaches the writer only while the raw bytes still carry the record (= accepted)
        tcPrChange: propChangeField(
          cellNode.attrs?.tcPrChange,
          cellNode.attrs?.rawTcPr,
          'w:tcPrChange',
        ),
        cellMerge: propChangeField(
          cellNode.attrs?.cellMerge,
          cellNode.attrs?.rawTcPr,
          'w:cellMerge',
        ),
        gridGap: cellNode.attrs?.gridGap ? true : undefined,
        widthPct: cellNode.attrs?.widthPct ? true : undefined,
        // edited tcPr groups are written from the attrs; a null direction / margin
        // set means "explicitly horizontal" / "same as the table" (element removed)
        ...(cellNode.attrs?.tcPrEdited || table.attrs?.docxIndex == null
          ? {
              tcPrEdited: true,
              textDirection:
                (cellNode.attrs?.textDirection as TableCell['textDirection']) ?? 'lrTb',
              cellMarTwips: (cellNode.attrs?.cellMar as TableCell['cellMarTwips']) ?? {},
              noWrap: !!cellNode.attrs?.noWrap,
              fitText: !!cellNode.attrs?.fitText,
            }
          : {}),
      }
      const cellParas = (cellNode.content ?? []).filter(
        (n) => n.type === 'docParagraph' || n.type === 'docListItem',
      )
      // nested tables round-trip with the model: text edits use the surgical patch, structural regeneration emits the whole table (nested tables no longer dropped)
      const nestedModels: TableModel[] = []
      const nestedAnchors: number[] = []
      let paraCount = 0
      const cellBoxes: TextboxDisplay[] = []
      const cellBoxAnchors: number[] = []
      const cellBoxXml: (string | null)[] = []
      for (const n of cellNode.content ?? []) {
        if (n.type === 'docParagraph' || n.type === 'docListItem') paraCount++
        else if (n.type === 'docNestedTable' && n.attrs?.model) {
          nestedModels.push(n.attrs.model as TableModel)
          nestedAnchors.push(paraCount)
        } else if (n.type === 'docCellBoxes' && Array.isArray(n.attrs?.boxes)) {
          const xml = n.attrs.xml as (string | null)[] | null | undefined
          for (const [i, box] of (n.attrs.boxes as TextboxDisplay[]).entries()) {
            cellBoxes.push(box)
            cellBoxAnchors.push(paraCount)
            cellBoxXml.push(xml?.[i] ?? null)
          }
        }
      }
      entries.push({
        column: cursor,
        cell: {
          ...style,
          paras: cellParas.map(paragraphText),
          richParas: cellParas.map((paragraph) => {
            const bookmarks = nodeBookmarks(paragraph, 'bookmarks')
            const hiddenBookmarks = nodeBookmarks(paragraph, 'hiddenBookmarks')
            const resolution = cellParagraphResolution(paragraph)
            // twins of a split paragraph all carry its comment ranges: the first keeps them
            const fresh = (end: 'commentStarts' | 'commentEnds') => {
              const ids = nodeBookmarks(paragraph, end)?.filter((id) => !rangeEnds[end].has(id))
              for (const id of ids ?? []) rangeEnds[end].add(id)
              return ids?.length ? { [end]: ids } : {}
            }
            return {
              ...nodeFormat(paragraph),
              // the cell paragraph's w:pStyle rides along (generate.ts writes it
              // back); without it a style-only edit is lost on regeneration
              ...(paragraph.attrs?.styleId ? { styleId: String(paragraph.attrs.styleId) } : {}),
              ...(paragraph.attrs?.pPrChange
                ? { pPrChange: String(paragraph.attrs.pPrChange) }
                : {}),
              ...(resolution ? { pPrResolution: resolution } : {}),
              // bookmark names opening inside the cell paragraph (REF/TOC anchors
              // would otherwise disappear when the cell rebuilds)
              ...(bookmarks?.length ? { bookmarks } : {}),
              ...(hiddenBookmarks?.length ? { hiddenBookmarks } : {}),
              ...fresh('commentStarts'),
              ...fresh('commentEnds'),
              ...(paragraph.type === 'docListItem' && paragraph.attrs?.numId
                ? {
                    list: {
                      kind: (paragraph.attrs.kind as 'bullet' | 'ordered') ?? 'bullet',
                      numId: String(paragraph.attrs.numId),
                      ilvl: Number(paragraph.attrs.ilvl) || 0,
                    },
                  }
                : {}),
              runs: inlineToRuns(paragraph.content ?? []),
            }
          }),
          ...(nestedModels.length > 0
            ? { nestedTables: nestedModels, nestedTableAnchors: nestedAnchors }
            : {}),
          ...(cellBoxes.length > 0
            ? {
                anchoredBoxes: cellBoxes,
                anchoredBoxAnchors: cellBoxAnchors,
                ...(cellBoxXml.some((source) => source !== null)
                  ? { anchoredBoxXml: cellBoxXml }
                  : {}),
              }
            : {}),
          colSpan: colspan > 1 ? colspan : undefined,
          vMerge: rowspan > 1 ? 'restart' : undefined,
        },
      })
      if (rowspan > 1)
        added.set(cursor, {
          remaining: rowspan - 1,
          span: colspan,
          cell: style,
          trackedCellMerge: cellNode.attrs?.cellMerge,
          trackedTcPrChange: cellNode.attrs?.tcPrChange,
          first: true,
        })
      for (let i = 0; i < colspan; i++) occupied.add(cursor + i)
      cursor += colspan
    }
    // a merged-away cell a rowspan did not stand in for (an orphan
    // continuation) has no node of its own: rebuild it from the record
    for (const [key, cell] of continuationCells) {
      const [recordRow, recordColumn] = key.split(':').map(Number)
      if (recordRow !== rowIndex || recordColumn === undefined) continue
      if (entries.some((entry) => entry.column === recordColumn)) continue
      entries.push({
        column: recordColumn,
        cell: {
          ...cell,
          paras: cell.paras?.length ? cell.paras : [''],
          ...(cell.richParas?.length ? { richParas: cell.richParas } : {}),
          colSpan: (cell.colSpan ?? 1) > 1 ? cell.colSpan : undefined,
          vMerge: 'continue',
        },
      })
      for (let i = 0; i < (cell.colSpan ?? 1); i++) occupied.add(recordColumn + i)
    }
    maximumColumns = Math.max(maximumColumns, occupied.size)
    rows.push(entries.sort((a, b) => a.column - b.column).map((entry) => entry.cell))

    const next = new Map<number, ActiveSpan>()
    for (const [column, span] of active) {
      // the hoisted merge record is written once, on the first merged-away cell
      if (span.remaining > 1)
        next.set(column, {
          ...span,
          remaining: span.remaining - 1,
          cell: { ...span.cell, cellMerge: undefined },
          first: false,
        })
    }
    for (const [column, span] of added) next.set(column, span)
    active = next
  }

  const firstRow = table.content?.[0]?.content ?? []
  const { colWidthsPct, colWidthsTwips } = gridFromEditorColumns(
    firstRow.flatMap((cell) => (cell.attrs?.colwidth as number[] | null) ?? []),
    maximumColumns,
    (table.attrs?.colWidthsPct as number[] | null) ?? undefined,
  )
  const tblStyleAttr = table.attrs?.tblStyleId as string | null | undefined
  const isNew = table.attrs?.docxIndex == null
  const tablePropsEdited = (name: string): boolean => isNew || table.attrs?.[name] === true
  const visibleFloat =
    table.attrs?.tblFloat === 'left' || table.attrs?.tblFloat === 'right'
      ? (table.attrs.tblFloat as 'left' | 'right')
      : null
  const suppressedFloat =
    table.attrs?.tblFloatSuppressed &&
    (table.attrs?.tblFloatSource === 'left' || table.attrs?.tblFloatSource === 'right')
      ? (table.attrs.tblFloatSource as 'left' | 'right')
      : null
  const floatSide = visibleFloat ?? suppressedFloat
  const preferredWidth = tablePropsEdited('tblWidthEdited')
    ? savedPreferredWidth(
        table.attrs ?? {},
        colWidthsTwips?.reduce((sum, width) => sum + width, 0),
        maximumColumns,
      )
    : undefined
  const floatPosition =
    floatSide && (table.attrs?.tblFloatXTwips != null || table.attrs?.tblFloatYTwips != null)
      ? {
          xTwips: Number(table.attrs?.tblFloatXTwips) || 0,
          yTwips: Number(table.attrs?.tblFloatYTwips) || 0,
          ...(table.attrs?.tblFloatHorzAnchor
            ? {
                horzAnchor: table.attrs.tblFloatHorzAnchor as NonNullable<
                  TableModel['floatPos']
                >['horzAnchor'],
              }
            : {}),
          ...(table.attrs?.tblFloatVertAnchor
            ? {
                vertAnchor: table.attrs.tblFloatVertAnchor as NonNullable<
                  TableModel['floatPos']
                >['vertAnchor'],
              }
            : {}),
          ...(table.attrs?.tblFloatDistance
            ? {
                distanceTwips: table.attrs.tblFloatDistance as NonNullable<
                  TableModel['floatPos']
                >['distanceTwips'],
              }
            : {}),
        }
      : undefined
  return {
    rows,
    ...(colWidthsPct ? { colWidthsPct } : {}),
    ...(colWidthsTwips ? { colWidthsTwips } : {}),
    ...(table.attrs?.cellSpacingTwips
      ? { cellSpacingTwips: Number(table.attrs.cellSpacingTwips) }
      : {}),
    ...(table.attrs?.tblFill ? { fill: String(table.attrs.tblFill) } : {}),
    ...(rowHeightsTwips.some((h) => h !== null) ? { rowHeightsTwips, rowHeightRules } : {}),
    ...(repeatHeaderRows.some((value) => value !== null) ? { repeatHeaderRows } : {}),
    ...(rowCantSplit.some((value) => value !== null) ? { rowCantSplit } : {}),
    ...(rawTrPrs.some((r) => r !== null) ? { rawTrPrs } : {}),
    ...(rowRevisions.some((revision) => revision !== null) ? { rowRevisions } : {}),
    // the arrays travel whenever a row still carries a record: null entries tell the writer to strip it
    ...(rowPrChanges.some(Boolean) || rawTrPrs.some((r) => r?.includes('<w:trPrChange'))
      ? { rowPrChanges }
      : {}),
    ...(rawTblPrExs.some((r) => r !== null) ? { rawTblPrExs } : {}),
    ...(rowTblPrExChanges.some(Boolean) || rawTblPrExs.some((r) => r?.includes('<w:tblPrExChange'))
      ? { rowTblPrExChanges }
      : {}),
    ...(table.attrs?.tblPrChange !== undefined
      ? { tblPrChange: table.attrs.tblPrChange as PropChangeInfo | null }
      : {}),
    ...(table.attrs?.tblGridChange !== undefined
      ? { tblGridChange: table.attrs.tblGridChange as PropChangeInfo | null }
      : {}),
    // null (cleared) → '' removes explicitly; undefined leaves it alone
    ...(tblStyleAttr !== undefined ? { tblStyleId: tblStyleAttr ?? '' } : {}),
    // explicit only when set ('left' = remove w:jc); null leaves the original
    // tblPr untouched so unmapped w:jc values (e.g. 'start') survive rebuilds
    ...(table.attrs?.tblAlign ? { align: table.attrs.tblAlign as TableModel['align'] } : {}),
    ...(tablePropsEdited('bidiVisualEdited')
      ? { bidiVisual: table.attrs?.bidiVisual === true }
      : {}),
    ...(tablePropsEdited('tblAutoFitEdited')
      ? { autoFit: table.attrs?.tblAutoFit as NonNullable<TableModel['autoFit']> }
      : {}),
    ...(preferredWidth ? { preferredWidth } : {}),
    ...(tablePropsEdited('tblIndentEdited') && !isNew
      ? { indentTwips: Number(table.attrs?.indentTwips) || 0 }
      : {}),
    ...(tablePropsEdited('cellMarEdited') && table.attrs?.cellMar
      ? { cellMarTwips: table.attrs.cellMar as NonNullable<TableModel['cellMarTwips']> }
      : {}),
    ...(tablePropsEdited('tblFloatEdited')
      ? { floatSide, ...(floatPosition ? { floatPos: floatPosition } : {}) }
      : {}),
    // lines the table has from its style are not its own: the save writes none, and an
    // empty set removes any w:tblBorders it had before the style was applied
    ...(table.attrs?.bordersFromStyle === true ||
    (table.attrs?.borders && Object.keys(table.attrs.borders as object).length === 0)
      ? { borders: {} }
      : {}),
    ...(tablePropsEdited('tblLookEdited') && table.attrs?.tblLook
      ? { tableLook: table.attrs.tblLook as NonNullable<TableModel['tableLook']> }
      : {}),
    // new tables only carry alt text when set; edited ones write '' to drop the element
    ...(table.attrs?.tblAltEdited ||
    (isNew && (table.attrs?.tblCaption || table.attrs?.tblDescription))
      ? {
          caption: String(table.attrs?.tblCaption ?? ''),
          description: String(table.attrs?.tblDescription ?? ''),
        }
      : {}),
  }
}

const isScaleXBoundaryChar = (ch: string): boolean =>
  /\s/.test(ch) || ch === '\u001e' || textHasCjk(ch)

const isInlineAtomRun = (r: Run): boolean =>
  Boolean(r.math || r.eqLayout || r.ruby || r.noteRef || r.image)

/**
 * `charScaleX` uses `display: inline-block`, which creates a soft wrap
 * opportunity on both sides in CSS. Only allow it on CJK runs or Latin runs
 * bounded by whitespace / breaks / atoms so split-word runs (e.g. letter-by-
 * letter `w:w` from PDF conversions) fall back to `letter-spacing` instead of
 * breaking mid-word.
 */
function isWordBoundedScaleX(runs: Run[], index: number): boolean {
  const run = runs[index]
  if (!run.charScalePct || isInlineAtomRun(run)) return true
  const text = symDisplayText(run)
  if (!text || textHasCjk(text)) return true
  for (let i = index - 1; i >= 0; i--) {
    const prev = runs[i]
    if (isInlineAtomRun(prev)) break
    const prevText = symDisplayText(prev)
    if (!prevText) continue
    if (!isScaleXBoundaryChar(prevText[prevText.length - 1])) return false
    break
  }
  for (let i = index + 1; i < runs.length; i++) {
    const next = runs[i]
    if (isInlineAtomRun(next)) break
    const nextText = symDisplayText(next)
    if (!nextText) continue
    if (!isScaleXBoundaryChar(nextText[0])) return false
    break
  }
  return true
}

export function runsToInline(runs: Run[]): PmNode[] {
  const nodes: PmNode[] = []
  let noted = 0
  // the first node read after an end of a range bookmark carries it
  const noteRangeEnds = () => {
    if (nodes.length === noted || rangeOpening.length + rangeShutting.length === 0) return
    const node = nodes[noted] as RangeNoted
    if (rangeShutting.length > 0) node.rangeShutBefore = rangeShutting
    if (rangeOpening.length > 0) node.rangeOpen = rangeOpening
    rangeShutting = []
    rangeOpening = []
  }
  for (let i = 0; i < runs.length; i++) {
    const run = runs[i]
    noteRangeEnds()
    noted = nodes.length
    const marks = runMarks(run, isWordBoundedScaleX(runs, i))
    const atomMarks = marks.length > 0 ? { marks } : {}
    if (run.mathTypeFieldXml !== undefined) {
      nodes.push({
        type: 'docMathTypeField',
        ...atomMarks,
        attrs: {
          text: run.text,
          xml: run.mathTypeFieldXml,
          ...bookmarkNamesOf(run.mathTypeFieldXml),
        },
      })
      continue
    }
    if (run.math) {
      // MathType OLE equations carry a negative w:position on the run only to
      // align their WMF preview image's bottom edge with the text baseline.
      // Native MathML already centers on the math axis, so drop positionHalfPoints
      // from the display mark while oleRawRPr preserves it verbatim on save.
      const mathMarks =
        run.math.oleXml && run.positionHalfPoints
          ? runMarks({ ...run, positionHalfPoints: undefined })
          : marks
      const useDisplayMathStyle =
        !!run.math.display || Boolean(run.math.oleXml && /<m:(?:f|nary)\b/.test(run.math.omml))
      nodes.push({
        type: 'docInlineMath',
        ...(mathMarks.length > 0 ? { marks: mathMarks } : {}),
        attrs: {
          omml: run.math.omml,
          mathml: inlineMathML(run.math.omml, useDisplayMathStyle),
          display: !!run.math.display,
          // The equation dialog offers text edits for structures outside the LaTeX subset.
          latex: ommlToLatex(run.math.omml),
          text: run.text,
          sizeHalfPoints: run.sizeHalfPoints ?? null,
          oleXml: run.math.oleXml ?? null,
          oleRawRPr: run.math.oleRawRPr ?? null,
          oleProgId: run.math.oleProgId ?? null,
          olePositionHalfPoints:
            run.math.oleXml && run.positionHalfPoints ? run.positionHalfPoints : null,
        },
      })
      if (run.math.breakAfter) nodes.push({ type: 'hardBreak', attrs: { mathBreak: true } })
      continue
    }
    if (run.eqLayout) {
      const { kind, a, b, style, xml } = run.eqLayout
      nodes.push({
        type: 'docEqLayout',
        ...atomMarks,
        attrs: { kind, a, b, style: style ?? null, xml: xml ?? '' },
      })
      continue
    }
    if (run.ruby) {
      nodes.push({
        type: 'docRuby',
        ...atomMarks,
        attrs: { base: run.text, rt: run.ruby.rt, xml: run.ruby.xml },
      })
      continue
    }
    if (run.noteRef) {
      nodes.push({
        type: 'docNoteRef',
        ...atomMarks,
        attrs: {
          kind: run.noteRef.kind,
          id: run.noteRef.id,
          num: parseInt(run.text, 10) || 1,
          fmt: run.noteRef.numFmt ?? defaultNoteNumFmt(run.noteRef.kind),
          mark: run.noteRef.customMark ?? null,
          rawRPr: run.rawRPr ?? null,
          hiddenBookmarks: run.noteRef.bookmarks ?? null,
        },
      })
      continue
    }
    // \n = soft line break, \f = in-paragraph page break, \v = column break, \u001e = text wrapping break
    const breakMarks = marks.length > 0 ? { marks } : {}
    // eslint-disable-next-line no-control-regex
    for (const segment of symDisplayText(run).split(/([\n\f\v\u001e])/)) {
      if (segment === '\n') nodes.push({ type: 'hardBreak', ...breakMarks })
      else if (segment === '\f')
        nodes.push({ type: 'hardBreak', attrs: { pageBreak: true }, ...breakMarks })
      else if (segment === '\v')
        nodes.push({ type: 'hardBreak', attrs: { colBreak: true }, ...breakMarks })
      else if (segment === '\u001e')
        nodes.push({ type: 'hardBreak', attrs: { wrapBreak: true }, ...breakMarks })
      else if (segment !== '') {
        nodes.push({ type: 'text', text: segment, ...(marks.length > 0 ? { marks } : {}) })
      }
    }
    // A run can carry both w:t text and a w:drawing; generate.ts writes the
    // text before the drawing, so emit the image after the text segments
    if (run.image) {
      const loweredInline = !run.image.wrap && (run.positionHalfPoints ?? 0) < 0
      const imgMarks = loweredInline ? runMarks({ ...run, positionHalfPoints: undefined }) : marks
      nodes.push({
        type: 'docInlineImage',
        ...(imgMarks.length > 0 ? { marks: imgMarks } : {}),
        attrs: {
          dataUrl: run.image.dataUrl,
          vector: pictureVectorAttr(run.image.dataUrl, run.image.vectorUrl),
          widthPx: run.image.widthPx ?? null,
          heightPx: run.image.heightPx ?? null,
          xml: run.image.xml,
          ...runFileFormatAttrs(run.image.xml),
          layerDataUrl: run.image.layerDataUrl ?? null,
          link: run.image.linkTarget ?? null,
          hlink: run.image.hyperlink ?? null,
          hlinkWas: run.image.hyperlink ?? null,
          wrap: run.image.wrap ?? null,
          offsetXEmu: run.image.offsetXEmu ?? null,
          offsetYEmu: run.image.offsetYEmu ?? null,
          relV: run.image.relV ?? null,
          relH: run.image.relH ?? null,
          posH: run.image.posH ?? null,
          posV: run.image.posV ?? null,
          wrapDistTopEmu: run.image.wrapDistTopEmu ?? null,
          wrapDistBottomEmu: run.image.wrapDistBottomEmu ?? null,
          wrapDistLeftEmu: run.image.wrapDistLeftEmu ?? null,
          wrapDistRightEmu: run.image.wrapDistRightEmu ?? null,
          border: run.image.border ?? null,
          lineCenterV: run.image.lineCenterV ?? false,
          rotDeg: run.image.rotDeg ?? null,
          flipH: run.image.flipH ?? false,
          flipV: run.image.flipV ?? false,
          zOrder: run.image.zOrder ?? null,
          zOrderWas: run.image.zOrder ?? null,
          zNormalized: !!run.image.zOrderNormalized,
          layers: run.image.layers ?? null,
          effects: run.image.effects ?? null,
          fillRect: run.image.fillRect ?? null,
          metafile: !!run.image.metafile,
          rule: run.image.rule
            ? {
                ...run.image.rule,
                ...(run.sizeHalfPoints ? { sizeHalfPoints: run.sizeHalfPoints } : {}),
                ...((run.fontAscii ?? run.font) ? { fontAscii: run.fontAscii ?? run.font } : {}),
              }
            : null,
          ...(loweredInline
            ? {
                baselineShiftPt: run.positionHalfPoints! / 2,
                positionHalfPoints: run.positionHalfPoints!,
              }
            : {}),
          rawRPr: run.rawRPr ?? null,
        },
      })
    }
    if (run.rangeMark) {
      rangeEndsRead++
      const last = nodes[nodes.length - 1] as RangeNoted | undefined
      const { name } = run.rangeMark
      if (!run.rangeMark.end) rangeOpening.push(name)
      // closed before anything was read into it: there is no range
      else if (rangeOpening.includes(name)) rangeOpening = rangeOpening.filter((n) => n !== name)
      else if (last && rangeOpening.length === 0)
        last.rangeShut = [...(last.rangeShut ?? []), run.rangeMark.name]
      else rangeShutting.push(run.rangeMark.name)
    } else if (run.xeTerm !== undefined) {
      nodes.push({
        type: 'docXeMark',
        ...atomMarks,
        attrs: {
          term: run.xeTerm,
          ta: run.taInstr ?? null,
          taRuns: run.taRuns ? JSON.stringify(run.taRuns) : null,
          tc: run.tcInstr ?? null,
          switches: run.xeSwitches ?? null,
          ...(run.linkBegin !== undefined
            ? { linkBegin: run.linkBegin, locked: run.fldLock === true }
            : run.linkEnd
              ? { linkEnd: true }
              : {}),
        },
      })
    }
  }
  noteRangeEnds()
  markLeadRule(nodes)
  return nodes
}

const isRuleNode = (n: PmNode): boolean => n.type === 'docInlineImage' && !!n.attrs?.rule

const textSizeOf = (n: PmNode): number | null =>
  (n.marks?.find((m) => m.type === 'docTextStyle')?.attrs?.sizeHalfPoints as number | null) ?? null

/** a rule opening a paragraph that goes on with content: Word tucks it on a
 *  compact line (rule height + ~5.5pt) when the following text is set larger
 *  than the rule run (probe 2026-09-05: 11pt rule, 14pt text); a rule run at
 *  least as large as its text keeps a full line of the paragraph's font with
 *  the stroke on the baseline (18pt heading, rule and text both inherit) */
function markLeadRule(nodes: PmNode[]): void {
  const first = nodes[0]
  if (!first || !isRuleNode(first)) return
  const rest = nodes.slice(1).filter((n) => !isRuleNode(n))
  if (rest.length === 0) return
  const ruleSize = (first.attrs?.rule as { sizeHalfPoints?: number } | null)?.sizeHalfPoints
  const textSize = rest.map(textSizeOf).find((v) => v != null) ?? null
  const compact = textSize != null && (ruleSize ?? 0) < textSize
  first.attrs = { ...first.attrs, ...(compact ? { leadRule: true } : { leadRuleFull: true }) }
}

let nextZoteroFieldId = 1

/** ECMA-376 17.7.3: a toggle both style layers set is off; the CSS cascade cannot see that */
function styleXorValue(run: Run, key: 'bold' | 'italic'): boolean | null {
  const eff = run.effective
  return eff?.styleXor?.includes(key) ? eff[key] : null
}

/**
 * The run's own kerning switch (null = inherit). A run in a face Word cannot
 * kern stays unkerned under an inherited w:kern too; w14 typography counts
 * only where the run sets it (style / document w14 reach the style CSS).
 */
export function runKerns(run: Run): boolean | null {
  const face = run.fontAscii ?? run.effective?.fonts.ascii
  const bold = run.effective?.bold ?? run.bold ?? false
  const italic = run.effective?.italic ?? run.italic ?? false
  if (run.kernHalfPoints !== undefined)
    return (
      wordKernsFace(run.kernHalfPoints, run.sizeHalfPoints, face, run.otf, bold, italic) ?? null
    )
  if (!run.fontAscii && !run.otf) return null
  const inherited = run.effective?.kernHalfPoints
  const size = run.sizeHalfPoints ?? run.effective?.sizeHalfPoints
  if (!wordKerns(inherited, size)) return null
  return wordKernsFace(inherited, size, face, run.otf, bold, italic) ? null : false
}

function runMarks(run: Run, allowScaleX = true): PmMark[] {
  const marks: PmMark[] = []
  const cs = run.effective?.cs ? run.effective : undefined
  if (run.bold) marks.push({ type: 'bold' })
  if (run.italic) marks.push({ type: 'italic' })
  if (run.underline)
    marks.push({
      type: 'underline',
      attrs: { line: run.underlineStyle ?? null, color: run.underlineColor ?? null },
    })
  if (run.strike) marks.push({ type: 'strike' })
  if (run.link)
    marks.push({
      type: 'link',
      attrs: {
        href: run.link.href,
        rId: run.link.rId ?? null,
        anchor: run.link.anchor ?? null,
        history: run.link.history ?? null,
        targetFrame: run.link.targetFrame ?? null,
        docLocation: run.link.docLocation ?? null,
        tooltip: run.link.tooltip ?? null,
        plain: run.link.plain === true,
      },
    })
  if (run.refField !== undefined)
    marks.push({
      type: 'refField',
      attrs: {
        name: run.refField,
        instr: run.refInstr ?? null,
        dirty: run.fldDirty === true,
        locked: run.fldLock === true,
      },
    })
  if (run.sym) marks.push({ type: 'docSym', attrs: { font: run.sym.font, char: run.sym.char } })
  if (run.instrField !== undefined) {
    const isZotero = ZOTERO_FIELD_INSTR_RE.test(run.instrField)
    let fieldId: number | null = null
    if (isZotero) {
      if (Number.isSafeInteger(run.zoteroFieldId) && Number(run.zoteroFieldId) > 0) {
        fieldId = Number(run.zoteroFieldId)
        nextZoteroFieldId = Math.max(nextZoteroFieldId, fieldId + 1)
      } else {
        fieldId = nextZoteroFieldId++
      }
    }
    marks.push({
      type: 'instrField',
      attrs: {
        instr: run.instrField,
        beginXml: run.fldBeginXml ?? null,
        dirty: run.fldDirty === true,
        locked: run.fldLock === true,
        codeEdit: false,
        fieldId,
        fieldPart: run.zoteroFieldPart ?? null,
        bookmarkText: run.fldBookmarkText ?? null,
      },
    })
  }
  if (run.sdtCheckboxXml !== undefined)
    marks.push({ type: 'ctrlCheckbox', attrs: { sdtPr: run.sdtCheckboxXml } })
  if (run.commentIds?.length)
    marks.push({ type: 'comment', attrs: { ids: run.commentIds.join(' ') } })
  if (run.ins) {
    marks.push({
      type: 'ins',
      attrs: {
        author: run.ins.author,
        date: run.ins.date ?? null,
        dateUtc: run.ins.dateUtc ?? null,
        id: run.ins.id ?? null,
        move: run.ins.move ?? null,
      },
    })
  }
  if (run.del) {
    marks.push({
      type: 'del',
      attrs: {
        author: run.del.author,
        date: run.del.date ?? null,
        dateUtc: run.del.dateUtc ?? null,
        id: run.del.id ?? null,
        move: run.del.move ?? null,
      },
    })
  }
  if (run.rPrChange) {
    marks.push({
      type: 'rprChange',
      attrs: {
        author: run.rPrChange.author,
        date: run.rPrChange.date ?? null,
        dateUtc: run.rPrChange.dateUtc ?? null,
        id: run.rPrChange.id ?? null,
        old: run.rPrChange.old ?? null,
        oldRPr: run.rPrChange.oldRPr ?? null,
      },
    })
  }
  if (
    run.color ||
    run.sizeHalfPoints ||
    run.font ||
    run.fontAscii ||
    run.metricFace ||
    run.charSpacingTwips !== undefined ||
    run.charScalePct ||
    run.kernHalfPoints !== undefined ||
    run.highlight ||
    run.shading ||
    run.shadingDisplay ||
    run.textOutline ||
    run.textEffect ||
    run.dstrike ||
    run.glow ||
    run.textShadow ||
    run.textReflection ||
    run.textFill ||
    run.fxOwn !== undefined ||
    run.positionHalfPoints ||
    run.bdr ||
    run.fitTextTwips !== undefined ||
    run.eaLayout !== undefined ||
    run.lang !== undefined ||
    run.noProof !== undefined ||
    run.vertAlign ||
    run.em ||
    run.otf !== undefined ||
    run.bold === false ||
    run.italic === false ||
    run.caps ||
    run.vanish ||
    run.offGrid ||
    run.eastAsiaLang ||
    run.cs ||
    run.rtl !== undefined ||
    run.styleId ||
    run.rawRPr ||
    run.effective?.styleXor?.length
  ) {
    // an inline-block cannot wrap and drops inherited underlines: only
    // unbreakable, undecorated runs get the real glyph compression
    const scaleEm = run.charScalePct ? charScaleEm(run.text, run.charScalePct, run) : 0
    const scaleX =
      allowScaleX &&
      run.charScalePct &&
      charScaleXFits(run.text) &&
      !run.underline &&
      !run.strike &&
      !run.link
        ? charScaleXAttr(run.text, run.charScalePct, scaleEm)
        : null
    // A run whose rPr carries our element came back from a file this editor
    // wrote. The parser has no schema for a custom element, so the label is
    // lifted out of the raw rPr and the run is re-tagged: without it the
    // border survives a reopen but the document quietly stops withholding
    // anything, and a model can read the whole thing again.
    if (typeof run.rawRPr === 'string' && REDACT_RPR_RE.test(run.rawRPr)) {
      marks.push({
        type: 'redaction',
        // bdr and rawRPr are what the save path needs to write the mark back;
        // docTextStyle already carries the border, this re-asserts it on ours
        attrs: { label: redactLabelIn(run.rawRPr), rawRPr: run.rawRPr },
      })
    }
    marks.push({
      type: 'docTextStyle',
      attrs: {
        color: run.color ?? null,
        sizeHalfPoints: run.sizeHalfPoints ?? null,
        font: run.font ?? null,
        eaSlotEmpty: run.eaSlotEmpty ?? null,
        fontAscii: run.fontAscii ?? null,
        metricFace: run.metricFace ?? null,
        eastAsiaFont: run.eastAsiaFont ?? null,
        // the cs chain sizes complex-script text, and every character of an rtl run
        csFont: run.csFont && (run.cs || textHasComplexScript(run.text)) ? run.csFont : null,
        charSpacingTwips: run.charSpacingTwips ?? null,
        charScaleEm: scaleEm && !scaleX ? scaleEm : null,
        charScaleX: scaleX,
        charScalePct: run.charScalePct ?? null,
        kern: runKerns(run),
        kernHalfPoints: run.kernHalfPoints ?? null,
        highlight: run.highlight ?? null,
        shading: run.shading ?? null,
        shadingDisplay: run.shadingDisplay ?? null,
        textOutline: run.textOutline ? JSON.stringify(run.textOutline) : null,
        textEffect: run.textEffect ?? null,
        dstrike: run.dstrike ?? null,
        glow: run.glow ? JSON.stringify(run.glow) : null,
        textShadow: run.textShadow ? JSON.stringify(run.textShadow) : null,
        textReflection: run.textReflection ? JSON.stringify(run.textReflection) : null,
        textFill: run.textFill ? textFillAttr(run.textFill, run.color) : null,
        fxOwn: run.fxOwn === undefined ? null : JSON.stringify(run.fxOwn),
        positionHalfPoints: run.positionHalfPoints ?? null,
        bdr: run.bdr ? JSON.stringify(run.bdr) : null,
        bdrOwn: run.bdrOwn === undefined ? null : run.bdrOwn ? JSON.stringify(run.bdrOwn) : 'none',
        // in the order the mark declares its attrs: a table's formatting signature
        // serialises them in order and compares it with the editor's
        fitText: run.fitTextTwips ?? null,
        eaLayout: run.eaLayout
          ? JSON.stringify({
              ...run.eaLayout,
              ...(run.eaLayout.combine ? { w: twoLinesWidthEm(run.text) } : {}),
            })
          : null,
        lang: run.lang === undefined ? null : JSON.stringify(run.lang),
        noProof: run.noProof ?? null,
        vertAlign: run.vertAlign ?? null,
        em: run.em ?? null,
        otf: run.otf === undefined ? null : JSON.stringify(run.otf),
        boldOff: run.bold === false || null,
        italicOff: run.italic === false || null,
        caps: run.caps ?? null,
        vanish: run.vanish ?? null,
        vanishOwn: run.vanishOwn ?? null,
        offGrid: run.offGrid ?? null,
        snapToGridOwn: run.snapToGridOwn ?? null,
        eaLang: run.eastAsiaLang ?? null,
        cs: run.cs ?? null,
        rtl: run.rtl ?? null,
        effRtl: run.effRtl ?? null,
        styleId: run.styleId ?? null,
        rawRPr: run.rawRPr ?? null,
        themeRFonts: run.themeRFonts ? JSON.stringify(run.themeRFonts) : null,
        themeColor: run.themeColor ?? null,
        // the Cs size an rtl run inherits (strut input only; the .doc-cs style CSS paints it)
        csSize: cs && run.sizeHalfPoints === undefined ? cs.sizeHalfPoints : null,
        // the resolved weight / style of an rtl run (table style, Cs twins, XOR) or of a
        // run whose character style toggle XORs against the paragraph style, display only
        csBold: run.bold === undefined ? (cs?.bold ?? styleXorValue(run, 'bold')) : null,
        csItalic: run.italic === undefined ? (cs?.italic ?? styleXorValue(run, 'italic')) : null,
        tblRun: tableStyleRunAttr(run.effective),
      },
    })
  }
  return marks
}

const EMU_PER_PX = 9525

// ---- ProseMirror doc -> SaveBlock[] (dirty detection via content signatures) ----

export interface ChartPartEdit {
  partPath: string
  patch: ChartPatch
  rebuild?: ChartDisplay
}

export interface SavePlan {
  saveBlocks: SaveBlock[]
  /**
   * Chart data edits. These patch the chart's own zip part, not the body
   * paragraph (which stays byte-identical); App applies patchChartPartXml
   * and hands the result to saveDocx via options.partXml. With `rebuild` the
   * part is one of ours and is written anew from that model instead.
   */
  chartPatches: ChartPartEdit[]
  /**
   * docxIndex of an original block -> its index in saveBlocks. Ink
   * annotations anchor by docxIndex and the engine wants finalBlocks indexes.
   */
  saveBlockIndexByDocx: Map<number, number>
  /** count of blocks whose content was regenerated */
  changedCount: number
  /** count of original blocks removed */
  deletedCount: number
  totalOriginal: number
  /** cell pictures inserted by the editor, for SaveOptions.newPictures */
  newPictures: Record<string, NewPictureBytes>
  /** objects grouped in the editor: each group's drawings save as one, by saveBlocks index */
  groups: DrawingGroup[]
  /** blocks that stand for drawings of the paragraph before them, by saveBlocks index */
  carried: number[]
  /** the trailing sectPr's tracked change was accepted / rejected in the editor */
  trailingSectPrChange?: 'accept' | 'reject'
}

// a CITATION field keeps its result's runs the way a Zotero field does, and a mail-merge
// rule field its id: two Next Record fields side by side are two fields
const ZOTERO_FIELD_INSTR_RE =
  /^\s*(?:(?:ADDIN\s+)?(?:ZOTERO_|CSL_)|CITATION\s|(?:NEXT|NEXTIF|SKIPIF|MERGEREC|MERGESEQ|ASK|FILLIN|SET)(?=\s|$))/i
type ZoteroFieldPart = 'single' | 'begin' | 'inside' | 'end'
interface ZoteroTextRef {
  blockIndex: number
  /** ordinal of the leaf among the block's leaves, for adjacency checks */
  leafIndex: number
  node: PmNode
  markIndex: number
  instr: string
  fieldId: number | null
  part: string | null
}

/**
 * Zotero fields whose result spans paragraphs share a fieldId, and each run's
 * part decides where the field begin/end runs are written. Editing can leave a
 * group without those runs (paragraph deleted, begin run split by Enter, last
 * run's text removed, pasted copy without ids), so the parts are recomputed
 * from document order before saving: the first run begins, the last one ends,
 * and a group interrupted by another field or a non-paragraph block becomes
 * separate fields instead of swallowing what lies between.
 */
export function normalizeZoteroFieldParts(doc: PmNode): PmNode {
  const blocks = doc.content ?? []
  const refs: ZoteroTextRef[] = []
  const leafCounts: number[] = []
  const collect = (node: PmNode, blockIndex: number) => {
    if (node.content) {
      for (const child of node.content) collect(child, blockIndex)
      return
    }
    const leafIndex = leafCounts[blockIndex]++
    if (node.text === undefined) return
    const markIndex = (node.marks ?? []).findIndex(
      (m) => m.type === 'instrField' && ZOTERO_FIELD_INSTR_RE.test(String(m.attrs?.instr ?? '')),
    )
    if (markIndex < 0) return
    const attrs = node.marks![markIndex].attrs ?? {}
    const id = Number(attrs.fieldId)
    refs.push({
      blockIndex,
      leafIndex,
      node,
      markIndex,
      instr: String(attrs.instr ?? ''),
      fieldId: Number.isSafeInteger(id) && id > 0 ? id : null,
      part: typeof attrs.fieldPart === 'string' ? attrs.fieldPart : null,
    })
  }
  blocks.forEach((block, index) => {
    leafCounts[index] = 0
    collect(block, index)
  })
  if (refs.length === 0) return doc

  let nextId = Math.max(0, ...refs.map((ref) => ref.fieldId ?? 0)) + 1
  // runs that lost their id (clipboard round trip) rejoin as one field while they
  // touch each other with the same instruction (or end one paragraph and open the
  // next); two copies of a citation with text between them stay two fields, and
  // they never join a field that kept its id
  const touches = (prev: ZoteroTextRef, next: ZoteroTextRef) =>
    prev.blockIndex === next.blockIndex
      ? next.leafIndex === prev.leafIndex + 1
      : next.blockIndex === prev.blockIndex + 1 &&
        prev.leafIndex === leafCounts[prev.blockIndex] - 1 &&
        next.leafIndex === 0
  const lostId = new Set<ZoteroTextRef>()
  for (let i = 0; i < refs.length; i++) {
    const ref = refs[i]
    if (ref.fieldId !== null) continue
    const prev = refs[i - 1]
    const joins =
      prev !== undefined && lostId.has(prev) && prev.instr === ref.instr && touches(prev, ref)
    ref.fieldId = joins ? prev.fieldId : nextId++
    ref.part = null
    lostId.add(ref)
  }
  const groups = new Map<number, ZoteroTextRef[]>()
  const order = new Map<ZoteroTextRef, number>()
  refs.forEach((ref, index) => {
    order.set(ref, index)
    groups.set(ref.fieldId!, [...(groups.get(ref.fieldId!) ?? []), ref])
  })
  const isParagraphBlock = (index: number) => {
    const type = blocks[index]?.type
    return type === 'docParagraph' || type === 'docHeading' || type === 'docListItem'
  }
  const desired = new Map<PmNode, { markIndex: number; fieldId: number; part: ZoteroFieldPart }>()
  for (const [id, members] of groups) {
    const segments: ZoteroTextRef[][] = [[members[0]]]
    for (let i = 1; i < members.length; i++) {
      const prev = members[i - 1]
      const cur = members[i]
      // a field pasted between two runs (into a citation's result or a
      // bibliography paragraph) ends this field there instead of nesting
      let split =
        prev.instr !== cur.instr ||
        refs.slice(order.get(prev)! + 1, order.get(cur)!).some((between) => between.fieldId !== id)
      for (let b = prev.blockIndex + 1; b < cur.blockIndex && !split; b++) {
        split = !isParagraphBlock(b)
      }
      if (split) segments.push([cur])
      else segments[segments.length - 1].push(cur)
    }
    segments.forEach((segment, si) => {
      const fieldId = si === 0 ? id : nextId++
      segment.forEach((ref, ri) => {
        const part: ZoteroFieldPart =
          segment.length === 1
            ? 'single'
            : ri === 0
              ? 'begin'
              : ri === segment.length - 1
                ? 'end'
                : 'inside'
        const idAttr = Number(ref.node.marks![ref.markIndex].attrs?.fieldId)
        if (idAttr !== fieldId || ref.part !== part)
          desired.set(ref.node, { markIndex: ref.markIndex, fieldId, part })
      })
    })
  }
  if (desired.size === 0) return doc

  const rebuild = (node: PmNode): PmNode => {
    const want = desired.get(node)
    if (want) {
      const marks = node.marks!.map((mark, i) =>
        i === want.markIndex
          ? { ...mark, attrs: { ...mark.attrs, fieldId: want.fieldId, fieldPart: want.part } }
          : mark,
      )
      return { ...node, marks }
    }
    if (!node.content) return node
    let changed = false
    const content = node.content.map((child) => {
      const next = rebuild(child)
      if (next !== child) changed = true
      return next
    })
    return changed ? { ...node, content } : node
  }
  return rebuild(doc)
}

function validDocxIndex(
  attrs: Record<string, unknown> | undefined,
  expectedEpoch: number | null,
): number | null {
  const idx = attrs?.docxIndex
  if (typeof idx !== 'number') return null
  if (expectedEpoch !== null && (attrs?.docxEpoch ?? null) !== expectedEpoch) return null
  return idx
}

export function pmDocToSavePlan(
  inputDoc: PmNode,
  originalBlocks: Block[],
  expectedEpoch: number | null = anchorEpochOf(originalBlocks),
): SavePlan {
  newPictures.clear()
  newPictureSeq = 0
  newPictureTokenOf = new WeakMap()
  const doc = normalizeZoteroFieldParts(inputDoc)
  const fieldBookmarkXml = readSaveBookmarks(doc)
  const originalByIndex = new Map<number, Block>()
  for (const block of originalBlocks) {
    if (!block.hidden && block.docxIndex !== null) originalByIndex.set(block.docxIndex, block)
  }

  // A rebuilt table's cell bookmark anchors get ids from the document's own
  // allocator, seeded past every id the untouched blocks keep — the engine's
  // process-level counter does not know the document, and a colliding id makes
  // Word pair bookmarkStart / bookmarkEnd across the wrong anchors. The save's
  // generated paragraphs seed past these too (the engine reads them off the
  // pre-rendered blocks), so one save never mints the same id twice.
  const tableBookmarkCtx = {
    allocateBookmarkId: nextBookmarkIdAllocator(
      originalBlocks.map((b) => b.originalXml ?? '').join('') + fieldBookmarkXml,
    ),
  }

  // Mixed-encoding guard: parse compresses wild producer relativeHeight values
  // (LibreOffice writes 1, 2, …) to compact ranks, but the raw XML keeps the
  // wild bytes. Word paints by the raw value, so rewriting ONE anchor to the
  // base+rank encoding while wild siblings survive would invert the saved
  // paint order. Once any wrap/z-order edit exists, every normalized anchor is
  // rewritten to base+rank; untouched documents still keep their bytes.
  const hasZOrderEdit = (nodes: PmNode[] | undefined): boolean => {
    for (const n of nodes ?? []) {
      if (n.type === 'docProtected' && n.attrs?.blockType === 'image') {
        const idx = validDocxIndex(n.attrs, expectedEpoch)
        const orig = idx !== null ? originalByIndex.get(idx) : undefined
        if (orig) {
          const wrap = (n.attrs.imageWrap as ImageWrap | null) ?? null
          const z = n.attrs.imageZOrder != null ? Number(n.attrs.imageZOrder) : undefined
          if (wrap !== (orig.imageWrap ?? null) || (z !== undefined && z !== orig.imageZOrder))
            return true
        }
      }
      if (n.type === 'docInlineImage' && runPictureRankEdited(n)) return true
      if (hasZOrderEdit(n.content)) return true
    }
    return false
  }
  const hasNormalizedRunPicture = (nodes: PmNode[] | undefined): boolean =>
    (nodes ?? []).some(
      (n) =>
        (n.type === 'docInlineImage' && !!n.attrs?.zNormalized) ||
        hasNormalizedRunPicture(n.content),
    )
  const harmonizeZOrders =
    (originalBlocks.some((b) => b.imageZOrderNormalized) || hasNormalizedRunPicture(doc.content)) &&
    hasZOrderEdit(doc.content)
  harmonizeRunPictureRanks = harmonizeZOrders

  // Multi-block sdt groups (one w:sdt split into N blocks): the shell open/close
  // bytes live on the first/last member. Track which surviving member emits
  // them so deleting or regenerating a boundary member never unbalances the sdt.
  const sdtGroupOf = new Map<number, number>()
  const sdtGroupShells = new Map<number, SdtShell>()
  // first/last original member per group: nested content controls leave wrapper
  // fragments on MIDDLE members' closeXml, so "emits closeXml" alone no longer
  // means "emits the group close" — only the boundary members do
  const sdtGroupFirst = new Map<number, number>()
  const sdtGroupLast = new Map<number, number>()
  for (const block of originalBlocks) {
    const shell = block.sdtShell
    if (block.hidden || block.docxIndex === null || shell?.group === undefined) continue
    sdtGroupOf.set(block.docxIndex, shell.group)
    if (!sdtGroupFirst.has(shell.group)) sdtGroupFirst.set(shell.group, block.docxIndex)
    sdtGroupLast.set(shell.group, block.docxIndex)
    const agg = sdtGroupShells.get(shell.group)
    if (!agg) sdtGroupShells.set(shell.group, { ...shell })
    else {
      if (shell.openXml) agg.openXml = shell.openXml
      if (shell.closeXml) agg.closeXml = shell.closeXml
    }
  }
  const sdtGroupEmits = new Map<
    number,
    Array<{ at: number; idx: number; open: boolean; close: boolean }>
  >()

  const saveBlocks: SaveBlock[] = []
  const chartPatches: ChartPartEdit[] = []
  const saveBlockIndexByDocx = new Map<number, number>()
  let changedCount = 0
  const usedIndexes = new Set<number>()
  const newRangeEnds = { commentStarts: new Set<string>(), commentEnds: new Set<string>() }
  /** record where an original anchor ended up in saveBlocks (set before push) */
  const mapAnchor = (idx: number) => saveBlockIndexByDocx.set(idx, saveBlocks.length)

  const groupMembers = new Map<string, GroupMember[]>()
  const carried: number[] = []
  const groupNoted = new Set<PmNode>()
  /** the node's drawings that belong to a group (or are carried), as the block about to be pushed holds them */
  const noteGroupedDrawings = (node: PmNode, at: number) => {
    if (groupNoted.has(node)) return
    groupNoted.add(node)
    const member = (attrs: PmNode['attrs'], drawing: number) => {
      const id = attrs?.groupId as string | null | undefined
      const box = attrs?.groupBox as { x: number; y: number; w: number; h: number } | null
      if (!id || !box) return
      const list = groupMembers.get(id) ?? []
      list.push({
        block: at,
        drawing,
        xEmu: Math.round(box.x * EMU_PER_PX),
        yEmu: Math.round(box.y * EMU_PER_PX),
        widthEmu: Math.round(box.w * EMU_PER_PX),
        heightEmu: Math.round(box.h * EMU_PER_PX),
      })
      groupMembers.set(id, list)
    }
    if (node.type === 'docProtected') {
      member(node.attrs, 0)
      if (node.attrs?.carried) carried.push(at)
      return
    }
    // a paragraph's floating pictures are its anchored drawings, in run order
    let drawing = 0
    for (const child of node.content ?? []) {
      if (child.type !== 'docInlineImage' || !child.attrs?.wrap || child.attrs?.rule) continue
      member(child.attrs, drawing++)
    }
  }

  /** blocks that are their original's own XML with text edited: its content-control shell is still on them */
  const textInPlace = new WeakSet<SaveBlock>()
  const recordSdtEmit = (node: PmNode, sb: SaveBlock, at: number) => {
    const idx = validDocxIndex(node.attrs, expectedEpoch)
    if (idx === null) return
    if (saveBlockIndexByDocx.get(idx) !== at) return
    const group = sdtGroupOf.get(idx)
    if (group === undefined) return
    const shell = sdtGroupShells.get(group)!
    let open = false
    let close = false
    if (sb.kind === 'original' || textInPlace.has(sb)) {
      const original = originalByIndex.get(idx)
      open = !!original?.sdtShell?.openXml
      close = !!original?.sdtShell?.closeXml
    } else if (sb.kind === 'generated') {
      open = !!sb.block.sdtShell?.openXml
      close = !!sb.block.sdtShell?.closeXml
    } else if (sb.kind === 'xml') {
      open = !!shell.openXml && sb.xml.startsWith(shell.openXml)
      close = !!shell.closeXml && sb.xml.endsWith(shell.closeXml)
    }
    // middle members may emit nested wrapper fragments; only the boundary
    // members' bytes are the group open/close the rebalance below cares about
    open = open && sdtGroupFirst.get(group) === idx
    close = close && sdtGroupLast.get(group) === idx
    let emits = sdtGroupEmits.get(group)
    if (!emits) sdtGroupEmits.set(group, (emits = []))
    emits.push({ at, idx, open, close })
  }

  // A comment on text now in several paragraphs (a split inside it, part of it moved or pasted)
  // is anchored once, where it was: each paragraph would write the whole range and reference.
  const commentHolder = new Map<string, { node: PmNode; home: boolean; shared: boolean }>()
  for (const node of doc.content ?? []) {
    if (node.type === 'docTable' || node.type === 'docProtected') continue
    const ids = new Set<string>()
    for (const child of node.content ?? [])
      for (const mark of child.marks ?? [])
        if (mark.type === 'comment')
          for (const id of String(mark.attrs?.ids ?? '').split(' ')) if (id) ids.add(id)
    if (ids.size === 0) continue
    const idx = validDocxIndex(node.attrs, expectedEpoch)
    const runs = idx !== null ? originalByIndex.get(idx)?.runs : undefined
    for (const id of ids) {
      const home = !!runs?.some((run) => run.commentIds?.includes(id))
      const holder = commentHolder.get(id)
      if (!holder) commentHolder.set(id, { node, home, shared: false })
      else if (home && !holder.home) commentHolder.set(id, { node, home, shared: true })
      else holder.shared = true
    }
  }
  const dropCommentsHeldElsewhere = (node: PmNode, runs: Run[]) => {
    for (const run of runs) {
      const kept = run.commentIds?.filter((id) => {
        const holder = commentHolder.get(id)
        return !holder?.shared || holder.node === node
      })
      if (kept === undefined || kept.length === run.commentIds!.length) continue
      if (kept.length > 0) run.commentIds = kept
      else delete run.commentIds
    }
  }

  const pagedTables = pagedTableStarts(doc.content ?? [])
  for (const node of doc.content ?? []) {
    const revision = node.attrs?.blockRevision as {
      kind: 'ins' | 'del'
      author: string
      date?: string
      id?: string
    } | null
    const pushBlock = (block: SaveBlock) => {
      recordSdtEmit(node, block, saveBlocks.length)
      noteGroupedDrawings(node, saveBlocks.length)
      saveBlocks.push(revision ? { ...block, revision } : block)
    }
    if (node.type === 'docTable') {
      const idx = validDocxIndex(node.attrs, expectedEpoch)
      const original = idx !== null && !usedIndexes.has(idx) ? originalByIndex.get(idx) : undefined
      const tableForModel =
        idx === null && node.attrs?.docxIndex != null
          ? { ...node, attrs: { ...node.attrs, docxIndex: null } }
          : node
      const model = pmTableToModel(tableForModel)
      if (original?.type === 'table') {
        usedIndexes.add(idx!)
        mapAnchor(idx!)
        const structurallyUnchanged =
          node.attrs?.originalStructure === tableStructureSignature(tableForModel)
        const formattingUnchanged =
          node.attrs?.originalFormatting === tableFormattingSignature(tableForModel)
        if (
          original.blockRevision &&
          !revision &&
          structurallyUnchanged &&
          formattingUnchanged &&
          original.originalXml
        ) {
          changedCount++
          pushBlock({ kind: 'xml', xml: unwrapBlockRevisionXml(original.originalXml) })
          continue
        }
        const tableTexts =
          structurallyUnchanged && formattingUnchanged
            ? tableTextsPatchFromModel(model, original)
            : null
        if (structurallyUnchanged && formattingUnchanged && tableTexts && original.originalXml) {
          changedCount++
          pushBlock({
            kind: 'xml',
            xml: patchTableCellTexts(original.originalXml, tableTexts, original.table),
          })
        } else if (structurallyUnchanged && formattingUnchanged) {
          pushBlock({ kind: 'original', docxIndex: idx! })
        } else {
          changedCount++
          pushBlock({
            kind: 'xml',
            xml: generateTableModelXml(model, original.originalXml ?? undefined, tableBookmarkCtx),
          })
        }
      } else {
        changedCount++
        pushBlock({ kind: 'xml', xml: generateTableModelXml(model, undefined, tableBookmarkCtx) })
      }
      continue
    }
    if (node.type === 'docProtected') {
      const idx = validDocxIndex(node.attrs, expectedEpoch)
      const member = memberOriginal(node)
      const fromFile = idx !== null && originalByIndex.has(idx) && !usedIndexes.has(idx)
      const copied =
        !member && !fromFile && idx !== null
          ? pictureCopySource(
              node,
              originalByIndex.get(idx),
              COPY_DOCPR_ID_BASE + saveBlocks.length,
            )
          : null
      if (member || fromFile || copied) {
        const fromFileBlock = member ?? copied ?? originalByIndex.get(idx!)!
        // a link field of the block was locked, renamed or broken: its XML as it stands now
        const linkXml = typeof node.attrs?.linkXml === 'string' ? node.attrs.linkXml : null
        const baseXml = linkXml ?? fromFileBlock.originalXml
        // Removing a whole-block revision changes the base for edits in that same block.
        const editedBase =
          fromFileBlock.blockRevision && !revision && baseXml
            ? unwrapBlockRevisionXml(baseXml, fromFileBlock.blockRevision.kind)
            : linkXml
        const original = editedBase ? { ...fromFileBlock, originalXml: editedBase } : fromFileBlock
        // accepted / rejected records inside a passthrough block (a deleted
        // field): the decisions replay on the original bytes — the model keeps
        // no editable copy of this content (issue #2808). The replayed bytes
        // become the base the other patches of this block apply onto, so a
        // resolution and a textbox edit on one block both land; when nothing
        // else patches the block, the replay itself is the block's output.
        const resolutionsAttr = node.attrs?.revisionResolutions as string | null | undefined
        let resolvedBase: string | null = null
        if (resolutionsAttr && original.originalXml) {
          let steps: RevisionResolution[]
          try {
            steps = JSON.parse(resolutionsAttr)
          } catch {
            steps = []
          }
          const resolved = applyRevisionResolutions(original.originalXml, steps)
          if (resolved !== original.originalXml) {
            changedCount++
            // A deleted field paragraph can be one member of a content control.
            // Let the surviving members carry the shell when its mark and runs are gone.
            const shell = original.sdtShell
            if (
              shell &&
              original.type === 'passthrough' &&
              steps.every((step) => step.mode === 'accept') &&
              countTrackedChangesXml(resolved) === 0
            ) {
              const body = original.originalXml.slice(
                shell.openXml.length,
                original.originalXml.length - shell.closeXml.length,
              )
              if (isWhollyDeletedParagraph(body)) continue
            }
            resolvedBase = resolved
          }
        }
        if (fromFile) {
          usedIndexes.add(idx!)
          mapAnchor(idx!)
        }
        const stepBase = resolvedBase ?? original.originalXml
        const sectMode = original.sectPrChange
          ? sectPrChangeMode(node.attrs?.sectPrChange as string | null | undefined)
          : null
        if (sectMode && stepBase) {
          changedCount++
          pushBlock({
            kind: 'xml',
            xml: resolvePropChangeXml(stepBase, 'w:sectPrChange', sectMode),
          })
          continue
        }
        const renumbered = seqRenumberedXml(node, original, stepBase)
        if (renumbered) {
          changedCount++
          pushBlock({ kind: 'xml', xml: renumbered })
          continue
        }
        const imagePatch = imagePatchOf(node, original)
        const tableTexts = tableTextsPatch(node, original)
        const textboxParas = textboxParasPatch(node, original)
        // the replay may have reshaped the base paragraphs (a rejected
        // paragraph mark merges two into one): re-index the per-paragraph
        // patches against the replayed structure, or a "keep" entry would
        // pair with a merged paragraph while the absorbed paragraph's patch
        // regenerates the same content again
        const textboxTexts =
          resolvedBase && textboxParas
            ? alignTextboxParasToReplay(node, original, textboxParas, resolvedBase)
            : textboxParas
        const textboxSizes = textboxSizesPatch(node, original)
        const textboxStyles = textboxStylesPatch(node, original)
        const shapeWrapChanges = shapeWrapPatchOf(node, original)
        const shapeMoves = shapeMovesOf(node, original)
        const textboxOffsetX =
          node.attrs?.imageOffsetXEmu != null ? Number(node.attrs.imageOffsetXEmu) : undefined
        const textboxOffsetY =
          node.attrs?.imageOffsetYEmu != null ? Number(node.attrs.imageOffsetYEmu) : undefined
        const textboxPositionChanged =
          !!original.textboxes?.length &&
          textboxOffsetX !== undefined &&
          textboxOffsetY !== undefined &&
          (textboxOffsetX !== original.imageOffsetXEmu ||
            textboxOffsetY !== original.imageOffsetYEmu)
        const fieldText = fieldTextPatch(node, original)
        const formulaXml = patchedFormulaXml(node, original, stepBase)
        // chart data edits live in the chart's own part; the body block stays original
        const chartPatch = chartPatchOf(node, original)
        if (chartPatch) {
          changedCount++
          chartPatches.push(chartPatch)
        }
        // chart resize rewrites the body drawing's extent
        const chartDisplay = node.attrs?.chartDisplay as ChartDisplay | null
        const chartSize =
          chartDisplay?.widthPx &&
          chartDisplay.heightPx &&
          (chartDisplay.widthPx !== original.chartDisplay?.widthPx ||
            chartDisplay.heightPx !== original.chartDisplay?.heightPx)
            ? { w: chartDisplay.widthPx, h: chartDisplay.heightPx }
            : null
        const imageReplace =
          original.type === 'image'
            ? (node.attrs?.imageReplace as {
                base64: string
                mime: string
                linked?: boolean
              } | null)
            : null
        const imageLink = (node.attrs?.imageLink as string | null) ?? null
        const imageLinkChanged =
          original.type === 'image' && imageLink !== (fromFileBlock.imageLink ?? null)
        if ((imagePatch || imageReplace || imageLinkChanged) && stepBase) {
          changedCount++
          let xml = imagePatch ? patchImageParagraphXml(stepBase, imagePatch) : stepBase
          if (imagePatch?.wrap !== undefined) {
            const posOffset =
              imagePatch.posOffsetX !== undefined && imagePatch.posOffsetY !== undefined
                ? {
                    x: imagePatch.posOffsetX,
                    y: imagePatch.posOffsetY,
                    ...(imagePatch.relH ? { relH: imagePatch.relH } : {}),
                    ...(imagePatch.relV ? { relV: imagePatch.relV } : {}),
                  }
                : undefined
            const marginAlign =
              posOffset === undefined && imagePatch.posH && imagePatch.posV
                ? { h: imagePatch.posH, v: imagePatch.posV }
                : undefined
            if (imagePatch.wrap && !marginAlign && /<wp:anchor[\s>]/.test(xml)) {
              // still floating: the anchor keeps the place, frames and distances the file gave it;
              // a rank read from a wild value is written out, as its siblings' are
              const rank =
                imagePatch.zOrder ??
                original.imageZOrder ??
                (original.imageZOrderNormalized ? 0 : undefined)
              xml = swapAnchorWrap(xml, imagePatch.wrap, rank, { xEmu: original.imageOffsetXEmu })
            } else {
              // a wrap-only change must not reset an existing stacking rank: the
              // patch carries zOrder only when the rank itself changed
              xml = applyImageWrap(
                xml,
                imagePatch.wrap,
                posOffset,
                marginAlign,
                imagePatch.zOrder ?? original.imageZOrder,
              )
            }
          } else if (
            imagePatch?.zOrder !== undefined &&
            (node.attrs?.imageWrap as ImageWrap | null) != null
          ) {
            // z-order changed without a wrap-mode change on a still-floating
            // image: re-encode ONLY relativeHeight — a full anchor rebuild
            // would reset the position basis (relativeFrom) and distances
            xml = applyImageZOrder(xml, imagePatch.zOrder)
          } else if (
            imagePatch &&
            (imagePatch.posOffsetX !== undefined || imagePatch.posOffsetY !== undefined)
          ) {
            // posOffset changed without wrap change: patchImageParagraphXml already rewrote it
          } else if (
            harmonizeZOrders &&
            original.type === 'image' &&
            original.imageZOrderNormalized &&
            (node.attrs?.imageWrap as ImageWrap | null) != null
          ) {
            // geometry-only edit (resize/align/rotate) on a sibling that still
            // carries a wild producer relativeHeight: re-encode base+rank on
            // top of the geometry patch — relativeHeight only, the anchor's
            // position basis and wrap bytes must survive (see applyImageZOrder)
            xml = applyImageZOrder(xml, original.imageZOrder)
          }
          if (imagePatch?.wrapDist) xml = setAnchorWrapDistances(xml, imagePatch.wrapDist)
          pushBlock({
            kind: 'xml',
            xml,
            ...(imageReplace
              ? {
                  replaceImage: {
                    base64: imageReplace.base64,
                    mime: imageReplace.mime as NewImage['mime'],
                    ...(pictureVectorOf(imageReplace.base64)
                      ? { svgBase64: pictureVectorOf(imageReplace.base64) }
                      : {}),
                  },
                }
              : {}),
            // new bytes drop the picture's link unless they are the linked file read again
            ...(imageLinkChanged || (imageReplace?.linked && imageLink) ? { imageLink } : {}),
          })
        } else if (tableTexts && stepBase) {
          changedCount++
          pushBlock({ kind: 'xml', xml: patchTableCellTexts(stepBase, tableTexts) })
        } else if (
          (textboxTexts ||
            textboxSizes ||
            textboxStyles ||
            textboxPositionChanged ||
            shapeMoves.length > 0 ||
            shapeWrapChanges.length > 0) &&
          stepBase
        ) {
          changedCount++
          let xml = stepBase
          if (textboxTexts) xml = patchTextboxParas(xml, textboxTexts)
          if (textboxSizes) xml = patchTextboxSizes(xml, textboxSizes)
          if (textboxStyles) xml = patchShapeStyles(xml, textboxStyles)
          for (const change of [...shapeWrapChanges].sort((a, b) => b.index - a.index)) {
            const location = {
              shapeId: change.shapeId,
              boxIndex: change.index,
              drawingIndex: original.textboxes?.[change.index]?.drawingIndex,
            }
            if (change.wrapChanged) {
              xml = applyShapeWrapAt(
                xml,
                location,
                change.wrap,
                change.zChanged ? change.z : undefined,
              )
            } else if (change.zChanged) {
              xml = applyShapeZOrderAt(xml, location, change.z ?? 0)
            }
          }
          for (const { index, shapeId, move } of shapeMoves) {
            const drawingIndex = original.textboxes?.[index]?.drawingIndex
            xml = moveShapeAnchorAt(xml, { shapeId, boxIndex: index, drawingIndex }, move)
          }
          const mirrored = node.attrs?.imageWrap as ImageWrap | typeof SHAPE_INLINE_WRAP | null
          // an inline shape has no position: a drag that preceded the inline
          // choice must not rebuild the anchor applyShapeWrapAt just removed
          if (textboxPositionChanged && mirrored !== SHAPE_INLINE_WRAP) {
            const firstBox = (node.attrs?.textboxes as TextboxDisplay[] | undefined)?.[0]
            const wrap =
              (firstBox ? shapeWrapOf(firstBox) : null) ??
              mirrored ??
              original.imageWrap ??
              'square-left'
            const rank =
              firstBox?.z !== undefined
                ? Number(firstBox.z)
                : node.attrs?.imageZOrder != null
                  ? Number(node.attrs.imageZOrder)
                  : undefined
            // a shape moved from where it is drawn keeps the frame those offsets measure from
            const frame = node.attrs?.imageOffsetFrame as {
              h: 'page' | 'margin' | 'column'
              v: 'page' | 'margin' | 'paragraph'
            } | null
            xml = applyImageWrap(
              xml,
              wrap,
              {
                x: textboxOffsetX!,
                y: textboxOffsetY!,
                ...(frame ? { relH: frame.h, relV: frame.v } : {}),
              },
              undefined,
              rank,
            )
          }
          pushBlock({ kind: 'xml', xml })
        } else if (fieldText && stepBase) {
          changedCount++
          pushBlock({ kind: 'xml', xml: patchFieldParagraphXml(stepBase, fieldText) })
        } else if (formulaXml) {
          changedCount++
          pushBlock({ kind: 'xml', xml: formulaXml })
        } else if (chartSize && stepBase) {
          changedCount++
          pushBlock({
            kind: 'xml',
            xml: patchDrawingExtent(stepBase, chartSize.w, chartSize.h),
          })
        } else if (
          harmonizeZOrders &&
          original.type === 'image' &&
          original.imageZOrderNormalized &&
          original.imageWrap &&
          stepBase
        ) {
          // untouched anchor still carrying a wild producer relativeHeight:
          // re-encode ONLY that attribute to base+rank so it stays ordered
          // against the anchors this session re-encoded (harmonizeZOrders
          // pre-scan). Position/wrap bytes stay untouched — the picture must
          // not shift from a reorder it wasn't even part of.
          changedCount++
          pushBlock({
            kind: 'xml',
            xml: applyImageZOrder(stepBase, original.imageZOrder),
          })
        } else if (member || copied || editedBase || resolvedBase !== null) {
          changedCount++
          pushBlock({ kind: 'xml', xml: stepBase! })
        } else {
          pushBlock({ kind: 'original', docxIndex: idx! })
        }
      } else if (idx !== null && idx !== undefined && originalByIndex.has(idx)) {
        // pasted copy: the anchor is consumed by the first occurrence, so clone from the block's own data
        const original = originalByIndex.get(idx)!
        const image = imageFromProtectedAttrs(node)
        if (image) {
          changedCount++
          pushBlock({ kind: 'image', image })
        } else if (original.originalXml) {
          changedCount++
          pushBlock({
            kind: 'xml',
            xml: stripAnchorMarkers(
              seqRenumberedXml(node, original) ??
                patchedFormulaXml(node, original) ??
                original.originalXml,
            ),
          })
        } else {
          console.warn('dropping unclonable copy of protected block', node.attrs?.label)
        }
      } else if (node.attrs?.genXml) {
        // editor-created table or other self-contained fragment
        changedCount++
        let xml = String(node.attrs.genXml)
        // brought in from another file and not touched since: its XML is not ours to rebuild
        if (node.attrs.genPristine && node.attrs.genPristine === blockFingerprint(node.attrs)) {
          pushBlock({ kind: 'xml', xml })
          continue
        }
        const table = node.attrs?.table as TableModel | null
        if (table && node.attrs?.blockType === 'table') {
          xml = patchTableCellTexts(
            xml,
            table.rows.map((row) => row.map((cell) => cell.paras)),
          )
        }
        // editor-generated TOC lines: write the auto-refreshed page number back
        // (right only — the title is already in the genXml, and a left+right
        // patch bails out entirely when the title text nodes don't line up)
        const genField = node.attrs?.fieldDisplay as FieldDisplay | null
        // (a line whose pages are runs of their own, bold or italic, keeps them apart from the separator)
        if (genField?.kind === 'tocLine' && genField.right) {
          if (genField.pageSep === undefined) xml = tocLineWithPage(xml, genField.right)
          else if (!genField.rightRuns?.length)
            xml = patchFieldTablePageXml(xml, genField.pageSep + genField.right)
        }
        // every line has its page now: the table is a result, not a request for Word to build it
        if (pagedTables.has(node)) xml = xml.replace(DIRTY_FIELD_BEGIN, '$1')
        // patch textbox paragraphs for newly-inserted textboxes/shapes with text
        const genTextboxes = node.attrs?.textboxes as TextboxDisplay[] | null
        const hasNonEmptyTextbox =
          genTextboxes != null &&
          genTextboxes.length > 0 &&
          genTextboxes.some((box) =>
            box.paras.some((p) => p.runs.some((r) => r.text !== '' || r.image)),
          )
        if (hasNonEmptyTextbox) {
          // editor-built XML has exactly one txbxContent per box, in box order
          xml = patchTextboxParas(xml, {
            byIndex: genTextboxes!.map((box) =>
              box.paras.map((p) => ({ runs: mergeRuns(p.runs), align: p.align ?? null })),
            ),
          })
        }
        // persist resize/autogrow of newly-inserted single-box shapes/lines;
        // horizontal lines keep their zero-height extent (display box is a grab band)
        const genBox = genTextboxes?.length === 1 ? genTextboxes[0] : null
        if (genBox && (genBox.widthPx || genBox.heightPx)) {
          xml = patchTextboxSizes(xml, [
            {
              wPx: genBox.widthPx ?? null,
              hPx: isStraightLineKind(genBox.prst) ? null : (genBox.heightPx ?? null),
            },
          ])
        }
        if (genBox) {
          xml = patchShapeStyles(xml, [
            {
              fillHex: genBox.fill ?? null,
              borderHex: genBox.borderColor ?? null,
              // undefined keeps the generated XML untouched when never edited
              rotDeg: genBox.rotDeg ?? undefined,
              toggleFlipH: !!genBox.flipH,
              toggleFlipV: !!genBox.flipV,
              borderWidthPx: genBox.borderWidthPx ?? undefined,
              vert: genBox.vert ?? null,
            },
          ])
        }
        // apply wrap changes for floating textboxes/shapes
        const genWrap = node.attrs?.imageWrap as ImageWrap | typeof SHAPE_INLINE_WRAP | null
        const genOffsetX =
          node.attrs?.imageOffsetXEmu != null ? Number(node.attrs.imageOffsetXEmu) : undefined
        const genOffsetY =
          node.attrs?.imageOffsetYEmu != null ? Number(node.attrs.imageOffsetYEmu) : undefined
        const genShape = {
          shapeId: (node.attrs?.textboxes as TextboxDisplay[] | undefined)?.[0]?.shapeId,
          boxIndex: 0,
        }
        if (genWrap === SHAPE_INLINE_WRAP) {
          xml = applyShapeWrapAt(xml, genShape, null)
        } else if (genWrap !== undefined && genWrap !== null) {
          const posOffset =
            genOffsetX !== undefined && genOffsetY !== undefined
              ? { x: genOffsetX, y: genOffsetY }
              : undefined
          // a moved shape rebuilds its position from the drag offsets; a pure
          // wrap change keeps the anchor's own position bytes
          xml = posOffset
            ? applyImageWrap(xml, genWrap, posOffset)
            : applyShapeWrapAt(xml, genShape, genWrap)
        }
        const genZ = node.attrs?.imageZOrder != null ? Number(node.attrs.imageZOrder) : undefined
        if (genZ !== undefined && genWrap !== SHAPE_INLINE_WRAP)
          xml = applyShapeZOrderAt(xml, genShape, genZ)
        pushBlock({ kind: 'xml', xml })
      } else if (node.attrs?.genImage) {
        changedCount++
        const image = { ...(node.attrs.genImage as NewImage) }
        // corrections baked before the save: the blip takes the corrected bytes
        const blipToken = node.attrs.pictureBlipToken as string | null
        if (blipToken) {
          const corrected = newPictureBytes(String(node.attrs.imageDataUrl ?? ''))
          if (corrected) {
            image.base64 = corrected.base64
            image.mime = corrected.mime
            if (corrected.svgBase64) image.svgBase64 = corrected.svgBase64
            else delete image.svgBase64
          }
        }
        const svgBase64 = pictureVectorOf(image.base64)
        if (svgBase64) image.svgBase64 = svgBase64
        // formatting set in the Picture Format tab (the layer is a placeholder
        // whose bytes this save swaps for an image part)
        const format = (node.attrs.pictureFormat as PictureFormat | null) ?? null
        if (format && hasPictureFormatting(format)) {
          if (format.layerEmbed.startsWith(NEW_PICTURE_TOKEN_PREFIX))
            registerHeldBytes(format.layerEmbed, String(node.attrs.imageLayerDataUrl ?? ''))
          image.pictureFormat = format
        }
        if (node.attrs.imageWidthPx) image.widthPx = Number(node.attrs.imageWidthPx)
        if (node.attrs.imageHeightPx) image.heightPx = Number(node.attrs.imageHeightPx)
        const align = node.attrs.imageAlign as NewImage['align'] | null
        if (align) image.align = align
        // the attrs carry the live state (wrap/drag/position-preset edits
        // mutate them, not the insert-time genImage payload): re-derive the
        // floating position or the drag is silently lost on save
        applyImageFloatAttrs(image, node.attrs)
        if (node.attrs.imageZOrder != null) image.zOrder = Number(node.attrs.imageZOrder)
        if (node.attrs.imageRotDeg) image.rotDeg = Number(node.attrs.imageRotDeg)
        if (node.attrs.imageFlipH) image.flipH = true
        if (node.attrs.imageFlipV) image.flipV = true
        if (node.attrs.imageAlt) image.altText = String(node.attrs.imageAlt)
        if (node.attrs.imageLink) image.linkTarget = String(node.attrs.imageLink)
        if (node.attrs.imageHlink) image.hyperlink = node.attrs.imageHlink as PictureHyperlink
        pushBlock({ kind: 'image', image })
      } else if (node.attrs?.genChart) {
        // in-place edits live in chartDisplay; the saved part reflects them
        changedCount++
        const spec = { ...(node.attrs.genChart as NewChart) }
        const display = node.attrs.chartDisplay as ChartDisplay | null
        if (display) {
          if (display.title !== undefined) spec.title = display.title
          spec.categories = display.categories
          spec.series = display.series.map((s, i) => ({
            name: s.name ?? spec.series[i]?.name ?? t('editorChartSeries', { num: i + 1 }),
            values: s.values,
          }))
        }
        pushBlock({
          kind: 'chart',
          chart: spec,
          ...(display?.widthPx && display.heightPx
            ? { extentPx: { w: display.widthPx, h: display.heightPx } }
            : {}),
        })
      } else {
        // picture that traveled through clipboard HTML (r136 cross-document
        // paste): no anchor and no genImage — rebuild from the preview bytes
        // or it silently vanishes on save
        const image = imageFromProtectedAttrs(node)
        if (image) {
          changedCount++
          pushBlock({ kind: 'image', image })
        }
      }
      // any other protected node without an anchor or generated payload cannot be regenerated; drop it
      continue
    }

    const generated = pmNodeToGeneratedBlock(node)
    const idx = validDocxIndex(node.attrs, expectedEpoch)
    const original = idx !== null ? originalByIndex.get(idx) : undefined
    if (
      original &&
      !usedIndexes.has(idx!) &&
      signatureOfBlock(original) === signatureOfGenerated(generated)
    ) {
      usedIndexes.add(idx!)
      mapAnchor(idx!)
      for (const end of ['commentStarts', 'commentEnds'] as const)
        for (const id of original[end] ?? []) newRangeEnds[end].add(id)
      pushBlock({ kind: 'original', docxIndex: idx! })
    } else {
      changedCount++
      // an in-place edit consumes its original anchor: it is replaced, not
      // deleted — and may reuse the anchor's original pPr bytes. A split twin
      // (anchor already consumed) gets no rawPPr, so revision records and
      // section props are never duplicated.
      const replacesOriginal = original !== undefined && !usedIndexes.has(idx!)
      dropCommentsHeldElsewhere(node, generated.runs)
      const inPlaceXml =
        replacesOriginal && !revision ? paragraphTextEditedInPlace(original!, generated) : null
      if (inPlaceXml !== null) {
        usedIndexes.add(idx!)
        mapAnchor(idx!)
        for (const end of ['commentStarts', 'commentEnds'] as const)
          for (const id of original![end] ?? []) newRangeEnds[end].add(id)
        if (inPlaceXml === original!.originalXml) {
          changedCount--
          pushBlock({ kind: 'original', docxIndex: idx! })
          continue
        }
        const block: SaveBlock = { kind: 'xml', xml: inPlaceXml, docxIndex: idx! }
        textInPlace.add(block)
        pushBlock(block)
        continue
      }
      if (replacesOriginal) {
        usedIndexes.add(idx!)
        mapAnchor(idx!)
        applyRawPPr(generated, original!)
      } else if (original) {
        // A split twin inherits the source node's attrs, but pPrChange and
        // bookmark anchors belong only to the anchored original.
        delete generated.pPrChange
        delete generated.numberingChange
        delete generated.sectPrChange
        delete generated.bookmarks
        delete generated.hiddenBookmarks
        // A grouped shell (partial open/close of a multi-block sdt) must be
        // emitted exactly once, by the anchor.
        if (generated.sdtShell?.group !== undefined) delete generated.sdtShell
      }
      // Twins of one paragraph all carry its comment ranges: the first written keeps them.
      // A range made on a twin after the split (a comment on the new empty line) is its own.
      for (const end of ['commentStarts', 'commentEnds'] as const) {
        const fresh = generated[end]?.filter((id) => !newRangeEnds[end].has(id))
        for (const id of fresh ?? []) newRangeEnds[end].add(id)
        if (fresh?.length) generated[end] = fresh
        else delete generated[end]
      }
      pushBlock({
        kind: 'generated',
        block: generated,
        ...(replacesOriginal ? { docxIndex: idx! } : {}),
      })
    }
  }

  const attachShell = (emit: { at: number; idx: number }, side: 'open' | 'close') => {
    const group = sdtGroupOf.get(emit.idx)!
    const shell = sdtGroupShells.get(group)!
    const add = side === 'open' ? shell.openXml : shell.closeXml
    const sb = saveBlocks[emit.at]
    if (sb.kind === 'original') {
      const xml = originalByIndex.get(emit.idx)?.originalXml
      if (xml === undefined) return
      saveBlocks[emit.at] = {
        kind: 'xml',
        xml: side === 'open' ? add + xml : xml + add,
        docxIndex: emit.idx,
        ...(sb.revision ? { revision: sb.revision } : {}),
      }
    } else if (sb.kind === 'generated') {
      const gShell = sb.block.sdtShell ?? { ...shell, openXml: '', closeXml: '' }
      // concatenate: a nested wrapper fragment may already sit here, and the
      // group open must precede it (the group close must follow it)
      if (side === 'open') gShell.openXml = add + (gShell.openXml ?? '')
      else gShell.closeXml = (gShell.closeXml ?? '') + add
      sb.block.sdtShell = gShell
    } else if (sb.kind === 'xml') {
      sb.xml = side === 'open' ? add + sb.xml : sb.xml + add
    }
  }
  // Nested content controls put inner wrapper fragments on MIDDLE members'
  // closeXml (between-children bytes: "</inner sdt><next inner sdt>"). A
  // deleted middle member must not take its fragment with it, or the group
  // saves unbalanced sdt XML. Reattach the fragment to the nearest surviving
  // member before it (else the first after), before the group-level open/close
  // rebalance below so the outer close still lands last.
  const appendXml = (at: number, frag: string, before: boolean, group: number) => {
    const sb = saveBlocks[at]
    if (sb.kind === 'original') {
      const xml = originalByIndex.get(sb.docxIndex)?.originalXml
      if (xml === undefined) return
      saveBlocks[at] = {
        kind: 'xml',
        xml: before ? frag + xml : xml + frag,
        docxIndex: sb.docxIndex,
        ...(sb.revision ? { revision: sb.revision } : {}),
      }
    } else if (sb.kind === 'generated') {
      const shell = sb.block.sdtShell ?? {
        ...sdtGroupShells.get(group)!,
        openXml: '',
        closeXml: '',
      }
      if (before) shell.openXml = frag + (shell.openXml ?? '')
      else shell.closeXml = (shell.closeXml ?? '') + frag
      sb.block.sdtShell = shell
    } else if (sb.kind === 'xml') {
      sb.xml = before ? frag + sb.xml : sb.xml + frag
    }
  }
  for (const [group, emits] of sdtGroupEmits) {
    const members = [...sdtGroupOf.entries()]
      .filter(([, g]) => g === group)
      .map(([idx]) => idx)
      .sort((a, b) => a - b)
    const last = members[members.length - 1]
    const sorted = [...emits].sort((a, b) => a.at - b.at)
    // deleted leading members all prepend to the first survivor: collect their
    // fragments in document order and prepend once, or they stack reversed
    const prefixFrags: string[] = []
    for (const idx of members) {
      if (idx === last || usedIndexes.has(idx)) continue
      const frag = originalByIndex.get(idx)?.sdtShell?.closeXml
      if (!frag) continue
      const prev = [...sorted].reverse().find((e) => e.idx < idx)
      if (prev) appendXml(prev.at, frag, false, group)
      else prefixFrags.push(frag)
    }
    if (prefixFrags.length > 0) appendXml(sorted[0].at, prefixFrags.join(''), true, group)
  }
  for (const [group, emits] of sdtGroupEmits) {
    const shell = sdtGroupShells.get(group)!
    if (shell.openXml && !emits.some((e) => e.open)) attachShell(emits[0], 'open')
    if (shell.closeXml && !emits.some((e) => e.close)) attachShell(emits[emits.length - 1], 'close')
  }

  const deletedCount = [...originalByIndex.keys()].filter((i) => !usedIndexes.has(i)).length
  // the trailing sectPr's record rides on a paragraph (blocksToPmDoc); a verdict there resolves the hidden block
  let trailingSectPrChange: SavePlan['trailingSectPrChange']
  // a host that was never attached or was deleted leaves the record pending in the file
  if (originalBlocks.some((b) => b.hidden && b.sectPrChange)) {
    for (const node of doc.content ?? []) {
      const raw = node.attrs?.sectPrChange as string | null | undefined
      if (!raw?.includes('"trailing":true')) continue
      if (raw.includes('"resolved":"reject"')) trailingSectPrChange = 'reject'
      else if (raw.includes('"resolved":"accept"')) trailingSectPrChange = 'accept'
    }
  }
  registerTextboxPictures(doc)
  return {
    saveBlocks,
    chartPatches,
    saveBlockIndexByDocx,
    newPictures: Object.fromEntries(newPictures),
    // a group needs two members that are still in the document
    groups: Array.from(groupMembers.values())
      .filter((members) => members.length > 1)
      .map((members) => ({ members })),
    carried,
    changedCount,
    deletedCount,
    totalOriginal: originalByIndex.size,
    ...(trailingSectPrChange ? { trailingSectPrChange } : {}),
  }
}

/**
 * Floating-position payload (wrap + placement) from the live node attrs — the
 * editor's source of truth after wrap/drag/position-preset edits, which mutate
 * the attrs but never the insert-time genImage payload. Writes posOffsetEmu
 * from the drag offsets, or the margin-relative align pair for Word position
 * presets, and clears stale fields so e.g. back-to-inline drops the anchor.
 */
function applyImageFloatAttrs(image: NewImage, attrs: Record<string, unknown>): void {
  const wrap = (attrs.imageWrap as ImageWrap | null) ?? null
  if (wrap) image.wrap = wrap
  else delete image.wrap
  const offX = attrs.imageOffsetXEmu != null ? Number(attrs.imageOffsetXEmu) : undefined
  const offY = attrs.imageOffsetYEmu != null ? Number(attrs.imageOffsetYEmu) : undefined
  if (wrap && offX !== undefined && offY !== undefined) {
    // NewImage.posOffsetEmu carries one basis for both axes: page wins over
    // margin (relH/relV are only set for page/margin-pinned floats; plain
    // drags keep the column/paragraph defaults applyImageWrap uses)
    const relH = attrs.imageRelH as string | null | undefined
    const relV = attrs.imageRelV as string | null | undefined
    const relativeTo =
      relH === 'page' || relV === 'page'
        ? 'page'
        : relH === 'margin' || relV === 'margin'
          ? 'margin'
          : undefined
    image.posOffsetEmu = { x: offX, y: offY, ...(relativeTo ? { relativeTo } : {}) }
  } else {
    delete image.posOffsetEmu
  }
  const dist = blockWrapDistOf(attrs)
  if (wrap && Object.values(dist).some((v) => v !== undefined)) image.wrapDistEmu = dist
  else delete image.wrapDistEmu
  const posH = attrs.imagePosH as NewImage['posH'] | null
  const posV = attrs.imagePosV as NewImage['posV'] | null
  if (wrap && image.posOffsetEmu === undefined && posH && posV) {
    // margin-relative wp:align pair — the same bytes imagePatchOf produces for
    // original images via applyImageWrap's marginAlign (numeric offsets win
    // when both are present, matching applyImageWrap's own priority)
    image.posH = posH
    image.posV = posV
  } else {
    delete image.posH
    delete image.posV
  }
}

/** rebuild a pasted image copy from its preview bytes; null when not materializable */
function imageFromProtectedAttrs(node: PmNode): NewImage | null {
  if (node.attrs?.blockType !== 'image') return null
  const src = String(node.attrs?.imageDataUrl ?? '')
  const lazy = parseLazyMediaUrl(src)
  const m = lazy ? null : /^data:(image\/(?:png|jpeg|gif));base64,(.+)$/.exec(src)
  const widthPx = Number(node.attrs?.imageWidthPx)
  const heightPx = Number(node.attrs?.imageHeightPx)
  if ((!m && !lazy) || !widthPx || !heightPx) return null
  const image: NewImage = lazy
    ? { base64: '', mime: 'image/png', sourcePart: lazy.partPath, widthPx, heightPx }
    : { base64: m![2], mime: m![1] as NewImage['mime'], widthPx, heightPx }
  const svgBase64 = pictureVectorOf(image.base64)
  if (svgBase64) image.svgBase64 = svgBase64
  const align = node.attrs?.imageAlign as NewImage['align'] | null
  if (align) image.align = align
  applyImageFloatAttrs(image, node.attrs)
  if (node.attrs?.imageZOrder != null) image.zOrder = Number(node.attrs.imageZOrder)
  if (node.attrs?.imageRotDeg) image.rotDeg = Number(node.attrs.imageRotDeg)
  if (node.attrs?.imageFlipH) image.flipH = true
  if (node.attrs?.imageFlipV) image.flipV = true
  if (node.attrs?.imageAlt) image.altText = String(node.attrs.imageAlt)
  if (node.attrs?.imageHlink) image.hyperlink = node.attrs.imageHlink as PictureHyperlink
  return image
}

/** cloned XML must not repeat the anchor's bookmark/comment ids */
function stripAnchorMarkers(xml: string): string {
  return xml.replace(
    /<w:(?:bookmarkStart|bookmarkEnd|commentRangeStart|commentRangeEnd|commentReference)\b[^>]*\/>/g,
    '',
  )
}

/** chart data changes vs the parsed model; null when untouched or unpatchable */
function chartPatchOf(node: PmNode, original: Block): ChartPartEdit | null {
  const current = node.attrs?.chartDisplay as ChartDisplay | null
  const initial = original.chartDisplay
  if (!current || !initial || current.partPath !== initial.partPath) return null
  if (initial.rebuildable) {
    const dataOf = (d: ChartDisplay) =>
      JSON.stringify([d.title, d.categories, d.series.map((s) => [s.name, s.values])])
    if (dataOf(current) === dataOf(initial)) return null
    return { partPath: initial.partPath, patch: {}, rebuild: current }
  }
  if (
    current.series.length !== initial.series.length ||
    current.categories.length !== initial.categories.length
  ) {
    return null
  }
  const patch: ChartPatch = {}
  if (initial.title !== undefined && (current.title ?? '') !== initial.title) {
    patch.title = current.title ?? ''
  }
  let catChanged = false
  const categories = current.categories.map((cat, i) => {
    if (cat === initial.categories[i]) return null
    catChanged = true
    return cat
  })
  if (catChanged) patch.categories = categories
  let serChanged = false
  const series = current.series.map((ser, i): ChartSeriesPatch | null => {
    const orig = initial.series[i]
    if (ser.values.length !== orig.values.length) return null
    const serPatch: ChartSeriesPatch = {}
    if (orig.name !== undefined && (ser.name ?? '') !== orig.name) serPatch.name = ser.name ?? ''
    let valChanged = false
    const values = ser.values.map((value, j) => {
      // gaps in the cache have no pt to patch; they stay read-only
      if (value === orig.values[j] || orig.values[j] === null) return null
      valChanged = true
      return value
    })
    if (valChanged) serPatch.values = values
    if (Object.keys(serPatch).length === 0) return null
    serChanged = true
    return serPatch
  })
  if (serChanged) patch.series = series
  if (Object.keys(patch).length === 0) return null
  return { partPath: initial.partPath, patch }
}

interface ImageBlockPatch {
  widthPx?: number
  heightPx?: number
  align?: 'left' | 'center' | 'right' | null
  /** null = back to inline; undefined = wrap unchanged */
  wrap?: ImageWrap | null
  /** stacking rank among overlapping anchors (bring-forward/send-back); undefined = keep */
  zOrder?: number
  /** posOffset in EMU for free-position floating images; undefined = keep */
  posOffsetX?: number
  posOffsetY?: number
  posXFromMargin?: boolean
  /** margin-relative align pair (Word position-gallery presets); undefined = keep */
  posH?: 'left' | 'center' | 'right'
  posV?: 'top' | 'center' | 'bottom'
  /** rotation (deg clockwise, 0 removes) / mirror flips; undefined = keep */
  rotDeg?: number
  flipH?: boolean
  flipV?: boolean
  /** alternative text; '' removes; undefined = keep */
  altText?: string
  /** where the picture leads when followed; null takes the link off; undefined = keep */
  hyperlink?: PictureHyperlink | null
  crop?: { l: number; t: number; r: number; b: number }
  /** picture formatting (Picture Format tab); undefined = keep */
  pictureFormat?: PictureFormat
  /** placeholder of the corrected picture the blip takes; undefined = keep */
  blipRId?: string
  /** wp:effectExtent for the formatting's reach, EMU; undefined = keep */
  effectExtent?: EffectExtent
  /** relativeFrom of an offset whose frame changed; undefined = keep */
  relH?: 'page' | 'margin' | 'column'
  relV?: 'page' | 'margin' | 'paragraph'
  wrapDist?: AnchorWrapDistances
}

function blockWrapDistOf(attrs: Record<string, unknown> | undefined): AnchorWrapDistances {
  const side = (name: string): number | undefined =>
    attrs?.[name] != null ? Number(attrs[name]) : undefined
  return {
    topEmu: side('imageWrapDistTopEmu'),
    bottomEmu: side('imageWrapDistBottomEmu'),
    leftEmu: side('imageWrapDistLeftEmu'),
    rightEmu: side('imageWrapDistRightEmu'),
  }
}

/**
 * A save reads the file back, where the children of a group taken apart are
 * drawings of one paragraph, hence one node. `next` (the file as read) with
 * them kept as the separate nodes `prev` (the editor) had; where the two do
 * not line up, `next` as read.
 */
export function keepGroupMembersApart(prev: PmNode, next: PmNode): PmNode {
  const before = prev.content ?? []
  const after = next.content ?? []
  if (!before.some((node) => node.attrs?.carried)) return next
  if (before.filter((node) => !node.attrs?.carried).length !== after.length) return next
  const boxCount = (node: PmNode): number =>
    (node.attrs?.textboxes as unknown[] | null | undefined)?.length ?? 0
  const content: PmNode[] = []
  let at = 0
  for (let i = 0; i < before.length; i++) {
    if (before[i].attrs?.carried) return next
    const read = after[at++]
    let end = i + 1
    while (end < before.length && before[end].attrs?.carried) end++
    const members = before.slice(i, end)
    const same =
      members.length > 1 &&
      !!before[i].attrs?.member &&
      read.type === 'docProtected' &&
      boxCount(read) === members.reduce((sum, node) => sum + boxCount(node), 0)
    if (same) {
      const [host, ...carried] = members
      content.push(
        {
          ...host,
          attrs: {
            ...host.attrs,
            docxIndex: read.attrs?.docxIndex,
            ...(read.attrs && 'docxEpoch' in read.attrs ? { docxEpoch: read.attrs.docxEpoch } : {}),
          },
        },
        ...carried,
      )
    } else {
      content.push(read)
    }
    i = end - 1
  }
  return { ...next, content }
}

/** A child of a group taken apart as a block of the file: its edits are told from, and patched into, its own paragraph. */
function memberOriginal(node: PmNode): Block | null {
  const member = node.attrs?.member as GroupMemberSource | null | undefined
  if (!member) return null
  return {
    id: 'group-member',
    type: 'passthrough',
    docxIndex: null,
    originalXml: member.xml,
    textboxes: member.boxes,
    imageOffsetXEmu: member.xEmu,
    imageOffsetYEmu: member.yEmu,
  }
}

/** clear of the ids Word and the save hand out */
const COPY_DOCPR_ID_BASE = 500_000_000

/**
 * The paragraph a second copy of a file's picture saves from: the first copy has the file's own.
 * Only for a picture that shows more than its bytes (a crop, a recolour, an outline), which a
 * picture made from the bytes would lose. Null for the rest.
 */
function pictureCopySource(node: PmNode, original: Block | undefined, id: number): Block | null {
  const xml = original?.originalXml
  if (!xml || original.type !== 'image' || node.attrs?.blockType !== 'image') return null
  const a = node.attrs
  if (!a.imageCrop && !a.imageEffects && !a.imageFillRect && !a.imageBorder) return null
  if ((xml.match(/<pic:pic[\s>]/g) ?? []).length !== 1 || /<w:sectPr\b/.test(xml)) return null
  return {
    ...original,
    originalXml: stripAnchorMarkers(xml)
      .replace(/(<wp:docPr\b[^>]*?\sid=")[^"]*(")/, `$1${id}$2`)
      .replace(/\sw14:(?:paraId|textId)="[^"]*"/g, ''),
  }
}

/** size/align/wrap changes on an original image block; null when untouched */
function imagePatchOf(node: PmNode, original: Block): ImageBlockPatch | null {
  if (original.type !== 'image' || node.attrs?.blockType !== 'image') return null
  const patch: ImageBlockPatch = {}
  const w = node.attrs?.imageWidthPx ? Number(node.attrs.imageWidthPx) : null
  const h = node.attrs?.imageHeightPx ? Number(node.attrs.imageHeightPx) : null
  if (w && h && (w !== (original.imageWidthPx ?? null) || h !== (original.imageHeightPx ?? null))) {
    patch.widthPx = w
    patch.heightPx = h
  }
  const align = (node.attrs?.imageAlign as 'left' | 'center' | 'right' | null) ?? null
  if (align !== (original.imageAlign ?? null)) {
    patch.align = align
  }
  const wrap = (node.attrs?.imageWrap as ImageWrap | null) ?? null
  if (wrap !== (original.imageWrap ?? null)) {
    patch.wrap = wrap
  }
  const zOrder = node.attrs?.imageZOrder != null ? Number(node.attrs.imageZOrder) : undefined
  if (zOrder !== undefined && zOrder !== (original.imageZOrder ?? undefined)) {
    patch.zOrder = zOrder
  }
  // posOffset for free-position floating images
  const posOffsetX =
    node.attrs?.imageOffsetXEmu != null ? Number(node.attrs.imageOffsetXEmu) : undefined
  const posOffsetY =
    node.attrs?.imageOffsetYEmu != null ? Number(node.attrs.imageOffsetYEmu) : undefined
  if (posOffsetX !== undefined && posOffsetX !== (original.imageOffsetXEmu ?? undefined)) {
    patch.posOffsetX = posOffsetX
    // a side-margin strip picture is read restated from the text area's left edge
    if (original.imageRelH === 'margin') patch.posXFromMargin = true
  }
  if (posOffsetY !== undefined && posOffsetY !== (original.imageOffsetYEmu ?? undefined)) {
    patch.posOffsetY = posOffsetY
  }
  const rotDeg = node.attrs?.imageRotDeg != null ? Number(node.attrs.imageRotDeg) : 0
  if (rotDeg !== (original.imageRotDeg ?? 0)) patch.rotDeg = rotDeg
  const flipH = !!node.attrs?.imageFlipH
  const flipV = !!node.attrs?.imageFlipV
  if (flipH !== (original.imageFlipH ?? false)) patch.flipH = flipH
  if (flipV !== (original.imageFlipV ?? false)) patch.flipV = flipV
  const altText = String(node.attrs?.imageAlt ?? '')
  if (altText !== (original.imageAlt ?? '')) patch.altText = altText
  const hyperlink = (node.attrs?.imageHlink as PictureHyperlink | null) ?? null
  if (!samePictureHyperlink(hyperlink, original.imageHlink)) patch.hyperlink = hyperlink
  // new bytes drop the file's crop with the old ones; a crop on the same bytes is written
  // (and removing it writes an empty crop so the file's a:srcRect goes)
  const crop = node.attrs?.imageCrop as ImageBlockPatch['crop'] | null
  const was = original.imageCrop
  if (!node.attrs?.imageReplace && (crop || was)) {
    const now = { l: crop?.l ?? 0, t: crop?.t ?? 0, r: crop?.r ?? 0, b: crop?.b ?? 0 }
    if ((['l', 't', 'r', 'b'] as const).some((side) => now[side] !== (was?.[side] ?? 0)))
      patch.crop = now
  }
  const posH = (node.attrs?.imagePosH as ImageBlockPatch['posH'] | null) ?? null
  const posV = (node.attrs?.imagePosV as ImageBlockPatch['posV'] | null) ?? null
  if (
    posH &&
    posV &&
    (posH !== (original.imagePosH ?? null) || posV !== (original.imagePosV ?? null))
  ) {
    patch.posH = posH
    patch.posV = posV
    // the position pair is written by applyImageWrap, which only runs when wrap is in the patch
    if (patch.wrap === undefined) patch.wrap = wrap
  }
  const placed = wrap && posOffsetX !== undefined && posOffsetY !== undefined && !patch.posH
  const relH = (node.attrs?.imageRelH as string | null) ?? null
  const relV = (node.attrs?.imageRelV as string | null) ?? null
  // an axis whose frame stayed keeps the file's own, which may be one only read here
  if (placed && relH !== (original.imageRelH ?? null)) {
    patch.relH = relH === 'page' || relH === 'margin' ? relH : 'column'
    patch.posOffsetX = posOffsetX
  }
  if (placed && relV !== (original.imageRelV ?? null) && relV !== 'line') {
    patch.relV = relV === 'page' || relV === 'margin' ? relV : 'paragraph'
    patch.posOffsetY = posOffsetY
  }
  if (wrap) {
    const dist = blockWrapDistOf(node.attrs)
    const edited =
      (dist.topEmu ?? original.imageWrapDistTopEmu) !== original.imageWrapDistTopEmu ||
      (dist.bottomEmu ?? original.imageWrapDistBottomEmu) !== original.imageWrapDistBottomEmu ||
      (dist.leftEmu ?? original.imageWrapDistLeftEmu) !== original.imageWrapDistLeftEmu ||
      (dist.rightEmu ?? original.imageWrapDistRightEmu) !== original.imageWrapDistRightEmu
    // a rebuilt anchor starts from the default distances
    if (edited || patch.wrap !== undefined) patch.wrapDist = dist
  }
  // picture formatting set in the Picture Format tab
  const format = (node.attrs?.pictureFormat as PictureFormat | null) ?? EMPTY_PICTURE_FORMAT
  if (formatKey(format) !== formatKey(original.pictureFormat ?? EMPTY_PICTURE_FORMAT)) {
    patch.pictureFormat = format
    // the line or the wrap makes room for what the formatting draws past the picture
    const effW = Number(node.attrs?.imageWidthPx)
    const effH = Number(node.attrs?.imageHeightPx)
    if (effW > 0 && effH > 0)
      patch.effectExtent = pictureEffectExtent(format, {
        extW: effW * EMU_PER_PX_IMAGE,
        extH: effH * EMU_PER_PX_IMAGE,
        rot: Number(node.attrs?.imageRotDeg ?? 0) || 0,
      })
  }
  // corrections baked before the save: the blip takes the corrected bytes, the layer the original
  const blipToken = node.attrs?.pictureBlipToken as string | null
  if (blipToken && registerHeldBytes(blipToken, String(node.attrs?.imageDataUrl ?? '')))
    patch.blipRId = blipToken
  if (format.layerEmbed.startsWith(NEW_PICTURE_TOKEN_PREFIX))
    registerHeldBytes(format.layerEmbed, String(node.attrs?.imageLayerDataUrl ?? ''))
  return Object.keys(patch).length > 0 ? patch : null
}

/** gridGap placeholders have no w:tc in the original XML: drop them so the
 *  patch grid's indexes line up with document-order w:tc segments */
function patchableCells(row: TableCell[] | undefined): TableCell[] {
  return (row ?? []).filter((cell) => !cell.gridGap)
}

function cellParagraphResolution(paragraph: PmNode): TableParagraph['pPrResolution'] {
  const resolution = paragraph.attrs?.pPrResolution
  if (
    resolution &&
    typeof resolution === 'object' &&
    'source' in resolution &&
    typeof resolution.source === 'string' &&
    'mode' in resolution &&
    (resolution.mode === 'accept' || resolution.mode === 'reject')
  ) {
    return { source: resolution.source, mode: resolution.mode }
  }
  return undefined
}

function cellParagraphPropertiesPatch(
  cell: TableCell,
  original: TableCell,
): readonly CellParagraphPropertiesPatch[] | undefined {
  const current = cell.richParas
  const before = original.richParas
  if (!before || !current?.some((p) => p.pPrResolution) || current.length !== before.length) return
  // a record carries no identity of its own when w:id is absent, so two paragraphs can hold the
  // same one: each takes the original with its text, else the one in its place, else any left
  const identityOf = (paragraph: TableParagraph) =>
    paragraph.pPrChange ?? paragraph.pPrResolution?.source
  const textOf = (paragraph: TableParagraph) => paragraph.runs.map((run) => run.text).join('')
  const sources: (number | undefined)[] = current.map(() => undefined)
  const taken = new Set<number>()
  const claim = (fits: (candidate: number, index: number) => boolean) =>
    current.forEach((paragraph, index) => {
      const identity = identityOf(paragraph)
      if (identity === undefined || sources[index] !== undefined) return
      const candidates = before.flatMap((original, candidate) =>
        original.pPrChange === identity && !taken.has(candidate) && fits(candidate, index)
          ? [candidate]
          : [],
      )
      const source = candidates.includes(index) ? index : candidates[0]
      if (source === undefined) return
      sources[index] = source
      taken.add(source)
    })
  const sameText = (candidate: number, index: number) =>
    textOf(before[candidate]) === textOf(current[index])
  // one that has not moved goes first, so an edit that makes two texts alike cannot take its original
  claim((candidate, index) => candidate === index && sameText(candidate, index))
  claim(sameText)
  claim(() => true)
  const represented = new Set(sources)
  const patches = current.map((paragraph, index): CellParagraphPropertiesPatch => {
    const source = sources[index]
    const mode = paragraph.pPrChange ? undefined : paragraph.pPrResolution?.mode
    if (source !== index && cell.nestedTables?.length) return null
    if (source === undefined) return represented.has(index) ? 'clear' : null
    return source !== index || mode ? { source, mode } : null
  })
  return patches.some(Boolean) ? patches : undefined
}

/** per-cell text changes on an original table block; null when untouched */
function tableTextsPatch(node: PmNode, original: Block): (string[] | null)[][] | null {
  if (original.type !== 'table' || node.attrs?.blockType !== 'table') return null
  const current = node.attrs?.table as TableModel | null
  const orig = original.table
  if (!current || !orig) return null
  let changed = false
  const texts = current.rows.map((row, r) => {
    const origRow = patchableCells(orig.rows[r])
    return patchableCells(row).map((cell, c) => {
      const originalCell = origRow[c]
      if (!originalCell || cell.vMerge === 'continue') return null
      if (cell.paras.join('\n') === originalCell.paras.join('\n')) return null
      changed = true
      return cell.paras
    })
  })
  return changed ? texts : null
}

function tableTextsPatchFromModel(
  current: TableModel,
  original: Block,
): (CellTextsPatch | null)[][] | null {
  if (original.type !== 'table' || !original.table) return null
  let changed = false
  const texts = current.rows.map((row, r) => {
    const origRow = patchableCells(original.table!.rows[r])
    return patchableCells(row).map((cell, c): CellTextsPatch | null => {
      const originalCell = origRow[c]
      // the PM model never carries continuation-cell content: their original bytes stay
      if (!originalCell || cell.vMerge === 'continue') return null
      const pPrPatches = cellParagraphPropertiesPatch(cell, originalCell)
      // nested tables: diff cell texts per table; changes go through the recursive surgical patch
      if (cell.nestedTables?.length && originalCell.nestedTables?.length) {
        const nested = cell.nestedTables.map((nt, i) => {
          const origNt = originalCell.nestedTables![i]
          if (!origNt) return null
          const grid = nestedTextsDiff(nt, origNt)
          return grid
        })
        if (nested.some((g) => g !== null) || pPrPatches) {
          changed = true
          return { nested, pPrPatches }
        }
        return null
      }
      const origTexts = parsedCellParaTexts(originalCell)
      const rich = cell.richParas
      const origRich = originalCell.richParas
      const hasMathChange =
        !!rich &&
        rich.length === origTexts.length &&
        rich.some((p, i) => cellParaMathChanged(p.runs, origRich?.[i]?.runs))
      if (cell.paras.join('\n') === origTexts.join('\n') && !hasMathChange) {
        if (!pPrPatches) return null
        changed = true
        return { pPrPatches }
      }
      changed = true
      // rich paragraph patches keep per-run formatting, hyperlinks and images;
      // untouched paragraphs (per-index text and math match) keep their original bytes
      if (rich && rich.length === cell.paras.length) {
        if (rich.length === origTexts.length) {
          const paras = rich.map((p, i): CellParaPatch =>
            p.runs.map((run) => run.text).join('') === origTexts[i] &&
            !cellParaMathChanged(p.runs, origRich?.[i]?.runs)
              ? null
              : cellParaPatch(p.runs, origRich?.[i]?.runs),
          )
          return pPrPatches ? { paras, pPrPatches } : paras
        }
        const paras = rich.map((p): CellParaPatch => ({ runs: p.runs }))
        return pPrPatches ? { paras, pPrPatches } : paras
      }
      return pPrPatches ? { paras: cell.paras, pPrPatches } : cell.paras
    })
  })
  return changed ? texts : null
}

/** a cell paragraph's new runs; when its original runs are known the engine first tries the text in place */
function cellParaPatch(runs: Run[], original: Run[] | undefined): CellParaPatch {
  if (!original) return { runs }
  return {
    runs,
    inPlace: (xml) => textEditedInPlace(xml, original, runs, runIdentity),
  }
}

function cellParaMathChanged(current: Run[], original: Run[] | undefined): boolean {
  const mathItems = (runs: Run[]) => {
    const items: string[] = []
    let offset = 0
    for (const run of runs) {
      if (run.math) items.push(JSON.stringify([offset, run.math.omml, run.math.oleXml]))
      if (run.mathTypeFieldXml !== undefined)
        items.push(JSON.stringify([offset, run.mathTypeFieldXml]))
      offset += run.text.length
    }
    return items
  }
  const cur = mathItems(current)
  const orig = mathItems(original ?? [])
  return cur.length !== orig.length || cur.some((m, i) => m !== orig[i])
}

/**
 * Original-cell paragraph texts in the same encoding the PM model uses (run
 * texts with tabs/breaks/symbols as control/decoded chars). The parse-side
 * paras cache is built with a plain text extractor that drops them, so
 * comparing against it flags every break/tab/symbol cell as edited and sends
 * the whole untouched table through the lossy cell-text patch.
 */
function parsedCellParaTexts(cell: TableCell): string[] {
  return cell.richParas?.length
    ? cell.richParas.map((p) => p.runs.map((run) => run.text).join(''))
    : cell.paras
}

/** per-cell text diff of one nested table; null = untouched cell, null entry = untouched paragraph */
function nestedTextsDiff(
  current: TableModel,
  original: TableModel,
): (CellParaPatch[] | null)[][] | null {
  if (current.rows.length !== original.rows.length) return null
  let changed = false
  const grid = current.rows.map((row, r) => {
    const origRow = patchableCells(original.rows[r])
    return patchableCells(row).map((cell, c): CellParaPatch[] | null => {
      const originalCell = origRow[c]
      if (!originalCell || cell.vMerge === 'continue') return null
      const text = cell.paras.join('\n')
      const richTexts = parsedCellParaTexts(originalCell)
      if (text === originalCell.paras.join('\n') || text === richTexts.join('\n')) return null
      changed = true
      // a writer that set the text alone leaves runs that no longer say it
      const rich =
        cell.richParas?.length === cell.paras.length &&
        cell.richParas.every((p, i) => p.runs.map((run) => run.text).join('') === cell.paras[i])
          ? cell.richParas
          : null
      const patch = (i: number): CellParaPatch => (rich ? { runs: rich[i].runs } : cell.paras[i])
      if (cell.paras.length !== originalCell.paras.length) return cell.paras.map((_, i) => patch(i))
      const origRich =
        originalCell.richParas?.length === cell.paras.length ? originalCell.richParas : null
      return cell.paras.map((p, i) =>
        p === originalCell.paras[i] || p === richTexts[i]
          ? null
          : rich
            ? cellParaPatch(rich[i].runs, origRich?.[i].runs)
            : patch(i),
      )
    })
  })
  return changed ? grid : null
}

/** rich-run signature of one textbox paragraph, for per-paragraph change detection.
 * List identity (numId/ilvl/kind) participates: toggling a list on or off must
 * reach the byte patch even when the runs are untouched; the marker TEXT stays
 * out — its per-box counters are recomputed on both sides and may drift. */
export function textboxParaSignature(para: TextboxDisplay['paras'][number]): string {
  const m = para.listMarker
  const list = m ? [m.numId ?? null, m.ilvl ?? null, m.kind ?? null] : null
  return JSON.stringify([
    para.align ?? null,
    para.indentLeft ?? null,
    normalizedRuns(para.runs),
    list,
    para.pPrResolved ?? null,
  ])
}

/** all-empty sub-editor content counts as "still no text" for a paras:[] box */
export function boxStillEmpty(paras: TextboxDisplay['paras']): boolean {
  return paras.every((p) => p.runs.every((r) => r.text === '' && !r.image))
}

/**
 * Per-box, per-paragraph rich-run patches on an original textbox block,
 * addressed by the box's txbxIndex (or shapeId for a box gaining its first
 * text); null when untouched. Unchanged paragraphs stay null so the engine
 * keeps their original bytes.
 */
function textboxParasPatch(node: PmNode, original: Block): TextboxParasPatchSet | null {
  const current = node.attrs?.textboxes as TextboxDisplay[] | null
  const orig = original.textboxes
  if (!current || !orig || current.length !== orig.length) return null
  const byIndex: (TextboxParaPatch | null)[][] = []
  const inject: Array<{ shapeId: string; paras: TextboxParaPatch[] }> = []
  current.forEach((box, i) => {
    const origBox = orig[i]
    const origParas = origBox.paras
    const same =
      box.paras.length === origParas.length &&
      box.paras.every((p, j) => textboxParaSignature(p) === textboxParaSignature(origParas[j]))
    if (same || (origParas.length === 0 && boxStillEmpty(box.paras))) return
    if (origBox.txbxIndex !== undefined) {
      byIndex[origBox.txbxIndex] = box.paras.map((p, j) => {
        if (
          j < origParas.length &&
          textboxParaSignature(p) === textboxParaSignature(origParas[j])
        ) {
          return null
        }
        // align/numPr are always explicit so a removed alignment or list
        // membership also clears w:jc / w:numPr
        const m = p.listMarker
        // indentLeft may be inherited (style character units), so it is only
        // written when the editor moved it; align/numPr stay always explicit
        const origIndent = origParas[j]?.indentLeft ?? null
        const indent = p.indentLeft ?? null
        return {
          runs: mergeRuns(p.runs),
          align: p.align ?? null,
          numPr: m?.numId != null ? { numId: m.numId, ilvl: m.ilvl ?? 0 } : null,
          ...(indent !== origIndent ? { indentLeft: indent } : {}),
          // a resolved paragraph-property revision rides the patch: accept
          // strips the record, reject swaps the pPr for the record's old one
          ...(p.pPrResolved && origParas[j]?.pPrChangeInfo ? { pPrResolution: p.pPrResolved } : {}),
        }
      })
    } else if (origBox.shapeId) {
      inject.push({
        shapeId: origBox.shapeId,
        paras: box.paras.map((p) => ({
          runs: mergeRuns(p.runs),
          align: p.align ?? null,
          numPr:
            p.listMarker?.numId != null
              ? { numId: p.listMarker.numId, ilvl: p.listMarker.ilvl ?? 0 }
              : null,
          ...(p.indentLeft != null ? { indentLeft: p.indentLeft } : {}),
        })),
      })
    }
  })
  if (byIndex.length === 0 && inject.length === 0) return null
  return {
    ...(byIndex.length > 0 ? { byIndex } : {}),
    ...(inject.length > 0 ? { inject } : {}),
  }
}

/** whitespace-collapsed paragraph text, so the replayed bytes and the display
 * model line up despite their independent encodings of tabs and breaks */
const normParaText = (t: string) => t.replace(/\s+/g, ' ').trim()

/** greedy pairing of the replayed paragraph texts to runs of original
 * paragraph indices (a rejected paragraph mark absorbs the following
 * paragraphs into its own); null when the two lists cannot be lined up */
function groupParasByReplay(
  replayed: readonly string[],
  origTexts: readonly string[],
): Array<[number, number]> | null {
  const groups: Array<[number, number]> = []
  let j = 0
  for (const target of replayed) {
    let acc = ''
    let matched = -1
    for (let k = j; k < origTexts.length; k++) {
      acc += origTexts[k]
      if (normParaText(acc) === normParaText(target)) {
        matched = k + 1
        break
      }
    }
    if (matched === -1) return null
    groups.push([j, matched])
    j = matched
  }
  return j === origTexts.length ? groups : null
}

/**
 * Re-index a textbox paragraph patch set against the replayed base's
 * structure. The patch entries pair with original.textboxes paragraphs by
 * index, but a replayed paragraph-mark rejection merges base paragraphs —
 * pairing against the original then emits the merged paragraph (a "keep")
 * while the absorbed paragraph's patch regenerates its content again, so the
 * saved box carries the text twice. The replayed paragraphs group the
 * original ones back into the paragraphs that actually exist; a group with
 * any changed entry re-emits the merged paragraph from the current display
 * runs (the surviving paragraph's pPr is the first of the group, which the
 * replay kept), a fully unchanged group keeps the replayed bytes. Boxes that
 * cannot be lined up keep their original-index patches.
 */
function alignTextboxParasToReplay(
  node: PmNode,
  original: Block,
  patches: TextboxParasPatchSet,
  replayedXml: string,
): TextboxParasPatchSet {
  const current = node.attrs?.textboxes as TextboxDisplay[] | null
  const orig = original.textboxes
  if (!current || !orig || !patches.byIndex) return patches
  const replayed = textboxParaTexts(replayedXml)
  const byIndex = [...patches.byIndex]
  let changed = false
  current.forEach((box, i) => {
    const origBox = orig[i]
    const t = origBox.txbxIndex
    if (t === undefined) return
    const patchList = byIndex[t]
    const replayParas = replayed[t]
    if (!patchList || !replayParas || replayParas.length === origBox.paras.length) return
    const groups = groupParasByReplay(
      replayParas,
      origBox.paras.map((p) => p.runs.map((r) => r.text).join('')),
    )
    if (!groups) return
    const next: (TextboxParaPatch | null)[] = []
    for (const [from, to] of groups) {
      // trailing paragraphs dropped in the editor: a shorter list drops them from the box
      if (from >= box.paras.length) break
      const touched = Array.from({ length: to - from }, (_, x) => from + x).some(
        (j) => j < patchList.length && patchList[j] != null,
      )
      if (!touched) {
        next.push(null)
        continue
      }
      const kept = box.paras.slice(from, Math.min(to, box.paras.length))
      const first = box.paras[from]
      const m = first.listMarker
      const origIndent = origBox.paras[from]?.indentLeft ?? null
      const indent = first.indentLeft ?? null
      next.push({
        runs: kept.flatMap((p) => mergeRuns(p.runs)),
        align: first.align ?? null,
        numPr: m?.numId != null ? { numId: m.numId, ilvl: m.ilvl ?? 0 } : null,
        ...(indent !== origIndent ? { indentLeft: indent } : {}),
      })
    }
    // paragraphs the editor added beyond the original keep their own patches
    for (let j = origBox.paras.length; j < patchList.length; j++) next.push(patchList[j] ?? null)
    byIndex[t] = next
    changed = true
  })
  return changed ? { ...patches, byIndex } : patches
}

const sameRelSize = (a: RelSize | undefined, b: RelSize | undefined): boolean =>
  a?.from === b?.from && a?.pct === b?.pct

function textboxSizesPatch(node: PmNode, original: Block): (TextboxSizePatch | null)[] | null {
  const current = node.attrs?.textboxes as TextboxDisplay[] | null
  const initial = original.textboxes
  if (!current || !initial || current.length !== initial.length) return null
  let changed = false
  const sizes = current.map((box, index) => {
    // a resize on an autofit box (no initial heightPx) pins its height:
    // patchTextboxSizes drops spAutoFit so Word honors the fixed extent
    const wPx = box.widthPx && box.widthPx !== initial[index].widthPx ? box.widthPx : null
    const hPx = box.heightPx && box.heightPx !== initial[index].heightPx ? box.heightPx : null
    const was = initial[index].sizeRel
    const relW = !sameRelSize(box.sizeRel?.w, was?.w) || wPx != null
    const relH = !sameRelSize(box.sizeRel?.h, was?.h) || hPx != null
    if (wPx == null && hPx == null && !relW && !relH) return null
    changed = true
    return {
      wPx,
      hPx,
      ...(relW ? { relW: box.sizeRel?.w ?? null } : {}),
      ...(relH ? { relH: box.sizeRel?.h ?? null } : {}),
      drawingIndex: initial[index].drawingIndex,
    }
  })
  return changed ? sizes : null
}

function textboxStylesPatch(node: PmNode, original: Block): (ShapeStylePatch | null)[] | null {
  const current = node.attrs?.textboxes as TextboxDisplay[] | null
  const initial = original.textboxes
  if (!current || !initial || current.length !== initial.length) return null
  let changed = false
  const styles = current.map((box, index) => {
    const fillHex =
      (box.fill ?? null) !== (initial[index].fill ?? null) ? (box.fill ?? null) : undefined
    const borderHex =
      (box.borderColor ?? null) !== (initial[index].borderColor ?? null)
        ? (box.borderColor ?? null)
        : undefined
    // rotation 0 is the cleared state: patch@rot is removed (null/0), so an
    // absent attribute and rotDeg 0 compare equal
    const rotDeg =
      (box.rotDeg ?? 0) !== (initial[index].rotDeg ?? 0) ? (box.rotDeg ?? 0) : undefined
    const toggleFlipH = !!box.flipH !== !!initial[index].flipH
    const toggleFlipV = !!box.flipV !== !!initial[index].flipV
    const borderWidthPx =
      (box.borderWidthPx ?? null) !== (initial[index].borderWidthPx ?? null)
        ? (box.borderWidthPx ?? null)
        : undefined
    const vert =
      (box.vert ?? null) !== (initial[index].vert ?? null) ? (box.vert ?? null) : undefined
    if (
      fillHex === undefined &&
      borderHex === undefined &&
      rotDeg === undefined &&
      !toggleFlipH &&
      !toggleFlipV &&
      borderWidthPx === undefined &&
      vert === undefined
    )
      return null
    changed = true
    return {
      fillHex,
      borderHex,
      rotDeg,
      toggleFlipH,
      toggleFlipV,
      borderWidthPx,
      vert,
      drawingIndex: initial[index].drawingIndex,
    }
  })
  return changed ? styles : null
}

/** set per save: wild relativeHeights are re-encoded together once any rank or wrap was edited */
let harmonizeRunPictureRanks = false

const runPictureRankEdited = (node: PmNode): boolean =>
  !!node.attrs?.wrap && Number(node.attrs.zOrder ?? 0) !== Number(node.attrs.zOrderWas ?? 0)

interface ShapeWrapChange {
  index: number
  shapeId?: string
  wrap: ImageWrap | null
  wrapChanged: boolean
  z?: number
  zChanged: boolean
}

/** Per-box wrap/rank changes of a shape node vs its parsed original. */
function shapeWrapPatchOf(
  node: { attrs?: Record<string, unknown> } | null,
  original: Block,
): ShapeWrapChange[] {
  const boxes = node?.attrs?.textboxes as TextboxDisplay[] | undefined
  const originals = original.textboxes
  if (!Array.isArray(boxes) || !originals?.length) return []
  const out: ShapeWrapChange[] = []
  const count = Math.min(boxes.length, originals.length)
  for (let i = 0; i < count; i++) {
    const mode = shapeWrapOf(boxes[i])
    const origMode = shapeWrapOf(originals[i])
    const z = boxes[i].z ?? 0
    const origZ = originals[i].z ?? 0
    const wrapChanged = mode !== origMode
    const zChanged = z !== origZ
    if (wrapChanged || zChanged) {
      out.push({
        index: i,
        shapeId: boxes[i].shapeId,
        wrap: mode,
        wrapChanged,
        ...(zChanged ? { z } : {}),
        zChanged,
      })
    }
  }
  return out
}

/** The boxes of a multi-drawing paragraph that were moved on their own, each by how far. */
function shapeMovesOf(
  node: { attrs?: Record<string, unknown> } | null,
  original: Block,
): Array<{ index: number; shapeId?: string; move: ShapeAnchorMove }> {
  const boxes = node?.attrs?.textboxes as TextboxDisplay[] | undefined
  const originals = original.textboxes
  if (!Array.isArray(boxes) || !originals?.length) return []
  const out: Array<{ index: number; shapeId?: string; move: ShapeAnchorMove }> = []
  const count = Math.min(boxes.length, originals.length)
  for (let i = 0; i < count; i++) {
    const own = boxes[i].ownMove
    if (!own) continue
    const x = boxes[i].offsetXEmu ?? 0
    const y = boxes[i].offsetYEmu ?? 0
    out.push({
      index: i,
      shapeId: boxes[i].shapeId,
      move: {
        dxEmu: x - (originals[i].offsetXEmu ?? 0),
        dyEmu: y - (originals[i].offsetYEmu ?? 0),
        page: { xEmu: own.pageXEmu + x - own.atXEmu, yEmu: own.pageYEmu + y - own.atYEmu },
      },
    })
  }
  return out
}

const DIRTY_FIELD_BEGIN = /(<w:fldChar w:fldCharType="begin") w:dirty="true"/

/**
 * The first lines of the generated tables (contents, figures, index) that were
 * built before the pages were laid out and have a page on every line by now.
 */
function pagedTableStarts(nodes: PmNode[]): Set<PmNode> {
  const out = new Set<PmNode>()
  let first: PmNode | null = null
  let paged = true
  for (const node of nodes) {
    const xml = node.type === 'docProtected' ? (node.attrs?.genXml as string | null) : null
    const field = node.attrs?.fieldDisplay as FieldDisplay | null
    if (!xml || field?.kind !== 'tocLine') {
      first = null
      continue
    }
    if (DIRTY_FIELD_BEGIN.test(xml)) {
      first = node
      paged = true
    }
    if (!first) continue
    if (!field.noPage && !field.right) paged = false
    if (xml.includes('w:fldCharType="end"')) {
      if (paged) out.add(first)
      first = null
    }
  }
  return out
}

/** a generated line gets its page; one built without a page has no run for it yet */
function tocLineWithPage(xml: string, page: string): string {
  const tabRun = '<w:tab/></w:r>'
  const tab = xml.lastIndexOf(tabRun)
  if (tab === -1 || /<w:t[\s>]/.test(xml.slice(tab)))
    return patchFieldParagraphXml(xml, { right: page })
  const at = tab + tabRun.length
  const text = page.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
  return `${xml.slice(0, at)}<w:r><w:rPr><w:noProof/></w:rPr><w:t>${text}</w:t></w:r>${xml.slice(at)}`
}

/** a caption renumbered since the file was read: its XML with the new numbers, and the text typed into it since */
function seqRenumberedXml(
  node: PmNode,
  original: Block,
  base = original.originalXml,
): string | null {
  const renumber = node.attrs?.seqRenumber as SeqRenumber | null | undefined
  if (!renumber || !base) return null
  const xml = rewriteSeqResultsXml(base, renumber.results)
  const current = (node.attrs?.fieldDisplay as FieldDisplay | null)?.left ?? ''
  const initial = original.fieldDisplay?.left ?? ''
  const edited = current !== (renumber.left ?? initial) && current !== initial
  return edited ? patchFieldParagraphXml(xml, { left: current }) : xml
}

function fieldTextPatch(node: PmNode, original: Block): FieldTextPatch | null {
  const current = node.attrs?.fieldDisplay as FieldDisplay | null
  const initial = original.fieldDisplay
  if (!current || !initial || current.kind !== initial.kind) return null
  const patch: FieldTextPatch = {}
  if ((current.left ?? '') !== (initial.left ?? '')) patch.left = current.left ?? ''
  if (current.kind === 'tocLine' && (current.right ?? '') !== (initial.right ?? '')) {
    patch.right = current.right ?? ''
  }
  return Object.keys(patch).length > 0 ? patch : null
}

function patchedFormulaXml(
  node: PmNode,
  original: Block,
  xml = original.originalXml,
): string | null {
  const current = node.attrs?.formulaDisplay as FormulaDisplay | null
  const initial = original.formulaDisplay
  if (!current || !initial || !xml) return null
  if (initial.omml && current.omml && current.omml !== initial.omml && xml.includes(initial.omml))
    return xml.replace(initial.omml, () => current.omml!)
  if (
    current.tokens.length === initial.tokens.length &&
    current.tokens.some((token, i) => token !== initial.tokens[i])
  )
    return patchMathTokens(xml, current.tokens)
  return null
}

/**
 * High-fidelity pPr passthrough for in-place paragraph edits: text-only edits
 * reuse the original <w:pPr> bytes verbatim; format edits merge the six
 * format-model children into it (everything else keeps its bytes). Structure
 * changes (type / style / list) fall back to a full rebuild.
 */
function applyRawPPr(generated: GeneratedBlock, original: Block): void {
  const structureSame =
    original.type === generated.type &&
    (original.level ?? null) === (generated.level ?? null) &&
    (original.styleId ?? null) === (generated.styleId ?? null) &&
    JSON.stringify(original.list ?? null) === JSON.stringify(generated.list ?? null)
  // the paragraph a picture was dragged out of (pictureIntoLine) keeps the
  // picture paragraph's own properties, as Word leaves it; only what was
  // reformatted since the drop is rewritten
  if (original.type === 'image' && generated.type === 'paragraph') {
    if ((original.styleId ?? null) !== (generated.styleId ?? null) || generated.list) return
    const pPr = (original.originalXml && rawPPrOf(original.originalXml)) || ''
    const left = nodeFormat({
      type: 'docParagraph',
      attrs: pictureParagraphAttrs(
        original as unknown as Record<string, unknown>,
        !!original.format?.pageBreakBefore,
      ),
    })
    let rawPPr =
      JSON.stringify(normalizedFormat(left)) === JSON.stringify(normalizedFormat(generated.format))
        ? pPr
        : mergePPrFormat(pPr, generated.format, left)
    if (generated.pPrChange) rawPPr = setPPrChange(rawPPr, generated.pPrChange)
    if (rawPPr) generated.rawPPr = rawPPr
    return
  }
  if (original.rawPPr === undefined) {
    // a pPr-less paragraph laid out with the Normal style's character-unit
    // indents: an indent edit must also write their cancel attributes
    // (w:firstLineChars="0"…), which only mergePPrFormat knows how to do —
    // the generator's plain rebuild would let the style indent win on reload
    if (
      !original.format?.charIndents ||
      !structureSame ||
      generated.type !== 'paragraph' ||
      indentSame(original.format, generated.format)
    )
      return
    let built = mergePPrFormat('', generated.format, original.format)
    if (generated.pPrChange) built = setPPrChange(built, generated.pPrChange)
    generated.rawPPr = built
    return
  }
  if (!structureSame) return
  const formatSame =
    JSON.stringify(normalizedFormat(original.format)) ===
    JSON.stringify(normalizedFormat(generated.format))
  let rawPPr = formatSame
    ? original.rawPPr
    : mergePPrFormat(original.rawPPr, generated.format, original.format)
  // Strip pPrChange when the user accepted/rejected it (pPrChange: null in generated block)
  if (generated.pPrChange === null && original.pPrChangeInfo !== undefined) {
    rawPPr = stripPPrChange(rawPPr)
  } else if (generated.pPrChange) {
    rawPPr = setPPrChange(rawPPr, generated.pPrChange)
  }
  if (generated.paraMarkDel === null && original.paraMarkDel)
    rawPPr = stripParaMarkRevision(rawPPr, 'del')
  else if (generated.paraMarkDel && !original.paraMarkDel)
    rawPPr = setParaMarkRevision(rawPPr, paraMarkRevisionXml('del', generated.paraMarkDel))
  if (generated.paraMarkIns === null && original.paraMarkIns)
    rawPPr = stripParaMarkRevision(rawPPr, 'ins')
  else if (generated.paraMarkIns && !original.paraMarkIns)
    rawPPr = setParaMarkRevision(rawPPr, paraMarkRevisionXml('ins', generated.paraMarkIns))
  if (original.paraMarkRPrChange) {
    if (generated.paraMarkRPrChange === null) rawPPr = resolveParaMarkRPrChange(rawPPr, 'accept')
    else if (generated.paraMarkRPrChange?.includes('"resolved":"reject"'))
      rawPPr = resolveParaMarkRPrChange(rawPPr, 'reject')
  }
  if (original.numberingChange && generated.numberingChange === null)
    rawPPr = resolvePropChangeXml(rawPPr, 'w:numberingChange', 'accept')
  if (original.sectPrChange) {
    const mode = sectPrChangeMode(generated.sectPrChange)
    if (mode) rawPPr = resolvePropChangeXml(rawPPr, 'w:sectPrChange', mode)
  }
  const markColor = paraMarkColor(rawPPr)
  if (markColor && generated.runs.some((r) => r.text)) {
    const hasColor = (runs: Run[] | undefined) =>
      (runs ?? []).some((r) => (r.color ?? '').toUpperCase() === markColor)
    if (hasColor(original.runs) && !hasColor(generated.runs)) rawPPr = stripParaMarkColor(rawPPr)
  }
  generated.rawPPr = rawPPr
}

const PAGINATION_FLAG_KEYS = [
  'keepNext',
  'keepLines',
  'widowControl',
  'suppressLineNumbers',
] as const

function nodeFormat(node: PmNode): ParaFormat | undefined {
  const format: ParaFormat = {}
  if (node.attrs?.align) format.align = node.attrs.align as ParaFormat['align']
  if (node.attrs?.lineSpacing) format.lineSpacing = Number(node.attrs.lineSpacing)
  if (node.attrs?.lineRule) format.lineRule = node.attrs.lineRule as ParaFormat['lineRule']
  if (node.attrs?.lineRawTwips) format.lineRawTwips = Number(node.attrs.lineRawTwips)
  // 0 kept: an explicit w:left="0" overrides a numbering-level indent
  if (node.attrs?.indentLeft != null) format.indentLeft = Number(node.attrs.indentLeft)
  if (node.attrs?.indentRight != null) format.indentRight = Number(node.attrs.indentRight)
  if (node.attrs?.indentFirstLine != null)
    format.indentFirstLine = Number(node.attrs.indentFirstLine)
  // the character-unit special indent rides along its twips twin and is written
  // as w:firstLineChars next to it (Word prefers the character unit on reload).
  //
  // Two fields, because the parser's two mean different things: `charIndents`
  // there is the EFFECTIVE value (style chain merged in) and is what generate
  // and the cancel-attr merge read, while `directCharIndents` is only what the
  // paragraph's own w:ind declares. nodeFormat has no style chain to consult —
  // it reads the node's attributes — so what it sets is the direct value, and
  // setting both keeps generate correct and gives the signature a direct value
  // on both sides. Before this, the signature compared the effective value with
  // the direct one, so every style-inherited paragraph looked edited and an
  // untouched document came back carrying a frozen direct indent.
  const firstLineChars = Number(node.attrs?.indentFirstLineChars)
  if (Number.isFinite(firstLineChars) && firstLineChars > 0) {
    format.charIndents = { ...format.charIndents, firstLine: firstLineChars }
    format.directCharIndents = { ...format.directCharIndents, firstLine: firstLineChars }
  }
  if (node.attrs?.spaceBefore != null) format.spaceBefore = Number(node.attrs.spaceBefore)
  if (node.attrs?.spaceAfter != null) format.spaceAfter = Number(node.attrs.spaceAfter)
  if (node.attrs?.spaceBeforeAuto != null)
    format.spaceBeforeAuto = node.attrs.spaceBeforeAuto as boolean
  if (node.attrs?.spaceAfterAuto != null)
    format.spaceAfterAuto = node.attrs.spaceAfterAuto as boolean
  if (node.attrs?.contextualSpacing != null)
    format.contextualSpacing = node.attrs.contextualSpacing as boolean
  for (const key of PAGINATION_FLAG_KEYS)
    if (node.attrs?.[key] != null) format[key] = node.attrs[key] as boolean
  if (node.attrs?.suppressAutoHyphens != null)
    format.suppressAutoHyphens = node.attrs.suppressAutoHyphens as boolean
  if (node.attrs?.mirrorIndents != null) format.mirrorIndents = node.attrs.mirrorIndents as boolean
  if (node.attrs?.adjustRightInd != null)
    format.adjustRightInd = node.attrs.adjustRightInd as boolean
  if (node.attrs?.collapsed != null) format.collapsed = node.attrs.collapsed as boolean
  if (node.attrs?.snapToGrid != null) format.snapToGrid = node.attrs.snapToGrid as boolean
  if (node.attrs?.pageBreakBefore) format.pageBreakBefore = true
  if (node.attrs?.bidi) format.bidi = true
  else if (node.attrs?.bidiInherited) format.bidiInherited = true
  else if (node.attrs?.bidiOff) format.bidi = false
  if (node.attrs?.autoSpace != null) format.autoSpace = node.attrs.autoSpace as AutoSpace
  if (node.attrs?.wordWrap != null) format.wordWrap = node.attrs.wordWrap as boolean
  if (node.attrs?.overflowPunct != null) {
    format.overflowPunct = node.attrs.overflowPunct as boolean
  }
  for (const key of [
    'overflowPunctDirect',
    'wordWrapDirect',
    'autoSpaceDE',
    'autoSpaceDN',
    'kinsoku',
    'topLinePunct',
  ] as const)
    if (node.attrs?.[key] != null) format[key] = node.attrs[key] as boolean
  if (node.attrs?.textAlignment) format.textAlignment = String(node.attrs.textAlignment)
  if (node.attrs?.eaLang) format.eastAsiaLang = String(node.attrs.eaLang)
  if (node.attrs?.shadingFill) format.shadingFill = String(node.attrs.shadingFill)
  if (node.attrs?.shadingPattern) {
    try {
      const pattern = JSON.parse(String(node.attrs.shadingPattern))
      if (pattern && typeof pattern.val === 'string') format.shadingPattern = pattern
    } catch {
      /* ignore malformed */
    }
  }
  if (node.attrs?.borders) format.borders = String(node.attrs.borders)
  if (node.attrs?.borderLines) {
    try {
      const parsed = JSON.parse(String(node.attrs.borderLines))
      if (parsed && typeof parsed === 'object' && Object.keys(parsed).length > 0) {
        format.borderLines = parsed
      }
    } catch {
      /* ignore malformed */
    }
  }
  if (node.attrs?.tabStops) {
    try {
      const parsed = JSON.parse(String(node.attrs.tabStops))
      // [] is an explicit clear (setParagraphFormat tabs: []): save then drops w:tabs
      if (Array.isArray(parsed)) format.tabStops = parsed
    } catch {
      /* ignore malformed */
    }
  }
  if (node.attrs?.dropCap) {
    try {
      const parsed = JSON.parse(String(node.attrs.dropCap))
      if (parsed && typeof parsed === 'object') format.dropCap = parsed
    } catch {
      /* ignore malformed */
    }
  }
  if (node.attrs?.frame) {
    try {
      const parsed = JSON.parse(String(node.attrs.frame))
      if (parsed && typeof parsed === 'object' && parsed.wTwips > 0) format.frame = parsed
    } catch {
      /* ignore malformed */
    }
  }
  if (node.attrs?.textDirection) {
    const dir = String(node.attrs.textDirection)
    if (dir === 'tbRl' || dir === 'tbRlV' || dir === 'btLr') format.textDirection = dir
  }
  if (node.attrs?.emptyRunSize) format.emptyRunSizeHalfPoints = Number(node.attrs.emptyRunSize)
  if (node.attrs?.emptyRunFont) format.emptyRunFontFamily = String(node.attrs.emptyRunFont)
  if (node.attrs?.markSize) format.markSizeHalfPoints = Number(node.attrs.markSize)
  if (node.attrs?.markColor) format.markColor = String(node.attrs.markColor)
  if (node.attrs?.markHighlight) format.markHighlight = String(node.attrs.markHighlight)
  return Object.keys(format).length > 0 ? format : undefined
}

export function pmNodeToGeneratedBlock(node: PmNode): GeneratedBlock {
  const runs = inlineToRuns(node.content ?? [])
  const format = nodeFormat(node)
  const bookmarks = nodeBookmarks(node, 'bookmarks')
  const hiddenBookmarks = nodeBookmarks(node, 'hiddenBookmarks')
  const commentStarts = nodeBookmarks(node, 'commentStarts')
  const commentEnds = nodeBookmarks(node, 'commentEnds')
  if (node.type === 'docHeading') {
    const pPrChange = node.attrs?.pPrChange as string | null | undefined
    const blockRevision = node.attrs?.blockRevision as GeneratedBlock['blockRevision']
    return {
      type: 'heading',
      level: Number(node.attrs?.level) || 1,
      ...(node.attrs?.outlineOnly ? { outlineOnly: true } : {}),
      styleId: (node.attrs?.styleId as string) ?? undefined,
      format,
      bookmarks,
      hiddenBookmarks,
      commentStarts,
      commentEnds,
      runs,
      ...(pPrChange !== undefined ? { pPrChange: pPrChange ?? null } : {}),
      ...(blockRevision !== undefined ? { blockRevision: blockRevision ?? null } : {}),
      ...paraMarkRevisions(node),
    }
  }
  if (node.type === 'docListItem') {
    const numId = node.attrs?.numId as string | null
    if (numId) {
      const pPrChange = node.attrs?.pPrChange as string | null | undefined
      const blockRevision = node.attrs?.blockRevision as GeneratedBlock['blockRevision']
      return {
        type: 'listItem',
        styleId: (node.attrs?.styleId as string) ?? undefined,
        list: {
          kind: (node.attrs?.kind as 'bullet' | 'ordered') ?? 'bullet',
          numId,
          ilvl: Number(node.attrs?.ilvl) || 0,
        },
        format,
        bookmarks,
        hiddenBookmarks,
        commentStarts,
        commentEnds,
        runs,
        ...(pPrChange !== undefined ? { pPrChange: pPrChange ?? null } : {}),
        ...(blockRevision !== undefined ? { blockRevision: blockRevision ?? null } : {}),
        ...paraMarkRevisions(node),
      }
    }
    // list item without a docx numbering id degrades to a plain paragraph with marker
    return {
      type: 'paragraph',
      format,
      bookmarks,
      hiddenBookmarks,
      commentStarts,
      commentEnds,
      runs: [{ text: '• ' }, ...runs],
    }
  }
  // Extract sdtShell from node attrs (serialized as JSON)
  const sdtShell = node.attrs?.sdtShell
    ? (() => {
        try {
          const parsed = JSON.parse(String(node.attrs.sdtShell))
          return parsed && typeof parsed === 'object' ? parsed : undefined
        } catch {
          return undefined
        }
      })()
    : undefined
  // pPrChange: propagate to GeneratedBlock so applyRawPPr can strip it when accepted
  const pPrChange = node.attrs?.pPrChange as string | null | undefined
  const blockRevision = node.attrs?.blockRevision as GeneratedBlock['blockRevision']
  return {
    type: 'paragraph',
    styleId: (node.attrs?.styleId as string) ?? undefined,
    format,
    bookmarks,
    hiddenBookmarks,
    commentStarts,
    commentEnds,
    runs,
    ...(sdtShell ? { sdtShell } : {}),
    // carry pPrChange through: null means "user accepted/rejected, strip from rawPPr"
    ...(pPrChange !== undefined ? { pPrChange: pPrChange ?? null } : {}),
    ...(blockRevision !== undefined ? { blockRevision: blockRevision ?? null } : {}),
    ...paraMarkRevisions(node),
  }
}

/** null = no pending paragraph-mark revision; applyRawPPr strips the record the original carried */
function paraMarkRevisions(
  node: PmNode,
): Pick<
  GeneratedBlock,
  'paraMarkDel' | 'paraMarkIns' | 'paraMarkRPrChange' | 'numberingChange' | 'sectPrChange'
> {
  return {
    paraMarkDel: (node.attrs?.paraMarkDel as string | null | undefined) ?? null,
    paraMarkIns: (node.attrs?.paraMarkIns as string | null | undefined) ?? null,
    paraMarkRPrChange: (node.attrs?.paraMarkRPrChange as string | null | undefined) ?? null,
    numberingChange: (node.attrs?.numberingChange as string | null | undefined) ?? null,
    // the trailing sectPr's record is not this paragraph's own (see pmDocToSavePlan)
    sectPrChange: trailingRecord(node.attrs?.sectPrChange)
      ? null
      : ((node.attrs?.sectPrChange as string | null | undefined) ?? null),
  }
}

const trailingRecord = (raw: unknown): boolean =>
  typeof raw === 'string' && raw.includes('"trailing":true')

function propChangeField(
  attr: unknown,
  raw: unknown,
  tag: string,
): PropChangeInfo | null | undefined {
  if (attr && typeof attr === 'object') return attr as PropChangeInfo
  return typeof raw === 'string' && raw.includes(`<${tag}`) ? null : undefined
}

/** the save verdict a sectPrChange attr carries: null = accepted, resolved:'reject' = rejected, else pending */
function sectPrChangeMode(attr: string | null | undefined): 'accept' | 'reject' | null {
  if (attr === null) return 'accept'
  return attr?.includes('"resolved":"reject"') ? 'reject' : null
}

/** the cellMerge record of the merged-away cells below a restart cell (they have no node of their own) */
function mergedAwayRecord(
  model: TableModel,
  rowIndex: number,
  cellIndex: number,
  positions: number[][],
): PropChangeInfo | null {
  const cell = model.rows[rowIndex][cellIndex]
  if (cell.vMerge !== 'restart') return null
  const column = positions[rowIndex][cellIndex]
  for (let r = rowIndex + 1; r < model.rows.length; r++) {
    const below = model.rows[r].find((_, i) => positions[r][i] === column)
    if (!below || below.vMerge !== 'continue') break
    if (below.cellMerge) return below.cellMerge
  }
  return null
}

function nodeBookmarks(
  node: PmNode,
  attr: 'bookmarks' | 'hiddenBookmarks' | 'commentStarts' | 'commentEnds',
): string[] | undefined {
  const value = node.attrs?.[attr] as string[] | null | undefined
  if (!Array.isArray(value) || value.length === 0) return undefined
  if (attr !== 'bookmarks' || rangeNames.size === 0) return value
  // a bookmark that covers a range is written by its two ends, not around a paragraph
  const rest = value.filter((name) => !rangeNames.has(name))
  return rest.length > 0 ? rest : undefined
}

/** the text a bookmark covers carries this mark; its first and last piece are where it starts and ends */
export const RANGE_BOOKMARK_MARK = 'docRangeBookmark'
/** a node read from runs, noted with the range bookmarks that open at it, close before it, or close after it */
type RangeNoted = PmNode & {
  rangeOpen?: string[]
  rangeShutBefore?: string[]
  rangeShut?: string[]
}
let rangeEndsRead = 0
/** ends read with no node of their paragraph to note them on yet: they go on the next node read */
let rangeOpening: string[] = []
let rangeShutting: string[] = []

/** the ends noted on the nodes become the mark on every inline node between them */
function markBookmarkRanges(content: PmNode[]): void {
  const open = new Set<string>()
  const visit = (node: RangeNoted): void => {
    for (const name of node.rangeShutBefore ?? []) open.delete(name)
    for (const name of node.rangeOpen ?? []) open.add(name)
    if (node.content) node.content.forEach(visit)
    else if (open.size > 0 && (node.type === 'text' || node.rangeOpen || node.rangeShut))
      node.marks = [
        ...(node.marks ?? []),
        ...[...open].map((name) => ({ type: RANGE_BOOKMARK_MARK, attrs: { name } })),
      ]
    for (const name of node.rangeShut ?? []) open.delete(name)
    delete node.rangeOpen
    delete node.rangeShutBefore
    delete node.rangeShut
  }
  content.forEach(visit)
  if (open.size === 0) return
  // a range whose end was not among the runs is not one: its bookmark stays on its paragraph
  const unmark = (node: PmNode): void => {
    if (node.marks?.some((m) => m.type === RANGE_BOOKMARK_MARK && open.has(String(m.attrs?.name))))
      node.marks = node.marks.filter(
        (m) => m.type !== RANGE_BOOKMARK_MARK || !open.has(String(m.attrs?.name)),
      )
    node.content?.forEach(unmark)
  }
  content.forEach(unmark)
}
let rangeEnds = new WeakMap<PmNode, { start: string[]; end: string[] }>()
let rangeNames = new Set<string>()

/** Locate live bookmark ranges and reserve the ids of any pasted equation numbers. */
function readSaveBookmarks(doc: PmNode): string {
  rangeEnds = new WeakMap()
  rangeNames = new Set()
  const fields: string[] = []
  const first = new Map<string, PmNode>()
  const last = new Map<string, PmNode>()
  const walk = (node: PmNode): void => {
    if (node.type === 'docMathTypeField' && (node.attrs?.bookmarks || node.attrs?.hiddenBookmarks))
      fields.push(String(node.attrs.xml))
    for (const mark of node.marks ?? []) {
      if (mark.type !== RANGE_BOOKMARK_MARK) continue
      const name = String(mark.attrs?.name ?? '')
      if (!name) continue
      if (!first.has(name)) first.set(name, node)
      last.set(name, node)
    }
    node.content?.forEach(walk)
  }
  walk(doc)
  const endsOf = (node: PmNode) => {
    let ends = rangeEnds.get(node)
    if (!ends) rangeEnds.set(node, (ends = { start: [], end: [] }))
    return ends
  }
  for (const [name, node] of first) {
    rangeNames.add(name)
    endsOf(node).start.push(name)
    endsOf(last.get(name)!).end.push(name)
  }
  return fields.join('')
}

/** pictures the editor placed in cells this save: placeholder token -> bytes (see SaveOptions.newPictures) */
type NewPictureBytes = { base64: string; mime: NewImage['mime']; svgBase64?: string }
const newPictures = new Map<string, NewPictureBytes>()
let newPictureSeq = 0
// the same node is converted more than once per save (signatures, text, save)
let newPictureTokenOf = new WeakMap<PmNode, string>()

function newPictureBytes(dataUrl: string): NewPictureBytes | null {
  const m = /^data:(image\/(?:png|jpeg|gif));base64,(.+)$/s.exec(dataUrl)
  if (!m) return null
  const svgBase64 = pictureVectorOf(m[2])
  return { base64: m[2], mime: m[1] as NewImage['mime'], ...(svgBase64 ? { svgBase64 } : {}) }
}

// a drawing kept on its node or in a text box outlives the save that numbers
// the cell pictures from 1, so its placeholder comes from a range of its own
const HELD_PICTURE_TOKEN_BASE = 1_000_000
let heldPictureSeq = 0

/** a placeholder for a picture's bytes that no later save hands to another picture */
export function heldPictureToken(): string {
  return `${NEW_PICTURE_TOKEN_PREFIX}${HELD_PICTURE_TOKEN_BASE + ++heldPictureSeq}`
}

const PICTURE_TOKEN_EMBED = new RegExp(`r:embed="(${NEW_PICTURE_TOKEN_PREFIX}[0-9]+)"`)

const PICTURE_LAYER_TOKEN = new RegExp(
  `<a14:imgLayer\\b[^>]*?\\br:embed="(${NEW_PICTURE_TOKEN_PREFIX}[0-9]+)"`,
)

/** the bytes a placeholder stands for go to the save; false when they are not a raster data URL */
function registerHeldBytes(token: string, dataUrl: string): boolean {
  const bytes = newPictureBytes(dataUrl)
  if (bytes) newPictures.set(token, bytes)
  return !!bytes
}

/** the bytes a drawing's placeholder stands for go to the save with it; `layerDataUrl` is
 *  the original picture behind its corrections (a14:imgLayer), when that is new too */
function registerHeldPicture(xml: string, dataUrl: string, layerDataUrl?: string | null): void {
  if (!xml.includes(NEW_PICTURE_TOKEN_PREFIX)) return
  const layer = PICTURE_LAYER_TOKEN.exec(xml)?.[1]
  if (layer && layerDataUrl) registerHeldBytes(layer, layerDataUrl)
  // the blip's own placeholder (the layer's sits inside the blip, after it)
  const blip = /<a:blip\b[^>]*>/.exec(xml)?.[0] ?? xml
  const token = PICTURE_TOKEN_EMBED.exec(blip)?.[1]
  if (token) registerHeldBytes(token, dataUrl)
}

/** pictures put into text boxes: their runs are kept on the box, not converted from nodes */
function registerTextboxPictures(node: PmNode): void {
  const boxes = node.attrs?.textboxes as TextboxDisplay[] | null | undefined
  if (Array.isArray(boxes))
    for (const box of boxes)
      for (const para of box.paras)
        for (const run of para.runs)
          if (run.image) registerHeldPicture(run.image.xml, run.image.dataUrl)
  for (const child of node.content ?? []) registerTextboxPictures(child)
}

/**
 * The drawing of a picture inserted where its node has to carry it (a header,
 * a footer, a text box): the save swaps the placeholder for the media part.
 */
export function heldPictureXml(picture: {
  dataUrl: string
  widthPx: number
  heightPx: number
  altText?: string
}): string {
  const bytes = newPictureBytes(picture.dataUrl)
  if (!bytes || !(picture.widthPx > 0) || !(picture.heightPx > 0)) return ''
  const token = heldPictureToken()
  return inlinePictureDrawingXml({
    rId: token,
    svgRId: bytes.svgBase64 ? token + NEW_PICTURE_SVG_SUFFIX : undefined,
    docPrId: token,
    widthPx: picture.widthPx,
    heightPx: picture.heightPx,
    altText: picture.altText ?? pictureVectorAltOf(bytes.base64),
  })
}

/** a cell picture inserted by the editor has bytes but no drawing yet: emit one
 *  around a placeholder the save resolves once the media part exists */
function newPictureXml(node: PmNode): string {
  const widthPx = Number(node.attrs?.widthPx)
  const heightPx = Number(node.attrs?.heightPx)
  const bytes = newPictureBytes(String(node.attrs?.dataUrl ?? ''))
  if (!bytes || !(widthPx > 0) || !(heightPx > 0)) return ''
  let token = newPictureTokenOf.get(node)
  if (!token) {
    token = `${NEW_PICTURE_TOKEN_PREFIX}${++newPictureSeq}`
    newPictureTokenOf.set(node, token)
  }
  newPictures.set(token, bytes)
  return inlinePictureDrawingXml({
    rId: token,
    svgRId: bytes.svgBase64 ? token + NEW_PICTURE_SVG_SUFFIX : undefined,
    docPrId: token,
    widthPx,
    heightPx,
    altText: pictureVectorAltOf(bytes.base64),
    rotDeg: node.attrs?.rotDeg ? Number(node.attrs.rotDeg) : undefined,
    flipH: !!node.attrs?.flipH,
    flipV: !!node.attrs?.flipV,
  })
}

const openFieldCodeOf = (node: PmNode | undefined) =>
  node?.type === 'text'
    ? node.marks?.find((m) => m.type === 'instrField' && m.attrs?.codeEdit === true)
    : undefined

/**
 * A field code still being typed (Cmd+F9) saves as the field it spells, with
 * no result and marked dirty for Word to compute; empty braces save nothing.
 */
function closeOpenFieldCodes(content: PmNode[]): PmNode[] {
  if (!content.some(openFieldCodeOf)) return content
  const out: PmNode[] = []
  for (let i = 0; i < content.length; i++) {
    const open = openFieldCodeOf(content[i])
    if (!open) {
      out.push(content[i])
      continue
    }
    const first = content[i]
    let code = first.text ?? ''
    while (openFieldCodeOf(content[i + 1])?.attrs?.fieldId === open.attrs?.fieldId)
      code += content[++i].text ?? ''
    const instr = typedFieldCode(code)
    if (!instr) continue
    out.push({
      ...first,
      text: ' ',
      marks: first.marks?.map((m) =>
        m === open ? { ...m, attrs: { ...m.attrs, instr, dirty: true, codeEdit: false } } : m,
      ),
    })
  }
  return out
}

export function inlineToRuns(inline: PmNode[]): Run[] {
  const content = closeOpenFieldCodes(inline)
  const runs: Run[] = []
  let closing: string[] = []
  const closeRanges = () => {
    for (const name of closing)
      runs.push({ text: '', xeTerm: '', rangeMark: { name, end: true, live: true } })
    closing = []
  }
  for (const node of content) {
    closeRanges()
    const ends = rangeEnds.get(node)
    if (ends) {
      for (const name of ends.start)
        runs.push({ text: '', xeTerm: '', rangeMark: { name, live: true } })
      closing = ends.end
    }
    if (node.type === 'hardBreak') {
      // the break lives inside the preceding m:oMath fragment, which saves verbatim
      if (node.attrs?.mathBreak) continue
      const ch = node.attrs?.pageBreak
        ? '\f'
        : node.attrs?.colBreak
          ? '\v'
          : node.attrs?.wrapBreak
            ? '\u001e'
            : '\n'
      const prev = runs[runs.length - 1]
      const prevAtomic =
        prev &&
        (prev.noteRef ||
          prev.xeTerm !== undefined ||
          prev.math ||
          prev.sym ||
          prev.ruby ||
          prev.eqLayout ||
          prev.mathTypeFieldXml !== undefined ||
          prev.image)
      if (node.marks?.length) runs.push(runFromMarks(ch, node.marks))
      // an unformatted break joins a plain run only: folding it into a
      // formatted neighbour re-authors a bare <w:br/> run as bold (genoffice#524)
      else if (prev && !prevAtomic && runStyleKey(prev) === PLAIN_RUN_KEY) prev.text += ch
      else runs.push({ text: ch })
      continue
    }
    if (node.type === 'docNoteRef') {
      const markerRawRPr = node.attrs?.rawRPr
      const customMark = node.attrs?.mark
      const onMark = node.attrs?.hiddenBookmarks
      runs.push({
        ...atomBase(node),
        text: typeof customMark === 'string' ? customMark : String(node.attrs?.num ?? 1),
        noteRef: {
          kind: (node.attrs?.kind as 'footnote' | 'endnote') ?? 'footnote',
          id: String(node.attrs?.id ?? ''),
          ...(typeof customMark === 'string' ? { customMark } : {}),
          ...(Array.isArray(onMark) && onMark.length > 0 ? { bookmarks: onMark as string[] } : {}),
        },
        ...(typeof markerRawRPr === 'string' && markerRawRPr ? { rawRPr: markerRawRPr } : {}),
      })
      continue
    }
    if (node.type === 'docXeMark') {
      const ta = node.attrs?.ta
      runs.push({
        ...atomBase(node),
        text: '',
        xeTerm: String(node.attrs?.term ?? ''),
        ...(typeof ta === 'string' && ta ? { taInstr: ta } : {}),
        ...(typeof ta === 'string' && ta && citationRuns(node.attrs?.taRuns)
          ? { taRuns: citationRuns(node.attrs?.taRuns) }
          : {}),
        ...(typeof node.attrs?.tc === 'string' && node.attrs.tc ? { tcInstr: node.attrs.tc } : {}),
        ...(typeof node.attrs?.switches === 'string' && node.attrs.switches
          ? { xeSwitches: node.attrs.switches }
          : {}),
        ...(typeof node.attrs?.linkBegin === 'string'
          ? { linkBegin: node.attrs.linkBegin, ...(node.attrs.locked ? { fldLock: true } : {}) }
          : node.attrs?.linkEnd
            ? { linkEnd: true }
            : {}),
      })
      continue
    }
    if (node.type === 'docInlineMath') {
      const omml = String(node.attrs?.omml ?? '')
      if (omml) {
        const oleXml =
          typeof node.attrs?.oleXml === 'string' && node.attrs.oleXml
            ? node.attrs.oleXml
            : undefined
        const oleRawRPr =
          typeof node.attrs?.oleRawRPr === 'string' && node.attrs.oleRawRPr
            ? node.attrs.oleRawRPr
            : undefined
        const oleProgId =
          typeof node.attrs?.oleProgId === 'string' && node.attrs.oleProgId
            ? node.attrs.oleProgId
            : undefined
        const olePositionHalfPoints =
          oleXml && node.attrs?.olePositionHalfPoints != null
            ? Number(node.attrs.olePositionHalfPoints)
            : undefined
        runs.push({
          ...atomBase(node),
          ...(olePositionHalfPoints !== undefined
            ? { positionHalfPoints: olePositionHalfPoints }
            : {}),
          text: String(node.attrs?.text ?? ''),
          math: {
            omml,
            ...(node.attrs?.display ? { display: true } : {}),
            ...(oleXml ? { oleXml } : {}),
            ...(oleRawRPr ? { oleRawRPr } : {}),
            ...(oleProgId ? { oleProgId } : {}),
          },
        })
      }
      continue
    }
    if (node.type === 'docMathTypeField') {
      const xml = node.attrs?.xml
      if (typeof xml === 'string' && xml) {
        runs.push({
          ...atomBase(node),
          text: String(node.attrs?.text ?? ''),
          mathTypeFieldXml: xml,
        })
      }
      continue
    }
    if (node.type === 'docEqLayout') {
      const kind =
        node.attrs?.kind === 'combine' || node.attrs?.kind === 'single'
          ? node.attrs.kind
          : 'enclose'
      const a = String(node.attrs?.a ?? '')
      const b = String(node.attrs?.b ?? '')
      const style = node.attrs?.style as EncloseStyle | null | undefined
      const xml = String(node.attrs?.xml ?? '')
      if (a || b) {
        runs.push({
          ...atomBase(node),
          text: kind === 'combine' ? a + b : b,
          eqLayout: { kind, a, b, ...(style ? { style } : {}), ...(xml ? { xml } : {}) },
        })
      }
      continue
    }
    if (node.type === 'docRuby') {
      const base = String(node.attrs?.base ?? '')
      const xml = String(node.attrs?.xml ?? '')
      if (base) {
        runs.push({
          ...atomBase(node),
          text: base,
          ...(xml ? { ruby: { rt: String(node.attrs?.rt ?? ''), xml } } : {}),
        })
      }
      continue
    }
    if (node.type === 'docInlineImage') {
      const dataUrl = String(node.attrs?.dataUrl ?? '')
      const rule = node.attrs?.rule as NonNullable<Run['image']>['rule'] | null | undefined
      const w = Number(node.attrs?.widthPx)
      const h = Number(node.attrs?.heightPx)
      let xml = String(node.attrs?.xml ?? '') || (rule ? '' : newPictureXml(node))
      // size, wrap and position edits; untouched geometry keeps the bytes
      if (xml && !rule) {
        const a = node.attrs ?? {}
        xml = patchRunPictureXml(xml, {
          widthPx: w > 0 ? w : null,
          heightPx: h > 0 ? h : null,
          wrap: (a.wrap as ImageWrap | null) ?? null,
          offsetXEmu: (a.offsetXEmu as number | null) ?? null,
          offsetYEmu: (a.offsetYEmu as number | null) ?? null,
          relH: (a.relH as RunPictureGeometry['relH']) ?? null,
          relV: (a.relV as RunPictureGeometry['relV']) ?? null,
          lineCenterV: !!a.lineCenterV,
          rotDeg: Number(a.rotDeg) || 0,
          flipH: !!a.flipH,
          flipV: !!a.flipV,
          wrapDistTopEmu: (a.wrapDistTopEmu as number | null) ?? null,
          wrapDistBottomEmu: (a.wrapDistBottomEmu as number | null) ?? null,
          wrapDistLeftEmu: (a.wrapDistLeftEmu as number | null) ?? null,
          wrapDistRightEmu: (a.wrapDistRightEmu as number | null) ?? null,
          // a rank nobody changed keeps the file's bytes, unless this save re-encodes every wild one
          ...(runPictureRankEdited(node) || (harmonizeRunPictureRanks && a.zNormalized)
            ? { zOrder: Number(a.zOrder ?? 0) }
            : {}),
        })
        if (a.altText != null) xml = setRunPictureAlt(xml, String(a.altText))
        // formatting set in this session: the line makes room for what it draws past the picture
        const format = runPictureFormat(xml)
        const changed =
          format &&
          (a.fileFormatKey == null
            ? hasPictureFormatting(format)
            : formatKey(format) !== a.fileFormatKey)
        if (format && changed && w > 0 && h > 0)
          xml = writeEffectExtent(
            xml,
            pictureEffectExtent(format, {
              extW: w * EMU_PER_PX_IMAGE,
              extH: h * EMU_PER_PX_IMAGE,
              rot: Number(a.rotDeg) || 0,
            }),
          )
        // a picture put in with Link to File gets its drawing here: it names the file from now on
        if (!a.xml && a.link) xml = withPictureLink(xml, pictureLinkToken(String(a.link)))
        // a hyperlink set, changed or taken off in this session; an untouched one keeps the bytes
        const hlink = (a.hlink as PictureHyperlink | null) ?? null
        if (!samePictureHyperlink(hlink, a.hlinkWas as PictureHyperlink | null))
          xml = setPictureHyperlink(xml, hlink)
      }
      if ((dataUrl || rule) && xml) {
        registerHeldPicture(xml, dataUrl, node.attrs?.layerDataUrl as string | null)
        const vector = node.attrs?.vector as PictureVector | null | undefined
        runs.push({
          ...atomBase(node),
          ...(node.attrs?.positionHalfPoints != null
            ? { positionHalfPoints: Number(node.attrs.positionHalfPoints) }
            : {}),
          text: '',
          ...(node.attrs?.rawRPr ? { rawRPr: String(node.attrs.rawRPr) } : {}),
          image: {
            dataUrl,
            ...(vector?.url && vector.for === dataUrl ? { vectorUrl: vector.url } : {}),
            xml,
            ...(node.attrs?.link ? { linkTarget: String(node.attrs.link) } : {}),
            ...(node.attrs?.hlink && !rule
              ? { hyperlink: node.attrs.hlink as PictureHyperlink }
              : {}),
            ...(rule ? { rule } : {}),
            ...(node.attrs?.widthPx ? { widthPx: Number(node.attrs.widthPx) } : {}),
            ...(node.attrs?.heightPx ? { heightPx: Number(node.attrs.heightPx) } : {}),
            ...(node.attrs?.rotDeg ? { rotDeg: Number(node.attrs.rotDeg) } : {}),
            ...(node.attrs?.flipH ? { flipH: true } : {}),
            ...(node.attrs?.flipV ? { flipV: true } : {}),
            ...(node.attrs?.layers ? { layers: node.attrs.layers as PictureLayer[] } : {}),
            ...(node.attrs?.effects ? { effects: node.attrs.effects as ImageEffects } : {}),
            ...(node.attrs?.fillRect
              ? { fillRect: node.attrs.fillRect as NonNullable<Run['image']>['fillRect'] }
              : {}),
            ...(node.attrs?.metafile ? { metafile: true } : {}),
          },
        })
      }
      continue
    }
    if (node.type !== 'text' || !node.text) continue
    runs.push(...symRuns(runFromMarks(node.text, node.marks ?? [])))
  }
  closeRanges()
  return mergeRuns(runs)
}

/** an installed symbol font draws the w:sym glyph itself (the exact Word shape), so the
 *  editor text is the private-use code the font's cmap indexes; the Unicode stand-in is
 *  for machines without the font. Display only: runFromMarks turns it back. */
function symDisplayText(run: Run): string {
  if (!run.sym) return run.text
  const pua = symbolPuaChar(run.sym.char)
  return pua && run.text !== pua && symbolFontCovers(run.sym.font, pua) ? pua : run.text
}

/** a w:sym run is one glyph; text edited or merged under its mark goes back as plain runs */
function symRuns(run: Run): Run[] {
  if (!run.sym) return [run]
  const glyph = symbolGlyph(run.sym.font, run.sym.char)
  if (run.text === glyph) return [run]
  const { sym, ...plain } = run
  return [...run.text].map((ch) => ({ ...plain, text: ch, ...(ch === glyph ? { sym } : {}) }))
}

/** an atom's marks carry its revision / comment / character style; dropping them lost the w:ins wrapper */
function atomBase(node: PmNode): Partial<Run> {
  if (!node.marks?.length) return {}
  const { text: _text, ...rest } = runFromMarks('', node.marks)
  return rest
}

function runFromMarks(text: string, marks: PmMark[]): Run {
  const run: Run = { text }
  for (const mark of marks) {
    if (mark.type === 'redaction') {
      // rawRPr is the whole story: it carries both the w:bdr Word draws and the
      // custom element holding the label, and the save path writes it back
      // byte for byte because the run model never manages a custom element.
      // Setting run.bdr as well would only duplicate what rPr already has.
      if (typeof mark.attrs?.rawRPr === 'string' && mark.attrs.rawRPr) {
        run.rawRPr = mark.attrs.rawRPr
      }
    } else if (mark.type === 'bold') run.bold = true
    else if (mark.type === 'italic') run.italic = true
    else if (mark.type === 'underline') {
      run.underline = true
      // always spelled out: a line the editor redrew must replace the file's own style
      run.underlineStyle = (mark.attrs?.line as string | null) || 'single'
      run.underlineColor = (mark.attrs?.color as string | null) || 'auto'
    } else if (mark.type === 'strike') run.strike = true
    else if (mark.type === 'link') {
      run.link = {
        href: String(mark.attrs?.href ?? ''),
        rId: (mark.attrs?.rId as string) ?? undefined,
        ...(typeof mark.attrs?.anchor === 'string' ? { anchor: mark.attrs.anchor } : {}),
        ...(typeof mark.attrs?.history === 'string' ? { history: mark.attrs.history } : {}),
        ...(typeof mark.attrs?.targetFrame === 'string'
          ? { targetFrame: mark.attrs.targetFrame }
          : {}),
        ...(typeof mark.attrs?.docLocation === 'string'
          ? { docLocation: mark.attrs.docLocation }
          : {}),
        tooltip: (mark.attrs?.tooltip as string) ?? undefined,
        ...(mark.attrs?.plain ? { plain: true } : {}),
      }
    } else if (mark.type === 'refField') {
      run.refField = String(mark.attrs?.name ?? '')
      if (mark.attrs?.instr) run.refInstr = String(mark.attrs.instr)
      if (mark.attrs?.dirty === true) run.fldDirty = true
      if (mark.attrs?.locked === true) run.fldLock = true
    } else if (mark.type === 'docSym') {
      run.sym = { font: String(mark.attrs?.font ?? ''), char: String(mark.attrs?.char ?? '') }
      if (run.text === symbolPuaChar(run.sym.char))
        run.text = symbolGlyph(run.sym.font, run.sym.char) ?? run.text
    } else if (mark.type === 'instrField') {
      run.instrField = String(mark.attrs?.instr ?? '')
      if (typeof mark.attrs?.bookmarkText === 'string')
        run.fldBookmarkText = mark.attrs.bookmarkText
      if (mark.attrs?.beginXml) run.fldBeginXml = String(mark.attrs.beginXml)
      if (mark.attrs?.dirty === true) run.fldDirty = true
      if (mark.attrs?.locked === true) run.fldLock = true
      if (ZOTERO_FIELD_INSTR_RE.test(run.instrField)) {
        const fieldId = Number(mark.attrs?.fieldId)
        if (Number.isSafeInteger(fieldId) && fieldId > 0) run.zoteroFieldId = fieldId
        const fieldPart = mark.attrs?.fieldPart
        if (
          fieldPart === 'single' ||
          fieldPart === 'begin' ||
          fieldPart === 'inside' ||
          fieldPart === 'end'
        ) {
          run.zoteroFieldPart = fieldPart
        }
      }
    } else if (mark.type === 'ctrlCheckbox') {
      run.sdtCheckboxXml = String(mark.attrs?.sdtPr ?? '')
    } else if (mark.type === 'comment') {
      const ids = String(mark.attrs?.ids ?? '')
        .split(' ')
        .filter(Boolean)
      if (ids.length > 0) run.commentIds = ids
    } else if (mark.type === 'ins' || mark.type === 'del') {
      const info: NonNullable<Run['ins']> = { author: String(mark.attrs?.author ?? '') }
      if (mark.attrs?.date) info.date = String(mark.attrs.date)
      if (mark.attrs?.dateUtc) info.dateUtc = String(mark.attrs.dateUtc)
      if (mark.attrs?.id) info.id = String(mark.attrs.id)
      if (mark.attrs?.move) info.move = String(mark.attrs.move)
      if (mark.type === 'ins') run.ins = info
      else run.del = info
    } else if (mark.type === 'docTextStyle') {
      if (mark.attrs?.color) run.color = String(mark.attrs.color)
      if (mark.attrs?.sizeHalfPoints) run.sizeHalfPoints = Number(mark.attrs.sizeHalfPoints)
      if (mark.attrs?.font) run.font = String(mark.attrs.font)
      if (mark.attrs?.fontAscii) run.fontAscii = String(mark.attrs.fontAscii)
      if (mark.attrs?.metricFace) run.metricFace = String(mark.attrs.metricFace)
      if (mark.attrs?.eastAsiaFont) run.eastAsiaFont = String(mark.attrs.eastAsiaFont)
      if (mark.attrs?.csFont) run.csFont = String(mark.attrs.csFont)
      if (mark.attrs?.charSpacingTwips != null)
        run.charSpacingTwips = Number(mark.attrs.charSpacingTwips)
      if (mark.attrs?.charScalePct) run.charScalePct = Number(mark.attrs.charScalePct)
      if (mark.attrs?.kernHalfPoints != null) run.kernHalfPoints = Number(mark.attrs.kernHalfPoints)
      if (mark.attrs?.highlight) run.highlight = String(mark.attrs.highlight)
      if (mark.attrs?.shading) run.shading = String(mark.attrs.shading)
      if (mark.attrs?.textOutline) {
        const outline = parseTextOutlineAttr(String(mark.attrs.textOutline))
        if (outline) run.textOutline = outline
      }
      const effect = parseTextEffectAttr(mark.attrs?.textEffect)
      if (effect) run.textEffect = effect
      if (mark.attrs?.dstrike != null) run.dstrike = Boolean(mark.attrs.dstrike)
      if (mark.attrs?.glow) {
        const glow = parseGlowAttr(String(mark.attrs.glow))
        if (glow) run.glow = glow
      }
      if (mark.attrs?.textShadow) {
        const shadow = parseTextShadowAttr(String(mark.attrs.textShadow))
        if (shadow) run.textShadow = shadow
      }
      if (mark.attrs?.textReflection) {
        const reflection = parseReflectionAttr(String(mark.attrs.textReflection))
        if (reflection) run.textReflection = reflection
      }
      const textFill = liveTextFill(mark.attrs?.textFill, mark.attrs?.color)
      if (textFill) run.textFill = textFill
      const fxOwn = parseFxOwnAttr(mark.attrs?.fxOwn)
      // a colour picked over a fill set here replaces it: the fill goes back to following the colour
      if (fxOwn?.textFill && !textFill)
        run.fxOwn = {
          ...fxOwn,
          textFill: null,
          fill: mark.attrs?.color ? String(mark.attrs.color) : null,
        }
      else if (fxOwn) run.fxOwn = fxOwn
      if (mark.attrs?.positionHalfPoints)
        run.positionHalfPoints = Number(mark.attrs.positionHalfPoints)
      if (mark.attrs?.bdr) {
        const bdr = parseRunBorderAttr(String(mark.attrs.bdr))
        if (bdr) run.bdr = bdr
      }
      if (mark.attrs?.fitText != null) run.fitTextTwips = Number(mark.attrs.fitText) || 0
      const eaLayout = parseEaLayoutAttr(mark.attrs?.eaLayout)
      if (eaLayout) {
        run.eaLayout = {
          ...(eaLayout.combine ? { combine: true as const } : {}),
          ...(eaLayout.combine && eaLayout.brackets ? { brackets: eaLayout.brackets } : {}),
          ...(eaLayout.vert ? { vert: true as const } : {}),
          ...(eaLayout.vert && eaLayout.vertCompress ? { vertCompress: true as const } : {}),
          ...(eaLayout.id === undefined ? {} : { id: eaLayout.id }),
        }
      }
      const lang = parseLangAttr(mark.attrs?.lang)
      if (lang) run.lang = lang
      if (mark.attrs?.noProof != null) run.noProof = !!mark.attrs.noProof
      if (mark.attrs?.bdrOwn === 'none') run.bdrOwn = null
      else if (mark.attrs?.bdrOwn) {
        const own = parseRunBorderAttr(String(mark.attrs.bdrOwn))
        if (own) run.bdrOwn = own
      }
      if (mark.attrs?.vertAlign === 'superscript' || mark.attrs?.vertAlign === 'subscript') {
        run.vertAlign = mark.attrs.vertAlign
      }
      if (mark.attrs?.em) run.em = mark.attrs.em as NonNullable<Run['em']>
      const otf = parseOtfAttr(mark.attrs?.otf)
      if (otf) run.otf = otf
      if (mark.attrs?.cs) run.cs = true
      if (mark.attrs?.vanish) run.vanish = true
      if (mark.attrs?.vanishOwn != null) run.vanishOwn = Boolean(mark.attrs.vanishOwn)
      if (mark.attrs?.offGrid) run.offGrid = true
      if (mark.attrs?.snapToGridOwn != null) run.snapToGridOwn = Boolean(mark.attrs.snapToGridOwn)
      if (mark.attrs?.caps) run.caps = mark.attrs.caps as Run['caps']
      if (mark.attrs?.eaLang) run.eastAsiaLang = String(mark.attrs.eaLang)
      if (mark.attrs?.rtl != null) run.rtl = Boolean(mark.attrs.rtl)
      if (mark.attrs?.effRtl) run.effRtl = true
      if (mark.attrs?.styleId) run.styleId = String(mark.attrs.styleId)
      if (mark.attrs?.rawRPr) run.rawRPr = String(mark.attrs.rawRPr)
      if (mark.attrs?.themeRFonts) {
        run.themeRFonts = JSON.parse(String(mark.attrs.themeRFonts)) as Run['themeRFonts']
      }
      if (mark.attrs?.themeColor) run.themeColor = String(mark.attrs.themeColor)
    } else if (mark.type === 'rprChange') {
      run.rPrChange = {
        author: String(mark.attrs?.author ?? ''),
        ...(mark.attrs?.date ? { date: String(mark.attrs.date) } : {}),
        ...(mark.attrs?.dateUtc ? { dateUtc: String(mark.attrs.dateUtc) } : {}),
        ...(mark.attrs?.id ? { id: String(mark.attrs.id) } : {}),
        ...(mark.attrs?.old ? { old: mark.attrs.old as NonNullable<Run['rPrChange']>['old'] } : {}),
        ...(mark.attrs?.oldRPr != null ? { oldRPr: String(mark.attrs.oldRPr) } : {}),
      }
    }
  }
  return run
}

function isAtomicRun(run: Run): boolean {
  return !!(
    run.noteRef ||
    run.xeTerm !== undefined ||
    run.instrField !== undefined ||
    run.sdtCheckboxXml !== undefined ||
    run.math ||
    run.sym ||
    run.ruby ||
    run.eqLayout ||
    run.mathTypeFieldXml !== undefined ||
    run.image
  )
}

function mergeRuns(runs: Run[]): Run[] {
  const merged: Run[] = []
  for (const run of runs) {
    const prev = merged[merged.length - 1]
    // reference markers / index entries / inline math / fields are atomic and
    // never merge — two identical FORMCHECKBOX runs must stay two fields
    const atomic = isAtomicRun(run) || (prev !== undefined && isAtomicRun(prev))
    if (prev && !atomic && runStyleKey(prev) === runStyleKey(run)) prev.text += run.text
    else merged.push({ ...run })
  }
  return merged
}

/** Font-dialog fields that save from the model (mergeRPrModel rebuilds them when edited) */
function charFormatKey(run: Run): unknown[] {
  return [
    run.charSpacingTwips ?? null,
    run.charScalePct ?? null,
    run.kernHalfPoints ?? null,
    run.positionHalfPoints ?? null,
    run.caps ?? null,
    run.dstrike ?? null,
    run.vanishOwn ?? null,
    run.snapToGridOwn ?? null,
    run.bdrOwn === undefined ? null : JSON.stringify(run.bdrOwn),
    run.textShadow === undefined ? null : JSON.stringify(run.textShadow),
    run.fxOwn === undefined ? null : JSON.stringify(run.fxOwn),
    run.fitTextTwips ?? null,
    run.eaLayout === undefined ? null : JSON.stringify(run.eaLayout),
    run.lang === undefined ? null : JSON.stringify(run.lang),
    run.noProof ?? null,
    // a parsed run leaves a plain line unsaid; the editor's run spells it out
    run.underline ? (run.underlineStyle ?? 'single') : null,
    run.underline ? (run.underlineColor ?? 'auto') : null,
    run.em ?? null,
    run.otf === undefined ? null : JSON.stringify(run.otf),
  ]
}

function runStyleKey(run: Run): string {
  return JSON.stringify([
    run.rawRPr ?? null,
    run.styleId ?? null,
    !!run.bold,
    !!run.italic,
    !!run.underline,
    !!run.strike,
    run.color ?? null,
    run.sizeHalfPoints ?? null,
    run.font ?? null,
    run.fontAscii ?? null,
    run.eastAsiaFont ?? null,
    run.highlight ?? null,
    run.shading ?? null,
    ...charFormatKey(run),
    run.textOutline ? JSON.stringify(run.textOutline) : null,
    run.vertAlign ?? null,
    run.link?.href ?? null,
    run.link?.rId ?? null,
    run.link?.anchor ?? null,
    run.link?.history ?? null,
    run.link?.targetFrame ?? null,
    run.link?.docLocation ?? null,
    run.commentIds?.join(' ') ?? null,
    revisionKey(run),
    run.noteRef
      ? [
          run.noteRef.kind,
          run.noteRef.id,
          run.noteRef.customMark ?? null,
          run.noteRef.bookmarks ?? null,
        ]
      : null,
    run.xeTerm ?? null,
    run.xeSwitches ?? null,
    run.taInstr ?? null,
    run.taRuns ? JSON.stringify(run.taRuns) : null,
    run.tcInstr ?? null,
    run.linkBegin ?? null,
    run.linkEnd ?? null,
    run.rangeMark
      ? [run.rangeMark.name, run.rangeMark.end ?? null, run.rangeMark.live ?? null]
      : null,
    run.refField ?? null,
    run.refInstr ?? null,
    run.instrField ?? null,
    run.fldBeginXml ?? null,
    run.fldBookmarkText ?? null,
    run.fldDirty ?? null,
    run.fldLock ?? null,
    run.sdtCheckboxXml ?? null,
    run.math?.omml ?? null,
    run.math?.oleXml ?? null,
    run.sym ? [run.sym.font, run.sym.char] : null,
    run.ruby?.xml ?? null,
    run.eqLayout ?? null,
    run.mathTypeFieldXml ?? null,
  ])
}

const PLAIN_RUN_KEY = runStyleKey({ text: '' })

function revisionKey(run: Run): string | null {
  if (!run.ins && !run.del) return null
  return JSON.stringify([
    run.ins?.author ?? null,
    run.ins?.date ?? null,
    run.ins?.dateUtc ?? null,
    run.ins?.id ?? null,
    run.ins?.move ?? null,
    run.del?.author ?? null,
    run.del?.date ?? null,
    run.del?.dateUtc ?? null,
    run.del?.id ?? null,
    run.del?.move ?? null,
  ])
}

// ---- signatures: "did the user actually change this block?" ----

function normalizedRuns(runs: Run[]): unknown[] {
  return mergeRuns(runs).map((r) =>
    // a picture/rule run's rPr-derived display fields do not survive the image
    // node round trip; its identity is the fragment plus the raw rPr it re-emits
    r.text === '' && r.image
      ? ['image', r.rawRPr ?? null, r.image.xml, r.link?.href ?? null, revisionKey(r)]
      : [
          r.text,
          r.rawRPr ?? null,
          r.styleId ?? null,
          !!r.bold,
          !!r.italic,
          !!r.underline,
          !!r.strike,
          r.color ?? null,
          r.sizeHalfPoints ?? null,
          r.font ?? null,
          r.fontAscii ?? null,
          r.eastAsiaFont ?? null,
          r.highlight ?? null,
          ...charFormatKey(r),
          r.vertAlign ?? null,
          r.link?.href ?? null,
          r.commentIds?.join(' ') ?? null,
          revisionKey(r),
          r.noteRef
            ? [
                r.noteRef.kind,
                r.noteRef.id,
                r.noteRef.customMark ?? null,
                r.noteRef.bookmarks ?? null,
              ]
            : null,
          r.xeTerm ?? null,
          r.xeSwitches ?? null,
          r.taInstr ?? null,
          r.taRuns ? JSON.stringify(r.taRuns) : null,
          r.tcInstr ?? null,
          r.linkBegin ?? null,
          r.linkEnd ?? null,
          r.rangeMark
            ? [r.rangeMark.name, r.rangeMark.end ?? null, r.rangeMark.live ?? null]
            : null,
          r.refField ?? null,
          r.refInstr ?? null,
          r.instrField ?? null,
          r.zoteroFieldPart ?? null,
          r.fldBeginXml ?? null,
          r.fldBookmarkText ?? null,
          r.fldDirty ?? null,
          r.fldLock ?? null,
          r.sdtCheckboxXml ?? null,
          r.math?.omml ?? null,
          r.math?.oleXml ?? null,
          r.sym ? [r.sym.font, r.sym.char] : null,
          r.ruby?.xml ?? null,
          r.eqLayout ?? null,
          r.mathTypeFieldXml ?? null,
          r.image?.xml ?? null,
        ],
  )
}

/** same indent twips in two paragraph formats (an explicit 0 differs from unset, as emitted) */
function indentSame(a: ParaFormat | undefined, b: ParaFormat | undefined): boolean {
  const norm = (v: number | undefined) => (v !== undefined ? Math.round(v) : null)
  return (
    norm(a?.indentLeft) === norm(b?.indentLeft) &&
    norm(a?.indentRight) === norm(b?.indentRight) &&
    norm(a?.indentFirstLine) === norm(b?.indentFirstLine)
  )
}

/** a format that declares nothing (display-only keys such as `effective`) signs like no format */
function normalizedFormat(format: ParaFormat | undefined): unknown {
  if (!format) return null
  const fields = normalizedFormatFields(format)
  return JSON.stringify(fields) === EMPTY_FORMAT_SIGNATURE ? null : fields
}

function normalizedFormatFields(format: ParaFormat): unknown[] {
  return [
    format.align ?? null,
    format.lineSpacing ?? null,
    format.lineRule ?? null,
    format.lineRawTwips ?? null,
    format.bidi ?? null,
    format.indentLeft ?? null,
    format.indentRight ?? null,
    format.indentFirstLine ?? null,
    // the DIRECT character-unit indent, like the line above and like
    // nodeFormat, which reads it from the node's own attribute. Taking
    // format.charIndents here would fold the style-inherited value in, and the
    // two signatures would then disagree for every paragraph that inherits
    // its indent — so an untouched document would come back with a frozen
    // direct indent the original never had.
    format.directCharIndents?.firstLine ?? null,
    format.spaceBefore ?? null,
    format.spaceAfter ?? null,
    format.pageBreakBefore ?? false,
    format.keepNext ?? null,
    format.keepLines ?? null,
    format.widowControl ?? null,
    format.suppressLineNumbers ?? null,
    format.contextualSpacing ?? null,
    format.suppressAutoHyphens ?? null,
    format.mirrorIndents ?? null,
    format.adjustRightInd ?? null,
    format.collapsed ?? null,
    format.snapToGrid ?? null,
    format.shadingFill ?? null,
    format.shadingPattern ? JSON.stringify(format.shadingPattern) : null,
    format.borders ?? null,
    format.borderLines ? JSON.stringify(format.borderLines) : null,
    format.tabStops ? JSON.stringify(format.tabStops) : null,
    format.dropCap ? JSON.stringify(format.dropCap) : null,
    format.autoSpace ?? null,
    format.wordWrap ?? null,
    format.overflowPunct ?? null,
    format.overflowPunctDirect ?? null,
    format.wordWrapDirect ?? null,
    format.kinsoku ?? null,
    format.topLinePunct ?? null,
    format.textAlignment ?? null,
    format.autoSpaceDE ?? null,
    format.autoSpaceDN ?? null,
    format.emptyRunSizeHalfPoints ?? null,
    format.frame ? JSON.stringify(format.frame) : null,
  ]
}

const EMPTY_FORMAT_SIGNATURE = JSON.stringify(normalizedFormatFields({}))

function runIdentity(run: Run): RunIdentity {
  return {
    atomic: run.text === '' || isAtomicRun(run),
    display: !!run.noteRef && !run.noteRef.customMark,
    key: JSON.stringify([runStyleKey(run), normalizedRuns([{ ...run, text: '' }])]),
  }
}

/** the original paragraph's XML with the edit's text written into it, when text is all that changed */
function paragraphTextEditedInPlace(original: Block, generated: GeneratedBlock): string | null {
  if (!original.originalXml || !original.runs || original.blockRevision) return null
  if (
    signatureOfBlock({ ...original, runs: [] }) !== signatureOfGenerated({ ...generated, runs: [] })
  )
    return null
  // the signature leaves out properties a rebuild writes (auto spacing, text direction, mark formatting)
  const asLoaded = nodeFormat({
    type: 'paragraph',
    attrs: formatAttrs(original.format, original.runs),
  })
  if (JSON.stringify(generated.format) !== JSON.stringify(asLoaded)) return null
  return textEditedInPlace(original.originalXml, original.runs, generated.runs, runIdentity)
}

export function signatureOfBlock(block: Block): string {
  return JSON.stringify({
    type: block.type,
    level: block.level ?? null,
    styleId: block.styleId ?? null,
    list: block.list ? [block.list.kind, block.list.numId, block.list.ilvl] : null,
    format: normalizedFormat(block.format),
    bookmarks: block.bookmarks ?? null,
    hiddenBookmarks: block.hiddenBookmarks ?? null,
    commentStarts: block.commentStarts ?? null,
    commentEnds: block.commentEnds ?? null,
    runs: normalizedRuns(block.runs ?? []),
    // include pPrChangeInfo in signature: present = has pPrChange, absent = clean
    pPrChange: block.pPrChangeInfo ? JSON.stringify(block.pPrChangeInfo) : null,
    paraMarkDel: block.paraMarkDel ? JSON.stringify(block.paraMarkDel) : null,
    paraMarkIns: block.paraMarkIns ? JSON.stringify(block.paraMarkIns) : null,
    paraMarkRPrChange: block.paraMarkRPrChange ? JSON.stringify(block.paraMarkRPrChange) : null,
    numberingChange: block.numberingChange ? JSON.stringify(block.numberingChange) : null,
    sectPrChange: block.sectPrChange ? JSON.stringify(block.sectPrChange) : null,
    blockRevision: block.blockRevision ?? null,
  })
}

export function signatureOfGenerated(block: GeneratedBlock): string {
  return JSON.stringify({
    type: block.type,
    level: block.level ?? null,
    styleId: block.styleId ?? null,
    list: block.list ? [block.list.kind, block.list.numId, block.list.ilvl] : null,
    format: normalizedFormat(block.format),
    bookmarks: block.bookmarks ?? null,
    hiddenBookmarks: block.hiddenBookmarks ?? null,
    commentStarts: block.commentStarts ?? null,
    commentEnds: block.commentEnds ?? null,
    runs: normalizedRuns(block.runs),
    // include pPrChange in signature: null (accepted/rejected) != non-null (has pPrChange)
    pPrChange: block.pPrChange ?? null,
    paraMarkDel: block.paraMarkDel ?? null,
    paraMarkIns: block.paraMarkIns ?? null,
    paraMarkRPrChange: block.paraMarkRPrChange ?? null,
    numberingChange: block.numberingChange ?? null,
    sectPrChange: block.sectPrChange ?? null,
    blockRevision: block.blockRevision ?? null,
  })
}
