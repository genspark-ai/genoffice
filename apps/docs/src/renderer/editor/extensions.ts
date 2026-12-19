// Modified for ForaOffice from GenOffice v0.12.852.
import { displayedCanvasScale } from '../canvas-scale'
import { getOptionalDocsHost } from '../host/docs-host'
import { ScriptFonts } from './script-fonts'
import { blockLocalTypography, type TypographyState } from './window-typography'
import { BalancedSpacingExtension } from './balanced-spacing'
import {
  asciiFamilyResolver,
  eaFamilyResolver,
  inheritedEaFamily,
  type FaceOf,
} from '../text-layout/run-faces'
import { textParaLineBox } from '../text-layout/para-line-box'
import { inlineSegments, type InlineRun, type InlineSegments } from '../text-layout/inline-segments'
import { MultiSelect } from './multi-select'
import { Editor, Extension, Node, type Attributes } from '@tiptap/core'
import { SHAPE_INLINE_WRAP } from './floating-z-order'
import {
  replacePictureRepresentation,
  standaloneFloatOf,
  standalonePictureOffsetPatch,
} from './picture-layout'
import { inlinePictureCaretPlugin } from './inline-picture-caret'
import { COMMIT_GEOMETRY, HOLD_GEOMETRY_PAINT, dragPaperAt } from './geometry-edit'
import { captureDragScroll, trackMouseGesture } from './mouse-gesture'
import { createDragGuide } from './drag-guide'
import { selectBoxAt, selectedBoxPlugin } from './selected-box'
import { drawingChildInteraction } from './drawing-child-interaction'
import {
  DRAWING_EMU_PER_PX,
  DRAWING_GROUP_TRANSLATIONS,
  drawingGroupBands,
  drawingGroupTranslations,
  placedDrawingBoxes,
} from './drawing-group'
import { drawingLineSize } from './drawing-line'
import { StreamingTailGuardExtension } from './streaming-tail-guard'
import { wrapGroupCss, type WrapPicture } from './wrap-group'
import type { ChainedCommands, NodeViewRendererProps, RawCommands } from '@tiptap/core'
import { Gapcursor, UndoRedo } from '@tiptap/extensions'
import { DOMSerializer } from '@tiptap/pm/model'
import type { DOMOutputSpec, Node as PmNode } from '@tiptap/pm/model'
import {
  AllSelection,
  NodeSelection,
  Plugin,
  PluginKey,
  TextSelection,
  type EditorState,
  type Transaction,
} from '@tiptap/pm/state'
import { Decoration, DecorationSet } from '@tiptap/pm/view'
import { appendsAtEnd, touchedTopLevelBlocks } from './touched-blocks'
import { containsNode, localEditBlocks, touchedNeedsRecompute } from './local-edit'
import { BalloonMarkersExtension } from './balloon-markers'
import { CommentEndpointsExtension } from './comment-endpoints'
import { installProseMirrorPerf } from './prosemirror-perf'
import type { EditorView } from '@tiptap/pm/view'
import {
  CellSelection,
  addRowAfter,
  columnResizingPluginKey,
  deleteTable,
  goToNextCell,
  isInTable,
  tableEditing,
} from '@tiptap/pm/tables'
import {
  autospaceMode,
  cjkDeclaredLineFactor,
  cssAutoLineMult,
  cssFontFamily,
  balancedSpaceWideningOn,
  cssLeadTop,
  cssLineHeight,
  cssExactLineCap,
  isCjkFontName,
  isEaLayoutFace,
  lineHeightFactor,
  symbolBulletLinePt,
  markerFaceLifts,
  oversizedMarkerExtraPt,
  SIMSUN_GAP_CHAR_RE,
  cssSimsunGapLineExpr,
  spaceBeforeProp,
} from '../line-metrics'
import { textAlignDecl } from './text-effects'
import { noteMarkText } from '../note-format'
import { t } from '../i18n/locale'
import {
  ommlToMathML,
  parseLazyMediaUrl,
  patchMathTokens,
  type ChartDisplay,
  type DiagramDisplay,
  type DocDefaults,
  type FieldDisplay,
  type FormulaDisplay,
  type ImageEffects,
  type NewChart,
  type NumberingDef,
  type NumberingLevel,
  type RuleOverlay,
  type Run,
  type StrayIndent,
  type StyleDisplay,
  type StyleInfo,
  type TabStop,
  type TableCell,
  type TableModel,
  type TextboxDisplay,
  type TextboxListMarker,
} from '@genoffice/docx-engine'
import {
  substituteBullet,
  markerFallbackFace,
  SEGOE_UI_SYMBOL_RE,
  computeListMarkerInfos,
  markerTabAdvance,
  type ListItemRef,
} from './numbering'
import { symbolFontCovers } from '../font-check'
import { dropActiveSubEditor, notifySubEditorState, setActiveSubEditor } from './active-editor'
import {
  type BorderLine,
  borderDrawnPx,
  borderTruePx,
  cellDiagonalCss,
  cellPadPx,
} from './border-metrics'
import { borderLineCss } from './hf-dom'
import {
  clipboardParaAttrs,
  fromPmNode,
  isBandOffsetPicture,
  isPictureOnlyContent,
  isSpaceOnlyParagraph,
  layoutParaOf,
  markSizeHalfPoints,
  perLineFactors,
  pictureMarkLineFactor,
  toAttrs,
  type ParaLayoutNode,
  type ParaLayoutOptions,
  type RunFactorRange,
} from './para-layout-spec'

installProseMirrorPerf()

export { borderLineCss }
import {
  INLINE_RULE_CLASS,
  inlineRuleDecls,
  parseInlineRuleEl,
  type InlineRule,
} from './inline-rule'
import {
  DK_SIDE,
  darkPageColor,
  dkBackground,
  dkBackgroundImage,
  dkBorder,
  dkColor,
  dkTableBorders,
} from './dark-page'
import { effectivePPrCss } from './effective-css'
import { fillInk } from './shading-ink'
import { FloatTableSpacingExtension } from './float-table-spacing'
import {
  FloatVShiftsExtension,
  GAP_BAND,
  insideFloatTable,
  PaginationGapsExtension,
  RowFillsExtension,
} from './pagination-gaps'
import {
  CaretMarksMemory,
  FORMAT_MARKS,
  firstParaFormatIn,
  firstTextMarksIn,
  paraFormatIsDefault,
  serializeMarks,
} from './caret-marks'
import { insertColumnBreak, insertPageBreak } from './page-break'
import { ColumnLayoutExtension } from './column-layout'
import { WrapObstaclesExtension } from './wrap-obstacles'
import { textboxBandBottom, textboxBandTop } from './obstacle-plan'
export { textboxBandBottom, textboxBandTop } from './obstacle-plan'
import { TableHandle } from './table-handle'
import { TRACK_IGNORE, TrackChangesExtension } from './revisions'
import {
  cellSpacingBorderPx,
  cellSpacingGridSharesTwips,
  inlineToRuns,
  runsToInline,
  textboxParaSignature,
  type PmNode as PmJson,
} from './convert'
import { inlineMathML } from './equation'
import { constrainTableWidthAtCell, onlyTableSizeChanged, tableGridEdit } from './table-sizing'
import { tableColumnDrag } from './table-column-drag'
import { tableBorderHover, tableColumnResize } from './table-border-hover'
import { tableRowDrag } from './table-row-drag'
import { PERSISTABLE_IMAGE_URL } from './persistable-image'

/**
 * Custom schema mirroring the docx-engine Block model 1:1.
 * Every top-level node carries `docxIndex` (patch anchor, null = new) and
 * `aiChanged` (diff highlighting for AI edits).
 */

import {
  chartTitleRowPx,
  cellBoxesSpec,
  drawChartSvg,
  renderChartSpec,
  renderFieldSpec,
  renderFormulaSpec,
  renderTableSpec,
  renderTextboxSpec,
  runSpanSpecs,
  textboxBoxStyle,
  textboxFloatPlacement,
  textboxIsFilled,
  wireChartEditing,
} from './protected-render'
import { isStraightLineKind } from './shape-svg'
import {
  BoldMark,
  CommentMark,
  DelMark,
  InsMark,
  CtrlCheckboxMark,
  FormatOffClearExtension,
  InstrFieldMark,
  SymMark,
  ItalicMark,
  LinkMark,
  RefFieldMark,
  RevisionOriginalExtension,
  RprChangeMark,
  StrikeMark,
  TextStyleMark,
  UnderlineMark,
} from './marks'
import { EmptyInlineSdt, InlineSdtMark } from './inline-sdt-extension'
import { DocRedaction } from './redaction'
import {
  DropCapExtension,
  MoveRevisionExtension,
  PPrChangeExtension,
  ParaBorderMergeExtension,
  ParaMarkDelExtension,
  PendingCommentHighlightExtension,
  ResolvedCommentsExtension,
  SdtExtension,
  SearchHighlightExtension,
  TabStopExtension,
  WsRunLineHeightExtension,
} from './decoration-extensions'
import { JustifyShrinkExtension } from './justify-shrink'
import { CjkPunctShrinkExtension } from './cjk-punct-shrink'
import { AutoDirectionExtension } from './direction'
import { AutoCorrectExtension } from './autocorrect'
import { InactiveSelectionExtension } from './inactive-selection'
import { FieldCodesExtension } from './field-codes'
import { FormattingMarksExtension } from './formatting-marks'
import { AiQueueAnchorsExtension } from './ai-queue-anchors'
import { ImageOccurrencesExtension } from '../runtime/image-occurrence'
import { DocsAnnotationsExtension } from '../sdk/annotations'
import { CheckboxToggleExtension } from './checkbox-toggle'
import { DoubleClickWordExtension } from './dblclick-word'
import { OutlineViewExtension } from './outline-view'
import { PageGapNavExtension } from './page-gap-nav'
import { TrailingTableExitExtension } from './trailing-table-exit'
import { moveBlocks } from './move-block'
import { tablePositionCss, tableWidthCss, type TableWidthInput } from './table-geometry'
import {
  foldQuarterTurnMargins,
  pictureLayerDecls,
  pictureTransformFns,
  quarterTurnInsetPx,
  quarterTurnMarginCss,
  type PictureLayer,
} from './image-rotation'
import {
  blockPictureAnchor,
  resolveAnchor,
  runPictureAnchor,
  tableFloatAnchor,
  tableFloatCss,
  tableFloatDistancePx,
  tableFloatFacts,
  pageRelVTarget,
  tableFloatInlineLeftCss,
} from './anchor-geometry'
export * from './marks'
export * from './decoration-extensions'

const RUN_PICTURE_CTX = { kind: 'body', surface: 'editor' } as const
/** start inset of a run picture's containing block (host margin + list padding), as calc terms */
const ANCHOR_IND_SUB = ' - var(--anchor-ind,0px) - var(--anchor-pad,0px)'
const BLOCK_PICTURE_CTX = RUN_PICTURE_CTX
const FLOAT_TABLE_CTX = RUN_PICTURE_CTX

// These nodes serialize their attributes directly from the model. Skip Tiptap's
// generic HTMLAttributes construction, which their renderers do not consume.
function directlyRenderedAttributes(attributes: Attributes) {
  return Object.fromEntries(
    Object.entries(attributes).map(([name, config]) => [name, { ...config, rendered: false }]),
  )
}

const anchorAttrs = directlyRenderedAttributes({
  docxIndex: { default: null as number | null },
  /** Source paragraph closes a non-final section; never authored by restricted HTML. */
  sectionBoundary: { default: null as boolean | null },
  /** JSON of the table-style paragraph properties (convert.ts tableStyleParaAttr); display only */
  tblPara: { default: null as string | null },
  styleId: { default: null as string | null },
  aiChanged: { default: false },
  /** user bookmark names starting in this paragraph */
  bookmarks: { default: null as string[] | null },
  /** Word internal bookmarks (_Ref/_Toc…): kept out of the bookmark manager, written back verbatim on paragraph rebuild so cross-references don't break */
  hiddenBookmarks: { default: null as string[] | null },
  /** Endpoints of cross-paragraph comment ranges (only one end in this paragraph); written back on paragraph rebuild to avoid orphan marks */
  commentStarts: { default: null as string[] | null },
  commentEnds: { default: null as string[] | null },
  commentEndOffsets: {
    default: null as Record<string, number> | null,
    rendered: false,
    keepOnSplit: false,
  },
  align: { default: null as string | null },
  lineSpacing: { default: null as number | null },
  /** Word line-spacing rule (auto/atLeast/exact); null = auto */
  lineRule: { default: null as string | null },
  /** Raw w:spacing w:line twips (used by atLeast/exact) */
  lineRawTwips: { default: null as number | null },
  /** w:snapToGrid: false only when explicitly off (opts out of docGrid snapping) */
  snapToGrid: { default: null as boolean | null },
  indentLeft: { default: null as number | null },
  indentRight: { default: null as number | null },
  indentFirstLine: { default: null as number | null },
  /** w:firstLineChars (hundredths of a character, 200 = 2 chars): the first-line
   *  indent as a character unit — rescales with the first run's font size
   *  (issue #1892); indentFirstLine carries the resolved twips twin */
  indentFirstLineChars: { default: null as number | null },
  spaceBefore: { default: null as number | null },
  spaceAfter: { default: null as number | null },
  /** w:beforeAutospacing / w:afterAutospacing: Word's HTML auto spacing (14pt) replaces
      the literal; false = explicit "0" overriding a style-chain auto */
  spaceBeforeAuto: { default: null as boolean | null },
  spaceAfterAuto: { default: null as boolean | null },
  /** w:contextualSpacing on the pPr itself; false = explicit off overriding the style */
  contextualSpacing: { default: null as boolean | null },
  /** anchored thin lines drawn over the paragraph (display only, RuleOverlayExtension) */
  ruleOverlays: { default: null as RuleOverlay[] | null, rendered: false, keepOnSplit: false },
  /** pagination flags on the pPr itself (tri-state; null = the style's value shows through) */
  keepNext: { default: null as boolean | null },
  keepLines: { default: null as boolean | null },
  widowControl: { default: null as boolean | null },
  suppressLineNumbers: { default: null as boolean | null },
  // never copied to the second half of an Enter split: Word's page break is a
  // character before the paragraph content, so a newline must not clone the
  // break onto the new paragraph
  pageBreakBefore: { default: false, keepOnSplit: false },
  /** RTL paragraph (w:bidi); align is already the visual value */
  bidi: { default: false },
  /** w:bidi from the style chain / pPrDefault: mirrors jc like bidi, never saved */
  bidiInherited: { default: false },
  /** render-only RTL inferred from run w:rtl / RTL script when w:bidi is absent
      (HTML-converted docs); align is the visual value as-is, never saved */
  bidiInferred: { default: false },
  /** CJK-Latin/digit auto spacing (w:autoSpaceDE/DN); null = Word default on,
   *  'latin' / 'digits' = only that kind of gap */
  autoSpace: { default: null as boolean | 'latin' | 'digits' | null },
  /** w:wordWrap; false = hangul words may break between syllables (Word's allow-word-split option) */
  wordWrap: { default: null as boolean | null },
  /** w:overflowPunct; false = a line-end CJK stop never hangs into the margin */
  overflowPunct: { default: null as boolean | null },
  /** paragraph-style chain w:lang w:eastAsia; runs without their own value inherit it */
  eaLang: { default: null as string | null },
  shadingFill: { default: null as string | null },
  /** display-only pattern-shading blend (w:shd pctNN); never saved back */
  shadingDisplay: { default: null as string | null },
  /** explicit w:shd fill=auto: cancels the style's shading (display-only) */
  shadingClear: { default: null as boolean | null },
  /** sides a direct w:pBdr resets to none: cancels the style-level border (display-only) */
  borderReset: { default: null as string | null },
  /** JSON ParaFrameBox: w:framePr width/height/wrap the paragraph lays out in (display-only) */
  frameBox: { default: null as string | null },
  /** w:sz (half-points) of the paragraph mark / dropped empty runs; sizes the line of run-less paragraphs */
  emptyRunSize: { default: null as number | null },
  /** w:rFonts of the paragraph mark / dropped empty runs; faces the line of run-less paragraphs */
  emptyRunFont: { default: null as string | null },
  /** w:sz (half-points) of the paragraph mark; sizes the list marker */
  markSize: { default: null as number | null },
  /** subset of "tblr": which sides have a single-line border */
  borders: { default: null as string | null },
  /** JSON per-side {color?,szPt?} for `borders` (w:pBdr declared look) */
  borderLines: { default: null as string | null },
  /** JSON per-side pt: w:space of reset sides, kept as padding / shading-box widening (display-only) */
  borderPad: { default: null as string | null },
  /** custom tab stops JSON: Array<{pos:number,val:string,leader?:string}> */
  tabStops: { default: null as string | null },
  /** drop cap: JSON {type:'drop'|'margin',lines:number} */
  dropCap: { default: null as string | null },
  /** positioned frame: JSON ParaFrame (w:framePr with a width) */
  frame: { default: null as string | null },
  /** w:pPr w:textDirection: tbRl | tbRlV | btLr (rendered inside frames) */
  textDirection: { default: null as string | null },
  /** SDT shell: JSON SdtShell (alias, tag, controlType, openXml, closeXml) */
  sdtShell: { default: null as string | null },
  /** move revision type: 'from' (content moved away) or 'to' (content moved here) */
  moveRevision: { default: null as string | null },
  /** JSON {author,date?,id?} when the paragraph has a pPrChange tracked format change */
  pPrChange: { default: null as string | null },
  /** JSON record of a tracked numbering change (w:numPr/w:numberingChange) */
  numberingChange: { default: null as string | null },
  /** JSON record of a tracked section-property change (w:sectPr/w:sectPrChange; trailing:true = the document's final sectPr) */
  sectPrChange: { default: null as string | null },
  /** JSON {author,date?,id?} when the paragraph mark is a tracked deletion (w:pPr/w:rPr/w:del) */
  paraMarkDel: { default: null as string | null },
  /** JSON {author,date?,id?} when the paragraph mark is a tracked insertion (w:pPr/w:rPr/w:ins) */
  paraMarkIns: { default: null as string | null },
  /** JSON {author,date?,id?,resolved?} for a tracked format change of the paragraph mark (w:pPr/w:rPr/w:rPrChange) */
  paraMarkRPrChange: { default: null as string | null },
  /** top-level insertion/deletion revision ({kind,author,date?}) */
  blockRevision: { default: null as Record<string, string> | null },
  /** JSON marks snapshot for an empty block's caret (Word's pilcrow
      formatting): stamped while the caret holds stored marks in an empty
      block, restored as storedMarks when the caret re-enters bare — arrow
      navigation must not drop the pending format */
  caretMarks: { default: null as string | null },
})

/**
 * Word orders a run without w:rtl left-to-right even inside a w:bidi paragraph
 * (probe 2026-09-16: "arabic (LATIN)" keeps the Latin on the right, a leading
 * bullet glyph stays at the left edge). The paragraph keeps its RTL start side
 * and mirrored indents; only the text is isolated as one LTR item when no run
 * is an RTL run. Runs marked rtl (or inheriting it) keep the browser's RTL base.
 */
function paraContentSpec(node: PmNode): DOMOutputSpec | 0 {
  if (!(node.attrs.bidi || node.attrs.bidiInferred) || !node.textContent) return 0
  let rtlRun = false
  node.descendants((child) => {
    if (child.isText && child.marks.some((m) => m.attrs.cs === true || m.attrs.rtl === true)) {
      rtlRun = true
    }
    return !rtlRun
  })
  return rtlRun ? 0 : ['span', { class: 'doc-ltr-runs' }, 0]
}

function blockAttrs(node: ParaLayoutNode, opts: ParaLayoutOptions = {}): Record<string, string> {
  return toAttrs(fromPmNode(node, opts))
}

export const DocDocument = Node.create({
  name: 'doc',
  topNode: true,
  content: 'block+',
})

export const DocText = Node.create({
  name: 'text',
  group: 'inline',
})

/** Footnote / endnote reference marker: an atomic superscript number. */
export const DocNoteRef = Node.create({
  name: 'docNoteRef',
  inline: true,
  group: 'inline',
  atom: true,
  selectable: true,
  addAttributes() {
    return {
      kind: { default: 'footnote' as 'footnote' | 'endnote' },
      id: { default: '' },
      num: { default: 1 },
      // the marker run's own rPr bytes, so a styled reference survives a save
      // that rebuilds its paragraph (same bargain as the inline image's attr)
      rawRPr: { default: null as string | null, rendered: false },
    }
  },
  parseHTML() {
    return [{ tag: 'sup[data-note-ref]' }]
  },
  renderHTML({ node }) {
    return [
      'sup',
      {
        'data-note-ref': String(node.attrs.id),
        'data-note-kind': String(node.attrs.kind),
        class: 'doc-note-ref',
        title: node.attrs.kind === 'footnote' ? t('editorFootnote') : t('editorEndnote'),
      },
      // bare superscript number, matching Word; hover/selection accents live in CSS
      noteMarkText(node.attrs.kind as 'footnote' | 'endnote', Number(node.attrs.num) || 1),
    ]
  },
})

/** Index entry (XE field) marker: invisible in Word, a small chip on screen. */
export const DocXeMark = Node.create({
  name: 'docXeMark',
  inline: true,
  group: 'inline',
  atom: true,
  selectable: true,
  addAttributes() {
    return { term: { default: '' } }
  },
  parseHTML() {
    return [{ tag: 'span[data-xe-term]' }]
  },
  renderHTML({ node }) {
    return [
      'span',
      {
        'data-xe-term': String(node.attrs.term),
        class: 'doc-xe-mark',
        title: t('editorIndexEntry', { term: String(node.attrs.term) }),
      },
    ]
  },
})

/**
 * Phonetic guide (w:ruby): atomic, renders as a native <ruby> element.
 * `xml` is the exact <w:ruby> fragment that saves verbatim.
 */
export const DocRuby = Node.create({
  name: 'docRuby',
  inline: true,
  group: 'inline',
  atom: true,
  selectable: true,
  addAttributes() {
    return {
      base: { default: '' },
      rt: { default: '' },
      xml: { default: '' },
    }
  },
  parseHTML() {
    return [{ tag: 'ruby[data-doc-ruby]' }]
  },
  renderText({ node }) {
    return String(node.attrs.base ?? '')
  },
  renderHTML({ node }) {
    return [
      'ruby',
      { 'data-doc-ruby': 'true', class: 'doc-ruby' },
      String(node.attrs.base),
      ['rt', {}, String(node.attrs.rt)],
    ]
  },
})

/**
 * Inline picture in the text flow. Sizes use CSS pixels. `xml` is the exact <w:drawing> fragment that saves verbatim.
 */
export const DocInlineImage = Node.create({
  name: 'docInlineImage',
  inline: true,
  group: 'inline',
  atom: true,
  selectable: true,
  addAttributes() {
    return {
      dataUrl: { default: '' },
      /** Body picture entered through the ordinary embedded-picture workflow. */
      bodyPicture: { default: false },
      /** The file model has an original standalone drawing at the paragraph index. */
      standaloneSource: { default: false, rendered: false },
      label: { default: 'Image' },
      altText: { default: null as string | null, rendered: false },
      replaceBytes: { default: false, rendered: false },
      pictureTransformEdited: { default: false, rendered: false },
      crop: { default: null as PictureInsets | null },
      fillRect: { default: null as PictureInsets | null },
      effects: { default: null as ImageEffects | null },
      widthPx: { default: null as number | null },
      heightPx: { default: null as number | null },
      xml: { default: '' },
      /** floating (wp:anchor) picture: wrap kind + anchor offsets (display only) */
      wrap: { default: null as string | null },
      offsetXEmu: { default: null as number | null },
      offsetYEmu: { default: null as number | null },
      relV: { default: null as string | null },
      relH: { default: null as string | null },
      posH: { default: null as string | null },
      posV: { default: null as string | null },
      wrapDistTopEmu: { default: null as number | null },
      wrapDistBottomEmu: { default: null as number | null },
      wrapDistLeftEmu: { default: null as number | null },
      wrapDistRightEmu: { default: null as number | null },
      /** picture outline (pic:spPr a:ln solid fill, display-only) */
      border: { default: null as { color: string; widthPt: number } | null },
      /** positionV line/center: the picture centers on its anchor line (display only) */
      lineCenterV: { default: false },
      /** pic a:xfrm rot (deg clockwise) / mirror flips (display only; the xml saves verbatim) */
      rotDeg: { default: null as number | null },
      flipH: { default: false },
      flipV: { default: false },
      /** pictures of a picture-only group, bottom first, in fractions of the box (display only) */
      layers: { default: null as PictureLayer[] | null },
      /** the run's raw <w:rPr> slice, re-emitted before the fragment on save (not rendered) */
      rawRPr: { default: null as string | null, rendered: false },
      /** VML horizontal rule (alone or sharing the paragraph): {colorHex?, thicknessPx?, sizeHalfPoints?, widthPx?, align?}; drawn as a rule on its own line */
      rule: { default: null as InlineRule | null },
      /** the rule opens a paragraph that goes on with content: compact rule line (Word) */
      leadRule: { default: false },
      /** the rule opens a paragraph with text no larger than itself: a full line of the paragraph's font */
      leadRuleFull: { default: false },
    }
  },
  parseHTML() {
    return [
      {
        tag: 'img[data-inline-image]',
        getAttrs: (el) => {
          const img = el as HTMLImageElement
          const dataUrl = img.getAttribute('src') ?? ''
          if (!persistableImage(dataUrl)) return false
          return {
            dataUrl,
            widthPx: parseFloat(img.style.width) || img.width || null,
            heightPx: parseFloat(img.style.height) || img.height || null,
            bodyPicture: img.dataset.bodyPicture === '1',
          }
        },
      },
      { tag: 'span[data-inline-rule]', getAttrs: (el) => parseInlineRuleEl(el as HTMLElement) },
    ]
  },
  renderHTML({ node }) {
    const rule = node.attrs.rule as InlineRule | null
    if (rule) {
      const ruleAttrs: Record<string, string> = {
        class: INLINE_RULE_CLASS,
        'data-inline-rule': JSON.stringify(rule),
        'data-xml': String(node.attrs.xml ?? ''),
      }
      if (node.attrs.leadRule) ruleAttrs['data-lead-rule'] = '1'
      if (node.attrs.leadRuleFull) ruleAttrs['data-lead-rule-full'] = '1'
      const decls = inlineRuleDecls(rule)
      if (decls.length > 0) ruleAttrs.style = decls.join(';')
      return ['span', ruleAttrs]
    }
    const attrs: Record<string, string> = {
      'data-inline-image': '1',
      class: 'doc-inline-img',
      src: String(node.attrs.dataUrl),
    }
    if (node.attrs.bodyPicture) attrs['data-body-picture'] = '1'
    if (typeof node.attrs.altText === 'string') attrs.alt = node.attrs.altText
    const w = Number(node.attrs.widthPx)
    const h = Number(node.attrs.heightPx)
    const styles: string[] = []
    const crop = node.attrs.crop as PictureInsets | null
    const fill = node.attrs.fillRect as PictureInsets | null
    const filter = pictureFilterCss(node.attrs.effects as ImageEffects | null)
    const visual = (): DomSpec => {
      if (!(w > 0 && h > 0 && (crop || fill))) {
        if (styles.length || filter)
          attrs.style = [...styles, ...(filter ? [filter] : [])].join(';')
        return ['img', attrs]
      }
      const { src, ...carrier } = attrs
      const image = cropImageStyle(w, h, crop ?? fill!, !!crop, filter)
      return [
        'span',
        {
          ...carrier,
          class: `${attrs.class} doc-img-crop`,
          style: `position:relative;display:inline-block;${styles.join(';')}`,
        },
        [
          'span',
          { class: 'doc-img-crop-viewport', style: 'position:absolute;inset:0;overflow:hidden' },
          ['img', { class: 'doc-inline-img', src, style: image, alt: attrs.alt }],
        ],
      ]
    }
    if (w > 0) styles.push(`width:${w}px`, h > 0 ? `height:${h}px` : 'height:auto')
    const ib = node.attrs.border as { color: string; widthPt: number } | null
    if (ib) {
      // picture outline (document data, not chrome)
      styles.push(
        `border:${((ib.widthPt * 96) / 72).toFixed(1)}px solid #${String(ib.color).replace(/[^0-9A-Fa-f]/g, '')}`,
      )
    }
    styles.push(...pictureLayerDecls(node.attrs.layers as PictureLayer[] | null))
    const xf = pictureTransformFns(node.attrs.rotDeg, node.attrs.flipH, node.attrs.flipV)
    const px = (v: number) => `${v.toFixed(1)}px`
    const wrap = node.attrs.wrap as string | null
    const geom = resolveAnchor(runPictureAnchor(node.attrs), {}, RUN_PICTURE_CTX)
    const pageRelV = geom.pageRelY
    if (wrap === 'front' || wrap === 'behind') {
      // no-wrap / behind-text anchor: absolute overlay at the anchor offset from
      // the hosting paragraph's origin (styles.css positions that paragraph;
      // zero flow footprint, like Word); behind-text drops under the flow via
      // z-index (Word paints it at full opacity)
      const left = geom.x ?? 0
      const top = geom.y ?? 0
      // positive offsets ride on transform, not left/top: an off-page anchor
      // position must not create layout overflow — print layout hoists
      // absolutely positioned boxes to the page fragmentainer where no
      // ancestor clip applies, and Chromium's fit-to-paper shrink then scales
      // the whole export down. Negative offsets stay in layout: pulling a
      // page-wide picture's static box right would create that same overflow.
      const lx = Math.min(left, 0)
      const ty = Math.min(top, 0)
      // page-relative Y in content-area coordinates; pagination re-pins it on
      // the anchor's page. A paragraph-relative offset counts from above the
      // paragraph's spacing-before (Word), which the host's margin-top keeps
      // outside its box: --anchor-before (pinParagraphRelVPictures) undoes it
      const dy =
        geom.yOrigin === 'page'
          ? `calc(${px(top - ty)} - var(--doc-margin-top,0px))`
          : geom.yOrigin === 'paragraph'
            ? `calc(${px(top - ty)} - var(--anchor-before,0px))`
            : px(top - ty)
      // page/margin-relative X is absolute on the page: a paper-edge offset
      // skips the left margin, and the canvas undoes the hosting block's column
      // shift and indent through --page-rel-x-undo (pinPageRelXPictures)
      const pageRelX = geom.pageRelX && geom.x != null
      // a column-relative X measures from the column, not the host's indented
      // box: the host hands its start margin over as --anchor-ind (WT L400).
      // wp:align center / right (no page-height channel for a run picture's
      // centre / bottom Y) place against the host box like the picture block
      const dx = pageRelX
        ? `calc(${px(left - lx)}${geom.xOrigin === 'page' ? ' - var(--doc-margin-left,0px)' : ''} - var(--page-rel-x-undo,0px))`
        : geom.xAlign === 'center'
          ? `calc(50% - ${px(w / 2)})`
          : geom.xAlign === 'right'
            ? `calc(100% - ${px(w)})`
            : `calc(${px(left - lx)} - var(--anchor-ind,0px))`
      styles.push(
        `position:absolute;left:${px(lx)};top:${px(ty)}`,
        `transform:translate(${dx}, ${dy})${xf.length ? ` ${xf.join(' ')}` : ''}`,
        'max-width:none',
      )
      attrs.style = styles.join(';')
      if (wrap === 'behind') attrs.class += ' doc-inline-img--behind'
      if (pageRelV && (geom.y != null || geom.yAlign === 'top')) {
        attrs['data-page-rel-v'] = '1'
        if (geom.yOrigin === 'page') attrs['data-page-rel-from'] = 'page'
      }
      if (pageRelX) {
        attrs['data-page-rel-x'] = '1'
        attrs['data-page-rel-x-px'] = left.toFixed(1)
        if (geom.xOrigin === 'page') attrs['data-page-rel-x-from'] = 'page'
      }
      return ['span', { class: 'doc-inline-img-anchor', 'data-inline-image-anchor': '1' }, visual()]
    }
    if (xf.length) styles.push(`transform:${xf.join(' ')}`)
    // the picture keeps its extent box (turned about its centre) while the
    // flow reserves the quarter-turned bounding box; floats keep their own
    // side pinned and grow toward the text
    const qt = quarterTurnInsetPx(w, h, node.attrs.rotDeg)
    // the column clamp must meet the turned bounding box, not the unturned extent
    if (qt) styles.push('max-width:none')
    // topBottom is a centred block: its visual centre is the box centre, so
    // only the stylesheet's 2px band gap needs carrying
    const bandGap = wrap === 'topBottom' ? 2 : 0
    const margin: Record<'top' | 'right' | 'bottom' | 'left', string | null> = {
      top: qt ? px(qt + bandGap) : null,
      right: qt && !wrap ? px(-qt) : null,
      bottom: qt ? px(qt + bandGap) : null,
      left: qt && !wrap ? px(-qt) : null,
    }
    // square/tight/through wrap → real CSS float so the surrounding text wraps;
    // topBottom → block line of its own
    if (wrap) attrs.class += ` doc-inline-img--wrap-${wrap}`
    // free-position floats honor the numeric posOffset X like the block-image
    // path: X measures from the column start; right floats convert it to a
    // right-edge inset so the picture is not stuck flush against the margin
    const tx = geom.x
    // positionH page: the offset measures from the paper edge, one left margin
    // before the column; a column X measures from the column, so the float's
    // containing block (the host's indented box) hands its inset back (WT L400)
    const pageX = geom.xOrigin === 'page' ? ' - var(--doc-margin-left,0px)' : ''
    const colX = pageX ? '' : ANCHOR_IND_SUB
    // paper right edge in column coordinates: the host box (100%) plus what its
    // indent (and, for a float, its list padding) took off the column
    const colW = (pageX: string, pad = true): string =>
      `100%${pageX ? '' : ` + var(--anchor-ind,0px)${pad ? ' + var(--anchor-pad,0px)' : ''}`} + var(--doc-margin-right,0px)`
    if (tx != null && wrap) {
      // the picture stays on the paper: Word pulls an X past the paper edge
      // back to it (probe 2026-11-02, C3)
      if (wrap.endsWith('-right') && w > 0) {
        const inset = pageX
          ? `100% - ${px(tx + w)} + var(--doc-margin-left,0px)`
          : `100% - calc(${px(tx + w)}${ANCHOR_IND_SUB})`
        margin.right = `max(${inset}, -1 * var(--doc-margin-right,0px))`
        styles.push('max-width:none')
      } else if (wrap.endsWith('-left')) {
        margin.left = `calc(clamp(-1 * var(--doc-margin-left,0px), ${px(tx)}${pageX}, ${colW(pageX)} - ${px(w)})${colX})`
        styles.push('max-width:none')
      } else if (wrap === 'topBottom') {
        // an explicit X leaves the centred slot, like the block-picture path
        margin.left = pageX ? `calc(${px(tx)}${pageX})` : px(tx)
        margin.right = 'auto'
        styles.push('max-width:none')
      }
    } else if (geom.xAlign === 'center' && wrap?.endsWith('-left') && w > 0) {
      // wp:align center: the picture sits mid-band, text beside it (one side
      // here); a picture wider than the band stays on the paper like an offset X
      margin.left = `max(-1 * var(--doc-margin-left,0px), calc(50% - ${px(w / 2)} - var(--anchor-ind,0px) / 2 - var(--anchor-pad,0px) / 2))`
      styles.push('max-width:none')
    }
    let sliverGuard: string | null = null
    if (wrap) {
      const distancePx = (attr: string): number | null =>
        node.attrs[attr] != null ? Number(node.attrs[attr]) / EMU_PER_PX : null
      const top = distancePx('wrapDistTopEmu')
      const bottom = distancePx('wrapDistBottomEmu')
      const left = distancePx('wrapDistLeftEmu')
      const right = distancePx('wrapDistRightEmu')
      if (top != null) margin.top = px(top + qt)
      if (bottom != null) margin.bottom = px(bottom + qt)
      // the stylesheet's 12px text-side gap stands in for a missing distance
      if (wrap.endsWith('-right') && (left != null || qt)) margin.left = px((left ?? 12) - qt)
      if (wrap.endsWith('-left') && (right != null || qt)) margin.right = px((right ?? 12) - qt)
      if (tx != null && wrap !== 'topBottom') {
        sliverGuard = wrapSliverGuardCss(wrap, tx + qt, qt ? h : w, right, qt)
      }
      // wrap-obstacle mode (syncWrapObstacles) overlays the picture at its
      // anchor offsets instead of floating it: the vars carry that position
      if (wrap !== 'topBottom') {
        const ghostY = !pageRelV ? (geom.y ?? 0) : 0
        if (tx != null) {
          // the overlay positions from the host's padding edge: list padding stays
          styles.push(
            `--obs-left:calc(clamp(-1 * var(--doc-margin-left,0px), ${px(tx)}${pageX}, ${colW(pageX, false)} - ${px(w)})${pageX ? '' : ' - var(--anchor-ind,0px)'})`,
          )
          attrs['data-obs-x'] = tx.toFixed(1)
          if (pageX) attrs['data-obs-x-from'] = 'page'
        } else {
          styles.push(wrap.endsWith('-right') ? '--obs-right:0px' : '--obs-left:0px')
        }
        styles.push(`--obs-top:${px(ghostY)}`)
        attrs['data-obs-y'] = ghostY.toFixed(1)
        attrs['data-wrap-dist'] =
          `${(left ?? 12).toFixed(1)} ${(right ?? 12).toFixed(1)} ${(top ?? 0).toFixed(1)} ${(bottom ?? 0).toFixed(1)}`
      }
      // paragraph-relative posOffset Y: the float (and its text exclusion)
      // starts that far below the anchor line; position wins over distT. A
      // page/margin-relative Y is a page position a CSS float cannot rise to,
      // so it starts at the anchor line (Word anchors to the nearest paragraph)
      const ty = !pageRelV ? (geom.y ?? 0) : 0
      if (isBandOffsetPicture(node.attrs)) {
        // Word measures the offset from the paragraph top and lays the line
        // first: it stays above a box starting at or below its bottom, and
        // drops under a box that cuts into it (probe 2026-09-23). A column-wide
        // float with the offset carved out of its shape does both: a line fits
        // in the carved band or moves below the float's margin box
        attrs.class += ' doc-inline-img--band-offset'
        margin.top = px(ty)
        margin.bottom = px(bottom ?? 0)
        styles.push(`shape-outside:inset(${px(ty)} 0 0 0)`, 'max-width:none')
        const x =
          tx != null
            ? `calc(${px(tx)}${pageX}${colX})`
            : `calc(50% - ${px(w / 2)} - var(--anchor-ind,0px) / 2 - var(--anchor-pad,0px) / 2)`
        margin.left = x
        margin.right = `max(0px, calc(100% - ${px(w)} - ${x}))`
      } else if ((ty !== 0 || qt) && wrap !== 'topBottom') {
        // the offset places the extent box, whose unturned top is the img box
        // top; the turned visual (Word's exclusion) starts an inset above it
        margin.top = px(ty)
        // a float excludes its whole margin box: without a shape the lines
        // above the picture (Word lays them at full width) would shorten too
        if (ty - qt > 0) styles.push(`shape-outside:inset(${px(ty - qt)} 0 0 0)`)
        // clampCellImageTops fills --cell-lift once the cell top is measured
        if (ty < 0 && !/layoutInCell="(?:0|false)"/.test(String(node.attrs.xml ?? ''))) {
          margin.top = `calc(${px(ty)} + var(--cell-lift,0px))`
          attrs['data-cell-lift'] = '1'
        }
      } else if (wrap === 'topBottom' && ty > 0) {
        // a quarter-turned topBottom band starts its offset below the anchor line
        margin.top = px(ty + qt + bandGap)
      }
    }
    // a page-relative Y above the body top lifts the float there (Word draws
    // the picture at its page position; the anchor line stays below the band)
    if (
      wrap &&
      geom.yOrigin === 'page' &&
      (geom.y != null || geom.yAlign === 'top') &&
      wrap !== 'topBottom'
    ) {
      margin.top = `min(0px, calc(${px(geom.y ?? 0)} - var(--doc-margin-top,0px)))`
    }
    // positionV line/center: lift so the picture centers on the anchor line
    // (0.75em ≈ half a single-spaced line) instead of hanging below it
    if (node.attrs.lineCenterV && h > 0) margin.top = `calc(0.75em - ${px(h / 2)})`
    // layoutInCell side wrap: the cell-only terms (styles.css data-cell-pic)
    // keep the picture in its cell like Word; the margin box is capped at the
    // cell width, else Chromium drops the float under the first line
    if (wrap && wrap !== 'topBottom' && w > 0 && !CELL_PIC_RE.test(String(node.attrs.xml ?? ''))) {
      attrs['data-cell-pic'] = '1'
      if (pageRelV && geom.y != null) {
        styles.push(`--cell-y:${px(geom.y)}`)
        margin.top = `calc(${margin.top ?? '0px'} + var(--cell-page-y,0px))`
      }
      const near = wrap.endsWith('-right') ? 'right' : 'left'
      const far = near === 'left' ? 'right' : 'left'
      const nearM = margin[near] ?? '0px'
      const farM = margin[far] ?? '12px'
      const room = `100% - ${px(w)} - ${nearM} + var(--cell-slack,100000px)`
      margin[far] = `min(${farM}, calc(${room}))`
      margin.bottom = `calc(${margin.bottom ?? '0px'} + clamp(0px, (${farM} - (${room})) * 1000, var(--cell-line,0px)))`
    }
    // an in-line picture's line snaps to whole grid cells (doc-style-css)
    if (!wrap && !qt && !node.attrs.lineCenterV && h > 0) styles.push(`--doc-obj-h:${px(h)}`)
    for (const side of ['top', 'right', 'bottom', 'left'] as const) {
      if (margin[side] != null) styles.push(`margin-${side}:${margin[side]}`)
    }
    if (sliverGuard) styles.push(sliverGuard)
    return visual() as never
  },
  addNodeView() {
    return ({ node }) => {
      const render = (n: PmNode) =>
        DOMSerializer.renderSpec(document, n.type.spec.toDOM!(n)).dom as HTMLElement
      // rules and floating pictures keep their plain rendering (no handles)
      if (node.attrs.rule || node.attrs.wrap) return { dom: render(node), update: () => false }
      let picture = render(node)
      const dom = document.createElement('span')
      dom.className = INLINE_PIC_CLASS
      dom.toggleAttribute('data-body-picture', node.attrs.bodyPicture === true)
      dom.appendChild(picture)
      for (const spec of imageSelectionControlsSpec())
        dom.appendChild(DOMSerializer.renderSpec(document, spec as never).dom)
      return {
        dom,
        update: (n: PmNode) => {
          if (n.type !== node.type || n.attrs.rule || n.attrs.wrap) return false
          const fresh = render(n)
          dom.toggleAttribute('data-body-picture', n.attrs.bodyPicture === true)
          if (fresh.tagName !== 'IMG' || picture.tagName !== 'IMG') {
            picture.replaceWith(fresh)
            picture = fresh
          } else {
            picture.className = fresh.className
            picture.setAttribute('style', fresh.getAttribute('style') ?? '')
            if (fresh.hasAttribute('alt')) picture.setAttribute('alt', fresh.getAttribute('alt')!)
            else picture.removeAttribute('alt')
            if (picture.getAttribute('src') !== fresh.getAttribute('src'))
              picture.setAttribute('src', fresh.getAttribute('src') ?? '')
          }
          return true
        },
        ignoreMutation: () => true,
      }
    }
  },
  addProseMirrorPlugins() {
    return [inlinePictureResizePlugin(), inlinePictureCaretPlugin(), floatingRunPicturePlugin()]
  },
})

/**
 * Atomic inline formula flowing with the text. `omml` is the exact <m:oMath>
 * fragment that saves verbatim; `mathml` renders natively in Chromium;
 * `latex` is kept for editor-created formulas so double-click can re-edit.
 */
export const DocInlineMath = Node.create({
  name: 'docInlineMath',
  inline: true,
  group: 'inline',
  atom: true,
  selectable: true,
  addAttributes() {
    return {
      omml: { default: '' },
      mathml: { default: '' },
      latex: { default: null as string | null },
      /** flat token strip (word count / AI read fallback) */
      text: { default: '' },
      sizeHalfPoints: { default: null as number | null },
      /** came from an m:oMathPara (display equation in a table cell) */
      display: { default: false },
    }
  },
  parseHTML() {
    return [{ tag: 'span[data-inline-math]' }]
  },
  renderText({ node }) {
    return String(node.attrs.text ?? '')
  },
  renderHTML({ node }) {
    return ['span', inlineMathDomAttrs(node), String(node.attrs.text ?? '')]
  },
  addNodeView() {
    return ({ node, getPos, view }) => {
      let currentNode = node
      const dom = document.createElement('span')
      const render = () => {
        for (const [key, value] of Object.entries(inlineMathDomAttrs(currentNode))) {
          dom.setAttribute(key, value)
        }
        const mathml = String(currentNode.attrs.mathml ?? '')
        if (mathml) dom.innerHTML = mathml
        else dom.textContent = String(currentNode.attrs.text ?? '')
      }
      render()
      dom.addEventListener('dblclick', () => {
        // only editor-created formulas carry LaTeX and can be re-edited
        const latex = currentNode.attrs.latex
        if (latex && view.editable && getPos() !== undefined) {
          window.dispatchEvent(
            new CustomEvent('ai-docs-edit-inline-math', {
              detail: { view, getPos, latex: String(latex), kind: 'inline' },
            }),
          )
        }
      })
      return {
        dom,
        update: (n: PmNode) => {
          if (n.type.name !== 'docInlineMath') return false
          currentNode = n
          render()
          return true
        },
      }
    }
  },
})

function inlineMathDomAttrs(node: { attrs: Record<string, unknown> }): Record<string, string> {
  const size = node.attrs.sizeHalfPoints as number | null
  return {
    'data-inline-math': '1',
    class: node.attrs.display ? 'doc-inline-math doc-inline-math-display' : 'doc-inline-math',
    ...(size ? { style: `font-size:${size / 2}pt` } : {}),
    title: node.attrs.latex
      ? t('editorEquationEditHint', { latex: String(node.attrs.latex) })
      : t('editorEquation'),
  }
}

export const DocHardBreak = Node.create({
  name: 'hardBreak',
  inline: true,
  group: 'inline',
  selectable: false,
  linebreakReplacement: true,
  // a break-only run (page break with its own rPr) keeps its formatting as marks
  marks: '_',
  addAttributes() {
    return {
      // in-paragraph page break (w:br w:type="page"): the pagination engine turns the page at its line
      pageBreak: { default: false },
      // column break (w:br w:type="column"): next column, or next page in a single-column section
      colBreak: { default: false },
      // text wrapping break (w:br w:type="textWrapping" w:clear="all"): the next line starts below the floats
      wrapBreak: { default: false },
      // display-only twin of a <w:br/> that ends the preceding m:oMath fragment
      mathBreak: { default: false },
    }
  },
  parseHTML() {
    return [
      { tag: 'br.doc-math-br', attrs: { mathBreak: true } },
      { tag: 'br.doc-page-br', attrs: { pageBreak: true } },
      { tag: 'br.doc-col-br', attrs: { colBreak: true } },
      { tag: 'br.doc-wrap-br', attrs: { wrapBreak: true } },
      { tag: 'br' },
    ]
  },
  renderHTML({ node }) {
    return node.attrs.pageBreak
      ? ['br', { class: 'doc-page-br' }]
      : node.attrs.colBreak
        ? ['br', { class: 'doc-col-br' }]
        : node.attrs.wrapBreak
          ? ['br', { class: 'doc-wrap-br' }]
          : node.attrs.mathBreak
            ? ['br', { class: 'doc-math-br' }]
            : ['br']
  },
  addKeyboardShortcuts() {
    return {
      'Shift-Enter': () => this.editor.commands.insertContent({ type: 'hardBreak' }),
    }
  },
})

/**
 * TipTap core's clearDocument plugin runs clearNodes() after a select-all
 * deletion, replacing the surviving paragraph with an attribute-less default
 * one — a generic-editor convenience (reset a heading to a paragraph) that is
 * the opposite of Word: Word keeps the paragraph formatting on the surviving
 * paragraph mark, so a select-all + Delete (or Enter) must not reset the
 * paragraph style, the paragraph-mark font, alignment or indents to the
 * theme (r176 follow-up). The plugin is keyed, so it can be removed exactly.
 */
export const WordSelectAllDelete = Extension.create({
  name: 'wordSelectAllDelete',
  onBeforeCreate() {
    // on 'mount', not onCreate: tiptap defers the create event to a timeout,
    // which would leave the first user edit with the plugin still active
    this.editor.on('mount', () => this.editor.unregisterPlugin('clearDocument'))
  },
})

/**
 * Enter must replace ANY non-empty selection with a paragraph break (Word).
 * Two selection shapes broke the default chain:
 * - Ctrl+A's AllSelection: every command in the split chain declines
 *   (splitBlock needs a textblock-depth selection; AllSelection's ends sit at
 *   doc depth 0) — the press was a silent no-op.
 * - A cross-block TextSelection with BOTH ends at block starts (what
 *   Shift+Right from a paragraph end followed by Shift+Down produces):
 *   TipTap's one-shot splitBlock THROWS "Inserted content deeper than
 *   insertion position" mid-dispatch, so the press did nothing while plain
 *   typing over the same selection worked.
 * Replacing the one-shot with separate delete + split dispatches sidesteps
 * both: the delete settles the document (and block merge) first, the split
 * then runs on an ordinary caret.
 */
/**
 * Enter at the end of a heading starts a body paragraph (Word: a heading's
 * next style is Normal). splitBlock already switches the node type but keeps
 * the paragraph attributes, so the heading's w:pStyle would ride along and the
 * new line would still look and count as a heading.
 */
export const HeadingEnterNextStyle = Extension.create({
  name: 'headingEnterNextStyle',
  priority: 1001,
  addKeyboardShortcuts() {
    return {
      Enter: () => {
        const { $from, empty } = this.editor.state.selection
        const parent = $from.parent
        if (
          !empty ||
          parent.type.name !== 'docHeading' ||
          parent.content.size === 0 ||
          $from.parentOffset !== parent.content.size ||
          parent.attrs.styleId == null
        )
          return false
        return this.editor
          .chain()
          .splitBlock()
          .command(({ state, tr, dispatch }) => {
            const $caret = state.selection.$from
            const block = $caret.parent
            if (block.type.name !== 'docParagraph' || block.attrs.styleId == null) return true
            if (dispatch) {
              // keepOnSplit already keeps the page break on the heading; stated here so
              // this end-of-paragraph split never clones it onto the body line
              tr.setNodeMarkup($caret.before($caret.depth), undefined, {
                ...block.attrs,
                styleId: null,
                pageBreakBefore: false,
              })
            }
            return true
          })
          .run()
      },
    }
  },
})

export const EnterReplacesSelection = Extension.create({
  name: 'enterReplacesSelection',
  addKeyboardShortcuts() {
    return {
      Enter: () => {
        const sel = this.editor.state.selection
        // Word keeps the formatting of the START of the replaced selection
        // for what is typed next; the split-off caret often sits in an
        // EMPTIED paragraph with no neighbor to inherit from, so the first
        // deleted character's marks must ride along explicitly (keyboard
        // whole-line selections otherwise type in the theme font)
        // paragraph formatting of the START of the replaced range: when the
        // selection consumes whole paragraphs the delete leaves a DEFAULT
        // filler block, so style-derived fonts, alignment and the
        // paragraph-mark font all reset to the theme (r176 follow-up) —
        // captured before the delete, applied to both emptied halves below
        const paraFormat = firstParaFormatIn(sel.$from.doc, sel.from, sel.to)
        const carryMarks = () => {
          // first TEXT node in the replaced range (an AllSelection's $from
          // sits at doc depth 0, where nodeAt returns the block, not a run)
          const marks = firstTextMarksIn(sel.$from.doc, sel.from, sel.to)
          // formatting only: comment/link/ins/del must not reattach to new
          // typing (they are inclusive:false for the same reason)
          const found = (marks ?? sel.$from.marks()).filter((mark) =>
            FORMAT_MARKS.has(mark.type.name),
          )
          const tr = this.editor.state.tr.setMeta('addToHistory', false)
          let changed = false
          // Word keeps the pending format on BOTH empty paragraphs the
          // replace leaves behind. The caret-marks memory stamps only the
          // block the caret sits in (the second), so arrowing up to the
          // FIRST emptied line reverted typing to the theme font and the
          // font box to "(Body)" (r133 residual). The stamp step must
          // precede setStoredMarks: a doc-changing step resets the
          // transaction's stored marks.
          const $head = this.editor.state.selection.$from
          const boundary = $head.before($head.depth)
          const caretBlock = $head.parent
          const prev = this.editor.state.doc.resolve(boundary).nodeBefore
          const restoreOn = (pos: number, node: PmNode, extras: Record<string, unknown>) => {
            const restore =
              paraFormat && node.content.size === 0 && paraFormatIsDefault(node) ? paraFormat : null
            if (!restore && Object.keys(extras).length === 0) return
            tr.setNodeMarkup(pos, undefined, { ...node.attrs, ...restore, ...extras })
            changed = true
          }
          if (prev && prev.isTextblock && prev.content.size === 0 && 'caretMarks' in prev.attrs) {
            restoreOn(
              boundary - prev.nodeSize,
              prev,
              found.length > 0 ? { caretMarks: serializeMarks(found) } : {},
            )
          }
          if (caretBlock.isTextblock && 'caretMarks' in caretBlock.attrs) {
            restoreOn(boundary, caretBlock, {})
          }
          if (found.length > 0) {
            tr.setStoredMarks([...found])
            changed = true
          }
          if (changed) this.editor.view.dispatch(tr)
        }
        if (sel instanceof AllSelection) {
          // an AllSelection maps to itself through the delete (it always
          // spans the whole doc), so hand the split a real caret explicitly
          this.editor.commands.deleteSelection()
          this.editor.chain().setTextSelection(1).splitBlock().run()
          carryMarks()
          return true
        }
        if (sel.empty || !(sel instanceof TextSelection)) return false
        if (sel.$from.sameParent(sel.$to)) return false // default chain is fine
        this.editor.commands.deleteSelection()
        this.editor.commands.splitBlock()
        carryMarks()
        return true
      },
    }
  },
})

/**
 * Word's insert-and-move chords that must only fire with editor focus. Kept
 * out of the application menu on purpose: a menu accelerator would
 * swallow Cmd+Enter from the renderer inputs that submit with it (comments
 * panel, prompt modal).
 */
export const WordEditorShortcuts = Extension.create({
  name: 'wordEditorShortcuts',
  addKeyboardShortcuts() {
    return {
      // Enter inside a break paragraph: exactly ONE half keeps the break.
      // Word's page break is a character right before the paragraph content,
      // so the break stays with the half that starts with the original
      // content — at offset 0 that is the second half (the new empty line
      // above must not steal it), everywhere else the first (splitting must
      // not clone the break onto the new paragraph and turn Enter into
      // another page jump). TipTap's keepOnSplit only
      // filters end-of-paragraph splits, so mid-splits are fixed up here.
      Enter: () => {
        const { $from, empty } = this.editor.state.selection
        if (!empty) return false
        const parent = $from.parent
        if (!parent.isTextblock || parent.attrs.pageBreakBefore !== true) return false
        // empty block / list item: lift-out and list splits have their own semantics
        if (parent.content.size === 0 || parent.type.name === 'docListItem') return false
        const atStart = $from.parentOffset === 0
        return this.editor
          .chain()
          .splitBlock()
          .command(({ state, tr, dispatch }) => {
            const caret = state.selection.$from
            const secondPos = caret.before(caret.depth)
            const firstHalf = state.doc.resolve(secondPos).nodeBefore
            if (!firstHalf || !('pageBreakBefore' in firstHalf.attrs)) return false
            if (dispatch) {
              if (atStart) {
                tr.setNodeMarkup(secondPos - firstHalf.nodeSize, undefined, {
                  ...firstHalf.attrs,
                  pageBreakBefore: false,
                })
                tr.setNodeMarkup(secondPos, undefined, {
                  ...caret.parent.attrs,
                  pageBreakBefore: true,
                })
              } else if (caret.parent.attrs.pageBreakBefore === true) {
                tr.setNodeMarkup(secondPos, undefined, {
                  ...caret.parent.attrs,
                  pageBreakBefore: false,
                })
              }
              dispatch(tr.scrollIntoView())
            }
            return true
          })
          .run()
      },
      'Mod-Enter': () => insertPageBreak(this.editor),
      'Mod-Shift-Enter': () => insertColumnBreak(this.editor),
      // U+00A0 and U+2011: the characters Word inserts for these two chords
      'Mod-Shift-Space': () => this.editor.commands.insertContent('\u00a0'),
      'Mod-Shift--': () => this.editor.commands.insertContent('\u2011'),
      'Alt-Shift-ArrowUp': () => moveBlocks(this.editor, -1),
      'Alt-Shift-ArrowDown': () => moveBlocks(this.editor, 1),
    }
  },
})

/** Recompute content-dependent line styling at an image/text transition.
 * Keep the text DOM itself so typing and composition retain the native caret. */
function pictureParagraphView({ node, view }: NodeViewRendererProps) {
  const render = (n: PmNode) =>
    DOMSerializer.renderSpec(view.dom.ownerDocument, n.type.spec.toDOM!(n))
  const { dom, contentDOM } = render(node)
  const element = dom as HTMLElement
  let current = node
  let pictureOnly = isPictureOnlyContent(node)
  return {
    dom: element,
    contentDOM,
    update(next: PmNode) {
      if (!current.sameMarkup(next)) return false
      const nextPictureOnly = isPictureOnlyContent(next)
      if (nextPictureOnly !== pictureOnly) {
        const previous = render(current).dom as HTMLElement
        const updated = render(next).dom as HTMLElement
        // Change the paragraph's own styling while preserving page placement
        // and typography decorations applied by the view.
        for (const name of previous.classList) {
          if (!updated.classList.contains(name)) element.classList.remove(name)
        }
        for (const name of updated.classList) element.classList.add(name)
        const properties = new Set([...Array.from(previous.style), ...Array.from(updated.style)])
        for (const property of properties) {
          const value = updated.style.getPropertyValue(property)
          if (
            value === previous.style.getPropertyValue(property) ||
            element.style.getPropertyPriority(property) === 'important'
          )
            continue
          if (value)
            element.style.setProperty(property, value, updated.style.getPropertyPriority(property))
          else element.style.removeProperty(property)
        }
      }
      pictureOnly = nextPictureOnly
      current = next
      return true
    },
  }
}

export const DocParagraph = Node.create({
  name: 'docParagraph',
  group: 'block',
  content: 'inline*',
  addNodeView() {
    return pictureParagraphView
  },
  addAttributes() {
    return { ...anchorAttrs }
  },
  parseHTML() {
    // getAttrs null = match with defaults (foreign HTML); data-para restores formatting
    return [{ tag: 'p', getAttrs: (el) => clipboardParaAttrs(el as HTMLElement) }]
  },
  renderHTML({ node }) {
    return ['p', blockAttrs(node), paraContentSpec(node)]
  },
  addKeyboardShortcuts() {
    return {
      // Word: Backspace at the start of a paragraph with its own left indent
      // (a list item after its number was removed) takes the indent away
      // before it can join the previous paragraph
      Backspace: () => {
        const { state } = this.editor
        const { $from, empty } = state.selection
        if (!empty || $from.parentOffset !== 0) return false
        const node = $from.parent
        if (node.type.name !== 'docParagraph' || !(Number(node.attrs.indentLeft) > 0)) return false
        const styleLeft = styleIndentLeftTw(node.attrs.styleId as string | null, this.editor)
        const firstLine = node.attrs.indentFirstLine as number | null
        return this.editor.commands.command(({ tr }) => {
          tr.setNodeMarkup($from.before(), undefined, {
            ...node.attrs,
            indentLeft: styleLeft ? 0 : null,
            indentFirstLine: firstLine != null && firstLine < 0 ? null : firstLine,
          })
          return true
        })
      },
    }
  },
})

function styleIndentLeftTw(styleId: string | null, editor: Editor): number | null {
  if (!styleId) return null
  const storage = editor.storage.listNumbering as ListNumberingStorage | undefined
  return storage?.styles?.get(styleId)?.display?.indentLeftTwips ?? null
}

/**
 * Where a list item's text starts (twips): its own w:ind, else the numbering
 * level's, else the style's, else the CSS default the item renders with.
 */
function listTextIndentTw(node: PmNode, editor: Editor): number {
  if (node.attrs.indentLeft != null) return Number(node.attrs.indentLeft)
  const ilvl = Number(node.attrs.ilvl) || 0
  const storage = editor.storage.listNumbering as ListNumberingStorage | undefined
  const numId = node.attrs.numId as string | null
  const level = numId != null ? storage?.defs.get(numId)?.levels[ilvl] : undefined
  if (level?.indentLeft !== undefined) return level.indentLeft
  return (
    styleIndentLeftTw(node.attrs.styleId as string | null, editor) ?? 792 + 432 * Math.min(ilvl, 4)
  )
}

function paragraphAttrsOfListItem(node: PmNode): Record<string, unknown> {
  const {
    kind: _k,
    numId: _n,
    ilvl: _l,
    indentLeft: _il,
    indentFirstLine: _if,
    ...rest
  } = node.attrs
  return { ...rest, docxIndex: null }
}

export const DocHeading = Node.create({
  name: 'docHeading',
  group: 'block',
  content: 'inline*',
  addNodeView() {
    return pictureParagraphView
  },
  addAttributes() {
    return directlyRenderedAttributes({
      ...anchorAttrs,
      level: { default: 1 },
      /** level from a direct w:outlineLvl on a non-heading style (body formatting) */
      outlineOnly: { default: null as boolean | null },
    })
  },
  parseHTML() {
    return [1, 2, 3, 4, 5, 6].map((level) => ({
      tag: `h${level}`,
      getAttrs: (el) => ({ level, ...clipboardParaAttrs(el as HTMLElement) }),
    }))
  },
  renderHTML({ node }) {
    const level = Math.min(Math.max(Number(node.attrs.level) || 1, 1), 6)
    const attrs = blockAttrs(node)
    // heading by direct w:outlineLvl alone: the built-in h1-h6 font rules skip this class
    if (node.attrs.outlineOnly) attrs.class = `${attrs.class ?? ''} doc-outline-only`.trim()
    return [`h${level}`, attrs, paraContentSpec(node)]
  },
})

export const DocListItem = Node.create({
  name: 'docListItem',
  group: 'block',
  content: 'inline*',
  addNodeView() {
    return pictureParagraphView
  },
  addAttributes() {
    return directlyRenderedAttributes({
      ...anchorAttrs,
      kind: { default: 'bullet' as 'bullet' | 'ordered' },
      numId: { default: null as string | null },
      ilvl: { default: 0 },
    })
  },
  parseHTML() {
    const ilvlOf = (el: HTMLElement): number => {
      let depth = -1
      for (let node = el.parentElement; node; node = node.parentElement) {
        if (node.tagName === 'UL' || node.tagName === 'OL') depth++
      }
      return Math.max(0, Math.min(depth, 8))
    }
    return [
      {
        tag: 'li',
        getAttrs: (el) => ({
          kind: (el as HTMLElement).closest('ol') ? 'ordered' : 'bullet',
          ilvl: ilvlOf(el as HTMLElement),
          ...clipboardParaAttrs(el as HTMLElement),
        }),
      },
      // our own clipboard HTML: renderHTML emits <div class="doc-li …">, which
      // no rule matched before r117 — pasting a GenOffice list item degraded it
      // to plain text. kind/ilvl ride in data-para; classes are the fallback.
      {
        tag: 'div.doc-li',
        getAttrs: (el) => {
          const div = el as HTMLElement
          const attrs = clipboardParaAttrs(div) ?? {}
          if (attrs.kind === undefined) {
            attrs.kind = div.classList.contains('doc-li-ordered') ? 'ordered' : 'bullet'
          }
          if (attrs.ilvl === undefined) {
            const m = /(?:^|\s)ilvl-(\d)(?:\s|$)/.exec(div.className)
            attrs.ilvl = m ? Number(m[1]) : 0
          }
          return attrs
        },
      },
    ]
  },
  renderHTML({ node }) {
    const base = blockAttrs(node, { includeIndent: false, listGeometry: true })
    const cls = [
      'doc-li',
      `doc-li-${node.attrs.kind}`,
      `ilvl-${Math.min(Number(node.attrs.ilvl) || 0, 4)}`,
      base['class'] ?? '',
    ]
      .filter(Boolean)
      .join(' ')
    // doc-style-css keys the auto-spacing collapse between items on the list identity
    if (node.attrs.numId != null) base['data-num'] = String(node.attrs.numId)
    return ['div', { ...base, class: cls }, paraContentSpec(node)]
  },
  addCommands() {
    return {
      /**
       * Word's Enter behavior inside a list: a non-empty item splits
       * into a sibling item (same kind/numId/level, numbering follows), an empty
       * one leaves the list. ProseMirror's default splitBlock produces the
       * schema's default block — a paragraph — which broke continuous entry.
       */
      continueDocList:
        () =>
        ({ state, chain }: { state: EditorState; chain: () => ChainedCommands }) => {
          const { $from, empty } = state.selection
          if (!empty) return false
          const node = $from.parent
          if (node.type.name !== 'docListItem') return false
          if (node.content.size === 0) {
            // Word: an empty nested item climbs one level per Enter; at the top
            // level it becomes a Normal paragraph with no indent
            const ilvl = Number(node.attrs.ilvl) || 0
            if (ilvl > 0)
              return chain()
                .updateAttributes('docListItem', { ilvl: ilvl - 1 })
                .run()
            return chain()
              .command(({ tr }) => {
                tr.setNodeMarkup($from.before(), state.schema.nodes.docParagraph, {
                  ...paragraphAttrsOfListItem(node),
                  styleId: null,
                })
                return true
              })
              .run()
          }
          return chain()
            .splitBlock()
            .command(({ tr, dispatch }) => {
              const pos = tr.selection.$from.before(tr.selection.$from.depth)
              const created = tr.doc.nodeAt(pos)
              if (!created) return false
              // The split half is a fresh paragraph: turn it back into a sibling
              // list item, without inheriting the original's docx anchor
              if (dispatch) {
                tr.setNodeMarkup(pos, state.schema.nodes.docListItem, {
                  ...created.attrs,
                  docxIndex: null,
                  kind: node.attrs.kind,
                  numId: node.attrs.numId,
                  ilvl: node.attrs.ilvl,
                })
              }
              return true
            })
            .run()
        },
    } as Partial<RawCommands>
  },
  addKeyboardShortcuts() {
    // Word: Tab / Shift+Tab change the level only from the start of an item
    // (or across several selected items); inside the text Tab is a tab character
    const atLevelPoint = () => {
      const { $from, $to } = this.editor.state.selection
      return $from.parentOffset === 0 || !$from.sameParent($to)
    }
    const changeLevel = (delta: number) => () => {
      if (!this.editor.isActive('docListItem')) return false
      if (!atLevelPoint()) {
        if (delta < 0) return true
        return this.editor.commands.command(({ tr }) => {
          tr.insertText('\t').scrollIntoView()
          return true
        })
      }
      const ilvl = Number(this.editor.getAttributes('docListItem').ilvl) || 0
      const next = Math.min(Math.max(ilvl + delta, 0), 8)
      if (next === ilvl) return true
      return this.editor.commands.updateAttributes('docListItem', { ilvl: next })
    }
    // Word's first Backspace at the start of an item: the number goes, the
    // paragraph keeps its text position as a plain left indent
    const removeMarker = () => {
      const { state } = this.editor
      const { $from, empty } = state.selection
      if (!empty || $from.parentOffset !== 0) return false
      const node = $from.parent
      if (node.type.name !== 'docListItem') return false
      const left = listTextIndentTw(node, this.editor)
      // an explicit 0 must survive when the style has an indent of its own
      const keepZero = !!styleIndentLeftTw(node.attrs.styleId as string | null, this.editor)
      return this.editor.commands.command(({ tr }) => {
        tr.setNodeMarkup($from.before(), state.schema.nodes.docParagraph, {
          ...paragraphAttrsOfListItem(node),
          indentLeft: left > 0 || keepZero ? left : null,
        })
        return true
      })
    }
    return {
      Tab: changeLevel(1),
      'Shift-Tab': changeLevel(-1),
      Enter: () => (this.editor.commands as unknown as DocListCommands).continueDocList(),
      Backspace: removeMarker,
    }
  },
})

interface DocListCommands {
  continueDocList: () => boolean
}

export interface ListNumberingStorage {
  /** numId -> definition, from the open document's numbering.xml */
  defs: Map<string, NumberingDef>
  /** style/docDefaults display info: marker measurement reads the same font
   *  chain the ::before inherits (data-style rule -> .doc-page baseline) */
  styles?: Map<string, StyleInfo>
  docDefaults?: DocDefaults
  /** settings.xml w:defaultTabStop (twips) the marker tab falls back to */
  defaultTabTwips?: number
  /** w:doNotUseIndentAsNumberingTabStop: the marker tab never stops at the hanging indent */
  indentNotTabStop?: boolean
}

declare module '@tiptap/core' {
  interface Storage {
    listNumbering: ListNumberingStorage
  }
}

/**
 * Real multilevel numbering: compute each list item's marker in document order per the
 * numbering.xml definitions (1. / a. / 1.1 / Chinese numerals, …), attach a data-marker
 * attribute via node decoration, and display with CSS.
 * defs are written into storage by App when a document is opened/re-parsed; items without a definition fall back to CSS counters.
 */
// ── Live line-height factor + strut font-size ────────────────────────────────
// blockAttrs bakes --doc-line-factor and the strut font-size into toDOM output,
// but ProseMirror reuses a block's DOM while typing (sameMarkup ignores content),
// so a block edited after creation keeps its creation-time values until
// save/reopen. These node decorations recompute both from the live content on
// every doc change; unchanged nodes are structurally shared, so the WeakMap
// makes a pass cheap. Dropping font-size from a decoration removes the baked
// value too (ProseMirror's patchAttributes calls style.removeProperty for every
// property named in the previous decoration style).

const LINE_FACTOR_BLOCKS = new Set(['docParagraph', 'docHeading', 'docListItem'])
const lineFactorCache = new WeakMap<
  PmNode,
  { style: string; cls?: string; runs?: RunFactorRange[] }
>()

const inlineSegmentsCache = new WeakMap<PmNode, { key: string; result: InlineSegments }>()

/** the paragraph's inline segments (text-layout/inline-segments), cached per node and
 *  per inherited face pair so a style-table change recomputes */
export function paragraphInlineSegments(
  node: PmNode,
  eaOf: EaFamilyOf,
  asciiOf: AsciiFamilyOf,
): InlineSegments {
  const inheritedAscii = asciiOf(node.attrs.styleId)
  const inheritedEa = eaOf(node.attrs.styleId)
  const balanced = balancedSpaceWideningOn()
  const key = `${inheritedAscii}|${inheritedEa}|${balanced}`
  const cached = inlineSegmentsCache.get(node)
  if (cached && cached.key === key) return cached.result
  const runs: InlineRun[] = []
  let offset = 0
  node.forEach((child) => {
    if (child.isText && child.text) {
      const mark = child.marks.find((m) => m.type.name === 'docTextStyle')
      const a = mark?.attrs
      runs.push({
        text: child.text,
        offset,
        size: child.nodeSize,
        attrs: a
          ? {
              font: a.font as string | null,
              fontAscii: a.fontAscii as string | null,
              eastAsiaFont: a.eastAsiaFont as string | null,
              eaSlotEmpty: a.eaSlotEmpty as boolean | null,
              rawRPr: a.rawRPr as string | null,
            }
          : null,
      })
    } else runs.push({ text: '', offset, size: child.nodeSize, attrs: null })
    offset += child.nodeSize
  })
  const text = node.textContent
  // ・/〜 in SimSun-substituted runs lift the whole line to the YaHei factor
  // (probe 2026-08-13); exact lineRule pins the line, so no lift there
  let simsunGapLineHeight: string | null = null
  if (node.attrs.lineRule !== 'exact' && SIMSUN_GAP_CHAR_RE.test(text)) {
    const m =
      Number(node.attrs.lineSpacing) ||
      (node.attrs.lineRule === 'auto' && node.attrs.lineRawTwips
        ? Number(node.attrs.lineRawTwips) / 240
        : node.attrs.lineRule || node.attrs.lineRawTwips
          ? 1
          : 'inherited')
    simsunGapLineHeight = cssSimsunGapLineExpr(m)
  }
  const result = inlineSegments({
    runs,
    autospace: autospaceMode(node.attrs.autoSpace),
    inheritedAscii,
    inheritedEa,
    wordWrap: node.attrs.wordWrap !== false,
    balancedSpaces: balanced,
    justified: node.attrs.align === 'justify' || node.attrs.align === 'distribute',
    simsunGapLineHeight,
  })
  inlineSegmentsCache.set(node, { key, result })
  return result
}

function wordJoinerWidget(): HTMLElement {
  const span = document.createElement('span')
  span.className = 'doc-kr-wj'
  span.textContent = '\u2060'
  return span
}

const SIDE_WRAP_RE = /^(?:square|tight|through)-(left|right)$/
const wrapGroupCache = new WeakMap<PmNode, Array<{ offset: number; style: string }> | null>()
/** side-wrapped run pictures sharing a block: one float per side carries the union (wrap-group.ts) */
function wrapGroupDecos(node: PmNode): Array<{ offset: number; style: string }> | null {
  let cached = wrapGroupCache.get(node)
  if (cached !== undefined) return cached
  const pics: WrapPicture[] = []
  const offsets: number[] = []
  node.forEach((child, offset) => {
    if (child.type.name !== 'docInlineImage') return
    const a = child.attrs
    const side = SIDE_WRAP_RE.exec(String(a.wrap ?? ''))?.[1] as 'left' | 'right' | undefined
    const w = Number(a.widthPx)
    const h = Number(a.heightPx)
    if (
      !side ||
      a.offsetXEmu == null ||
      a.relH === 'page' ||
      a.relV === 'page' ||
      a.relV === 'margin' ||
      a.lineCenterV ||
      a.rule ||
      !(w > 0) ||
      !(h > 0) ||
      quarterTurnInsetPx(w, h, a.rotDeg)
    ) {
      return
    }
    const d = (k: string, dflt: number): number => (a[k] != null ? Number(a[k]) / EMU_PER_PX : dflt)
    pics.push({
      side,
      x: Number(a.offsetXEmu) / EMU_PER_PX,
      y: a.offsetYEmu != null ? Number(a.offsetYEmu) / EMU_PER_PX : 0,
      w,
      h,
      dist: [
        d('wrapDistLeftEmu', side === 'right' ? 12 : 0),
        d('wrapDistRightEmu', side === 'left' ? 12 : 0),
        d('wrapDistTopEmu', 0),
        d('wrapDistBottomEmu', 0),
      ],
      turned: !!(a.rotDeg || a.flipH || a.flipV),
    })
    offsets.push(offset)
  })
  cached = null
  if (pics.length >= 2) {
    const out: Array<{ offset: number; style: string }> = []
    wrapGroupCss(pics).styles.forEach((style, i) => {
      if (style) out.push({ offset: offsets[i], style })
    })
    if (out.length) cached = out
  }
  wrapGroupCache.set(node, cached)
  return cached
}

/** blocks hosting a front/behind picture are its positioning origin (styles.css .doc-anchor-origin) */
const anchorOriginCache = new WeakMap<PmNode, boolean>()
function hostsAnchoredPicture(node: PmNode): boolean {
  let hosts = anchorOriginCache.get(node)
  if (hosts === undefined) {
    hosts = false
    node.descendants((child) => {
      if (
        child.type.name === 'docInlineImage' &&
        (child.attrs.wrap === 'front' || child.attrs.wrap === 'behind')
      ) {
        hosts = true
      }
      return !hosts
    })
    anchorOriginCache.set(node, hosts)
  }
  return hosts
}

/** paragraph styleId -> inherited EA face (text-layout/run-faces) */
type EaFamilyOf = FaceOf
/** paragraph styleId -> inherited ascii face (text-layout/run-faces) */
export type AsciiFamilyOf = FaceOf
export { asciiFamilyResolver, inheritedEaFamily }

function lineFactorDecos(doc: PmNode, eaOf: EaFamilyOf, asciiOf: AsciiFamilyOf): DecorationSet {
  const decos: Decoration[] = []
  doc.descendants((node, pos) => pushLineFactorDecos(node, pos, decos, eaOf, asciiOf))
  return DecorationSet.create(doc, decos)
}

/**
 * Only the touched top-level blocks recompute; every other block's
 * decorations ride the mapping. Decorations are a pure function of the block
 * node, so the result equals a full rebuild — without DecorationSet.create's
 * scan of every span for every top-level block, which made each edit or
 * streamed chunk cost (blocks × decorations) on long documents.
 */
function updateLineFactorDecos(
  old: DecorationSet,
  tr: Transaction,
  eaOf: EaFamilyOf,
  asciiOf: AsciiFamilyOf,
): DecorationSet {
  const { doc } = tr
  const touched = touchedTopLevelBlocks(tr)
  if (!touched) return lineFactorDecos(doc, eaOf, asciiOf)
  // streamed tail chunks: mapping the whole set walked every decoration per chunk
  let set = appendsAtEnd(tr) ? old : old.map(tr.mapping, doc)
  const decos: Decoration[] = []
  for (const offset of touched) {
    const node = doc.nodeAt(offset)
    if (!node) continue
    const end = offset + node.nodeSize
    // find() also returns neighbours that merely touch the boundary
    const stale = set.find(offset, end).filter((d) => d.from >= offset && d.to <= end)
    if (stale.length) set = set.remove(stale)
    if (pushLineFactorDecos(node, offset, decos, eaOf, asciiOf)) {
      node.descendants((child, pos) =>
        pushLineFactorDecos(child, offset + 1 + pos, decos, eaOf, asciiOf),
      )
    }
  }
  return decos.length ? set.add(doc, decos) : set
}

/** content offsets of the leading soft breaks that carry their own run size */
function leadingSizedBreaks(node: PmNode): number[] {
  const offsets: number[] = []
  for (let i = 0, off = 0; i < node.childCount; i++) {
    const child = node.child(i)
    if (child.type.name !== 'hardBreak' || child.attrs.pageBreak || child.attrs.colBreak) break
    if (child.marks.some((m) => m.type.name === 'docTextStyle' && m.attrs.sizeHalfPoints != null))
      offsets.push(off)
    off += child.nodeSize
  }
  return offsets
}

/** decorations of one node; returns whether to descend into its children */
function pushLineFactorDecos(
  node: PmNode,
  pos: number,
  decos: Decoration[],
  eaOf: EaFamilyOf,
  asciiOf: AsciiFamilyOf,
): boolean {
  if (!LINE_FACTOR_BLOCKS.has(node.type.name)) return true
  // Word sizes a line holding only a w:br by the break run; a block wrapper
  // keeps the paragraph strut (and shared enclosing marks) off that line
  for (const off of leadingSizedBreaks(node)) {
    decos.push(
      Decoration.inline(pos + 1 + off, pos + 2 + off, { nodeName: 'span', class: 'doc-br-line' }),
    )
  }
  // a class decoration instead of a stylesheet :has(): Blink's :has()
  // invalidation crashed the renderer (OOM) on long picture-heavy documents
  const group = wrapGroupDecos(node)
  if (hostsAnchoredPicture(node) || group) {
    decos.push(Decoration.node(pos, pos + node.nodeSize, { class: 'doc-anchor-origin' }))
  }
  for (const g of group ?? []) {
    decos.push(Decoration.node(pos + 1 + g.offset, pos + 1 + g.offset + 1, { style: g.style }))
  }
  const para = layoutParaOf(node)
  if (node.textContent && !isSpaceOnlyParagraph(para)) {
    let cached = lineFactorCache.get(node)
    if (cached === undefined) {
      const perLine = perLineFactors(node, para)
      const box = textParaLineBox(para, { factor: perLine?.strut })
      const style = box.styles.join(';')
      const cls = box.classes.length ? box.classes.join(' ') : undefined
      cached = { style, ...(cls ? { cls } : {}), ...(perLine ? { runs: perLine.runs } : {}) }
      lineFactorCache.set(node, cached)
    }
    decos.push(
      Decoration.node(pos, pos + node.nodeSize, {
        style: cached.style,
        ...(cached.cls ? { class: cached.cls } : {}),
      }),
    )
    if (cached.runs) {
      for (const r of cached.runs) {
        decos.push(
          Decoration.inline(pos + 1 + r.from, pos + 1 + r.to, {
            class: 'doc-run-lf',
            style: r.style,
          }),
        )
      }
    }
    const inline = paragraphInlineSegments(node, eaOf, asciiOf)
    for (const seg of inline.segments) {
      decos.push(
        Decoration.inline(pos + 1 + seg.from, pos + 1 + seg.to, {
          // inline-rules: allow
          ...(seg.cls ? { class: seg.cls } : {}),
          ...(seg.style ? { style: seg.style } : {}),
        }),
      )
    }
    for (const at of inline.joiners) {
      decos.push(Decoration.widget(pos + 1 + at, wordJoinerWidget, { side: 0, key: 'kr-wj' }))
    }
  }
  return false
}

export const LineFactorExtension = Extension.create({
  name: 'lineFactorLive',
  addProseMirrorPlugins() {
    const key = new PluginKey<TypographyState>('lineFactorLive')
    const editor = this.editor
    // one lookup per style per pass: the style table only changes with the document
    const getStorage = () => editor?.storage?.listNumbering as ListNumberingStorage | undefined
    const eaOf: EaFamilyOf = eaFamilyResolver(getStorage)
    const asciiOf = asciiFamilyResolver(getStorage)
    return [
      blockLocalTypography(
        key,
        (doc) => lineFactorDecos(doc, eaOf, asciiOf),
        (tr, old) =>
          // Inserting pad widgets next to an active IME composition aborts it.
          // Keep the old set mapped and refresh on compositionend.
          editor?.view?.composing
            ? old.map(tr.mapping, tr.doc)
            : updateLineFactorDecos(old, tr, eaOf, asciiOf),
        (tr) => tr.getMeta(key) === true,
        {
          compositionend: (view) => {
            window.setTimeout(() => {
              if (!view.isDestroyed) view.dispatch(view.state.tr.setMeta(key, true))
            })
            return false
          },
        },
      ),
    ]
  },
})

function firstRunFontAscii(node: PmNode): string | null {
  let font: string | null = null
  node.descendants((child) => {
    if (font !== null) return false
    if (child.isText) {
      const mark = child.marks.find((m) => m.type.name === 'docTextStyle')
      font = ((mark?.attrs.fontAscii ?? mark?.attrs.font) as string | null) ?? null
      return false
    }
    return true
  })
  return font
}

function firstRunSizeHalfPoints(node: PmNode): number | null {
  let sz: number | null = null
  node.descendants((child) => {
    if (sz !== null) return false
    if (child.isText) {
      const mark = child.marks.find((m) => m.type.name === 'docTextStyle')
      sz = markSizeHalfPoints(mark?.attrs)
      return false
    }
    return true
  })
  return sz
}

/** the font the ::before marker actually inherits: the item's [data-style] rule,
 *  else the .doc-page baseline (Normal / docDefaults) — same chain as doc-style-css */
function defaultParagraphDisplay(storage: ListNumberingStorage): StyleDisplay | undefined {
  for (const info of storage.styles?.values() ?? []) {
    if (info.isDefault && info.type === 'paragraph' && info.display) return info.display
  }
  return undefined
}

function markerParagraphFont(
  styleId: unknown,
  storage: ListNumberingStorage,
): { family: string; sizeHalf: number; bold: boolean } {
  const style = typeof styleId === 'string' ? storage.styles?.get(styleId)?.display : undefined
  const normal = defaultParagraphDisplay(storage)
  const dd = storage.docDefaults
  return {
    // Latin slots through the whole chain first: markers are Latin/digit text,
    // and a style naming only an East Asian face (`font`) keeps the inherited
    // Latin face for them (Word probe 2026-10-29: Symbol bullets under a
    // Normal with eastAsia DengXian lift Calibri lines like under plain Normal)
    family:
      style?.fontAscii ??
      normal?.fontAscii ??
      dd?.asciiFont ??
      style?.font ??
      normal?.font ??
      dd?.eastAsiaFont ??
      'Calibri',
    sizeHalf: style?.sizeHalfPoints ?? normal?.sizeHalfPoints ?? dd?.sizeHalfPoints ?? 20,
    bold: style?.bold ?? normal?.bold ?? dd?.bold ?? false,
  }
}

let markerMeasureCtx: CanvasRenderingContext2D | null | undefined
/** marker advance in twips via canvas metrics; null in DOM-less test envs */
function measureMarkerTwips(
  text: string,
  family: string,
  sizePt: number,
  bold: boolean,
): number | null {
  if (markerMeasureCtx === undefined) {
    try {
      markerMeasureCtx = document.createElement('canvas').getContext('2d')
    } catch {
      markerMeasureCtx = null
    }
  }
  if (!markerMeasureCtx) return null
  const weight = bold ? '600 ' : ''
  markerMeasureCtx.font = `${weight}${(sizePt * 4) / 3}px "${family.replaceAll('"', '')}", Calibri, sans-serif`
  const w = markerMeasureCtx.measureText(text).width
  return Number.isFinite(w) && w > 0 ? Math.round(w * 15) : null
}

const MARKER_NATURAL_LINE_HEIGHT =
  '--li-marker-lh:calc(var(--doc-line-factor,1.2) * 1em * var(--doc-line-mult,1))'

/** a symbol-font bullet with no glyph on this platform: pin a Latin face (a CJK fallback
 *  draws a small centered dot), or swap in the size-adjusted alias glyph */
function substituteMarker(text: string): { text: string; styles: string[] } {
  const sub = substituteBullet(text)
  return sub
    ? { text: sub.glyph, styles: [`--li-marker-font:'${sub.face}'`] }
    : { text, styles: [`--li-marker-font:Arial,'Helvetica Neue',sans-serif`] }
}

/** Word clips cell content at the cell's text area: a marker whose box ends before it
 *  (hanging deeper than the start indent) is never seen; ~0.5em stands in for the glyph advance.
 *  Centered / end-aligned lines shift the marker back inside, so only start-aligned items apply. */
function markerClippedByCell(
  doc: PmNode,
  pos: number,
  attrs: Record<string, unknown>,
  level: NumberingLevel,
  szHalfPoints: number,
  storage: ListNumberingStorage,
): boolean {
  const align = attrs.align as string | null | undefined
  const startSide = attrs.bidi || attrs.bidiInferred ? 'right' : 'left'
  if (align && align !== startSide && align !== 'justify' && align !== 'distribute') return false
  const $pos = doc.resolve(pos)
  let inCell = false
  for (let d = $pos.depth; d > 0 && !inCell; d--) {
    const name = $pos.node(d).type.name
    inCell = name === 'docTableCell' || name === 'docTableHeader'
  }
  if (!inCell) return false
  const left =
    attrs.indentLeft != null
      ? Number(attrs.indentLeft)
      : (level.indentLeft ?? 792 + 432 * Number(attrs.ilvl || 0))
  const firstLine = specialIndentTw(attrs, level, storage) ?? -360
  return left + firstLine + szHalfPoints * 5 <= 0
}

/**
 * Word merges w:ind per attribute: the paragraph's own firstLine/hanging (an
 * explicit firstLine="0" included) replaces the level's, and a level w:ind that
 * declares neither leaves the style chain's firstLine/hanging in force (probe
 * 2026-10-20: level `left=0` under Normal `firstLine=700` keeps the number at
 * the 35pt first-line position; a style hanging survives a level `left=720`).
 * null = the level carries no indent at all and the CSS default hang applies.
 */
function specialIndentTw(
  attrs: Record<string, unknown>,
  level: NumberingLevel,
  storage: ListNumberingStorage,
): number | null {
  const display =
    typeof attrs.styleId === 'string'
      ? storage.styles?.get(attrs.styleId)?.display
      : defaultParagraphDisplay(storage)
  return listFirstLineTw(
    attrs.indentFirstLine != null ? Number(attrs.indentFirstLine) : null,
    level,
    display?.indentFirstLineTwips,
  )
}

/** the per-attribute w:ind merge above as a pure function (own direct firstLine/hanging,
 *  else the level's, else the style chain's once the level declares any w:ind) */
export function listFirstLineTw(
  ownFirstLine: number | null,
  level: Pick<NumberingLevel, 'hanging' | 'firstLine' | 'indentLeft'>,
  styleFirstLine: number | undefined,
): number | null {
  if (ownFirstLine != null) return ownFirstLine
  if (level.hanging) return -level.hanging
  if (level.firstLine !== undefined) return level.firstLine
  if (level.indentLeft === undefined) return null
  return styleFirstLine || 0
}

function cssString(text: string): string {
  return `"${text.replace(/["\\]/g, '\\$&')}"`
}

/** custom tab stop positions (twips) the marker tab can land on: style chain + direct,
 *  direct w:val="clear" removing the style's stop at that position */
function paragraphTabStops(
  attrs: Record<string, unknown>,
  storage: ListNumberingStorage,
): number[] {
  const styleStops =
    typeof attrs.styleId === 'string'
      ? (storage.styles?.get(attrs.styleId)?.display?.tabStops ?? [])
      : []
  let direct: TabStop[] = []
  if (typeof attrs.tabStops === 'string') {
    try {
      const parsed: unknown = JSON.parse(attrs.tabStops)
      if (Array.isArray(parsed)) direct = parsed as TabStop[]
    } catch {
      /* malformed attr: no direct stops */
    }
  }
  const cleared = new Set(direct.filter((t) => t.val === 'clear').map((t) => t.pos))
  return [...styleStops.filter((t) => !cleared.has(t.pos)), ...direct]
    .filter((t) => t.val !== 'clear' && t.val !== 'bar' && !t.rel)
    .map((t) => t.pos)
}

/** the stray line's list geometry in docListItem attr shape (its w:ind is the anchor paragraph's) */
/** the paragraph's direct w:lineRule, else its style's (strays carry no direct spacing) */
function effectiveLineRule(
  nodeAttrs: Record<string, unknown>,
  storage: ListNumberingStorage,
): string | undefined {
  if (nodeAttrs.lineRule != null || nodeAttrs.lineRawTwips != null) {
    return (nodeAttrs.lineRule as string | null) ?? 'auto'
  }
  return storage.styles?.get(String(nodeAttrs.styleId ?? ''))?.display?.lineRule
}

function strayGeometryAttrs(node: PmNode): Record<string, unknown> {
  const ind = node.attrs.strayIndent as StrayIndent | null
  return {
    indentLeft: ind?.leftTwips ?? null,
    indentRight: ind?.rightTwips ?? null,
    indentFirstLine: ind?.firstLineTwips ?? null,
    styleId: node.attrs.strayStyleId,
    ilvl: (node.attrs.strayList as ListItemRef).ilvl,
  }
}

/** the anchor paragraph's own empty line, laid out like any paragraph; the
 *  picture block ahead of it already carries the paragraph's page break */
/** spacing / line-rule declarations of an anchor line spec for the stray line
 *  (indent and alignment come from the stray's own attrs; fonts from its runs) */
const STRAY_LINE_PROPS = new Set([
  'margin-top',
  'margin-bottom',
  'line-height',
  '--doc-lh-cap',
  '--doc-line-mult',
  '--doc-line-factor',
  '--doc-grid-pitch',
  'font-size',
])
const STRAY_LINE_CLASSES = new Set(['doc-lh-fixed', 'doc-nosnap', 'sp-auto-b', 'sp-auto-a'])

function strayLineCss(spec: DomSpec, strayAttrs: Record<string, string>): string {
  const attrs = spec[1] as Record<string, string>
  for (const cls of (attrs.class ?? '').split(' ')) {
    if (STRAY_LINE_CLASSES.has(cls)) strayAttrs.class += ` ${cls}`
  }
  return (attrs.style ?? '')
    .split(';')
    .filter((decl) => STRAY_LINE_PROPS.has(decl.slice(0, decl.indexOf(':')).trim()))
    .join(';')
}

/** Word sizes the stray line by the faces on it: a run face with a taller line
 *  box than the document strut lifts its line (the editor's doc-run-lf
 *  decorations do the same for editable paragraphs) */
function strayRunSpecs(run: Run): DomSpec[] {
  const specs = runSpanSpecs(run)
  const family = run.fontAscii ?? run.font
  if (!family || !run.text || specs[0]?.[0] !== 'span') return specs
  const factor = isEaLayoutFace(family)
    ? (cjkDeclaredLineFactor(family) ?? lineHeightFactor(family))
    : lineHeightFactor(family)
  const [tag, a, ...rest] = specs[0] as [string, Record<string, string>, ...unknown[]]
  const lifted: DomSpec = [
    tag,
    {
      ...a,
      class: a.class ? `${a.class} doc-run-lf` : 'doc-run-lf',
      style: `${a.style ? `${a.style};` : ''}--doc-line-factor:${factor}`,
    },
    ...(rest as DomSpec[]),
  ]
  return [lifted, ...specs.slice(1)]
}

/** Chromium expands a tab to the next multiple of tab-size from the content
 *  edge, so the first custom stop past the indent sizes that grid: exact for the
 *  one-stop operator rows PDF converters emit, a plain grid beyond it */
function strayTabCss(line: Record<string, unknown>, ind: StrayIndent | null): string {
  let stops: TabStop[] = []
  if (typeof line.tabStops === 'string') {
    try {
      const parsed: unknown = JSON.parse(line.tabStops)
      if (Array.isArray(parsed)) stops = parsed as TabStop[]
    } catch {
      /* malformed attr: default grid */
    }
  }
  const left = ind?.leftTwips ?? (typeof line.indentLeft === 'number' ? line.indentLeft : 0)
  const next = stops
    .filter((s) => s.val !== 'clear' && s.val !== 'bar' && !s.rel && s.pos > left)
    .map((s) => s.pos)
    .sort((a, b) => a - b)[0]
  return `white-space:pre-wrap;tab-size:${((next ?? left + 720) - left) / 20}pt`
}

export function anchorLineSpec(line: Record<string, unknown>): DomSpec {
  const attrs = blockAttrs({
    attrs: { ...line, docxIndex: null, pageBreakBefore: false },
    textContent: '',
  })
  delete attrs['data-para']
  attrs.class = `${attrs.class ? `${attrs.class} ` : ''}doc-anchor-line`
  // w:br w:clear: the paragraph's line resumes below the floats on that side
  if (line.clear) {
    const clear = line.clear === 'all' ? 'both' : String(line.clear)
    attrs.style = `${attrs.style ? `${attrs.style};` : ''}clear:${clear}`
  }
  return ['p', attrs, ['br']]
}

const pictureAnchorWidgetPositions = new WeakMap<Element, () => number | undefined>()

export function floatingPictureAnchorLine(node: PmNode): Record<string, unknown> | null {
  return node.type.name === 'docProtected' &&
    !node.attrs.invisibleMarker &&
    /-(?:left|right)$/.test(String(node.attrs.imageWrap ?? ''))
    ? (node.attrs.anchorLine as Record<string, unknown> | null)
    : null
}

/**
 * Word keeps the anchor paragraph's own (empty) line beside a side-wrapped
 * picture. The image block is the CSS float itself, so the line is a
 * display-only block widget right after it (never serialized).
 */
export const AnchorLineExtension = Extension.create({
  name: 'anchorLine',
  addProseMirrorPlugins() {
    const build = (doc: PmNode): DecorationSet => {
      const decos: Decoration[] = []
      doc.descendants((node, pos) => {
        if (node.type.name !== 'docProtected') return true
        const line = floatingPictureAnchorLine(node)
        if (line) {
          decos.push(
            Decoration.widget(
              pos + node.nodeSize,
              (view, getPos) => {
                const { dom } = DOMSerializer.renderSpec(
                  view.dom.ownerDocument,
                  anchorLineSpec(line) as never,
                )
                if (dom instanceof Element) pictureAnchorWidgetPositions.set(dom, getPos)
                return dom
              },
              { side: -1, key: `anchor-line-${String(node.attrs.docxIndex)}` },
            ),
          )
        }
        return false
      })
      return DecorationSet.create(doc, decos)
    }
    return [
      new Plugin({
        state: {
          init: (_, state) => build(state.doc),
          apply: (tr, old) => {
            if (!tr.docChanged) return old
            // a local edit outside every anchored textbox block keeps the widgets
            const touched = localEditBlocks(tr)
            if (!touched) return build(tr.doc)
            const mapped = old.map(tr.mapping, tr.doc)
            // anchored textbox blocks also live inside table cells
            return touchedNeedsRecompute(tr, touched, mapped, (node) =>
              containsNode(node, (n) => n.type.name === 'docProtected'),
            )
              ? build(tr.doc)
              : mapped
          },
        },
        props: {
          decorations(state) {
            return this.getState(state)
          },
        },
      }),
    ]
  },
})

/** rule overlay span: a zero-height wps line Word draws at its column/paragraph offset */
export function ruleOverlaySpec(rule: RuleOverlay): DomSpec {
  // the paragraph box starts below a margin space-before, inside a padding one
  const top = rule.yPx - (spaceBeforeProp() === 'margin-top' ? rule.spaceBeforePx : 0)
  // document stroke color/size, not chrome
  let style = `left:${rule.xPx}px;top:${Math.round(top * 100) / 100}px;width:${rule.widthPx}px;`
  if (rule.thicknessPx) style += `height:${rule.thicknessPx}px;`
  if (rule.colorHex) style += `background:#${rule.colorHex};`
  return ['span', { class: 'doc-rule-overlay', style }]
}

/** anchored fill-in lines over text paragraphs: Word keeps the text editable and
 *  paints the shape at its offset, so the line is a widget, not part of the content */
export const RuleOverlayExtension = Extension.create({
  name: 'ruleOverlay',
  addProseMirrorPlugins() {
    const hasRules = (n: PmNode) =>
      n.type.name === 'docParagraph' && Array.isArray(n.attrs.ruleOverlays)
    const build = (doc: PmNode): DecorationSet => {
      const decos: Decoration[] = []
      doc.descendants((node, pos) => {
        if (!hasRules(node)) return node.type.name !== 'docParagraph'
        decos.push(Decoration.node(pos, pos + node.nodeSize, { class: 'doc-p-ruled' }))
        ;(node.attrs.ruleOverlays as RuleOverlay[]).forEach((rule, i) => {
          decos.push(
            Decoration.widget(
              pos + 1,
              () => DOMSerializer.renderSpec(document, ruleOverlaySpec(rule) as never).dom,
              { side: -1, key: `rule-overlay-${pos}-${i}` },
            ),
          )
        })
        return false
      })
      return DecorationSet.create(doc, decos)
    }
    return [
      new Plugin({
        state: {
          init: (_, state) => build(state.doc),
          apply: (tr, old) => {
            if (!tr.docChanged) return old
            const touched = localEditBlocks(tr)
            if (!touched) return build(tr.doc)
            const mapped = old.map(tr.mapping, tr.doc)
            return touchedNeedsRecompute(tr, touched, mapped, (node) =>
              containsNode(node, hasRules),
            )
              ? build(tr.doc)
              : mapped
          },
        },
        props: {
          decorations(state) {
            return this.getState(state)
          },
        },
      }),
    ]
  },
})

interface CachedMarkers {
  defs: Map<string, NumberingDef>
  decos: DecorationSet | null
}

export const listNumberingKey = new PluginKey<CachedMarkers>('listNumbering')

export const ListNumberingExtension = Extension.create<object, ListNumberingStorage>({
  name: 'listNumbering',
  addStorage() {
    return { defs: new Map<string, NumberingDef>() }
  },
  addProseMirrorPlugins() {
    const storage = this.storage
    const compute = (doc: PmNode): DecorationSet | null => {
      if (storage.defs.size === 0) return null
      const refs: ListItemRef[] = []
      const nodes: Array<{ pos: number; node: PmNode }> = []
      doc.descendants((node, pos) => {
        if (node.type.name === 'docListItem') {
          const deleted =
            !!node.attrs.paraMarkDel ||
            (node.attrs.blockRevision as { kind?: string } | null)?.kind === 'del'
          refs.push({
            numId: (node.attrs.numId as string | null) ?? null,
            ilvl: Number(node.attrs.ilvl) || 0,
            ...(deleted ? { deleted: true } : {}),
          })
          nodes.push({ pos, node })
          return false
        }
        // numbered anchor paragraph of a textbox block: Word keeps it in the
        // sequence, and its stray line shows the marker
        const strayList =
          node.type.name === 'docProtected' ? (node.attrs.strayList as ListItemRef | null) : null
        if (strayList) {
          refs.push({ numId: strayList.numId, ilvl: strayList.ilvl })
          nodes.push({ pos, node })
          return false
        }
        return true
      })
      if (refs.length === 0) return null
      const markers = computeListMarkerInfos(refs, storage.defs)
      const decos: Decoration[] = []
      markers.forEach((marker, i) => {
        if (marker === null) return
        const styles: string[] = []
        let text = marker.text
        // drawn glyph when it differs from the measured one
        let shown: string | null = null
        if (marker.symbolFont && marker.symbolChar) {
          if (symbolFontCovers(marker.symbolFont, marker.symbolChar)) {
            text = marker.symbolChar
            styles.push(`--li-marker-font:"${marker.symbolFont}"`)
          } else {
            const sub = substituteMarker(text)
            shown = sub.text
            styles.push(...sub.styles)
          }
        }
        // a protected node's decoration lands on the wrapper, out of attr()'s reach for
        // the inner stray line: the marker travels as an inherited custom property
        const stray = nodes[i].node.type.name === 'docProtected'
        const attrs: Record<string, string> = stray
          ? { 'data-stray-marker': '' }
          : { 'data-marker': shown ?? text }
        if (stray) styles.push(`--li-marker:${cssString(shown ?? text)}`)
        if (marker.picBulletSrc) {
          attrs['data-marker-pic'] = ''
          styles.push(`--li-marker-pic:url("${marker.picBulletSrc}")`)
        }
        // geometry fallback: when the paragraph has no w:ind of its own, use the numbering.xml level's indent;
        // marker font size comes from the level's rPr, else from the paragraph mark, else the
        // paragraph style (Word draws the number with the mark's run properties, never the first
        // text run's, whose size the paragraph strut inherits here)
        const def = refs[i].numId !== null ? storage.defs.get(refs[i].numId as string) : undefined
        const level = def?.levels[Math.max(0, refs[i].ilvl)]
        if (level) {
          const nodeAttrs = stray ? strayGeometryAttrs(nodes[i].node) : nodes[i].node.attrs
          // an explicit w:ind left (0 included) beats the numbering level's indent
          const leftTw =
            nodeAttrs.indentLeft != null ? Number(nodeAttrs.indentLeft) : (level.indentLeft ?? 0)
          if (nodeAttrs.indentLeft == null && level.indentLeft !== undefined) {
            styles.push(`--li-left:${level.indentLeft / 20}pt`)
          }
          if (nodeAttrs.indentRight == null && level.indentRight !== undefined) {
            styles.push(`margin-inline-end:${level.indentRight / 20}pt`)
          }
          const ownFirst =
            nodeAttrs.indentFirstLine == null ? null : Number(nodeAttrs.indentFirstLine)
          const firstTw = specialIndentTw(nodeAttrs, level, storage)
          const runSizeHalf =
            (stray
              ? (nodes[i].node.attrs.strayRuns as Run[] | null)?.[0]?.sizeHalfPoints
              : firstRunSizeHalfPoints(nodes[i].node)) ?? undefined
          const para = markerParagraphFont(nodeAttrs.styleId, storage)
          const markSizeHalf = stray
            ? runSizeHalf
            : ((nodes[i].node.attrs.markSize as number | null) ?? undefined)
          const szHalf = level.szHalfPoints ?? markSizeHalf ?? para.sizeHalf
          if (szHalf) styles.push(`--li-marker-size:${szHalf / 2}pt`)
          // a text-font marker draws in the level's face, else the paragraph mark's; a
          // glyph that face lacks falls back to Segoe UI Symbol, whose ascent lifts the line
          const markerFace = marker.symbolFont ? null : (marker.font ?? para.family)
          const fallbackFace =
            markerFace && !marker.picBulletSrc ? markerFallbackFace(text, markerFace) : null
          const liftFace =
            marker.symbolFont ??
            fallbackFace ??
            (markerFace &&
            (SEGOE_UI_SYMBOL_RE.test(markerFace.trim().toLowerCase()) ||
              (marker.font && markerFaceLifts(marker.font)))
              ? markerFace
              : null)
          const exact = effectiveLineRule(nodeAttrs, storage) === 'exact'
          if (fallbackFace) {
            styles.push(`--li-marker-font:'Segoe UI Symbol GO',${cssFontFamily(markerFace!)}`)
          } else if (marker.font) {
            // its own face without letting that face's leading stretch the line
            // (an oversized w:sz below overrides the 0); an exact rule never lifts
            styles.push(`--li-marker-font:${cssString(marker.font)}`)
            if (!liftFace || exact) styles.push('--li-marker-lh:0')
          }
          const lifted = liftFace && !exact
          const textHalf = runSizeHalf ?? para.sizeHalf
          const extraPt =
            szHalf && !fallbackFace && !exact
              ? oversizedMarkerExtraPt(markerFace ?? para.family, szHalf / 2, textHalf / 2)
              : null
          if (lifted) {
            // Word's line is the tallest ascent plus the tallest descent on it:
            // a Symbol bullet's ascent tops every Latin text face, so the box
            // (bottom-aligned, the glyph stays on the baseline) sets that height
            const textPt = (runSizeHalf ?? para.sizeHalf) / 2
            const linePt = symbolBulletLinePt(
              liftFace,
              (szHalf ?? para.sizeHalf) / 2,
              (stray ? null : firstRunFontAscii(nodes[i].node)) ?? para.family,
              textPt,
            )
            if (linePt) {
              // the line multiple adds (m - 1) x the text face's single line
              // on top of the lifted box; it does not scale the lift (Word)
              styles.push(
                `--li-marker-lh:calc(${linePt}pt + (var(--doc-line-mult,1) - 1) * var(--doc-line-factor,1.2) * ${textPt}pt)`,
                '--li-marker-va:bottom',
              )
            } else {
              // the text face is as tall: the marker's own (substitute) face
              // must not grow the line either
              styles.push('--li-marker-lh:0')
            }
          } else if (extraPt) {
            // a level or mark w:sz above the text size grows the first line by the marker's
            // extra ascent only, outside the line multiple (Word); the box stays on the
            // baseline so the growth splits around it but totals the Word value
            styles.push(
              `--li-marker-lh:calc(var(--doc-line-factor,1.2) * ${textHalf / 2}pt * var(--doc-line-mult,1) + ${extraPt}pt)`,
            )
          }
          if (level.color) {
            styles.push(
              `--li-marker-color:#${level.color}`,
              `--dk-li-mc:${darkPageColor(level.color)}`,
            )
          }
          if (level.bold) styles.push('--li-marker-weight:bold')
          if (level.italic) styles.push('--li-marker-style:italic')
          if (level.suff === 'space' || level.suff === 'nothing') attrs['data-suff'] = level.suff
          if (markerClippedByCell(doc, nodes[i].pos, nodeAttrs, level, szHalf ?? 20, storage))
            attrs['data-marker-clip'] = ''

          // Word's default tab after the marker: a marker that escapes the hanging
          // area (or one with no hanging area at all) pushes first-line text to
          // the next tab stop, not right up against the marker
          const tabSuff = level.suff === undefined || level.suff === 'tab'
          let widthTw: number | null = null
          if (
            text &&
            firstTw != null &&
            (level.lvlJc !== undefined ||
              (tabSuff && (firstTw >= 0 || leftTw > 0 || storage.indentNotTabStop)))
          ) {
            // no level/run size -> the marker renders at the li's 1em; family
            // inherits from the li unless the level declares a text font
            widthTw = measureMarkerTwips(
              text,
              marker.font ?? para.family,
              (szHalf ?? para.sizeHalf) / 2,
              para.bold,
            )
          }
          // lvlJc right/center: the marker's end/middle sits at the marker position,
          // so its box starts earlier by the glyph width (or half of it)
          const shift =
            widthTw === null || !level.lvlJc
              ? 0
              : level.lvlJc === 'right'
                ? widthTw
                : Math.round(widthTw / 2)
          if (firstTw != null && firstTw < 0 && (ownFirst == null || shift > 0)) {
            styles.push(`--li-hang:${(-firstTw + shift) / 20}pt`)
          }
          // no hanging area: the marker sits at the first-line position instead of
          // hanging the CSS default before it; its tab then runs to the next stop
          if (firstTw != null && firstTw >= 0) {
            styles.push(`--li-hang:${shift / 20}pt`)
            if (ownFirst == null && firstTw > 0) styles.push(`text-indent:${firstTw / 20}pt`)
          }
          if (tabSuff && widthTw !== null && firstTw != null) {
            const boxStart = leftTw + firstTw - shift
            const stops = paragraphTabStops(nodeAttrs, storage)
            if (level.tabStop !== undefined) stops.push(level.tabStop)
            const defaultTab = storage.defaultTabTwips ?? 720
            // without a hanging area nothing can "fit": the tab always runs to a stop.
            // w:doNotUseIndentAsNumberingTabStop (Word probe 2026-11-03): custom stops
            // replace the hanging stop outright; without any, the default grid and the
            // hanging indent both stop the tab, whichever comes first
            const hangStop = firstTw < 0 && (!storage.indentNotTabStop || stops.length === 0)
            let adv = markerTabAdvance(
              boxStart,
              widthTw,
              hangStop ? leftTw : boxStart,
              defaultTab,
              stops,
            )
            if (adv === null && hangStop && storage.indentNotTabStop && defaultTab > 0) {
              const next = (Math.floor((boxStart + widthTw) / defaultTab) + 1) * defaultTab
              if (next < leftTw) adv = next - boxStart
            }
            if (adv !== null) styles.push(`--li-tab:${adv / 20}pt`)
          }
        }
        if (styles.length > 0) attrs.style = styles.join(';')
        decos.push(Decoration.node(nodes[i].pos, nodes[i].pos + nodes[i].node.nodeSize, attrs))
      })
      return DecorationSet.create(doc, decos)
    }

    return [
      new Plugin<CachedMarkers>({
        key: listNumberingKey,
        state: {
          init: (_config, state) => ({ defs: storage.defs, decos: compute(state.doc) }),
          apply(tr, old) {
            // defs is replaced (never mutated) on open/reparse and marker overlay
            if (old.defs !== storage.defs) return { defs: storage.defs, decos: compute(tr.doc) }
            if (!tr.docChanged) return old
            // markers depend on the sequence of list items: a local edit that
            // touches no list item (and adds/removes no block) cannot move one
            const touched = localEditBlocks(tr)
            if (touched && old.decos) {
              const mapped = old.decos.map(tr.mapping, tr.doc)
              // list items inside a touched table count too (a cell can hold a list)
              const isListNode = (n: PmNode) =>
                n.type.name === 'docListItem' ||
                (n.type.name === 'docProtected' && !!n.attrs.strayList)
              const hasList = (node: PmNode) => containsNode(node, isListNode)
              if (!touchedNeedsRecompute(tr, touched, mapped, hasList))
                return { defs: old.defs, decos: mapped }
            }
            return { defs: storage.defs, decos: compute(tr.doc) }
          },
        },
        props: {
          decorations(state) {
            return listNumberingKey.getState(state)?.decos ?? null
          },
        },
      }),
    ]
  },
})

const tableCellAttrs = directlyRenderedAttributes({
  sourceCell: { default: null, rendered: false },
  sourceProperties: { default: null, rendered: false },
  vAlign: { default: null as string | null },
  borders: { default: null as Record<string, unknown> | null },
  rawTcPr: { default: null as string | null },
  /** tcPr w:cellIns/w:cellDel cell revision ({kind, author, ...} | null) */
  cellRevision: { default: null as Record<string, string> | null },
  /** tracked cell-property change (tcPr w:tcPrChange); null = accepted, resolved:'reject' = rejected */
  tcPrChange: { default: null as Record<string, string> | null },
  /** tracked vertical-merge revision (tcPr w:cellMerge) */
  cellMerge: { default: null as Record<string, string> | null },
  cellMar: { default: null as Record<string, number> | null },
  /** display-only: drawn px of the collapsed left/right lines incl. a neighbour's (convert.ts) */
  collapsedBw: { default: null as Record<string, number> | null },
  textDirection: { default: null as string | null },
  /** w:noWrap (tri-state: null = as parsed) */
  noWrap: { default: null as boolean | null },
  /** textDirection / cellMar / noWrap were edited: save writes them from the attrs */
  tcPrEdited: { default: false },
  /** w:hideMark (display-only; the bytes round-trip through rawTcPr) */
  hideMark: { default: false },
  /** inner clip-box height (twips) when the row is hRule="exact" (computed in convert.ts) */
  clipHeightTwips: { default: null as number | null },
  /** display placeholder for the row's w:gridBefore/w:gridAfter columns (borderless, not saved as w:tc) */
  gridGap: { default: false },
  /** inert grid space standing in for a merged-away cell no rowspan covers;
   *  its real cell is rebuilt from the table's continuationCells record */
  mergeGap: { default: false },
  colspan: { default: 1 },
  rowspan: { default: 1 },
  colwidth: { default: null as number[] | null },
  fill: { default: null as string | null },
  color: { default: null as string | null },
  bold: { default: false },
  align: { default: null as string | null },
})

export function borderWidthPx(b: BorderLine): number {
  return borderDrawnPx(b)
}

/** true drawn thickness (border-metrics.ts) minus the whole px we draw. Word lays rows out
 *  with the true width (probe 2026-09-04: 0.5pt adds 0.667px per row, 1pt 1.333px);
 *  the td::before spacer in styles.css gives this back to the row height */
export function borderSnapDeltaPx(b: BorderLine): number {
  return borderTruePx(b) - borderDrawnPx(b)
}

export const bdDeltaCss = (side: 'top' | 'bottom', b: BorderLine): string =>
  `--cell-bd-${side === 'top' ? 't' : 'b'}:${borderSnapDeltaPx(b).toFixed(3)}px`

/** Word advances a declared-height row by trHeight PLUS the true gridline width
 *  (CSS collapsed borders fit inside the tr height): the table emits --doc-row-eat
 *  from insideH, rows with explicit tcBorders resolve their own gridline (sas 035/048) */
export function tableRowEatCss(borders: TableBordersAttr | null, cellSpacing: boolean): string[] {
  // spaced cells never collapse a gridline into the row height
  if (cellSpacing) return ['--doc-row-grid:0']
  const insideH = borders?.insideH
  if (!insideH || insideH.style === 'none' || insideH.style === 'nil') return []
  return [`--doc-row-eat:${borderTruePx(insideH).toFixed(2)}px`]
}

export type CellMarTwips = { top?: number; bottom?: number } | null | undefined

/** An atLeast w:trHeight floors the cell CONTENT; the vertical cell margins sit on
 *  top of it (Word probe 2026-09-23, Calibri 11 single-line row, trHeight 440 with
 *  tcMar 0/100/200 twips -> 23.04/33.12/42.96pt). CSS `height` on a tr includes the
 *  cell padding, so the declared height has to carry the margins itself. Cells with
 *  no w:tcMar fall back to the table's --doc-cell-pad-*. hRule=exact rows advance by
 *  the declared height plus the BOTTOM margin only: the top margin sits inside the
 *  declared height and the gridline never adds (probe 2026-10-22, trHeight 440 with
 *  tcMar top/bottom 100/0 -> 22.0pt, 0/100 -> 27.0, 200/100 -> 27.0; borders sz 4/8/24
 *  all 74.0 for trHeight 1480). */
function rowPadExpr(cellMars: CellMarTwips[]): string {
  return `${rowPadSideExpr(cellMars, 'top')} + ${rowPadSideExpr(cellMars, 'bottom')}`
}

/** Word pads every cell of a row with the row's LARGEST top and largest bottom
 *  cell margin (probe 2026-10-13: a 2-line cell with tcMar 100 next to a 1-line
 *  cell with tcMar 240 makes a 43.92pt row = 24 + 19.5 + border, the 2-line
 *  text starting 12pt under the rule; 240/100 split gives 12 + 5). Cells without
 *  a w:tcMar side count with the table default. */
export function rowPadSideExpr(cellMars: CellMarTwips[], side: 'top' | 'bottom'): string {
  const fallback = `var(--doc-cell-pad-${side === 'top' ? 't' : 'b'},0px)`
  let explicit = -1
  let inherits = cellMars.length === 0
  for (const m of cellMars) {
    const v = m?.[side]
    if (v === undefined) inherits = true
    else explicit = Math.max(explicit, v)
  }
  if (explicit < 0) return fallback
  const px = `${(explicit / 15).toFixed(2)}px`
  return inherits ? `max(${px}, ${fallback})` : px
}

/** `--doc-row-pad-t/b` on a tr: the row-wide vertical cell padding (see rowPadSideExpr);
 *  absent when no cell declares the side, so the table default applies directly */
export function rowPadVarsCss(cellMars: CellMarTwips[]): string[] {
  const out: string[] = []
  for (const side of ['top', 'bottom'] as const) {
    if (!cellMars.some((m) => m?.[side] !== undefined)) continue
    out.push(`--doc-row-pad-${side === 'top' ? 't' : 'b'}:${rowPadSideExpr(cellMars, side)}`)
  }
  return out
}

/** cells: gridBefore/gridAfter placeholders must be filtered out by the caller */
export function rowHeightCss(
  heightTwips: number,
  cellBorders: Array<{ top?: BorderLine; bottom?: BorderLine } | null | undefined>,
  cellMars: CellMarTwips[] = [],
  heightRule: 'atLeast' | 'exact' | null = null,
): string {
  // exact: the gridline fits inside the declared height (Word probe 2026-10-22), so
  // no --doc-row-eat; sub-px precision matters, a 0.1px bias stacks over 12 rows a page
  if (heightRule === 'exact') {
    return `height:calc(${cellPadPx(heightTwips)} + ${rowPadSideExpr(cellMars, 'bottom')})`
  }
  let explicit = 0
  let inherits = false
  for (const b of cellBorders) {
    if (!b?.top || !b?.bottom) inherits = true
    explicit = Math.max(explicit, borderTruePx(b?.top), borderTruePx(b?.bottom))
  }
  const fixed = `${((heightTwips / 1440) * 96).toFixed(1)}px + ${rowPadExpr(cellMars)}`
  if (explicit > 0) {
    const line = inherits
      ? `max(${explicit.toFixed(2)}px, var(--doc-row-eat,0px))`
      : `${explicit.toFixed(2)}px`
    return `height:calc(${fixed} + ${line} * var(--doc-row-grid,1))`
  }
  if (inherits) return `height:calc(${fixed} + var(--doc-row-eat,0px))`
  return `height:calc(${fixed})`
}

function tableCellHtml(node: PmNode): Record<string, string> {
  const attrs: Record<string, string> = {}
  // gap placeholders never save back as w:tc, so typed text would vanish — keep
  // them inert (data-grid-gap: not in-flow evidence for the .cell-vert switch)
  if (node.attrs.gridGap) {
    attrs.contenteditable = 'false'
    attrs['data-grid-gap'] = '1'
  }
  if (node.attrs.colspan > 1) attrs.colspan = String(node.attrs.colspan)
  if (node.attrs.rowspan > 1) attrs.rowspan = String(node.attrs.rowspan)
  if (node.attrs.colwidth) attrs['data-colwidth'] = (node.attrs.colwidth as number[]).join(',')
  const cellBorders = node.attrs.borders as Record<
    string,
    { style: string; szEighths?: number; color?: string }
  > | null
  // collapsed line width per vertical side (convert.ts, neighbour-aware): a nil own
  // side still has the neighbour's line inside its box, and the text inset must absorb it
  const collapsedBw = node.attrs.collapsedBw as { l?: number; r?: number } | null
  const collapsedOf = (side: 'left' | 'right') => collapsedBw?.[side === 'left' ? 'l' : 'r']
  const bwCss = (side: 'left' | 'right'): string => {
    const w = collapsedOf(side) ?? borderWidthPx(cellBorders?.[side])
    return `--cell-bw-${DK_SIDE[side]}:${w}px`
  }
  const borderCss = (side: 'top' | 'right' | 'bottom' | 'left'): string => {
    const v = borderLineCss(cellBorders?.[side])
    if (!v) {
      return (side === 'left' || side === 'right') && collapsedOf(side) !== undefined
        ? bwCss(side)
        : ''
    }
    const css = `border-${side}:${v};${dkBorder(DK_SIDE[side], v)}`
    // the text inset rule (styles.css) needs the overriding side's width
    return side === 'left' || side === 'right'
      ? `${css};${bwCss(side)}`
      : `${css};${bdDeltaCss(side, cellBorders?.[side])}`
  }
  const mar = node.attrs.cellMar as Record<string, number> | null
  // w:tl2br / w:tr2bl cross the whole cell, so they paint as background layers
  // over the fill rather than through the border box
  const diagonalLayers = (['tl2br', 'tr2bl'] as const)
    .map((side) => cellDiagonalCss(cellBorders?.[side], side))
    .filter((v): v is string => v !== null)
  const styles = [
    // gridBefore/gridAfter placeholder: bare grid space (inline border beats the --doc-b-* cell rules)
    node.attrs.gridGap ? 'border:none;background:none' : '',
    // vertical-text cells: content lives in an absolute .cell-vert wrapper (see
    // tableCellSpec) anchored to this cell
    node.attrs.textDirection ? 'position:relative' : '',
    // font-weight before background: jsdom's CSSOM drops the background getter
    // when font-weight follows it (order is irrelevant to real browsers)
    node.attrs.bold ? 'font-weight:600' : '',
    // authored colors stay the declaration; the --dk-* twins feed the dark page
    // (dark-page.ts). background-color, not the shorthand: jsdom's CSSOM drops a
    // `background` shorthand that shares the attribute with a custom property
    node.attrs.color ? `color:#${node.attrs.color};${dkColor(String(node.attrs.color))}` : '',
    node.attrs.fill
      ? `background-color:#${node.attrs.fill};${dkBackground(`#${node.attrs.fill}`)}`
      : '',
    node.attrs.align ? `text-align:${node.attrs.align}` : '',
    // a fixed-layout table (w:tblLayout fixed) sets the fallback to normal: Word
    // ignores w:noWrap there and wraps inside the grid column
    node.attrs.noWrap ? 'white-space:var(--doc-cell-nowrap,nowrap)' : '',
    node.attrs.vAlign && node.attrs.vAlign !== 'top'
      ? `vertical-align:${node.attrs.vAlign === 'center' ? 'middle' : 'bottom'}`
      : '',
    borderCss('top'),
    borderCss('left'),
    borderCss('bottom'),
    borderCss('right'),
    diagonalLayers.length
      ? `background-image:${diagonalLayers.join(',')};${dkBackgroundImage(diagonalLayers.join(','))}`
      : '',
    // tcMar only overrides declared sides; the rest inherit the table-level
    // --doc-cell-pad-*. Top/bottom are row-wide (tr --doc-row-pad-*, rowPadVarsCss)
    ...(['left', 'right'] as const).map((side) =>
      mar?.[side] !== undefined ? `--doc-cell-pad-${DK_SIDE[side]}:${cellPadPx(mar[side])}` : '',
    ),
    Array.isArray(node.attrs.colwidth)
      ? `width:${(node.attrs.colwidth as number[]).reduce((sum, width) => sum + width, 0)}px`
      : '',
  ].filter(Boolean)
  if (styles.length > 0) attrs.style = styles.join(';')
  {
    const ink = fillInk(node.attrs.fill)
    if (ink) attrs['data-ink'] = ink
  }
  if (node.attrs.hideMark) attrs['data-hide-mark'] = '1'
  const cellRev = node.attrs.cellRevision as { kind?: string; author?: string } | null
  if (cellRev?.kind) {
    attrs.class = `cell-rev-${cellRev.kind}`
    if (cellRev.author) attrs.title = cellRev.author
  }
  if (propChangePending(node.attrs.tcPrChange) || propChangePending(node.attrs.cellMerge))
    attrs['data-rev-fmt'] = '1'
  if (propChangePending(node.attrs.cellMerge)) attrs['data-rev-merge'] = '1'
  return attrs
}

/** a property-change record still awaiting review (null = accepted, resolved = decided) */
export function propChangePending(record: unknown): boolean {
  return !!record && typeof record === 'object' && !(record as { resolved?: string }).resolved
}

/** exact-height rows clip via a fixed-height inner box: td height is min-height
 *  semantics in CSS table layout, so the td itself can never produce overflow */
export function cellClipStyle(vAlign: string | null, clipTwips: number): string {
  return [
    `height:${(clipTwips / 15).toFixed(1)}px`,
    // replicate the td's vertical-align inside the fixed box (the box fills the cell);
    // 'safe' falls back to start when content overflows — Word keeps the top and clips
    // the bottom edge regardless of vAlign
    ...(vAlign === 'center'
      ? ['display:grid', 'align-content:safe center']
      : vAlign === 'bottom'
        ? ['display:grid', 'align-content:safe end']
        : []),
  ].join(';')
}

/** tbRl = vertical right-to-left (vertical-rl), btLr = rotated 90° counterclockwise (sideways-lr) */
export function cellWritingMode(textDirection: string | null): string | null {
  if (textDirection === 'tbRl') return 'writing-mode:vertical-rl'
  if (textDirection === 'btLr') return 'writing-mode:sideways-lr'
  return null
}

/** td vertical-align replicated inside a cell wrapper box (block-axis alignment,
 *  matching the td's own logical behavior when the writing mode sat on it) */
export function cellVAlignGridCss(vAlign: string | null): string | null {
  if (vAlign === 'center') return 'display:grid;align-content:safe center'
  if (vAlign === 'bottom') return 'display:grid;align-content:safe end'
  return null
}

const CELL_PIC_RE = /layoutInCell="(?:0|false)"/
/** hosts a side-wrapped layoutInCell run picture: the cell clips its spill (styles.css data-cell-clip) */
function hostsCellPicture(node: PmNode): boolean {
  let found = false
  node.descendants((child) => {
    if (
      child.type.name === 'docInlineImage' &&
      child.attrs.wrap &&
      child.attrs.wrap !== 'topBottom' &&
      !CELL_PIC_RE.test(String(child.attrs.xml ?? ''))
    )
      found = true
    return !found
  })
  return found
}

function tableCellSpec(tag: 'td' | 'th', node: PmNode): DOMOutputSpec {
  const attrs = tableCellHtml(node)
  if (hostsCellPicture(node)) attrs['data-cell-clip'] = '1'
  const clip = node.attrs.clipHeightTwips as number | null
  const wm = cellWritingMode(node.attrs.textDirection as string | null)
  // 0 is a real clip height (padding/borders consume the whole exact row)
  if (clip == null) {
    if (!wm) return [tag, attrs, 0]
    // Word sizes the row from horizontal cells / trHeight and wraps rotated text
    // into the resulting cell height; the out-of-flow wrapper reproduces that
    // (in-flow, an unwrappable vertical line stretches the whole row group).
    // Rows with no other height source drop the wrapper back into flow via a
    // structural CSS :has() switch keyed on cell-vert-host (a rendered tr
    // attribute would go stale: ProseMirror reuses the tr when only children
    // change), see styles.css.
    attrs.class = attrs.class ? `${attrs.class} cell-vert-host` : 'cell-vert-host'
    const av = cellVAlignGridCss(node.attrs.vAlign as string | null)
    return [tag, attrs, ['div', { class: 'cell-vert', style: av ? `${wm};${av}` : wm }, 0]]
  }
  const clipStyle = cellClipStyle(node.attrs.vAlign, clip)
  return [
    tag,
    attrs,
    ['div', { class: 'cell-clip', style: wm ? `${clipStyle};${wm}` : clipStyle }, 0],
  ]
}

export type TableBordersAttr = Partial<
  Record<
    'top' | 'left' | 'bottom' | 'right' | 'insideH' | 'insideV',
    { style: string; szEighths?: number; color?: string }
  >
>

/**
 * Table-level w:tblBorders → CSS variables consumed by edge/inside cell rules
 * (--doc-b-t/r/b/l on edge cells beat the inside lines even when the frame is
 * explicitly none). Undeclared = no borders, matching Word's printed output.
 */
export function tableBordersCss(b: TableBordersAttr | null): string[] {
  if (!b) return []
  const styles: string[] = []
  const edge = { top: 't', right: 'r', bottom: 'b', left: 'l' } as const
  for (const side of ['top', 'right', 'bottom', 'left'] as const) {
    styles.push(`--doc-b-${edge[side]}:${borderLineCss(b[side]) ?? 'none'}`)
  }
  styles.push(`--doc-b-h:${borderLineCss(b.insideH) ?? 'none'}`)
  styles.push(`--doc-b-v:${borderLineCss(b.insideV) ?? 'none'}`)
  // vertical line widths feed the cell text inset (styles.css)
  styles.push(
    `--doc-bw-l:${borderWidthPx(b.left)}px`,
    `--doc-bw-r:${borderWidthPx(b.right)}px`,
    `--doc-bw-v:${borderWidthPx(b.insideV)}px`,
  )
  // horizontal line snap deltas feed the row-height spacer (styles.css)
  styles.push(
    `--doc-bd-t:${borderSnapDeltaPx(b.top).toFixed(3)}px`,
    `--doc-bd-b:${borderSnapDeltaPx(b.bottom).toFixed(3)}px`,
    `--doc-bd-h:${borderSnapDeltaPx(b.insideH).toFixed(3)}px`,
  )
  // --dk-tb-* twins: the .page-dark cell rules read these instead (dark-page.ts)
  return styles.concat(dkTableBorders(styles))
}

/** half of the outer left+right borders: the collapsed table box spans them on top of
 *  the grid width; edge cells' own w:tcBorders straddle the outer gridlines the same way */
export function outerBorderPx(
  b: TableBordersAttr | null,
  edges?: { left: BorderLine[]; right: BorderLine[] },
): number {
  const side = (line: BorderLine, cells: BorderLine[] = []) =>
    Math.max(borderWidthPx(line), ...cells.map((c) => borderWidthPx(c)))
  return (side(b?.left, edges?.left) + side(b?.right, edges?.right)) / 2
}

type GridCell = {
  start: number
  end: number
  borders?: { left?: BorderLine; right?: BorderLine } | null
}

/** left border of the cells starting in grid column 0, right border of those ending in
 *  the last one; a row whose edge column is covered by a vertical span from above
 *  contributes nothing there (the spanning cell already did) */
function edgeBorders(rows: GridCell[][]): { left: BorderLine[]; right: BorderLine[] } {
  const cols = Math.max(0, ...rows.flatMap((r) => r.map((c) => c.end)))
  return {
    left: rows.flatMap((r) => r.filter((c) => c.start === 0).map((c) => c.borders?.left)),
    right: rows.flatMap((r) => r.filter((c) => c.end === cols).map((c) => c.borders?.right)),
  }
}

/** grid columns spanned by the first row */
export const suppressedFloatLeftCss = tableFloatInlineLeftCss

function tableColCount(node: PmNode): number {
  let cols = 0
  node.firstChild?.forEach((cell) => {
    cols += Number(cell.attrs.colspan) || 1
  })
  return Math.max(1, cols)
}

/** per-column drawn border px of a w:tblCellSpacing table (see cellSpacingBorderPx) */
function spacingBorderPx(node: PmNode, cols: number): number[] {
  return cellSpacingBorderPx(cols, (node.attrs.borders as TableBordersAttr | null) ?? undefined)
}

export function tableGridBorderPx(node: PmNode): number {
  return node.attrs.cellSpacingTwips
    ? spacingBorderPx(node, tableColCount(node)).reduce((sum, w) => sum + w, 0)
    : outerBorderPx(node.attrs.borders as TableBordersAttr | null, tableEdgeBorders(node))
}

/** edge borders of a PM table; grid columns follow colspan/rowspan since convert.ts
 *  drops vMerge continuation cells from the row */
export function tableEdgeBorders(node: PmNode): { left: BorderLine[]; right: BorderLine[] } {
  const rows: GridCell[][] = []
  const busyUntil: number[] = []
  node.forEach((row, _offset, r) => {
    const cells: GridCell[] = []
    let col = 0
    row.forEach((cell) => {
      while ((busyUntil[col] ?? 0) > r) col++
      const span = Number(cell.attrs.colspan) || 1
      const rowspan = Number(cell.attrs.rowspan) || 1
      for (let c = col; c < col + span; c++) busyUntil[c] = r + rowspan
      cells.push({
        start: col,
        end: col + span,
        borders: cell.attrs.borders as GridCell['borders'],
      })
      col += span
    })
    rows.push(cells)
  })
  return edgeBorders(rows)
}

/** edge borders of a parsed table model (read-only render) under the same grid rule */
export function modelEdgeBorders(model: TableModel): { left: BorderLine[]; right: BorderLine[] } {
  return edgeBorders(
    model.rows.map((row) => {
      let col = 0
      return row.flatMap((cell) => {
        const start = col
        col += cell.colSpan ?? 1
        return cell.vMerge === 'continue' ? [] : [{ start, end: col, borders: cell.borders }]
      })
    }),
  )
}

/** Table-level w:tblCellMar → per-side --doc-cell-pad-* declarations; undeclared sides use Word defaults (0 top/bottom, 108 twips left/right) */
export function cellPadCss(
  mar: { top?: number; right?: number; bottom?: number; left?: number } | null,
): string[] {
  if (!mar) return []
  const px = (v: number | undefined, dflt: number) => cellPadPx(v ?? dflt)
  return [
    `--doc-cell-pad-t:${px(mar.top, 0)}`,
    `--doc-cell-pad-r:${px(mar.right, 108)}`,
    `--doc-cell-pad-b:${px(mar.bottom, 0)}`,
    `--doc-cell-pad-l:${px(mar.left, 108)}`,
  ]
}

export { rtlStartMarginCss } from './table-geometry'

export const DocTable = Node.create({
  name: 'docTable',
  group: 'block',
  content: 'docTableRow+',
  isolating: true,
  selectable: true,
  draggable: true,
  addAttributes() {
    return directlyRenderedAttributes({
      docxIndex: { default: null as number | null },
      colWidthsPct: { default: null as number[] | null },
      gridWidthsPx: { default: null as number[] | null },
      widthPx: { default: null as number | null },
      widthPct: { default: null as number | null },
      cellMar: { default: null as Record<string, number> | null },
      /** w:tblCellSpacing (twips, half the inter-cell gap) → CSS border-spacing */
      cellSpacingTwips: { default: null as number | null },
      /** table shading (tblPr w:shd), hex without '#' */
      tblFill: { default: null as string | null },
      cellMarEdited: { default: false },
      borders: { default: null as Record<string, unknown> | null },
      tblAlign: { default: null as string | null },
      tblFloat: { default: null as string | null },
      tblFloatSource: { default: null as string | null },
      tblFloatSuppressed: { default: false },
      tblFloatXTwips: { default: null as number | null },
      tblFloatYTwips: { default: null as number | null },
      tblFloatHorzAnchor: { default: null as string | null },
      tblFloatVertAnchor: { default: null as string | null },
      tblFloatXSpec: { default: null as string | null },
      tblFloatYSpec: { default: null as string | null },
      tblFloatDistance: { default: null as Record<string, number> | null },
      /** display-only measured width used to place right AutoFit floats */
      tblFloatWidthPx: { default: null as number | null },
      tblFloatEdited: { default: false },
      tblAutoFit: { default: 'fixed' as 'contents' | 'window' | 'fixed' },
      tblAutoFitEdited: { default: false },
      /** literal w:tblLayout fixed: declared widths hold, no fit-to-page narrowing */
      tblFixedLayout: { default: false },
      /** explicit dxa w:tblW: a left-aligned table holds its declared width like a fixed layout */
      tblDxaWidth: { default: false },
      /** grid wider than the text column (display-only): w:noWrap cells wrap like Word's */
      tblOverWide: { default: false },
      indentTwips: { default: null as number | null },
      authoredIndentTwips: { default: null as number | null, rendered: false },
      legacyIndentOffset: { default: 0, rendered: false },
      tblFloatXEdited: { default: false, rendered: false },
      tblStyleId: { default: null as string | null },
      tblLook: { default: null as Record<string, boolean> | null },
      tblLookEdited: { default: false },
      /** SDT shell JSON when the table is a content-control member (chrome hit-testing) */
      sdtShell: { default: null as string | null },
      /** RTL table (tblPr w:bidiVisual): columns right to left */
      bidiVisual: { default: false },
      /** alt text (tblPr w:tblCaption / w:tblDescription) */
      tblCaption: { default: null as string | null },
      tblDescription: { default: null as string | null },
      tblAltEdited: { default: false },
      /** tracked table-property / grid changes (tblPr w:tblPrChange, tblGrid w:tblGridChange) */
      tblPrChange: { default: null as Record<string, string> | null },
      tblGridChange: { default: null as Record<string, string> | null },
      originalStructure: { default: null as string | null },
      originalFormatting: { default: null as string | null },
      sourceTable: { default: null as string | null, rendered: false },
      sourceEnvelope: { default: null as string | null, rendered: false },
      sourceBaseline: { default: null as string | null, rendered: false },
      /** JSON of the merged-away (vMerge continue) cells: their own tcPr bytes
       *  and hidden text, keyed row:column (they have no node of their own) */
      continuationCells: { default: null as string | null },
      blockRevision: { default: null as Record<string, string> | null },
    })
  },
  parseHTML() {
    return [{ tag: 'table.doc-table' }, { tag: 'table' }]
  },
  renderHTML({ node }) {
    const attrs: Record<string, string> = { class: 'doc-table' }
    const revision = node.attrs.blockRevision as { kind?: string; author?: string } | null
    if (revision?.kind === 'ins' || revision?.kind === 'del') {
      attrs.class += ` doc-${revision.kind}`
      attrs[`data-${revision.kind}-author`] = revision.author ?? ''
    }
    if (node.attrs.docxIndex !== null) attrs['data-idx'] = String(node.attrs.docxIndex)
    if (propChangePending(node.attrs.tblPrChange) || propChangePending(node.attrs.tblGridChange))
      attrs['data-rev-fmt'] = '1'
    if (node.attrs.tblStyleId) attrs['data-tbl-style'] = String(node.attrs.tblStyleId)
    const look = node.attrs.tblLook as Record<string, boolean> | null
    if (look?.bandedRows === false) attrs['data-tbl-nohband'] = '1'
    if (look?.firstRow === false) attrs['data-tbl-nofirstrow'] = '1'
    const autoFit = node.attrs.tblAutoFit as 'contents' | 'window' | 'fixed'
    // Imported auto-layout tables may carry a display-only expanded width from
    // the fidelity pass. Keep that measured grid until the user explicitly
    // chooses AutoFit Contents (the command clears widthPx).
    const displayAutoFit = autoFit === 'contents' && node.attrs.widthPx ? 'fixed' : autoFit
    attrs.class += ` doc-table-autofit-${displayAutoFit}`
    const tblFloated =
      !node.attrs.tblFloatSuppressed &&
      (node.attrs.tblFloat === 'left' || node.attrs.tblFloat === 'right')
    if (tblFloated) attrs.class += ` doc-table-float-${node.attrs.tblFloat}`
    if (node.attrs.bidiVisual) attrs.dir = 'rtl'
    const styles: string[] = []
    // w:noWrap only steers the autofit width algorithm: a fixed layout or a grid
    // already wider than the column cannot grow the cell, so Word wraps it
    if (node.attrs.tblFixedLayout === true || node.attrs.tblOverWide === true)
      styles.push('--doc-cell-nowrap:normal')
    // w:tblpXSpec="center" keeps w:tblW and centres the table on the margin box,
    // overhanging both margins when wider than the column (floated or flowed inline)
    const tblpCentered =
      !!node.attrs.tblFloatSource &&
      node.attrs.tblFloatXSpec === 'center' &&
      node.attrs.tblFloatHorzAnchor !== 'page'
    // a float flowed inline for lack of side room still starts at its w:tblpX:
    // Word keeps the horizontal position, only the text no longer wraps beside it
    const suppressedFloatX = suppressedFloatLeftCss(node.attrs)
    // the collapsed box also spans the outer half-borders (Word straddles the outer gridlines)
    const widthPx = node.attrs.widthPx ? Number(node.attrs.widthPx) + tableGridBorderPx(node) : null
    const widthInput: TableWidthInput = {
      widthPx,
      widthPct: node.attrs.widthPct ? Number(node.attrs.widthPct) : null,
      autoFit: displayAutoFit,
      autoFitDeclared: autoFit,
      fixedLayout: node.attrs.tblFixedLayout === true,
      dxaWidth: node.attrs.tblDxaWidth === true,
      align: (node.attrs.tblAlign as TableWidthInput['align']) ?? null,
      indentTwips: Number(node.attrs.indentTwips) || 0,
      floatSource: !!node.attrs.tblFloatSource,
      floated: tblFloated,
      tblpCentered,
      bidiVisual: node.attrs.bidiVisual === true,
    }
    const widthCss = tableWidthCss(widthInput, { kind: 'body', surface: 'editor' })
    styles.push(...widthCss.styles)
    const { centerMargin } = widthCss
    styles.push(...cellPadCss(node.attrs.cellMar as Record<string, number> | null))
    // w:tblCellSpacing: each cell contributes the value on its side, so the CSS
    // gap between cells is twice it; cells render individually boxed like Word
    if (node.attrs.cellSpacingTwips) {
      const gapPx = ((Number(node.attrs.cellSpacingTwips) * 2) / 15).toFixed(1)
      // separate borders sit whole inside each cell: no half-border to absorb
      styles.push(
        'border-collapse:separate',
        `border-spacing:${gapPx}px`,
        '--doc-bw-share:0',
        '--doc-bd-share:1',
      )
    }
    if (node.attrs.tblFill) {
      styles.push(`background-color:#${node.attrs.tblFill}`, dkBackground(`#${node.attrs.tblFill}`))
      {
        const ink = fillInk(node.attrs.tblFill)
        if (ink) attrs['data-ink'] = ink
      }
    }
    styles.push(...tableBordersCss(node.attrs.borders as TableBordersAttr | null))
    styles.push(
      ...tableRowEatCss(
        node.attrs.borders as TableBordersAttr | null,
        Boolean(node.attrs.cellSpacingTwips),
      ),
    )
    // w:tblpPr positioning supersedes w:jc / w:tblInd: alignment or indent
    // margins would override the float stylesheet's wrap gaps
    if (tblFloated) {
      const tblWidth = Number(node.attrs.widthPx) || Number(node.attrs.tblFloatWidthPx) || 0
      const placed = tableFloatCss(
        {
          anchor: tableFloatAnchor(node.attrs, node.attrs.tblFloat as 'left' | 'right', tblWidth),
          side: node.attrs.tblFloat as 'left' | 'right',
          widthPx: tblWidth,
          distance: tableFloatDistancePx(
            node.attrs.tblFloatDistance as Record<string, number> | null,
          ),
          hasX: node.attrs.tblFloatXTwips != null,
          xPx: (Number(node.attrs.tblFloatXTwips) || 0) / 15,
          pctWidth: !!node.attrs.widthPct,
          centerMargin,
          indentTwips: Number(node.attrs.indentTwips) || 0,
        },
        FLOAT_TABLE_CTX,
      )
      Object.assign(attrs, placed.data)
      styles.push(...placed.styles)
    } else if (suppressedFloatX !== null) {
      styles.push(`margin-left:${suppressedFloatX}`)
    } else styles.push(...tablePositionCss(widthInput, widthCss))
    // a suppressed text-anchored float with a negative w:tblpY still hangs that far
    // above its anchor paragraph in Word (cover logo strips reach into the top
    // margin), so the inline table keeps the lift as a negative top margin
    const suppressedTextY =
      node.attrs.tblFloatSuppressed && (node.attrs.tblFloatVertAnchor ?? 'text') === 'text'
        ? Number(node.attrs.tblFloatYTwips) || 0
        : 0
    const floatFacts = tableFloatFacts(node.attrs, FLOAT_TABLE_CTX)
    if (floatFacts.liftPx > 0) {
      const lift = floatFacts.liftPx.toFixed(1)
      styles.push(`margin-top:-${lift}px`)
      attrs['data-tblp-lift'] = lift
    } else if (suppressedTextY > 0) {
      // ... and a positive one keeps the table that far below its anchor
      styles.push(`margin-top:${(suppressedTextY / 15).toFixed(1)}px`)
    }
    // Word moves a text-anchored floating table that does not fit the rest of
    // its page to the next page whole, floated or flowed inline (the engine
    // then splits it at row boundaries from there, see pagination-slices) --
    // but only when the table keeps a positive w:topFromText gap (probe
    // 2026-10-13: 180 or 20 twips turn the page, 0 or absent splits in place)
    if (floatFacts.pushWhole) attrs['data-tblp-push'] = '1'
    if (styles.length > 0) attrs.style = styles.join(';')
    // A colgroup with normalized percentages defines the column grid whenever the
    // pct list matches the grid, so a table clamped to the content box compresses
    // its columns proportionally instead of overflowing via fixed td px widths.
    let firstRowCols = 0
    node.firstChild?.forEach((cell) => {
      firstRowCols += Number(cell.attrs.colspan) || 1
    })
    const rawPct = node.attrs.colWidthsPct as number[] | null
    if (displayAutoFit !== 'contents' && rawPct?.length) {
      if (node.attrs.gridWidthsPx) attrs['data-table-grid'] = '1'
      // zero-width grid slots get a small floor, short grids pad with the average —
      // dropping the whole colgroup falls back to fixed-layout even splitting, which
      // is always worse than an approximate grid
      let pct = rawPct.map((w) => (w > 0 ? w : 0.5))
      const avg = pct.reduce((sum, w) => sum + w, 0) / pct.length
      while (pct.length < firstRowCols) pct.push(avg)
      let total = pct.reduce((sum, w) => sum + w, 0) || 100
      // percentages resolve against the table less its border-spacing, so the
      // gaps come out of the columns the way Word's saved grid holds them
      const spacing = Number(node.attrs.cellSpacingTwips)
      const widthTwips = Number(node.attrs.widthPx) * 15
      if (spacing > 0 && widthTwips > 0) {
        const shares = cellSpacingGridSharesTwips(pct.length, spacing)
        const borders = spacingBorderPx(node, pct.length)
        pct = pct.map((w, i) => Math.max(1, (w / total) * widthTwips - shares[i] + borders[i] * 15))
        total = pct.reduce((sum, w) => sum + w, 0)
      }
      return [
        'table',
        attrs,
        [
          'colgroup',
          {},
          ...pct.map(
            (w) => ['col', { style: `width:${((w / total) * 100).toFixed(2)}%` }] as const,
          ),
        ],
        ['tbody', 0],
      ]
    }
    // Keep a column group for the table schema and its column resize handles.
    return ['table', attrs, ['colgroup', {}], ['tbody', 0]]
  },
  addNodeView() {
    return ({ node, decorations }) => {
      let current = node
      const measured = (table: typeof node, outer: typeof decorations) => {
        const grid = outer.find((decoration) => decoration.spec.measuredTableGrid)?.spec
          .measuredTableGrid
        return grid
          ? table.type.create({ ...table.attrs, ...grid }, table.content, table.marks)
          : table
      }
      let rendered = measured(node, decorations)
      const { dom, contentDOM } = DOMSerializer.renderSpec(
        document,
        node.type.spec.toDOM!(rendered),
      )
      const table = dom as HTMLElement
      return {
        dom,
        contentDOM,
        update: (next, outer) => {
          if (!next.sameMarkup(current) && !onlyTableSizeChanged(current, next)) return false
          const displayed = measured(next, outer)
          if (!displayed.sameMarkup(rendered)) {
            const spec = next.type.spec.toDOM!
            const previous = DOMSerializer.renderSpec(document, spec(rendered)).dom as HTMLElement
            const updated = DOMSerializer.renderSpec(document, spec(displayed)).dom as HTMLElement
            for (const name of previous.classList)
              if (!updated.classList.contains(name)) table.classList.remove(name)
            for (const name of updated.classList)
              if (!previous.classList.contains(name)) table.classList.add(name)
            const properties = new Set([
              ...Array.from(previous.style),
              ...Array.from(updated.style),
            ])
            for (const property of properties) {
              const before = previous.style.getPropertyValue(property)
              const after = updated.style.getPropertyValue(property)
              if (before === after) continue
              // Keep declarations owned by the page decoration. Only update
              // the table's own grid styles here.
              if (
                table.style.getPropertyPriority(property) !==
                previous.style.getPropertyPriority(property)
              )
                continue
              if (after)
                table.style.setProperty(
                  property,
                  after,
                  updated.style.getPropertyPriority(property),
                )
              else table.style.removeProperty(property)
            }
            const grid = updated.querySelector(':scope > colgroup')!
            const oldGrid = table.querySelector(':scope > colgroup')!
            if (!grid.isEqualNode(oldGrid)) oldGrid.replaceWith(grid)
            if (updated.hasAttribute('data-table-grid')) table.setAttribute('data-table-grid', '1')
            else table.removeAttribute('data-table-grid')
          }
          current = next
          rendered = displayed
          return true
        },
        // Pagination and surface styling annotate the painted table and its grid.
        ignoreMutation: (mutation) => {
          if (mutation.type === 'selection') return false
          const { target } = mutation
          if (target === table) return mutation.type === 'attributes'
          const colgroup = table.firstElementChild
          return colgroup?.tagName === 'COLGROUP' && colgroup.contains(target)
        },
      }
    }
  },
})

export const DocTableRow = Node.create({
  name: 'docTableRow',
  content: '(docTableCell | docTableHeader)+',
  addAttributes() {
    return directlyRenderedAttributes({
      sourceRow: { default: null, rendered: false },
      heightTwips: { default: null as number | null },
      heightRule: { default: null as 'atLeast' | 'exact' | null },
      repeatHeader: { default: false },
      repeatHeaderEdited: { default: false },
      /** w:cantSplit (the row may not break across pages) */
      cantSplit: { default: false },
      cantSplitEdited: { default: false },
      rawTrPr: { default: null as string | null },
      /** trPr w:ins/w:del row-level revision ({kind, author, ...} | null) */
      rowRevision: { default: null as Record<string, string> | null },
      /** tracked row-property change (trPr w:trPrChange) */
      trPrChange: { default: null as Record<string, string> | null },
      /** raw <w:tblPrEx> bytes (table-property exceptions, passed through) */
      rawTblPrEx: { default: null as string | null },
      /** tracked exception change (tblPrEx w:tblPrExChange) */
      tblPrExChange: { default: null as Record<string, string> | null },
    })
  },
  parseHTML() {
    return [{ tag: 'tr' }]
  },
  renderHTML({ node }) {
    const h = node.attrs.heightTwips as number | null
    const rev = node.attrs.rowRevision as { kind?: string; author?: string } | null
    const attrs: Record<string, string> = {}
    const classes: string[] = []
    const cellBorders: Array<Record<string, BorderLine> | null> = []
    const cellMars: CellMarTwips[] = []
    node.forEach((cell) => {
      if (cell.attrs.gridGap) return
      cellBorders.push(cell.attrs.borders as Record<string, BorderLine> | null)
      cellMars.push(cell.attrs.cellMar as CellMarTwips)
    })
    const rule = node.attrs.heightRule as 'atLeast' | 'exact' | null
    const styles = [
      ...rowPadVarsCss(cellMars),
      '--doc-row-chrome:' + rowHeightCss(0, cellBorders, cellMars, rule).slice('height:'.length),
    ]
    if (h) {
      styles.push(
        '--doc-row-height:' + rowHeightCss(h, cellBorders, cellMars, rule).slice('height:'.length),
        'height:var(--doc-row-height)',
      )
      if (rule === 'exact') classes.push('row-h-exact')
    }
    if (styles.length > 0) attrs.style = styles.join(';')
    attrs['data-repeat-header'] = node.attrs.repeatHeader ? '1' : '0'
    attrs['data-cant-split'] = node.attrs.cantSplit ? '1' : '0'
    if (rev?.kind) {
      classes.push(`row-rev-${rev.kind}`)
      if (rev.author) attrs.title = rev.author
    }
    if (propChangePending(node.attrs.trPrChange) || propChangePending(node.attrs.tblPrExChange))
      attrs['data-rev-fmt'] = '1'
    if (classes.length > 0) attrs.class = classes.join(' ')
    return ['tr', attrs, 0]
  },
})

export const DocTableCell = Node.create({
  name: 'docTableCell',
  content: '(docParagraph | docListItem | docNestedTable | docCellBoxes)+',
  isolating: true,
  addAttributes() {
    return tableCellAttrs
  },
  parseHTML() {
    return [{ tag: 'td' }]
  },
  renderHTML({ node }) {
    return tableCellSpec('td', node)
  },
})

export const DocTableHeader = Node.create({
  name: 'docTableHeader',
  content: '(docParagraph | docListItem | docNestedTable | docCellBoxes)+',
  isolating: true,
  addAttributes() {
    return tableCellAttrs
  },
  parseHTML() {
    return [{ tag: 'th' }]
  },
  renderHTML({ node }) {
    return tableCellSpec('th', node)
  },
})

/** Anchored shapes/textboxes inside a table cell (display-only): Word renders them
 *  in the cell and grows the row to hold them, so the wrapper takes the boxes'
 *  bottom extent as in-flow height (pagination then pushes the row like Word) */
export const DocCellBoxes = Node.create({
  name: 'docCellBoxes',
  atom: true,
  selectable: false,
  addAttributes() {
    return { boxes: { default: null as TextboxDisplay[] | null } }
  },
  parseHTML() {
    return []
  },
  renderHTML({ node }) {
    return cellBoxesSpec((node.attrs.boxes as TextboxDisplay[] | null) ?? [])
  },
})

/** Nested table inside a cell: read-only atomic child table (editing the outer cell's text
 *  doesn't affect it; saving is byte-faithful via the outer table's originalXml, dropped on structural rebuild — matching old behavior) */
export const DocNestedTable = Node.create({
  name: 'docNestedTable',
  atom: true,
  selectable: false,
  addAttributes() {
    return { model: { default: null as TableModel | null } }
  },
  parseHTML() {
    return []
  },
  renderHTML({ node }) {
    const model = node.attrs.model as TableModel | null
    if (!model?.rows?.length) return ['div', { class: 'doc-nested-table' }]
    return [
      'div',
      { class: 'doc-nested-table', contenteditable: 'false' },
      renderTableSpec(model, true),
    ]
  },
  // in-place cell editing: contenteditable island; on blur the text is committed back to the model attribute
  // (saving goes through the outer table's nested-text surgical patch; cells that themselves contain nested tables stay non-editable)
  addNodeView() {
    return ({ node, editor, getPos, view }) => {
      let currentNode = node
      const dom = document.createElement('div')
      dom.className = 'doc-nested-table'
      dom.setAttribute('contenteditable', 'false')
      // only cells the user typed in are read back: the rendered text is not a
      // faithful encoding of the model (trailing empty paragraphs, tabs, breaks)
      const dirty = new Set<HTMLElement>()
      dom.addEventListener('input', (e) => {
        const td = (e.target as HTMLElement | null)?.closest?.('td')
        if (td) dirty.add(td)
      })

      /** this table's own td elements (excluding deeper nested-table td), ordered like the model's non-vMerge-continue cells */
      const ownTds = (): HTMLElement[] => {
        const root = dom.querySelector('table')
        if (!root) return []
        return Array.from(dom.querySelectorAll('td')).filter((td) => td.closest('table') === root)
      }

      const flatCells = (): TableCell[] => {
        const model = currentNode.attrs.model as TableModel | null
        const flat: TableCell[] = []
        model?.rows.forEach((row) =>
          row.forEach((cell) => {
            if (cell.vMerge !== 'continue') flat.push(cell)
          }),
        )
        return flat
      }

      const applyEditable = () => {
        const cells = flatCells()
        ownTds().forEach((td, i) => {
          const editable = editor.isEditable && cells[i] && !cells[i].nestedTables?.length
          td.setAttribute('contenteditable', editable ? 'true' : 'false')
        })
      }

      const render = () => {
        dom.innerHTML = ''
        dirty.clear()
        const model = currentNode.attrs.model as TableModel | null
        if (model?.rows?.length) {
          const rendered = DOMSerializer.renderSpec(document, renderTableSpec(model, true) as never)
          dom.appendChild(rendered.dom)
        }
        applyEditable()
      }
      render()

      const commit = () => {
        const model = currentNode.attrs.model as TableModel | null
        if (!model) return
        const tds = ownTds()
        let k = 0
        let changed = false
        const rows = model.rows.map((row) =>
          row.map((cell) => {
            if (cell.vMerge === 'continue') return cell
            const td = tds[k++]
            if (!td || cell.nestedTables?.length || !dirty.has(td)) return cell
            const paras = tdParas(td)
            if (paras.join('\n') === cell.paras.join('\n')) return cell
            changed = true
            const next = { ...cell, paras }
            delete next.richParas
            return next
          }),
        )
        dirty.clear()
        if (!changed) return
        const pos = getPos()
        if (typeof pos !== 'number') return
        if (view.isDestroyed || !view.editable) return
        view.dispatch(view.state.tr.setNodeAttribute(pos, 'model', { ...model, rows }))
      }

      const onFocusOut = (e: Event) => {
        const next = (e as FocusEvent).relatedTarget as HTMLElement | null
        if (next && dom.contains(next)) return
        commit()
      }
      dom.addEventListener('focusout', onFocusOut)
      window.addEventListener('ai-docs-commit-tables', commit)
      editor.on('update', applyEditable)

      return {
        dom,
        update: (n: PmNode) => {
          if (n.type.name !== 'docNestedTable') return false
          if (!n.eq(currentNode)) {
            currentNode = n
            render()
          } else {
            currentNode = n
          }
          return true
        },
        // edits stay in the DOM until the focusout commit; don't let ProseMirror re-parse them
        ignoreMutation: () => true,
        stopEvent: (event: Event) => {
          const target = event.target as HTMLElement | null
          return !!target?.closest?.('td[contenteditable="true"]')
        },
        destroy: () => {
          window.removeEventListener('ai-docs-commit-tables', commit)
          editor.off('update', applyEditable)
        },
      }
    }
  },
})

/** Delete only an explicitly selected whole table; leave cursors and partial cell selections alone. */
export function deleteSelectedWholeTable(
  state: EditorState,
  dispatch?: (transaction: Transaction) => void,
): boolean {
  const { selection } = state
  if (selection instanceof NodeSelection) {
    if (selection.node.type.spec.tableRole !== 'table') return false
    dispatch?.(state.tr.delete(selection.from, selection.to).scrollIntoView())
    return true
  }
  if (
    selection instanceof CellSelection &&
    selection.isRowSelection() &&
    selection.isColSelection()
  ) {
    return deleteTable(state, dispatch)
  }
  return false
}

/** transaction meta: document load/stream paths that must not get a trailing paragraph appended mid-stream */
export const TABLE_TRAILING_SKIP = 'tableTrailingSkip'

export const NativeTableSupport = Extension.create({
  name: 'nativeTableSupport',
  extendNodeSchema(extension) {
    if (extension.name === 'docTable') return { tableRole: 'table' }
    if (extension.name === 'docTableRow') return { tableRole: 'row' }
    if (extension.name === 'docTableCell') return { tableRole: 'cell' }
    if (extension.name === 'docTableHeader') return { tableRole: 'header_cell' }
    return {}
  },
  addKeyboardShortcuts() {
    const deleteWholeTable = () =>
      deleteSelectedWholeTable(this.editor.state, this.editor.view.dispatch)
    return {
      Tab: () => {
        const { view } = this.editor
        if (goToNextCell(1)(this.editor.state, view.dispatch)) return true
        // last cell: Word appends a row and moves into its first cell
        if (!isInTable(this.editor.state)) return false
        if (!addRowAfter(this.editor.state, view.dispatch)) return false
        return goToNextCell(1)(this.editor.state, view.dispatch)
      },
      'Shift-Tab': () => goToNextCell(-1)(this.editor.state, this.editor.view.dispatch),
      Backspace: deleteWholeTable,
      Delete: deleteWholeTable,
    }
  },
  addProseMirrorPlugins() {
    const editing = tableEditing({ allowTableNodeSelection: true })
    return [
      new Plugin({
        props: {
          handleDOMEvents: {
            mouseup: (view) => {
              const resizeState = columnResizingPluginKey.getState(view.state) as
                { dragging?: unknown; activeHandle?: number } | undefined
              if (resizeState?.dragging == null) return false
              const handle = resizeState.activeHandle ?? -1
              if (handle < 0) return false
              // The resize plugin commits its final width in its window-level mouseup,
              // which runs after this handler and its microtasks; wait a macrotask so
              // the committed grid, not the previous drag frame, is constrained.
              window.setTimeout(() => {
                const raw = getComputedStyle(view.dom).getPropertyValue('--section-content-w')
                const maxWidth = Number.parseFloat(raw)
                if (Number.isFinite(maxWidth) && maxWidth > 0) {
                  constrainTableWidthAtCell(handle, maxWidth)(view.state, view.dispatch)
                }
              }, 0)
              return false
            },
          },
        },
      }),
      tableBorderHover(),
      tableColumnDrag(tableGridBorderPx),
      tableRowDrag(),
      tableColumnResize(),
      new Plugin({
        ...editing.spec,
        appendTransaction(transactions, before, after) {
          // An attribute-only grid edit cannot introduce structural table defects.
          // Keep the library's selection normalization for the accepted revision.
          return editing.spec.appendTransaction?.(
            transactions,
            tableGridEdit(transactions) ? after : before,
            after,
          )
        },
      }),
      // Word never ends a body with a table: without a paragraph below it the
      // caret can never leave the table (public issue #266)
      new Plugin({
        appendTransaction(transactions, oldState, newState) {
          if (!transactions.some((tr) => tr.docChanged)) return null
          // undo/redo restore what the user had; appending would also wipe the redo stack
          if (transactions.some((tr) => tr.getMeta(TABLE_TRAILING_SKIP) || tr.getMeta('history$')))
            return null
          if (newState.doc.lastChild?.type.name !== 'docTable') return null
          // only when this edit made the table last: imported bodies that already
          // end with a table stay byte-identical on unrelated edits
          if (oldState.doc.lastChild?.type.name === 'docTable') return null
          return newState.tr
            .insert(newState.doc.content.size, newState.schema.nodes.docParagraph.create())
            .setMeta(TRACK_IGNORE, true)
        },
      }),
    ]
  },
})

/** Protected whole-unit blocks: images, passthrough (charts, math, ...). */
/**
 * Copying an embedded picture must put a REAL bitmap on the OS clipboard:
 * ProseMirror's HTML-only write left external apps with nothing to paste
 * (Gmail: blank) and other documents with a placeholder shell (r136). The
 * main process writes image + <img> html; in-document paste rebuilds the
 * picture through DocProtected's img parse rule.
 */

let lazyMediaHashes = new Set<string>()
/** pictures served lazily from the open document persist by part reference */
export function setLazyMediaHashes(hashes: Iterable<string>): void {
  lazyMediaHashes = new Set(hashes)
}
const isLazyImage = (src: string): boolean => {
  const hash = parseLazyMediaUrl(src)?.hash
  return hash !== undefined && lazyMediaHashes.has(hash)
}
const persistableImage = (src: string): boolean =>
  PERSISTABLE_IMAGE_URL.test(src) || isLazyImage(src)

/** display attrs a copied picture needs to round-trip through clipboard HTML */
/**
 * CSS filter pair for the affine map y = slope * (x + offset - 0.5) + 0.5.
 * contrast() pivots at 0.5 and brightness() at 0, so the two compose to any
 * such line; the order is chosen so the intermediate value never clips.
 */
function affineFilterCss(slope: number, offset: number): string[] {
  if (offset >= 0) {
    const m = 1 + 2 * slope * offset
    return [`contrast(${(slope / m).toFixed(4)})`, `brightness(${m.toFixed(4)})`]
  }
  const k = slope * (1 - 2 * offset)
  return [`brightness(${(1 / (1 - 2 * offset)).toFixed(4)})`, `contrast(${k.toFixed(4)})`]
}

/** a:lum / a:grayscl / a:biLevel → `filter:` declaration ('' when none) */
export function pictureFilterCss(fx: ImageEffects | null | undefined): string {
  if (!fx) return ''
  const fns: string[] = []
  if (fx.grayscale || fx.biLevelThresh !== undefined) fns.push('grayscale(1)')
  if (fx.bright || fx.contrast) {
    // Word: contrast scales about mid-grey by (1 + c), brightness then adds b
    // (measured against Word's rendering of bright/contrast +40%)
    const slope = Math.max(0.01, 1 + Math.max(-1, Math.min(1, fx.contrast ?? 0)))
    const bright = Math.max(-1, Math.min(1, fx.bright ?? 0))
    fns.push(...affineFilterCss(slope, bright / slope))
  }
  if (fx.biLevelThresh !== undefined) {
    fns.push(...affineFilterCss(1000, 0.5 - Math.max(0, Math.min(1, fx.biLevelThresh))))
  }
  return fns.length ? `filter:${fns.join(' ')}` : ''
}

const imageMetaJson = (attrs: Record<string, unknown>): string =>
  JSON.stringify({
    imageWidthPx: attrs.imageWidthPx ?? null,
    imageHeightPx: attrs.imageHeightPx ?? null,
    imageAlign: attrs.imageAlign ?? null,
    imageWrap: attrs.imageWrap ?? null,
  })

export const ImageCopyExtension = Extension.create({
  name: 'imageClipboardCopy',
  addProseMirrorPlugins() {
    const copyImage = (view: EditorView, event: ClipboardEvent, cut: boolean): boolean => {
      const sel = view.state.selection
      if (!(sel instanceof NodeSelection)) return false
      const node = sel.node
      if (node.type.name !== 'docProtected' || node.attrs.blockType !== 'image') return false
      let dataUrl = node.attrs.imageDataUrl
      if (typeof dataUrl !== 'string') return false
      if (!dataUrl.startsWith('data:image/') && !isLazyImage(dataUrl)) return false
      const lazyPart = parseLazyMediaUrl(dataUrl)?.partPath
      const directlyCopyable = lazyPart
        ? /\.(?:png|jpe?g|gif)$/i.test(lazyPart)
        : PERSISTABLE_IMAGE_URL.test(dataUrl)
      // the save pipeline persists only png/jpeg/gif; display-only formats
      // (bmp/webp/svg/tiff...) are transcoded to PNG from the already-decoded
      // DOM img so the copy stays saveable — undecodable ones keep the
      // default HTML copy (a lazy picture is read from the file by the main process)
      if (!directlyCopyable) {
        const dom = view.nodeDOM(sel.from) as HTMLElement | null
        const img = dom?.querySelector?.('img.doc-protected-img') as HTMLImageElement | null
        if (!img || !img.naturalWidth || !img.naturalHeight) return false
        const canvas = document.createElement('canvas')
        canvas.width = img.naturalWidth
        canvas.height = img.naturalHeight
        const ctx = canvas.getContext('2d')
        if (!ctx) return false
        ctx.drawImage(img, 0, 0)
        try {
          dataUrl = canvas.toDataURL('image/png')
        } catch {
          return false
        }
      }
      const write = getOptionalDocsHost()?.copyImageToClipboard?.(
        dataUrl,
        imageMetaJson(node.attrs),
      )
      // no bridge: keep the default HTML-only copy instead of an empty clipboard
      if (!write) return false
      event.preventDefault()
      // cut deletes only AFTER the clipboard write is confirmed, and only if
      // the same picture is still selected — a failed write must not lose data
      void write.then((ok) => {
        if (!ok || !cut || !view.editable) return
        const cur = view.state.selection
        if (cur instanceof NodeSelection && cur.from === sel.from && cur.node === node) {
          view.dispatch(view.state.tr.deleteSelection().scrollIntoView())
        }
      })
      return true
    }
    return [
      new Plugin({
        key: new PluginKey('imageClipboardCopy'),
        props: {
          handleDOMEvents: {
            copy: (view, event) => copyImage(view, event as ClipboardEvent, false),
            cut: (view, event) => copyImage(view, event as ClipboardEvent, true),
          },
        },
      }),
    ]
  },
})

export const DocProtected = Node.create({
  name: 'docProtected',
  group: 'block',
  atom: true,
  // Editable descendants switch this off on pointer-down; the explicit handle
  // switches it back on for whole-object movement.
  draggable: true,
  selectable: true,
  addAttributes() {
    return {
      docxIndex: { default: null as number | null },
      sectionBoundary: { default: null as boolean | null },
      pendingSectionId: { default: null as string | null, rendered: false },
      blockRevision: { default: null as Record<string, string> | null },
      /** JSON record of a section-break paragraph's tracked w:sectPrChange */
      sectPrChange: { default: null as string | null },
      blockType: { default: 'passthrough' },
      /** w:pStyle of field/TOC paragraphs: doc style CSS (spacing/line-height) targets data-style */
      styleId: { default: null as string | null },
      /** w:pageBreakBefore of the swallowed anchor paragraph */
      pageBreakBefore: { default: false },
      label: { default: '' },
      previewText: { default: '' },
      imageDataUrl: { default: null as string | null },
      oleProgId: { default: null as string | null },
      /** display size in CSS px (blockType === 'image'), editable via drag handles */
      imageWidthPx: { default: null as number | null },
      imageHeightPx: { default: null as number | null },
      /** source crop (a:srcRect) fractions, display-only */
      imageCrop: { default: null as { l: number; t: number; r: number; b: number } | null },
      /** a:lum / a:grayscl / a:biLevel recolor, display-only */
      imageEffects: { default: null as ImageEffects | null },
      /** fill placement (a:fillRect) fractions (negative = bleed), display-only */
      imageFillRect: { default: null as { l: number; t: number; r: number; b: number } | null },
      imageLeadingText: { default: null as string | null },
      imageLeadingFont: { default: null as string | null },
      imageLeadingExplicitSpaceWidthPx: { default: null as number | null },
      imageLeadingImplicitSpaceCount: { default: null as number | null },
      imageParagraphIndentLeft: { default: null as number | null },
      imageParagraphIndentRight: { default: null as number | null },
      imageParagraphIndentFirstLine: { default: null as number | null },
      imageParagraphSpaceBefore: { default: null as number | null },
      imageParagraphSpaceAfter: { default: null as number | null },
      imageParagraphSpaceBeforeAuto: { default: null as boolean | null },
      imageParagraphSpaceAfterAuto: { default: null as boolean | null },
      imageParagraphAdditiveSpacing: { default: null as boolean | null },
      imageParagraphLineTwips: { default: null as number | null },
      imageParagraphLineRule: { default: null as 'auto' | 'atLeast' | 'exact' | null },
      imageMarkFont: { default: null as string | null },
      imageMarkFontEastAsia: { default: null as string | null },
      imageMarkSizeHalfPoints: { default: null as number | null },
      imageEffectExtentTopPx: { default: null as number | null },
      imageEffectExtentBottomPx: { default: null as number | null },
      /** paragraph alignment of the image (w:jc) */
      imageAlign: { default: null as string | null },
      imageIndentLeftTwips: { default: null as number | null },
      imageWrap: { default: null as string | null },
      imageLayoutEditable: { default: false },
      imageRunXml: { default: null, rendered: false },
      imageRunProperties: { default: null, rendered: false },
      imageAltText: { default: null as string | null, rendered: false },
      imageRunMarks: { default: null, rendered: false },
      imageParagraphAttrs: { default: null, rendered: false },
      /** side wrap with no room for text beside (floating table): band at the offset */
      imageBand: { default: false },
      imageWrapDistTopEmu: { default: null as number | null },
      imageWrapDistBottomEmu: { default: null as number | null },
      imageWrapDistLeftEmu: { default: null as number | null },
      imageWrapDistRightEmu: { default: null as number | null },
      /**
       * Stacking rank of a floating image among overlapping anchors
       * (bring-to-front / send-to-back). Written to the anchor's
       * relativeHeight; higher paints in front. Null = base level.
       */
      imageZOrder: { default: null as number | null },
      /**
       * Free-position offset (EMU) of a floating image with wp:posOffset.
       * Used for drag-to-reposition. Null when the image uses named alignment
       * or is inline.
       */
      imageOffsetXEmu: { default: null as number | null },
      /** wp:anchor locked="1": keep the anchor paragraph fixed while dragging */
      imageAnchorLocked: { default: false },
      imageNoOverlap: { default: false },
      /** margin-relative wp:align preset (Word position gallery) */
      imagePosH: { default: null as string | null },
      imagePosV: { default: null as string | null },
      imageOffsetYEmu: { default: null as number | null },
      imageRelV: { default: null as string | null },
      imageRelH: { default: null as string | null },
      /** display-only table structure (blockType === 'table') */
      table: { default: null as TableModel | null },
      /** display-only rendering for field passthrough paragraphs */
      fieldDisplay: { default: null as FieldDisplay | null },
      /** decorative rule drawing: render as a horizontal line, not a chip */
      decorative: { default: false },
      /** stroke display of a decorative rule; null = default 1px full-width line */
      ruleColorHex: { default: null as string | null },
      ruleThicknessPx: { default: null as number | null },
      ruleWidthPx: { default: null as number | null },
      /** broken picture (missing rel/media): empty frame + alt text at the declared extent */
      brokenImage: { default: false },
      /** invisible body-level marker (stray bookmarkEnd…): render nothing, keep position */
      invisibleMarker: { default: false },
      /** paragraph attrs of the anchor paragraph's own empty line (display only) */
      anchorLine: { default: null as Record<string, unknown> | null },
      /** display-only anchored textboxes (code boxes, callout cards) */
      textboxes: { default: null as TextboxDisplay[] | null },
      [DRAWING_GROUP_TRANSLATIONS]: { default: null },
      anchorSnapToGrid: { default: null as false | null },
      /** the anchor paragraph's own runs next to content textboxes (display-only) */
      strayRuns: { default: null as Run[] | null },
      strayStyleId: { default: null as string | null },
      strayIndent: { default: null as StrayIndent | null },
      strayAlign: { default: null as string | null },
      /** numbering reference of the anchor paragraph (ListNumberingExtension counts it and sets --li-marker) */
      strayList: { default: null as ListItemRef | null },
      /** editable OMML leaf tokens; formula structure remains protected */
      formulaDisplay: { default: null as FormulaDisplay | null },
      /** embedded chart data model; cached texts/numbers editable, structure protected */
      chartDisplay: { default: null as ChartDisplay | null },
      /** display-only SmartArt degrade (precomputed diagram drawing shapes) */
      diagramDisplay: { default: null as DiagramDisplay | null },
      /** self-contained OOXML fragment for editor-created content (new tables) */
      genXml: { default: null as string | null },
      /** new image awaiting embedding at save time */
      genImage: {
        default: null as { base64: string; mime: string; widthPx: number; heightPx: number } | null,
      },
      /** picture rotation (deg clockwise, 0-359) and mirror flips (a:xfrm rot/flipH/flipV) */
      imageRotDeg: { default: null as number | null },
      imageFlipH: { default: false },
      imageFlipV: { default: false },
      /** picture outline (pic:spPr a:ln solid fill, display-only) */
      imageBorder: { default: null as { color: string; widthPt: number } | null },
      /** replacement bytes for an original image (crop/background removal/replace):
       *  the drawing XML — and with it docxIndex, wrap and position — survives */
      imageReplace: { default: null as { base64: string; mime: string } | null },
      /** new chart awaiting embedding at save time (data snapshot; edits live in chartDisplay) */
      genChart: { default: null as NewChart | null },
    }
  },
  parseHTML() {
    /** a copied picture rebuilds from its inner img + meta payload; other
     *  protected kinds keep the default attrs (their payloads cannot travel
     *  through HTML) — r136 */
    const imageAttrsFrom = (el: HTMLElement): Record<string, unknown> | null => {
      const img = el.querySelector?.('img.doc-protected-img') as HTMLImageElement | null
      const src = img?.getAttribute('src') ?? ''
      // persistable formats only: a bmp/webp/svg picture would display and
      // then silently vanish on save — the placeholder shell is honest
      if (!persistableImage(src)) return null
      let meta: Record<string, unknown> = {}
      try {
        meta = JSON.parse(el.getAttribute('data-image-meta') ?? '{}') as Record<string, unknown>
      } catch {
        /* stripped payload: size falls back below */
      }
      const num = (v: unknown) => (typeof v === 'number' && Number.isFinite(v) ? v : null)
      const str = (v: unknown) => (typeof v === 'string' && v ? v : null)
      return {
        blockType: 'image',
        label: 'Image',
        imageDataUrl: src,
        imageWidthPx: num(meta.imageWidthPx) ?? num(img?.width) ?? null,
        imageHeightPx: num(meta.imageHeightPx) ?? num(img?.height) ?? null,
        imageAlign: str(meta.imageAlign),
        imageWrap: str(meta.imageWrap),
      }
    }
    return [
      {
        tag: 'div[data-doc-protected]',
        getAttrs: (el) => imageAttrsFrom(el as HTMLElement),
      },
      // bare data-URL <img> (our own image-copy clipboard html, or rich
      // sources that inline the bitmap); http images keep going through the
      // dedicated insert paths, so this rule stays data:-only
      {
        tag: 'img[src]',
        getAttrs: (el) => {
          const img = el as HTMLImageElement
          const src = img.getAttribute('src') ?? ''
          if (!persistableImage(src)) return false
          let meta: Record<string, unknown> = {}
          try {
            meta = JSON.parse(img.getAttribute('data-image-meta') ?? '{}') as Record<
              string,
              unknown
            >
          } catch {
            /* foreign img without our payload: presentation size below */
          }
          const num = (v: unknown) => (typeof v === 'number' && Number.isFinite(v) ? v : null)
          const str = (v: unknown) => (typeof v === 'string' && v ? v : null)
          return {
            blockType: 'image',
            label: 'Image',
            imageDataUrl: src,
            imageWidthPx: num(meta.imageWidthPx) ?? (img.width || null),
            imageHeightPx: num(meta.imageHeightPx) ?? (img.height || null),
            imageAlign: str(meta.imageAlign),
            imageWrap: str(meta.imageWrap),
          }
        },
      },
    ]
  },
  renderHTML({ node }) {
    return protectedDomSpec(node) as never
  },
  addNodeView() {
    return ({ node, editor, getPos, view }) => {
      let currentNode = node
      const dom = buildProtectedDom(currentNode)
      const getNode = () => currentNode
      const pos = getPos as () => number | undefined
      const textboxes = mountTextboxEditors(dom, getNode, pos, view, editor)
      const table = wireTableEditing(dom, getNode, pos, view)
      const field = wireFieldEditing(dom, getNode, pos, view)
      const formula = wireFormulaEditing(dom, getNode, pos, view)
      const chart = wireChartEditing(dom, getNode, pos, view)
      drawChartSvg(dom, currentNode.attrs.chartDisplay as ChartDisplay | null)
      const cleanups = [
        wireProtectedInteractionMode(
          dom,
          pos,
          view,
          textboxes ?? table ?? field ?? formula ?? chart,
        ),
        wireFormulaLatexEdit(dom, getNode, pos, view),
        table?.cleanup,
        field?.cleanup,
        formula?.cleanup,
        chart?.cleanup,
        textboxes?.cleanup,
      ]
      return {
        dom,
        update: (n: PmNode) => {
          if (n.type.name !== 'docProtected') return false
          if (n.eq(currentNode)) {
            currentNode = n
            return true
          }
          // textbox commits only swap the textboxes attr; the sub-editors are
          // the source of truth, so keep the DOM (and editing session) alive
          if (textboxes && attrsEqualExcept(n.attrs, currentNode.attrs, 'textboxes')) {
            currentNode = n
            textboxes.sync(n.attrs.textboxes as TextboxDisplay[] | null)
            return true
          }
          // other attribute change (resize, table commit, ...): recreate DOM
          return false
        },
        // cell edits live in the DOM until committed on focusout; never re-parse
        ignoreMutation: () => true,
        stopEvent: (event: Event) => {
          const target = event.target as HTMLElement | null
          if (target?.closest?.('.doc-formula-edit')) return true
          // Let ProseMirror plugins receive handle presses; floating-object
          // dragging is implemented at the editor-view level.
          if (target?.closest?.('.doc-move-handle')) return false
          // Shape bodies (prst textboxes) drag-to-move on a plain press (Word
          // parity); a double-click still reaches the inner editor for the caret
          if (
            event.type === 'mousedown' &&
            (event as MouseEvent).detail < 2 &&
            target?.closest?.('.doc-textbox') &&
            !dom.classList.contains('doc-content-editing') &&
            ((currentNode.attrs.textboxes as TextboxDisplay[] | null)?.[0]?.prst ||
              (currentNode.attrs.textboxes as TextboxDisplay[] | null)?.some(
                (b) => b.drawingSource?.grouped,
              ))
          ) {
            return false
          }
          const contentTarget = target?.closest?.(EDITABLE_PROTECTED_SELECTOR)
          return (
            !!contentTarget &&
            (event.type === 'mousedown' || dom.classList.contains('doc-content-editing'))
          )
        },
        destroy: () => cleanups.forEach((c) => c?.()),
      }
    }
  },
  addProseMirrorPlugins() {
    return protectedBoxPlugins()
  },
})

/**
 * SmartArt / drawing-canvas display: absolutely positioned shapes (picture
 * fills, solid fills, centered texts) at the parse-resolved geometry. All
 * colors are document data (theme-resolved at parse), hence inline. Canvas
 * displays (lockedCanvas) keep raw-size text overflowing the scaled child
 * boxes instead of clipping, like LO renders them.
 */
function diagramSpecOf(diagram: DiagramDisplay): DomSpec {
  const shapeSpecs: DomSpec[] = diagram.shapes.map((s) => {
    // connectors (prst=line, zero cx or cy) render as solid rules along the axis
    if (s.lnHex && (s.wPx <= 0 || s.hPx <= 0)) {
      const w = Math.max(1, s.lnWPx ?? 1)
      const style = (
        s.hPx <= 0
          ? [
              `left:${s.xPx}px`,
              `top:${(s.yPx - w / 2).toFixed(1)}px`,
              `width:${s.wPx}px`,
              `height:${w}px`,
            ]
          : [
              `left:${(s.xPx - w / 2).toFixed(1)}px`,
              `top:${s.yPx}px`,
              `width:${w}px`,
              `height:${s.hPx}px`,
            ]
      )
        .concat(`background:#${s.lnHex}`)
        .join(';')
      return ['span', { class: 'doc-diagram-shape', style }] as DomSpec
    }
    const radius =
      s.prst === 'ellipse' || s.prst === 'circle'
        ? '50%'
        : s.prst === 'roundRect'
          ? `${Math.round(Math.min(s.wPx, s.hPx) * 0.12)}px`
          : '0'
    const style = [
      `left:${s.xPx}px`,
      `top:${s.yPx}px`,
      `width:${s.wPx}px`,
      `height:${s.hPx}px`,
      `border-radius:${radius}`,
      s.fillHex ? `background:#${s.fillHex}` : '',
      s.lnHex
        ? `border:${Math.max(1, s.lnWPx ?? 1)}px solid #${s.lnHex};box-sizing:border-box`
        : '',
      s.rotDeg ? `transform:rotate(${s.rotDeg}deg)` : '',
      s.fontSizePt ? `font-size:${s.fontSizePt}pt` : '',
      s.textColorHex ? `color:#${s.textColorHex}` : '',
    ]
      .filter(Boolean)
      .join(';')
    const kids: DomSpec[] = []
    if (s.imageDataUrl) {
      let imgStyle = 'position:absolute;left:0;top:0;width:100%;height:100%;object-fit:cover'
      if (s.fillRect) {
        const sw = s.wPx * (1 - s.fillRect.l - s.fillRect.r)
        const sh = s.hPx * (1 - s.fillRect.t - s.fillRect.b)
        imgStyle =
          `position:absolute;left:${(s.fillRect.l * s.wPx).toFixed(1)}px;` +
          `top:${(s.fillRect.t * s.hPx).toFixed(1)}px;` +
          `width:${sw.toFixed(1)}px;height:${sh.toFixed(1)}px;max-width:none`
      }
      kids.push(['img', { src: s.imageDataUrl, class: 'doc-diagram-img', style: imgStyle }])
    }
    if (s.texts?.length) {
      kids.push(['span', { class: 'doc-diagram-text' }, s.texts.join('\n')])
    }
    return ['span', { class: 'doc-diagram-shape', style }, ...kids]
  })
  const spanStyle = [
    `width:${diagram.widthPx}px`,
    `height:${diagram.heightPx}px`,
    diagram.floating
      ? `position:absolute;left:${((diagram.offsetXEmu ?? 0) / EMU_PER_PX).toFixed(1)}px;` +
        `top:${((diagram.offsetYEmu ?? 0) / EMU_PER_PX).toFixed(1)}px`
      : '',
  ]
    .filter(Boolean)
    .join(';')
  return [
    'span',
    {
      class: `doc-diagram${diagram.canvas ? ' doc-diagram-canvas' : ''}`,
      style: spanStyle,
    },
    ...shapeSpecs,
  ]
}

/** in-column wrapSquare box in a floated carrier (the box's own style is
 *  rewritten by autogrow): the column-edge margin keeps Word's horizontal
 *  position (negative when the box protrudes), the text-side margin is the
 *  anchor's clearance; a paragraph-relative offset below the anchor top starts
 *  the float (and its exclusion) there — above it Word would clamp the box
 *  onto the page, which the flow cannot express */
function sideWrappedBoxSpec(box: TextboxDisplay, chrome = false): DomSpec {
  const px = (v: number) => `${v.toFixed(1)}px`
  const top = px(Math.max(0, (box.offsetYEmu ?? 0) / EMU_PER_PX))
  const edge = px(box.wrapEdgePx ?? 0)
  const gap = px(box.wrapGapPx ?? 12)
  const margin = box.wrapSide === 'right' ? `${top} ${edge} 0 ${gap}` : `${top} ${gap} 0 ${edge}`
  // a float excludes its whole margin box: the lines above the offset box stay full width
  const shape = top === '0.0px' ? '' : `;shape-outside:inset(${top} 0 0 0)`
  return [
    'div',
    { class: 'doc-textbox-side', style: `float:${box.wrapSide};margin:${margin}${shape}` },
    chrome
      ? shapeRotatorSpec(box, renderTextboxSpec(box, { editorChrome: true }))
      : renderTextboxSpec(box),
  ]
}

/**
 * Inline style of the chrome rotator: the box's float slot plus its paint rank
 * and turn, so the rotator's own rect mirrors the shape. A floating box goes
 * static inside it (its float slot moves up to the rotator); without the slot
 * the rotator would collapse to the zero-size anchor point and the turn would
 * orbit the column instead of the shape. An inline box sizes the rotator by
 * flow, so its only style is the turn.
 */
function shapeRotatorStyle(box: TextboxDisplay): string {
  const parts: string[] = []
  if (box.floating) {
    parts.push(textboxFloatPlacement(box))
    // a static box cannot paint its own rank: the rotator carries it
    if (box.behind) parts.push(`z-index:${Math.min(-1, -1000 + (box.z ?? 0))}`)
    else if (box.z !== undefined) parts.push(`z-index:${Math.max(1, 2 + box.z)}`)
  }
  if (box.rotDeg) parts.push(`transform:rotate(${box.rotDeg}deg)`)
  if (box.drawingSource?.grouped && box.lineStyle) {
    const size = drawingLineSize(box)
    parts.push(`margin-left:-${size.dx}px;margin-top:-${size.dy}px`)
  }
  return parts.join(';')
}

/**
 * The chrome layer of a single shape: a div that mirrors the box rect and
 * carries the rotation transform (the box spec itself renders unturned in the
 * editor), with the resize and rotate handles inside it — so selection frame,
 * handles and shape all turn together, like Word's. The box's own transform
 * still carries the rotation everywhere chrome-free (pagination preview,
 * cells, HTML export), which is why the editor spec suppresses it.
 */
function shapeRotatorSpec(box: TextboxDisplay, boxSpec: DomSpec): DomSpec {
  const style = shapeRotatorStyle(box)
  return [
    'div',
    { class: 'box-rotator', ...(style ? { style } : {}) },
    boxSpec,
    ['span', { class: 'box-resize-handle', contenteditable: 'false' }],
    ['span', { class: 'box-rotate-handle', contenteditable: 'false' }],
  ]
}

/** narrowest column gap beside a float that Word still fills with text (px) */
const MIN_WRAP_SLIVER_PX = 36

/**
 * Word never wraps text into a sliver narrower than a word; CSS break-word
 * shatters it one character per line instead. When a freely positioned float
 * (posOffset X) leaves such a sliver, hand it to the float's margin so text
 * flows above/below (Word behavior). The right-side sliver is only known at
 * layout time ((100% - x - w)), hence the clamp step function: it consumes
 * the whole sliver when below the threshold, else keeps the wrap distance.
 */
function wrapSliverGuardCss(
  wrap: string,
  txPx: number,
  wPx: number,
  distRightPx: number | null,
  /** run images carry the guard on the unrotated img box; the block wrapper already shrink-wraps the turned picture */
  quarterTurnInsetPx = 0,
): string | null {
  if (!(wPx > 0)) return null
  if (wrap.endsWith('-right')) {
    // the margin pins the box, which starts the inset before the visual edge
    return txPx > 0 && txPx < MIN_WRAP_SLIVER_PX
      ? `margin-left:${(txPx - quarterTurnInsetPx).toFixed(1)}px`
      : null
  }
  if (!wrap.endsWith('-left')) return null
  const keep = ((distRightPx && distRightPx > 0 ? distRightPx : 12) - quarterTurnInsetPx).toFixed(1)
  const avail = `100% - ${(txPx + wPx).toFixed(1)}px`
  return (
    `margin-right:clamp(${keep}px, (${MIN_WRAP_SLIVER_PX}px - (${avail})) * 999, ` +
    `max(${keep}px, ${avail}))`
  )
}

/** shared DOM spec for protected blocks (renderHTML + node view) */
function protectedDomSpec(node: PmNode): DomSpec {
  const {
    blockType,
    label,
    previewText,
    imageDataUrl,
    docxIndex,
    table,
    fieldDisplay,
    decorative,
    textboxes,
    formulaDisplay,
    chartDisplay,
  } = node.attrs
  const attrs: Record<string, string> = {
    'data-doc-protected': String(blockType),
    'data-idx': docxIndex === null ? '' : String(docxIndex),
    class: `doc-protected doc-protected-${blockType}`,
  }
  // field/TOC paragraphs keep their paragraph style so document CSS
  // (TOC1 spacing etc.) reaches the wrapper like any styled paragraph
  if (node.attrs.styleId) attrs['data-style'] = String(node.attrs.styleId)
  if (node.attrs.pageBreakBefore) {
    attrs.class += ' page-break-before'
    attrs['data-page-break-label'] = t('editorPageBreak')
  }
  if (node.attrs.invisibleMarker) {
    if (node.attrs.anchorLine) {
      attrs.class += ' doc-protected-anchor-line'
      return ['div', attrs, anchorLineSpec(node.attrs.anchorLine as Record<string, unknown>)]
    }
    attrs.class += ' doc-protected-invisible'
    return ['div', attrs]
  }
  if (decorative) {
    attrs.class += ' doc-protected-rule'
    const { ruleColorHex, ruleThicknessPx, ruleWidthPx } = node.attrs
    // document stroke color/size, not chrome: inline hardcoded values
    let style = ''
    if (ruleColorHex) style += `background:#${String(ruleColorHex)};`
    if (ruleThicknessPx) style += `height:${Number(ruleThicknessPx)}px;`
    if (ruleWidthPx) style += `width:${Number(ruleWidthPx)}px;max-width:100%;`
    const lineAttrs: Record<string, string> = { class: 'doc-rule-line' }
    // floating rule: the paragraph keeps its own empty line (Word), the stroke
    // overlays it at the anchor's paragraph offset
    if (node.attrs.anchorLine) {
      attrs.class += ' doc-protected-rule-anchored'
      const offX = Number(node.attrs.imageOffsetXEmu ?? 0)
      const offY = Number(node.attrs.imageOffsetYEmu ?? 0)
      if (offX) style += `left:${Math.round((offX / 12700) * 100) / 100}pt;`
      if (offY) style += `top:${Math.round((offY / 12700) * 100) / 100}pt;`
      if (style) lineAttrs.style = style
      return [
        'div',
        attrs,
        anchorLineSpec(node.attrs.anchorLine as Record<string, unknown>),
        ['span', lineAttrs],
      ]
    }
    if (style) lineAttrs.style = style
    return ['div', attrs, ['span', lineAttrs]]
  }
  if (Array.isArray(textboxes) && textboxes.length > 0) {
    attrs.class += ' doc-protected-textboxes'
    // paragraph justification centers inline shapes (WordArt) like Word
    const boxAlign = node.attrs.imageAlign
    if (boxAlign === 'center' || boxAlign === 'right') {
      attrs.class += ` doc-protected-boxes-${boxAlign}`
    }
    const boxes = placedDrawingBoxes(textboxes as TextboxDisplay[], node.attrs)
    if (boxes.some((b) => b.drawingSource?.grouped)) attrs.class += ' doc-protected-drawing-group'
    const diagram = node.attrs.diagramDisplay as DiagramDisplay | null
    // every box floats at its own anchor offset (wrapNone / multi-drawing
    // paragraphs): the wrapper leaves the flow like Word instead of stacking.
    // An inline drawing sharing the paragraph keeps its flow line while the
    // floats still leave it — stacking a page-sized floating shape into the
    // flow buried the whole page under it (prod cover sheets).
    const floatingBoxes = boxes.filter((b) => b.floating)
    const anyFloating = floatingBoxes.length > 0 && (!diagram || diagram.floating)
    const allFloating = anyFloating && floatingBoxes.length === boxes.length
    const strayRuns = node.attrs.strayRuns as Run[] | null
    let strayStyle = ''
    const sideBox = boxes.length === 1 && !diagram && boxes[0].wrapSide ? boxes[0] : null
    // an inline text box starts at its paragraph's left indent like Word
    // (floating boxes measure their own offset from the column instead)
    const indentTwips = node.attrs.imageIndentLeftTwips as number | null
    if (!anyFloating && indentTwips && boxAlign !== 'center' && boxAlign !== 'right') {
      attrs.style = `margin-left:${indentTwips / 20}pt`
    }
    if (anyFloating) {
      attrs.class += ' doc-protected-floating'
      // behindDoc anchors paint under the body text (Word z-order); mirrors
      // the behind-image z band
      if (boxes.every((b) => b.behind)) attrs.class += ' doc-protected-behind'
      // page-pinned cover art: the wrapper stays un-positioned so the boxes'
      // absolute page coordinates resolve against the page box
      if (boxes.every((b) => b.pagePinned)) attrs.class += ' doc-protected-pagepinned'
      // wrapTopAndBottom band: the wrapper reserves flow height down to the
      // lowest such box bottom so following text resumes below (min-height,
      // not a sum — stray flow content on the same paragraph must not add)
      const bands = [
        ...boxes
          .filter((b) => textboxBandBottom(b) > 0)
          .map((b) => [
            Math.max(0, Math.round(textboxBandTop(b))),
            Math.round(textboxBandBottom(b)),
          ]),
        ...drawingGroupBands(boxes, node.attrs),
      ]
      const band = Math.max(0, ...bands.map(([, bottom]) => bottom))
      if (band > 0) {
        attrs.style = `min-height:${band}px`
        // consecutive anchor paragraphs share the page in Word: expose the raw
        // band geometry so syncAnchorBands can lay a run out band-exclusively
        attrs['data-band'] = String(Math.round(band))
        // column-spanning wrapSquare band: pagination keeps the box on its
        // anchor's page and lets the band overflow the bottom margin (Word)
        if (boxes.some((b) => b.bandOverflow)) attrs['data-band-keep'] = '1'
        if (boxes.some((b) => b.bandBeside)) attrs['data-band-beside'] = '1'
        attrs['data-bands'] = bands.map(([top, bottom]) => `${top}:${bottom}`).join(' ')
      } else {
        const inlineH = Math.max(0, ...boxes.map((b) => b.inlineExtentPx ?? 0))
        if (inlineH > 0) attrs.style = `min-height:${inlineH}px`
      }
      // the wrapper inherits the page's grid-snapped line-height; snapToGrid=0
      // keeps the anchor line natural (textbox paragraphs keep their own struts)
      if (node.attrs.anchorSnapToGrid === false) {
        attrs.style =
          `${attrs.style ? `${attrs.style};` : ''}` +
          'line-height:calc(var(--doc-line-factor,1.2) * 1em * var(--doc-line-mult,1))'
      }
      // stray text keeps the anchor paragraph's flow line in Word, so the
      // wrapper must not collapse to height 0 (next block would overlap it)
      if (strayRuns?.length) attrs.class += ' doc-protected-floating-stray'
      // Word reserves the anchor paragraph's own (empty) line even when its
      // runs carry only anchored drawings — page-pinned ones too (JP flowchart
      // docs anchor paragraph-relative labels below runs of pinned shapes;
      // collapsed pinned lines pulled every later anchor up)
      else attrs.class += ' doc-protected-floating-stray'
    } else if (sideBox) {
      // body text (the anchor paragraph's own runs and the blocks after it)
      // flows beside the floated box like Word's square wrap
      attrs.class += ' doc-protected-wrapside'
    } else {
      const offsetX = node.attrs.imageOffsetXEmu
      const offsetY = node.attrs.imageOffsetYEmu
      if (offsetX != null || offsetY != null) {
        const dx = Number(offsetX ?? 0) / EMU_PER_PX
        const dy = Number(offsetY ?? 0) / EMU_PER_PX
        attrs.style = `${attrs.style ? `${attrs.style};` : ''}transform:translate(${dx}px,${dy}px)`
        // the translate paints the block off its flow slot; pagination measures the slot
        attrs['data-anchor-dy'] = String(dy)
        // the drawing offset moves the boxes only; stray text stays put
        strayStyle = `transform:translate(${-dx}px,${-dy}px)`
      }
    }
    // a single shape's chrome (selection handles) rides a rotator layer that
    // carries the box's rotation, so the handles turn with the shape like
    // Word's; multi-box nodes keep per-box autogrowth with no chrome
    const singleBox = boxes.length === 1 && !diagram
    const children: DomSpec[] = sideBox
      ? [sideWrappedBoxSpec(sideBox, singleBox)]
      : singleBox
        ? [shapeRotatorSpec(boxes[0], renderTextboxSpec(boxes[0], { editorChrome: true }))]
        : boxes.map((b) =>
            b.drawingSource?.grouped
              ? shapeRotatorSpec(b, renderTextboxSpec(b, { editorChrome: true }))
              : renderTextboxSpec(b),
          )
    // the anchor paragraph's own text (e.g. a heading sharing its paragraph
    // with a sidebar box) renders as a display-only line before the boxes
    if (strayRuns?.length) {
      const strayAttrs: Record<string, string> = { class: 'doc-textbox-stray' }
      // a numbered anchor paragraph lays its line out like a .doc-li: the w:ind
      // feeds the marker-box geometry instead of plain margins
      const listed = node.attrs.strayList != null
      if (listed) strayAttrs.class += ' doc-li-stray'
      // the anchor paragraph's own w:ind: a large right indent carves the wrap
      // column beside the box; without it the stray line runs under the box
      const ind = node.attrs.strayIndent as StrayIndent | null
      const indCss = ind
        ? [
            ind.leftTwips ? `${listed ? '--li-left' : 'margin-left'}:${ind.leftTwips / 20}pt` : '',
            ind.rightTwips ? `margin-right:${ind.rightTwips / 20}pt` : '',
            ind.firstLineTwips && listed && ind.firstLineTwips < 0
              ? `--li-hang:${-ind.firstLineTwips / 20}pt`
              : ind.firstLineTwips
                ? `text-indent:${ind.firstLineTwips / 20}pt`
                : '',
          ]
            .filter(Boolean)
            .join(';')
        : ''
      const align = node.attrs.strayAlign as string | null
      const alignCss = align === 'center' || align === 'right' ? `text-align:${align}` : ''
      const line = node.attrs.anchorLine as Record<string, unknown> | null
      let lineCss = line ? strayLineCss(anchorLineSpec(line), strayAttrs) : ''
      // space-after lives on the wrapper: inside the flow-root it cannot
      // collapse with the next block's space-before (Word takes the max)
      const lineDecls = lineCss.split(';').filter(Boolean)
      const mbAt = lineDecls.findIndex((d) => d.trim().startsWith('margin-bottom:'))
      if (mbAt >= 0) {
        const [mb] = lineDecls.splice(mbAt, 1)
        lineCss = lineDecls.join(';')
        attrs.style = attrs.style ? `${attrs.style};${mb}` : mb
      }
      const tabCss =
        line && strayRuns.some((r) => r.text.includes('\t')) ? strayTabCss(line, ind) : ''
      const strayCss = [lineCss, tabCss, strayStyle, indCss, alignCss].filter(Boolean).join(';')
      if (strayCss) strayAttrs.style = strayCss
      if (node.attrs.strayStyleId) strayAttrs['data-style'] = String(node.attrs.strayStyleId)
      const stray: DomSpec = ['div', strayAttrs, ...strayRuns.flatMap((run) => strayRunSpecs(run))]
      // a float shortens only the lines laid out after it
      if (sideBox) children.push(stray)
      else children.unshift(stray)
    } else if (
      attrs.class.includes('doc-protected-floating-stray') &&
      allFloating &&
      (fieldDisplay as FieldDisplay | null)?.kind !== 'pageBreak'
    ) {
      // the anchor paragraph's empty line (the break-chip branch below renders
      // its own stray line instead; a static inline drawing is its own line).
      // With the paragraph's own format at hand the line carries its style,
      // spacing and line rule like Word's empty anchor paragraph
      const line = node.attrs.anchorLine as Record<string, unknown> | null
      if (line) {
        const spec = anchorLineSpec(line)
        const lineAttrs = spec[1] as Record<string, string>
        lineAttrs.class += ' doc-anchor-strut'
        children.unshift(spec)
      } else children.unshift(['div', { class: 'doc-anchor-strut' }, ['br']])
    }
    if (diagram?.shapes?.length) children.push(diagramSpecOf(diagram))
    // a turned single box draws its selection frame itself: the wrapper border
    // is axis-aligned around a box the rotator has turned (Word turns both)
    if (singleBox && boxes[0].rotDeg) attrs.class += ' has-turned-box'
    // page-type w:br the anchor paragraph carries next to the boxes: Word keeps
    // the anchor's flow line, so render the break chip as a stray line (nonzero
    // height — a zero-height carrier cannot advance the pagination Y coordinate)
    if ((fieldDisplay as FieldDisplay | null)?.kind === 'pageBreak') {
      attrs.class += ' doc-protected-floating-stray'
      const spec = renderFieldSpec(fieldDisplay as FieldDisplay)
      if (spec) children.push(spec)
    }
    const groups = new Map<
      number,
      NonNullable<NonNullable<TextboxDisplay['drawingSource']>['group']>
    >()
    for (const { drawingSource: source } of boxes)
      if (source?.group) groups.set(source.drawingIndex, source.group)
    const handles = [...groups].map(([index, group]) => {
      const move = drawingGroupTranslations(node.attrs)[index]
      const x = (group.originXEmu + (move?.dxEmu ?? 0)) / DRAWING_EMU_PER_PX
      const y = (group.originYEmu + (move?.dyEmu ?? 0)) / DRAWING_EMU_PER_PX
      return moveHandleSpec(t('editorMoveTextbox'), {
        'data-drawing-group': String(index),
        style: `left:${x - 14}px;top:${y - 14}px`,
      })
    })
    if (!groups.size || boxes.some((box) => !box.drawingSource?.group))
      handles.push(moveHandleSpec(t('editorMoveTextbox')))
    return ['div', attrs, ...handles, ...children]
  }
  // empty section-break paragraphs (page-per-section converter output): Word
  // shows nothing here, so render a near-invisible strip (hover reveals it)
  if (label === 'Section break paragraph' && !previewText) {
    attrs.class += ' doc-protected-sectbreak'
    return ['div', attrs, ['span', { class: 'doc-sectbreak-label' }, t('editorSectionBreak')]]
  }
  // TOC field boundary paragraphs (fldChar begin + instruction / lone fldChar
  // end) have no visible result; Word shows nothing there either, so they get
  // the same near-invisible strip (hover/selection reveals the label)
  if (
    !previewText &&
    !fieldDisplay &&
    (label === 'Auto TOC (updates when opened in Word)' || label === 'Field end marker')
  ) {
    attrs.class += ' doc-protected-sectbreak'
    return ['div', attrs, ['span', { class: 'doc-sectbreak-label' }, String(label)]]
  }
  if (blockType === 'image' && imageDataUrl) {
    const {
      imageWidthPx,
      imageHeightPx,
      imageAlign,
      imageWrap,
      imageCrop,
      imageFillRect,
      imageRotDeg,
    } = node.attrs
    // clipboard round-trip payload (r136): parseHTML rebuilds the image from
    // the inner img src plus these display attrs; without it a copied picture
    // pasted back as an attribute-less "protected content" shell
    attrs['data-image-meta'] = imageMetaJson(node.attrs)
    if (imageAlign === 'center' || imageAlign === 'right') {
      attrs['style'] = `text-align:${imageAlign}`
    }
    // caption text sharing the picture's paragraph (SEQ figure numbers) sits under it
    const captionSpec = fieldDisplay ? renderFieldSpec(fieldDisplay as FieldDisplay) : null
    const pageBreakChip = (fieldDisplay as FieldDisplay | null)?.kind === 'pageBreak'
    const imageCaption: DomSpec[] = captionSpec
      ? pageBreakChip
        ? [captionSpec]
        : [['div', { class: 'doc-img-caption' }, captionSpec]]
      : []
    // a side-wrapped picture no text fits beside floats at its offset with the
    // wrapper reserving its band (a CSS float would drop below the neighbour)
    const banded =
      node.attrs.imageBand === true &&
      /-(?:left|right)$/.test(String(imageWrap ?? '')) &&
      node.attrs.imageOffsetXEmu != null &&
      Number(imageHeightPx) > 0
    if (banded) attrs.class += ' doc-img-float img-wrap-band'
    else if (imageWrap) attrs.class += ` img-wrap-${String(imageWrap)}`
    // an in-line picture's paragraph spaces like a text paragraph: direct
    // w:spacing inline, style/docDefaults spacing through the document CSS
    else attrs.class += ' doc-img-para'
    const imageLeadingText = String(node.attrs.imageLeadingText ?? '')
    const cjkFixedLeadingSpaces =
      !imageWrap &&
      /^[ ]+$/.test(imageLeadingText) &&
      !!node.attrs.imageLeadingFont &&
      isCjkFontName(String(node.attrs.imageLeadingFont))
    // paragraph indents place the picture like its (possibly empty) first line;
    // anchored pictures position from the column instead and ignore them
    if (!imageWrap) {
      // the picture line's auto multiple (Word probe: (m - 1) x the mark's
      // single line below the picture, styles.css pads it from these vars);
      // a direct fixed rule or explicit single overrides an inherited multiple
      const lineRule = node.attrs.imageParagraphLineRule as 'auto' | 'atLeast' | 'exact' | null
      const lineTwips =
        node.attrs.imageParagraphLineTwips != null
          ? Number(node.attrs.imageParagraphLineTwips)
          : null
      const lineMult =
        lineRule === 'exact' || lineRule === 'atLeast'
          ? 1
          : lineTwips
            ? cssAutoLineMult('auto', lineTwips, undefined)
            : undefined
      const markFactor = pictureMarkLineFactor(
        node.attrs.imageMarkFont ? String(node.attrs.imageMarkFont) : null,
        node.attrs.imageMarkFontEastAsia ? String(node.attrs.imageMarkFontEastAsia) : null,
      )
      const paragraphLayout = [
        // a direct rule also unpins a style-level exact/atLeast (--doc-line-fixed)
        lineMult ? `--doc-line-mult:${lineMult};--doc-line-fixed:0` : '',
        markFactor ? `--doc-line-factor:${markFactor}` : '',
        node.attrs.imageMarkSizeHalfPoints
          ? `font-size:${Number(node.attrs.imageMarkSizeHalfPoints) / 2}pt`
          : '',
        ...effectivePPrCss({
          spaceBeforeTwips: node.attrs.imageParagraphSpaceBefore as number | null,
          spaceAfterTwips: node.attrs.imageParagraphSpaceAfter as number | null,
          spaceBeforeAuto: node.attrs.imageParagraphSpaceBeforeAuto as boolean | null,
          spaceAfterAuto: node.attrs.imageParagraphSpaceAfterAuto as boolean | null,
          additiveSpacing: node.attrs.imageParagraphAdditiveSpacing as boolean | null,
          indentLeftTwips: (node.attrs.imageParagraphIndentLeft as number | null) || null,
          indentRightTwips: (node.attrs.imageParagraphIndentRight as number | null) || null,
          indentFirstLineTwips: cjkFixedLeadingSpaces
            ? null
            : (node.attrs.imageParagraphIndentFirstLine as number | null) || null,
        }),
        // effectExtent (shadow/glow room) is part of the picture line in Word;
        // passed as vars so the typed-grid whole-cell padding rule still wins
        node.attrs.imageEffectExtentTopPx
          ? `--doc-pic-effect-t:${Number(node.attrs.imageEffectExtentTopPx)}px`
          : '',
        node.attrs.imageEffectExtentBottomPx
          ? `--doc-pic-effect-b:${Number(node.attrs.imageEffectExtentBottomPx)}px`
          : '',
      ].filter(Boolean)
      if (paragraphLayout.length) {
        attrs.style = `${attrs.style ? `${attrs.style};` : ''}${paragraphLayout.join(';')}`
      }
    }
    const imageLeadingStyle = [
      node.attrs.imageLeadingFont
        ? `font-family:${cssFontFamily(String(node.attrs.imageLeadingFont))}`
        : '',
    ]
      .filter(Boolean)
      .join(';')
    const imageLeadingSpecs: DomSpec[] =
      imageLeadingText && !cjkFixedLeadingSpaces
        ? [
            [
              'span',
              {
                class: 'doc-image-leading-space',
                ...(imageLeadingStyle ? { style: imageLeadingStyle } : {}),
              },
              imageLeadingText,
            ],
          ]
        : []
    // no-wrap / behind-text anchors leave the flow like floating textboxes:
    // zero-height wrapper (doc-img-float), absolutely positioned inner wrap
    // (Word overlays them on the text instead of reserving a line)
    const explicitSpaceWidthPx = Number(node.attrs.imageLeadingExplicitSpaceWidthPx ?? 0)
    const implicitSpaceCount = Number(
      node.attrs.imageLeadingImplicitSpaceCount ??
        (explicitSpaceWidthPx > 0 ? 0 : imageLeadingText.length),
    )
    let imgWrapTransform = cjkFixedLeadingSpaces
      ? `margin-left:calc(${Number(node.attrs.imageParagraphIndentFirstLine ?? 0) / 15 + explicitSpaceWidthPx}px + ${implicitSpaceCount * 0.5}em)`
      : ''
    let imgFloatPos = ''
    const imgWrapData: Record<string, string> = {}
    const geom = resolveAnchor(blockPictureAnchor(node.attrs), {}, BLOCK_PICTURE_CTX)
    const relV = geom.yOrigin
    const pageRelV = geom.pageRelY
    // positionH page: the offset measures from the paper edge, one left margin before the column
    const pageRelH = geom.xOrigin === 'page'
    const fromPageX = (v: string): string =>
      pageRelH ? `calc(${v} - var(--doc-margin-left,0px))` : v
    // a quarter-turned picture keeps its extent box (turned about its centre)
    // while the flow reserves the swapped bounding box, so in-flow offsets
    // shift by half the side difference
    const qt = quarterTurnInsetPx(Number(imageWidthPx), Number(imageHeightPx), imageRotDeg)
    // in-line pictures snap to whole cells under a typed grid (doc-style-css)
    if (!imageWrap && Number(imageHeightPx) > 0) {
      attrs.style = `${attrs.style ? `${attrs.style};` : ''}--doc-obj-h:${(Number(imageHeightPx) + 2 * qt).toFixed(1)}px`
    }
    // the vertical posOffset margin must not be clobbered by a wrap-distance
    // margin-top below (distT is clearance, the offset is position — position wins)
    let hasOffsetTopMargin = false
    // the overlay picture's anchor paragraph keeps its own (empty) line in
    // the flow (Word); the picture positions against that line's top
    const overlayLine =
      (imageWrap === 'front' || imageWrap === 'behind') && node.attrs.anchorLine
        ? [anchorLineSpec(node.attrs.anchorLine as Record<string, unknown>)]
        : []
    // leading spaces/tabs replace the br on the paragraph-mark line (Word: one
    // line box); the zero-width space keeps the box if the run has no advance
    if (overlayLine.length && imageLeadingSpecs.length) {
      overlayLine[0].splice(2, 1, ...imageLeadingSpecs.splice(0), '\u200B')
    }
    if (imageWrap === 'front' || imageWrap === 'behind') {
      attrs.class += overlayLine.length ? ' doc-img-float doc-img-float-line' : ' doc-img-float'
      // z-index bands keep behind-text pictures under the body text and
      // front pictures over it, while imageZOrder ranks overlapping anchors
      // within each band (Word bring-forward / send-back).
      const z = node.attrs.imageZOrder != null ? Number(node.attrs.imageZOrder) : 0
      // behind band: negative (below text). front band: >=1 (above text; the
      // text layer sits at auto/0). Parse compresses wild relativeHeight
      // values to compact ranks, but the floor still guards the band: the
      // wrap semantics always win over the rank. No ceiling — the editor
      // content root is isolated (styles.css), so ranks can never climb
      // above editor chrome outside it (table handles, menus).
      const zi = imageWrap === 'behind' ? Math.min(-1, -1000 + z) : Math.max(1, 2 + z)
      const imgZIndexCss = `;z-index:${Math.round(zi)}`
      const posH = geom.xAlign
      const tx = geom.x ?? 0
      const ty = geom.y ?? 0
      const topCss =
        relV === 'page'
          ? `calc(${ty.toFixed(1)}px - var(--doc-margin-top,0px))`
          : `${ty.toFixed(1)}px`
      if (pageRelV && (geom.y != null || geom.yAlign === 'top')) {
        imgWrapData['data-page-rel-v'] = '1'
        if (relV === 'page') imgWrapData['data-page-rel-from'] = 'page'
      }
      // page/margin-relative X is absolute on the page: the column-layout
      // counter-translate keys on this so a right-column anchor does not drag
      // the picture one column further right (textboxes do the same)
      if (geom.pageRelX) {
        imgWrapData['data-page-rel-x'] = '1'
        if (pageRelH) imgWrapData['data-page-rel-x-from'] = 'page'
      }
      if (posH === 'center') {
        imgFloatPos = `left:50%;top:${topCss}${imgZIndexCss}`
        imgWrapTransform = 'transform:translateX(-50%)'
      } else if (posH === 'right') {
        imgFloatPos = `right:0;top:${topCss}${imgZIndexCss}`
      } else {
        imgFloatPos = `left:${fromPageX(`${tx.toFixed(1)}px`)};top:${topCss}${imgZIndexCss}`
      }
    } else if (banded) {
      const tx = geom.x ?? 0
      const ty = geom.y ?? 0
      const bottom =
        ty + Number(imageHeightPx) + Number(node.attrs.imageWrapDistBottomEmu ?? 0) / EMU_PER_PX
      // a page-top pinned band (cover art) starts above the anchor paragraph
      const aboveAnchor = (px: number): string =>
        relV === 'page'
          ? `calc(${px.toFixed(1)}px - var(--doc-margin-top,0px))`
          : `${px.toFixed(1)}px`
      imgFloatPos = `left:${tx.toFixed(1)}px;top:${aboveAnchor(ty)}`
      attrs.style = `${attrs.style ? `${attrs.style};` : ''}min-height:${aboveAnchor(Math.max(0, bottom))}`
    } else if (imageWrap) {
      // In-flow wraps (square/tight/through/topBottom) honor a numeric
      // posOffset so a dragged picture stays where it was dropped (Word
      // WYSIWYG): X measures from the column start, Y from the anchor
      // paragraph top — matching the saved relativeFrom column/paragraph.
      const wrapperCss: string[] = []
      const target = pageRelVTarget(geom)
      if (target) {
        // page position on the landing page: the engine resolves the shift like
        // w:tblpY (a keyword aligns in the band like w:tblpYSpec)
        attrs['data-tblp-vy'] = target.yPx.toFixed(1)
        attrs['data-tblp-vanchor'] = target.band
        if (target.spec) attrs['data-tblp-vspec'] = target.spec
        if (node.attrs.imageNoOverlap) attrs['data-picture-no-overlap'] = '1'
        wrapperCss.push('margin-top:var(--tblp-dy,0px)')
        if (imageWrap !== 'topBottom')
          wrapperCss.push('shape-outside:inset(var(--tblp-dy,0px) 0 0 0)')
        // an offset places the extent box (visual lifted by the turn inset);
        // wp:align top pins the turned bounding box itself
        if (qt && geom.y != null) imgWrapTransform = `margin-top:${(-qt).toFixed(1)}px`
        hasOffsetTopMargin = true
      } else if (geom.y != null || qt) {
        // the offset places the extent box; the quarter turn about its centre
        // lifts the visual (and the text exclusion) by the inset
        const ty = (geom.y ?? 0) - qt
        // a negative offset lifts via the inner wrap so the flow band keeps
        // its height (Word: logo above its anchor line must not push)
        if (ty < 0) imgWrapTransform = `margin-top:${ty.toFixed(1)}px`
        else if (ty > 0) {
          if (imageWrap === 'topBottom') {
            // The space belongs to the picture's paragraph. A collapsible
            // margin disappears when the paragraph opens a page.
            wrapperCss.push(`padding-top:${ty.toFixed(1)}px`)
          } else {
            wrapperCss.push(`margin-top:${ty.toFixed(1)}px`)
            wrapperCss.push(`shape-outside:inset(${ty.toFixed(1)}px 0 0 0)`)
            // pagination measures the anchor slot, not the painted top: a
            // picture placed low on its anchor's page must not read as a
            // block starting there (the page turned at its top, carrying it
            // and its anchor to the next page). Word keeps it with its anchor
            // when it fits below the anchor's top (floated blocks' rule)
            attrs['data-anchor-dy'] = ty.toFixed(1)
          }
          hasOffsetTopMargin = true
        }
      }
      if (geom.x != null) {
        const tx = geom.x
        const w = Number(imageWidthPx ?? 0)
        if (imageWrap === 'topBottom') {
          // an explicit X replaces the centered slot
          wrapperCss.push('text-align:left')
          imgWrapTransform =
            (imgWrapTransform ? `${imgWrapTransform};` : '') +
            `margin-left:${fromPageX(`${(tx + qt).toFixed(1)}px`)}`
        } else if (String(imageWrap).endsWith('-right') && w > 0) {
          // right floats position from the right edge: colW − x − width; the
          // 60% float clamp would shift the math, and Word never shrinks a
          // freely positioned picture
          wrapperCss.push(
            `margin-right:max(100% - ${(tx + w - qt).toFixed(1)}px${pageRelH ? ' + var(--doc-margin-left,0px)' : ''}, -1 * var(--doc-margin-right,0px))`,
            'max-width:none',
          )
        } else {
          wrapperCss.push(`margin-left:${fromPageX(`${(tx + qt).toFixed(1)}px`)}`, 'max-width:none')
        }
      } else if (geom.xAlign && geom.xAlign !== 'left') {
        // wp:align center / right in the margin (= column) or page band; a
        // right-hugging float already sits at the band's right edge
        const w = Number(imageWidthPx ?? 0) + 2 * qt
        const band = pageRelH
          ? 'calc(100% + var(--doc-margin-left,0px) + var(--doc-margin-right,0px))'
          : '100%'
        const x =
          geom.xAlign === 'center'
            ? `calc((${band} - ${w.toFixed(1)}px) / 2)`
            : `calc(${band} - ${w.toFixed(1)}px)`
        if (imageWrap === 'topBottom') {
          wrapperCss.push('text-align:left')
          imgWrapTransform =
            (imgWrapTransform ? `${imgWrapTransform};` : '') + `margin-left:${fromPageX(x)}`
        } else if (!String(imageWrap).endsWith('-right')) {
          wrapperCss.push(`margin-left:${fromPageX(x)}`, 'max-width:none')
        }
      }
      if (wrapperCss.length) {
        attrs['style'] = `${attrs['style'] ? `${attrs['style']};` : ''}${wrapperCss.join(';')}`
      }
    }
    // wrap distances apply to in-flow wraps only: wrapNone (front/behind)
    // anchors ignore them in Word, and margins on the zero-height wrapper
    // would displace the following flow content
    if (imageWrap && imageWrap !== 'front' && imageWrap !== 'behind' && !banded) {
      const distancePx = (attr: string): number | null =>
        node.attrs[attr] != null ? Number(node.attrs[attr]) / EMU_PER_PX : null
      const top = distancePx('imageWrapDistTopEmu')
      const bottom = distancePx('imageWrapDistBottomEmu')
      const left = distancePx('imageWrapDistLeftEmu')
      const right = distancePx('imageWrapDistRightEmu')
      const distances = [
        !hasOffsetTopMargin && top != null ? `margin-top:${top.toFixed(1)}px` : '',
        bottom != null ? `margin-bottom:${bottom.toFixed(1)}px` : '',
        String(imageWrap).endsWith('-right') && left != null
          ? `margin-left:${left.toFixed(1)}px`
          : '',
        String(imageWrap).endsWith('-left') && right != null
          ? `margin-right:${right.toFixed(1)}px`
          : '',
      ].filter(Boolean)
      if (distances.length) {
        attrs.style = `${attrs.style ? `${attrs.style};` : ''}${distances.join(';')}`
      }
      if (geom.x != null && imageWrap !== 'topBottom') {
        const guard = wrapSliverGuardCss(
          String(imageWrap),
          geom.x + qt,
          qt ? Number(imageHeightPx ?? 0) : Number(imageWidthPx ?? 0),
          node.attrs.imageWrapDistRightEmu != null
            ? Number(node.attrs.imageWrapDistRightEmu) / EMU_PER_PX
            : null,
        )
        if (guard) attrs.style = `${attrs.style ? `${attrs.style};` : ''}${guard}`
      }
    }
    const imgAttrs: Record<string, string> = {
      src: String(imageDataUrl),
      class: 'doc-protected-img',
    }
    const filterCss = pictureFilterCss(node.attrs.imageEffects as ImageEffects | null)
    // a side float capped by the wrapper's max-width scales, never squashes
    const sideFloat = !banded && /-(?:left|right)$/.test(String(imageWrap ?? ''))
    if (imageWidthPx) {
      imgAttrs['style'] =
        `width:${Number(imageWidthPx)}px;` +
        (imageHeightPx
          ? sideFloat
            ? `height:auto;aspect-ratio:${Number(imageWidthPx)}/${Number(imageHeightPx)}`
            : `height:${Number(imageHeightPx)}px`
          : 'height:auto') +
        (qt || (pageRelH && imageWrap) ? ';max-width:none' : '')
    }
    // picture outline (document data, not chrome): border adds outside the
    // extent, approximating Word's centered stroke
    const ib = node.attrs.imageBorder as { color: string; widthPt: number } | null
    const borderCss = ib
      ? `border:${((ib.widthPt * 96) / 72).toFixed(1)}px solid #${String(ib.color).replace(/[^0-9A-Fa-f]/g, '')}`
      : ''
    const xf = pictureTransformFns(imageRotDeg, node.attrs.imageFlipH, node.attrs.imageFlipV)
    // in-flow pictures reserve the quarter-turned bounding box (Word turns the
    // extent box about its centre); overlays keep their zero footprint
    const qtMargin = imgFloatPos ? '' : quarterTurnMarginCss(qt)
    // a:srcRect source crop / a:fillRect fill placement: an overflow-hidden
    // window at the declared extent over a scaled and offset image
    const rect = (imageCrop ?? imageFillRect) as {
      l: number
      t: number
      r: number
      b: number
    } | null
    if (rect && imageWidthPx && imageHeightPx) {
      const W = Number(imageWidthPx)
      const H = Number(imageHeightPx)
      imgAttrs['style'] = cropImageStyle(W, H, rect, !!imageCrop, filterCss)
      // the crop wrap carries the positioning margins itself, so the footprint
      // inset folds into them instead of replacing them
      const cropWrapMargins = foldQuarterTurnMargins(
        imgFloatPos ? 0 : qt,
        imgWrapTransform.startsWith('transform:') ? '' : imgWrapTransform,
      )
      // rot/flip turn the whole crop window, not the source inside it
      const wrapXf = [
        ...(imgWrapTransform.startsWith('transform:')
          ? [imgWrapTransform.slice('transform:'.length)]
          : []),
        ...xf,
      ]
      return [
        'div',
        attrs,
        moveHandleSpec(t('editorMoveImage')),
        ...(imageWrap ? [imageAnchorMarkerSpec()] : []),
        ...imageLeadingSpecs,
        ...overlayLine,
        [
          'span',
          {
            class: 'doc-img-wrap doc-img-crop',
            style: `position:${imgFloatPos ? `absolute;${imgFloatPos}` : 'relative'};display:inline-block;width:${W}px;height:${H}px${wrapXf.length ? `;transform:${wrapXf.join(' ')}` : ''}${cropWrapMargins ? `;${cropWrapMargins}` : ''}${borderCss ? `;${borderCss}` : ''}`,
          },
          [
            'span',
            {
              class: 'doc-img-crop-viewport',
              style: 'position:absolute;inset:0;overflow:hidden',
            },
            ['img', imgAttrs],
          ],
          ...imageSelectionControlsSpec(),
        ],
        ...imageCaption,
      ]
    }
    if (xf.length) {
      imgAttrs['style'] =
        `${imgAttrs['style'] ? `${imgAttrs['style']};` : ''}transform:${xf.join(' ')}`
    }
    if (filterCss) {
      imgAttrs['style'] = `${imgAttrs['style'] ? `${imgAttrs['style']};` : ''}${filterCss}`
    }
    if (borderCss) {
      imgAttrs['style'] = `${imgAttrs['style'] ? `${imgAttrs['style']};` : ''}${borderCss}`
    }
    if (qtMargin) {
      imgAttrs['style'] = `${imgAttrs['style'] ? `${imgAttrs['style']};` : ''}${qtMargin}`
    }
    return [
      'div',
      attrs,
      moveHandleSpec(t('editorMoveImage')),
      ...(imageWrap ? [imageAnchorMarkerSpec()] : []),
      ...imageLeadingSpecs,
      ...overlayLine,
      [
        'span',
        {
          class: 'doc-img-wrap',
          ...imgWrapData,
          ...(imgFloatPos || imgWrapTransform
            ? {
                style: `${imgFloatPos ? `position:absolute;${imgFloatPos};` : ''}display:inline-block${imgWrapTransform ? `;${imgWrapTransform}` : ''}`,
              }
            : {}),
        },
        ['img', imgAttrs],
        ...imageSelectionControlsSpec(),
      ],
      ...imageCaption,
    ]
  }
  if (blockType === 'table' && table && (table as TableModel).rows?.length) {
    return [
      'div',
      attrs,
      moveHandleSpec(t('editorMoveTable')),
      renderTableSpec(table as TableModel),
    ]
  }
  if ((chartDisplay as ChartDisplay | null)?.series?.length) {
    attrs.class += ' doc-protected-chart'
    // caption text sharing the chart's paragraph (SEQ figure numbers) sits under the plot
    const caption = fieldDisplay ? renderFieldSpec(fieldDisplay as FieldDisplay) : null
    const chart = chartDisplay as ChartDisplay
    const styles = [attrs.style, chart.heightPx ? `--doc-obj-h:${chart.heightPx}px` : '']
    if (node.attrs.imageWrap === 'topBottom') {
      const x = Number(node.attrs.imageOffsetXEmu ?? 0) / EMU_PER_PX
      const y = Number(node.attrs.imageOffsetYEmu ?? 0) / EMU_PER_PX
      styles.push(`padding-top:${Math.max(0, y)}px`, `--doc-chart-offset-x:${x}px`)
    } else {
      const align = node.attrs.imageAlign
      if (align === 'center' || align === 'right') styles.push('--doc-chart-offset-x:auto')
      if (align === 'right') styles.push('--doc-chart-margin-right:0px')
    }
    attrs.style = styles.filter(Boolean).join(';')
    return [
      'div',
      attrs,
      renderChartSpec(chart, [
        ...(chart.layoutEditable || node.attrs.genChart
          ? [moveHandleSpec(t('editorMoveChart'))]
          : []),
        ...imageSelectionControlsSpec(),
      ]),
      ...(caption ? [['div', { class: 'doc-chart-caption' }, caption] as DomSpec] : []),
    ]
  }
  if (fieldDisplay) {
    const spec = renderFieldSpec(fieldDisplay as FieldDisplay)
    if (spec) {
      attrs.class += ' doc-protected-field'
      const field = fieldDisplay as FieldDisplay
      if (field.deleted && field.markDeleted) attrs.class += ' doc-para-del-collapse'
      if (field.kind === 'text') attrs.class += ' doc-protected-field-text'
      if (field.kind === 'tocLine') attrs.class += ' doc-protected-field-toc'
      // direct paragraph geometry beats the document default the wrapper inherits;
      // a toc line carries its indent on the title cell: the right tab stays on the column edge
      const styles = effectivePPrCss(
        field.kind === 'tocLine'
          ? { ...field, indentLeftTwips: null, indentRightTwips: null, indentFirstLineTwips: null }
          : field,
      )
      if (styles.length > 0) attrs.style = styles.join(';')
      return ['div', attrs, spec]
    }
  }
  if ((formulaDisplay as FormulaDisplay | null)?.tokens?.length) {
    attrs.class += ' doc-protected-formula'
    const formula = formulaDisplay as FormulaDisplay
    if (formula.mathml) attrs.class += ' doc-protected-formula-display'
    const styles: string[] = []
    if (formula.align)
      styles.push(`text-align:${formula.align === 'centerGroup' ? 'center' : formula.align}`)
    styles.push(...effectivePPrCss(formula))
    if (styles.length > 0) attrs.style = styles.join(';')
    return [
      'div',
      attrs,
      moveHandleSpec(t('editorMoveEquation')),
      renderFormulaSpec(formulaDisplay as FormulaDisplay),
    ]
  }
  // SmartArt with a precomputed drawing part: absolutely positioned shapes
  // (picture fills, solid fills, centered texts) at Word's resolved geometry.
  // All colors are document data (theme-resolved at parse), hence inline.
  const diagram = node.attrs.diagramDisplay as DiagramDisplay | null
  if (diagram?.shapes?.length) {
    attrs.class += ' doc-protected-diagram'
    if (diagram.floating) {
      attrs.class += ' doc-protected-floating'
    } else if (diagram.offsetXEmu != null || diagram.offsetYEmu != null) {
      attrs.style =
        `transform:translate(${Number(diagram.offsetXEmu ?? 0) / EMU_PER_PX}px,` +
        `${Number(diagram.offsetYEmu ?? 0) / EMU_PER_PX}px)`
    }
    return ['div', attrs, moveHandleSpec(t('editorMoveImage')), diagramSpecOf(diagram)]
  }
  // Broken picture (missing rel/media): empty frame at the declared extent
  // with centered alt text. Frame/text colors stand in for document content
  // (must look identical in both themes), hence hardcoded inline.
  if (node.attrs.brokenImage) {
    attrs.class += ' doc-protected-broken-img'
    const { imageWidthPx, imageHeightPx, imageAlign } = node.attrs
    if (imageAlign === 'center' || imageAlign === 'right') {
      attrs.style = `text-align:${imageAlign}`
    }
    let style = 'border:1px solid #999;color:#888;'
    if (imageWidthPx) style += `width:${Number(imageWidthPx)}px;`
    if (imageHeightPx) style += `height:${Number(imageHeightPx)}px;`
    return [
      'div',
      attrs,
      ['span', { class: 'doc-broken-img-frame', style }, String(previewText || label || '')],
    ]
  }
  // OLE embed with a packaged preview picture: Word draws just the preview at
  // its declared size (Icon previews carry their own caption inside the
  // metafile) — the friendly type name moves to a hover tooltip
  const oleCaption = label === 'Embedded object' ? oleTypeLabel(node.attrs.oleProgId) : null
  if (imageDataUrl && blockType === 'passthrough') {
    attrs.class += ' doc-protected-ole'
    attrs.title = oleCaption ?? String(label)
    const { imageWidthPx, imageHeightPx, imageAlign } = node.attrs
    if (imageAlign === 'center' || imageAlign === 'right') {
      attrs.style = `text-align:${imageAlign}`
    }
    let imgStyle = ''
    if (imageWidthPx) imgStyle += `width:${Number(imageWidthPx)}px;`
    if (imageHeightPx) imgStyle += `height:${Number(imageHeightPx)}px;`
    return [
      'div',
      attrs,
      [
        'span',
        { class: 'doc-ole-wrap' },
        ['img', { src: String(imageDataUrl), class: 'doc-ole-img', style: imgStyle }],
      ],
    ]
  }
  const children: unknown[] = [
    [
      'span',
      { class: 'doc-protected-label' },
      oleCaption ?? String(label || t('editorProtectedContent')),
    ],
  ]
  if (previewText) children.push(['span', { class: 'doc-protected-preview' }, String(previewText)])
  return ['div', attrs, ...children]
}

/** o:OLEObject ProgID → localized friendly kind */
function oleTypeLabel(progId: unknown): string {
  const id = typeof progId === 'string' ? progId : ''
  if (id.startsWith('Excel.')) return t('editorOleExcel')
  if (id.startsWith('Word.')) return t('editorOleWord')
  if (id.startsWith('PowerPoint.')) return t('editorOlePpt')
  if (id.startsWith('AcroExch')) return t('editorOlePdf')
  return id ? `${t('editorOleGeneric')} (${id.split('.')[0]})` : t('editorOleGeneric')
}

function moveHandleSpec(label: string, attrs?: Record<string, string>): DomSpec {
  return [
    'span',
    {
      ...attrs,
      class: 'doc-move-handle',
      title: label,
      'aria-label': label,
      contenteditable: 'false',
    },
    '↕',
  ]
}

type ImageResizeHandle = 'nw' | 'n' | 'ne' | 'e' | 'se' | 's' | 'sw' | 'w'

const IMAGE_RESIZE_HANDLES: readonly ImageResizeHandle[] = [
  'nw',
  'n',
  'ne',
  'e',
  'se',
  's',
  'sw',
  'w',
]

function imageSelectionControlsSpec(): DomSpec[] {
  return IMAGE_RESIZE_HANDLES.map((direction): DomSpec => [
    'span',
    {
      class: `img-resize-handle img-resize-handle-${direction}`,
      'data-resize-handle': direction,
      contenteditable: 'false',
      draggable: 'false',
      'aria-hidden': 'true',
    },
  ])
}

function imageAnchorMarkerSpec(): DomSpec {
  return [
    'span',
    {
      class: 'doc-image-anchor-marker',
      contenteditable: 'false',
      'aria-hidden': 'true',
    },
    '⚓',
  ]
}

export function buildProtectedDom(node: PmNode): HTMLElement {
  const { dom } = DOMSerializer.renderSpec(document, protectedDomSpec(node) as never)
  const el = dom as HTMLElement
  const mathml = (node.attrs.formulaDisplay as FormulaDisplay | null)?.mathml
  const mathHost = el.querySelector?.('.doc-formula-math')
  if (mathml && mathHost) mathHost.innerHTML = mathml
  el.querySelectorAll?.('.doc-field-math').forEach((host) => {
    host.innerHTML = inlineMathML(host.getAttribute('data-omml') ?? '')
  })
  return el
}

export interface ProtectedContentEditor {
  setEditable(editable: boolean): void
  commit(): void
}

const EDITABLE_PROTECTED_SELECTOR =
  'td, .doc-textbox, .doc-toc-title, .doc-toc-page, .doc-field-text, .doc-formula-token, ' +
  '.doc-formula-math, .doc-chart-title, .doc-chart-cell'

/** Object mode (single click/drag) and text mode (double click). */
function wireProtectedInteractionMode(
  dom: HTMLElement,
  getPos: () => number | undefined,
  view: EditorView,
  contentEditor: ProtectedContentEditor | null,
): (() => void) | null {
  const handle = dom.querySelector('.doc-move-handle') as HTMLElement | null
  if (!handle && !contentEditor) return null

  const selectObject = () => {
    const pos = getPos()
    if (typeof pos !== 'number') return
    view.dispatch(view.state.tr.setSelection(NodeSelection.create(view.state.doc, pos)))
  }
  const setEditing = (editing: boolean) => {
    if (!contentEditor) editing = false
    if (editing === dom.classList.contains('doc-content-editing')) {
      contentEditor?.setEditable(editing)
      dom.draggable = !!handle && !editing
      return
    }
    if (!editing) contentEditor?.commit()
    contentEditor?.setEditable(editing)
    dom.classList.toggle('doc-content-editing', editing)
    dom.draggable = !!handle && !editing
  }
  const onMouseDown = (event: MouseEvent) => {
    if (event.button !== 0) return
    const target = event.target as HTMLElement | null
    if (!target) return
    if (target.closest('.doc-move-handle')) {
      setEditing(false)
      selectObject()
      return
    }
    const content = target.closest(EDITABLE_PROTECTED_SELECTOR)
    if (content && dom.contains(content)) {
      if (!dom.classList.contains('doc-content-editing')) selectObject()
      dom.draggable = !!handle && !dom.classList.contains('doc-content-editing')
      return
    }
    if (dom.classList.contains('doc-content-editing')) setEditing(false)
    selectObject()
  }
  const onDoubleClick = (event: MouseEvent) => {
    if (!contentEditor) return
    const target = event.target as HTMLElement | null
    const content = target?.closest(EDITABLE_PROTECTED_SELECTOR)
    if (!content || !dom.contains(content)) return
    setEditing(true)
  }
  const onDocumentMouseDown = (event: MouseEvent) => {
    const target = event.target
    if (
      target instanceof HTMLElement &&
      !dom.contains(target) &&
      dom.classList.contains('doc-content-editing')
    ) {
      setEditing(false)
    }
  }
  const onKeyDown = (event: KeyboardEvent) => {
    if (event.key !== 'Escape' || !dom.classList.contains('doc-content-editing')) return
    setEditing(false)
    selectObject()
    dom.focus()
  }

  setEditing(false)
  dom.addEventListener('mousedown', onMouseDown, true)
  dom.addEventListener('dblclick', onDoubleClick, true)
  document.addEventListener('mousedown', onDocumentMouseDown, true)
  dom.addEventListener('keydown', onKeyDown, true)
  return () => {
    dom.removeEventListener('mousedown', onMouseDown, true)
    dom.removeEventListener('dblclick', onDoubleClick, true)
    document.removeEventListener('mousedown', onDocumentMouseDown, true)
    dom.removeEventListener('keydown', onKeyDown, true)
  }
}

/** split a contenteditable cell back into paragraph strings */
function tdParas(td: HTMLElement): string[] {
  // one rendered block per paragraph (below the exact-height / vertical-text
  // wrapper): read them structurally so empty paragraphs survive (innerText
  // drops trailing empty blocks) and NBSP stays document text
  const wrapper = td.children.length === 1 ? td.children[0] : null
  const host = wrapper?.matches('.cell-clip, .cell-vert') ? wrapper : td
  const blocks = Array.from(host.childNodes)
  if (blocks.length > 0 && blocks.every((n) => n instanceof HTMLElement && n.tagName === 'DIV')) {
    return blocks.map((block) => {
      const el = block as HTMLElement
      return (el.innerText ?? el.textContent ?? '').replace(/\n$/, '')
    })
  }
  const text = (td.innerText ?? td.textContent ?? '').replace(/\n+$/, '')
  const paras = text.split('\n')
  if (paras.length === 1 && paras[0].trim() === '') return ['']
  return paras
}

/**
 * In-place cell editing: cells become contenteditable islands and
 * their text is committed back into the node's TableModel when focus leaves
 * the table (or when App broadcasts 'ai-docs-commit-tables' before saving).
 */
function wireTableEditing(
  dom: HTMLElement,
  getNode: () => PmNode,
  getPos: () => number | undefined,
  view: EditorView,
): (ProtectedContentEditor & { cleanup(): void }) | null {
  const node = getNode()
  if (node.attrs.blockType !== 'table' || !node.attrs.table) return null
  const setEditable = (editable: boolean) => {
    for (const td of Array.from(dom.querySelectorAll('td'))) {
      td.setAttribute('contenteditable', editable ? 'true' : 'false')
    }
  }
  const dirty = new Set<HTMLElement>()
  dom.addEventListener('input', (e) => {
    const td = (e.target as HTMLElement | null)?.closest?.('td')
    if (td) dirty.add(td)
  })

  const commit = () => {
    const current = getNode()
    const model = current.attrs.table as TableModel
    const domTds = Array.from(dom.querySelectorAll('td'))
    let k = 0
    let changed = false
    const rows = model.rows.map((row) =>
      row.map((cell) => {
        if (cell.vMerge === 'continue') return cell
        const td = domTds[k++]
        if (!td || !dirty.has(td as HTMLElement)) return cell
        const paras = tdParas(td as HTMLElement)
        if (paras.join('\n') === cell.paras.join('\n')) return cell
        changed = true
        return { ...cell, paras }
      }),
    )
    dirty.clear()
    if (!changed) return
    const pos = getPos()
    if (typeof pos !== 'number') return
    view.dispatch(view.state.tr.setNodeAttribute(pos, 'table', { ...model, rows }))
  }

  dom.addEventListener('focusout', (e) => {
    const next = (e as FocusEvent).relatedTarget as HTMLElement | null
    if (next && dom.contains(next)) return // moving between cells: not yet
    commit()
  })
  window.addEventListener('ai-docs-commit-tables', commit)
  return {
    setEditable,
    commit,
    cleanup: () => window.removeEventListener('ai-docs-commit-tables', commit),
  }
}

/** the renderer pads empty protected content with one NBSP; every other NBSP is document text */
export function protectedText(element: HTMLElement): string {
  const text = element.innerText ?? element.textContent ?? ''
  return text === '\u00a0' ? '' : text
}

export function preventProtectedLineBreak(event: KeyboardEvent) {
  if (event.key === 'Enter') event.preventDefault()
}

/** Edit cached visible field results without exposing field instructions. */
function wireFieldEditing(
  dom: HTMLElement,
  getNode: () => PmNode,
  getPos: () => number | undefined,
  view: EditorView,
): (ProtectedContentEditor & { cleanup(): void }) | null {
  const field = getNode().attrs.fieldDisplay as FieldDisplay | null
  // a chart caption is display-only: its field commit would rebuild the paragraph text
  if (!field || field.kind === 'pageBreak' || getNode().attrs.chartDisplay) return null
  const targets = Array.from(
    dom.querySelectorAll<HTMLElement>('.doc-toc-title, .doc-toc-page, .doc-field-text'),
  )
  if (targets.length === 0) return null

  const setEditable = (editable: boolean) => {
    for (const target of targets)
      target.setAttribute('contenteditable', editable ? 'true' : 'false')
  }
  // only user input may rewrite the cached result: re-reading untouched DOM
  // text is lossy (innerText normalisation) and would dirty every field on save
  let dirty = false
  const markDirty = () => {
    dirty = true
  }
  const commit = () => {
    if (!dirty) return
    dirty = false
    const current = getNode()
    const currentField = current.attrs.fieldDisplay as FieldDisplay | null
    if (!currentField) return
    const next: FieldDisplay = { ...currentField }
    if (currentField.kind === 'tocLine') {
      const left = dom.querySelector<HTMLElement>('.doc-toc-title')
      const right = dom.querySelector<HTMLElement>('.doc-toc-page')
      if (left) next.left = protectedText(left)
      if (right) next.right = protectedText(right)
    } else {
      const text = dom.querySelector<HTMLElement>('.doc-field-text')
      if (text) next.left = protectedText(text)
    }
    // The formatted runs describe the pre-edit text and must not redraw stale text.
    if (next.left !== currentField.left) delete next.runs
    if (JSON.stringify(next) === JSON.stringify(currentField)) return
    const pos = getPos()
    if (typeof pos !== 'number') return
    view.dispatch(view.state.tr.setNodeAttribute(pos, 'fieldDisplay', next))
  }
  for (const target of targets) target.addEventListener('keydown', preventProtectedLineBreak)
  dom.addEventListener('input', markDirty)
  window.addEventListener('ai-docs-commit-tables', commit)
  return {
    setEditable,
    commit,
    cleanup: () => {
      for (const target of targets) target.removeEventListener('keydown', preventProtectedLineBreak)
      dom.removeEventListener('input', markDirty)
      window.removeEventListener('ai-docs-commit-tables', commit)
    },
  }
}

/** hover button on display formulas whose LaTeX was recovered: full re-edit */
function wireFormulaLatexEdit(
  dom: HTMLElement,
  getNode: () => PmNode,
  getPos: () => number | undefined,
  view: EditorView,
): (() => void) | null {
  const formula = getNode().attrs.formulaDisplay as FormulaDisplay | null
  if (!formula?.latex) return null
  const host = dom.querySelector('.doc-formula-wrap') ?? dom
  const button = document.createElement('button')
  button.className = 'doc-formula-edit'
  button.title = t('editorEditFormulaLatex')
  button.textContent = t('editorEdit')
  button.setAttribute('contenteditable', 'false')
  button.addEventListener('mousedown', (e) => {
    e.preventDefault()
    e.stopPropagation()
  })
  button.addEventListener('click', (e) => {
    e.preventDefault()
    e.stopPropagation()
    const latex = (getNode().attrs.formulaDisplay as FormulaDisplay | null)?.latex
    if (view.editable && getPos() !== undefined && latex) {
      window.dispatchEvent(
        new CustomEvent('ai-docs-edit-inline-math', {
          detail: { view, getPos, latex, kind: 'block' },
        }),
      )
    }
  })
  host.appendChild(button)
  return () => button.remove()
}

/** Edit OMML leaf tokens while keeping formula structure outside the editor. */
function wireFormulaEditing(
  dom: HTMLElement,
  getNode: () => PmNode,
  getPos: () => number | undefined,
  view: EditorView,
): (ProtectedContentEditor & { cleanup(): void }) | null {
  const formula = getNode().attrs.formulaDisplay as FormulaDisplay | null
  if (!formula?.tokens.length) return null
  const targets = Array.from(dom.querySelectorAll<HTMLElement>('.doc-formula-token'))
  if (targets.length !== formula.tokens.length) return null

  const setEditable = (editable: boolean) => {
    for (const target of targets)
      target.setAttribute('contenteditable', editable ? 'true' : 'false')
  }
  let dirty = false
  const markDirty = () => {
    dirty = true
  }
  const commit = () => {
    if (!dirty) return
    dirty = false
    const current = getNode()
    const currentFormula = current.attrs.formulaDisplay as FormulaDisplay | null
    if (!currentFormula || currentFormula.tokens.length !== targets.length) return
    const tokens = targets.map(protectedText)
    if (tokens.every((token, i) => token === currentFormula.tokens[i])) return
    const pos = getPos()
    if (typeof pos !== 'number') return
    // re-derive the 2D preview (and, for editor-created formulas, the OOXML
    // to be saved) from the patched OMML source
    const omml = currentFormula.omml ? patchMathTokens(currentFormula.omml, tokens) : undefined
    const nextFormula: FormulaDisplay = omml
      ? { tokens, omml, mathml: ommlToMathML(omml) }
      : { tokens }
    const tr = view.state.tr.setNodeAttribute(pos, 'formulaDisplay', nextFormula)
    if (current.attrs.genXml)
      tr.setNodeAttribute(pos, 'genXml', patchMathTokens(String(current.attrs.genXml), tokens))
    view.dispatch(tr)
  }
  for (const target of targets) target.addEventListener('keydown', preventProtectedLineBreak)
  dom.addEventListener('input', markDirty)
  window.addEventListener('ai-docs-commit-tables', commit)
  return {
    setEditable,
    commit,
    cleanup: () => {
      for (const target of targets) target.removeEventListener('keydown', preventProtectedLineBreak)
      dom.removeEventListener('input', markDirty)
      window.removeEventListener('ai-docs-commit-tables', commit)
    },
  }
}

/** node attrs equality ignoring one key (identity per key is enough here) */
function attrsEqualExcept(
  a: Record<string, unknown>,
  b: Record<string, unknown>,
  skip: string,
): boolean {
  const keys = new Set([...Object.keys(a), ...Object.keys(b)])
  for (const key of keys) {
    if (key !== skip && !Object.is(a[key], b[key])) return false
  }
  return true
}

type TextboxPara = TextboxDisplay['paras'][number]

/** ProseMirror doc JSON for one textbox's rich content */
function textboxDocJson(box: TextboxDisplay): Record<string, unknown> {
  const paras = box.paras.map((para) => ({
    type: 'docParagraph',
    attrs: {
      styleId: para.styleId ?? null,
      align: para.align ?? null,
      lineSpacing: para.lineSpacing ?? null,
      lineRule: para.lineRule ?? null,
      lineRawTwips: para.lineRawTwips ?? null,
      snapToGrid: para.snapToGrid ?? null,
      indentLeft: para.indentLeft ?? null,
      indentRight: para.indentRight ?? null,
      indentFirstLine: para.indentFirstLine ?? null,
      spaceBefore: para.spaceBefore ?? null,
      spaceAfter: para.spaceAfter ?? null,
      spaceBeforeAuto: para.spaceBeforeAuto ?? null,
      spaceAfterAuto: para.spaceAfterAuto ?? null,
      shadingFill: para.shadingFill ?? null,
      shadingDisplay: para.shadingDisplay ?? null,
      shadingClear: para.shadingClear ?? null,
      borders: para.borders ?? null,
      listMarker: para.listMarker ?? null,
    },
    content: runsToInline(para.runs),
  }))
  // a shape with no w:txbxContent yet gets Word's centered authoring default,
  // so the live preview matches the jc="center" the inject save path writes
  const fresh = box.txbxIndex === undefined && box.shapeId !== undefined && !box.readOnly
  const emptyPara = fresh
    ? { type: 'docParagraph', attrs: { align: 'center' } }
    : { type: 'docParagraph' }
  return { type: 'doc', content: paras.length > 0 ? paras : [emptyPara] }
}

/** TextboxDisplay paragraphs from a sub-editor's current doc */
function subEditorParas(sub: Editor): TextboxPara[] {
  return ((sub.getJSON().content ?? []) as PmJson[]).map((p) => {
    const para: TextboxPara = { runs: inlineToRuns(p.content ?? []) }
    const attrs = p.attrs ?? {}
    const keys = [
      'styleId',
      'align',
      'lineSpacing',
      'lineRule',
      'lineRawTwips',
      'snapToGrid',
      'indentLeft',
      'indentRight',
      'indentFirstLine',
      'spaceBefore',
      'spaceAfter',
      'spaceBeforeAuto',
      'spaceAfterAuto',
      'shadingFill',
      'shadingDisplay',
      'shadingClear',
      'borders',
      'listMarker',
    ] as const
    for (const key of keys) {
      const value = attrs[key]
      if (value !== null && value !== undefined) Object.assign(para, { [key]: value })
    }
    return para
  })
}

/**
 * Rich textbox editing: each rendered box hosts a full nested
 * Tiptap editor sharing the main schema's marks, so ribbon formatting (color,
 * bold, size, ...) works inside the box. Content commits back into the node's
 * TextboxDisplay model when focus leaves the block (or before saving); the
 * save path regenerates only the changed paragraphs inside w:txbxContent.
 */
function mountTextboxEditors(
  dom: HTMLElement,
  getNode: () => PmNode,
  getPos: () => number | undefined,
  view: EditorView,
  owner: Editor,
):
  | (ProtectedContentEditor & {
      cleanup: () => void
      sync: (boxes: TextboxDisplay[] | null) => void
    })
  | null {
  let knownBoxes = getNode().attrs.textboxes as TextboxDisplay[] | null
  if (!knownBoxes || knownBoxes.length === 0) return null

  const editors: Editor[] = []
  const boxEls = Array.from(dom.querySelectorAll('.doc-textbox')) as HTMLElement[]
  // only a box under the chrome rotator hands its float slot and turn to that
  // layer; the boxes of a multi-shape node (no rotator) keep both themselves
  const boxStyle = (box: TextboxDisplay, el: HTMLElement) =>
    textboxBoxStyle(box, { editorChrome: el.parentElement?.classList.contains('box-rotator') })
  const minHeights = knownBoxes.map((box) => box.minHeightPx ?? box.heightPx)
  const measuredHeights = knownBoxes.map((box) => box.heightPx)
  const resizeFrames: Array<number | undefined> = []
  // wrapTopAndBottom band on the wrapper must follow autogrow, or the text
  // below would overlap a box that outgrew its parse-time height
  const refreshBand = () => {
    if (!knownBoxes || !dom.classList.contains('doc-protected-floating')) return
    const placed = placedDrawingBoxes(knownBoxes, getNode().attrs)
    const bottoms = placed.map((b, i) => textboxBandBottom(b, measuredHeights[i]))
    const bands = drawingGroupBands(placed, getNode().attrs)
    const band = Math.max(0, ...bottoms, ...bands.map(([, bottom]) => bottom))
    if (band > 0) {
      // the band data drives syncAnchorBands: refresh it too, or the next
      // remeasure would restore the stale parse-time band over the autogrow
      dom.dataset.band = String(Math.round(band))
      dom.dataset.bands = placed
        .map((b, i) =>
          bottoms[i] > 0
            ? `${Math.max(0, Math.round(textboxBandTop(b, measuredHeights[i])))}:${Math.round(bottoms[i])}`
            : null,
        )
        .filter(Boolean)
        .concat(bands.map(([top, bottom]) => `${top}:${bottom}`))
        .join(' ')
      // a run-adjusted wrapper keeps its syncAnchorBands layout — writing the
      // own-band value here would break the whole run mid-edit; the next
      // remeasure re-lays the run out from the refreshed band data (page
      // slicing only updates then anyway)
      if (dom.dataset.bandAdj === undefined) dom.style.minHeight = `${band}px`
    }
  }
  const measureBox = (index: number) => {
    const el = boxEls[index]
    const minHeight = minHeights[index]
    if (!el || !minHeight) return
    // noAutofit in a drawing group clips text inside the authored shape;
    // editing its text must not change the surrounding diagram geometry.
    if (knownBoxes?.[index].drawingSource?.grouped && knownBoxes[index].heightPx !== undefined)
      return
    const borderHeight = el.offsetHeight - el.clientHeight
    el.style.height = 'auto'
    const naturalHeight = Math.ceil(el.scrollHeight + borderHeight)
    const nextHeight = Math.max(minHeight, naturalHeight)
    el.style.height = `${nextHeight}px`
    measuredHeights[index] = nextHeight
    refreshBand()
  }
  const scheduleMeasure = (index: number) => {
    if (resizeFrames[index] !== undefined) cancelAnimationFrame(resizeFrames[index]!)
    resizeFrames[index] = requestAnimationFrame(() => {
      resizeFrames[index] = undefined
      measureBox(index)
    })
  }
  const placed = placedDrawingBoxes(knownBoxes, getNode().attrs)
  boxEls.forEach((el, i) => {
    const box = knownBoxes![i]
    if (!box) return
    // boxes whose content flattens tables / content controls into display lines
    // keep the static spec: a sub-editor commit would corrupt that structure
    if (box.readOnly) return
    el.replaceChildren() // the static spec children are replaced by the live editor
    const sub: Editor = new Editor({
      element: el,
      extensions: textboxSubExtensions,
      content: textboxDocJson(box),
      editorProps: {
        attributes: { class: 'doc-textbox-editor', spellcheck: 'false' },
      },
      onFocus: () => setActiveSubEditor(sub),
      onTransaction: ({ transaction }) => {
        notifySubEditorState(transaction.docChanged)
        if (transaction.docChanged) scheduleMeasure(i)
      },
    })
    sub.storage.balancedSpacing.owner = owner
    // TipTap initializes the host element and may clear attributes emitted by
    // the static DOM spec, so reapply the shape geometry after mounting.
    el.setAttribute('style', boxStyle(placed[i], el))
    el.classList.toggle('doc-textbox-filled', textboxIsFilled(box))
    editors[i] = sub
  })
  if (editors.length === 0) return null

  const setEditable = (editable: boolean) => {
    for (const sub of editors) {
      if (sub && !sub.isDestroyed) sub.setEditable(editable)
    }
  }

  const commit = () => {
    const current = getNode()
    const model = current.attrs.textboxes as TextboxDisplay[] | null
    if (!model) return
    let changed = false
    const next = model.map((box, i) => {
      const sub = editors[i]
      if (!sub || sub.isDestroyed) return box
      const paras = subEditorParas(sub)
      // the sub-editor of a paras:[] ink box always holds one seeded empty
      // paragraph — without text that is still "no content", not an edit, and
      // any measured height is a transient of the emptied text: commit nothing
      if (box.paras.length === 0 && paras.every((p) => p.runs.every((r) => r.text === ''))) {
        return box
      }
      const same =
        paras.length === box.paras.length &&
        paras.every((p, j) => textboxParaSignature(p) === textboxParaSignature(box.paras[j]))
      const measuredHeight = minHeights[i] ? measuredHeights[i] : box.heightPx
      const sameHeight = measuredHeight === box.heightPx
      if (same && sameHeight) return box
      changed = true
      return { ...box, paras, heightPx: measuredHeight }
    })
    if (!changed) return
    const pos = getPos()
    if (typeof pos !== 'number') return
    knownBoxes = next
    view.dispatch(view.state.tr.setNodeAttribute(pos, 'textboxes', next))
  }

  /** external model change (undo of a commit, AI edit): re-feed the sub-editors */
  const sync = (boxes: TextboxDisplay[] | null) => {
    if (!boxes || boxes === knownBoxes) return
    knownBoxes = boxes
    const placed = placedDrawingBoxes(boxes, getNode().attrs)
    boxes.forEach((box, i) => {
      const sub = editors[i]
      if (sub && !sub.isDestroyed) sub.commands.setContent(textboxDocJson(box))
      const el = boxEls[i]
      if (el) {
        el.setAttribute('style', boxStyle(placed[i], el))
        el.classList.toggle('doc-textbox-filled', textboxIsFilled(box))
        if (el.parentElement?.classList.contains('box-rotator')) {
          el.parentElement.setAttribute('style', shapeRotatorStyle(placed[i]))
        }
      }
      // corner resize only rewrites the attrs; without refreshing the minimum
      // the next autofit would shrink the box back below the resized height
      minHeights[i] = box.minHeightPx ?? box.heightPx
      measuredHeights[i] = box.heightPx
    })
    // rotation lives on the chrome rotator in the editor: a commit (grip drag,
    // ribbon 90° command, undo) retargets it and the frame-with-rotation flag.
    // The rotator is a direct wrapper child — unless a side-wrap carrier sits
    // between (float:left exclusion box), so match both shapes.
    const rotator = dom.querySelector<HTMLElement>(
      ':scope > .box-rotator, :scope > .doc-textbox-side > .box-rotator',
    )
    const single = placed[0]
    if (rotator && single && boxes.length === 1) {
      // the float slot and rank move with the turn: a drag commit, wrap change
      // or undo re-renders the box inside, so the rotator reseats around it.
      // syncFloatShifts parks the canvas page-gap display shift on this layer
      // (--page-float-dy): keep it across the reseat.
      const pageFloatDy = rotator.style.getPropertyValue('--page-float-dy')
      const style = shapeRotatorStyle(single)
      if (style) rotator.setAttribute('style', style)
      else rotator.removeAttribute('style')
      if (pageFloatDy) rotator.style.setProperty('--page-float-dy', pageFloatDy)
      dom.classList.toggle('has-turned-box', !!single.rotDeg)
    }
    refreshBand()
  }

  dom.addEventListener('focusout', (e) => {
    const next = (e as FocusEvent).relatedTarget as HTMLElement | null
    if (next && dom.contains(next)) return // moving between boxes: not yet
    commit()
  })
  window.addEventListener('ai-docs-commit-tables', commit)
  const cleanup = () => {
    window.removeEventListener('ai-docs-commit-tables', commit)
    for (const frame of resizeFrames) {
      if (frame !== undefined) cancelAnimationFrame(frame)
    }
    for (const sub of editors) {
      if (!sub) continue
      dropActiveSubEditor(sub)
      sub.destroy()
    }
  }
  return { cleanup, sync, setEditable, commit }
}

/** drag the corner handle of a selected image to resize it */
/** editor-only wrapper of an inline run picture: the selection handles hang off it */
const INLINE_PIC_CLASS = 'doc-inline-pic'

interface PictureInsets {
  l: number
  t: number
  r: number
  b: number
}

/** Position the original pixels inside the drawing's visible extent. */
function cropImageStyle(
  w: number,
  h: number,
  insets: PictureInsets,
  crop: boolean,
  filter: string,
): string {
  const width = crop ? w / Math.max(0.01, 1 - insets.l - insets.r) : w * (1 - insets.l - insets.r)
  const height = crop ? h / Math.max(0.01, 1 - insets.t - insets.b) : h * (1 - insets.t - insets.b)
  const x = crop ? -insets.l * width : insets.l * w
  const y = crop ? -insets.t * height : insets.t * h
  return `position:absolute;left:${x.toFixed(1)}px;top:${y.toFixed(1)}px;width:${width.toFixed(1)}px;height:${height.toFixed(1)}px;max-width:none${filter ? `;${filter}` : ''}`
}

/** Word-style handle drag on an inline run picture (table cells, header /
 *  footer cells, textboxes): corners keep the aspect ratio, edges free one side */
export function inlinePictureResizePlugin(): Plugin {
  return new Plugin({
    props: {
      handleDOMEvents: {
        mousedown: (view, event) => {
          if (!view.editable || event.button !== 0) return false
          const target = event.target as HTMLElement
          const handle = target.closest?.('.img-resize-handle') as HTMLElement | null
          const wrapper = handle?.closest(`.${INLINE_PIC_CLASS}`) as HTMLElement | null
          const direction = handle?.dataset.resizeHandle as ImageResizeHandle | undefined
          if (!handle || !wrapper || !direction || !IMAGE_RESIZE_HANDLES.includes(direction))
            return false
          const img = wrapper.querySelector('img') as HTMLImageElement | null
          if (!img) return false
          let pos = -1
          view.state.doc.descendants((node, p) => {
            if (pos !== -1) return false
            if (node.type.name === 'docInlineImage' && view.nodeDOM(p) === wrapper) pos = p
            return pos === -1
          })
          if (pos === -1) return false
          event.preventDefault()
          event.stopPropagation()
          view.dispatch(view.state.tr.setSelection(NodeSelection.create(view.state.doc, pos)))
          view.focus()
          return startRunPictureResize(view, pos, img, direction, event)
        },
      },
    },
  })
}

/** CSS zoom of the page canvas around el: client px divided by it are CSS px */
function canvasZoomOf(el: Element): number {
  const zoomEl = el.closest('.doc-zoom') as HTMLElement | null
  return displayedCanvasScale(zoomEl)
}

/**
 * Word-style handle drag on a run picture: corners keep the aspect ratio,
 * edges free one side. A floating picture placed by offsets also shifts on a
 * west / north drag, so the opposite edge stays put. The guide stays out
 * of the text flow until the new extent is committed.
 */
function startRunPictureResize(
  view: EditorView,
  pos: number,
  img: HTMLImageElement,
  direction: ImageResizeHandle,
  event: MouseEvent,
): boolean {
  const zoom = canvasZoomOf(img)
  const attrs = view.state.doc.nodeAt(pos)?.attrs ?? {}
  const startW = Number(attrs.widthPx) > 0 ? Number(attrs.widthPx) : img.offsetWidth
  const startH = Number(attrs.heightPx) > 0 ? Number(attrs.heightPx) : img.offsetHeight
  if (!(startW > 0) || !(startH > 0)) return false
  const startX = event.clientX
  const startY = event.clientY
  const west = direction.includes('w')
  const east = direction.includes('e')
  const north = direction.includes('n')
  const south = direction.includes('s')
  const sizeAt = (e: MouseEvent) => {
    const dx = (e.clientX - startX) / zoom
    const dy = (e.clientY - startY) / zoom
    if ((west || east) && (north || south)) {
      const delta =
        (dx * (west ? -1 : 1) * startW + dy * (north ? -1 : 1) * startH) /
        Math.max(1, startW * startW + startH * startH)
      const scale = Math.max(Math.max(12 / startW, 12 / startH), 1 + delta)
      return { w: startW * scale, h: startH * scale }
    }
    if (west || east) return { w: Math.max(12, startW + (west ? -dx : dx)), h: startH }
    return { w: startW, h: Math.max(12, startH + (north ? -dy : dy)) }
  }
  const rect = (img.closest('.doc-img-crop') ?? img).getBoundingClientRect()
  const guide = createDragGuide(
    img.ownerDocument,
    'outline',
    rect.left,
    rect.top,
    rect.width,
    rect.height,
  )
  const dragDocument = view.state.doc
  const onMove = (e: MouseEvent) => {
    const { w, h } = sizeAt(e)
    guide.show(west ? (startW - w) * zoom : 0, north ? (startH - h) * zoom : 0, w * zoom, h * zoom)
  }
  const onUp = (e: MouseEvent) => {
    guide.remove()
    if (view.isDestroyed || view.state.doc !== dragDocument) return
    const { w, h } = sizeAt(e)
    const node = view.state.doc.nodeAt(pos)
    if (!node || node.type.name !== 'docInlineImage') return
    const widthPx = Math.max(1, Math.round(w))
    const heightPx = Math.max(1, Math.round(h))
    if (widthPx === Math.round(startW) && heightPx === Math.round(startH)) return
    const tr = view.state.tr
      .setNodeAttribute(pos, 'widthPx', widthPx)
      .setNodeAttribute(pos, 'heightPx', heightPx)
    if (node.attrs.wrap && west && node.attrs.offsetXEmu != null) {
      tr.setNodeAttribute(
        pos,
        'offsetXEmu',
        Number(node.attrs.offsetXEmu) + Math.round((startW - w) * EMU_PER_PX),
      )
    }
    if (node.attrs.wrap && north && node.attrs.offsetYEmu != null) {
      tr.setNodeAttribute(
        pos,
        'offsetYEmu',
        Number(node.attrs.offsetYEmu) + Math.round((startH - h) * EMU_PER_PX),
      )
    }
    view.dispatch(tr.setSelection(NodeSelection.create(tr.doc, pos)))
  }
  trackMouseGesture(window, { move: onMove, commit: onUp, cancel: guide.remove })
  return true
}

/** the floating (wp:anchor) run picture under a node selection, with its img */
function selectedFloatingRunPicture(
  view: EditorView,
): { pos: number; node: PmNode; img: HTMLImageElement } | null {
  const sel = view.state.selection
  if (!(sel instanceof NodeSelection)) return null
  const { node } = sel
  if (node.type.name !== 'docInlineImage' || !node.attrs.wrap || node.attrs.rule) return null
  const dom = view.nodeDOM(sel.from)
  const img =
    dom instanceof HTMLImageElement
      ? dom
      : dom instanceof HTMLElement
        ? dom.querySelector('img')
        : null
  return img ? { pos: sel.from, node, img } : null
}

/** behind-text run pictures sit under the text: a press on no glyph reaches them (Word) */
function findBehindRunPictureAt(x: number, y: number): HTMLImageElement | null {
  const hit = document
    .elementsFromPoint(x, y)
    .find(
      (el): el is HTMLImageElement =>
        el instanceof HTMLImageElement && el.classList.contains('doc-inline-img--behind'),
    )
  return hit && !pointOnTextGlyph(x, y) ? hit : null
}

/** nearest scrolling ancestor: the window region the document shows through */
function scrollPortOf(el: HTMLElement): HTMLElement | null {
  for (let n = el.parentElement; n; n = n.parentElement) {
    const overflow = getComputedStyle(n).overflowY
    if (overflow === 'auto' || overflow === 'scroll') return n
  }
  return null
}

/**
 * Press on a floating run picture: select it and drag it to a new position.
 * The run stays in its paragraph; the drop becomes its anchor offsets, like a
 * dragged block picture, settled so it rests exactly where it was let go.
 */
/**
 * The floating run picture under a pointer event: the `img` the event hit, or
 * a behind-text picture showing through where no glyph is painted.
 */
export function runPictureAtEvent(
  view: EditorView,
  target: EventTarget | null,
  x: number,
  y: number,
): { img: HTMLImageElement; pos: number } | null {
  const img =
    ((target as HTMLElement | null)?.closest?.('img.doc-inline-img') as HTMLImageElement | null) ??
    findBehindRunPictureAt(x, y)
  if (!img || !view.dom.contains(img)) return null
  const host =
    img.closest('.doc-inline-img-anchor, .doc-inline-pic') ?? img.closest('.doc-img-crop') ?? img
  let pos = -1
  view.state.doc.descendants((node, p) => {
    if (pos !== -1) return false
    if (node.type.name === 'docInlineImage' && view.nodeDOM(p) === host) pos = p
    return pos === -1
  })
  const node = pos === -1 ? null : view.state.doc.nodeAt(pos)
  if (!node || node.attrs.rule) return null
  return { img, pos }
}

function startRunPictureDrag(view: EditorView, event: MouseEvent): boolean {
  if (event.button !== 0 || !view.editable) return false
  const hit = runPictureAtEvent(view, event.target, event.clientX, event.clientY)
  if (!hit || !view.state.doc.nodeAt(hit.pos)?.attrs.wrap) return false
  const { img, pos } = hit
  event.preventDefault()
  view.dispatch(view.state.tr.setSelection(NodeSelection.create(view.state.doc, pos)))
  // preventDefault suppressed the native focus: keyboard follow-ups need it
  view.focus()

  const zoom = canvasZoomOf(img)
  const startX = event.clientX
  const startY = event.clientY
  const startRect = img.getBoundingClientRect()
  // rot/flip (and a front/behind picture's own offset) live on the transform:
  // the drag translate composes in front of it and it comes back on drop
  const baseTransform = img.style.transform
  const dragDocument = view.state.doc
  const { scroller, scrollOffset } = captureDragScroll(img)
  let dragging = false
  let pointerX = startX
  let pointerY = startY
  const paint = () => {
    if (view.isDestroyed || view.state.doc !== dragDocument || !view.dom.contains(img))
      return cancel()
    const dx = (pointerX - startX) / zoom
    const dy = (pointerY - startY) / zoom
    if (!dragging && Math.abs(dx) < 3 && Math.abs(dy) < 3) return
    dragging = true
    const scroll = scrollOffset()
    document.body.classList.add('docs-run-pic-dragging')
    img.style.transform = `translate(${dx + scroll.x / zoom}px, ${dy + scroll.y / zoom}px)${baseTransform ? ` ${baseTransform}` : ''}`
  }
  const onMove = (e: MouseEvent) => {
    pointerX = e.clientX
    pointerY = e.clientY
    paint()
  }
  const onScroll = () => {
    if (dragging) paint()
  }
  const cleanup = () => {
    scroller?.removeEventListener('scroll', onScroll)
    img.style.transform = baseTransform
    document.body.classList.remove('docs-run-pic-dragging')
  }
  const onUp = (e: MouseEvent) => {
    cleanup()
    if (!dragging || view.isDestroyed || view.state.doc !== dragDocument) return
    const current = view.state.doc.nodeAt(pos)
    if (current?.type.name !== 'docInlineImage' || !current.attrs.wrap) return
    const attrs = current.attrs
    const scroll = scrollOffset()
    const dx = (e.clientX - startX + scroll.x) / zoom
    const dy = (e.clientY - startY + scroll.y) / zoom
    const dropLeft = startRect.left + (e.clientX - startX)
    const dropTop = startRect.top + (e.clientY - startY)
    const wrap = String(attrs.wrap)
    const overlay = wrap === 'front' || wrap === 'behind'
    // a float cannot rise to a page position: once moved it measures from its anchor line
    const pageRelV = attrs.relV === 'page' || attrs.relV === 'margin'
    const relV = pageRelV && !overlay ? null : attrs.relV
    // the offsets measure from the hosting paragraph's box; a picture still
    // placed by alignment starts from where it shows
    const origin = img.offsetParent instanceof HTMLElement ? img.offsetParent : null
    const originRect = origin?.getBoundingClientRect()
    const shownX = originRect ? (dropLeft - originRect.left) / zoom - origin!.clientLeft : dx
    const x = attrs.offsetXEmu != null ? Number(attrs.offsetXEmu) / EMU_PER_PX + dx : shownX
    let y =
      (relV === attrs.relV && attrs.offsetYEmu != null
        ? Number(attrs.offsetYEmu) / EMU_PER_PX
        : 0) + dy
    if (wrap === 'topBottom') y = Math.max(0, y)
    // square/tight/through re-pick their side from the drop: Word wraps the
    // text on the open side of the picture
    let nextWrap = wrap
    const kind = /^(square|tight|through)-(?:left|right)$/.exec(wrap)?.[1]
    const colW = origin?.clientWidth ?? 0
    if (kind && colW > 0) {
      nextWrap = `${kind}-${shownX + img.offsetWidth / 2 > colW / 2 ? 'right' : 'left'}`
    }
    const tr = view.state.tr
      .setNodeAttribute(pos, 'wrap', nextWrap)
      .setNodeAttribute(pos, 'offsetXEmu', Math.round(x * EMU_PER_PX))
      .setNodeAttribute(pos, 'offsetYEmu', Math.round(y * EMU_PER_PX))
      .setNodeAttribute(pos, 'relV', relV)
      .setNodeAttribute(pos, 'lineCenterV', false)
    view.dispatch(tr.setSelection(NodeSelection.create(tr.doc, pos)))
    settleDroppedImage(view, pos, dropLeft, dropTop, zoom)
  }
  const cancel = trackMouseGesture(window, { move: onMove, commit: onUp, cancel: cleanup })
  scroller?.addEventListener('scroll', onScroll, { passive: true })
  return true
}

/**
 * Floating run pictures (wp:anchor drawings sharing their paragraph with
 * text): select, move and resize them like Word. Their img is the CSS float
 * or overlay that pagination and wrap measuring read, so the selection
 * handles cannot hang off it: they live in a fixed overlay laid over it.
 */
function floatingRunPicturePlugin(): Plugin {
  return new Plugin({
    view(view) {
      // built on the first selected floating picture: textbox sub-editors
      // carry this plugin too and mostly never need it
      let frame: HTMLDivElement | null = null
      const frameEl = (): HTMLDivElement => {
        if (frame) return frame
        frame = document.createElement('div')
        frame.className = 'doc-run-pic-frame'
        for (const spec of imageSelectionControlsSpec())
          frame.appendChild(DOMSerializer.renderSpec(document, spec as never).dom)
        frame.addEventListener('mousedown', onHandleDown)
        document.body.appendChild(frame)
        return frame
      }
      let raf = 0
      let settleTimer = 0
      const place = () => {
        raf = 0
        const hit = view.editable && view.hasFocus() ? selectedFloatingRunPicture(view) : null
        const rect = hit?.img.getBoundingClientRect()
        if (!rect || !(rect.width > 0) || !(rect.height > 0)) {
          if (frame) frame.hidden = true
          return
        }
        const box = frameEl()
        box.hidden = false
        box.style.left = `${rect.left}px`
        box.style.top = `${rect.top}px`
        box.style.width = `${rect.width}px`
        box.style.height = `${rect.height}px`
        // the overlay is fixed over the window: handles of a picture scrolled
        // under the ribbon or the status bar must not cover that chrome
        const port = scrollPortOf(view.dom)?.getBoundingClientRect()
        for (const handle of Array.from(box.children) as HTMLElement[]) {
          const r = handle.getBoundingClientRect()
          const cx = r.left + r.width / 2
          const cy = r.top + r.height / 2
          const shown =
            !port || (cx >= port.left && cx <= port.right && cy >= port.top && cy <= port.bottom)
          handle.style.visibility = shown ? '' : 'hidden'
        }
      }
      const schedule = () => {
        if (!raf) raf = requestAnimationFrame(place)
      }
      function onHandleDown(event: MouseEvent) {
        if (event.button !== 0) return
        const handle = (event.target as HTMLElement).closest(
          '.img-resize-handle',
        ) as HTMLElement | null
        const direction = handle?.dataset.resizeHandle as ImageResizeHandle | undefined
        const hit = selectedFloatingRunPicture(view)
        if (!direction || !IMAGE_RESIZE_HANDLES.includes(direction) || !hit) return
        // keeps the focus (and so the selection) in the editor
        event.preventDefault()
        event.stopPropagation()
        startRunPictureResize(view, hit.pos, hit.img, direction, event)
      }
      window.addEventListener('scroll', schedule, true)
      window.addEventListener('resize', schedule)
      return {
        update: () => {
          schedule()
          // pagination settles the layout after the transaction: follow it
          window.clearTimeout(settleTimer)
          settleTimer = window.setTimeout(schedule, 150)
        },
        destroy: () => {
          cancelAnimationFrame(raf)
          window.clearTimeout(settleTimer)
          window.removeEventListener('scroll', schedule, true)
          window.removeEventListener('resize', schedule)
          frame?.remove()
        },
      }
    },
    props: {
      handleDOMEvents: {
        mousedown: (view, event) => startRunPictureDrag(view, event),
      },
    },
  })
}

/** The visible page computes a gesture. Whole-block moves use document positions. */
export interface FloatingObjectDragDocument {
  readState(): EditorState
  dispatch(transaction: Transaction): void
  toSource(position: number): number | undefined
  paperAt?(top: number, index?: number): FloatingPicturePaper | undefined
  anchorsOnPaper?(index: number): ImageParagraphAnchor[]
}

export interface FloatingPicturePaper extends ImageDropPage {
  index: number
  left: number
  right: number
  marginLeft: number
  marginRight: number
  marginTop: number
}

export function protectedBoxPlugins(document?: FloatingObjectDragDocument): Plugin[] {
  return [
    drawingChildInteraction(document),
    imageResizePlugin(document),
    shapeRotatePlugin(),
    floatingObjectDragPlugin(document),
    selectedBoxPlugin(),
  ]
}

function imageResizePlugin(dragDocument?: FloatingObjectDragDocument): Plugin {
  return new Plugin({
    props: {
      handleDOMEvents: {
        mousedown: (view, event) => {
          if (!view.editable || event.button !== 0) return false
          const target = event.target as HTMLElement
          if (target.classList?.contains('box-resize-handle')) {
            const boxWrapper = target.closest('.doc-protected') as HTMLElement | null
            const boxEl = boxWrapper?.querySelector<HTMLElement>('.doc-textbox')
            if (!boxWrapper || !boxEl) return false
            let boxPos = -1
            view.state.doc.descendants((node, p) => {
              if (boxPos !== -1) return false
              if (node.type.name === 'docProtected' && view.nodeDOM(p) === boxWrapper) boxPos = p
              return boxPos === -1
            })
            if (boxPos === -1) return false
            const attrs = view.state.doc.nodeAt(boxPos)?.attrs
            const boxes = attrs?.textboxes as TextboxDisplay[] | null
            if (!Array.isArray(boxes) || boxes.length !== 1) return false
            event.preventDefault()
            view.dispatch(view.state.tr.setSelection(NodeSelection.create(view.state.doc, boxPos)))

            const zoomEl = document.querySelector('.doc-zoom') as HTMLElement | null
            const zoom = displayedCanvasScale(zoomEl)
            const startRect = boxEl.getBoundingClientRect()
            const startW = parseFloat(getComputedStyle(boxEl).width) || boxes[0].widthPx || 189
            const startH = parseFloat(getComputedStyle(boxEl).height) || boxes[0].heightPx || 113
            const startX = event.clientX
            const startY = event.clientY

            // horizontal lines resize in length only (their saved extent is zero-height)
            const lockH = isStraightLineKind(boxes[0].prst)
            const sizeAt = (e: MouseEvent) => ({
              w: Math.max(24, startW + (e.clientX - startX) / zoom),
              h: lockH ? startH : Math.max(8, startH + (e.clientY - startY) / zoom),
            })
            const guide = createDragGuide(
              boxEl.ownerDocument,
              'outline',
              startRect.left,
              startRect.top,
              startRect.width,
              startRect.height,
            )
            const dragDocument = view.state.doc
            const onMove = (e: MouseEvent) => {
              const { w, h } = sizeAt(e)
              guide.show(0, 0, w * zoom, h * zoom)
            }
            const onUp = (e: MouseEvent) => {
              guide.remove()
              if (view.isDestroyed || view.state.doc !== dragDocument) return
              const { w, h } = sizeAt(e)
              const node = view.state.doc.nodeAt(boxPos)
              if (!node) return
              const box = (node.attrs.textboxes as TextboxDisplay[] | null)?.[0]
              if (!box) return
              // straight lines keep their zero-height extent: never give them a heightPx
              const next = lockH
                ? { ...box, widthPx: Math.round(w) }
                : {
                    ...box,
                    widthPx: Math.round(w),
                    heightPx: Math.round(h),
                    minHeightPx: Math.round(h),
                  }
              view.dispatch(
                view.state.tr.setNodeMarkup(boxPos, undefined, {
                  ...node.attrs,
                  textboxes: [next],
                }),
              )
            }
            trackMouseGesture(window, { move: onMove, commit: onUp, cancel: guide.remove })
            return true
          }
          const handle = target.closest('.img-resize-handle') as HTMLElement | null
          const direction = handle?.dataset.resizeHandle as ImageResizeHandle | undefined
          if (!handle || !direction || !IMAGE_RESIZE_HANDLES.includes(direction)) return false
          const wrapper = handle.closest('.doc-protected') as HTMLElement | null
          const chartFrame = handle.closest<HTMLElement>('.doc-chart-frame')
          const imageBox = chartFrame ?? handle.closest<HTMLElement>('.doc-img-wrap')
          const img = wrapper?.querySelector<HTMLImageElement>('img.doc-protected-img')
          if (!wrapper || !imageBox || (!chartFrame && !img)) return false
          event.preventDefault()
          event.stopPropagation()

          let pos = -1
          view.state.doc.descendants((node, p) => {
            if (pos !== -1) return false
            if (node.type.name === 'docProtected' && view.nodeDOM(p) === wrapper) pos = p
            return pos === -1
          })
          if (pos === -1) return false

          view.dispatch(view.state.tr.setSelection(NodeSelection.create(view.state.doc, pos)))
          view.focus()

          // CSS `zoom` scales client coordinates; divide it back out
          const zoomEl = document.querySelector('.doc-zoom') as HTMLElement | null
          const zoom = displayedCanvasScale(zoomEl)
          // Layout-box measurements: getBoundingClientRect would include the
          // rotation/flip transform, swapping width/height for 90°-rotated images
          const selectedNode = view.state.doc.nodeAt(pos)
          const modelW = Number(selectedNode?.attrs.imageWidthPx)
          const modelH = Number(selectedNode?.attrs.imageHeightPx)
          const rect = imageBox.getBoundingClientRect()
          const chart = chartFrame
            ? (selectedNode?.attrs.chartDisplay as ChartDisplay | null)
            : null
          const startW = chart
            ? rect.width / zoom
            : modelW || imageBox.offsetWidth || img?.offsetWidth || 0
          const startH = chart
            ? rect.height / zoom
            : modelH || imageBox.offsetHeight || img?.offsetHeight || 0
          if (!(startW > 0) || !(startH > 0)) return false
          const chartPaper =
            chart && (dragDocument?.paperAt?.(rect.top) ?? dragPaperAt(view.dom, rect.top, zoom))
          const chartAnchored = !!chart && selectedNode?.attrs.imageWrap === 'topBottom'
          const chartAlign = selectedNode?.attrs.imageAlign
          const anchorFraction = chartAlign === 'right' ? 1 : chartAlign === 'center' ? 0.5 : 0
          const chartOrigin = wrapper.getBoundingClientRect()
          const guide = createDragGuide(
            imageBox.ownerDocument,
            'outline',
            rect.left,
            rect.top,
            rect.width,
            rect.height,
          )
          const localDocument = view.state.doc
          const startX = event.clientX
          const startY = event.clientY
          const west = direction.includes('w')
          const east = direction.includes('e')
          const north = direction.includes('n')
          const south = direction.includes('s')

          const geometryAt = (e: MouseEvent) => {
            const dx = (e.clientX - startX) / zoom
            const dy = (e.clientY - startY) / zoom
            let w = startW
            let h = startH
            if (chart) {
              const maxWidth = Math.min(
                chartOrigin.width / zoom,
                !chartPaper || !chartAnchored
                  ? Infinity
                  : (west ? rect.right - chartPaper.left : chartPaper.right - rect.left) / zoom,
              )
              const paperBottom =
                chartPaper &&
                ('bodyBottom' in chartPaper ? chartPaper.bodyBottom : chartPaper.bottom)
              if (west || east) w = Math.min(maxWidth, Math.max(120, startW + (west ? -dx : dx)))
              if (north || south) {
                const maxHeight =
                  north && chartAnchored
                    ? (rect.bottom - chartOrigin.top) / zoom
                    : paperBottom
                      ? (paperBottom - rect.top) / zoom
                      : Infinity
                h = Math.min(
                  Math.max(startH, maxHeight),
                  Math.max(80 + chartTitleRowPx(chart), startH + (north ? -dy : dy)),
                )
              }
              return {
                w,
                h,
                shiftX: chartAnchored ? (west ? startW - w : 0) : (startW - w) * anchorFraction,
                shiftY: chartAnchored && north ? startH - h : 0,
              }
            }
            if ((west || east) && (north || south)) {
              // Project the pointer onto the aspect-ratio diagonal. Corner
              // handles keep picture proportions, matching Word's default.
              const sx = west ? -1 : 1
              const sy = north ? -1 : 1
              const delta =
                (dx * sx * startW + dy * sy * startH) /
                Math.max(1, startW * startW + startH * startH)
              const minScale = Math.max(24 / startW, 24 / startH)
              const scale = Math.max(minScale, 1 + delta)
              w = startW * scale
              h = startH * scale
            } else if (west || east) {
              w = Math.max(24, startW + (west ? -dx : dx))
            } else if (north || south) {
              h = Math.max(24, startH + (north ? -dy : dy))
            }
            return {
              w,
              h,
              shiftX: west ? startW - w : 0,
              shiftY: north ? startH - h : 0,
            }
          }

          const onMove = (e: MouseEvent) => {
            const { w, h, shiftX, shiftY } = geometryAt(e)
            guide.show(shiftX * zoom, shiftY * zoom, w * zoom, h * zoom)
          }
          const onUp = (e: MouseEvent) => {
            guide.remove()
            if (view.isDestroyed || view.state.doc !== localDocument) return
            // A plain click on the handle must not rewrite the stored size.
            if (Math.abs(e.clientX - startX) < 2 && Math.abs(e.clientY - startY) < 2) return
            const node = view.state.doc.nodeAt(pos)
            if (!node) return
            const geometry = geometryAt(e)
            const w = Math.round(geometry.w)
            const h = Math.round(geometry.h)
            if (chart) {
              const state = dragDocument?.readState() ?? view.state
              const source = dragDocument ? dragDocument.toSource(pos) : pos
              if (source === undefined) return
              const original = state.doc.nodeAt(source)
              if (!original?.attrs.chartDisplay) return
              const tr = state.tr
                .setNodeAttribute(source, 'chartDisplay', { ...chart, widthPx: w, heightPx: h })
                .setMeta(COMMIT_GEOMETRY, true)
              if (chartAnchored && west)
                tr.setNodeAttribute(
                  source,
                  'imageOffsetXEmu',
                  Number(original.attrs.imageOffsetXEmu) + Math.round(geometry.shiftX * EMU_PER_PX),
                )
              if (chartAnchored && north)
                tr.setNodeAttribute(
                  source,
                  'imageOffsetYEmu',
                  Math.max(
                    0,
                    Number(original.attrs.imageOffsetYEmu) +
                      Math.round(geometry.shiftY * EMU_PER_PX),
                  ),
                )
              const dispatch = dragDocument?.dispatch ?? view.dispatch
              dispatch(tr.setSelection(NodeSelection.create(tr.doc, source)))
              return
            }
            // Keep the section position mapped while pagination measures the new size.
            const tr = view.state.tr
              .setNodeAttribute(pos, 'imageWidthPx', w)
              .setNodeAttribute(pos, 'imageHeightPx', h)
            if (west && node.attrs.imageOffsetXEmu != null) {
              tr.setNodeAttribute(
                pos,
                'imageOffsetXEmu',
                Number(node.attrs.imageOffsetXEmu) + Math.round((startW - w) * EMU_PER_PX),
              )
            }
            if (north && node.attrs.imageOffsetYEmu != null) {
              tr.setNodeAttribute(
                pos,
                'imageOffsetYEmu',
                Number(node.attrs.imageOffsetYEmu) + Math.round((startH - h) * EMU_PER_PX),
              )
            }
            view.dispatch(tr)
          }
          trackMouseGesture(window, { move: onMove, commit: onUp, cancel: guide.remove })
          return true
        },
      },
    },
  })
}

/**
 * Round rotation grip of a selected shape: drag around the box centre to turn
 * it (PowerPoint parity). Shift snaps the angle to 15° steps. The live preview
 * rewrites the visual box transform; the commit stores the angle as the box's
 * model rotDeg (a:xfrm@rot), so saving and the node view's own textbox style
 * keep the shape turned.
 */
function shapeRotatePlugin(): Plugin {
  return new Plugin({
    props: {
      handleDOMEvents: {
        mousedown: (view, event) => {
          if (event.button !== 0) return false
          const target = event.target as HTMLElement
          if (!target.classList?.contains('box-rotate-handle')) return false
          // read-only docs offer no rotation: swallow the press on the grip so
          // it cannot fall through to the move/resize handlers
          if (!view.editable) return true
          const wrapper = target.closest('.doc-protected') as HTMLElement | null
          // the chrome rotator carries the rotation in the editor; the box
          // under it only anchors the centre when no rotator wraps it
          const turnEl = (wrapper?.querySelector('.box-rotator') ??
            wrapper?.querySelector('.doc-textbox')) as HTMLElement | null
          const boxEl = wrapper?.querySelector('.doc-textbox') as HTMLElement | null
          if (!wrapper || !boxEl || !turnEl) return false
          // the node view's document position (same walk as the resize handle)
          let pos = -1
          view.state.doc.descendants((node, p) => {
            if (pos !== -1) return false
            if (node.type.name === 'docProtected' && view.nodeDOM(p) === wrapper) pos = p
            return pos === -1
          })
          if (pos === -1) return false
          const node = view.state.doc.nodeAt(pos)
          const boxes = node?.attrs.textboxes as TextboxDisplay[] | null
          if (!Array.isArray(boxes) || boxes.length !== 1) return false
          event.preventDefault()
          view.dispatch(view.state.tr.setSelection(NodeSelection.create(view.state.doc, pos)))

          // client coordinates make the gesture zoom-independent (CSS zoom scales
          // the rect and the pointer alike); the box centre stays the pivot even
          // when the box is already turned (a centred-origin rotation keeps it)
          const rect = boxEl.getBoundingClientRect()
          const centreX = rect.left + rect.width / 2
          const centreY = rect.top + rect.height / 2
          const startRot = Number(boxes[0].rotDeg ?? 0)
          const pointerAngle = (e: MouseEvent): number =>
            (Math.atan2(e.clientY - centreY, e.clientX - centreX) * 180) / Math.PI
          const startAngle = pointerAngle(event)
          const angleAt = (e: MouseEvent): number => {
            const raw = Math.round(startRot + pointerAngle(e) - startAngle)
            const deg = ((raw % 360) + 360) % 360
            // Shift snaps to the 15° grid, like Word/PowerPoint
            return e.shiftKey ? (Math.round(deg / 15) * 15) % 360 : deg
          }
          const baseTransform = turnEl.style.transform
          const dragDocument = view.state.doc
          const cleanup = () => {
            turnEl.style.transform = baseTransform
          }
          const onMove = (e: MouseEvent) => {
            turnEl.style.transform = `rotate(${angleAt(e)}deg)`
          }
          const onUp = (e: MouseEvent) => {
            cleanup()
            if (view.isDestroyed || view.state.doc !== dragDocument) return
            const deg = angleAt(e)
            if (deg === startRot) return
            const currentNode = view.state.doc.nodeAt(pos)
            const currentBoxes = currentNode?.attrs.textboxes as TextboxDisplay[] | null
            if (!currentNode || !Array.isArray(currentBoxes) || currentBoxes.length !== 1) return
            const [box, ...rest] = currentBoxes
            // 0 is the cleared state: drop rotDeg so save strips a:xfrm@rot
            const turned = deg === 0 ? { ...box, rotDeg: undefined } : { ...box, rotDeg: deg }
            const tr = view.state.tr.setNodeMarkup(pos, undefined, {
              ...currentNode.attrs,
              textboxes: [turned, ...rest],
            })
            // keep the shape selected so the handles stay reachable
            view.dispatch(tr.setSelection(NodeSelection.create(tr.doc, pos)))
          }
          trackMouseGesture(window, { move: onMove, commit: onUp, cancel: cleanup })
          return true
        },
      },
    },
  })
}

const EMU_PER_PX = 9525

/**
 * Drag floating images and textbox shapes (wp:anchor) to update posOffset.
 * Only handles images with numeric posOffset (imageOffsetXEmu/YEmu set).
 * Inline images (no imageWrap) are auto-converted to anchor on drag start
 * with square wrap and the initial offset derived from the drag delta.
 */
/** Is the point on an actual text glyph (not just inside a text block's box)? */
function pointOnTextGlyph(x: number, y: number): boolean {
  const range = document.caretRangeFromPoint(x, y)
  const tn = range?.startContainer
  // `Node` in this module is TipTap's node class, so use the DOM Text check
  if (!range || !(tn instanceof Text)) return false
  const probe = document.createRange()
  probe.setStart(tn, Math.max(0, range.startOffset - 1))
  probe.setEnd(tn, Math.min(tn.length, range.startOffset + 1))
  for (const r of probe.getClientRects()) {
    if (x >= r.left && x <= r.right && y >= r.top && y <= r.bottom) return true
  }
  return false
}

/**
 * Word parity: a press on empty text area falls through to the floating
 * picture painted below. Behind-text images are covered by the text layer's
 * hit box, so plain DOM hit-testing can never reach them; glyphs still win
 * (clicking on a character places the caret, like Word).
 */
export function findFloatImageAt(x: number, y: number): HTMLElement | null {
  if (pointOnTextGlyph(x, y)) return null
  for (const el of document.elementsFromPoint(x, y)) {
    if (!(el instanceof HTMLElement)) continue
    const wrap = el.classList.contains('doc-img-wrap')
      ? el
      : (el.closest('.doc-img-wrap') as HTMLElement | null)
    if (wrap && wrap.closest('.doc-img-float')) return wrap
  }
  return null
}

/**
 * Behind-text drawing box (a cover photo rendered as a filled box, a behindDoc
 * shape) under a press that hit nothing but the paper: its z-index -1 puts it
 * under the page-gap widget filling the page's unused remainder, so the
 * DOM target is the gap, never the box.
 */
export function findBehindBoxAt(x: number, y: number): HTMLElement | null {
  if (pointOnTextGlyph(x, y)) return null
  for (const el of document.elementsFromPoint(x, y)) {
    if (!(el instanceof HTMLElement)) continue
    const box = el.closest('.doc-textbox') as HTMLElement | null
    if (
      box &&
      box.closest('.doc-protected-floating') &&
      parseInt(getComputedStyle(box).zIndex, 10) < 0
    ) {
      return box
    }
  }
  return null
}

export interface ImageParagraphAnchor {
  pos: number
  node: PmNode
  dom: HTMLElement
  /** client rect in the layout the drop produces (picture taken out of its slot) */
  rect: DOMRect
  /** Flow start following a paragraph that must keep its own page break. */
  afterTop?: number
}

/** A wrapping picture and its companion anchor line occupy one authored slot.
 * Gap widgets can sit between the two DOM nodes, so identify the companion by
 * its ProseMirror position instead of looking at the picture's next sibling. */
function withoutPictureSlot<T>(
  view: EditorView,
  picture: HTMLElement,
  end: number,
  read: () => T,
): T {
  const line = Array.from(
    view.dom.querySelectorAll<HTMLElement>('.doc-anchor-line.ProseMirror-widget'),
  ).find((widget) => pictureAnchorWidgetPositions.get(widget)?.() === end)
  const observer = (view as unknown as { domObserver?: { stop(): void; start(): void } })
    .domObserver
  const display = picture.style.display
  const lineDisplay = line?.style.display
  observer?.stop()
  try {
    picture.style.display = 'none'
    if (line) line.style.display = 'none'
    return read()
  } finally {
    picture.style.display = display
    if (line) line.style.display = lineDisplay ?? ''
    observer?.start()
  }
}

const IMAGE_ANCHOR_NODE_TYPES = new Set(['docParagraph', 'docHeading', 'docListItem'])

/**
 * Text blocks a dragged picture can re-anchor to, measured with the picture
 * taken out of the layout: on drop it leaves its own slot (an in-line
 * picture's line, a float's wrapped lines), so every block after it moves up.
 * Rects measured with the picture still in place put the drop that much too
 * high once the layout settled.
 */
function imageParagraphAnchors(
  view: EditorView,
  imagePos: number,
  imageDom: HTMLElement,
  displayedPages: ImageDropPage[],
  zoom: number,
): ImageParagraphAnchor[] {
  const blocks: Array<Omit<ImageParagraphAnchor, 'rect'> & { page: number }> = []
  view.state.doc.forEach((node, pos) => {
    if (pos === imagePos || !IMAGE_ANCHOR_NODE_TYPES.has(node.type.name)) return
    const dom = view.nodeDOM(pos)
    if (!(dom instanceof HTMLElement)) return
    const top = dom.getBoundingClientRect().top
    const page = displayedPages.findIndex(
      (sheet) => top >= sheet.bodyTop - 1 && top <= sheet.bodyBottom,
    )
    blocks.push({ pos, node, dom, page })
  })
  const end = imagePos + (view.state.doc.nodeAt(imagePos)?.nodeSize ?? 0)
  return withoutPictureSlot(view, imageDom, end, () => {
    const projectedPages = imageDropPages(view.dom, zoom)
    return blocks.map(({ page, ...block }) => {
      const rect = block.dom.getBoundingClientRect()
      const displayed = displayedPages[page]
      const projected = projectedPages[page]
      // The old gap widgets travel when the source slot is removed. Keep the
      // candidate on its original paper and compare paper-local coordinates.
      const dy = displayed && projected ? displayed.bodyTop - projected.bodyTop : 0
      return {
        ...block,
        rect:
          Number.isFinite(dy) && dy !== 0
            ? new DOMRect(rect.left, rect.top + dy, rect.width, rect.height)
            : rect,
      }
    })
  })
}

/** a page as a drop sees it (client px): its paper and its text area */
export interface ImageDropPage {
  paperTop: number
  bodyTop: number
  bodyBottom: number
  paperBottom: number
}

/**
 * The pages, read off the page gaps: a gap's bottom is the next page's body
 * top, --gap-mt above which that paper starts, GAP_BAND below the previous
 * paper's edge; bodyHeight places a page's text-area bottom from its body top
 * (else the gap's top, where the content ended, plus the unused bodyPad).
 * Measured in the real layout (a page's place on the canvas does not depend on
 * what it holds); the last page has no gap below it and ends at the paper's
 * bottom edge.
 */
export function imageDropPages(pm: HTMLElement, zoom: number): ImageDropPage[] {
  const pages: ImageDropPage[] = []
  // the paper is the editor root: its padding is the page margin
  const paper = pm.closest<HTMLElement>('.doc-page')
  const paperRect = paper?.getBoundingClientRect()
  const pad = paper ? getComputedStyle(paper) : null
  const padPx = (v: string | undefined) => (parseFloat(v ?? '') || 0) * zoom
  let paperTop = paperRect?.top ?? -Infinity
  let bodyTop = paperRect ? paperRect.top + padPx(pad?.paddingTop) : -Infinity
  for (const gap of Array.from(pm.querySelectorAll<HTMLElement>('.page-gap'))) {
    // a split floating table's gap rows grow only the table's own box
    if (insideFloatTable(gap)) continue
    const r = gap.getBoundingClientRect()
    if (!(r.height > 0)) continue
    const px = (v: string | undefined) => (parseFloat(v ?? '') || 0) * zoom
    // from the page's body top when known: content run past the text area
    // (a float band) moves the gap down, not where pagination ends the page
    const bodyH = px(gap.dataset.bodyHeight)
    const bodyBottom =
      Number.isFinite(bodyTop) && bodyH > 0 ? bodyTop + bodyH : r.top + px(gap.dataset.bodyPad)
    const nextPaperTop = r.bottom - px(gap.style.getPropertyValue('--gap-mt'))
    pages.push({
      paperTop,
      bodyTop,
      bodyBottom,
      // the gray band sits between this paper and the next one
      paperBottom: Math.max(bodyBottom, nextPaperTop - GAP_BAND * zoom),
    })
    bodyTop = r.bottom
    paperTop = nextPaperTop
  }
  // the paper's own bottom edge with its padding above it; off the DOM, the
  // extents of the page before
  const prev = pages.at(-1)
  if (paperRect) {
    pages.push({
      paperTop,
      bodyTop,
      bodyBottom: paperRect.bottom - padPx(pad?.paddingBottom),
      paperBottom: paperRect.bottom,
    })
  } else {
    const known = prev && Number.isFinite(prev.bodyTop)
    pages.push({
      paperTop,
      bodyTop,
      bodyBottom: known ? bodyTop + (prev.bodyBottom - prev.bodyTop) : Infinity,
      paperBottom: known ? bodyTop + (prev.paperBottom - prev.bodyTop) : Infinity,
    })
  }
  return pages
}

/**
 * Where a picture let go with its top-left at (left, top) rests, and the
 * paragraph it anchors to (client px). Word keeps a floating picture on one
 * page: one dropped across a page boundary stays on the page its top landed
 * on, pulled up inside that paper. Its anchor is a paragraph of that page — the
 * one its top lands in, else the nearest above it, else the page's first —
 * and low enough on the page that the picture still fits below the anchor's
 * top: pagination turns the page before an anchor whose picture is taller
 * than the room left (Word), which carried the picture to the next page.
 */
export function placeImageDrop(
  anchors: ImageParagraphAnchor[],
  left: number,
  top: number,
  heightPx: number,
  pages: ImageDropPage[],
  zoom: number,
): { anchor: ImageParagraphAnchor | null; top: number } {
  // the page its top lands on (Word anchors by the top-left corner); a top in
  // the gray band between two sheets belongs to the next one
  let page: ImageDropPage | undefined
  for (const p of pages) if (!page || top >= p.paperTop) page = p
  if (page && top > page.paperBottom) page = pages[pages.indexOf(page) + 1] ?? page
  if (!page || !(heightPx > 0)) return { anchor: pickImageParagraphAnchor(anchors, left, top), top }
  const room = page.paperBottom - page.paperTop
  if (Number.isFinite(room) && heightPx <= room) {
    top = Math.min(Math.max(top, page.paperTop), page.paperBottom - heightPx)
  }
  const onPage = anchors.filter(
    (a) => a.rect.top >= page.bodyTop - 1 && a.rect.top <= page.bodyBottom,
  )
  if (onPage.length === 0) return { anchor: pickImageParagraphAnchor(anchors, left, top), top }
  let anchor = pickImageParagraphAnchor(onPage, left, top)
  // a line of slack: the anchors are predicted positions, and a heading
  // (keep with next) needs its next paragraph's first line on the page too
  const line = 24 * zoom
  const fits = (a: ImageParagraphAnchor) =>
    a.rect.top + heightPx <= page.bodyBottom - line * (keepsWithNext(a) ? 2 : 1)
  if (anchor && !fits(anchor)) {
    let best: ImageParagraphAnchor | null = null
    for (const a of onPage) {
      if (!fits(a)) continue
      if (!best || a.rect.top > best.rect.top) best = a
    }
    if (best) anchor = best
  }
  return { anchor, top }
}

/** a heading or keep-with-next paragraph turns the page with the one after it */
const keepsWithNext = (a: ImageParagraphAnchor): boolean =>
  a.node.type.name === 'docHeading' || a.node.attrs.keepNext === true

/**
 * The paragraph the picture's top lands in, else the nearest one above it
 * (Word): the offset below the anchor's top is then positive, a margin both
 * the float and its text exclusion honor. A paragraph below would need a
 * negative offset, which only lifts the picture over the text above it.
 */
function pickImageParagraphAnchor(
  anchors: ImageParagraphAnchor[],
  x: number,
  y: number,
): ImageParagraphAnchor | null {
  const above = anchors.filter((anchor) => anchor.rect.top <= y)
  let best: ImageParagraphAnchor | null = null
  let bestScore = Infinity
  for (const anchor of above.length > 0 ? above : anchors) {
    const rect = anchor.rect
    const dy = y < rect.top ? rect.top - y : y > rect.bottom ? y - rect.bottom : 0
    const dx = x < rect.left ? rect.left - x : x > rect.right ? x - rect.right : 0
    // Vertical proximity determines the paragraph; horizontal proximity only
    // breaks ties for multi-column lines at a similar Y.
    const score = dy * 10000 + dx
    // Stacked paragraphs share a bottom/top edge. At that exact boundary,
    // prefer the paragraph beginning there instead of the one that just ended.
    if (score < bestScore || (score === bestScore && rect.top > (best?.rect.top ?? -Infinity))) {
      best = anchor
      bestScore = score
    }
  }
  return best
}

/**
 * Fold what the anchor rects cannot predict (margins collapsing around the
 * new anchor, lines reflowing beside the float) into the offsets, so the
 * picture rests exactly where it was let go. The correction edits the node
 * the move just touched, so undo takes both as one step. Serves block
 * pictures (docProtected) and floating run pictures (docInlineImage).
 */
function settleDroppedImage(
  view: EditorView,
  pos: number,
  dropLeft: number | undefined,
  dropTop: number,
  zoom: number,
): void {
  const node = view.state.doc.nodeAt(pos)
  const dom = view.nodeDOM(pos)
  if (!node || !(dom instanceof HTMLElement)) return
  const run = node.type.name === 'docInlineImage'
  if (!run && node.attrs.blockType !== 'image') return
  const box = run
    ? dom instanceof HTMLImageElement
      ? dom
      : dom.querySelector('img')
    : dom.querySelector('.doc-img-wrap')
  const rect = box?.getBoundingClientRect()
  // not laid out (hidden view, test DOM): nothing to measure against
  if (!rect || !(rect.width > 0) || !(rect.height > 0)) return
  const dx = dropLeft === undefined ? 0 : (dropLeft - rect.left) / zoom
  const dy = (dropTop - rect.top) / zoom
  if (Math.abs(dx) < 1 && Math.abs(dy) < 1) return
  const [xKey, yKey] = run ? ['offsetXEmu', 'offsetYEmu'] : ['imageOffsetXEmu', 'imageOffsetYEmu']
  let y = Number(node.attrs[yKey] ?? 0) + Math.round(dy * EMU_PER_PX)
  // a topBottom band cannot rise above its anchor line
  if (run && node.attrs.wrap === 'topBottom') y = Math.max(0, y)
  const tr = view.state.tr
  if (dx)
    tr.setNodeAttribute(pos, xKey, Number(node.attrs[xKey] ?? 0) + Math.round(dx * EMU_PER_PX))
  if (dy) tr.setNodeAttribute(pos, yKey, y)
  view.dispatch(tr.setSelection(NodeSelection.create(tr.doc, pos)))
}

type PictureDragPaper = Pick<FloatingPicturePaper, 'left' | 'right' | 'marginLeft' | 'marginRight'>

function pictureDropLeft(left: number, width: number, paper?: PictureDragPaper): number {
  if (!paper || width > paper.right - paper.left) return left
  return Math.min(Math.max(left, paper.left), paper.right - width)
}

/** Convert the clamped visual coordinate to the document's horizontal basis. */
function pictureDropOffset(
  left: number,
  width: number,
  basis: unknown,
  paper: PictureDragPaper,
  zoom: number,
): { emu: number; side: 'left' | 'right' } {
  const placed = pictureDropLeft(left, width, paper)
  const origin = basis === 'page' ? paper.left : paper.marginLeft
  return {
    emu: Math.round(((placed - origin) / zoom) * EMU_PER_PX),
    side: 2 * placed + width > paper.marginLeft + paper.marginRight ? 'right' : 'left',
  }
}

/** Client coordinates of the bases an existing page-positioned picture uses. */
function pictureDragPage(
  paper: ReturnType<typeof dragPaperAt>,
  attrs: Record<string, unknown>,
): { top: number; bottom: number; xOrigin: number; yOrigin: number } | undefined {
  const h = attrs.imageRelH
  const v = attrs.imageRelV
  if (
    !attrs.imageWrap ||
    (h !== 'page' && h !== 'margin') ||
    (v !== 'page' && v !== 'margin') ||
    Number(attrs.imageRotDeg ?? 0) !== 0
  )
    return undefined
  if (!paper) return
  return {
    top: paper.top,
    bottom: paper.bottom,
    xOrigin: h === 'margin' ? paper.marginLeft : paper.left,
    yOrigin: v === 'margin' ? paper.marginTop : paper.top,
  }
}

/**
 * Read the insertion slot with the renderer's zero-offset picture box.
 * The following paragraph's top is not the slot of a float inserted before
 * it: its margin and the float exclusion affect the two boxes differently.
 * Measure before committing the edit, in the destination paper's space.
 */
function pictureParagraphOrigin(
  view: EditorView,
  original: HTMLElement,
  originalEnd: number,
  anchor: ImageParagraphAnchor,
  afterOpener: boolean,
  node: PmNode,
  page: NonNullable<ReturnType<typeof dragPaperAt>>,
  zoom: number,
): number | undefined {
  const zero = node.type.create({ ...node.attrs, imageOffsetYEmu: 0 }, node.content, node.marks)
  const { dom } = DOMSerializer.renderSpec(original.ownerDocument, protectedDomSpec(zero) as never)
  if (!(dom instanceof HTMLElement)) return undefined
  const line = floatingPictureAnchorLine(zero)
  const companion = line
    ? DOMSerializer.renderSpec(original.ownerDocument, anchorLineSpec(line) as never).dom
    : undefined
  return withoutPictureSlot(view, original, originalEnd, () => {
    try {
      if (afterOpener) anchor.dom.after(dom)
      else anchor.dom.before(dom)
      if (companion) dom.after(companion)
      const image = dom.querySelector('.doc-img-wrap')
      const projectedPaper = imageDropPages(view.dom, zoom)[page.index]
      if (image && projectedPaper) {
        return image.getBoundingClientRect().top - projectedPaper.paperTop + page.top
      }
    } finally {
      dom.remove()
      companion?.parentNode?.removeChild(companion)
    }
  })
}

function floatingObjectDragPlugin(dragDocument?: FloatingObjectDragDocument): Plugin {
  return new Plugin({
    props: {
      handleDOMEvents: {
        mousedown: (view, event) => {
          if (!view.editable || event.button !== 0) return false
          const target = event.target as HTMLElement | null
          if (!target) return false
          // Activate on the move handle of an image block, anywhere on the
          // image body (Word parity: grab the picture itself), or on a
          // textbox/shape body — its text isn't edited in place, so the
          // body gesture is unambiguous
          const handle = target.closest('.doc-move-handle') as HTMLElement | null
          const chartBody = target.closest('.img-resize-handle, .doc-chart-title')
            ? null
            : target.closest<HTMLElement>('.doc-chart-frame')
          let body = handle ? null : (target.closest('.doc-textbox') as HTMLElement | null)
          let imgBody: HTMLElement | null = null
          if (
            !handle &&
            !body &&
            !chartBody &&
            !target.closest('.img-resize-handle') &&
            !document.body.classList.contains('docs-crop-active')
          ) {
            imgBody = target.closest('.doc-img-wrap') as HTMLElement | null
            // behind-text pictures sit under the text layer: a press that
            // hits no glyph falls through to the picture painted below
            if (!imgBody) imgBody = findFloatImageAt(event.clientX, event.clientY)
            if (!imgBody) body = findBehindBoxAt(event.clientX, event.clientY)
          }
          const inlineImage = target.matches('img.doc-inline-img')
            ? target.closest<HTMLElement>('.doc-inline-pic')
            : null
          const wrapper =
            (handle ?? body ?? imgBody ?? chartBody)?.closest<HTMLElement>('.doc-protected') ??
            inlineImage?.closest<HTMLElement>('p')
          if (!wrapper) return false

          // Find the ProseMirror node position
          let pos = -1
          view.state.doc.descendants((node, p) => {
            if (pos !== -1) return false
            if (
              (node.type.name === 'docProtected' ||
                (inlineImage && node.type.name === 'docParagraph')) &&
              view.nodeDOM(p) === wrapper
            )
              pos = p
            return pos === -1
          })
          if (pos === -1) return false
          const carrier = view.state.doc.nodeAt(pos)
          if (!carrier) return false
          const embedded = inlineImage && carrier.type.name === 'docParagraph'
          const node = embedded ? standaloneFloatOf(carrier) : carrier
          if (!node) return false
          const chart = node.attrs.chartDisplay as ChartDisplay | null
          const isChart = !!chart && (chart.layoutEditable === true || !!node.attrs.genChart)
          const isImage = node.attrs.blockType === 'image' || isChart
          const isTextbox = Array.isArray(node.attrs.textboxes) && node.attrs.textboxes.length > 0
          if (!isImage && !isTextbox) return false
          // Body activation is for prst shapes and pictures: plain text
          // boxes keep click-to-type
          const boxes = (node.attrs.textboxes as TextboxDisplay[] | null) ?? []
          const pressedBox = body
            ? boxes[Array.from(wrapper.querySelectorAll('.doc-textbox')).indexOf(body)]
            : undefined
          // a photo sharing the paragraph with text boxes renders as a filled
          // read-only box: it is a picture, so grab it like one
          const isPictureBox = !!pressedBox?.picture
          const isShapeBody = isTextbox && (!!boxes[0]?.prst || isPictureBox)
          if (!handle && !isShapeBody && !((imgBody || embedded || chartBody) && isImage))
            return false

          event.preventDefault()
          event.stopPropagation()
          const tr = view.state.tr
          view.dispatch(
            embedded
              ? tr.setSelection(NodeSelection.create(tr.doc, pos + 1))
              : selectBoxAt(tr, pos, Math.max(0, boxes.indexOf(pressedBox!))),
          )
          // preventDefault suppressed the native focus: restore it, or
          // keyboard follow-ups (Delete, undo, arrows) go nowhere
          view.focus()
          // in a multi-drawing paragraph every box positions by its own anchor
          // offset; the paragraph-level drag below would only rewrite the
          // paragraph offsets without moving the photo: select only
          if (isPictureBox && boxes.length > 1) return true

          const zoom = displayedCanvasScale(wrapper.closest<HTMLElement>('.doc-zoom'))
          const { scroller, scrollOffset } = captureDragScroll(wrapper)
          const localDocument = view.state.doc
          const sourceDocument = dragDocument?.readState().doc ?? localDocument
          const startX = event.clientX
          const startY = event.clientY
          // Start position of the picture in its offset space (px). When the
          // attrs carry no numeric offset (fresh floats, align presets,
          // inline pictures) derive it from the rendered slot, so the drop
          // lands exactly where the user let go instead of jumping.
          const innerWrap =
            inlineImage ??
            wrapper.querySelector<HTMLElement>(isChart ? '.doc-chart-frame' : '.doc-img-wrap')
          const startVisualRect = (innerWrap ?? wrapper).getBoundingClientRect()
          const wrapperStartRect = wrapper.getBoundingClientRect()
          const anchorLocked = !!node.attrs.imageAnchorLocked
          // Paragraph and paper geometry is measured once, in the viewport
          // coordinates at that moment. Direct pointer and scroll events share it.
          let dropSnapshot:
            | {
                anchors: ImageParagraphAnchor[]
                pages: ImageDropPage[]
                scroll: { x: number; y: number }
              }
            | undefined
          const placeAt = (left: number, top: number, scroll: { x: number; y: number }) => {
            if (!dropSnapshot) {
              const pages = isImage && !anchorLocked ? imageDropPages(view.dom, zoom) : []
              dropSnapshot = {
                pages,
                anchors:
                  isImage && !anchorLocked
                    ? imageParagraphAnchors(view, pos, wrapper, pages, zoom)
                    : [],
                scroll,
              }
            }
            const x = scroll.x - dropSnapshot.scroll.x
            const y = scroll.y - dropSnapshot.scroll.y
            const placed = placeImageDrop(
              dropSnapshot.anchors,
              left + x,
              top + y,
              startVisualRect.height,
              dropSnapshot.pages,
              zoom,
            )
            return { ...placed, top: placed.top - y, anchorDx: x, anchorDy: y }
          }
          let paragraphAnchor: ImageParagraphAnchor | null = null
          const wrapMode = (node.attrs.imageWrap as string | null) ?? null
          const isSideFloat = !!wrapMode && /^(?:square|tight|through)-/.test(wrapMode)
          const imgW = innerWrap?.offsetWidth || Number(node.attrs.imageWidthPx ?? 0) || 0
          // the containing block the offsets resolve against (column width)
          let colW = wrapper.clientWidth
          if (isSideFloat && wrapper.parentElement) {
            const pcs = getComputedStyle(wrapper.parentElement)
            colW =
              wrapper.parentElement.clientWidth -
              (parseFloat(pcs.paddingLeft) || 0) -
              (parseFloat(pcs.paddingRight) || 0)
          }
          const attrX = node.attrs.imageOffsetXEmu
          const attrY = node.attrs.imageOffsetYEmu
          let startPxX: number
          if (attrX != null) {
            startPxX = Number(attrX) / EMU_PER_PX
          } else if (!wrapMode && innerWrap) {
            // inline picture: measure the visual spot inside its paragraph
            const wr = wrapper.getBoundingClientRect()
            const ir = innerWrap.getBoundingClientRect()
            startPxX = (ir.left - wr.left) / zoom
          } else {
            const posH = node.attrs.imagePosH as string | null
            const slot = wrapMode?.endsWith('-right')
              ? 'right'
              : wrapMode === 'topBottom' || posH === 'center'
                ? 'center'
                : posH === 'right'
                  ? 'right'
                  : 'left'
            startPxX =
              slot === 'center'
                ? Math.max(0, (colW - imgW) / 2)
                : slot === 'right'
                  ? Math.max(0, colW - imgW)
                  : 0
          }
          const startPxY = attrY != null ? Number(attrY) / EMU_PER_PX : 0

          // Visual feedback: apply CSS translate during drag. Cropped pictures put
          // rot/flip (and the front/behind offset) on the overflow-hidden crop
          // wrapper — translate that, or the image slides inside the fixed window.
          // A turned textbox sits static inside the rotated .box-rotator that owns
          // the float slot: translate the rotator (same target as the rotate
          // plugin's turnEl), or the box slides along the rotated axes
          const visual = (
            isTextbox
              ? (wrapper.querySelector('.box-rotator') ?? wrapper.querySelector('.doc-textbox'))
              : wrapper.querySelector(
                  isChart
                    ? '.doc-chart-frame'
                    : '.doc-img-crop, .doc-protected-img, .doc-inline-img',
                )
          ) as HTMLElement | null
          // Images may already carry a rotation/flip transform: the drag translate
          // must compose with it (prepended = applied in screen space) and the
          // original must come back on mouseup, or the orientation vanishes
          const baseTransform = visual?.style.transform ?? ''
          const anchorMarker = isImage
            ? (wrapper.querySelector('.doc-image-anchor-marker') as HTMLElement | null)
            : null
          const anchorMarkerTransform = anchorMarker?.style.transform ?? ''
          const anchorMarkerLeft = anchorMarker?.style.left ?? ''

          let sourcePage: ReturnType<typeof dragPaperAt>
          let modelPaper: FloatingPicturePaper | undefined
          let fixedPage: ReturnType<typeof pictureDragPage>
          let sourceScroll = { x: 0, y: 0 }
          let dragImage: HTMLElement | undefined
          const visualVisibility = visual?.style.visibility ?? ''
          const releaseDragImage = () => {
            dragImage?.remove()
            dragImage = undefined
            if (visual) visual.style.visibility = visualVisibility
          }
          const paintImage = (
            left: number,
            top: number,
            scroll: { x: number; y: number },
            acrossPages: boolean,
          ) => {
            if (!visual) return
            if (acrossPages && scroller) {
              // A page clips its own editor contents. The preview belongs to
              // the scroll viewport so it can travel across that clip.
              if (!dragImage) {
                dragImage = document.createElement('div')
                dragImage.className = 'doc-drag-picture'
                dragImage.setAttribute('aria-hidden', 'true')
                const copy = visual.cloneNode(true) as HTMLElement
                copy.style.width = `${visual.offsetWidth}px`
                copy.style.height = `${visual.offsetHeight}px`
                copy.style.maxWidth = 'none'
                copy.style.transform = baseTransform
                dragImage.append(copy)
                document.body.append(dragImage)
                visual.style.visibility = 'hidden'
              }
              const pane = scroller.getBoundingClientRect()
              dragImage.style.left = `${left}px`
              dragImage.style.top = `${top}px`
              dragImage.style.width = `${startVisualRect.width / zoom}px`
              dragImage.style.height = `${startVisualRect.height / zoom}px`
              dragImage.style.transform = `scale(${zoom})`
              const inset = (value: number) => `${Math.max(0, value / zoom)}px`
              dragImage.style.clipPath = `inset(${inset(pane.top - top)} ${inset(left + startVisualRect.width - pane.right)} ${inset(top + startVisualRect.height - pane.bottom)} ${inset(pane.left - left)})`
              return
            }
            releaseDragImage()
            visual.style.transform =
              `translate(${(left - startVisualRect.left + scroll.x) / zoom}px, ${(top - startVisualRect.top + scroll.y) / zoom}px)` +
              (baseTransform ? ` ${baseTransform}` : '')
          }
          const onOriginalPage = (top: number) =>
            fixedPage && top >= fixedPage.top - 0.5 && top < fixedPage.bottom
          const modelPlacement = (left: number, top: number, scroll: { x: number; y: number }) => {
            if (!modelPaper || !dragDocument?.paperAt) return
            const original = dragDocument.paperAt(top, modelPaper.index)
            if (!original) return
            const mayReanchor =
              !anchorLocked &&
              !node.attrs.blockRevision &&
              Number(node.attrs.imageRotDeg ?? 0) === 0
            let paper = (mayReanchor && dragDocument.paperAt(top)) || original
            const width = startVisualRect.width
            const height = startVisualRect.height
            const nextWrap = wrapMode ?? 'topBottom'
            const flow = nextWrap === 'topBottom'
            const inPaper = (sheet: FloatingPicturePaper): ImageDropPage =>
              flow && height <= sheet.bodyBottom - sheet.bodyTop
                ? { ...sheet, paperTop: sheet.bodyTop, paperBottom: sheet.bodyBottom }
                : sheet
            const sourceTop = wrapperStartRect.top - scroll.y
            const lastTop = paper.bodyBottom - height
            const needsNewAnchor =
              paper.index !== original.index || (flow && Math.min(top, lastTop) < sourceTop - 0.5)
            let x = pictureDropLeft(left, width, paper)
            const sourcePosition = dragDocument.toSource(pos)
            const originOf = (candidate: ImageParagraphAnchor) =>
              candidate.node.attrs.pageBreakBefore === true
                ? (candidate.afterTop ?? candidate.rect.bottom)
                : candidate.rect.top
            const candidates =
              mayReanchor && needsNewAnchor
                ? (dragDocument.anchorsOnPaper?.(paper.index) ?? []).filter(
                    (candidate) =>
                      candidate.pos !== sourcePosition &&
                      (!flow ||
                        height > paper.bodyBottom - paper.bodyTop ||
                        originOf(candidate) <= lastTop + 0.5),
                  )
                : []
            let landing = placeImageDrop(candidates, x, top, height, [inPaper(paper)], zoom)
            if (paper.index !== original.index && !landing.anchor) {
              paper = original
              x = pictureDropLeft(left, width, paper)
              landing = placeImageDrop([], x, top, height, [inPaper(paper)], zoom)
            }
            const { anchor } = landing
            const afterOpener = anchor?.node.attrs.pageBreakBefore === true
            const anchorTop = anchor ? originOf(anchor) : sourceTop
            // A top/bottom band's flow starts at its anchor. Moving it above
            // that point paints over preceding lines, which cannot wrap back
            // around a later block. Choose the anchor before committing the Y.
            const landingTop = flow ? Math.max(landing.top, anchorTop) : landing.top
            return { paper, left: x, top: landingTop, anchor, afterOpener, anchorTop, nextWrap }
          }
          const paperForDrop = (top: number, scroll: { x: number; y: number }) => {
            if (modelPaper) {
              if (anchorLocked) top = startVisualRect.top - scroll.y
              return dragDocument?.paperAt?.(top)
            }
            if (!sourcePage) return
            const y = top + scroll.y - sourceScroll.y
            if (anchorLocked || (y >= sourcePage.top - 0.5 && y < sourcePage.bottom)) {
              const dx = sourceScroll.x - scroll.x
              return {
                left: sourcePage.left + dx,
                right: sourcePage.right + dx,
                marginLeft: sourcePage.marginLeft + dx,
                marginRight: sourcePage.marginRight + dx,
              }
            }
            return dragPaperAt(view.dom, top, zoom)
          }

          // The pointer stays in screen space. The preview is painted inside
          // the scrolling editor and must also cancel the canvas displacement.
          let dragging = false
          let pointerX = startX
          let pointerY = startY
          const paintDrag = () => {
            if (
              view.isDestroyed ||
              view.state.doc !== localDocument ||
              !view.dom.contains(wrapper)
            ) {
              return cancel()
            }
            const dx = pointerX - startX
            const dy = pointerY - startY
            if (!dragging && Math.abs(dx / zoom) < 3 && Math.abs(dy / zoom) < 3) return
            const scroll = scrollOffset()
            if (!dragging && isImage) {
              sourceScroll = scroll
              modelPaper = dragDocument?.paperAt?.(startVisualRect.top - scroll.y)
              sourcePage = dragPaperAt(view.dom, startVisualRect.top - scroll.y, zoom)
              fixedPage = pictureDragPage(sourcePage, node.attrs)
            }
            dragging = true
            const previewTop = startVisualRect.top + dy
            const model = modelPlacement(startVisualRect.left + dx, previewTop, scroll)
            const previewLeft =
              model?.left ??
              pictureDropLeft(
                startVisualRect.left + dx,
                startVisualRect.width,
                paperForDrop(previewTop, scroll),
              )
            const keepAnchor = onOriginalPage(previewTop + scroll.y - sourceScroll.y)
            const placed =
              !model && isImage && !keepAnchor
                ? placeAt(previewLeft, previewTop, scroll)
                : undefined
            paintImage(
              previewLeft,
              model?.top ?? previewTop,
              scroll,
              !!model && model.paper.index !== modelPaper?.index,
            )
            if (!anchorMarker) return
            const anchor = model?.anchor ?? placed?.anchor
            if (anchor) {
              const markerY =
                (anchor.rect.top - (placed?.anchorDy ?? 0) + scroll.y - wrapperStartRect.top) / zoom
              const markerX =
                (anchor.rect.left - (placed?.anchorDx ?? 0) + scroll.x - wrapperStartRect.left) /
                  zoom -
                32
              anchorMarker.style.transform = `translateY(${markerY.toFixed(1)}px)`
              anchorMarker.style.left = `${markerX.toFixed(1)}px`
              anchorMarker.dataset.anchorTargetPos = String(anchor.pos)
            } else {
              anchorMarker.style.transform = anchorMarkerTransform
              anchorMarker.style.left = anchorMarkerLeft
              delete anchorMarker.dataset.anchorTargetPos
            }
          }
          const onMove = (e: MouseEvent) => {
            pointerX = e.clientX
            pointerY = e.clientY
            paintDrag()
          }
          const onScroll = () => {
            if (dragging) paintDrag()
          }
          const cleanup = () => {
            scroller?.removeEventListener('scroll', onScroll)
            releaseDragImage()
            if (visual) visual.style.transform = baseTransform
            if (anchorMarker) {
              anchorMarker.style.transform = anchorMarkerTransform
              anchorMarker.style.left = anchorMarkerLeft
              delete anchorMarker.dataset.anchorTargetPos
            }
          }
          const onUp = (e: MouseEvent) => {
            cleanup()
            if (
              !dragging ||
              view.isDestroyed ||
              !view.editable ||
              view.state.doc !== localDocument ||
              !view.dom.contains(wrapper)
            ) {
              return
            }

            const scroll = scrollOffset()
            const rawDx = e.clientX - startX
            const rawDy = e.clientY - startY
            const dx = (rawDx + scroll.x) / zoom
            const dy = (rawDy + scroll.y) / zoom
            // Word allows negative offsets (into the page margin / above the anchor).
            const newX = Math.round((startPxX + dx) * EMU_PER_PX)
            let dropTop = startVisualRect.top + rawDy
            const dropPaper = paperForDrop(dropTop, scroll)
            const dropLeft = pictureDropLeft(
              startVisualRect.left + rawDx,
              startVisualRect.width,
              dropPaper,
            )
            const state = dragDocument?.readState() ?? view.state
            if (state.doc !== sourceDocument) return
            const position = dragDocument ? dragDocument.toSource(pos) : pos
            if (position === undefined) return
            const currentCarrier = state.doc.nodeAt(position)
            if (!currentCarrier?.eq(carrier)) return
            const currentNode = embedded ? standaloneFloatOf(currentCarrier) : currentCarrier
            if (!currentNode) return
            const dispatch = dragDocument ? dragDocument.dispatch : view.dispatch
            if (isImage && modelPaper && dragDocument?.paperAt) {
              const landing = modelPlacement(startVisualRect.left + rawDx, dropTop, scroll)
              if (!landing) return
              const { paper: target, anchor, afterOpener, anchorTop, nextWrap } = landing
              const wasInline = !wrapMode
              const horizontal = isChart
                ? 'column'
                : (currentNode.attrs.imageRelH ?? (wasInline ? 'page' : 'column'))
              const vertical = currentNode.attrs.imageRelV ?? 'paragraph'
              const x = pictureDropOffset(
                landing.left,
                startVisualRect.width,
                horizontal,
                target,
                zoom,
              )
              const yOrigin =
                vertical === 'page'
                  ? target.paperTop
                  : vertical === 'margin'
                    ? target.marginTop
                    : anchorTop
              const attrs = {
                imageWrap: nextWrap,
                imageRelH: horizontal,
                imageRelV: vertical,
                ...standalonePictureOffsetPatch(
                  x.emu,
                  Math.round(((landing.top - yOrigin) / zoom) * EMU_PER_PX),
                ),
              }
              const tr = state.tr
              if (anchor) {
                tr.delete(position, position + currentCarrier.nodeSize)
                const insert = tr.mapping.map(anchor.pos + (afterOpener ? anchor.node.nodeSize : 0))
                tr.insert(
                  insert,
                  currentNode.type.create(
                    { ...currentNode.attrs, ...attrs },
                    currentNode.content,
                    currentNode.marks,
                  ),
                )
                tr.setSelection(NodeSelection.create(tr.doc, insert))
              } else {
                // The picture stays in its measured slot until the next layout.
                // Attribute steps preserve that slot in the page projection.
                if (embedded)
                  replacePictureRepresentation(
                    tr,
                    position,
                    position + currentCarrier.nodeSize,
                    currentNode.type.create({
                      ...currentNode.attrs,
                      ...attrs,
                    }),
                  )
                else
                  for (const [key, value] of Object.entries(attrs)) {
                    if (value !== currentNode.attrs[key]) tr.setNodeAttribute(position, key, value)
                  }
                tr.setSelection(NodeSelection.create(tr.doc, position))
              }
              // A replacement has no measured slot in the old paper. Keep the
              // drag image at its release point until the new paper is published.
              paintImage(landing.left, landing.top, scroll, target.index !== modelPaper.index)
              dispatch(
                tr.setMeta(COMMIT_GEOMETRY, true).setMeta(HOLD_GEOMETRY_PAINT, {
                  release: cleanup,
                  revealPicture: true,
                }),
              )
              if (dragDocument.readState().doc === state.doc) cleanup()
              return
            }
            if (
              isImage &&
              !isChart &&
              fixedPage &&
              onOriginalPage(dropTop + scroll.y - sourceScroll.y)
            ) {
              // The same positioning patch as setImagePosition. Moving on the
              // anchor's page does not change the anchor, bases or wrap side.
              // A DOM rect read before repagination still has the old float
              // shift, so do not apply settleDroppedImage to these coordinates.
              const x = Math.round(
                ((dropLeft + scroll.x - sourceScroll.x - fixedPage.xOrigin) / zoom) * EMU_PER_PX,
              )
              const y = Math.round(
                ((dropTop + scroll.y - sourceScroll.y - fixedPage.yOrigin) / zoom) * EMU_PER_PX,
              )
              dispatch(
                state.tr
                  .setNodeMarkup(position, undefined, {
                    ...currentNode.attrs,
                    ...standalonePictureOffsetPatch(x, y),
                  })
                  .setMeta(COMMIT_GEOMETRY, true),
              )
              return
            }
            let restDy = dy
            let anchorDy = 0
            let crossPage: ReturnType<typeof dragPaperAt>
            if (isImage) {
              const placed = placeAt(dropLeft, dropTop, scroll)
              paragraphAnchor = placed.anchor
              anchorDy = placed.anchorDy
              restDy += (placed.top - dropTop) / zoom
              dropTop = placed.top
              if (
                paragraphAnchor &&
                !anchorLocked &&
                !currentNode.attrs.blockRevision &&
                Number(currentNode.attrs.imageRotDeg ?? 0) === 0
              ) {
                const target = dragPaperAt(view.dom, dropTop, zoom)
                if (sourcePage && target && sourcePage.index !== target.index) crossPage = target
              }
            }
            // The transaction inserts before the chosen paragraph. A forced
            // opener stays first on its paper and the picture goes after it.
            const afterOpener = !!crossPage && paragraphAnchor?.node.attrs.pageBreakBefore === true
            const anchorY = paragraphAnchor
              ? (afterOpener ? paragraphAnchor.rect.bottom : paragraphAnchor.rect.top) - anchorDy
              : undefined
            const relV = currentNode.attrs.imageRelV
            const yOrigin =
              crossPage && relV === 'page'
                ? crossPage.top
                : crossPage && relV === 'margin'
                  ? crossPage.marginTop
                  : anchorY
            const newY = Math.round(
              (yOrigin === undefined ? startPxY + restDy : (dropTop - yOrigin) / zoom) * EMU_PER_PX,
            )

            if (isTextbox) {
              const box = boxes.length === 1 ? boxes[0] : null
              // A wrapped shape is positioned by its carrier, not by the
              // paragraph transform used by shapes in the text flow.
              const ownsPosition = box && (box.wrapSide || box.floating)
              const shapeX = ownsPosition
                ? (box.offsetXEmu ??
                    attrX ??
                    Math.round(
                      ((startVisualRect.left - wrapperStartRect.left) / zoom) * EMU_PER_PX,
                    )) + Math.round(dx * EMU_PER_PX)
                : newX
              const movedY = (box?.offsetYEmu ?? attrY ?? 0) + Math.round(dy * EMU_PER_PX)
              const shapeY = ownsPosition ? (box.wrapSide ? Math.max(0, movedY) : movedY) : newY
              const shapeBoxes = ownsPosition
                ? [
                    {
                      ...box,
                      offsetXEmu: shapeX,
                      offsetYEmu: shapeY,
                      wrapEdgePx: box.wrapSide
                        ? (box.wrapEdgePx ?? 0) + (box.wrapSide === 'right' ? -dx : dx)
                        : box.wrapEdgePx,
                      bandTopPx: box.bandTopPx === undefined ? undefined : box.bandTopPx + dy,
                      bandBottomPx:
                        box.bandBottomPx === undefined ? undefined : box.bandBottomPx + dy,
                    },
                  ]
                : currentNode.attrs.textboxes
              dispatch(
                state.tr
                  .setNodeMarkup(position, undefined, {
                    ...currentNode.attrs,
                    textboxes: shapeBoxes,
                    imageWrap:
                      currentNode.attrs.imageWrap &&
                      currentNode.attrs.imageWrap !== SHAPE_INLINE_WRAP
                        ? currentNode.attrs.imageWrap
                        : 'square-left',
                    ...standalonePictureOffsetPatch(shapeX, shapeY),
                  })
                  .setMeta(COMMIT_GEOMETRY, true),
              )
            } else {
              // pictures keep their wrap kind, but square/tight/through (and
              // fresh inline conversions) re-pick the wrap side from the drop
              // position — Word wraps text on the open side of the picture
              const prev = (currentNode.attrs.imageWrap as string | null) ?? null
              const kindMatch = prev ? /^(square|tight|through)-(?:left|right)$/.exec(prev) : null
              const relH = isChart ? 'column' : currentNode.attrs.imageRelH
              const paper = crossPage ?? dropPaper
              const horizontal = paper
                ? pictureDropOffset(dropLeft, startVisualRect.width, relH, paper, zoom)
                : undefined
              let nextWrap = prev ?? 'square-left'
              if (!prev || kindMatch) {
                const kind = kindMatch?.[1] ?? 'square'
                const centerX = startPxX + dx + imgW / 2
                nextWrap = `${kind}-${horizontal?.side ?? (colW > 0 && centerX > colW / 2 ? 'right' : 'left')}`
              }
              const attrs = {
                ...currentNode.attrs,
                imageWrap: isChart ? 'topBottom' : nextWrap,
                ...(isChart ? { imageRelH: 'column', imageRelV: 'paragraph' } : {}),
                ...standalonePictureOffsetPatch(
                  horizontal?.emu ?? newX,
                  isChart ? Math.max(0, newY) : newY,
                ),
              }
              if (
                paragraphAnchor &&
                !currentNode.attrs.imageAnchorLocked &&
                !currentNode.attrs.blockRevision
              ) {
                // A floating picture's top-level atom is its OOXML anchor
                // paragraph. Move that atom immediately before the paragraph
                // selected by the drag, preserving docxIndex as the patch
                // identity and rebasing Y to the new paragraph above.
                let movedNode = currentNode.type.create(
                  attrs,
                  currentNode.content,
                  currentNode.marks,
                )
                if (crossPage && (relV === 'paragraph' || relV === 'line' || relV == null)) {
                  const origin = pictureParagraphOrigin(
                    view,
                    wrapper,
                    pos + currentCarrier.nodeSize,
                    paragraphAnchor,
                    afterOpener,
                    movedNode,
                    crossPage,
                    zoom,
                  )
                  if (origin !== undefined) {
                    movedNode = currentNode.type.create(
                      {
                        ...attrs,
                        imageOffsetYEmu: Math.round(((dropTop - origin) / zoom) * EMU_PER_PX),
                      },
                      currentNode.content,
                      currentNode.marks,
                    )
                  }
                }
                const anchor = dragDocument
                  ? dragDocument.toSource(paragraphAnchor.pos)
                  : paragraphAnchor.pos
                if (anchor === undefined) return
                const tr = state.tr.delete(position, position + currentCarrier.nodeSize)
                const insertPos = tr.mapping.map(
                  anchor + (afterOpener ? paragraphAnchor.node.nodeSize : 0),
                )
                tr.insert(insertPos, movedNode)
                tr.setSelection(NodeSelection.create(tr.doc, insertPos))
                if (crossPage || dragDocument || horizontal)
                  tr.setMeta(COMMIT_GEOMETRY, crossPage ?? true)
                dispatch(tr)
                if (!crossPage && !dragDocument && !isChart)
                  settleDroppedImage(
                    view,
                    insertPos,
                    horizontal ? undefined : dropLeft,
                    dropTop,
                    zoom,
                  )
              } else {
                const tr = embedded
                  ? state.tr.replaceWith(
                      position,
                      position + currentCarrier.nodeSize,
                      currentNode.type.create(attrs),
                    )
                  : state.tr.setNodeMarkup(position, undefined, attrs)
                if (embedded) tr.setSelection(NodeSelection.create(tr.doc, position))
                if (dragDocument || horizontal) tr.setMeta(COMMIT_GEOMETRY, true)
                dispatch(tr)
                if (!dragDocument && !isChart)
                  settleDroppedImage(view, pos, horizontal ? undefined : dropLeft, dropTop, zoom)
              }
            }
          }

          const cancel = trackMouseGesture(window, { move: onMove, commit: onUp, cancel: cleanup })
          scroller?.addEventListener('scroll', onScroll, { passive: true })
          return true
        },
      },
    },
  })
}

export type DomSpec = [string, Record<string, string>, ...unknown[]]

/**
 * Paragraph node for textbox sub-editors. Named docParagraph on purpose so
 * ribbon paragraph commands (updateAttributes('docParagraph', ...)) work
 * unchanged whether they target the main editor or a textbox.
 */
export const TextboxParagraph = Node.create({
  name: 'docParagraph',
  group: 'block',
  content: 'inline*',
  addAttributes() {
    return {
      styleId: { default: null as string | null },
      align: { default: null as string | null },
      lineSpacing: { default: null as number | null },
      lineRule: { default: null as string | null },
      lineRawTwips: { default: null as number | null },
      snapToGrid: { default: null as boolean | null },
      indentLeft: { default: null as number | null },
      indentRight: { default: null as number | null },
      indentFirstLine: { default: null as number | null },
      spaceBefore: { default: null as number | null },
      spaceAfter: { default: null as number | null },
      spaceBeforeAuto: { default: null as boolean | null },
      spaceAfterAuto: { default: null as boolean | null },
      shadingFill: { default: null as string | null },
      shadingDisplay: { default: null as string | null },
      shadingClear: { default: null as boolean | null },
      borders: { default: null as string | null },
      listMarker: { default: null as TextboxListMarker | null },
    }
  },
  parseHTML() {
    return [{ tag: 'div.doc-textbox-para' }, { tag: 'p' }]
  },
  renderHTML({ node }) {
    // same line strut rules as the main editor's blockAttrs (Word applies the
    // typed line grid inside textboxes too; w:snapToGrid=0 opts out): without
    // them every CJK textbox line inherited the body's grid pixel value
    const lineRule = (node.attrs.lineRule as 'auto' | 'atLeast' | 'exact' | null) ?? undefined
    const lineRawTwips =
      node.attrs.lineRawTwips != null ? Number(node.attrs.lineRawTwips) : undefined
    const lineSpacing = node.attrs.lineSpacing ? Number(node.attrs.lineSpacing) : undefined
    const marker = node.attrs.listMarker as TextboxListMarker | null
    const classes = ['doc-textbox-para']
    // an empty list paragraph keeps its line box: Word still shows the marker
    if (node.content.size === 0 && !marker) classes.push('doc-textbox-para-empty')
    if ((lineRule === 'exact' && lineRawTwips) || lineRule === 'atLeast')
      classes.push('doc-lh-fixed')
    if (node.attrs.snapToGrid === false) classes.push('doc-nosnap')
    const attrs: Record<string, string> = { class: classes.join(' ') }
    if (node.attrs.styleId) attrs['data-style'] = String(node.attrs.styleId)
    const fontStyles: string[] = []
    const para = layoutParaOf(node)
    if (node.textContent && !isSpaceOnlyParagraph(para)) {
      const box = textParaLineBox(para, { fontBox: true, leadGapZero: true, struts: false })
      fontStyles.push(...box.styles)
      for (const extra of box.classes) attrs.class += ` ${extra}`
    } else if (node.textContent) {
      // space-only: the mark sizes the line with the Latin factor, never the space run
      fontStyles.push('--doc-line-factor:var(--doc-line-factor-latin,1.2)')
    }
    const mult = cssAutoLineMult(lineRule, lineRawTwips, lineSpacing)
    const leadTop = cssLeadTop(lineRule, lineRawTwips, lineSpacing)
    if (marker)
      attrs['data-marker'] = marker.symbol ? substituteMarker(marker.text).text : marker.text
    if (marker?.picBulletSrc) attrs['data-marker-pic'] = ''
    // Word precedence: the paragraph's own w:ind (an explicit 0 included), else the numbering
    // level's, else the style's
    const indentLeft = (node.attrs.indentLeft as number | null) ?? marker?.indentLeft ?? null
    const indentRight = (node.attrs.indentRight as number | null) ?? marker?.indentRight ?? null
    const ownFirstLine = node.attrs.indentFirstLine as number | null
    const firstLine = Number(ownFirstLine ?? marker?.firstLine ?? -(marker?.hanging ?? 0))
    const hanging = marker && firstLine < 0 ? -firstLine : 0
    // no hanging area at all: Word runs the marker to the next default tab stop (0.5in)
    const markerTab = marker && !hanging && firstLine <= 0 ? ';--li-tab:36pt' : ''
    const shdBg = (node.attrs.shadingDisplay ?? node.attrs.shadingFill) as string | null
    const styles = [
      node.attrs.align ? textAlignDecl(String(node.attrs.align)) : '',
      ...fontStyles,
      cssLineHeight(lineRule, lineRawTwips, lineSpacing)
        ? `line-height:${cssLineHeight(lineRule, lineRawTwips, lineSpacing)}`
        : '',
      cssExactLineCap(lineRule, lineRawTwips)
        ? `--doc-lh-cap:${cssExactLineCap(lineRule, lineRawTwips)}`
        : lineRule === 'atLeast'
          ? '--doc-lh-cap:initial'
          : '',
      // explicit single (mult 1) still overrides an inherited style/doc multiple
      mult ? `--doc-line-mult:${mult}` : '',
      leadTop ? `--doc-lead-top:${leadTop}` : '',
      node.attrs.snapToGrid === false ? '--doc-grid-pitch:0.0001px' : '',
      // the marker box hangs on the inline-start side of the resolved indent
      ...effectivePPrCss(
        { indentLeftTwips: indentLeft, indentRightTwips: indentRight },
        { snap: false },
      ),
      // a list marker owns the hanging area (a positive first line instead puts the marker at
      // the first-line position); the style's first-line indent must not shift the text
      marker
        ? `--li-hang:${hanging / 20}pt;text-indent:${firstLine > 0 ? firstLine / 20 : 0}pt${markerTab}`
        : ownFirstLine != null
          ? `text-indent:${Number(ownFirstLine) / 20}pt`
          : '',
      marker?.szHalfPoints ? `--li-marker-size:${marker.szHalfPoints / 2}pt` : '',
      marker?.picBulletSrc ? `--li-marker-pic:url("${marker.picBulletSrc}")` : '',
      ...(marker?.symbol ? substituteMarker(marker.text).styles : []),
      marker?.oversized ? MARKER_NATURAL_LINE_HEIGHT : '',
      ...effectivePPrCss(
        {
          spaceBeforeTwips: node.attrs.spaceBefore as number | null,
          spaceAfterTwips: node.attrs.spaceAfter as number | null,
          spaceBeforeAuto: node.attrs.spaceBeforeAuto as boolean | null,
          spaceAfterAuto: node.attrs.spaceAfterAuto as boolean | null,
        },
        { snap: false },
      ),
      shdBg
        ? `background-color:#${shdBg};${dkBackground(`#${shdBg}`)}`
        : node.attrs.shadingClear
          ? 'background-color:transparent'
          : '',
    ]
      .filter(Boolean)
      .join(';')
    if (styles) attrs.style = styles
    {
      const ink = fillInk(shdBg)
      if (ink) attrs['data-ink'] = ink
    }
    return ['div', attrs, 0]
  },
})

/**
 * Ordered-list renumbering inside a textbox sub-editor. Counters run per box
 * (the parse side computes them per box too — the document-wide sequence is out
 * of reach from here), restarting at each level-0 item of the same numId. The
 * pass runs on every doc change but only dispatches when a marker text actually
 * moved, and its own dispatches carry a meta guard so it never loops.
 */
/** Per-box ordered marker texts in document order (null = not an ordered
 * item). Any item restarts the levels below its own, as Word does. */
export function textboxOrderedMarkerTexts(
  markers: ReadonlyArray<TextboxListMarker | null | undefined>,
): Array<string | null> {
  const counters = new Map<string, number>()
  return markers.map((marker) => {
    if (!marker || marker.kind !== 'ordered' || marker.numId == null) return null
    const ilvl = marker.ilvl ?? 0
    for (const k of Array.from(counters.keys())) {
      if (k.startsWith(`${marker.numId}:`) && Number(k.split(':')[1]) > ilvl) counters.delete(k)
    }
    const key = `${marker.numId}:${ilvl}`
    const next = (counters.get(key) ?? 0) + 1
    counters.set(key, next)
    return `${next}.`
  })
}

export const TextboxListRenumber = Extension.create({
  name: 'textboxListRenumber',
  addProseMirrorPlugins() {
    return [
      new Plugin({
        key: new PluginKey('textboxListRenumber'),
        appendTransaction: (transactions, _oldState, newState) => {
          const ours = transactions.some((tr) => tr.getMeta('textboxListRenumber'))
          const structural = transactions.some((tr) => tr.docChanged)
          if (!structural || ours) return null
          const markers: Array<TextboxListMarker | null> = []
          const positions: number[] = []
          newState.doc.forEach((node, pos) => {
            markers.push(node.attrs.listMarker as TextboxListMarker | null)
            positions.push(pos)
          })
          const fixes: Array<{ pos: number; text: string }> = []
          textboxOrderedMarkerTexts(markers).forEach((text, i) => {
            if (text !== null && markers[i]?.text !== text) fixes.push({ pos: positions[i], text })
          })
          if (fixes.length === 0) return null
          const tr = newState.tr
          tr.setMeta('textboxListRenumber', true)
          for (const fix of fixes) {
            const node = newState.doc.nodeAt(fix.pos)
            if (!node) continue
            tr.setNodeMarkup(fix.pos, undefined, {
              ...node.attrs,
              listMarker: { ...(node.attrs.listMarker as TextboxListMarker), text: fix.text },
            })
          }
          return tr
        },
      }),
    ]
  },
})

/** shared with the main editor: same mark names, so ribbon commands route 1:1 */
export const textboxSubExtensions = [
  Node.create({ name: 'doc', topNode: true, content: 'block+' }),
  DocText,
  DocHardBreak,
  TextboxParagraph,
  TabStopExtension,
  InactiveSelectionExtension,
  // inline pictures inside textbox paragraphs (form checkboxes): without the
  // node the sub-editor drops them on load and the first commit loses them
  DocInlineImage,
  BoldMark,
  ItalicMark,
  UnderlineMark,
  StrikeMark,
  LinkMark,
  // research-report sidebars keep PAGE/date/REF fields inside textbox tables;
  // without these marks the whole box fails to load into the sub-editor
  RefFieldMark,
  InstrFieldMark,
  SymMark,
  CtrlCheckboxMark,
  InlineSdtMark,
  EmptyInlineSdt,
  CheckboxToggleExtension,
  DoubleClickWordExtension,
  TextStyleMark,
  FormatOffClearExtension,
  BalancedSpacingExtension,
  CommentMark,
  // tracked runs keep their w:ins / w:del through an edit instead of resurfacing as live text
  InsMark,
  DelMark,
  TextboxListRenumber,
  UndoRedo,
]

// ---- find & replace highlighting ----

export interface SearchHighlight {
  ranges: Array<{ from: number; to: number }>
  activeIndex: number
}

/**
 * Word's AutoFormat-as-you-type for links: a URL followed
 * by a space or Enter turns into a hyperlink. Runs on keydown BEFORE the key
 * itself applies (marks the URL, then lets the key proceed), matching Word's
 * behavior of linkifying the word just completed. Trailing punctuation stays
 * outside the link, and existing links are left alone.
 */
// \ufffc is textBetween's stand-in for inline leaves (breaks, images, note refs):
// a URL must stop there or the match would swallow the atom and the text after it
const AUTOLINK_URL = /(?:https?:\/\/|www\.)[^\s\ufffc]+$/i
const AUTOLINK_TRAILING = /[.,;:!?)\]}'"\u00bb\u203a]+$/

export const AutoLinkOnDelimiter = Extension.create({
  name: 'autoLinkOnDelimiter',
  addProseMirrorPlugins() {
    return [
      new Plugin({
        key: new PluginKey('autoLinkOnDelimiter'),
        props: {
          handleKeyDown(view, event) {
            if (event.key !== ' ' && event.key !== 'Enter') return false
            if (event.altKey || event.ctrlKey || event.metaKey) return false
            const { state } = view
            const { $from, empty } = state.selection
            if (!empty || !view.editable || !$from.parent.isTextblock) return false
            const linkType = state.schema.marks.link
            if (!linkType) return false
            const before = $from.parent.textBetween(0, $from.parentOffset, undefined, '\ufffc')
            const match = AUTOLINK_URL.exec(before)
            if (!match) return false
            let url = match[0]
            const trailing = AUTOLINK_TRAILING.exec(url)
            if (trailing) url = url.slice(0, -trailing[0].length)
            if (url.length < 5) return false
            const start = $from.pos - ($from.parentOffset - match.index)
            const end = start + url.length
            // already inside a link (typing after one, or re-delimiting): leave it
            if (state.doc.rangeHasMark(start, end, linkType)) return false
            const href = /^www\./i.test(url) ? `http://${url}` : url
            view.dispatch(state.tr.addMark(start, end, linkType.create({ href, rId: null })))
            return false // the space/Enter itself proceeds normally
          },
        },
      }),
    ]
  },
})

export const editorExtensions = [
  StreamingTailGuardExtension,
  ScriptFonts,
  DocDocument,
  DocText,
  DocHardBreak,
  DocNoteRef,
  DocXeMark,
  DocRuby,
  DocInlineImage,
  ImageOccurrencesExtension,
  DocInlineMath,
  DocParagraph,
  DocHeading,
  DocListItem,
  DocTable,
  DocTableRow,
  DocTableCell,
  DocTableHeader,
  DocNestedTable,
  DocCellBoxes,
  DocProtected,
  BoldMark,
  ItalicMark,
  UnderlineMark,
  StrikeMark,
  LinkMark,
  RefFieldMark,
  InstrFieldMark,
  SymMark,
  CtrlCheckboxMark,
  InlineSdtMark,
  EmptyInlineSdt,
  RprChangeMark,
  TextStyleMark,
  DocRedaction,
  FormatOffClearExtension,
  BalancedSpacingExtension,
  CommentMark,
  InsMark,
  DelMark,
  UndoRedo,
  CommentEndpointsExtension,
  MultiSelect,
  SearchHighlightExtension,
  FormattingMarksExtension,
  PendingCommentHighlightExtension,
  ResolvedCommentsExtension,
  FieldCodesExtension,
  NativeTableSupport,
  TableHandle,
  TrackChangesExtension,
  LineFactorExtension,
  ListNumberingExtension,
  AnchorLineExtension,
  RuleOverlayExtension,
  PaginationGapsExtension,
  RowFillsExtension,
  FloatVShiftsExtension,
  FloatTableSpacingExtension,
  InactiveSelectionExtension,
  AiQueueAnchorsExtension,
  DocsAnnotationsExtension,
  CheckboxToggleExtension,
  DoubleClickWordExtension,
  OutlineViewExtension,
  PageGapNavExtension,
  TrailingTableExitExtension,
  Gapcursor,
  ImageCopyExtension,
  EnterReplacesSelection,
  HeadingEnterNextStyle,
  WordSelectAllDelete,
  AutoLinkOnDelimiter,
  AutoCorrectExtension,
  WordEditorShortcuts,
  CaretMarksMemory,
  ColumnLayoutExtension,
  WrapObstaclesExtension,
  TabStopExtension,
  JustifyShrinkExtension,
  CjkPunctShrinkExtension,
  WsRunLineHeightExtension,
  DropCapExtension,
  ParaBorderMergeExtension,
  SdtExtension,
  MoveRevisionExtension,
  PPrChangeExtension,
  ParaMarkDelExtension,
  RevisionOriginalExtension,
  BalloonMarkersExtension,
  AutoDirectionExtension,
]
