/**
 * Document lifecycle: open/new (full state reset from a parsed docx), the
 * save pipeline (PM doc → save plan → docx bytes → reparse), and PDF export.
 * Extracted from App.tsx; the App component passes a FileActionContext built
 * fresh per call (wrapped in useCallback with the original dependency lists)
 * so state never goes stale.
 */
import {
  appRootEl,
  firstPaperOnScreen,
  previewIsOpen,
  previewPageEls,
  sectionContentWidthPx,
} from './preview-canvas-snapshot'
import { flushSync } from 'react-dom'
import type { Editor } from '@tiptap/core'
import { GapCursor } from '@tiptap/pm/gapcursor'
import { history } from '@tiptap/pm/history'
import type { Node as ProseMirrorNode, ResolvedPos } from '@tiptap/pm/model'
import { NodeSelection, Selection, TextSelection } from '@tiptap/pm/state'
import { suggestFileName } from '@genoffice/ui'
import { modelTextOf, type RedactableNode } from './ai/redact-view'
import {
  applyPageNumType,
  applySectionSettings,
  applyTitlePg,
  applySectionStartType,
  BLANK_BULLET_NUM_ID,
  BLANK_ORDERED_NUM_ID,
  buildBlankDocx,
  docxAsTemplate,
  paperSizeForLocale,
  findChartWorkbookPath,
  parseChartPartXml,
  parseDocx,
  patchChartPartXml,
  rebuildChartPart,
  scatterXValues,
  buildChartWorkbookXlsxBase64,
  patchChartWorkbookXlsxBase64,
  readDocxPartBase64,
  readPageColor,
  readSections,
  readSectionSettings,
  writeFontConversions,
  saveDocx,
  templateAsDocx,
  type Block,
  type CommentInfo,
  type DocProtection,
  type DefaultFonts,
  type HeaderFooter,
  type NoteInfo,
  type NoteProps,
  type MailMergeMainType,
  type MathPr,
  type ParsedDocFull,
  type PropertyChanges,
  type PageNumberChapter,
  type SectionInfo,
  type SectionSettings,
  type CitationStyleId,
  type SourceInfo,
  type StyleUpsert,
  type ThemeColors,
  type ThemeFonts,
  type ThemeFormat,
  customStyleSetUpserts,
  readDocxStylesXml,
  type WriteProtection,
  type PictureWatermarkSpec,
  type WatermarkSpec,
  type WrittenFontConversion,
  type KinsokuCustom,
  type DrawingGrid,
} from '@genoffice/docx-engine'
import type { Dispatch, SetStateAction } from 'react'
import { labelTableIndex } from './mail-merge/label-sheet'
import type { AiDocContent, OpenDocxResult } from '../shared/ipc'
import { twipsToPx } from './units'
import {
  hfVariantsFromParsed,
  openedFileStartsDirty,
  type DocState,
  type HfVariantKey,
  type HfVariantsState,
  type PendingNumbering,
} from './doc-state'
import { hfSaveOptions, withHfFieldResults } from './hf-sections'
import { grammarHidden } from './grammar-pref'
import { fetchDocBytes } from './doc-bytes'
import { parseDocxOffThread } from './parse-off-thread'
import { PHASED_APPEND } from './editor/streaming-tail-guard'
import { setSpacingControl, spacingControlOf, type SpacingControl } from './editor/cjk-punct-shrink'
import { hfEditorOpen } from './editor/hf-editor'
import { PERM_REGIONS_LOAD } from './editor/perm-regions'
import { SECTION_GUARD_PASS } from './editor/section-edit-guard'
import {
  docParagraphCount,
  docTextLength,
  docTextWeight,
  docWeight,
  openTierFor,
} from './large-document'
import { documentToMarkdown } from './export-markdown'
import { docStyleCss } from './doc-style-css'
import { tableStylesInUse } from './table-style-use'
import { setMathLimits } from './editor/math-defaults'
import {
  hyphenationConfigOf,
  hyphenationDictFor,
  hyphenationLangOf,
  hyphenationStyleDicts,
  loadHyphenation,
  setHyphenation,
  type HyphenationSettings,
} from './editor/hyphenation'
import { forgetKeptIgnoredOnce } from './editor/spell-menu'
import { setMathWrapRules } from './editor/math-wrap'
import { documentTextContext } from './text-layout/document-context'
import { setOpenDocumentText } from './text-layout/open-document'
import { sectionNotePropsOf, setNoteProps } from './note-format'
import { refreshGroupBoxes } from './editor/object-group'
import { hasWaitingPageField, settleFieldResults, type PageSource } from './editor/field-results'
import { forgetEditPlaces } from './editor/word-keys'
import {
  allocateAnchorEpoch,
  anchorEpochOf,
  blocksToPmDoc,
  keepGroupMembersApart,
  pmDocOptions,
  pmDocToSavePlan,
  setAnchorEpoch,
  stampAnchorEpoch,
  type PmNode,
} from './editor/convert'
import {
  ANCHOR_REBASE_META,
  type AnchorCarry,
  BatchTopLevelAttrStep,
  buildRebaseIndexMap,
  buildRebaseTableSignatures,
  droppedProtectedAnchor,
  inferDocEpoch,
  planAnchorRebase,
  type AnchorRebaseTransition,
  type TopLevelAttrPatch,
} from './editor/anchor-rebase'
import { TABLE_TRAILING_SKIP, setLazyMediaHashes } from './editor/extensions'
import { setStaticAsciiResolver } from './editor/protected-render'
import { FORMAT_MARKS, serializeMarks } from './editor/caret-marks'
import { TRACK_IGNORE } from './editor/revisions'
import { HEADING_COLLAPSE_KEEP } from './editor/heading-collapse'
import type { FontConversions } from './editor/font-conversion-history'
import {
  cancelPhasedContent,
  isPhasedContentPending,
  setContentPhased,
  waitForFullContent,
  type PhasedContentHost,
} from './phased-content'
import {
  annotationsFromParsed,
  buildInkImages,
  type InkAnnotation,
  type InkTool,
} from './editor/ink'
import { t, getLang } from './i18n/locale'
import { isBlankDocument, parseHtmlFragment, replaceBlockRange } from './ai/protocol'
import { carryDocSeen } from './ai/tools'
import { loadDesignDefault, type DesignDefault } from './design-default'
import { marginsFitPage } from './components/MarginDialog'
import { isDocDirty, resetCrossDocEditState } from './doc-dirty'
import { defaultParagraphStyleId } from './style-gallery'
import { pruneUnreferencedNumbering } from './numbering-actions'
import { applySectPrRewrites, type SectPrRewrite } from './sectpr-rewrite'
import { createSaveSerializer } from './save-until-persisted'
import { checkMissingFonts, collectDocFonts, collectDocTextFonts } from './font-check'
import { loadBundledStandIns } from './line-metrics'
import { isBundledFont, isFontAvailable, setDocFontTable } from './text-layout/font-rules'
import { fontSubstituteOf } from './font-substitutes'
import { loadSystemFontFamilies, resolveFontAliases } from './system-fonts'
import { adoptEmbeddedFonts } from './embedded-fonts'
import { prefetchFaces } from './font-resolve'
import { defaultEastAsiaFontFor } from './font-list'
import {
  exportCancelRequested,
  exportProgress,
  setExportBackdrop,
  setExportProgress,
} from './export-progress'
import { clearPrintZoom, setPrintZoom } from './print-zoom'
import { documentKeysXml, loadDocumentKeys } from './key-layer'
import { collectPdfInternalLinks } from './pdf-internal-links'
import type { PdfInternalLink } from '../shared/ipc'
import type { SaveAsExportFormat } from '../shared/save-as-format'
import { showToast } from './components/toast-bus'
import { buildStandaloneHtml } from './html-export'
import { canvasColumnMode, readModeColumnFlow } from './pagination-sections'
import { aiPanelInitiallyOpen, shortFileError } from '@genoffice/ui'

/** An export waiting for the pagination preview to mount; resolve settles the caller's exportPdf promise. */
export type PendingPdfExport = {
  outPath?: string
  resolve: (ok: boolean) => void
  /** the export opened the preview itself and closes it once the PDF is written */
  closePreview: boolean
}

/** The App state the file actions need; built fresh per call. */
export interface FileActionContext {
  editor: Editor | null
  doc: DocState | null
  /** clears the comment-undo graveyard on a document swap (optional: tests
   *  build partial contexts) */
  resetCommentUndoStore?: () => void
  /** fires after a save lands on disk, so the version history pane can refresh */
  onDocSaved?: () => void
  dirtyRef: { current: boolean }
  saveInFlightRef: { current: boolean }
  saveIncompleteRef: { current: boolean }
  pendingMixedExportRef: { current: PendingPdfExport | false }
  /** re-arms the deferred-export effect even when the preview is already open */
  bumpPendingExportTick: () => void
  /** the print dialog auto-opened the pagination preview: closing the dialog closes it again */
  printAutoOpenedPreviewRef: { current: boolean }
  setShowPrintDialog: (show: boolean) => void
  setStatus: (status: string) => void
  setRecent: (paths: string[]) => void
  setShowAi: (show: boolean) => void
  setDoc: Dispatch<SetStateAction<DocState | null>>
  setAiPanelKey: Dispatch<SetStateAction<number>>
  setDocCss: (css: string) => void
  /** true while a phased open streams the document tail (editor stays read-only) */
  setDocLoading: (loading: boolean) => void
  /** Read Mode toggle: a very large document opens in it */
  setReadMode: (readMode: boolean) => void
  /** a large document opens with check-as-you-type spelling off */
  setLargeDocSpellOff: (off: boolean) => void
  setShowPagePreview: (show: boolean) => void
  section: SectionSettings | null
  sectionDirty: boolean
  sections: SectionInfo[]
  sectionsDirty: number[]
  trailingStartType: SectionInfo['startType'] | null
  setSection: (value: SectionSettings | null) => void
  setSections: (value: SectionInfo[]) => void
  setSectionDirty: (dirty: boolean) => void
  setSectionsDirty: (value: number[]) => void
  setTrailingStartType: (value: SectionInfo['startType'] | null) => void
  pageColor: string | null
  pageColorDirty: boolean
  setPageColor: (value: string | null) => void
  setPageColorDirty: (dirty: boolean) => void
  /** File > Properties edits waiting for the next save; null when there are none */
  propertyChanges: PropertyChanges | null
  setPropertyChanges: (value: PropertyChanges | null) => void
  header: HeaderFooter | null
  headerDirty: boolean
  footer: HeaderFooter | null
  footerDirty: boolean
  setHeader: (value: HeaderFooter | null) => void
  setHeaderDirty: (dirty: boolean) => void
  setFooter: (value: HeaderFooter | null) => void
  setFooterDirty: (dirty: boolean) => void
  hfVariants: HfVariantsState
  hfVariantsDirty: HfVariantKey[]
  setHfVariants: (value: HfVariantsState) => void
  setHfVariantsDirty: (value: HfVariantKey[]) => void
  sectionHfEdits: Record<string, HeaderFooter>
  setSectionHfEdits: (value: Record<string, HeaderFooter>) => void
  /** laid-out page total, written as the cached NUMPAGES result */
  pageCount?: number
  /**
   * the page layout while it stands for the document as it is; null otherwise (a pass is due,
   * not the page view). `settle` runs a pass that is due first.
   */
  pageSource?: (settle?: boolean) => PageSource | null
  /** Link to Previous switched on per `${sectionIdx}:${kind}` */
  hfLinks: Record<string, true>
  setHfLinks: (value: Record<string, true>) => void
  titlePg: boolean
  titlePgDirty: boolean
  evenOddHf: boolean
  evenOddHfDirty: boolean
  mirrorMargins: boolean
  mirrorMarginsDirty: boolean
  /** Hide Grammar Errors, a setting of the document as in Word */
  hideGrammar: boolean
  hideGrammarDirty: boolean
  /** settings.xml w:autoHyphenation as the user left it */
  autoHyphenation: boolean
  autoHyphenationDirty: boolean
  setTitlePg: (value: boolean) => void
  setTitlePgDirty: (dirty: boolean) => void
  setEvenOddHf: (value: boolean) => void
  setEvenOddHfDirty: (dirty: boolean) => void
  setMirrorMargins: (on: boolean) => void
  setMirrorMarginsDirty: (dirty: boolean) => void
  setHideGrammar: (hidden: boolean) => void
  setHideGrammarDirty: (dirty: boolean) => void
  setAutoHyphenation: (on: boolean) => void
  setAutoHyphenationDirty: (dirty: boolean) => void
  /** the finer hyphenation rules set in this session (only the fields changed); null when untouched */
  hyphenationEdit: Partial<HyphenationSettings> | null
  setHyphenationEdit: (edit: Partial<HyphenationSettings> | null) => void
  /** a Manual… run belongs to the document it started on */
  endManualHyphenation: () => void
  /** settings.xml w:defaultTabStop as set in this session; null when untouched */
  defaultTabStopEdit: number | null
  setDefaultTabStopEdit: (twips: number | null) => void
  /** settings.xml m:mathPr as set in this session; null when untouched */
  mathPrEdit: MathPr | null
  /** footnote / endnote properties set in this session; null when untouched */
  notePropsEdit: { footnote: NoteProps; endnote: NoteProps } | null
  setNotePropsEdit: (edit: null) => void
  setMathPrEdit: (mathPr: MathPr | null) => void
  /** settings.xml w:gutterAtTop as set in this session; null when untouched */
  gutterAtTopEdit: boolean | null
  setGutterAtTopEdit: (atTop: boolean | null) => void
  fontConversions: FontConversions | null
  setFontConversions: (fonts: FontConversions | null) => void
  /** settings.xml w:characterSpacingControl as set in this session; null when untouched */
  spacingControlEdit: SpacingControl | null
  /** settings.xml w:strictFirstAndLastChars as set in this session; null when untouched */
  strictKinsokuEdit: boolean | null
  setStrictKinsokuEdit: (strict: boolean | null) => void
  /** the custom kinsoku lists as set in this session: false = taken away, null = untouched */
  kinsokuCustomEdit: KinsokuCustom | false | null
  setKinsokuCustomEdit: (custom: KinsokuCustom | false | null) => void
  drawingGridEdit: DrawingGrid | null
  setDrawingGridEdit: (grid: DrawingGrid | null) => void
  setSpacingControlEdit: (control: SpacingControl | null) => void
  trackMovesEdit: boolean | null
  setTrackMovesEdit: (on: boolean | null) => void
  pgNumEdit: { fmt?: string; start?: number; chapter?: PageNumberChapter | null } | null
  pgNumDirtySections: number[]
  setPgNumEdit: (value: { fmt?: string; start?: number } | null) => void
  setPgNumDirtySections: (value: number[]) => void
  pendingNumbering: PendingNumbering
  numberingDirty: boolean
  setPendingNumbering: (value: PendingNumbering) => void
  defaultFonts?: DefaultFonts
  setDefaultFonts?: (fonts: DefaultFonts | undefined) => void
  fontSettingsVersionRef?: { current: number }
  settleFontSettings?: () => Promise<FileActionContext>
  styleUpserts: Record<string, StyleUpsert>
  setStyleUpserts: (value: Record<string, StyleUpsert>) => void
  comments: CommentInfo[]
  commentsDirty: boolean
  setComments: (value: CommentInfo[]) => void
  setCommentsDirty: (dirty: boolean) => void
  setShowComments: (show: boolean) => void
  /** Contextual mode: the panel hosts threads the margin cannot (unanchored comments) */
  setCommentPanelOpen: (open: boolean) => void
  setCommentPopup: (id: string | null) => void
  setCommentComposing: (composing: boolean) => void
  watermark: string | null
  watermarkDirty: boolean
  setWatermark: (value: string | null) => void
  setWatermarkDirty: (dirty: boolean) => void
  /** face/color/layout of an AI-set watermark (null = Word's default look); text lives in `watermark` */
  watermarkStyle: Omit<WatermarkSpec, 'text'> | null
  setWatermarkStyle: (value: Omit<WatermarkSpec, 'text'> | null) => void
  /** pending picture watermark (AI-set); replaces any text watermark on save */
  watermarkPicture: PictureWatermarkSpec | null
  setWatermarkPicture: (value: PictureWatermarkSpec | null) => void
  inkAnnotations: InkAnnotation[]
  inksDirty: boolean
  setInkAnnotations: (value: InkAnnotation[]) => void
  setInksDirty: (dirty: boolean) => void
  setInkTool: (tool: InkTool) => void
  footnotes: NoteInfo[]
  endnotes: NoteInfo[]
  notesDirty: boolean
  setFootnotes: (value: NoteInfo[]) => void
  setEndnotes: (value: NoteInfo[]) => void
  setNotesDirty: (dirty: boolean) => void
  sources: SourceInfo[]
  sourcesDirty: boolean
  setSources: (value: SourceInfo[]) => void
  /** the citation style picked or read for the document; null when its sources name none we know */
  citationStyle: CitationStyleId | null
  setCitationStyle: (value: CitationStyleId | null) => void
  setSourcesDirty: (dirty: boolean) => void
  /** the document's own keyboard assignments were changed (Customize Keyboard) */
  docKeysDirty: boolean
  setDocKeysDirty: (dirty: boolean) => void
  zoteroDocumentData: string
  zoteroDocumentDataDirty: boolean
  setZoteroDocumentData: (value: string) => void
  setZoteroDocumentDataDirty: (dirty: boolean) => void
  themeFonts: ThemeFonts | null
  themeFontsDirty: boolean
  themeColors: ThemeColors | null
  themeColorsDirty: boolean
  /** the theme name and format scheme of a whole-theme pick the save has not written yet */
  themeFormat?: ThemeFormat | null
  setThemeFormat?: (value: ThemeFormat | null) => void
  /** the file's blocks as the page shows them: read under a picked theme once the page was repainted for it */
  shownBlocks?: () => Block[] | null
  setThemeFonts: (value: ThemeFonts | null) => void
  setThemeFontsDirty: (dirty: boolean) => void
  setThemeColors: (value: ThemeColors | null) => void
  setThemeColorsDirty: (dirty: boolean) => void
  trackChanges: boolean
  setTrackChanges: (on: boolean) => void
  trackRevisionsDirty: boolean
  setTrackRevisionsDirty: (dirty: boolean) => void
  protection: DocProtection | null
  protectionDirty: boolean
  setProtection: (value: DocProtection | null) => void
  setProtectionDirty: (dirty: boolean) => void
  writeProtection: WriteProtection | null
  writeProtectionDirty: boolean
  setWriteProtection: (value: WriteProtection | null) => void
  setWriteProtectionDirty: (dirty: boolean) => void
  removePersonalInfo: boolean
  removePersonalInfoDirty: boolean
  setRemovePersonalInfo: (value: boolean) => void
  setRemovePersonalInfoDirty: (dirty: boolean) => void
  /** document (re)loaded: App resets the modify-password session state and prompts when one is set */
  onWriteProtectionLoaded: (wp: WriteProtection | null) => void
  /** password-protected docx: open the password prompt (decrypt-retry loop lives in App) */
  promptDocxPassword: (info: { path: string; name: string; template?: boolean }) => void
}

/**
 * Comments with no anchor anywhere in the body (no marked run, no range
 * markers, no reference in any block's XML) have neither a click target nor a
 * margin bubble; open the panel so they are visible at all.
 */
export function hasUnanchoredComments(comments: CommentInfo[], blocks: Block[]): boolean {
  if (comments.length === 0) return false
  const anchored = new Set<string>()
  for (const b of blocks) {
    for (const id of [...(b.commentStarts ?? []), ...(b.commentEnds ?? [])]) anchored.add(id)
    for (const r of b.runs ?? []) for (const id of r.commentIds ?? []) anchored.add(id)
    for (const row of b.table?.rows ?? [])
      for (const cell of row)
        for (const p of cell.richParas ?? []) {
          for (const id of [...(p.commentStarts ?? []), ...(p.commentEnds ?? [])]) anchored.add(id)
          for (const r of p.runs) for (const id of r.commentIds ?? []) anchored.add(id)
        }
    // bare w:commentReference on a text-less run never becomes a mark, but the
    // margin bubble overlay anchors it to the block (margin-annotations.ts)
    if (b.originalXml) {
      for (const m of b.originalXml.matchAll(
        /<w:comment(?:Reference|RangeStart)\b[^>]*w:id="([^"]+)"/g,
      ))
        anchored.add(m[1])
    }
  }
  return comments.some(
    (c) => !c.done && !anchored.has(c.id) && !(c.parentId && anchored.has(c.parentId)),
  )
}

function inferPmEpoch(doc: PmNode): number | null {
  for (const node of doc.content ?? []) {
    const ep = node.attrs?.docxEpoch
    if (typeof ep === 'number') return ep
  }
  return null
}

/** Where each block went in a save that rewrites the document, when the saved file reads
 *  block for block as the document it was saved from; nothing otherwise. */
function rewriteCarry(
  live: ProseMirrorNode,
  saved: ProseMirrorNode,
  fromEpoch: number | null,
): AnchorCarry | undefined {
  if (live.childCount !== saved.childCount) return undefined
  for (let i = 0; i < live.childCount; i++) {
    if (live.child(i).type !== saved.child(i).type) return undefined
  }
  return { fromEpoch, indexMap: buildRebaseIndexMap(live, saved, fromEpoch) }
}

/** The document as the saved file reads, in place of the one it was saved from: not a user edit. */
export function showSavedDocument(editor: Editor, saved: PmNode, carry?: AnchorCarry): void {
  editor
    .chain()
    .setMeta(ANCHOR_REBASE_META, { kind: 'reset', epoch: inferPmEpoch(saved), carry })
    .setMeta(TRACK_IGNORE, true)
    .setMeta(HEADING_COLLAPSE_KEEP, true)
    .setMeta(PERM_REGIONS_LOAD, true)
    .setMeta(SECTION_GUARD_PASS, true)
    .setContent(saved as never)
    .run()
}

/**
 * Drop the undo stack: undo across an open/reload boundary or after deleting a
 * non-regenerable protected block would resurrect the wrong document or a
 * hollow anchor. Normal saves protect history via `docxEpoch` + in-place rebase.
 */
function resetEditorHistory(
  editor: Editor,
  epoch: number | null = inferDocEpoch(editor.state.doc),
  carry?: AnchorCarry,
): void {
  forgetEditPlaces(editor)
  const plugin = editor.state.plugins.find((p) =>
    String((p as unknown as { key: string }).key).startsWith('history$'),
  )
  if (plugin) {
    editor.unregisterPlugin('history')
    editor.registerPlugin(history((plugin.spec as { config?: object }).config))
  }
  editor.view.dispatch(
    editor.state.tr
      .setMeta('addToHistory', false)
      .setMeta(ANCHOR_REBASE_META, { kind: 'reset', epoch, carry }),
  )
}

function applyAnchorRebase(
  editor: Editor,
  patches: readonly TopLevelAttrPatch[],
  transition: AnchorRebaseTransition,
): void {
  const tr = editor.state.tr
    .setMeta('addToHistory', false)
    .setMeta(ANCHOR_REBASE_META, { kind: 'transition', ...transition })
    .setMeta(TRACK_IGNORE, true)
    .setMeta(HEADING_COLLAPSE_KEEP, true)
    .setMeta(PERM_REGIONS_LOAD, true)
    .setMeta(SECTION_GUARD_PASS, true)
  if (patches.length > 0) {
    tr.step(new BatchTopLevelAttrStep(patches))
    // Step sets docChanged, which would otherwise clear storedMarks (genoffice#2004).
    if (editor.state.storedMarks !== null) {
      tr.setStoredMarks(editor.state.storedMarks)
    }
  }
  editor.view.dispatch(tr)
}

/**
 * The formatting marks that would apply to text typed at the caret right now:
 * the selection's storedMarks when set, else the marks before it. Tiptap's
 * setMark() stores its result here on a collapsed cursor, which is how the
 * ribbon's font and size keep applying to the next keystroke.
 *
 * Snapshot as a serializeMarks() string rather than live Mark instances: a
 * save's setContent() swaps the document out from under them. FORMAT_MARKS
 * keeps annotation marks (comments, links, revisions) out — restoring those
 * would extend a comment or a revision onto text the user never marked.
 *
 * CaretMarksMemory (caret-marks.ts) already re-materializes marks on an EMPTY
 * block, stamped into the block's attrs. It deliberately skips a block that has
 * content, so a font picked mid-paragraph had no memory to fall back on.
 */
function caretMarksSnapshot(editor: Editor): string | null {
  const { state } = editor
  const { $from } = state.selection
  // an explicit empty list is "user cleared the formatting" and must survive
  // as such, or the caret inherits the surrounding text again after the rewrite
  if (state.storedMarks) return serializeMarks(state.storedMarks) ?? '[]'
  return serializeMarks($from.marks())
}

/**
 * Put the caret's formatting back after the document was rewritten.
 *
 * Returns false when there was nothing to restore, or when the snapshot does
 * not parse (a schema change between the snapshot and the restore) — the
 * caret is then left exactly as setContent left it rather than half-formatted.
 */
export function restoreMarksAfterDocRewrite(editor: Editor, snapshot: string | null): boolean {
  if (!snapshot) return false
  let entries: Array<{ type: string; attrs: Record<string, unknown> }>
  try {
    entries = JSON.parse(snapshot) as typeof entries
  } catch {
    return false
  }
  const marks = entries.flatMap((entry) => {
    const type = editor.schema.marks[entry.type]
    return type && FORMAT_MARKS.has(entry.type) ? [type.create(entry.attrs)] : []
  })
  if (marks.length === 0 && entries.length > 0) return false
  editor.view.dispatch(editor.state.tr.setStoredMarks(marks))
  return true
}

/** the document's break points are in place before its first layout */
async function loadDocHyphenation(parsed: ParsedDocFull): Promise<void> {
  if (!parsed.autoHyphenation) return
  const dicts = new Set([
    hyphenationDictFor(hyphenationLangOf(parsed)),
    ...hyphenationStyleDicts(parsed).values(),
  ])
  await Promise.all([...dicts].map((dict) => (dict ? loadHyphenation(dict) : null)))
}

/** doc-level layout inputs living outside CSS: default tab grid + hyphenation lang */
function applyDocLayoutSettings(editor: Editor, parsed: ParsedDocFull): void {
  const sections = readSections(parsed)
  setNoteProps(
    sectionNotePropsOf(
      parsed.settingsNoteProps,
      sections.map((s) => s.settings),
    ),
    sections,
  )
  editor.storage.tabStops.defaultTabStopTwips = parsed.defaultTabStopTwips ?? null
  setMathLimits(parsed.mathPr)
  setMathWrapRules(parsed.mathPr)
  editor.storage.listNumbering.defaultTabTwips = parsed.defaultTabStopTwips ?? 720
  editor.storage.listNumbering.indentNotTabStop = parsed.indentNotNumberingTabStop === true
  // Word 2013+ justified lines pull words up by shrinking spaces; legacy
  // compatibility modes (and new blank docs) never do
  editor.storage.justifyShrink.enabled = (parsed.compatibilityMode ?? 0) >= 15
  // Word stretches a justified line that ends in a line break (w:br / w:cr)
  // unless the document opts out with doNotExpandShiftReturn
  editor.storage.justifyShrink.expandBreakLines = parsed.doNotExpandShiftReturn !== true
  setSpacingControl(editor.storage.cjkPunctShrink, spacingControlOf(parsed))
  editor.storage.cjkPunctShrink.strictKinsoku = parsed.strictFirstAndLastChars === true
  editor.storage.cjkPunctShrink.kinsokuCustom = parsed.kinsokuCustom ?? null
  editor.storage.cjkPunctShrink.legacyLayout = (parsed.compatibilityMode ?? 0) < 15
  editor.storage.cjkPunctShrink.docEastAsiaLang = parsed.docDefaults?.eastAsiaLang ?? null
  setOpenDocumentText(documentTextContext(parsed))
  setStaticAsciiResolver(() => editor.storage.listNumbering)
  // Chromium only hyphenates under an explicit lang (the app shell is zh-CN);
  // scoped to autoHyphenation docs so CJK font fallback is untouched elsewhere
  const lang = parsed.autoHyphenation ? hyphenationLangOf(parsed) : undefined
  if (lang) editor.view.dom.setAttribute('lang', lang)
  else editor.view.dom.removeAttribute('lang')
  setHyphenation(editor, hyphenationConfigOf(parsed, parsed.autoHyphenation === true))
  forgetKeptIgnoredOnce()
}

/**
 * 'ok' loaded; 'canceled' dialog dismissed / no editor; 'password' the password
 * prompt took over (App resumes via loadFile once decrypted); 'failed' parse or
 * load error — the boot path falls back to a blank document instead of leaving
 * the tab on "Opening…" forever.
 */
export type LoadFileOutcome = 'ok' | 'canceled' | 'password' | 'failed' | 'superseded'

/** appends a streamed tail chunk at the document end, outside undo history and the AI freshness baseline */
export function appendStreamedNodes(editor: Editor, nodes: PmNode[]): void {
  const before = editor.state.doc
  const tr = editor.state.tr.insert(
    before.content.size,
    nodes.map((n) => editor.schema.nodeFromJSON(n)),
  )
  tr.setMeta('addToHistory', false)
  tr.setMeta(PHASED_APPEND, true)
  // forced Track Changes must not record the streamed tail as insertions
  tr.setMeta(TRACK_IGNORE, true)
  tr.setMeta(TABLE_TRAILING_SKIP, true)
  editor.view.dispatch(tr)
  carryDocSeen(editor, before)
}

/** binds the phased content streamer to the editor and App state behind ctx */
function phasedHostFor(ctx: FileActionContext): PhasedContentHost {
  return {
    // the remount after a refused chunk replaces the whole document: it must
    // pass the streaming tail guard like the appends do, and like them it is
    // not an edit to undo
    setContent: (doc) =>
      ctx.editor
        ?.chain()
        .setMeta('addToHistory', false)
        .setMeta(ANCHOR_REBASE_META, { kind: 'reset', epoch: null })
        .setMeta(TRACK_IGNORE, true)
        .setMeta(TABLE_TRAILING_SKIP, true)
        .setMeta(PHASED_APPEND, true)
        .setMeta(PERM_REGIONS_LOAD, true)
        .setContent(doc as never)
        .run(),
    appendNodes: (nodes) => {
      if (ctx.editor) appendStreamedNodes(ctx.editor, nodes)
    },
    isDestroyed: () => !ctx.editor || ctx.editor.isDestroyed,
    resetHistory: () => {
      if (ctx.editor) resetEditorHistory(ctx.editor)
    },
    setLoading: ctx.setDocLoading,
    getDirty: () => ctx.dirtyRef.current,
    setDirty: (dirty) => {
      ctx.dirtyRef.current = dirty
    },
  }
}

/** The first position is a picture or another whole-block object when the
 *  document starts with one: a caret goes before it, as in Word, so that the
 *  first key typed does not replace or delete the object. */
function placeCaretAtStart(editor: Editor): void {
  const { doc, tr } = editor.state
  const start = Selection.atStart(doc)
  let caret: Selection | null = start
  if (start instanceof NodeSelection) {
    const $pos = doc.resolve(start.from)
    // `valid` is on the class but left out of its published types
    const { valid } = GapCursor as unknown as { valid($pos: ResolvedPos): boolean }
    caret = valid($pos) ? new GapCursor($pos) : Selection.findFrom($pos, 1, true)
  }
  if (caret) editor.view.dispatch(tr.setSelection(caret).setMeta('addToHistory', false))
}

/** Word parity: a freshly opened or created document starts with the caret at
 *  its beginning — typing must work without a click into the page.
 *  Skipped when something else in this webContents already holds keyboard
 *  focus (e.g. the user clicked into the AI composer while the file parsed). */
function focusDocumentStart(editor: Editor): void {
  const startedAt = performance.now()
  const attempt = (): void => {
    if (editor.isDestroyed) return
    const active = document.activeElement
    if (active && active !== document.body) return
    const dom = editor.view.dom as HTMLElement
    // behind the opening screen the editor is display:none and DOM focus
    // silently drops — wait for it to be laid out, then focus once
    if (dom.isConnected && dom.offsetParent !== null) {
      placeCaretAtStart(editor)
      editor.commands.focus(null, { scrollIntoView: false })
      if (document.activeElement !== document.body) return
    }
    if (performance.now() - startedAt < 10_000) requestAnimationFrame(attempt)
  }
  attempt()
}

/** bumped when a document replacement starts; a slower one still parsing must not land */
let openGeneration = 0

/**
 * The declared fonts this browser cannot resolve: the installed face behind
 * them may be known under another spelling (a CJK font declared by its
 * localized name needs the English one the browser takes). The main process
 * reads the name tables of the installed faces, so the answer needs no user
 * activation; it lands over IPC and never blocks the open (genoffice#2449).
 */
function requestFontAliases(declared: readonly string[]): void {
  void resolveFontAliases(declared.filter((name) => !isBundledFont(name) && !isFontAvailable(name)))
}

export async function loadFile(
  ctx: FileActionContext,
  result: OpenDocxResult,
): Promise<LoadFileOutcome> {
  if (!result || !ctx.editor) return 'canceled'
  if ('needsPassword' in result) {
    ctx.promptDocxPassword({ path: result.path, name: result.name, template: result.template })
    return 'password'
  }
  const generation = ++openGeneration
  try {
    const fetched = await fetchDocBytes(result.dataUrl)
    // what is made from a template is a document: it saves as a .docx, declared as one
    const bytes = result.template ? await templateAsDocx(fetched) : fetched
    const macrosLeft = result.template === true && /\.dotm$/i.test(result.name)
    // a 0-byte .docx (touch, failed download) is not a corrupt archive but an
    // empty document: open the blank template under the file's own path
    const parsed = await parseDocxOffThread(
      bytes.byteLength === 0 ? await blankDocxBytes() : bytes,
      { owned: true },
    )
    if (generation !== openGeneration) return 'superseded'
    const tier = openTierFor(docWeight(parsed.blocks), docTextWeight(parsed.blocks))
    if (tier === 'refuse') {
      const msg = t('appDocTooLargeBlocks', {
        name: result.name,
        blocks: docParagraphCount(parsed.blocks),
        chars: docTextLength(parsed.blocks),
      })
      ctx.setStatus(msg)
      showToast(msg, 'error')
      // like a parse failure: a tab with no document falls back to a blank one
      return 'failed'
    }
    setLazyMediaHashes(parsed.extras.lazyMediaHashes)
    // before setContent: blockAttrs/marks bake fontTable-driven factors and chains into the DOM
    const adopted = await adoptEmbeddedFonts(parsed.embeddedFonts)
    if (!adopted || generation !== openGeneration) return 'superseded'
    setDocFontTable(parsed.fontTable)
    // the font picker's family list needs the Local Font Access query, which
    // wants transient user activation: an open often has none (window boot, a
    // native open dialog, an AI-created document), so it never blocks the
    // open and a rejected query is not cached (genoffice#2449)
    void loadSystemFontFamilies()
    // the localized-name aliases come from the main process, which reads the
    // installed faces' name tables: no user activation needed, and the answer
    // lands over IPC (the document re-styles when it does)
    const declaredFonts = collectDocFonts(parsed)
    requestFontAliases(declaredFonts)
    await prefetchFaces(declaredFonts)
    await loadBundledStandIns(declaredFonts)
    await loadDocHyphenation(parsed)
    if (generation !== openGeneration) return 'superseded'
    ctx.editor.storage.listNumbering.styles = parsed.styles
    ctx.editor.storage.listNumbering.docDefaults = parsed.docDefaults
    ctx.editor.storage.listNumbering.defs = parsed.numbering
    applyDocLayoutSettings(ctx.editor, parsed)
    setContentPhased(
      phasedHostFor(ctx),
      blocksToPmDoc(parsed.blocks, readSections(parsed), pmDocOptions(parsed)),
    )
    resetEditorHistory(ctx.editor, anchorEpochOf(parsed.blocks))
    if (tier !== 'readOnly') focusDocumentStart(ctx.editor)
    noteDocumentSwapped()
    ctx.setDoc({
      parsed,
      filePath: result.template ? null : result.path,
      fileName: result.template ? t('appUntitledDocx') : result.name,
      hash: result.hash,
      encrypted: result.encrypted,
    })
    // this tab's document was replaced: a password parked for the previous
    // unsaved draft is stale and must not encrypt this document's saves.
    // Done here, not in the main process's loadDocx — Review > Compare also
    // opens files without replacing the current document.
    discardStalePasswordIntents()
    ctx.setAiPanelKey((k) => k + 1)
    ctx.setDocCss(docStyleCss(parsed, { tableStyles: tableStylesInUse(parsed) }))
    ctx.setSection(readSectionSettings(parsed))
    ctx.setSections(readSections(parsed))
    ctx.setSectionDirty(false)
    ctx.setPageColor(readPageColor(parsed))
    ctx.setPageColorDirty(false)
    ctx.setPropertyChanges(null)
    ctx.setHeader(
      parsed.headerText || parsed.headerHasPageNumber || parsed.headerParas?.length
        ? {
            text: parsed.headerText ?? '',
            pageNumber: parsed.headerHasPageNumber,
            paras: parsed.headerParas ?? undefined,
          }
        : null,
    )
    ctx.setHeaderDirty(false)
    ctx.setFooter(
      parsed.footerText || parsed.footerHasPageNumber || parsed.footerParas?.length
        ? {
            text: parsed.footerText ?? '',
            pageNumber: parsed.footerHasPageNumber,
            paras: parsed.footerParas ?? undefined,
          }
        : null,
    )
    ctx.setFooterDirty(false)
    ctx.setHfVariants(hfVariantsFromParsed(parsed))
    ctx.setHfVariantsDirty([])
    resetCrossDocEditState(ctx)
    ctx.setTitlePg(parsed.titlePg ?? false)
    ctx.setTitlePgDirty(false)
    ctx.setEvenOddHf(parsed.evenAndOddHeaders ?? false)
    ctx.setEvenOddHfDirty(false)
    ctx.setMirrorMargins(parsed.mirrorMargins ?? false)
    ctx.setMirrorMarginsDirty(false)
    // a document that does not say keeps what this machine was last left at
    ctx.setHideGrammar(parsed.hideGrammaticalErrors || grammarHidden())
    ctx.setHideGrammarDirty(false)
    ctx.setAutoHyphenation(parsed.autoHyphenation ?? false)
    ctx.setAutoHyphenationDirty(false)
    ctx.setHyphenationEdit(null)
    ctx.endManualHyphenation()
    ctx.setDefaultTabStopEdit(null)
    ctx.setMathPrEdit(null)
    ctx.setNotePropsEdit(null)
    ctx.setGutterAtTopEdit(null)
    ctx.setFontConversions(null)
    ctx.setSpacingControlEdit(null)
    ctx.setTrackMovesEdit(null)
    ctx.setStrictKinsokuEdit(null)
    ctx.setKinsokuCustomEdit(null)
    ctx.setDrawingGridEdit(null)
    ctx.setShowComments(true)
    ctx.setCommentPanelOpen(hasUnanchoredComments(parsed.comments, parsed.blocks))
    ctx.setCommentPopup(null)
    ctx.setReadMode(tier === 'readOnly')
    ctx.setLargeDocSpellOff(tier !== 'normal')
    ctx.setComments(parsed.comments)
    ctx.setCommentsDirty(false)
    ctx.setWatermark(parsed.watermarkText ?? null)
    ctx.setWatermarkDirty(false)
    ctx.setWatermarkStyle(null)
    ctx.setWatermarkPicture(null)
    ctx.setInkAnnotations(annotationsFromParsed(parsed.inks))
    ctx.setInksDirty(false)
    ctx.setInkTool('select')
    ctx.setFootnotes(parsed.footnotes)
    ctx.setEndnotes(parsed.endnotes)
    ctx.setNotesDirty(false)
    ctx.setSources(parsed.sources)
    ctx.setCitationStyle(parsed.citationStyle ?? null)
    ctx.setSourcesDirty(false)
    loadDocumentKeys(parsed.keyCustomizations)
    ctx.setDocKeysDirty(false)
    ctx.setZoteroDocumentData(parsed.zoteroDocumentData)
    ctx.setZoteroDocumentDataDirty(false)
    ctx.setThemeFonts(parsed.themeFonts ?? null)
    ctx.setThemeFontsDirty(false)
    ctx.setThemeColors(parsed.themeColors ?? null)
    ctx.setThemeColorsDirty(false)
    ctx.setThemeFormat?.(null)
    ctx.setCommentComposing(false)
    ctx.setTrackChanges(parsed.trackRevisions ?? false)
    ctx.setTrackRevisionsDirty(false)
    ctx.setProtection(parsed.protection)
    ctx.setProtectionDirty(false)
    ctx.setWriteProtection(parsed.writeProtection)
    ctx.setWriteProtectionDirty(false)
    ctx.setRemovePersonalInfo(parsed.removePersonalInfo)
    ctx.setRemovePersonalInfoDirty(false)
    ctx.onWriteProtectionLoaded(parsed.writeProtection)
    // Recovery content still only exists in the autosave copy. Keep it dirty
    // until an explicit/automatic save lands it on the original path.
    ctx.dirtyRef.current = openedFileStartsDirty(result)
    const missing = checkMissingFonts(collectDocTextFonts(parsed), fontSubstituteOf)
    // one status line per open: the Read Mode explanation outranks the rest
    if (tier === 'readOnly') {
      ctx.setStatus(t('appDocLargeReadOnly', { blocks: docParagraphCount(parsed.blocks) }))
    } else if (tier === 'lite') {
      ctx.setStatus(t('appDocLargeSpellOff', { blocks: docParagraphCount(parsed.blocks) }))
    } else if (macrosLeft) {
      ctx.setStatus(t('appTemplateMacrosDropped'))
    } else if (missing.length > 0) {
      const names = missing
        .slice(0, 3)
        .map((m) => (m.substitute ? `${m.name} → ${m.substitute}` : m.name))
        .join(', ')
      ctx.setStatus(t('appFontsMissing', { names: missing.length > 3 ? `${names}…` : names }))
    } else {
      ctx.setStatus(t('appOpenedFile', { name: result.name }))
    }
    void window.desktop.getRecentFiles().then(ctx.setRecent)
    return 'ok'
  } catch (err) {
    if (generation !== openGeneration) return 'superseded'
    // visible failure: the status-bar line alone is easy to miss under the start screen
    console.error('[docs] open failed', err)
    const detail = shortFileError(err)
    ctx.setStatus(t('appOpenFailed', { error: detail }))
    showToast(t('appOpenFailed', { error: detail }), 'error')
    return 'failed'
  }
}

async function systemLocale(): Promise<string> {
  try {
    return (await window.desktop.getSystemLocale?.()) || navigator.language
  } catch {
    return navigator.language
  }
}

async function blankDocxBytes(): Promise<Uint8Array> {
  const blank = await buildBlankDocx({
    eastAsiaFont: defaultEastAsiaFontFor(getLang()),
    // as a blank Word document: without a language Word hyphenates none of the text
    lang: 'en-US',
    paperSize: paperSizeForLocale(await systemLocale()),
    wordDefaults: true,
  })
  return withDesignDefault(blank, loadDesignDefault())
}

/**
 * Design > Set as Default: the blank document with the kept look written into
 * it, so a new document starts with that look and with nothing to save.
 */
export async function withDesignDefault(
  blank: Uint8Array,
  look: DesignDefault | null,
): Promise<Uint8Array> {
  if (
    !look?.fonts &&
    !look?.colors &&
    !look?.spacing &&
    !look?.page &&
    !look?.font &&
    !look?.paragraph &&
    !look?.styles &&
    !look?.drawingGrid
  )
    return blank
  const parsed = await parseDocx(blank)
  const { page } = look
  // margins kept on another paper size may not leave room for text on this one
  const section = page && { ...readSectionSettings(parsed), ...page.section }
  const fits =
    !!section &&
    marginsFitPage(
      {
        top: section.marginTop,
        right: section.marginRight,
        bottom: section.marginBottom,
        left: section.marginLeft,
      },
      section.pageWidth,
      section.pageHeight,
    )
  const styleId = defaultParagraphStyleId(parsed.styles) ?? 'Normal'
  const untouched = parsed.blocks.flatMap((block) =>
    block.hidden || block.docxIndex === null
      ? []
      : [{ kind: 'original' as const, docxIndex: block.docxIndex }],
  )
  // the Paragraph dialog's default is the later, more specific choice: it lies over the look's spacing
  const pPr =
    look.spacing || look.paragraph
      ? {
          ...(look.spacing
            ? {
                spaceBeforeTwips: look.spacing.beforeTwips ?? 0,
                spaceAfterTwips: look.spacing.afterTwips,
                lineSpacing: look.spacing.line,
              }
            : {}),
          ...look.paragraph,
        }
      : undefined
  // the kept style set goes in first: the kept spacing and font are said on top of it
  const setUpserts = look.styles
    ? customStyleSetUpserts(look.styles, await readDocxStylesXml(blank))
    : []
  return saveDocx(parsed, untouched, {
    themeFonts: look.fonts,
    themeColors: look.colors,
    themeFormat: look.format,
    drawingGrid: look.drawingGrid,
    ...(page && section && fits
      ? {
          section,
          mirrorMargins: page.mirror || undefined,
          titlePg: page.titlePg || undefined,
          evenAndOddHeaders: page.evenOdd || undefined,
          gutterAtTop: page.section.gutterAtTop || undefined,
        }
      : {}),
    styleUpserts:
      pPr || look.font || setUpserts.length > 0
        ? [
            ...setUpserts,
            ...(pPr || look.font
              ? [
                  {
                    styleId,
                    ...(parsed.styles.has(styleId) ? {} : { builtIn: true }),
                    ...(pPr ? { pPr } : {}),
                    ...(look.font
                      ? {
                          rPr: {
                            ...(look.font.latin ? { font: look.font.latin } : {}),
                            ...(look.font.eastAsia ? { eastAsiaFont: look.font.eastAsia } : {}),
                            ...(look.font.sizeHalfPoints
                              ? { sizeHalfPoints: look.font.sizeHalfPoints }
                              : {}),
                            ...(look.font.bold ? { bold: true } : {}),
                            ...(look.font.italic ? { italic: true } : {}),
                            ...(look.font.color ? { color: look.font.color } : {}),
                          },
                        }
                      : {}),
                  },
                ]
              : []),
          ]
        : undefined,
  })
}

/** new document from the built-in blank template (AI can then generate into it) */
export async function newFile(ctx: FileActionContext): Promise<boolean | undefined> {
  if (!ctx.editor) return
  const generation = ++openGeneration
  try {
    const bytes = await blankDocxBytes()
    const parsed = await parseDocx(bytes)
    if (generation !== openGeneration) return
    setLazyMediaHashes([])
    const adopted = await adoptEmbeddedFonts(parsed.embeddedFonts)
    if (!adopted || generation !== openGeneration) return
    setDocFontTable(parsed.fontTable)
    // the font picker's family list needs the Local Font Access query, which
    // wants transient user activation: an open often has none (window boot, a
    // native open dialog, an AI-created document), so it never blocks the
    // open and a rejected query is not cached (genoffice#2449)
    void loadSystemFontFamilies()
    // the localized-name aliases come from the main process, which reads the
    // installed faces' name tables: no user activation needed, and the answer
    // lands over IPC (the document re-styles when it does)
    const declaredFonts = collectDocFonts(parsed)
    requestFontAliases(declaredFonts)
    await prefetchFaces(declaredFonts)
    await loadBundledStandIns(declaredFonts)
    await loadDocHyphenation(parsed)
    if (generation !== openGeneration) return
    ctx.editor.storage.listNumbering.styles = parsed.styles
    ctx.editor.storage.listNumbering.docDefaults = parsed.docDefaults
    ctx.editor.storage.listNumbering.defs = parsed.numbering
    applyDocLayoutSettings(ctx.editor, parsed)
    // a tail still streaming for the previous document must never land in this one
    cancelPhasedContent()
    ctx.editor
      .chain()
      .setMeta(ANCHOR_REBASE_META, { kind: 'reset', epoch: null })
      .setMeta(PERM_REGIONS_LOAD, true)
      .setMeta(SECTION_GUARD_PASS, true)
      .setContent(blocksToPmDoc(parsed.blocks, readSections(parsed), pmDocOptions(parsed)) as never)
      .run()
    resetEditorHistory(ctx.editor, anchorEpochOf(parsed.blocks))
    focusDocumentStart(ctx.editor)
    noteDocumentSwapped()
    ctx.setDoc({ parsed, filePath: null, fileName: t('appUntitledDocx'), hash: '', isBlank: true })
    // a very large document opened in Read Mode must not leave it on for the new one
    ctx.setReadMode(false)
    ctx.setLargeDocSpellOff(false)
    // a fresh blank draft starts unencrypted: drop any pending password left by
    // the previous draft (its DocState, including the encrypted flag, is gone)
    discardStalePasswordIntents()
    ctx.setAiPanelKey((k) => k + 1)
    ctx.setDocCss(docStyleCss(parsed, { tableStyles: tableStylesInUse(parsed) }))
    ctx.setSection(readSectionSettings(parsed))
    ctx.setSections(readSections(parsed))
    ctx.setSectionDirty(false)
    ctx.setPageColor(readPageColor(parsed))
    ctx.setPageColorDirty(false)
    ctx.setPropertyChanges(null)
    ctx.setHeader(null)
    ctx.setHeaderDirty(false)
    ctx.setFooter(null)
    ctx.setFooterDirty(false)
    ctx.setHfVariants(hfVariantsFromParsed(parsed))
    ctx.setHfVariantsDirty([])
    resetCrossDocEditState(ctx)
    ctx.setShowComments(true)
    ctx.setCommentPanelOpen(false)
    ctx.setCommentPopup(null)
    ctx.setComments([])
    ctx.setCommentsDirty(false)
    ctx.setWatermark(null)
    ctx.setWatermarkDirty(false)
    ctx.setWatermarkPicture(null)
    ctx.setInkAnnotations([])
    ctx.setInksDirty(false)
    ctx.setInkTool('select')
    ctx.setFootnotes(parsed.footnotes)
    ctx.setEndnotes(parsed.endnotes)
    ctx.setNotesDirty(false)
    ctx.setSources([])
    ctx.setCitationStyle(null)
    ctx.setSourcesDirty(false)
    loadDocumentKeys(parsed.keyCustomizations)
    ctx.setDocKeysDirty(false)
    ctx.setZoteroDocumentData(parsed.zoteroDocumentData)
    ctx.setZoteroDocumentDataDirty(false)
    ctx.setThemeFonts(parsed.themeFonts ?? null)
    ctx.setThemeFontsDirty(false)
    ctx.setThemeColors(parsed.themeColors ?? null)
    ctx.setThemeColorsDirty(false)
    ctx.setThemeFormat?.(null)
    ctx.setCommentComposing(false)
    ctx.setTrackChanges(false)
    ctx.setTrackRevisionsDirty(false)
    ctx.setHideGrammar(parsed.hideGrammaticalErrors || grammarHidden())
    ctx.setHideGrammarDirty(false)
    ctx.setAutoHyphenation(parsed.autoHyphenation ?? false)
    ctx.setAutoHyphenationDirty(false)
    ctx.setHyphenationEdit(null)
    ctx.endManualHyphenation()
    ctx.setDefaultTabStopEdit(null)
    ctx.setMathPrEdit(null)
    ctx.setNotePropsEdit(null)
    ctx.setGutterAtTopEdit(null)
    ctx.setFontConversions(null)
    ctx.setSpacingControlEdit(null)
    ctx.setTrackMovesEdit(null)
    ctx.setStrictKinsokuEdit(null)
    ctx.setKinsokuCustomEdit(null)
    ctx.setDrawingGridEdit(null)
    ctx.setProtection(null)
    ctx.setProtectionDirty(false)
    ctx.setWriteProtection(null)
    ctx.setWriteProtectionDirty(false)
    ctx.setRemovePersonalInfo(false)
    ctx.setRemovePersonalInfoDirty(false)
    ctx.onWriteProtectionLoaded(null)
    ctx.dirtyRef.current = false
    // same rule as the first render, so the "open in new documents" setting holds for Cmd+N too
    ctx.setShowAi(aiPanelInitiallyOpen('aidocs.showAi'))
    ctx.setStatus(t('appNewDocCreated'))
    return true
  } catch (err) {
    if (generation !== openGeneration) return
    console.error('[docs] create failed', err)
    ctx.setStatus(t('appNewFailed', { error: shortFileError(err) }))
    return false
  }
}

/** Plain text of a PM node's inline content. */
function pmNodeText(node: PmNode): string {
  if (node.text) return node.text
  return (node.content ?? []).map(pmNodeText).join('')
}

/** Sanitize a heading into a safe filename base: strip illegal path chars, collapse whitespace, cap length; null if invalid. (Mirrors slides' draft naming.) */
export function sanitizeFileBaseName(raw: string): string | null {
  const cleaned = raw
    // eslint-disable-next-line no-control-regex -- stripping control chars is the point here
    .replace(/[\\/:*?"<>|\u0000-\u001f]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    // Strip leading/trailing dots (Windows disallows a trailing dot; a hidden-file prefix is meaningless here)
    .replace(/^\.+|\.+$/g, '')
    .trim()
  if (!cleaned) return null
  // Windows device names stay reserved with an extension (CON.docx is still
  // CON): decline them so the first save keeps the Untitled name instead of
  // proposing a file Windows cannot create (same family as the pdf/shell guards).
  if (/^(con|prn|aux|nul|com[1-9]|lpt[1-9])$/i.test(cleaned)) return null
  return cleaned.length > 40 ? cleaned.slice(0, 40).trim() : cleaned
}

/**
 * Docs' analog of slides' deckName: a still-untitled document takes its file name
 * from the first heading, so the first silent save (and with it the shell tab
 * title) picks up a content-derived name instead of "Untitled.docx".
 */
function deriveAutoFileName(editor: Editor): string | null {
  const body = (editor.getJSON() as PmNode).content ?? []
  for (const node of body) {
    if (node.type !== 'docHeading') continue
    const base = sanitizeFileBaseName(pmNodeText(node))
    if (base) return `${base}.docx`
  }
  return null
}

/** The document's own text, as the model may read it. Never the raw document. */
function modelTextOfDocument(editor: Editor): string {
  // A name is read off the opening of a document; 8k characters is far past
  // anything a stem could name, and bounds the walk on the UI thread.
  return modelTextOf(editor.getJSON() as RedactableNode, { maxChars: 8000 })
}

/**
 * A file name from a bare stem, in the shape the save path expects.
 *
 * The stem is an untrusted string — a model's answer, or nothing at all — so it
 * goes through the same sanitizer as a heading: a name carrying a separator, a
 * control character or a reserved Windows device word would otherwise become a
 * path the save silently refuses, or worse, writes somewhere else.
 */
function docxNameFromStem(stem: string): string | null {
  const base = sanitizeFileBaseName(stem)
  return base ? `${base}.docx` : null
}

/**
 * Ask the model to name this document, on request.
 *
 * The result is the file name offered in the Save As dialog rather than a
 * rename: moving a file that may be open elsewhere, referenced from a note, or
 * synced is not something to do behind the reader's back. The dialog is the
 * confirmation. Returns '' when there is nothing usable, which leaves the
 * dialog on the name the document already has.
 *
 * The text handed over is `modelTextOf`, never the editor's document. A selection
 * the reader hid from the model stays hidden from this call too — the file name
 * is the one thing that reaches them after the model has seen the rest of the
 * document, so a leak here would survive the redaction it was meant to outlive.
 */
export async function suggestedSaveAsName(ctx: FileActionContext): Promise<string> {
  const { editor } = ctx
  if (!editor) return ''
  const stem = await suggestFileName({ content: modelTextOfDocument(editor) })
  // a full file name, extension and all, because this is what the save dialog takes
  return docxNameFromStem(stem) ?? ''
}

/**
 * Serialize the current editor/document state to .docx bytes — the shared
 * serialization half of save(); no dialogs, no state changes. Also used for
 * crash-recovery copies.
 *
 * `pmOverride` serializes a document of the caller's making instead of the
 * live one: the mail merge writes the template with one record's values in it,
 * and the rest of the save (the sections, the headers, the pictures) is the
 * save the document would get anyway. It is made from the live document handed
 * to it here, after the wait for a reload: one made from a snapshot the caller
 * took earlier could carry anchors into a document a save has since replaced.
 * `sectionOverride` is the paper that
 * document prints on (a label sheet, an envelope); it is an argument and not
 * a field of `ctx` because settling the font settings swaps `ctx` for the
 * live one.
 */
export async function buildDocBytes(
  ctx: FileActionContext,
  pmOverride?: (live: PmNode) => PmNode,
  sectionOverride?: SectionSettings,
  opts?: { preservePageFields?: boolean },
): Promise<Uint8Array | null> {
  return (await buildDoc(ctx, pmOverride, sectionOverride, opts))?.bytes ?? null
}

/** the document's bytes, and the font conversions the file holds once these bytes are written */
async function buildDoc(
  ctx: FileActionContext,
  pmOverride?: (live: PmNode) => PmNode,
  sectionOverride?: SectionSettings,
  opts?: { preservePageFields?: boolean },
): Promise<{ bytes: Uint8Array; fontsWritten: WrittenFontConversion[] } | null> {
  const current = await contextAfterReload(ctx)
  if (!current) return null
  ctx = current
  const { doc, editor } = ctx
  if (!doc || !editor) return null
  // the layout as it stands, read before anything is written: a save runs a pass only
  // where a field waits for its page, so that field is not left for Word to update.
  // `preservePageFields` (the versions diff/stats buffer and the recovery copy):
  // those bytes are thrown away once the text is extracted (or only kept as a
  // crash copy), and the HEAD side of the comparison still holds the file's page
  // numbers — refreshing here would turn the Word-to-GenOffice page renumbering
  // into hundreds of "changed" lines that bury the edit the user made. Save and
  // commit keep the refresh. The serialization is dry as well: the group-box
  // refresh and the SEQ renumbering dispatch into the live editor, and a stats
  // poll must never mutate the document it serializes (audit 2026-12-26, F27).
  const dry = opts?.preservePageFields === true
  const pages =
    pmOverride || dry ? null : (ctx.pageSource?.(hasWaitingPageField(editor.state.doc)) ?? null)
  // a group saves its members where they show now
  if (!pmOverride && !dry) {
    refreshGroupBoxes(editor)
    // the fields this editor computes are saved with their result, not left for Word to update
    settleFieldResults(editor, doc.parsed.blocks, pages)
  }
  const live = editor.getJSON() as PmNode
  const pmJson = pmOverride ? pmOverride(live) : live
  const plan = pmDocToSavePlan(
    pmJson,
    ctx.shownBlocks?.() ?? doc.parsed.blocks,
    anchorEpochOf(doc.parsed.blocks),
  )
  // chart data edits patch the chart's own zip part, not the body XML
  const partXml: Record<string, string> = {}
  const partBinary: Record<string, string> = {}
  for (const { partPath, patch, rebuild } of plan.chartPatches) {
    const originalPart = doc.parsed.extras.chartParts[partPath]
    if (originalPart && rebuild) {
      const read = parseChartPartXml(originalPart, partPath)
      const built = read && rebuildChartPart(originalPart, read, rebuild)
      if (!built) throw new Error(`chart part ${partPath} cannot be rebuilt`)
      partXml[partPath] = built.xml
      const wbPath = await findChartWorkbookPath(doc.parsed.internal.originalBytes, partPath)
      if (wbPath) {
        const { kind, categories, series } = built.chart
        partBinary[wbPath] = await buildChartWorkbookXlsxBase64(
          categories,
          series,
          kind === 'scatter' ? scatterXValues(categories) : undefined,
        )
      }
    } else if (originalPart) {
      const patchedXml = patchChartPartXml(originalPart, patch)
      partXml[partPath] = patchedXml
      // Also update the embedded workbook so Word's "Edit Data" shows correct data
      const wbPath = await findChartWorkbookPath(doc.parsed.internal.originalBytes, partPath)
      if (wbPath) {
        const existingBase64 = await readDocxPartBase64(doc.parsed.internal.originalBytes, wbPath)
        if (existingBase64) {
          const display = parseChartPartXml(patchedXml, partPath)
          if (display) {
            const namedSeries = display.series.map((s, i) => ({
              name: s.name ?? `Series${i + 1}`,
              values: s.values as (number | null)[],
            }))
            const updated = await patchChartWorkbookXlsxBase64(
              existingBase64,
              display.categories,
              namedSeries,
            )
            if (updated) partBinary[wbPath] = updated
          }
        }
      }
    }
  }
  // Ink must be passed whenever any annotation exists (not only when
  // dirty): a regenerated anchor paragraph loses its ink run, and the
  // engine re-injects the full layer from this list.
  const inks =
    ctx.inksDirty || ctx.inkAnnotations.length > 0
      ? buildInkImages(ctx.inkAnnotations, plan.saveBlockIndexByDocx)
      : undefined
  // page-setup edits for non-final sections: rewrite the sectPr inside their section-break paragraphs (the final section uses options.section)
  let saveBlocks = plan.saveBlocks
  const dirtySectionIdxs = [...new Set([...ctx.sectionsDirty, ...ctx.pgNumDirtySections])]
  if (dirtySectionIdxs.length > 0) {
    const rewrites = new Map<number, SectPrRewrite>()
    for (const si of dirtySectionIdxs) {
      const sec = ctx.sections[si]
      // an unsaved break's sectPr is edited in its own generated paragraph
      if (!sec || sec.pendingBreak || si === ctx.sections.length - 1) continue
      const blk = doc.parsed.blocks.find((b) => b.docxIndex === sec.lastBlockIndex)
      if (!blk?.originalXml || !sec.sectPrXml) continue
      let sectPr = applySectionSettings(sec.sectPrXml, sec.settings)
      sectPr = applySectionStartType(sectPr, sec.startType)
      sectPr = applyTitlePg(sectPr, sec.titlePg)
      if (ctx.pgNumDirtySections.includes(si)) {
        sectPr = applyPageNumType(
          sectPr,
          sec.pageNumberFmt,
          sec.pageNumberStart,
          sec.pageNumberChapter ?? null,
        )
      }
      rewrites.set(sec.lastBlockIndex, {
        from: sec.sectPrXml,
        to: sectPr,
        originalXml: blk.originalXml,
      })
    }
    saveBlocks = applySectPrRewrites(saveBlocks, plan.saveBlockIndexByDocx, rewrites)
  }
  const hfOptions = withHfFieldResults(
    hfSaveOptions({ sections: ctx.sections, edits: ctx.sectionHfEdits, links: ctx.hfLinks }),
    ctx.sections[ctx.sections.length - 1]?.lastBlockIndex,
    pages?.hfPage,
  )
  const bytes = await saveDocx(doc.parsed, saveBlocks, {
    pageCount: ctx.pageCount,
    newPictures: Object.keys(plan.newPictures).length > 0 ? plan.newPictures : undefined,
    groups: plan.groups.length > 0 ? plan.groups : undefined,
    carried: plan.carried.length > 0 ? plan.carried : undefined,
    trailingSectPrChange: plan.trailingSectPrChange,
    section: sectionOverride ?? (ctx.sectionDirty && ctx.section ? ctx.section : undefined),
    sectionStartType: ctx.trailingStartType ?? undefined,
    pgNumType: ctx.pgNumEdit ?? undefined,
    ...hfOptions,
    numbering: ctx.numberingDirty
      ? pruneUnreferencedNumbering(ctx.pendingNumbering, pmJson)
      : undefined,
    defaultFonts: ctx.defaultFonts,
    styleUpserts:
      Object.keys(ctx.styleUpserts).length > 0 ? Object.values(ctx.styleUpserts) : undefined,
    pageColor: ctx.pageColorDirty ? ctx.pageColor : undefined,
    properties: ctx.propertyChanges ?? undefined,
    titlePg: ctx.titlePgDirty ? ctx.titlePg : undefined,
    evenAndOddHeaders: ctx.evenOddHfDirty ? ctx.evenOddHf : undefined,
    mirrorMargins: ctx.mirrorMarginsDirty ? ctx.mirrorMargins : undefined,
    hideGrammaticalErrors: ctx.hideGrammarDirty ? ctx.hideGrammar : undefined,
    autoHyphenation: ctx.autoHyphenationDirty ? ctx.autoHyphenation : undefined,
    hyphenation: ctx.hyphenationEdit
      ? {
          caps: ctx.hyphenationEdit.caps,
          consecutiveLimit: ctx.hyphenationEdit.limit,
          zoneTwips: ctx.hyphenationEdit.zoneTwips,
        }
      : undefined,
    defaultTabStopTwips: ctx.defaultTabStopEdit ?? undefined,
    mathPr: ctx.mathPrEdit ?? undefined,
    settingsNoteProps: ctx.notePropsEdit ?? undefined,
    gutterAtTop: ctx.gutterAtTopEdit ?? undefined,
    mailMergeMainType: mailMergeMainTypeToWrite(
      doc.parsed.mailMergeMainType,
      labelTableIndex(pmJson) >= 0,
      !!pmOverride,
    ),
    compressPunctuation: ctx.spacingControlEdit ? ctx.spacingControlEdit !== 'none' : undefined,
    compressKana: ctx.spacingControlEdit === 'kana',
    strictFirstAndLastChars: ctx.strictKinsokuEdit ?? undefined,
    kinsokuCustom: ctx.kinsokuCustomEdit == null ? undefined : ctx.kinsokuCustomEdit || null,
    drawingGrid: ctx.drawingGridEdit ?? undefined,
    trackRevisions: ctx.trackRevisionsDirty ? ctx.trackChanges : undefined,
    trackMoves: ctx.trackMovesEdit ?? undefined,
    partXml: Object.keys(partXml).length > 0 ? partXml : undefined,
    partBinary: Object.keys(partBinary).length > 0 ? partBinary : undefined,
    comments: ctx.commentsDirty ? ctx.comments : undefined,
    protection: ctx.protectionDirty ? ctx.protection : undefined,
    writeProtection: ctx.writeProtectionDirty ? ctx.writeProtection : undefined,
    removePersonalInfo: ctx.removePersonalInfoDirty ? ctx.removePersonalInfo : undefined,
    inks,
    watermark: ctx.watermarkDirty
      ? (ctx.watermarkPicture ??
        (ctx.watermark ? { text: ctx.watermark, ...(ctx.watermarkStyle ?? {}) } : null))
      : undefined,
    footnotes: ctx.notesDirty ? ctx.footnotes : undefined,
    endnotes: ctx.notesDirty ? ctx.endnotes : undefined,
    sources: ctx.sourcesDirty ? ctx.sources : undefined,
    keyCustomizations: ctx.docKeysDirty ? documentKeysXml() : undefined,
    sourcesStyle: ctx.sourcesDirty ? (ctx.citationStyle ?? undefined) : undefined,
    zoteroDocumentData: ctx.zoteroDocumentDataDirty ? ctx.zoteroDocumentData : undefined,
    themeFonts: ctx.themeFontsDirty && ctx.themeFonts ? ctx.themeFonts : undefined,
    themeColors: ctx.themeColorsDirty && ctx.themeColors ? ctx.themeColors : undefined,
    themeFormat: ctx.themeFormat ?? undefined,
  })
  if (!ctx.fontConversions) return { bytes, fontsWritten: [] }
  const fonts = await writeFontConversions(
    bytes,
    ctx.fontConversions.pending,
    ctx.fontConversions.written,
  )
  return { bytes: fonts.bytes, fontsWritten: fonts.written }
}

/**
 * Crash-recovery copy: serialize the dirty document and hand the
 * bytes to the main process, which stores them under userData. Best-effort —
 * a failure only means this tick's copy is skipped.
 *
 * A dirty document that never got a path can't have a recovery copy (the main
 * process only accepts allowlisted paths), so it is silently persisted into the
 * default folder first (same save-new path as the first manual save); every
 * later tick then covers it like any opened file.
 */
export async function writeRecoveryCopy(ctx: FileActionContext): Promise<void> {
  const { doc, editor } = ctx
  if (!doc || !editor || ctx.saveInFlightRef.current || !isDocDirty(ctx)) return
  // an edit during a phased open marks the document dirty while the tail is
  // still streaming: a snapshot now would persist a truncated document. The
  // next tick covers it.
  if (isPhasedContentPending()) return
  if (!doc.filePath) {
    if (isBlankDocument(editor)) return
    if (editor.view.composing) return
    const active = document.activeElement as HTMLElement | null
    if (active?.closest('td[contenteditable], .doc-textbox')) return
    await save(ctx, false, true)
    return
  }
  try {
    // The recovery copy snapshots what the user typed, not what the layout
    // recomputes: refreshing the page fields here would settle the live
    // document's page numbers to GenOffice's own pagination within 30s of the
    // first keystroke, and the versions diff — whose HEAD side still holds the
    // file's numbers — would then report hundreds of page-number-only
    // "changes" instead of the edit. The save/commit paths keep the refresh.
    const bytes = await buildDocBytes(ctx, undefined, undefined, { preservePageFields: true })
    if (!bytes) return
    const buffer = bytes.buffer.slice(
      bytes.byteOffset,
      bytes.byteOffset + bytes.byteLength,
    ) as ArrayBuffer
    await window.desktop.writeRecoveryCopy(doc.filePath, buffer)
  } catch {
    /* best-effort */
  }
}

const THUMBNAIL_WIDTH_PX = 320

/** The first page as the print preview prints it, as a small JPEG; null when it cannot be taken. */
async function printedFirstPageJpeg(ctx: FileActionContext): Promise<ArrayBuffer | null> {
  if (printJobActive || ctx.pendingMixedExportRef.current) return null
  printJobActive = true
  const opened = !previewIsOpen()
  const appRoot = appRootEl()
  let pages: HTMLElement[] = []
  try {
    if (opened) ctx.setShowPagePreview(true)
    // the sheets mount asynchronously, as the PDF export waits for them
    await new Promise((r) => window.setTimeout(r, opened ? 1200 : 0))
    for (let i = 0; i < 40 && previewPageEls().length === 0; i++) {
      await new Promise((r) => window.setTimeout(r, 250))
    }
    pages = previewPageEls()
    const sheet = pages[0]
    if (!sheet) return null
    const toTwips = (px: number) => Math.round((px / 96) * 1440)
    const scale = setPrintZoom()
    appRoot?.classList.add('pv-exporting')
    pages.forEach((page, i) => {
      page.classList.toggle('pv-print-skip', i > 0)
      page.classList.toggle('pv-print-tail', i === 0)
    })
    const pdf = await window.desktop.printPdfBuffer(
      toTwips(parseFloat(sheet.style.width)),
      toTwips(parseFloat(sheet.style.height)),
      scale,
    )
    if (!pdf.ok || !pdf.base64) return null
    const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs')
    const { default: workerUrl } = await import('pdfjs-dist/legacy/build/pdf.worker.min.mjs?url')
    pdfjs.GlobalWorkerOptions.workerSrc = workerUrl
    const task = pdfjs.getDocument({
      data: Uint8Array.from(atob(pdf.base64), (c) => c.charCodeAt(0)),
      useWasm: false,
    })
    try {
      const page = await (await task.promise).getPage(1)
      const viewport = page.getViewport({
        scale: THUMBNAIL_WIDTH_PX / page.getViewport({ scale: 1 }).width,
      })
      const canvas = document.createElement('canvas')
      canvas.width = Math.round(viewport.width)
      canvas.height = Math.round(viewport.height)
      await page.render({ canvas, viewport }).promise
      const blob = await new Promise<Blob | null>((r) => canvas.toBlob(r, 'image/jpeg', 0.82))
      return blob ? await blob.arrayBuffer() : null
    } finally {
      await task.destroy()
    }
  } catch {
    return null
  } finally {
    appRoot?.classList.remove('pv-exporting')
    pages.forEach((page) => page.classList.remove('pv-print-skip', 'pv-print-tail'))
    clearPrintZoom()
    printJobActive = false
    if (opened) ctx.setShowPagePreview(false)
  }
}

/**
 * Hands over what is being typed in place. Table cells and text boxes write it into the PM
 * doc, but an open header or footer writes it into React state: the context has that only
 * after a render, and the save reads the context at once.
 */
function commitOpenEdits(): void {
  flushSync(() => window.dispatchEvent(new Event('ai-docs-commit-tables')))
}

/** File > Save as Template: a .dotx copy of the document as it stands; the document itself stays as it is */
export async function saveAsTemplate(ctx: FileActionContext): Promise<void> {
  const { doc } = ctx
  if (!doc) return
  try {
    // as a save does: the whole document, with what is being typed in place
    const generation = docGeneration
    await waitForFullContent()
    if (docGeneration !== generation) return
    commitOpenEdits()
    const bytes = await buildDocBytes(ctx)
    if (!bytes) return
    const template = await docxAsTemplate(bytes)
    const buffer = template.buffer.slice(
      template.byteOffset,
      template.byteOffset + template.byteLength,
    ) as ArrayBuffer
    // the picture the template gallery shows: the first page, where it is in the window
    const first = ctx.sections[0]?.settings ?? ctx.section
    const preview = first ? firstPaperOnScreen(twipsToPx(first.pageHeight)) : null
    // not there to take (another view, a dark page, scrolled or zoomed past): take it as it prints
    const printed = preview ? null : await printedFirstPageJpeg(ctx)
    const result = await window.desktop.saveTemplate(
      doc.fileName,
      buffer,
      preview ?? undefined,
      printed ?? undefined,
    )
    if (result.ok && result.path) ctx.setStatus(t('appTemplateSaved', { path: result.path }))
    else if (result.error) {
      console.error('[docs] save failed', result.error)
      ctx.setStatus(t('appSaveFailed', { error: shortFileError(result.error) }))
    }
  } catch (err) {
    ctx.setStatus(t('appSaveFailed', { error: String(err) }))
  }
}

const runSerializedSave = createSaveSerializer()

/**
 * Drop unsaved password intents left by a replaced document — queued behind any
 * in-flight save: writeRecoveryCopy silently save-new's a dirty pathless
 * draft, and that save must still consume the draft's desired password (the
 * draft stays protected on disk) before the swap-triggered clear lands.
 */
function discardStalePasswordIntents(): void {
  // Start the IPC now, before the replacement document can record a password.
  // The destructive half stays serialized behind an old in-flight save.
  const throughRevision = window.desktop.docPasswordIntentRevision()
  void runSerializedSave(
    async () => {
      await window.desktop.discardDocPasswordIntents(await throughRevision)
      return false // not a save: a queued save pass must never reuse this result
    },
    () => false,
  )
}

/**
 * Path assigned by the first save of a still-pathless document (silent save-new
 * or Save As). A queued save whose ctx snapshot predates that first save still
 * sees `doc.filePath === null`; without this it would re-run the save-new path
 * and create a duplicate file. Reset whenever a different document is loaded.
 */
let pathlessDocSavedPath: string | null = null

/** bumps on every document replacement: a save that awaited across it belongs to the old document */
let docGeneration = 0

/**
 * Parsed documents a save has reloaded the editor away from. The reload
 * rewrites the editor at once, but the context only follows on the next
 * render: until then it pairs the new docxIndex anchors with the old blocks,
 * and a save built from that pair writes the wrong blocks.
 */
const supersededParsed = new WeakSet<object>()

const RELOAD_COMMIT_POLL_MS = 10
const RELOAD_COMMIT_POLLS = 300

/**
 * The context as the last save's reload left it, with the font settings
 * settled. Null when the document was replaced meanwhile, or when no context
 * for the reloaded document arrives: nothing may be written from the old one.
 */
async function contextAfterReload(ctx: FileActionContext): Promise<FileActionContext | null> {
  const generation = docGeneration
  let current = ctx.settleFontSettings ? await ctx.settleFontSettings() : ctx
  for (let polls = 0; current.doc && supersededParsed.has(current.doc.parsed); polls++) {
    if (!current.settleFontSettings || polls >= RELOAD_COMMIT_POLLS) return null
    await new Promise((resolve) => setTimeout(resolve, RELOAD_COMMIT_POLL_MS))
    if (docGeneration !== generation) return null
    current = await current.settleFontSettings()
  }
  return docGeneration === generation ? current : null
}

/**
 * Whether anything outside the text changed between two contexts: a header, the margins, the
 * answer to a comment... Such edits live in the app's state, which every context hands on.
 */
function editedBetween(before: FileActionContext, after: FileActionContext): boolean {
  return Object.entries(before).some(
    ([key, value]) =>
      // the file name and the number of pages change by themselves
      key !== 'doc' &&
      key !== 'pageCount' &&
      typeof value !== 'function' &&
      value !== after[key as keyof FileActionContext],
  )
}

export function noteDocumentSwapped(): void {
  pathlessDocSavedPath = null
  docGeneration++
}

export function currentDocGeneration(): number {
  return docGeneration
}

/**
 * The name a Save As dialog opens on.
 *
 * A name the caller proposed for this pass leads, then the name derived from
 * the document's own first heading, then the name the document already has.
 *
 * Named rather than inlined so the precedence is stated once and testable: a
 * proposal that never reaches the dialog is a manual trigger that does nothing
 * silently, which is exactly how this shipped before it had a call site.
 */
export function dialogNameFor(
  proposed: string | undefined,
  derived: string | null,
  current: string,
): string {
  return proposed ?? derived ?? current
}

export function save(
  ctx: FileActionContext,
  saveAs: boolean,
  auto = false,
  newDocName?: string,
  explicitTarget?: ExplicitSaveTarget,
  transform?: SaveTransform,
  /** names this save in the version history; undefined falls back to the source label */
  commitMessage?: string,
): Promise<boolean> {
  // A save arriving mid-flight waits for the current one instead of failing.
  // Reuse the finished pass only when it left nothing behind — judged by the
  // composite dirty check (header/section/theme edits do not set dirtyRef), plus
  // in-flight edit/password races. A pass that left anything runs its own pass;
  // saveOnce resolves a stale pathless snapshot via pathlessDocSavedPath, so
  // the retry can no longer create a duplicate file.
  const generation = docGeneration
  const exportRequest: SaveAsExportRequest = {}
  // an explicit MCP target or a transform must always write, never reuse an earlier pass
  const nothingLeft = (from: FileActionContext) =>
    !saveAs && !explicitTarget && !transform && !from.saveIncompleteRef.current && !isDocDirty(from)
  return runSerializedSave(
    async () => {
      const settled = await contextAfterReload(ctx)
      if (!settled || docGeneration !== generation) return false
      // An earlier pass reloaded the document after this one was asked for:
      // what is left to write is judged on the context that reload produced,
      // which the queue's own check (on the captured one) could not see yet.
      if (ctx.doc && supersededParsed.has(ctx.doc.parsed) && nothingLeft(settled)) return true
      return saveOnce(
        settled,
        saveAs,
        auto,
        newDocName,
        explicitTarget,
        exportRequest,
        transform,
        commitMessage,
      )
    },
    () => nothingLeft(ctx),
  ).then(async (saved) => {
    const { target } = exportRequest
    if (!target || docGeneration !== generation) return saved
    // The dialog's blur queued an autosave: let it land first, its reload must not
    // run under the export. The export itself stays outside the queue, a PDF one
    // may park until the page preview mounts.
    await runSerializedSave(
      async () => false,
      () => false,
    )
    if (docGeneration !== generation) return false
    const exportTo =
      target.format === 'html' ? exportHtml : target.format === 'md' ? exportMarkdown : exportPdf
    await exportTo(ctx, target.path)
    return false // an exported copy: the document itself was not saved
  })
}

/** rewrites the serialized document before it is written; null calls the save off */
export type SaveTransform = (bytes: Uint8Array) => Promise<Uint8Array | null>

/** filled by a Save As pass whose dialog picked an export format instead of .docx */
interface SaveAsExportRequest {
  target?: { format: SaveAsExportFormat; path: string }
}

/** an MCP-driven explicit output target: write to this absolute path, no dialog */
export interface ExplicitSaveTarget {
  path: string
  overwrite: boolean
  /** receives the main process's reason when the write is refused */
  onError?: (message: string) => void
}

/** the parsed fragment flags every node aiChanged (yellow highlight); a boot-time fill is not a reviewable AI edit */
function stripAiChanged(node: PmNode): PmNode {
  const next: PmNode = { ...node }
  if (next.attrs && 'aiChanged' in next.attrs) next.attrs = { ...next.attrs, aiChanged: false }
  if (next.content) next.content = next.content.map(stripAiChanged)
  return next
}

/**
 * Parse queued create_document content into blocks. The docs chat validates
 * the fragment before queueing, but the pdf chat cannot (the parser lives
 * here), so unparseable HTML falls back to plain-text paragraphs instead of
 * silently dropping the content.
 */
export function aiDocContentNodes(html: string): PmNode[] {
  const numIds = { bullet: BLANK_BULLET_NUM_ID, ordered: BLANK_ORDERED_NUM_ID }
  try {
    const nodes = parseHtmlFragment(html, numIds)
    if (nodes.length > 0) return nodes.map(stripAiChanged)
  } catch {
    /* fall through to the plain-text salvage */
  }
  try {
    // textContent glues adjacent blocks in minified markup — reinsert the
    // block structure as blank lines (and cell gaps as spaces) before parsing
    const spaced = html
      .replace(/<\/(?:td|th)>/gi, ' $&')
      .replace(/<\/(?:p|h[1-6]|li|div|pre|blockquote|tr)>/gi, '$&\n\n')
    const text = new DOMParser().parseFromString(spaced, 'text/html').body.textContent ?? ''
    if (!text.trim()) return []
    return parseHtmlFragment(text, numIds).map(stripAiChanged)
  } catch {
    return []
  }
}

/**
 * Boot-time half of the AI create_document tool: fill the fresh blank
 * document with the queued content (same restricted-HTML pipeline as
 * insert_content), then silently save it under the tool-provided title.
 * The save runs even when nothing could be parsed — the tool already
 * reported the document as created, so an unsaved untitled tab would lie.
 */
export async function applyAiDocContent(
  ctx: FileActionContext,
  content: AiDocContent,
): Promise<void> {
  const { editor, doc } = ctx
  if (!editor || !doc) return
  const nodes = aiDocContentNodes(content.html)
  if (nodes.length > 0) {
    replaceBlockRange(editor, 0, editor.state.doc.childCount - 1, nodes)
    // the document is born with this content: undo must not reach back to empty
    resetEditorHistory(editor)
  }
  await save(ctx, false, true, `${content.title}.docx`)
}

async function saveOnce(
  ctx: FileActionContext,
  saveAs: boolean,
  auto: boolean,
  newDocName?: string,
  explicitTarget?: ExplicitSaveTarget,
  exportRequest?: SaveAsExportRequest,
  transform?: SaveTransform,
  commitMessage?: string,
): Promise<boolean> {
  const { doc, editor } = ctx
  if (!doc || !editor) return false
  ctx.saveInFlightRef.current = true
  const leftIncomplete = ctx.saveIncompleteRef.current
  ctx.saveIncompleteRef.current = false
  // set while the editor and the context are being moved to the re-parsed document
  let reload: { from: object; to: ParsedDocFull; editorDoc: unknown } | null = null
  try {
    // a mid-stream save would serialize (and write) a truncated document
    const generation = docGeneration
    await waitForFullContent()
    // the wait ended because another document replaced this one: nothing to write
    if (docGeneration !== generation) return false
    commitOpenEdits()
    const saved = await contextAfterReload(ctx)
    if (!saved) return false
    // identity snapshot: detects edits that arrive while the save is in flight
    const fontSettingsVersion = ctx.fontSettingsVersionRef?.current
    const docSnapshot = editor.state.doc
    const fresh = await buildDoc(ctx)
    const built = fresh?.bytes ?? null
    const bytes = built && transform ? await transform(built) : built
    // a transform that called the save off leaves what an earlier pass left behind
    if (built && !bytes) ctx.saveIncompleteRef.current = leftIncomplete
    if (!bytes) return false
    const buffer = bytes.buffer.slice(
      bytes.byteOffset,
      bytes.byteOffset + bytes.byteLength,
    ) as ArrayBuffer
    // a pathless snapshot may belong to a document that an earlier queued pass
    // already landed on disk — overwrite that file instead of creating another
    let savedPath = doc.filePath ?? pathlessDocSavedPath
    let passwordIntentPending = false
    let fullBytes: Uint8Array | undefined
    if (explicitTarget) {
      // MCP-driven explicit output: no dialog, no derived name — always write to
      // the caller's path (overwrite policy is enforced in the main process).
      const result = await window.desktop.saveDocxTo(
        explicitTarget.path,
        buffer,
        explicitTarget.overwrite,
      )
      if (!result.ok) {
        console.error('[docs] save failed', result.error)
        const detail = shortFileError(result.error ?? '')
        ctx.setStatus(t('appSaveFailed', { error: detail }))
        showToast(t('appSaveFailed', { error: detail }), 'error')
        explicitTarget.onError?.(result.error ?? '')
        return false
      }
      savedPath = result.path!
      passwordIntentPending = result.passwordIntentPending === true
      if (result.dataUrl) fullBytes = await fetchDocBytes(result.dataUrl)
    } else if (saveAs || !savedPath) {
      // A never-saved document still called "Untitled" gets a name derived from its
      // first heading. The model is not asked here: a name the reader never saw is
      // hard to trust, and a save must not wait on a model round-trip.
      //
      // A caller that already carries a name — the AI's create_document writing a
      // document under the title it was given — asks no question either: the name
      // is settled, and a model call here would only be a second opinion nobody
      // asked for.
      const autoName =
        !newDocName && !doc.filePath && doc.fileName === t('appUntitledDocx') && ctx.editor
          ? deriveAutoFileName(ctx.editor)
          : null
      // Save As keeps the dialog; a new document's first save lands silently in the default
      // folder. The source path identifies the desired password state to snapshot.
      // `newDocName` is a name the caller proposed for this pass — the manual
      // trigger's model stem — so it leads the dialog's default on both
      // branches. It is a proposal, not a decision: the dialog is the
      // confirmation, and nothing is renamed on disk behind the reader.
      const result = saveAs
        ? await window.desktop.saveDocxAs(
            dialogNameFor(newDocName, autoName, doc.fileName),
            buffer,
            doc.filePath,
            commitMessage,
          )
        : await window.desktop.saveDocxNew(
            dialogNameFor(newDocName, autoName, doc.fileName),
            buffer,
            commitMessage,
          )
      if (!result.ok) {
        const exportAs = (result as Awaited<ReturnType<typeof window.desktop.saveDocxAs>>).exportAs
        if (exportAs && result.path && exportRequest) {
          exportRequest.target = { format: exportAs, path: result.path }
        } else if (result.error) {
          console.error('[docs] save failed', result.error)
          const detail = shortFileError(result.error)
          ctx.setStatus(t('appSaveFailed', { error: detail }))
          if (!auto) showToast(t('appSaveFailed', { error: detail }), 'error')
        }
        return false
      }
      savedPath = result.path!
      passwordIntentPending = result.passwordIntentPending === true
      if (result.dataUrl) fullBytes = await fetchDocBytes(result.dataUrl)
    } else {
      const result = await window.desktop.saveDocx(savedPath, buffer, auto, commitMessage)
      if (!result.ok) {
        // external-modified: the main process already prompted (or the autosave
        // deferred to a manual save) — stay dirty, no second dialog/error banner
        if (result.reason !== 'external-modified') {
          console.error('[docs] save failed', result.error)
          const detail = shortFileError(result.error ?? '')
          ctx.setStatus(t('appSaveFailed', { error: detail }))
          if (!auto) showToast(t('appSaveFailed', { error: detail }), 'error')
        }
        return false
      }
      passwordIntentPending = result.passwordIntentPending === true
      if (result.dataUrl) fullBytes = await fetchDocBytes(result.dataUrl)
    }
    // not for a document that was opened in the meantime: it has a file of its own to get
    if (!doc.filePath && docGeneration === generation) pathlessDocSavedPath = savedPath
    // parse before the identity check: a document opened during this await must not be rewritten
    const reparsed = await parseDocxOffThread(fullBytes ?? bytes)
    const live = await contextAfterReload(ctx)
    if (
      editor.state.doc !== docSnapshot ||
      passwordIntentPending ||
      ctx.fontSettingsVersionRef?.current !== fontSettingsVersion ||
      !live ||
      editedBetween(saved, live) ||
      // a header or footer opened during the save hands its text over only after a pause
      hfEditorOpen()
    ) {
      // the window shows another document by now, which keeps its own path and state
      if (docGeneration !== generation) return true
      // The user kept editing, opened another document or chose another
      // password after the main process captured this save. Keep the live state
      // dirty; replacing it with the saved snapshot or marking it clean would
      // consume the newer intent.
      if (passwordIntentPending) ctx.dirtyRef.current = true
      ctx.saveIncompleteRef.current = true
      ctx.setDoc((prev) =>
        prev
          ? {
              ...prev,
              filePath: savedPath,
              fileName: savedPath?.split(/[\\/]/).pop() ?? prev.fileName,
            }
          : prev,
      )
      ctx.setStatus(
        auto ? t('appAutoSavedAt', { time: new Date().toLocaleTimeString() }) : t('appSaved'),
      )
      // No success toast: the doc is still dirty (state raced the save), and the
      // close-guard's saveUntilPersisted retries would repeat it on every pass —
      // the converging complete save below toasts once.
      return true
    }
    // Reload from saved bytes so docxIndex anchors point at the new file.
    supersededParsed.add(doc.parsed)
    reload = { from: doc.parsed, to: reparsed, editorDoc: editor.state.doc }
    setLazyMediaHashes(reparsed.extras.lazyMediaHashes)
    setDocFontTable(reparsed.fontTable)
    editor.storage.listNumbering.styles = reparsed.styles
    editor.storage.listNumbering.docDefaults = reparsed.docDefaults
    editor.storage.listNumbering.defs = reparsed.numbering
    applyDocLayoutSettings(editor, reparsed)
    const previousEpoch = anchorEpochOf(doc.parsed.blocks)
    const droppedProtected = droppedProtectedAnchor(
      doc.parsed.blocks,
      editor.state.doc,
      previousEpoch,
    )
    const prevVisibleCount = doc.parsed.blocks.reduce((n, b) => n + (b.hidden ? 0 : 1), 0)
    const nextVisibleCount = reparsed.blocks.reduce((n, b) => n + (b.hidden ? 0 : 1), 0)
    const blocksShrank = nextVisibleCount < prevVisibleCount
    const rebasedRaw = keepGroupMembersApart(
      editor.getJSON() as PmNode,
      blocksToPmDoc(reparsed.blocks, readSections(reparsed), {
        ...pmDocOptions(reparsed),
        anchorEpoch: previousEpoch,
      }),
    )
    let unchanged = false
    let rebasedNode: ProseMirrorNode | null = null
    try {
      rebasedNode = editor.schema.nodeFromJSON(rebasedRaw)
      unchanged = editor.state.doc.eq(rebasedNode)
    } catch {
      /* unrepresentable → rewrite */
    }
    let rebasedPm = rebasedRaw
    if (droppedProtected || !rebasedNode) {
      unchanged = false
      const nextEpoch = allocateAnchorEpoch(reparsed.blocks)
      rebasedPm = stampAnchorEpoch(rebasedRaw, nextEpoch)
    } else if (unchanged && !blocksShrank) {
      if (previousEpoch !== null) setAnchorEpoch(reparsed.blocks, previousEpoch)
    } else if (rebasedNode) {
      const nextEpoch = allocateAnchorEpoch(reparsed.blocks)
      const rebasedWithEpoch = stampAnchorEpoch(rebasedRaw, nextEpoch)
      const rebasedEpochNode = editor.schema.nodeFromJSON(rebasedWithEpoch)
      const anchorPatches = planAnchorRebase(editor.state.doc, rebasedEpochNode)
      if (anchorPatches) {
        const indexMap = buildRebaseIndexMap(editor.state.doc, rebasedEpochNode, previousEpoch)
        const tableSignatures = buildRebaseTableSignatures(rebasedEpochNode, nextEpoch)
        applyAnchorRebase(editor, anchorPatches, {
          fromEpoch: previousEpoch,
          toEpoch: nextEpoch,
          indexMap,
          tableSignatures,
        })
        rebasedPm = rebasedWithEpoch
        unchanged = true
      } else {
        rebasedPm = rebasedWithEpoch
      }
    }
    // Equal doc (or in-place anchor rebase): skip the full rewrite so undo history, caret,
    // table CellSelection, storedMarks and scroll survive.
    if (!unchanged) {
      // The caret's marks — the ribbon's font/size live here as storedMarks and
      // apply to whatever is typed next. setContent replaces the doc, so they
      // have to travel with the selection or an autosave silently drops the
      // font the user just picked (genoffice#2004). Both are read live, not
      // before the await: a font chosen or a caret moved during the save must
      // win, and the marks must belong to the position they are restored at.
      // a stretch of selected text stays selected: what is picked next (a dialog, a format) acts on it
      const { selection } = editor.state
      const range =
        selection instanceof TextSelection
          ? { from: selection.anchor, to: selection.head }
          : { from: selection.from, to: selection.from }
      // typing over a selection takes the selected text's marks, not the ones before it
      const caretMarks =
        range.from === range.to || editor.state.storedMarks ? caretMarksSnapshot(editor) : null
      // Rebase saved anchors without recording the reload as a user edit.
      const carry = rebasedNode
        ? rewriteCarry(editor.state.doc, rebasedNode, previousEpoch)
        : undefined
      showSavedDocument(editor, rebasedPm, carry)
      resetEditorHistory(editor, anchorEpochOf(reparsed.blocks), carry)
      // Restore the selection without scrolling away from the reading position.
      editor.chain().setTextSelection(range).run()
      restoreMarksAfterDocRewrite(editor, caretMarks)
    }
    ctx.setDoc((prev) =>
      prev
        ? {
            ...prev,
            parsed: reparsed,
            filePath: savedPath,
            fileName: savedPath?.split(/[\\/]/).pop() ?? prev.fileName,
          }
        : prev,
    )
    reload = null
    ctx.setDocCss(docStyleCss(reparsed, { tableStyles: tableStylesInUse(reparsed) }))
    ctx.setSection(readSectionSettings(reparsed))
    ctx.setSections(readSections(reparsed))
    ctx.setSectionDirty(false)
    ctx.setPageColor(readPageColor(reparsed))
    ctx.setPageColorDirty(false)
    ctx.setPropertyChanges(null)
    ctx.setHeader(
      reparsed.headerText || reparsed.headerHasPageNumber || reparsed.headerParas?.length
        ? {
            text: reparsed.headerText ?? '',
            pageNumber: reparsed.headerHasPageNumber,
            paras: reparsed.headerParas ?? undefined,
          }
        : null,
    )
    ctx.setHeaderDirty(false)
    ctx.setFooter(
      reparsed.footerText || reparsed.footerHasPageNumber || reparsed.footerParas?.length
        ? {
            text: reparsed.footerText ?? '',
            pageNumber: reparsed.footerHasPageNumber,
            paras: reparsed.footerParas ?? undefined,
          }
        : null,
    )
    ctx.setFooterDirty(false)
    ctx.setHfVariants(hfVariantsFromParsed(reparsed))
    // an equal doc or in-place rebase kept its undo history: undoing a comment delete still needs the parked card
    resetCrossDocEditState(ctx, unchanged)
    ctx.setHfVariantsDirty([])
    ctx.setTitlePg(reparsed.titlePg ?? false)
    ctx.setTitlePgDirty(false)
    ctx.setEvenOddHf(reparsed.evenAndOddHeaders ?? false)
    ctx.setEvenOddHfDirty(false)
    ctx.setMirrorMargins(reparsed.mirrorMargins ?? false)
    ctx.setMirrorMarginsDirty(false)
    ctx.setHideGrammarDirty(false)
    ctx.setAutoHyphenation(reparsed.autoHyphenation ?? false)
    ctx.setAutoHyphenationDirty(false)
    ctx.setHyphenationEdit(null)
    ctx.endManualHyphenation()
    ctx.setDefaultTabStopEdit(null)
    ctx.setMathPrEdit(null)
    ctx.setNotePropsEdit(null)
    ctx.setGutterAtTopEdit(null)
    // a rewritten editor has no history left to undo a conversion from
    ctx.setFontConversions(
      unchanged && fresh?.fontsWritten.length ? { pending: {}, written: fresh.fontsWritten } : null,
    )
    ctx.setSpacingControlEdit(null)
    ctx.setTrackMovesEdit(null)
    ctx.setStrictKinsokuEdit(null)
    ctx.setKinsokuCustomEdit(null)
    ctx.setDrawingGridEdit(null)
    ctx.setTrackRevisionsDirty(false)
    ctx.setComments(reparsed.comments)
    ctx.setCommentsDirty(false)
    ctx.setWatermark(reparsed.watermarkText ?? null)
    ctx.setWatermarkDirty(false)
    ctx.setWatermarkStyle(null)
    ctx.setWatermarkPicture(null)
    ctx.setInkAnnotations(annotationsFromParsed(reparsed.inks))
    ctx.setInksDirty(false)
    ctx.setFootnotes(reparsed.footnotes)
    ctx.setEndnotes(reparsed.endnotes)
    ctx.setNotesDirty(false)
    ctx.setSources(reparsed.sources)
    ctx.setCitationStyle(reparsed.citationStyle ?? null)
    ctx.setSourcesDirty(false)
    loadDocumentKeys(reparsed.keyCustomizations)
    ctx.setDocKeysDirty(false)
    ctx.setZoteroDocumentData(reparsed.zoteroDocumentData)
    ctx.setZoteroDocumentDataDirty(false)
    ctx.setThemeFonts(reparsed.themeFonts ?? null)
    ctx.setThemeFontsDirty(false)
    ctx.setThemeColors(reparsed.themeColors ?? null)
    ctx.setThemeColorsDirty(false)
    ctx.setThemeFormat?.(null)
    ctx.setProtection(reparsed.protection)
    ctx.setProtectionDirty(false)
    // no onWriteProtectionLoaded here: saving must not re-lock the session
    ctx.setWriteProtection(reparsed.writeProtection)
    ctx.setWriteProtectionDirty(false)
    ctx.setRemovePersonalInfo(reparsed.removePersonalInfo)
    ctx.setRemovePersonalInfoDirty(false)
    ctx.dirtyRef.current = false
    ctx.setStatus(
      auto ? t('appAutoSavedAt', { time: new Date().toLocaleTimeString() }) : t('appSaved'),
    )
    if (!auto) showToast(t('appSaved'))
    // the version history pane listens for this to refresh its list
    ctx.onDocSaved?.()
    return true
  } catch (err) {
    if (reload) {
      // The reload failed part-way. The context has to hold the document the
      // editor is on again, or every later save would wait for one that never
      // comes: the old one if the editor was not rewritten, else the new one.
      const { from, to } = reload
      if (editor.state.doc === reload.editorDoc) supersededParsed.delete(from)
      else ctx.setDoc((prev) => (prev ? { ...prev, parsed: to } : prev))
    }
    console.error('[docs] save failed', err)
    const detail = shortFileError(err)
    ctx.setStatus(t('appSaveFailed', { error: detail }))
    if (!auto) showToast(t('appSaveFailed', { error: detail }), 'error')
    return false
  } finally {
    ctx.saveInFlightRef.current = false
  }
}

/**
 * Print via the pagination preview so each printed sheet is exactly one editor page
 * (WYSIWYG). Printing the continuous canvas instead would let Chromium auto-paginate:
 * middle pages lose the per-page top/bottom margins and the breaks drift from the
 * editor. Opens the Word-style print dialog (preview + range); the pagination
 * preview is mounted (visually hidden behind the dialog) as its print source.
 */
export function printDoc(ctx: FileActionContext): void {
  if (!ctx.doc) return
  // the print sheet prints the live preview pages: needs the whole document mounted
  if (isPhasedContentPending()) {
    void waitForFullContent().then(() => printDoc(ctx))
    return
  }
  if (!previewIsOpen()) {
    ctx.printAutoOpenedPreviewRef.current = true
    ctx.setShowPagePreview(true)
  }
  ctx.setShowPrintDialog(true)
}

type PrintGroup = { w: number; h: number; from: number; to: number }

function chunkPrintGroups(groups: PrintGroup[], size: number): PrintGroup[] {
  const chunked: PrintGroup[] = []
  for (const g of groups) {
    for (let s = g.from; s <= g.to; s += size) {
      chunked.push({ w: g.w, h: g.h, from: s, to: Math.min(s + size - 1, g.to) })
    }
  }
  return chunked
}

async function printGroupsMerged(
  ctx: FileActionContext,
  fileName: string,
  pvPages: HTMLElement[],
  groups: PrintGroup[],
  scale: number,
  outPath: string | undefined,
  links: PdfInternalLink[],
  keepParked: boolean,
): Promise<boolean> {
  const parts: string[] = []
  // every printToPDF flips the whole document between print and screen media;
  // pv-exporting parks the covered editor's subtree layout for the export's
  // duration so each flip only relays out the group's own pages (hundreds of
  // table-heavy pages otherwise stall Chromium's print for minutes per chunk)
  const appRoot = appRootEl()
  appRoot?.classList.add('pv-exporting')
  // a retry of a failed single job arrives here past cancelling
  setExportProgress({ done: 0, total: pvPages.length, overEditor: keepParked })
  try {
    const queue = [...groups]
    let done = 0
    while (queue.length > 0) {
      if (exportCancelRequested()) {
        ctx.setStatus(t('appExportPdfCanceled'))
        return false
      }
      const g = queue.shift() as PrintGroup
      pvPages.forEach((page, i) => {
        page.classList.toggle('pv-print-skip', i < g.from || i > g.to)
        page.classList.toggle('pv-print-tail', i === g.to)
      })
      const part = await window.desktop.printPdfBuffer(g.w, g.h, scale)
      await window.desktop.collectPrintGarbage()
      if (part.ok && part.base64) {
        parts.push(part.base64)
        done += g.to - g.from + 1
        setExportProgress({ done, total: pvPages.length, overEditor: keepParked })
        continue
      }
      if (g.to > g.from) {
        // Chromium rejects heavy print jobs non-deterministically; bisect the
        // failed range so each retry carries fewer pages
        const mid = Math.floor((g.from + g.to) / 2)
        queue.unshift({ ...g, to: mid }, { ...g, from: mid + 1 })
        continue
      }
      ctx.setStatus(t('appExportPdfFailed', { error: part.error ?? t('appPrintGroupFailed') }))
      return false
    }
    if (exportCancelRequested()) {
      ctx.setStatus(t('appExportPdfCanceled'))
      return false
    }
    // the save dialog and the write are one call: past cancelling
    setExportProgress({
      done: pvPages.length,
      total: pvPages.length,
      overEditor: keepParked,
      cancelable: false,
    })
  } finally {
    if (!keepParked) unparkLayout()
  }
  const result = await window.desktop.saveMergedPdf(fileName, parts, outPath, links)
  if (!keepParked) await collectAfterLayout()
  const mixed = groups.some((g) => g.w !== groups[0].w || g.h !== groups[0].h)
  ctx.setStatus(
    result.ok
      ? mixed
        ? t('appExportedPdfMixed', { path: result.path ?? '', n: parts.length })
        : t('appExportedPdf', { path: result.path ?? '' })
      : result.error
        ? t('appExportPdfFailed', { error: result.error })
        : t('appExportPdfCanceled'),
  )
  return result.ok
}

function unparkLayout(): void {
  appRootEl()?.classList.remove('pv-exporting')
  previewPageEls().forEach((page) => page.classList.remove('pv-print-skip', 'pv-print-tail'))
}

async function collectAfterLayout(): Promise<void> {
  // a hidden window paints no frame
  await Promise.race([
    new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r))),
    new Promise((r) => window.setTimeout(r, 300)),
  ])
  await window.desktop.collectPrintGarbage()
}

/**
 * Ends an export that kept its layout parked (exportPdf's closingPreview). The
 * caller closes the preview first: unparked while still mounted, every skipped
 * sheet lays out again only to be thrown away (2.3 GB on a 381-page document).
 */
export async function unparkPrintLayout(): Promise<void> {
  unparkLayout()
  await collectAfterLayout()
}

// an occluded window may never answer a capture: the export does not wait on it
function windowPicture(): Promise<string | null> {
  return Promise.race([
    window.desktop.captureWindow().catch(() => null),
    new Promise<null>((r) => window.setTimeout(() => r(null), 1500)),
  ])
}

/** Park the export until the preview mounts; the App effect re-runs it and settles the promise. */
function deferExportToPreview(ctx: FileActionContext, outPath?: string): Promise<boolean> {
  return new Promise<boolean>((resolve) => {
    const closePreview = !previewIsOpen()
    setExportProgress({ done: 0, total: 0, overEditor: closePreview })
    const settle = (ok: boolean) => {
      setExportProgress(null)
      resolve(ok)
    }
    ctx.pendingMixedExportRef.current = { outPath, resolve: settle, closePreview }
    const open = () => {
      ctx.setShowPagePreview(true)
      ctx.bumpPendingExportTick()
    }
    if (!closePreview) return open()
    void windowPicture().then((shot) => {
      if (shot) setExportBackdrop(shot)
      open()
    })
  })
}

// Concurrent exports would trample each other's pv-print-skip classes and
// interleave print jobs; while one is printing, further calls report busy.
// A parked deferral cannot hold the flag (its resume call has to get
// through), so the defer path returns without await and the flag clears
// while the export is parked; the pending ref keeps the export exclusive
// in the meantime, and the resume call claims (clears) it before re-entering.
let printJobActive = false

/** Resolves true only when a PDF was written to disk. */
export async function exportPdf(
  ctx: FileActionContext,
  outPath?: string,
  closingPreview = false,
): Promise<boolean> {
  const { doc } = ctx
  if (!doc) return false
  await waitForFullContent()
  if (printJobActive || ctx.pendingMixedExportRef.current) {
    ctx.setStatus(t('appExportingPdf'))
    return false
  }
  printJobActive = true
  try {
    ctx.setStatus(t('appExportingPdf'))
    // with the pagination preview open: group by actual pv-page size. Mixed paper →
    // print group by group (other pages hidden for printing), then merge in page order
    // with pdf-lib; each page keeps its section's paper size
    let pvPages = previewPageEls()
    if (pvPages.length > 0) {
      // taken before the dialog mounts: the export parks what the window shows
      const shot = exportProgress() ? null : await windowPicture()
      // read again: the preview may have rebuilt its sheets during the capture,
      // and has none left when it was closed
      pvPages = previewPageEls()
      if (pvPages.length === 0) {
        ctx.setStatus(t('appExportPdfCanceled'))
        return false
      }
      setExportProgress({ done: 0, total: pvPages.length, overEditor: closingPreview })
      if (shot) setExportBackdrop(shot)
      if (exportCancelRequested()) {
        ctx.setStatus(t('appExportPdfCanceled'))
        return false
      }
      // measured before the print zoom: fractions of each page box
      const links = collectPdfInternalLinks(pvPages, doc.parsed.blocks)
      const scale = setPrintZoom()
      const pxToTwips = (px: number) => Math.round((px / 96) * 1440)
      let groups: PrintGroup[] = []
      pvPages.forEach((page, i) => {
        const w = pxToTwips(parseFloat(page.style.width))
        const h = pxToTwips(parseFloat(page.style.height))
        const last = groups[groups.length - 1]
        if (last && last.w === w && last.h === h) last.to = i
        else groups.push({ w, h, from: i, to: i })
      })
      // Chromium's printToPDF can fail outright or paint later pages blank when
      // one job carries many heavy pages (40 table-heavy pages fail reliably;
      // repeated failed jobs can take down the renderer). Chunk through the
      // group-merge path so each print job stays small.
      const PRINT_CHUNK = 10
      if (pvPages.length > PRINT_CHUNK) groups = chunkPrintGroups(groups, PRINT_CHUNK)
      if (groups.length > 1) {
        return await printGroupsMerged(
          ctx,
          doc.fileName,
          pvPages,
          groups,
          scale,
          outPath,
          links,
          closingPreview,
        )
      }
      // preview open but uniform paper: single export at the preview size
      const g = groups[0]
      if (g) {
        setExportProgress({
          done: 0,
          total: pvPages.length,
          overEditor: closingPreview,
          cancelable: false,
        })
        const result = await window.desktop.exportPdf(doc.fileName, g.w, g.h, outPath, scale, links)
        if (result.ok) {
          ctx.setStatus(t('appExportedPdf', { path: result.path ?? '' }))
          return true
        }
        if (!result.error) {
          ctx.setStatus(t('appExportPdfCanceled'))
          return false
        }
        // whole-document print job failed: retry the same pages in smaller jobs
        // and merge (the failed attempt already authorized result.path)
        const retryPath = outPath ?? result.path
        if (pvPages.length > 1 && retryPath) {
          ctx.setStatus(t('appExportingPdf'))
          return await printGroupsMerged(
            ctx,
            doc.fileName,
            pvPages,
            chunkPrintGroups([g], PRINT_CHUNK / 2),
            scale,
            retryPath,
            links,
            closingPreview,
          )
        }
        ctx.setStatus(t('appExportPdfFailed', { error: result.error }))
        return false
      }
    }
    // Preview closed: open it and export its per-page sheets. Printing the
    // edit canvas directly hands Chromium one padded box to auto-paginate, so
    // only the first sheet gets a top margin, the bottom margin is ignored and
    // the trailing padding spills onto a blank last page.
    const sizes = new Set(
      (ctx.sections.length > 0
        ? ctx.sections.map((sec) => sec.settings)
        : ctx.section
          ? [ctx.section]
          : []
      ).map((st) => `${st.pageWidth}x${st.pageHeight}`),
    )
    if (sizes.size > 1) ctx.setStatus(t('appMixedExportOpening'))
    return deferExportToPreview(ctx, outPath)
  } finally {
    clearPrintZoom()
    printJobActive = false
    // a parked export is still running: the preview it opened resumes it, and
    // the one that closes its preview keeps the dialog up until that is done
    if (!ctx.pendingMixedExportRef.current && !closingPreview) setExportProgress(null)
  }
}

/** PNG resolution of "Export as Images" (2x the 96 dpi screen page) */
const IMAGE_EXPORT_DPI = 192

/** Export as images: the PDF export (same pagination, mixed paper and chunking)
    runs against a temp file, which pdf.js then rasterizes one page per PNG into
    the picked folder. Resolves true only when every page was written. */
export async function exportImages(ctx: FileActionContext): Promise<boolean> {
  const { doc } = ctx
  if (!doc) return false
  const target = await window.desktop.pickExportImagesTarget()
  if (!target) return false
  ctx.setStatus(t('appExportingImages'))
  const fail = (error: string) => {
    ctx.setStatus(t('appExportImagesFailed', { error }))
    return false
  }
  // The PDF stage keeps its own status lines (progress, busy, cancel, failure
  // already say what happened); only its two success lines are hidden, the
  // image stage replaces them
  const esc = (x: string) => x.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
  const pdfDone = [
    new RegExp(`^${esc(t('appExportedPdf', { path: target.pdfPath }))}$`),
    new RegExp(
      `^${esc(t('appExportedPdfMixed', { path: target.pdfPath, n: '@N@' })).replace('@N@', '\\d+')}$`,
    ),
  ]
  const staged: FileActionContext = {
    ...ctx,
    setStatus: (s) => {
      if (!pdfDone.some((re) => re.test(s))) ctx.setStatus(s)
    },
  }
  if (!(await exportPdf(staged, target.pdfPath))) {
    void window.desktop.takeExportPdf(target.pdfPath)
    return false
  }
  const pdf = await window.desktop.takeExportPdf(target.pdfPath)
  if (!pdf.ok || !pdf.base64) return fail(pdf.error ?? '')
  const baseName = doc.fileName.replace(/\.docx$/i, '')
  try {
    const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs')
    const { default: workerUrl } = await import('pdfjs-dist/legacy/build/pdf.worker.min.mjs?url')
    pdfjs.GlobalWorkerOptions.workerSrc = workerUrl
    const bytes = Uint8Array.from(atob(pdf.base64), (c) => c.charCodeAt(0))
    const task = pdfjs.getDocument({ data: bytes, useWasm: false })
    const pdfDoc = await task.promise
    try {
      const count = pdfDoc.numPages
      ctx.setStatus(t('appExportImagesProgress', { count }))
      const pad = count >= 100 ? 3 : 2
      const canvas = document.createElement('canvas')
      for (let i = 1; i <= count; i++) {
        const page = await pdfDoc.getPage(i)
        const viewport = page.getViewport({ scale: IMAGE_EXPORT_DPI / 72 })
        canvas.width = Math.round(viewport.width)
        canvas.height = Math.round(viewport.height)
        await page.render({ canvas, viewport }).promise
        page.cleanup()
        const blob = await new Promise<Blob | null>((r) => canvas.toBlob(r, 'image/png'))
        if (!blob) return fail('PNG encoding failed')
        const png = await blob.arrayBuffer()
        let b64 = ''
        const u8 = new Uint8Array(png)
        for (let o = 0; o < u8.length; o += 0x8000) {
          b64 += String.fromCharCode(...u8.subarray(o, o + 0x8000))
        }
        const r = await window.desktop.writeExportImage(
          target.dir,
          `${baseName}-${String(i).padStart(pad, '0')}.png`,
          btoa(b64),
        )
        if (!r.ok) return fail(r.error ?? '')
      }
      ctx.setStatus(t('appExportImagesDone', { count, dir: target.dir }))
      return true
    } finally {
      await task.destroy()
    }
  } catch (err) {
    return fail(String(err))
  }
}

/** Resolves true only when an HTML file was written to disk. */
export async function exportHtml(ctx: FileActionContext, outPath?: string): Promise<boolean> {
  const { doc, editor } = ctx
  if (!doc || !editor) return false
  await waitForFullContent()
  ctx.setStatus(t('appExportingHtml'))
  const root = editor.view.dom as HTMLElement
  const textWidthPx = sectionContentWidthPx(root)
  const flow = readModeColumnFlow(ctx.sections)
  const html = buildStandaloneHtml(root, {
    title: doc.fileName.replace(/\.docx$/i, ''),
    lang: getLang(),
    textWidthPx: Number.isFinite(textWidthPx) ? textWidthPx : root.clientWidth,
    paintedColumns: canvasColumnMode(ctx.sections) !== 'none',
    columns: flow ? { count: flow.cols, gapPx: flow.gapPx } : null,
  })
  const result = await window.desktop.exportHtml(doc.fileName, html, outPath)
  ctx.setStatus(
    result.ok
      ? t('appExportedHtml', { path: result.path ?? '' })
      : result.error
        ? t('appExportHtmlFailed', { error: result.error })
        : t('appExportHtmlCanceled'),
  )
  return result.ok
}

/** Resolves true only when a Markdown file was written to disk. */
export async function exportMarkdown(ctx: FileActionContext, outPath?: string): Promise<boolean> {
  const { doc, editor } = ctx
  if (!doc || !editor) return false
  await waitForFullContent()
  ctx.setStatus(t('appExportingMarkdown'))
  const { markdown, images } = documentToMarkdown(editor, {
    footnote: ctx.footnotes,
    endnote: ctx.endnotes,
  })
  const result = await window.desktop.exportMarkdown(doc.fileName, markdown, images, outPath)
  const dropped = result.imagesDropped ?? 0
  ctx.setStatus(
    result.ok
      ? t('appExportedMarkdown', { path: result.path ?? '' }) +
          (dropped > 0 ? ` ${t('appExportMarkdownImagesDropped', { count: dropped })}` : '')
      : result.error
        ? t('appExportMarkdownFailed', { error: result.error })
        : t('appExportMarkdownCanceled'),
  )
  return result.ok
}

/**
 * What a save does to the file's mail-merge kind: a sheet of labels is a
 * labels main document to Word as well, and the labels a merge wrote out of
 * one are no main document any more. Undefined leaves the file as it is.
 */
export function mailMergeMainTypeToWrite(
  inFile: MailMergeMainType | undefined,
  labelSheet: boolean,
  derived: boolean,
): 'mailingLabels' | null | undefined {
  if (labelSheet) return inFile === 'mailingLabels' ? undefined : 'mailingLabels'
  return derived && inFile === 'mailingLabels' ? null : undefined
}
