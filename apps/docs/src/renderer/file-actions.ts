// Modified for ForaOffice from GenOffice v0.12.852.
import { getDocsHost, getDocsDocumentHost } from './host/docs-host'
import { hostedOpenResult } from './host/document-services'
import { assertDocumentOperation, validateHostedIdentity } from '../shared/document-host'
import type { DocsHostedIdentity } from '../shared/document-host'
/**
 * Document lifecycle: open/new (full state reset from a parsed docx), the
 * save pipeline (PM doc → save plan → docx bytes → reparse), and PDF export.
 * Extracted from App.tsx; the App component passes a FileActionContext built
 * fresh per call (wrapped in useCallback with the original dependency lists)
 * so state never goes stale.
 */
import type { Editor } from '@tiptap/core'
import { EditorState } from '@tiptap/pm/state'
import { commentEndpoints } from './editor/comment-endpoints'
import { mountedDocumentPresentation } from './editor/document-presentation'
import { AuthoredEditor } from './editor/authored-document'
import type { CapturedOutputBody } from './editor/model-viewport-session'
import type { ModelLayoutReservation } from './model-layout-client'
import type { Node as ProseMirrorNode } from '@tiptap/pm/model'
import { history } from '@tiptap/pm/history'
import { modelTextOf, type RedactableNode } from './ai/redact-view'
import { hasActiveDocumentDraft } from './runtime/draft-landing'
import {
  applyPageNumType,
  applySectionSettings,
  applyTitlePg,
  applySectionStartType,
  BLANK_BULLET_NUM_ID,
  BLANK_ORDERED_NUM_ID,
  buildBlankDocx,
  paperSizeForLocale,
  findChartWorkbookPath,
  mergeRPrModel,
  parseChartPartXml,
  parseDocx,
  patchChartPartXml,
  patchChartWorkbookXlsxBase64,
  readDocxPartBase64,
  readPageColor,
  readSections,
  readSectionSettings,
  saveDocx,
  type Block,
  type CommentInfo,
  type DocProtection,
  type DefaultFonts,
  type HeaderFooter,
  type NoteInfo,
  type ParsedDocFull,
  type SaveOptions,
  type SectionInfo,
  type SectionSettings,
  type SourceInfo,
  type StyleUpsert,
  type ThemeColors,
  type ThemeFonts,
  type WriteProtection,
  type PictureWatermarkSpec,
  type WatermarkSpec,
} from '@genoffice/docx-engine'
import type { Dispatch, SetStateAction } from 'react'
import type { AiDocContent, OpenDocxResult } from '../shared/ipc'
import type { DocsErrorCode, DocsSaveOutcome } from '../shared/operation-result'
import {
  hfVariantsFromParsed,
  openedFileStartsDirty,
  type DocState,
  type HfVariantKey,
  type HfVariantsState,
  type PendingNumbering,
} from './doc-state'
import { hfSaveOptions, type HfSectionState } from './hf-sections'
import { fetchDocBytes } from './doc-bytes'
import { beginDocxParse, parseDocxOffThread, type DocxParse } from './parse-off-thread'
import {
  heldStreamingText,
  insertStreamingText,
  PHASED_APPEND,
  resumeStreamingText,
  type HeldText,
} from './editor/streaming-tail-guard'
import { docTextLength, docWeight, openingTier, openTierFor, type OpenTier } from './large-document'
import { documentToMarkdown } from './export-markdown'
import { docStyleCss } from './doc-style-css'
import { applyDocumentGlobals, configureImportedEditor } from './model-layout-environment'
import type { CompareEntry } from './editor/compare'
import {
  blocksToPmDoc,
  inlineToRuns,
  pmDocOptions,
  pmDocToSavePlan,
  rebaseSavedTableSources,
  type PmNode,
} from './editor/convert'
import { TABLE_TRAILING_SKIP, setLazyMediaHashes } from './editor/extensions'
import { FORMAT_MARKS, serializeMarks } from './editor/caret-marks'
import { TRACK_IGNORE } from './editor/revisions'
import {
  cancelPhasedContent,
  isPhasedContentPending,
  beginContentHydration,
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
import { t, getLang, type LocalizedStatus } from './i18n/locale'
import {
  isBlankDocument,
  parseHtmlFragment,
  readOnlyHtmlError,
  replaceBlockRange,
} from './ai/protocol'
import { carryDocSeen } from './ai/tools'
import { isDocDirty, resetCrossDocEditState } from './doc-dirty'
import { pruneUnreferencedNumbering } from './numbering-actions'
import { applySectPrRewrites, type SectPrRewrite } from './sectpr-rewrite'
import { createSaveSerializer } from './save-until-persisted'
import { checkMissingFonts, collectDocFonts } from './font-check'
import { loadBundledStandIns, primeAuthoredMetricFace, setDocFontTable } from './line-metrics'
import { adoptEmbeddedFonts } from './embedded-fonts'
import { prefetchFaces } from './font-resolve'
import { defaultEastAsiaFontFor } from './font-list'
import { clearPrintZoom, setPrintZoom } from './print-zoom'
import {
  activePrintCapture,
  PRINT_CANVAS_PARKED,
  PRINT_CANVAS_RESUMED,
  beginPrintCapture,
  beginOutputResourceChange,
  cancelGroupedPrint,
  commitGroupedPrint,
  PDF_PRINT_GROUP_PAGES,
  outputResourcesSignal,
} from './print-capture'
import { collectPdfInternalLinks, createPdfLinkCollector } from './pdf-internal-links'
import type { PdfInternalLink, PrintPaper } from '../shared/ipc'
import { takeImageExportPdf, releaseExportPdf } from './image-export-pdf'
import { rasterPdfPages } from './raster-pdf-pages'
import { showToast } from './components/toast-bus'
import { buildStandaloneHtml } from './html-export'
import { exportWithNaturalTypography, type HtmlFlowFactory } from './editor/model-html-typography'
import { aiPanelInitiallyOpen } from '@genoffice/ui/editor'

/** An export waiting for the pagination preview to mount; resolve settles the caller's exportPdf promise. */
export type RenderPrintPages = (
  indices: readonly number[],
  signal: AbortSignal,
  capture?: Promise<void>,
) => Promise<void>
export type PreviewExportState = 'idle' | 'locked' | 'cancelable'

export type PendingPdfExport = {
  resume(): Promise<boolean>
  resolve: (ok: boolean) => void
  /** the export opened the preview itself and closes it once the PDF is written */
  closePreview: boolean
}

/** Complete incoming model with a prepared foreground editing surface. */
export interface PreparedBody {
  editor: Editor
  activate(): void
  discard(): void
}

function setFileStatus(ctx: FileActionContext, message: LocalizedStatus) {
  if (ctx.setLocalizedStatus) ctx.setLocalizedStatus(message)
  else ctx.setStatus(message(t))
}

export interface FileActionContext {
  beforeDocumentReplace?(prepared?: boolean): Editor | void
  reserveInitialLayout?(): ModelLayoutReservation
  canPrepareBody?(parsed: ParsedDocFull, tier: OpenTier, sections?: SectionInfo[]): boolean
  prepareBody?(input: {
    source: PmNode
    parsed: ParsedDocFull
    signal: AbortSignal
    layout?: ModelLayoutReservation
    configure(editor: Editor): void
  }): PreparedBody | null | Promise<PreparedBody | null>
  /** Publish a replacement or saved baseline and its authored stores before lifecycle completion. */
  commitDocumentState?(operation: () => void): void
  documentForSave?(state: EditorState): Promise<ProseMirrorNode>
  /** Run archive encoding ahead of deferrable work in the same renderer. */
  withForegroundOutput?<T>(operation: () => Promise<T>): Promise<T>
  captureOutputBody?(signal: AbortSignal, state?: EditorState): Promise<CapturedOutputBody>
  editor: Editor | null
  doc: DocState | null
  getCommittedDocument?(): DocState | null
  getLiveContext?(): FileActionContext
  getHtmlFlow?(): HtmlFlowFactory | undefined
  dirtyRef: { current: boolean }
  saveInFlightRef: { current: boolean }
  saveIncompleteRef: { current: boolean }
  pendingMixedExportRef: { current: PendingPdfExport | false }
  getPreviewPageRenderer?: () => RenderPrintPages | undefined
  /** re-arms the deferred-export effect even when the preview is already open */
  bumpPendingExportTick: () => void
  /** the print dialog auto-opened the pagination preview: closing the dialog closes it again */
  printAutoOpenedPreviewRef: { current: boolean }
  setPreviewExportState?(state: PreviewExportState): void
  setShowPrintDialog: (show: boolean) => void
  setStatus: (status: string) => void
  setLocalizedStatus?: (message: LocalizedStatus) => void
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
  setShowPagePreview: (show: boolean, state?: EditorState, backgroundOutput?: boolean) => void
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
  /** The same effective section snapshot used by runtime and canvas consumers. */
  headerFooterState?: HfSectionState
  setSectionHfEdits: (value: Record<string, HeaderFooter>) => void
  /** laid-out page total, written as the cached NUMPAGES result */
  pageCount?: number
  /** Link to Previous switched on per `${sectionIdx}:${kind}` */
  hfLinks: Record<string, true>
  setHfLinks: (value: Record<string, true>) => void
  titlePg: boolean
  titlePgDirty: boolean
  evenOddHf: boolean
  evenOddHfDirty: boolean
  mirrorMargins: boolean
  mirrorMarginsDirty: boolean
  setTitlePg: (value: boolean) => void
  setTitlePgDirty: (dirty: boolean) => void
  setEvenOddHf: (value: boolean) => void
  setEvenOddHfDirty: (dirty: boolean) => void
  setMirrorMargins: (on: boolean) => void
  setMirrorMarginsDirty: (dirty: boolean) => void
  pgNumEdit: { fmt?: string; start?: number } | null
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
  getDocumentStateVersion?: () => unknown
  /** Non-body inputs to printed pages, read live across a native output dialog. */
  getOutputLayoutVersion?: () => unknown
  previewIsStale?: () => boolean
  /** Authored state for engine targets, with validated source-only coordinates omitted. */
  getTargetStateVersion?: () => unknown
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
  setSourcesDirty: (dirty: boolean) => void
  zoteroDocumentData: string
  zoteroDocumentDataDirty: boolean
  setZoteroDocumentData: (value: string) => void
  setZoteroDocumentDataDirty: (dirty: boolean) => void
  themeFonts: ThemeFonts | null
  themeFontsDirty: boolean
  themeColors: ThemeColors | null
  themeColorsDirty: boolean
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
  setCompareResult: (value: { otherName: string; entries: CompareEntry[] } | null) => void
  /** password-protected docx: open the password prompt (decrypt-retry loop lives in App) */
  promptDocxPassword: (info: { path: string; name: string }) => void
}

/** Drop the undo stack: undo across an open/reparse boundary resurrects stale
 *  docxIndex anchors (corrupting the next save) or the previous document. */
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
        for (const p of cell.richParas ?? [])
          for (const r of p.runs) for (const id of r.commentIds ?? []) anchored.add(id)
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

function resetEditorHistory(editor: Editor): void {
  const plugin = editor.state.plugins.find((p) =>
    String((p as unknown as { key: string }).key).startsWith('history$'),
  )
  if (!plugin) return
  editor.unregisterPlugin('history')
  editor.registerPlugin(history((plugin.spec as { config?: object }).config))
}

/** A save may renumber source indices without changing anything an editor target addresses. */
function sameSaveTargetBody(before: ProseMirrorNode, after: ProseMirrorNode): boolean {
  if (before === after) return true
  if (
    before.type !== after.type ||
    before.text !== after.text ||
    before.childCount !== after.childCount ||
    before.marks.length !== after.marks.length ||
    before.marks.some((mark, i) => !mark.eq(after.marks[i]))
  )
    return false
  for (const key of new Set([...Object.keys(before.attrs), ...Object.keys(after.attrs)])) {
    if (key !== 'docxIndex' && !sameSaveValue(before.attrs[key], after.attrs[key])) return false
  }
  for (let i = 0; i < before.childCount; i++)
    if (!sameSaveTargetBody(before.child(i), after.child(i))) return false
  return true
}

/** Save publication allocates fresh snapshots of JSON document stores. */
function sameSaveValue(before: unknown, after: unknown): boolean {
  if (Object.is(before, after)) return true
  if (Array.isArray(before) && Array.isArray(after))
    return (
      before.length === after.length && before.every((value, i) => sameSaveValue(value, after[i]))
    )
  if (!before || !after || typeof before !== 'object' || typeof after !== 'object') return false
  if (
    Object.getPrototypeOf(before) !== Object.prototype ||
    Object.getPrototypeOf(after) !== Object.prototype
  )
    return false
  const left = before as Record<string, unknown>
  const right = after as Record<string, unknown>
  const keys = Object.keys(left)
  return (
    keys.length === Object.keys(right).length &&
    keys.every((key) => Object.hasOwn(right, key) && sameSaveValue(left[key], right[key]))
  )
}

/** Saved anchors are attributes: update them without replacing character positions or undo history. */
export function rebaseSavedAttributes(
  editor: Editor,
  saved: ProseMirrorNode,
  blocks: Block[],
): boolean {
  const before = editor.state.doc
  const sameMarks = (left: ProseMirrorNode, right: ProseMirrorNode): boolean => {
    if (
      left.marks.length === right.marks.length &&
      left.marks.every((mark, i) => mark.eq(right.marks[i]))
    )
      return true
    if (!left.isText || !right.isText) return false
    const other = (node: ProseMirrorNode) =>
      node.marks.filter((mark) => mark.type.name !== 'docTextStyle')
    const leftOther = other(left)
    const rightOther = other(right)
    if (
      leftOther.length !== rightOther.length ||
      leftOther.some((mark, i) => !mark.eq(rightOther[i]))
    )
      return false
    const style = (node: ProseMirrorNode) =>
      node.marks.find((mark) => mark.type.name === 'docTextStyle')
    const leftAttrs = style(left)?.attrs ?? {}
    const rightAttrs = style(right)?.attrs ?? {}
    // Source/theme caches and parsed font-slot projections may change only if
    // native formatting (including unmodeled rPr) serializes identically.
    for (const key of new Set([...Object.keys(leftAttrs), ...Object.keys(rightAttrs)])) {
      if (
        ['rawRPr', 'themeRFonts', 'themeColor', 'font', 'fontAscii', 'eastAsiaFont'].includes(key)
      )
        continue
      if (JSON.stringify(leftAttrs[key] ?? null) !== JSON.stringify(rightAttrs[key] ?? null))
        return false
    }
    const leftRuns = inlineToRuns([left.toJSON()])
    const rightRuns = inlineToRuns([right.toJSON()])
    if (leftRuns.length !== 1 || rightRuns.length !== 1) return false
    const a = leftRuns[0]
    const b = rightRuns[0]
    return mergeRPrModel(a.rawRPr ?? '', a, !!a.link) === mergeRPrModel(b.rawRPr ?? '', b, !!b.link)
  }
  const sameContent = (left: ProseMirrorNode, right: ProseMirrorNode): boolean => {
    if (
      left.type !== right.type ||
      left.text !== right.text ||
      left.childCount !== right.childCount ||
      !sameMarks(left, right)
    )
      return false
    for (let index = 0; index < left.childCount; index++)
      if (!sameContent(left.child(index), right.child(index))) return false
    return true
  }
  if (!sameContent(before, saved)) return false
  saved = editor.schema.nodeFromJSON(
    rebaseSavedTableSources(before.toJSON(), saved.toJSON(), blocks),
  )
  const transaction = editor.state.tr
  const update = (left: ProseMirrorNode, right: ProseMirrorNode, position: number) => {
    for (const key of Object.keys(right.attrs)) {
      if (JSON.stringify(left.attrs[key]) === JSON.stringify(right.attrs[key])) continue
      if (position < 0) transaction.setDocAttribute(key, right.attrs[key])
      else transaction.setNodeAttribute(position, key, right.attrs[key])
    }
    // Keep formatting marks intact: historical mark steps match their exact
    // attributes. Save signatures compare native rPr instead of source caches.
    right.forEach((child, offset, index) => update(left.child(index), child, position + 1 + offset))
  }
  update(before, saved, -1)
  if (transaction.docChanged) {
    editor.view.dispatch(transaction.setMeta(TRACK_IGNORE, true).setMeta('addToHistory', false))
    carryDocSeen(editor, before)
  }
  return true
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
        .setMeta(TRACK_IGNORE, true)
        .setMeta(TABLE_TRAILING_SKIP, true)
        .setMeta(PHASED_APPEND, true)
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
    const body = mountedDocumentPresentation(editor)
    const dom = body?.dom ?? ('dom' in editor.view ? editor.view.dom : undefined)
    // behind the opening screen the editor is display:none and DOM focus
    // silently drops — wait for it to be laid out, then focus once
    if (dom?.isConnected && dom.offsetParent !== null) {
      if (body) body.focus()
      else editor.commands.focus('start', { scrollIntoView: false })
      if (document.activeElement !== document.body) return
    }
    if (performance.now() - startedAt < 10_000) requestAnimationFrame(attempt)
  }
  attempt()
}

/** bumped when a document replacement starts; a slower one still parsing must not land */
let openGeneration = 0
let preparingBody: AbortController | undefined
let changingResources: Promise<void> | undefined

/** A candidate needs its own typography to prepare its body. Only the most
 * recent resource owner may restore the committed document if preparation fails. */
function changeDocumentResources(ctx: FileActionContext) {
  const finish = beginOutputResourceChange()
  let settle!: () => void
  const change = new Promise<void>((resolve) => {
    settle = resolve
  })
  changingResources = change
  return async (committed: boolean) => {
    try {
      if (!committed && changingResources === change) {
        const current = (ctx.getCommittedDocument ? ctx.getCommittedDocument() : ctx.doc)?.parsed
        setLazyMediaHashes(current?.extras.lazyMediaHashes ?? [])
        setDocFontTable(current?.fontTable)
        await adoptEmbeddedFonts(current?.embeddedFonts)
      }
    } finally {
      if (changingResources === change) changingResources = undefined
      settle()
      finish()
    }
  }
}

function commitDocumentState(ctx: FileActionContext, operation: () => void): void {
  if (ctx.commitDocumentState) ctx.commitDocumentState(operation)
  else operation()
}

export async function loadFile(
  ctx: FileActionContext,
  result: OpenDocxResult,
  prepared?: Promise<DocxParse | undefined>,
): Promise<LoadFileOutcome> {
  if (!result || !ctx.editor || ctx.editor.isDestroyed) return 'canceled'
  preparingBody?.abort()
  const generation = ++openGeneration
  if ('needsPassword' in result) {
    ctx.promptDocxPassword({ path: result.path, name: result.name })
    return 'password'
  }
  let preparation: AbortController | undefined
  let layout: ModelLayoutReservation | undefined
  let finishResourceChange: ReturnType<typeof changeDocumentResources> | undefined
  let committed = false
  let body: PreparedBody | null = null
  let hydration: ReturnType<typeof beginContentHydration> | undefined
  const openingHost = getDocsDocumentHost()
  const currentIntent = () => generation === openGeneration && openingHost === getDocsDocumentHost()
  const currentOpen = () => currentIntent() && !ctx.editor!.isDestroyed
  try {
    performance.mark('open-v2:file:begin')
    let parse: DocxParse | undefined
    if (prepared) parse = await prepared
    else {
      const bytes = result.data
        ? new Uint8Array(result.data)
        : result.hosted
          ? await blankDocxBytes()
          : await fetchDocBytes(result.dataUrl)
      if (bytes.byteLength) parse = beginDocxParse(bytes, { owned: true })
    }
    // a 0-byte .docx (touch, failed download) is not a corrupt archive but an
    // empty document: open the blank template under the file's own path
    if (parse && ctx.prepareBody && !result.hosted?.readOnly) primeAuthoredMetricFace()
    const complete = parse ? parse() : parseDocxOffThread(await blankDocxBytes(), { owned: true })
    void complete.catch(() => {})
    const preview = await parse?.opening
    const admitted = preview && openingTier(preview)
    const partial =
      preview &&
      admitted === 'lite' &&
      !result.recovered &&
      !result.openingRecovery &&
      !result.hosted &&
      !!result.path &&
      !!result.openingRecoveryToken &&
      getDocsHost().writeOpeningRecovery &&
      ctx.prepareBody &&
      !preview.protection?.enforced &&
      !preview.writeProtection?.hash &&
      (ctx.canPrepareBody?.(preview, 'lite', preview.extras.openingSections?.sections) ?? true)
        ? preview
        : undefined
    if (preview && !partial) parse?.resumeOpening?.()
    let parsed = partial ?? (await complete)
    if (result.openingRecovery) {
      const restored = await restoreOpeningRecovery(
        parsed,
        result.openingRecovery,
        ctx.editor.schema,
      )
      parsed = await parseDocxOffThread(restored, {
        owned: restored !== parsed.internal.originalBytes,
      })
    }
    const openingSections = partial?.extras.openingSections
    if (!currentOpen()) return 'superseded'
    performance.mark('open-v2:parse:returned')
    const tier = partial ? 'lite' : openTierFor(docWeight(parsed.blocks))
    if (tier === 'refuse') {
      const params = {
        name: result.name,
        blocks: parsed.blocks.length,
        chars: docTextLength(parsed.blocks),
      }
      setFileStatus(ctx, (t) => t('appDocTooLargeBlocks', params))
      showToast(t('appDocTooLargeBlocks', params), 'error')
      // like a parse failure: a tab with no document falls back to a blank one
      return 'failed'
    }
    cancelGroupedPrint()
    while (activePrintCapture()) await activePrintCapture()
    if (!currentOpen()) return 'superseded'
    const prepareAuthoredBody =
      ctx.prepareBody &&
      tier !== 'readOnly' &&
      !result.hosted?.readOnly &&
      !parsed.protection?.enforced &&
      !parsed.writeProtection?.hash &&
      (ctx.canPrepareBody?.(parsed, tier, openingSections?.sections) ?? true)
    if (prepareAuthoredBody && !ctx.doc) layout = ctx.reserveInitialLayout?.()
    finishResourceChange = changeDocumentResources(ctx)
    setLazyMediaHashes(parsed.extras.lazyMediaHashes)
    // before setContent: blockAttrs/marks bake fontTable-driven factors and chains into the DOM
    const adopted = await adoptEmbeddedFonts(parsed.embeddedFonts)
    if (!adopted || !currentOpen()) return 'superseded'
    setDocFontTable(parsed.fontTable)
    const docFonts = collectDocFonts(parsed)
    await prefetchFaces(docFonts)
    await loadBundledStandIns(docFonts)
    if (!currentOpen()) return 'superseded'
    let source: PmNode | undefined
    if (prepareAuthoredBody && ctx.prepareBody) {
      performance.mark('open-v2:convert:begin')
      source = blocksToPmDoc(
        parsed.blocks,
        openingSections?.sections ?? readSections(parsed),
        pmDocOptions(parsed),
      )
      performance.mark('open-v2:convert:done')
      preparation = new AbortController()
      preparingBody = preparation
      const originalEditor = ctx.editor
      const cancel = () => preparation?.abort()
      originalEditor.on('destroy', cancel)
      try {
        body = await ctx.prepareBody({
          source,
          parsed,
          signal: preparation.signal,
          layout,
          configure: (owner) => configureImportedEditor(owner, parsed),
        })
      } finally {
        originalEditor.off('destroy', cancel)
      }
      if (!currentOpen() || preparation.signal.aborted) return 'superseded'
      if (body?.editor.isDestroyed) {
        body.discard()
        body = null
      }
    }
    performance.mark('open-v2:owner:prepared')
    const native = ctx.beforeDocumentReplace?.(!!body)
    if (!currentIntent() || (body?.editor ?? native ?? ctx.editor!).isDestroyed) return 'superseded'
    commitDocumentState(ctx, () => {
      const incoming = body?.editor ?? native ?? ctx.editor!
      configureImportedEditor(incoming, parsed)
      applyDocumentGlobals(incoming, parsed)
      if (body) {
        try {
          body.activate()
          layout = undefined // The activated viewport owns the reserved connection.
        } catch (error) {
          if (ctx.doc && ctx.editor) applyDocumentGlobals(ctx.editor, ctx.doc.parsed)
          throw error
        }
        cancelPhasedContent()
        if (partial) hydration = beginContentHydration()
        body = null
        ctx.setDocLoading(false)
        ctx.editor = incoming
      } else {
        ctx.editor = incoming
        setContentPhased(
          phasedHostFor(ctx),
          source ?? blocksToPmDoc(parsed.blocks, readSections(parsed), pmDocOptions(parsed)),
        )
      }
      commentEndpoints(ctx.editor!.view, parsed.blocks)
      resetEditorHistory(ctx.editor!)
      if (tier !== 'readOnly') focusDocumentStart(ctx.editor!)
      if (partial && source?.content && result.openingRecoveryToken) {
        openingDrafts.set(parsed, { original: source.content, token: result.openingRecoveryToken })
      }
      noteDocumentSwapped()
      ctx.setDoc({
        parsed,
        filePath: result.hosted ? (result.hosted.path ?? null) : result.path,
        hosted: result.hosted,
        fileName: result.name,
        hash: result.hash,
        encrypted: result.encrypted,
      })
      performance.mark('open-v2:document:commit')
      committed = true
      // this tab's document was replaced: a password parked for the previous
      // unsaved draft is stale and must not encrypt this document's saves.
      // Done here, not in the main process's loadDocx — Review > Compare also
      // opens files without replacing the current document.
      discardStalePasswordIntents()
      ctx.setAiPanelKey((k) => k + 1)
      ctx.setDocCss(docStyleCss(parsed))
      ctx.setSection(openingSections?.defaultSection ?? readSectionSettings(parsed))
      ctx.setSections(openingSections?.sections ?? readSections(parsed))
      ctx.setSectionDirty(false)
      ctx.setPageColor(readPageColor(parsed))
      ctx.setPageColorDirty(false)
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
      ctx.setSourcesDirty(false)
      ctx.setZoteroDocumentData(parsed.zoteroDocumentData)
      ctx.setZoteroDocumentDataDirty(false)
      ctx.setThemeFonts(parsed.themeFonts ?? null)
      ctx.setThemeFontsDirty(false)
      ctx.setThemeColors(parsed.themeColors ?? null)
      ctx.setThemeColorsDirty(false)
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
      ctx.setCompareResult(null)
      // Recovery content still only exists in the autosave copy. Keep it dirty
      // until an explicit/automatic save lands it on the original path.
      ctx.dirtyRef.current = openedFileStartsDirty(result)
      // one status line per open: the Read Mode explanation outranks the rest
      if (tier === 'readOnly') {
        setFileStatus(ctx, (t) => t('appDocLargeReadOnly', { blocks: parsed.blocks.length }))
      } else if (tier === 'lite') {
        setFileStatus(ctx, (t) => t('appDocLargeSpellOff', { blocks: parsed.blocks.length }))
      } else {
        const missing = checkMissingFonts(docFonts)
        if (missing.length) {
          const names = missing
            .slice(0, 3)
            .map((m) => (m.substitute ? `${m.name} → ${m.substitute}` : m.name))
            .join(', ')
          setFileStatus(ctx, (t) =>
            t('appFontsMissing', { names: missing.length > 3 ? `${names}…` : names }),
          )
        } else setFileStatus(ctx, (t) => t('appOpenedFile', { name: result.name }))
      }
    })
    if (partial) {
      if (!hydration) throw new Error('Expected an authored opening projection')
      Object.assign(window, { __openingParseComplete: false })
      const openingEditor = ctx.editor!
      const openingNodes = openingEditor.state.doc.childCount
      const final = await complete
      Object.assign(window, { __openingParseComplete: true })
      performance.mark('open-v2:hydrate:full-received')
      if (!currentIntent() || openingEditor.isDestroyed) return 'superseded'
      const anchor = new Promise<void>((resolve) => {
        const root = document.querySelector('.editor-scroll') ?? document.body
        const watcher = new MutationObserver(check)
        function check() {
          if (currentIntent() && !openingEditor.isDestroyed) {
            const firstPage =
              openingEditor instanceof AuthoredEditor && openingEditor.nativeMounted
                ? openingEditor.view.dom
                : mountedDocumentPresentation(openingEditor)?.dom
            if (!firstPage?.querySelector('p')) return
          }
          watcher.disconnect()
          resolve()
        }
        watcher.observe(root, { subtree: true, childList: true })
        check()
      })
      await anchor
      await new Promise<void>((resolve) =>
        requestAnimationFrame(() => requestAnimationFrame(() => resolve())),
      )
      if (!currentIntent() || openingEditor.isDestroyed) return 'superseded'
      if (openTierFor(docWeight(final.blocks)) !== tier)
        throw new Error('The completed document falls outside its opening tier')
      const finalSections = readSections(final)
      if (
        JSON.stringify(finalSections) !== JSON.stringify(openingSections?.sections) ||
        JSON.stringify(readSectionSettings(final)) !==
          JSON.stringify(openingSections?.defaultSection)
      )
        throw new Error('The opening page setup differs from the complete document')
      const finalPM = blocksToPmDoc(final.blocks, finalSections, pmDocOptions(final))
      if (
        JSON.stringify(finalPM.content!.slice(0, openingNodes)) !== JSON.stringify(source!.content)
      )
        throw new Error('The opening projection differs from the complete document')
      performance.mark('open-v2:hydrate:validated')
      // Capture the last prefix revision before attaching the authoritative tail.
      const live = ctx.getLiveContext?.()
      if (live?.doc?.parsed === parsed) void flushOpeningRecovery(live)
      const { state } = openingEditor
      const tail = finalPM
        .content!.slice(openingNodes)
        .map((node) => openingEditor.schema.nodeFromJSON(node))
      performance.mark('open-v2:hydrate:dispatch')
      const append = state.tr
        .insert(state.doc.content.size, tail)
        .setMeta('addToHistory', false)
        .setMeta(PHASED_APPEND, true)
        .setMeta('preventUpdate', true)
        .setMeta(TRACK_IGNORE, true)
        .setMeta(TABLE_TRAILING_SKIP, true)
      openingEditor.view.dispatch(append)
      if (!openingEditor.state.doc.eq(append.doc))
        throw new Error('The document owner did not accept the remaining content')
      Object.assign(parsed, final)
      carryDocSeen(openingEditor, state.doc)
      ctx.setSections(finalSections)
      performance.mark('open-v2:hydrate:attached')
      hydration.complete()
      resumeStreamingText(openingEditor)
    }
    void getDocsHost().getRecentFiles().then(ctx.setRecent)
    return 'ok'
  } catch (err) {
    if (!currentIntent() || preparation?.signal.aborted) return 'superseded'
    // visible failure: the status-bar line alone is easy to miss under the start screen
    setFileStatus(ctx, (t) => t('appOpenFailed', { error: String(err) }))
    showToast(t('appOpenFailed', { error: String(err) }), 'error')
    const live = ctx.getLiveContext?.()
    if (live && hydration) {
      const draft = partialDraftOf(live)
      if (draft) {
        draft.failed = true
        void flushOpeningRecovery(live)
      }
    }
    return 'failed'
  } finally {
    try {
      if (preparingBody === preparation) preparingBody = undefined
      body?.discard()
      layout?.destroy()
    } finally {
      hydration?.fail()
      await finishResourceChange?.(committed)
    }
  }
}

async function systemLocale(): Promise<string> {
  try {
    return (await getDocsHost().getSystemLocale?.()) || navigator.language
  } catch {
    return navigator.language
  }
}

async function blankDocxBytes(): Promise<Uint8Array> {
  return buildBlankDocx({
    eastAsiaFont: defaultEastAsiaFontFor(getLang()),
    paperSize: paperSizeForLocale(await systemLocale()),
  })
}

/** new document from the built-in blank template (AI can then generate into it) */
export async function newFile(ctx: FileActionContext): Promise<boolean | undefined> {
  if (!ctx.editor || ctx.editor.isDestroyed) return
  preparingBody?.abort()
  const generation = ++openGeneration
  const host = getDocsDocumentHost()
  const currentNew = () =>
    generation === openGeneration && !ctx.editor!.isDestroyed && host === getDocsDocumentHost()
  let hosted: DocsHostedIdentity | undefined
  if (host) {
    assertDocumentOperation(host, 'new')
    if (!host.newDocument) throw new Error('The host does not provide new documents')
    const target = await host.newDocument()
    if (ctx.editor.isDestroyed || host !== getDocsDocumentHost() || generation !== openGeneration)
      return false
    if (!target) return false
    validateHostedIdentity(target)
    if (target.data) return (await loadFile(ctx, hostedOpenResult(target))) === 'ok'
    hosted = { ...target }
  }
  let finishResourceChange: ReturnType<typeof changeDocumentResources> | undefined
  let committed = false
  try {
    const bytes = await blankDocxBytes()
    const parsed = await parseDocx(bytes)
    if (!currentNew()) return
    cancelGroupedPrint()
    while (activePrintCapture()) await activePrintCapture()
    if (!currentNew()) return
    finishResourceChange = changeDocumentResources(ctx)
    setLazyMediaHashes([])
    const adopted = await adoptEmbeddedFonts(parsed.embeddedFonts)
    if (!adopted || !currentNew()) return
    setDocFontTable(parsed.fontTable)
    await prefetchFaces(collectDocFonts(parsed))
    await loadBundledStandIns(collectDocFonts(parsed))
    if (!currentNew()) return
    // a tail still streaming for the previous document must never land in this one
    cancelPhasedContent()
    const native = ctx.beforeDocumentReplace?.()
    if (native) ctx.editor = native
    if (!currentNew()) return
    commitDocumentState(ctx, () => {
      configureImportedEditor(ctx.editor!, parsed)
      applyDocumentGlobals(ctx.editor!, parsed)
      ctx.editor!.commands.setContent(
        blocksToPmDoc(parsed.blocks, readSections(parsed), pmDocOptions(parsed)) as never,
      )
      commentEndpoints(ctx.editor!.view, parsed.blocks)
      resetEditorHistory(ctx.editor!)
      focusDocumentStart(ctx.editor!)
      noteDocumentSwapped()
      ctx.setDoc({
        parsed,
        filePath: hosted?.path ?? null,
        fileName: hosted?.name ?? t('appUntitledDocx'),
        hash: hosted?.fileHash ?? '',
        isBlank: true,
        hosted,
      })
      committed = true
      // a very large document opened in Read Mode must not leave it on for the new one
      ctx.setReadMode(false)
      ctx.setLargeDocSpellOff(false)
      ctx.setDocLoading(false)
      // a fresh blank draft starts unencrypted: drop any pending password left by
      // the previous draft (its DocState, including the encrypted flag, is gone)
      discardStalePasswordIntents()
      ctx.setAiPanelKey((k) => k + 1)
      ctx.setDocCss(docStyleCss(parsed))
      ctx.setSection(readSectionSettings(parsed))
      ctx.setSections(readSections(parsed))
      ctx.setSectionDirty(false)
      ctx.setPageColor(readPageColor(parsed))
      ctx.setPageColorDirty(false)
      ctx.setHeader(null)
      ctx.setHeaderDirty(false)
      ctx.setFooter(null)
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
      ctx.setShowComments(true)
      ctx.setCommentPanelOpen(false)
      ctx.setCommentPopup(null)
      ctx.setComments([])
      ctx.setCommentsDirty(false)
      ctx.setWatermark(null)
      ctx.setWatermarkDirty(false)
      ctx.setWatermarkStyle(null)
      ctx.setWatermarkPicture(null)
      ctx.setInkAnnotations([])
      ctx.setInksDirty(false)
      ctx.setInkTool('select')
      ctx.setFootnotes(parsed.footnotes)
      ctx.setEndnotes(parsed.endnotes)
      ctx.setNotesDirty(false)
      ctx.setSources([])
      ctx.setSourcesDirty(false)
      ctx.setZoteroDocumentData(parsed.zoteroDocumentData)
      ctx.setZoteroDocumentDataDirty(false)
      ctx.setThemeFonts(parsed.themeFonts ?? null)
      ctx.setThemeFontsDirty(false)
      ctx.setThemeColors(parsed.themeColors ?? null)
      ctx.setThemeColorsDirty(false)
      ctx.setCommentComposing(false)
      ctx.setTrackChanges(false)
      ctx.setTrackRevisionsDirty(false)
      ctx.setProtection(null)
      ctx.setProtectionDirty(false)
      ctx.setWriteProtection(null)
      ctx.setWriteProtectionDirty(false)
      ctx.setRemovePersonalInfo(false)
      ctx.setRemovePersonalInfoDirty(false)
      ctx.onWriteProtectionLoaded(null)
      ctx.setCompareResult(null)
      ctx.dirtyRef.current = false
      // same rule as the first render, so the "open in new documents" setting holds for Cmd+N too
      ctx.setShowAi(aiPanelInitiallyOpen('aidocs.showAi'))
      setFileStatus(ctx, (t) => t('appNewDocCreated'))
    })
    return true
  } catch (err) {
    if (generation !== openGeneration) return
    setFileStatus(ctx, (t) => t('appNewFailed', { error: String(err) }))
    return false
  } finally {
    await finishResourceChange?.(committed)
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
export async function suggestedSaveAsName(
  ctx: FileActionContext,
  suggestFileName: (input: { content: string }) => Promise<string>,
): Promise<string> {
  const { editor } = ctx
  if (!editor) return ''
  const stem = await suggestFileName({ content: modelTextOfDocument(editor) })
  // a full file name, extension and all, because this is what the save dialog takes
  return docxNameFromStem(stem) ?? ''
}

/** Serializable inputs for the same save plan used by ordinary saves and
 * recovery. Body-derived changes are resolved after the authoritative tail exists. */
function captureDocumentSave(ctx: FileActionContext) {
  return {
    sections: [...new Set([...ctx.sectionsDirty, ...ctx.pgNumDirtySections])].flatMap((index) => {
      const section = ctx.sections[index]
      return section?.sectPrXml && index !== ctx.sections.length - 1
        ? [{ section, pageNumberChanged: ctx.pgNumDirtySections.includes(index) }]
        : []
    }),
    numbering: ctx.numberingDirty ? ctx.pendingNumbering : undefined,
    annotations: ctx.inksDirty || ctx.inkAnnotations.length ? ctx.inkAnnotations : undefined,
    options: {
      pageCount: ctx.pageCount,
      section: ctx.sectionDirty && ctx.section ? ctx.section : undefined,
      sectionStartType: ctx.trailingStartType ?? undefined,
      pgNumType: ctx.pgNumEdit ?? undefined,
      ...hfSaveOptions(
        ctx.headerFooterState ?? {
          sections: ctx.sections,
          edits: ctx.sectionHfEdits,
          links: ctx.hfLinks,
        },
      ),
      defaultFonts: ctx.defaultFonts,
      styleUpserts:
        Object.keys(ctx.styleUpserts).length > 0 ? Object.values(ctx.styleUpserts) : undefined,
      pageColor: ctx.pageColorDirty ? ctx.pageColor : undefined,
      titlePg: ctx.titlePgDirty ? ctx.titlePg : undefined,
      evenAndOddHeaders: ctx.evenOddHfDirty ? ctx.evenOddHf : undefined,
      mirrorMargins: ctx.mirrorMarginsDirty ? ctx.mirrorMargins : undefined,
      trackRevisions: ctx.trackRevisionsDirty ? ctx.trackChanges : undefined,
      comments: ctx.commentsDirty ? ctx.comments : undefined,
      protection: ctx.protectionDirty ? ctx.protection : undefined,
      writeProtection: ctx.writeProtectionDirty ? ctx.writeProtection : undefined,
      removePersonalInfo: ctx.removePersonalInfoDirty ? ctx.removePersonalInfo : undefined,
      watermark: ctx.watermarkDirty
        ? (ctx.watermarkPicture ??
          (ctx.watermark ? { text: ctx.watermark, ...(ctx.watermarkStyle ?? {}) } : null))
        : undefined,
      footnotes: ctx.notesDirty ? ctx.footnotes : undefined,
      endnotes: ctx.notesDirty ? ctx.endnotes : undefined,
      sources: ctx.sourcesDirty ? ctx.sources : undefined,
      zoteroDocumentData: ctx.zoteroDocumentDataDirty ? ctx.zoteroDocumentData : undefined,
      themeFonts: ctx.themeFontsDirty && ctx.themeFonts ? ctx.themeFonts : undefined,
      themeColors: ctx.themeColorsDirty && ctx.themeColors ? ctx.themeColors : undefined,
    } satisfies SaveOptions,
  }
}

type DocumentSaveInputs = ReturnType<typeof captureDocumentSave>

async function encodeDocument(
  parsed: ParsedDocFull,
  pmJson: PmNode,
  snapshot: DocumentSaveInputs,
  present?: FileActionContext['withForegroundOutput'],
): Promise<Uint8Array> {
  const plan = pmDocToSavePlan(pmJson, parsed.blocks)
  // chart data edits patch the chart's own zip part, not the body XML
  const partXml: Record<string, string> = {}
  const partBinary: Record<string, string> = {}
  for (const { partPath, patch } of plan.chartPatches) {
    const originalPart = parsed.extras.chartParts[partPath]
    if (originalPart) {
      const patchedXml = patchChartPartXml(originalPart, patch)
      partXml[partPath] = patchedXml
      // Also update the embedded workbook so Word's "Edit Data" shows correct data
      const wbPath = await findChartWorkbookPath(parsed.internal.originalBytes, partPath)
      if (wbPath) {
        const existingBase64 = await readDocxPartBase64(parsed.internal.originalBytes, wbPath)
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
  const rewrites = new Map<number, SectPrRewrite>()
  for (const { section, pageNumberChanged } of snapshot.sections) {
    const block = parsed.blocks.find((item) => item.docxIndex === section.lastBlockIndex)
    if (!block?.originalXml || !section.sectPrXml) continue
    let sectPr = applySectionSettings(section.sectPrXml, section.settings)
    sectPr = applySectionStartType(sectPr, section.startType)
    sectPr = applyTitlePg(sectPr, section.titlePg)
    if (pageNumberChanged) {
      sectPr = applyPageNumType(sectPr, section.pageNumberFmt, section.pageNumberStart)
    }
    rewrites.set(section.lastBlockIndex, {
      from: section.sectPrXml,
      to: sectPr,
      originalXml: block.originalXml,
    })
  }
  const saveBlocks = rewrites.size
    ? applySectPrRewrites(plan.saveBlocks, plan.saveBlockIndexByDocx, rewrites)
    : plan.saveBlocks
  // Ink must travel with a regenerated anchor paragraph, even when unchanged.
  const encode = () =>
    saveDocx(parsed, saveBlocks, {
      ...snapshot.options,
      newPictures: Object.keys(plan.newPictures).length ? plan.newPictures : undefined,
      trailingSectPrChange: plan.trailingSectPrChange,
      numbering: snapshot.numbering
        ? pruneUnreferencedNumbering(snapshot.numbering, pmJson)
        : undefined,
      partXml: Object.keys(partXml).length ? partXml : undefined,
      partBinary: Object.keys(partBinary).length ? partBinary : undefined,
      inks: snapshot.annotations
        ? buildInkImages(snapshot.annotations, plan.saveBlockIndexByDocx)
        : undefined,
    })
  return present?.(encode) ?? encode()
}

interface OpeningRecovery {
  version: 1
  count: number
  original: string
  content: PmNode[]
  held?: HeldText
  document: DocumentSaveInputs
}

interface OpeningDraft {
  original: PmNode[]
  token: string
  fingerprint?: Promise<string>
  enqueued?: boolean
  failed?: boolean
  previous?: { data: string; write: Promise<boolean> }
}

const openingDrafts = new WeakMap<ParsedDocFull, OpeningDraft>()

function partialDraftOf(ctx?: FileActionContext): OpeningDraft | undefined {
  const parsed = ctx?.doc?.parsed
  if (parsed?.extras.openingSections) return openingDrafts.get(parsed)
}

export function openingRecoveryStatus(ctx: FileActionContext) {
  const draft = partialDraftOf(ctx)
  return draft?.failed ? 'failed' : draft ? 'loading' : undefined
}

async function openingFingerprint(nodes: PmNode[]): Promise<string> {
  const bytes = new TextEncoder().encode(JSON.stringify(nodes))
  const hash = await crypto.subtle.digest('SHA-256', bytes)
  return Array.from(new Uint8Array(hash), (byte) => byte.toString(16).padStart(2, '0')).join('')
}

async function restoreOpeningRecovery(
  parsed: ParsedDocFull,
  bytes: ArrayBuffer,
  schema: Editor['schema'],
) {
  const recovery = JSON.parse(new TextDecoder().decode(bytes)) as OpeningRecovery
  if (
    recovery.version !== 1 ||
    !Number.isSafeInteger(recovery.count) ||
    recovery.count < 1 ||
    !Array.isArray(recovery.content) ||
    !recovery.document
  ) {
    throw new Error('Invalid opening recovery document')
  }
  const source = blocksToPmDoc(parsed.blocks, readSections(parsed), pmDocOptions(parsed))
  const original = source.content?.slice(0, recovery.count)
  if (
    !original ||
    original.length !== recovery.count ||
    (await openingFingerprint(original)) !== recovery.original
  ) {
    throw new Error('The document no longer matches the opening recovery copy')
  }
  let body: PmNode = {
    ...source,
    content: [...recovery.content, ...source.content!.slice(recovery.count)],
  }
  if (recovery.held) {
    const state = EditorState.create({ doc: schema.nodeFromJSON(body) })
    body = insertStreamingText(state, recovery.held).doc.toJSON() as PmNode
  }
  return encodeDocument(parsed, body, recovery.document)
}

/** Coalesce writes outside the input handler. The close guard can flush the
 * same snapshot and await the native acknowledgement before destroying a tab. */
export function hasQueuedOpeningInput(ctx: FileActionContext): boolean {
  return Boolean(
    partialDraftOf(ctx) && ctx.editor && !ctx.editor.isDestroyed && heldStreamingText(ctx.editor),
  )
}

export function queueOpeningRecovery(ctx: FileActionContext): void {
  const draft = partialDraftOf(ctx)
  if (!draft || draft.enqueued || (!isDocDirty(ctx) && !hasQueuedOpeningInput(ctx))) return
  draft.enqueued = true
  setTimeout(() => {
    draft.enqueued = false
    const live = ctx.getLiveContext?.() ?? ctx
    if (partialDraftOf(live) === draft) void flushOpeningRecovery(live)
  })
}

export function flushOpeningRecovery(ctx: FileActionContext): Promise<boolean> {
  const { doc, editor } = ctx
  const draft = partialDraftOf(ctx)
  if (
    !draft ||
    !doc?.filePath ||
    !editor ||
    editor.isDestroyed ||
    editor.view.composing ||
    hasActiveDocumentDraft(editor)
  ) {
    return Promise.resolve(false)
  }
  const held = heldStreamingText(editor)
  if (!held && !isDocDirty(ctx)) return Promise.resolve(false)
  const content = (editor.getJSON() as PmNode).content ?? []
  const document = captureDocumentSave(ctx)
  const data = JSON.stringify({ content, held, document })
  if (draft.previous?.data === data) return draft.previous.write
  const path = doc.filePath
  const host = getDocsHost()
  draft.fingerprint ??= openingFingerprint(draft.original)
  const write = draft.fingerprint
    .then(async (original) => {
      const snapshot: OpeningRecovery = {
        ...(JSON.parse(data) as Pick<OpeningRecovery, 'content' | 'held' | 'document'>),
        version: 1,
        count: draft.original.length,
        original,
      }
      const bytes = new TextEncoder().encode(JSON.stringify(snapshot))
      return (await host.writeOpeningRecovery?.(path, draft.token, bytes.buffer))?.ok === true
    })
    .catch(() => false)
    .then((ok) => {
      if (!ok && draft.previous?.write === write) draft.previous = undefined
      return ok
    })
  draft.previous = { data, write }
  return write
}

/**
 * Serialize the current editor/document state to .docx bytes — the shared
 * serialization half of save(); no dialogs, no state changes. Also used for
 * crash-recovery copies.
 *
 * `pmOverride` serializes a document of the caller's making instead of the
 * live one: the mail merge writes the template with one record's values in it,
 * and the rest of the save (the sections, the headers, the pictures) is the
 * save the document would get anyway.
 */
export async function buildDocBytes(
  ctx: FileActionContext,
  pmOverride?: PmNode,
): Promise<Uint8Array | null> {
  if (ctx.editor && hasActiveDocumentDraft(ctx.editor)) return null
  const generation = docGeneration
  if (ctx.settleFontSettings) ctx = await ctx.settleFontSettings()
  if (docGeneration !== generation) return null
  const { doc, editor } = ctx
  if (!doc || !editor || doc.parsed.extras.openingSections) return null
  const pmJson =
    pmOverride ??
    (ctx.documentForSave && ctx.dirtyRef.current
      ? ((await ctx.documentForSave(editor.state)).toJSON() as PmNode)
      : (editor.getJSON() as PmNode))
  if (docGeneration !== generation) return null
  const snapshot = captureDocumentSave(ctx)
  const bytes = await encodeDocument(doc.parsed, pmJson, snapshot, ctx.withForegroundOutput)
  if (docGeneration !== generation || hasActiveDocumentDraft(editor)) return null
  return bytes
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
export async function writeRecoveryCopy(ctx: FileActionContext): Promise<boolean> {
  // Managed storage owns recovery policy; a pathless object is not an unsaved local file.
  if (getDocsDocumentHost()) return false
  const { doc, editor } = ctx
  if (!doc || !editor || hasActiveDocumentDraft(editor) || ctx.saveInFlightRef.current) return false
  if (doc.parsed.extras.openingSections) return flushOpeningRecovery(ctx)
  if (!isDocDirty(ctx)) return false
  // Ordinary phased DOM mounting still waits for the complete model.
  if (isPhasedContentPending()) return false
  if (!doc.filePath) {
    if (isBlankDocument(editor)) return false
    if (editor.view.composing) return false
    const active = document.activeElement as HTMLElement | null
    if (active?.closest('td[contenteditable], .doc-textbox')) return false
    return save(ctx, false, true)
  }
  try {
    const bytes = await buildDocBytes(ctx)
    if (!bytes) return false
    const buffer = bytes.buffer.slice(
      bytes.byteOffset,
      bytes.byteOffset + bytes.byteLength,
    ) as ArrayBuffer
    return (await getDocsHost().writeRecoveryCopy(doc.filePath, buffer)).ok
  } catch {
    return false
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
  const services = getDocsHost()
  const throughRevision = services.docPasswordIntentRevision()
  void runSerializedSave(
    async () => {
      await services.discardDocPasswordIntents(await throughRevision)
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
): Promise<boolean> {
  const host = getDocsDocumentHost()
  if (
    host &&
    (host.capabilities?.[saveAs ? 'saveAs' : 'save'] === false || ctx.doc?.hosted?.readOnly)
  ) {
    explicitTarget?.onError?.('The host does not permit this save', 'permission_denied')
    return Promise.resolve(false)
  }
  const draftSettled = () => {
    if (!ctx.editor || !hasActiveDocumentDraft(ctx.editor)) return true
    const message = t('appDocumentDraftPending')
    explicitTarget?.onError?.(message, 'invalid_input')
    if (!auto) setFileStatus(ctx, (t) => t('appDocumentDraftPending'))
    return false
  }
  if (!draftSettled()) return Promise.resolve(false)
  // A save arriving mid-flight waits for the current one instead of failing.
  // Reuse the finished pass only when it left nothing behind — judged by the
  // composite dirty check (header/section/theme edits do not set dirtyRef), plus
  // in-flight edit/password races. A pass that left anything runs its own pass;
  // saveOnce resolves a stale pathless snapshot via pathlessDocSavedPath, so
  // the retry can no longer create a duplicate file.
  const generation = docGeneration
  return runSerializedSave(
    async () => {
      const settled = ctx.settleFontSettings ? await ctx.settleFontSettings() : ctx
      if (docGeneration !== generation || !draftSettled()) return false
      return saveOnce(settled, saveAs, auto, newDocName, explicitTarget)
    },
    // an explicit MCP target must always write, never reuse an earlier pass
    () =>
      draftSettled() &&
      !saveAs &&
      !explicitTarget &&
      !ctx.saveIncompleteRef.current &&
      !isDocDirty(ctx),
  )
}

/** an MCP-driven explicit output target: write to this absolute path, no dialog */
export interface ExplicitSaveTarget {
  path: string
  overwrite: boolean
  /** receives the main process's reason when the write is refused */
  onError?: (message: string, code?: DocsErrorCode) => void
  /** A lost host response must not be reported as a guaranteed absence of file writes. */
  onEffect?: (effect: 'writing' | 'written' | 'refused', path?: string) => void
}

/** The single result adapter for live-runtime saves and a newly created Word view. */
export async function saveExplicit(
  ctx: FileActionContext,
  { path, overwrite }: { path: string; overwrite: boolean },
): Promise<DocsSaveOutcome> {
  let error = ''
  let errorCode: DocsErrorCode | undefined
  const effect: { current: 'none' | 'writing' | 'written' | 'refused' } = { current: 'none' }
  let actualPath = ctx.doc?.hosted ? undefined : path
  const ok = await save(ctx, false, true, undefined, {
    path,
    overwrite,
    onError: (reason, code) => {
      error = reason
      errorCode = code
    },
    onEffect: (next, committedPath) => {
      effect.current = next
      if (committedPath !== undefined) actualPath = committedPath
    },
  })
  const pending = !ok || ctx.saveIncompleteRef.current
  return {
    ok: ok && !pending,
    ...(actualPath ? { path: actualPath } : {}),
    pending,
    committed: effect.current === 'written' ? true : effect.current === 'writing' ? null : false,
    ...(pending
      ? {
          error:
            error ||
            (ok
              ? 'The snapshot was saved, but newer document changes remain unsaved'
              : 'The document could not be saved'),
          errorCode: ok ? ('stale_target' as const) : (errorCode ?? ('host_failure' as const)),
        }
      : {}),
  }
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
  const readOnly = readOnlyHtmlError(html)
  if (readOnly) throw new Error(readOnly)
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
): Promise<DocsSaveOutcome | undefined> {
  const { editor, doc } = ctx
  if (!editor || !doc) return
  const nodes = aiDocContentNodes(content.html)
  if (nodes.length > 0) {
    replaceBlockRange(editor, 0, editor.state.doc.childCount - 1, nodes)
    // the document is born with this content: undo must not reach back to empty
    resetEditorHistory(editor)
  }
  if (content.targetPath) return saveExplicit(ctx, { path: content.targetPath, overwrite: false })
  await save(ctx, false, true, `${content.title}.docx`)
}

async function saveOnce(
  ctx: FileActionContext,
  saveAs: boolean,
  auto: boolean,
  newDocName?: string,
  explicitTarget?: ExplicitSaveTarget,
): Promise<boolean> {
  const { doc, editor } = ctx
  if (!doc || !editor || editor.isDestroyed) return false
  ctx.saveInFlightRef.current = true
  ctx.saveIncompleteRef.current = false
  try {
    // a mid-stream save would serialize (and write) a truncated document
    const generation = docGeneration
    const documentHost = getDocsDocumentHost()
    await waitForFullContent()
    // the wait ended because another document replaced this one: nothing to write
    if (docGeneration !== generation) return false
    // flush pending in-place table cell / textbox edits into the PM doc first
    window.dispatchEvent(new Event('ai-docs-commit-tables'))
    // identity snapshot: detects edits that arrive while the save is in flight
    const fontSettingsVersion = ctx.fontSettingsVersionRef?.current
    const docSnapshot = editor.state.doc
    const stateSnapshot = ctx.getDocumentStateVersion?.()
    const targetState = ctx.getTargetStateVersion ? ctx.getTargetStateVersion() : stateSnapshot
    const bytes = await buildDocBytes(ctx)
    if (!bytes) return false
    if (
      editor.isDestroyed ||
      docGeneration !== generation ||
      documentHost !== getDocsDocumentHost()
    )
      return false
    const buffer = bytes.buffer.slice(
      bytes.byteOffset,
      bytes.byteOffset + bytes.byteLength,
    ) as ArrayBuffer
    // a pathless snapshot may belong to a document that an earlier queued pass
    // already landed on disk — overwrite that file instead of creating another
    let savedPath = doc.filePath ?? pathlessDocSavedPath
    let savedIdentity = doc.hosted
    let passwordIntentPending = false
    let fullBytes: Uint8Array | undefined
    if (doc.hosted) {
      const host = getDocsDocumentHost()
      if (!host?.saveDocument) throw new Error('The host does not provide document saving')
      assertDocumentOperation(host, saveAs ? 'saveAs' : 'save')
      if (doc.hosted.readOnly) throw new Error('The hosted document is read-only')
      explicitTarget?.onEffect?.('writing')
      const result = await host.saveDocument({
        document: { ...doc.hosted },
        data: buffer,
        kind: saveAs ? 'saveAs' : 'save',
        auto,
        ...(doc.hosted.fileHash ? { expectedHash: doc.hosted.fileHash } : {}),
        ...(explicitTarget
          ? { requestedPath: explicitTarget.path, overwrite: explicitTarget.overwrite }
          : {}),
      })
      const committedPath = result.document?.path ?? result.path
      if (!result.ok || result.committed !== true || result.pending) {
        explicitTarget?.onEffect?.(
          result.committed === true
            ? 'written'
            : result.committed === false
              ? 'refused'
              : 'writing',
          result.committed === true ? committedPath : undefined,
        )
        explicitTarget?.onError?.(
          result.error ?? 'The host did not commit the document',
          result.errorCode,
        )
        if (result.error)
          setFileStatus(ctx, (t) => t('appSaveFailed', { error: result.error ?? '' }))
        return false
      }
      explicitTarget?.onEffect?.('written', committedPath)
      if (explicitTarget && committedPath !== explicitTarget.path) {
        explicitTarget.onError?.(
          'The host did not commit the requested file target',
          'host_failure',
        )
        return false
      }
      if (saveAs && (typeof result.adopt !== 'boolean' || (result.adopt && !result.document))) {
        setFileStatus(ctx, (t) =>
          t('appSaveFailed', {
            error: 'The host must explicitly adopt an identified copy or export without switching',
          }),
        )
        return false
      }
      // Exporting a copy must not mark the current object saved or change its identity.
      if (saveAs && result.adopt === false) return true
      if (result.document) {
        validateHostedIdentity(result.document)
        savedIdentity = { ...result.document }
      }
      savedPath = savedIdentity?.path ?? null
    } else if (getDocsDocumentHost()) {
      throw new Error('The current document has no hosted identity')
    } else if (explicitTarget) {
      // MCP-driven explicit output: no dialog, no derived name — always write to
      // the caller's path (overwrite policy is enforced in the main process).
      explicitTarget.onEffect?.('writing')
      const result = await getDocsHost().saveDocxTo(
        explicitTarget.path,
        buffer,
        explicitTarget.overwrite,
        doc.filePath,
      )
      if (!result.ok) {
        if (result.committed === true) explicitTarget.onEffect?.('written')
        else if (result.committed === false) explicitTarget.onEffect?.('refused')
        setFileStatus(ctx, (t) => t('appSaveFailed', { error: result.error ?? '' }))
        showToast(t('appSaveFailed', { error: result.error ?? '' }), 'error')
        explicitTarget.onError?.(result.error ?? '', result.errorCode)
        return false
      }
      explicitTarget.onEffect?.('written')
      savedPath = result.path!
      passwordIntentPending = result.passwordIntentPending === true
      if (result.dataUrl) fullBytes = await fetchDocBytes(result.dataUrl)
      if (!doc.filePath) pathlessDocSavedPath = savedPath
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
        ? await getDocsHost().saveDocxAs(
            dialogNameFor(newDocName, autoName, doc.fileName),
            buffer,
            doc.filePath,
          )
        : await getDocsHost().saveDocxNew(dialogNameFor(newDocName, autoName, doc.fileName), buffer)
      if (!result.ok) {
        if (result.error) {
          setFileStatus(ctx, (t) => t('appSaveFailed', { error: result.error ?? '' }))
          if (!auto) showToast(t('appSaveFailed', { error: result.error ?? '' }), 'error')
        }
        return false
      }
      savedPath = result.path!
      passwordIntentPending = result.passwordIntentPending === true
      if (result.dataUrl) fullBytes = await fetchDocBytes(result.dataUrl)
      if (!doc.filePath) pathlessDocSavedPath = savedPath
    } else {
      const result = await getDocsHost().saveDocx(savedPath, buffer, auto)
      if (!result.ok) {
        // external-modified: the main process already prompted (or the autosave
        // deferred to a manual save) — stay dirty, no second dialog/error banner
        if (result.reason !== 'external-modified') {
          setFileStatus(ctx, (t) => t('appSaveFailed', { error: result.error ?? '' }))
          if (!auto) showToast(t('appSaveFailed', { error: result.error ?? '' }), 'error')
        }
        return false
      }
      passwordIntentPending = result.passwordIntentPending === true
      if (result.dataUrl) fullBytes = await fetchDocBytes(result.dataUrl)
    }
    // parse before the identity check: a document opened during this await must not be rewritten
    const reparsed = await parseDocxOffThread(fullBytes ?? bytes)
    // A rebase installs its media and font table too. Let the candidate finish,
    // then recheck identity before touching the committed document's resources.
    while (changingResources) await changingResources
    // The write belongs to the old document; never attach its path or state to a replacement.
    if (
      docGeneration !== generation ||
      editor.isDestroyed ||
      documentHost !== getDocsDocumentHost()
    )
      return true
    if (
      editor.state.doc !== docSnapshot ||
      ctx.getDocumentStateVersion?.() !== stateSnapshot ||
      passwordIntentPending ||
      ctx.fontSettingsVersionRef?.current !== fontSettingsVersion
    ) {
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
              hosted: savedIdentity,
              fileName: savedIdentity?.name ?? savedPath?.split(/[\\/]/).pop() ?? prev.fileName,
            }
          : prev,
      )
      const time = new Date().toLocaleTimeString()
      setFileStatus(ctx, (t) => (auto ? t('appAutoSavedAt', { time }) : t('appSaved')))
      // No success toast: the doc is still dirty (state raced the save), and the
      // close-guard's saveUntilPersisted retries would repeat it on every pass —
      // the converging complete save below toasts once.
      return true
    }
    let rebased = false
    commitDocumentState(ctx, () => {
      // Reload from saved bytes so docxIndex anchors point at the new file.
      setLazyMediaHashes(reparsed.extras.lazyMediaHashes)
      setDocFontTable(reparsed.fontTable)
      configureImportedEditor(editor, reparsed)
      applyDocumentGlobals(editor, reparsed)
      const rebasedPm = blocksToPmDoc(
        reparsed.blocks,
        readSections(reparsed),
        pmDocOptions(reparsed),
      )
      let unchanged = false
      try {
        const saved = editor.schema.nodeFromJSON(rebasedPm)
        unchanged =
          editor.state.doc.eq(saved) || rebaseSavedAttributes(editor, saved, reparsed.blocks)
      } catch {
        /* unrepresentable → rewrite */
      }
      rebased = unchanged
      // Equal doc: skip the rewrite so undo history, caret and scroll survive.
      if (!unchanged) {
        // The caret's marks — the ribbon's font/size live here as storedMarks and
        // apply to whatever is typed next. setContent replaces the doc, so they
        // have to travel with the selection or an autosave silently drops the
        // font the user just picked (genoffice#2004). Both are read live, not
        // before the await: a font chosen or a caret moved during the save must
        // win, and the marks must belong to the position they are restored at.
        const selectionPos = editor.state.selection.from
        const caretMarks = caretMarksSnapshot(editor)
        // Rebase saved anchors without recording the reload as a user edit.
        editor
          .chain()
          .setMeta(TRACK_IGNORE, true)
          .setContent(rebasedPm as never)
          .run()
        commentEndpoints(editor.view, reparsed.blocks)
        resetEditorHistory(editor)
        const chain = editor
          .chain()
          .setTextSelection(Math.min(selectionPos, editor.state.doc.content.size))
        if (!auto) chain.scrollIntoView()
        chain.run()
        restoreMarksAfterDocRewrite(editor, caretMarks)
      }
      ctx.setDocCss(docStyleCss(reparsed))
      ctx.setDoc((prev) =>
        prev
          ? {
              ...prev,
              parsed: reparsed,
              filePath: savedPath,
              hosted: savedIdentity,
              fileName: savedIdentity?.name ?? savedPath?.split(/[\\/]/).pop() ?? prev.fileName,
            }
          : prev,
      )
      ctx.setSection(readSectionSettings(reparsed))
      ctx.setSections(readSections(reparsed))
      ctx.setSectionDirty(false)
      ctx.setPageColor(readPageColor(reparsed))
      ctx.setPageColorDirty(false)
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
      resetCrossDocEditState(ctx)
      ctx.setHfVariantsDirty([])
      ctx.setTitlePg(reparsed.titlePg ?? false)
      ctx.setTitlePgDirty(false)
      ctx.setEvenOddHf(reparsed.evenAndOddHeaders ?? false)
      ctx.setEvenOddHfDirty(false)
      ctx.setMirrorMargins(reparsed.mirrorMargins ?? false)
      ctx.setMirrorMarginsDirty(false)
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
      ctx.setSourcesDirty(false)
      ctx.setZoteroDocumentData(reparsed.zoteroDocumentData)
      ctx.setZoteroDocumentDataDirty(false)
      ctx.setThemeFonts(reparsed.themeFonts ?? null)
      ctx.setThemeFontsDirty(false)
      ctx.setThemeColors(reparsed.themeColors ?? null)
      ctx.setThemeColorsDirty(false)
      ctx.setProtection(reparsed.protection)
      ctx.setProtectionDirty(false)
      // no onWriteProtectionLoaded here: saving must not re-lock the session
      ctx.setWriteProtection(reparsed.writeProtection)
      ctx.setWriteProtectionDirty(false)
      ctx.setRemovePersonalInfo(reparsed.removePersonalInfo)
      ctx.setRemovePersonalInfoDirty(false)
      ctx.dirtyRef.current = false
    })
    // Only our exact generated snapshot is a trusted persistence rebase. A host
    // returning different bytes may have changed authored content. Publish after
    // the synchronous commit so readers see the new stores, and carry only
    // baselines that already observed the source state, including autosave readers.
    if (
      rebased &&
      ctx.getDocumentStateVersion &&
      (!fullBytes ||
        (fullBytes.length === bytes.length && fullBytes.every((byte, i) => byte === bytes[i])))
    ) {
      const savedState = ctx.getDocumentStateVersion()
      carryDocSeen(editor, docSnapshot, {
        before: stateSnapshot,
        after: savedState,
        keepsTargets:
          !saveAs &&
          doc.hosted?.id === savedIdentity?.id &&
          sameSaveTargetBody(docSnapshot, editor.state.doc) &&
          sameSaveValue(
            targetState,
            ctx.getTargetStateVersion ? ctx.getTargetStateVersion() : savedState,
          ),
      })
    }
    const time = new Date().toLocaleTimeString()
    setFileStatus(ctx, (t) => (auto ? t('appAutoSavedAt', { time }) : t('appSaved')))
    if (!auto) showToast(t('appSaved'))
    return true
  } catch (err) {
    explicitTarget?.onError?.(String(err))
    setFileStatus(ctx, (t) => t('appSaveFailed', { error: String(err) }))
    if (!auto) showToast(t('appSaveFailed', { error: String(err) }), 'error')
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
  void openPagePreview(ctx, true)
}

function authoredOutputState(ctx: FileActionContext): EditorState | undefined {
  if (!(ctx.editor instanceof AuthoredEditor) || ctx.editor.nativeMounted) return
  window.dispatchEvent(new Event('ai-docs-commit-tables'))
  return ctx.editor.state
}

function nativeTocOutputState(ctx: Pick<FileActionContext, 'editor' | 'dirtyRef'>) {
  const editor = ctx.editor
  if (
    !editor ||
    (editor instanceof AuthoredEditor && !editor.nativeMounted) ||
    !editor.view.dom.querySelector('.doc-toc-page')
  )
    return
  // An active protected cell can still hold the first edit outside the PM model.
  window.dispatchEvent(new Event('ai-docs-commit-tables'))
  if (
    ctx.dirtyRef.current ||
    Array.from(editor.view.dom.querySelectorAll('.doc-toc-page')).some(
      (page) => !page.textContent?.trim() || page.closest('[data-toc-live]'),
    )
  )
    return editor.state
}

function pagedOutputState(ctx: FileActionContext) {
  return authoredOutputState(ctx) ?? nativeTocOutputState(ctx)
}

export async function openPagePreview(ctx: FileActionContext, print = false): Promise<void> {
  if (!ctx.doc || !canOutputDocument(ctx)) return
  if (print && document.querySelector('.print-dialog')) return
  if (isPhasedContentPending()) {
    const generation = currentDocGeneration()
    await waitForFullContent()
    if (
      currentDocGeneration() !== generation ||
      ctx.doc.parsed.extras.openingSections ||
      !canOutputDocument(ctx)
    )
      return
  }
  if (activePrintCapture() || ctx.pendingMixedExportRef.current) {
    setFileStatus(ctx, (t) => t('appExportingPdf'))
    return
  }
  const alreadyOpen = !!document.querySelector('.pagination-preview')
  const state = pagedOutputState(ctx)
  if (!alreadyOpen || state || ctx.previewIsStale?.())
    ctx.setShowPagePreview(true, state, print && !alreadyOpen)
  if (print) {
    if (!alreadyOpen) ctx.printAutoOpenedPreviewRef.current = true
    ctx.setShowPrintDialog(true)
  }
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

type PageBatch = { w: number; h: number; indices: number[] }
type ImageOutput = {
  capture(
    batch: PageBatch,
    scale: number,
    total: number,
  ): Promise<{ ok: boolean; error?: string; base64?: never }>
  finish(): Promise<void>
  discard(): Promise<void>
}

// Retain the fallback as a translatable notice when an open preview outlives a language change.
class PrintGroupFailed extends Error {
  constructor() {
    super(t('appPrintGroupFailed'))
  }
}

async function capturePrintBatches(
  pages: HTMLElement[],
  batches: PageBatch[],
  scale: number,
  job?: { mount?: RenderPrintPages; signal: AbortSignal },
  record?: (sheets: HTMLElement[]) => void,
  images?: ImageOutput,
): Promise<string[]> {
  const parts: string[] = []
  // every printToPDF flips the whole document between print and screen media;
  // data-pv-exporting parks the covered editor's subtree layout for the export's
  // duration so each flip only relays out the group's own pages (hundreds of
  // table-heavy pages otherwise stall Chromium's print for minutes per chunk)
  const appRoot = document.querySelector('.app')
  // Parking the toolbar temporarily enlarges the editor viewport. Chromium
  // clamps its scroll offset at the document end even behind the preview.
  const scroller = appRoot?.querySelector<HTMLElement>('.editor-scroll')
  const position = scroller && { top: scroller.scrollTop, left: scroller.scrollLeft }
  appRoot?.setAttribute('data-pv-exporting', '')
  try {
    appRoot?.dispatchEvent(new Event(PRINT_CANVAS_PARKED))
    const queue = [...batches]
    while (queue.length) {
      const { w, h, indices } = queue.shift()!
      const visible = new Set(indices)
      pages.forEach((el, i) => {
        el.classList.toggle('pv-print-skip', !visible.has(i))
        el.classList.toggle('pv-print-tail', i === indices[indices.length - 1])
      })
      if (job?.mount) await job.mount(indices, job.signal, activePrintCapture())
      job?.signal.throwIfAborted()
      const part = images
        ? await images.capture({ w, h, indices }, scale, pages.length)
        : await getDocsHost().printPdfBuffer(w, h, scale)
      job?.signal.throwIfAborted()
      if (part.ok && images) continue
      if (part.ok && part.base64) {
        record?.(indices.map((i) => pages[i]))
        parts.push(part.base64)
      } else if (indices.length > 1) {
        // Chromium can reject a heavy batch. Retry smaller batches in page order.
        const half = Math.ceil(indices.length / 2)
        queue.unshift(
          { w, h, indices: indices.slice(0, half) },
          { w, h, indices: indices.slice(half) },
        )
      } else {
        throw part.error == null ? new PrintGroupFailed() : new Error(part.error)
      }
    }
    return parts
  } finally {
    appRoot?.removeAttribute('data-pv-exporting')
    if (scroller && position) scroller.scrollTo({ ...position, behavior: 'instant' })
    pages.forEach((page) => page.classList.remove('pv-print-skip', 'pv-print-tail'))
    appRoot?.dispatchEvent(new Event(PRINT_CANVAS_RESUMED))
  }
}

export async function capturePrinterPages(
  pages: HTMLElement[],
  selected: number[],
  paper: PrintPaper,
  scale: number,
  job: { mount?: RenderPrintPages; signal: AbortSignal },
): Promise<string[]> {
  const batches: PageBatch[] = []
  let widest = 0
  for (const index of selected) widest = Math.max(widest, parseFloat(pages[index].style.width))
  for (let i = 0; i < selected.length; i += PDF_PRINT_GROUP_PAGES) {
    batches.push({
      w: paper.widthTwips,
      h: paper.heightTwips,
      indices: selected.slice(i, i + PDF_PRINT_GROUP_PAGES),
    })
  }
  // Chromium fits the entire selection to the device. A portrait-only batch
  // must use the same width as a later batch containing a landscape sheet.
  const stack = pages[selected[0]].parentElement!
  stack.style.setProperty('--pv-print-selection-width', `${widest}px`)
  try {
    return await capturePrintBatches(pages, batches, scale, job)
  } finally {
    stack.style.removeProperty('--pv-print-selection-width')
  }
}

async function printGroupsMerged(
  ctx: FileActionContext,
  fileName: string,
  pvPages: HTMLElement[],
  groups: PrintGroup[],
  scale: number,
  outPath: string | undefined,
  links: PdfInternalLink[],
  job?: { mount: RenderPrintPages; signal: AbortSignal },
): Promise<boolean> {
  const groupLinks = job && createPdfLinkCollector(ctx.doc!.parsed.blocks)
  const batches = groups.map(({ w, h, from, to }) => ({
    w,
    h,
    indices: Array.from({ length: to - from + 1 }, (_, i) => from + i),
  }))
  const parts = await capturePrintBatches(
    pvPages,
    batches,
    scale,
    job,
    groupLinks ? (sheets) => groupLinks.add(sheets) : undefined,
  )
  if (job) {
    // The host now owns the atomic file write and its native save dialog.
    commitGroupedPrint(job.signal)
    ctx.setPreviewExportState?.('locked')
  }
  const result = await getDocsHost().saveMergedPdf(
    fileName,
    parts,
    outPath,
    groupLinks?.finish() ?? links,
  )
  const mixed = groups.some((g) => g.w !== groups[0].w || g.h !== groups[0].h)
  setFileStatus(ctx, (t) =>
    result.ok
      ? mixed
        ? t('appExportedPdfMixed', { path: result.path ?? '', n: parts.length })
        : t('appExportedPdf', { path: result.path ?? '' })
      : result.error
        ? t('appExportPdfFailed', { error: result.error ?? '' })
        : t('appExportPdfCanceled'),
  )
  return result.ok
}

/** Park the export until the preview mounts; the App effect re-runs it and settles the promise. */
function deferExportToPreview(
  ctx: FileActionContext,
  outPath: string | undefined,
  state: EditorState | undefined,
  images?: ImageOutput,
): Promise<boolean> {
  return new Promise<boolean>((resolve) => {
    const closePreview = !document.querySelector('.pagination-preview')
    const generation = currentDocGeneration()
    ctx.pendingMixedExportRef.current = {
      resume: async () =>
        generation === currentDocGeneration() && exportPdf(ctx, outPath, 'preview', images),
      resolve,
      closePreview,
    }
    ctx.setShowPagePreview(true, state, closePreview)
    ctx.bumpPendingExportTick()
  })
}

// Concurrent exports would trample each other's pv-print-skip classes and
// interleave print jobs; while one is printing, further calls report busy.
// A parked deferral cannot hold the flag (its resume call has to get
// through), so the defer path returns without await and the flag clears
// while the export is parked; the pending ref keeps the export exclusive
// in the meantime, and the resume call claims (clears) it before re-entering.
export function canOutputDocument(ctx: FileActionContext): boolean {
  if (outputResourcesSignal().aborted) return false
  if (!ctx.editor || !hasActiveDocumentDraft(ctx.editor)) return true
  setFileStatus(ctx, (t) => t('appDocumentDraftPending'))
  return false
}

/** Resolves true only when a PDF was written to disk. */
export async function exportPdf(
  ctx: FileActionContext,
  outPath?: string,
  source?: EditorState | 'preview',
  images?: ImageOutput,
): Promise<boolean> {
  const { doc } = ctx
  if (!doc || !canOutputDocument(ctx)) return false
  const generation = currentDocGeneration()
  if (isPhasedContentPending()) await waitForFullContent()
  if (
    generation !== currentDocGeneration() ||
    doc.parsed.extras.openingSections ||
    !canOutputDocument(ctx)
  )
    return false
  if (ctx.pendingMixedExportRef.current || activePrintCapture()) {
    setFileStatus(ctx, (t) => t('appExportingPdf'))
    return false
  }
  let release: (() => void) | undefined
  let groupJob: AbortController | undefined
  try {
    setFileStatus(ctx, (t) => t('appExportingPdf'))
    // Independent commands capture current authored content, including story edits.
    // The preview toolbar and deferred export both own the sheets already displayed.
    const state = source === 'preview' ? undefined : (source ?? pagedOutputState(ctx))
    if (state || (source !== 'preview' && ctx.previewIsStale?.()))
      return deferExportToPreview(ctx, outPath, state, images)
    // with the pagination preview open: group by actual pv-page size. Mixed paper →
    // print group by group (other pages hidden for printing), then merge in page order
    // with pdf-lib; each page keeps its section's paper size
    const pvPages = [...document.querySelectorAll<HTMLElement>('.pagination-preview .pv-page')]
    if (pvPages.length > 0) {
      const renderPages = ctx.getPreviewPageRenderer?.()
      if (renderPages || images) groupJob = new AbortController()
      release = beginPrintCapture(groupJob)
      if (!release) return false
      ctx.setPreviewExportState?.(groupJob ? 'cancelable' : 'locked')
      // measured before the print zoom: fractions of each page box
      const links = renderPages || images ? [] : collectPdfInternalLinks(pvPages, doc.parsed.blocks)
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
      if (pvPages.length > PDF_PRINT_GROUP_PAGES)
        groups = chunkPrintGroups(groups, PDF_PRINT_GROUP_PAGES)
      if (images && groupJob) {
        setFileStatus(ctx, (t) => t('appExportImagesProgress', { count: pvPages.length }))
        const signal = groupJob.signal
        const discard = () => {
          void images.discard().catch(() => {})
        }
        signal.addEventListener('abort', discard, { once: true })
        try {
          await capturePrintBatches(
            pvPages,
            groups.map(({ w, h, from, to }) => ({
              w,
              h,
              indices: Array.from({ length: to - from + 1 }, (_, i) => from + i),
            })),
            scale,
            { ...(renderPages && { mount: renderPages }), signal },
            undefined,
            images,
          )
          commitGroupedPrint(signal)
          ctx.setPreviewExportState?.('locked')
          await images.finish()
          return true
        } finally {
          signal.removeEventListener('abort', discard)
        }
      }
      if (groups.length > 1) {
        return await printGroupsMerged(
          ctx,
          doc.fileName,
          pvPages,
          groups,
          scale,
          outPath,
          links,
          renderPages && groupJob ? { mount: renderPages, signal: groupJob.signal } : undefined,
        )
      }
      // preview open but uniform paper: single export at the preview size
      const g = groups[0]
      if (g) {
        const result = await getDocsHost().exportPdf(doc.fileName, g.w, g.h, outPath, scale, links)
        if (result.ok) {
          setFileStatus(ctx, (t) => t('appExportedPdf', { path: result.path ?? '' }))
          return true
        }
        if (!result.error) {
          setFileStatus(ctx, (t) => t('appExportPdfCanceled'))
          return false
        }
        // whole-document print job failed: retry the same pages in smaller jobs
        // and merge (the failed attempt already authorized result.path)
        const retryPath = outPath ?? result.path
        if (pvPages.length > 1 && retryPath) {
          setFileStatus(ctx, (t) => t('appExportingPdf'))
          return await printGroupsMerged(
            ctx,
            doc.fileName,
            pvPages,
            chunkPrintGroups([g], PDF_PRINT_GROUP_PAGES / 2),
            scale,
            retryPath,
            links,
          )
        }
        setFileStatus(ctx, (t) => t('appExportPdfFailed', { error: result.error ?? '' }))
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
    if (sizes.size > 1) setFileStatus(ctx, (t) => t('appMixedExportOpening'))
    return deferExportToPreview(ctx, outPath, undefined, images)
  } catch (error) {
    setFileStatus(ctx, (t) =>
      groupJob?.signal.aborted
        ? t('appExportPdfCanceled')
        : t(images ? 'appExportImagesFailed' : 'appExportPdfFailed', {
            error: error instanceof PrintGroupFailed ? t('appPrintGroupFailed') : String(error),
          }),
    )
    return false
  } finally {
    if (release) {
      clearPrintZoom()
      ctx.setPreviewExportState?.('idle')
      release()
    }
  }
}

/** Export as images: the PDF export (same pagination, mixed paper and chunking)
    runs against a temp file, which pdf.js then rasterizes one page per PNG into
    the picked folder. Resolves true only when every page was written. */
export async function exportImages(ctx: FileActionContext): Promise<boolean> {
  const { doc } = ctx
  if (!doc || !canOutputDocument(ctx)) return false
  const generation = currentDocGeneration()
  let state: EditorState | undefined
  commitDocumentState(ctx, () => {
    state = pagedOutputState(ctx)
  })
  const layoutVersion = state && ctx.getOutputLayoutVersion?.()
  const host = getDocsHost()
  const target = await host.pickExportImagesTarget()
  if (!target) return false
  const fail = (error: string) => {
    setFileStatus(ctx, (t) => t('appExportImagesFailed', { error }))
    return false
  }
  // The PDF stage keeps its own status lines (progress, busy, cancel, failure
  // already say what happened); only its two success lines are hidden, the
  // image stage replaces them
  const esc = (x: string) => x.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
  const pdfDone = (status: string) =>
    [
      new RegExp(`^${esc(t('appExportedPdf', { path: target.pdfPath }))}$`),
      new RegExp(
        `^${esc(t('appExportedPdfMixed', { path: target.pdfPath, n: '@N@' })).replace('@N@', '\\d+')}$`,
      ),
    ].some((re) => re.test(status))
  const staged: FileActionContext = {
    ...ctx,
    setStatus: (status) => {
      if (!pdfDone(status)) ctx.setStatus(status)
    },
    setLocalizedStatus: (message) => {
      if (!pdfDone(message(t))) setFileStatus(ctx, message)
    },
  }
  const baseName = doc.fileName.replace(/\.docx$/i, '')
  const produce = async (images?: ImageOutput) => {
    if (
      generation !== currentDocGeneration() ||
      (state && ctx.getOutputLayoutVersion?.() !== layoutVersion)
    )
      return false
    setFileStatus(ctx, (t) => t('appExportingImages'))
    return exportPdf(staged, target.pdfPath, state, images)
  }
  let count = 0
  try {
    const writeBatch = target.rasterBatches && host.exportImageBatch
    if (writeBatch) {
      let released: Promise<void> | undefined
      const discard = () => (released ??= releaseExportPdf(host, target))
      try {
        const ok = await produce({
          capture: async ({ w, h, indices }, scale, total) => {
            count = total
            const result = await writeBatch.call(host, {
              pdfPath: target.pdfPath,
              baseName,
              first: indices[0] + 1,
              pages: indices.length,
              total,
              w,
              h,
              scale,
            })
            if (!result.ok && !result.retryCapture)
              throw new Error(result.error ?? 'PNG encoding failed')
            return result
          },
          finish: async () => {
            const result = await writeBatch.call(host, { pdfPath: target.pdfPath, finish: true })
            if (!result.ok) throw new Error(result.error ?? 'Image export failed')
          },
          discard,
        })
        if (!ok) return false
      } finally {
        await discard()
      }
    } else {
      const bytes = await takeImageExportPdf(host, target, produce)
      if (!bytes) return false
      await rasterPdfPages(
        bytes,
        (pages) => {
          count = pages
          setFileStatus(ctx, (t) => t('appExportImagesProgress', { count }))
        },
        async (page, png) => {
          let binary = ''
          for (let offset = 0; offset < png.length; offset += 0x8000)
            binary += String.fromCharCode(...png.subarray(offset, offset + 0x8000))
          const result = await host.writeExportImage(
            target.dir,
            `${baseName}-${String(page).padStart(count >= 100 ? 3 : 2, '0')}.png`,
            btoa(binary),
          )
          if (!result.ok) throw new Error(result.error ?? 'Image export failed')
        },
      )
    }
    setFileStatus(ctx, (t) => t('appExportImagesDone', { count, dir: target.dir }))
    return true
  } catch (err) {
    return fail(String(err))
  }
}

/** Resolves true only when an HTML file was written to disk. */
export async function exportHtml(ctx: FileActionContext, outPath?: string): Promise<boolean> {
  const { doc, editor } = ctx
  if (!doc || !editor || !canOutputDocument(ctx)) return false
  const generation = currentDocGeneration()
  let state = authoredOutputState(ctx)
  if (!state || doc.parsed.extras.openingSections) {
    await waitForFullContent()
    if (
      generation !== currentDocGeneration() ||
      doc.parsed.extras.openingSections ||
      !canOutputDocument(ctx)
    )
      return false
    state = authoredOutputState(ctx)
  }
  setFileStatus(ctx, (t) => t('appExportingHtml'))
  let captured: CapturedOutputBody | undefined
  const releaseBody = () => {
    const body = captured
    captured = undefined
    body?.destroy()
  }
  let html: string
  try {
    const outputState = state ?? nativeTocOutputState(ctx)
    const revision = outputState ?? editor.state
    if (outputState) {
      if (!ctx.captureOutputBody) throw new Error('Document layout is unavailable')
      captured = await ctx.captureOutputBody(new AbortController().signal, revision)
      if (
        generation !== currentDocGeneration() ||
        captured.view.isDestroyed ||
        !canOutputDocument(ctx)
      )
        return false
    }
    const view = captured?.view ?? editor.view
    const root = view.dom
    const textWidthPx = Number.parseFloat(
      getComputedStyle(root).getPropertyValue('--section-content-w'),
    )
    const options = {
      title: doc.fileName.replace(/\.docx$/i, ''),
      lang: getLang(),
      textWidthPx: Number.isFinite(textWidthPx) ? textWidthPx : root.clientWidth,
    }
    const flow = ctx.getHtmlFlow?.()
    const rules = editor.storage.cjkPunctShrink
    html =
      flow && (rules?.enabled || rules?.hangPunct)
        ? await exportWithNaturalTypography(
            view,
            revision,
            options,
            flow,
            outputResourcesSignal(),
            editor.options.editable,
            releaseBody,
          )
        : buildStandaloneHtml(root, options)
    if (generation !== currentDocGeneration() || !canOutputDocument(ctx)) return false
  } catch (error) {
    setFileStatus(ctx, (t) => t('appExportHtmlFailed', { error: String(error) }))
    return false
  } finally {
    releaseBody()
  }
  const result = await getDocsHost().exportHtml(doc.fileName, html, outPath)
  setFileStatus(ctx, (t) =>
    result.ok
      ? t('appExportedHtml', { path: result.path ?? '' })
      : result.error
        ? t('appExportHtmlFailed', { error: result.error ?? '' })
        : t('appExportHtmlCanceled'),
  )
  return result.ok
}

/** Resolves true only when a Markdown file was written to disk. */
export async function exportMarkdown(ctx: FileActionContext, outPath?: string): Promise<boolean> {
  const { doc, editor } = ctx
  if (!doc || !editor || !canOutputDocument(ctx)) return false
  const generation = currentDocGeneration()
  await waitForFullContent()
  if (
    generation !== currentDocGeneration() ||
    doc.parsed.extras.openingSections ||
    !canOutputDocument(ctx)
  )
    return false
  setFileStatus(ctx, (t) => t('appExportingMarkdown'))
  const { markdown, images } = documentToMarkdown(editor)
  const result = await getDocsHost().exportMarkdown(doc.fileName, markdown, images, outPath)
  const dropped = result.imagesDropped ?? 0
  setFileStatus(ctx, (t) =>
    result.ok
      ? t('appExportedMarkdown', { path: result.path ?? '' }) +
        (dropped > 0 ? ` ${t('appExportMarkdownImagesDropped', { count: dropped })}` : '')
      : result.error
        ? t('appExportMarkdownFailed', { error: result.error ?? '' })
        : t('appExportMarkdownCanceled'),
  )
  return result.ok
}
