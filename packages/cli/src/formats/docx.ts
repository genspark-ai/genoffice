import { clipText } from '../preview'
import type { Editor } from '@tiptap/core'
import JSZip from 'jszip'
import {
  applyTrackedChangesXml,
  BLANK_BULLET_NUM_ID,
  BLANK_ORDERED_NUM_ID,
  buildBlankDocx,
  cleanMoveRangeMarkers,
  compareDocuments,
  countTrackedChangesXml,
  findChartWorkbookPath,
  nextNoteId,
  parseChartPartXml,
  parseDocx,
  parsePropertyChanges,
  patchChartPartXml,
  patchChartWorkbookXlsxBase64,
  pendingHeadingLevel,
  planRemoveParts,
  readDocxPartBase64,
  readSections,
  removePartsRefusalMessage,
  removePartsRefusalMessageFor,
  saveDocx,
  type ChartDisplay,
  type CommentInfo,
  type CompareGranularity,
  type CompareIgnore,
  type CompareSummary,
  type DocumentProperties,
  type HeaderFooter,
  type HfPartInfo,
  type NoteInfo,
  type PropertyChanges,
  type RemovePartsOptions,
  type RemovedPartBinding,
  type RemovePartsPlan,
  type RevisionXmlFilter,
  type SaveOptions,
  type SectionInfo,
  type StyleUpsert,
  type PictureWatermarkSpec,
  type WatermarkSpec,
  isContentControlLock,
  type ContentControlSpec,
} from '@genoffice/docx-engine'
import type { FloatSpec } from '../../../../apps/docs/src/renderer/ai/floating-ops'
import type { AiNotesAccess, NoteKind } from '../../../../apps/docs/src/renderer/ai/note-ops'
import type { AiCommentsAccess } from '../../../../apps/docs/src/renderer/ai/tools'
import { ensureDom } from '../dom'
import type { PathContext } from '../fs'
import type { BatchMode } from '../batch'
import { classifyOpError, opSuggestion, type OpFailure } from '../op-errors'
import {
  signatureFromSchema,
  withFingerprint,
  type JsonSchema,
  type OpCatalog,
  type OpEntry,
} from '../op-catalog'
import { CliError, EXIT } from '../result'
import { chartData, type ChartData } from './chart-data'
import { readImageSource } from './image-source'
import { imageSize } from './image-size'
import { applySectionEdits, pageSetupAccess } from './docx-sections'
import { COMMENTS_PART, findReplaceInStories, storyEditClash, storyScopes } from './docx-story-text'

/**
 * The Word editing surface lives in the docs renderer (Tiptap document,
 * restricted-HTML parser, op executor, save plan). Those modules are pure
 * apart from needing a DOM, so genoffice runs them under jsdom. They are loaded
 * lazily, after the DOM exists, and by relative path until they move into a
 * package of their own.
 */
async function docsModules() {
  await ensureDom()
  const [
    { Editor },
    extensions,
    convert,
    protocol,
    ops,
    tools,
    locale,
    comments,
    hfText,
    revisions,
    pageSetup,
    revisionOps,
    floating,
    noteOps,
    tableOps,
    fieldResults,
    docUtils,
    exportMarkdown,
  ] = await Promise.all([
    import('@tiptap/core'),
    import('../../../../apps/docs/src/renderer/editor/extensions'),
    import('../../../../apps/docs/src/renderer/editor/convert'),
    import('../../../../apps/docs/src/renderer/ai/protocol'),
    import('../../../../apps/docs/src/renderer/ai/ops'),
    import('../../../../apps/docs/src/renderer/ai/tools'),
    import('../../../../apps/docs/src/renderer/i18n/locale'),
    import('../../../../apps/docs/src/renderer/editor/comments'),
    import('../../../../apps/docs/src/renderer/editor/hf-text'),
    import('../../../../apps/docs/src/renderer/editor/revisions'),
    import('../../../../apps/docs/src/renderer/ai/page-setup'),
    import('../../../../apps/docs/src/renderer/ai/revision-ops'),
    import('../../../../apps/docs/src/renderer/ai/floating-ops'),
    import('../../../../apps/docs/src/renderer/ai/note-ops'),
    import('../../../../apps/docs/src/renderer/ai/table-ops'),
    import('../../../../apps/docs/src/renderer/editor/field-results'),
    import('../../../../apps/docs/src/renderer/ai/doc-utils'),
    import('../../../../apps/docs/src/renderer/export-markdown'),
  ])
  locale.setModuleLang('en')
  return {
    Editor,
    extensions,
    convert,
    protocol,
    ops,
    tools,
    comments,
    hfText,
    revisions,
    pageSetup,
    revisionOps,
    floating,
    noteOps,
    tableOps,
    fieldResults,
    docUtils,
    exportMarkdown,
  }
}

type Parsed = Awaited<ReturnType<typeof parseDocx>>
type Modules = Awaited<ReturnType<typeof docsModules>>

type HfView = 'default' | 'first' | 'even'
type HfSlot = `${'header' | 'footer'}${'' | 'First' | 'Even'}`

/** One pending header/footer edit for a section other than the last (see side.hfSection). */
interface SectionHfEdit {
  /** docxIndex of the paragraph carrying this section's sectPr; the engine locates the section by it */
  lastBlockIndex: number
  kind: 'header' | 'footer'
  variant: HfView
  hf: HeaderFooter
}

/** Header/footer parts, comments and notes live outside the ProseMirror document; edits are kept here until save. */
interface SideState {
  hf: Partial<Record<HfSlot, HeaderFooter | null>>
  hfDirty: Set<HfSlot>
  /**
   * Pending header/footer edits of the non-last sections of a multi-section document,
   * keyed by sectionHfKey. saveDocument turns them into SaveOptions.sectionHf (the
   * trailing section keeps using the hf/hfDirty slots above, as the app routes them).
   */
  hfSection: Map<string, SectionHfEdit>
  titlePg: boolean
  evenOddHf: boolean
  titlePgDirty: boolean
  evenOddHfDirty: boolean
  comments: CommentInfo[]
  commentsDirty: boolean
  /** pending sectPr rewrites by the docxIndex of the block carrying them (section breaks, trailing) */
  sectPr: Map<number, string>
  /** define_style results by styleId, written into styles.xml on save */
  styleUpserts: Map<string, StyleUpsert>
  /** set_watermark result; undefined = header untouched */
  watermark?: WatermarkSpec | PictureWatermarkSpec | null
  watermarkText: string | null
  footnotes: NoteInfo[]
  endnotes: NoteInfo[]
  notesDirty: boolean
  /** header / footer / footnote / endnote part XML by zip path, loaded on the first accept_changes / reject_changes */
  revisionParts: Map<string, string> | null
  revisionPartsDirty: Set<string>
  /** word/comments.xml as a part findReplace left it; null = the package has none */
  commentsXml?: string | null
  commentsXmlDirty?: boolean
  /** part families a findReplace patched as XML in this batch (see storyEditClash) */
  storyTextEdited: Set<'headers' | 'footers' | 'comments'>
  /** set_properties changes; written into the docProps parts on save */
  properties?: PropertyChanges
  /** remove_parts package scrub applied in the final save pass */
  removeParts?: RemovePartsOptions
  /** block-level content controls to write on save: wrap a range of body blocks in one new control, or unwrap the control with a tag */
  contentControls?: SaveOptions['contentControls']
}

export interface OpenDocument {
  parsed: Parsed
  editor: Editor
  numIds: { bullet: string | null; ordered: string | null }
  mods: Modules
  side: SideState
}

function hfFromPart(part: HfPartInfo | null | undefined): HeaderFooter | null {
  if (
    !part ||
    (!part.text && !part.hasPageNumber && part.paras.length === 0 && !part.images?.length)
  )
    return null
  return {
    text: part.text,
    pageNumber: part.hasPageNumber,
    paras: part.paras.length > 0 ? part.paras : undefined,
  }
}

function sideStateOf(parsed: Parsed): SideState {
  const dflt = (kind: 'header' | 'footer'): HeaderFooter | null => {
    const text = kind === 'header' ? parsed.headerText : parsed.footerText
    const pageNumber = kind === 'header' ? parsed.headerHasPageNumber : parsed.footerHasPageNumber
    const paras = kind === 'header' ? parsed.headerParas : parsed.footerParas
    return text || pageNumber || paras?.length
      ? { text: text ?? '', pageNumber, paras: paras ?? undefined }
      : null
  }
  return {
    hf: {
      header: dflt('header'),
      footer: dflt('footer'),
      headerFirst: hfFromPart(parsed.headerFirst),
      footerFirst: hfFromPart(parsed.footerFirst),
      headerEven: hfFromPart(parsed.headerEven),
      footerEven: hfFromPart(parsed.footerEven),
    },
    hfDirty: new Set(),
    hfSection: new Map(),
    titlePg: parsed.titlePg ?? false,
    evenOddHf: parsed.evenAndOddHeaders ?? false,
    titlePgDirty: false,
    evenOddHfDirty: false,
    comments: [...parsed.comments],
    commentsDirty: false,
    sectPr: new Map(),
    styleUpserts: new Map(),
    watermarkText: parsed.watermarkText ?? null,
    footnotes: [...parsed.footnotes],
    endnotes: [...parsed.endnotes],
    notesDirty: false,
    revisionParts: null,
    revisionPartsDirty: new Set(),
    storyTextEdited: new Set(),
  }
}

export async function openDocument(bytes: Uint8Array): Promise<OpenDocument> {
  const mods = await docsModules()
  const parsed = await parseDocx(bytes)
  const editor = new mods.Editor({
    element: document.createElement('div'),
    extensions: mods.extensions.editorExtensions,
  })
  editor.commands.setContent(
    mods.convert.blocksToPmDoc(parsed.blocks, readSections(parsed)) as never,
  )
  editor.storage.listNumbering.styles = parsed.styles
  const numIds = {
    bullet: mods.protocol.findNumId(parsed.blocks, 'bullet') ?? BLANK_BULLET_NUM_ID,
    ordered: mods.protocol.findNumId(parsed.blocks, 'ordered') ?? BLANK_ORDERED_NUM_ID,
  }
  return { parsed, editor, numIds, mods, side: sideStateOf(parsed) }
}

export async function blankDocument(options?: {
  omitGeneratorFields?: boolean
}): Promise<OpenDocument> {
  return openDocument(await buildBlankDocx(options))
}

export async function saveDocument(doc: OpenDocument): Promise<Uint8Array> {
  // caption numbers are saved as results; page fields wait for Word, there being no layout here
  doc.mods.fieldResults.settleFieldResults(doc.editor, doc.parsed.blocks)
  const plan = doc.mods.convert.pmDocToSavePlan(doc.editor.getJSON() as never, doc.parsed.blocks)
  const { side } = doc
  const hf = (slot: HfSlot) => (side.hfDirty.has(slot) ? (side.hf[slot] ?? undefined) : undefined)
  const sectionHf = [...side.hfSection.values()].map((edit) => ({
    lastBlockIndex: edit.lastBlockIndex,
    kind: edit.kind,
    variant: edit.variant,
    hf: edit.hf,
  }))
  const sectionEdits = applySectionEdits(doc, plan)
  const options: SaveOptions = {
    ...sectionEdits.options,
    ...(sectionHf.length > 0 ? { sectionHf } : {}),
    trailingSectPrChange: plan.trailingSectPrChange,
    // the bytes of pictures put into the text, which the save writes as media parts
    newPictures: Object.keys(plan.newPictures).length > 0 ? plan.newPictures : undefined,
    header: hf('header'),
    footer: hf('footer'),
    headerFirst: hf('headerFirst'),
    footerFirst: hf('footerFirst'),
    headerEven: hf('headerEven'),
    footerEven: hf('footerEven'),
    titlePg: side.titlePgDirty ? side.titlePg : undefined,
    evenAndOddHeaders: side.evenOddHfDirty ? side.evenOddHf : undefined,
    comments: side.commentsDirty ? side.comments : undefined,
    styleUpserts: side.styleUpserts.size > 0 ? [...side.styleUpserts.values()] : undefined,
    watermark: side.watermark,
    footnotes: side.notesDirty ? side.footnotes : undefined,
    endnotes: side.notesDirty ? side.endnotes : undefined,
    properties: side.properties,
    removeParts: side.removeParts,
    contentControls: side.contentControls,
    ...(await chartPartPatches(doc, plan.chartPatches)),
  }
  for (const path of side.revisionPartsDirty) {
    options.partXml = { ...options.partXml, [path]: side.revisionParts!.get(path)! }
  }
  if (side.commentsXmlDirty && side.commentsXml)
    options.partXml = { ...options.partXml, [COMMENTS_PART]: side.commentsXml }
  return saveDocx(doc.parsed, sectionEdits.saveBlocks, options)
}

export interface DocxCompareOptions {
  /** author recorded on every revision */
  author?: string
  /** ISO timestamp recorded on every revision */
  date?: string
  /** at what granularity a changed paragraph is diffed */
  granularity?: CompareGranularity
  /** what the comparison leaves out */
  ignore?: readonly CompareIgnore[]
}

/**
 * The redline of two documents: the revised one with the differences marked as
 * tracked insertions and deletions, ready to be accepted or rejected.
 */
export async function compareDocxFiles(
  original: Uint8Array,
  revised: Uint8Array,
  options: DocxCompareOptions = {},
): Promise<{ bytes: Uint8Array; summary: CompareSummary }> {
  const [originalDoc, revisedDoc] = await Promise.all([parseDocx(original), parseDocx(revised)])
  const result = await compareDocuments(originalDoc, revisedDoc, options)
  return { bytes: result.bytes, summary: result.summary }
}

const REVISION_PART_RE = /^word\/(?:header\d*|footer\d*|footnotes|endnotes)\.xml$/

export async function revisionParts(doc: OpenDocument): Promise<Map<string, string>> {
  if (doc.side.revisionParts) return doc.side.revisionParts
  const zip = await JSZip.loadAsync(doc.parsed.internal.originalBytes)
  const parts = new Map<string, string>()
  for (const [name, entry] of Object.entries(zip.files)) {
    if (REVISION_PART_RE.test(name) && !entry.dir) parts.set(name, await entry.async('string'))
  }
  doc.side.revisionParts = parts
  return parts
}

/** tracked changes outside the body (headers, footers, footnotes, endnotes) */
export async function countRevisionsElsewhere(doc: OpenDocument): Promise<number> {
  let n = 0
  for (const xml of (await revisionParts(doc)).values()) n += countTrackedChangesXml(xml)
  return n
}

/** orphan move-range markers (unpaired starts / ends) in the body and the story parts; the save drops them */
async function countOrphanMoveRangeMarkers(doc: OpenDocument): Promise<number> {
  let n = 0
  const zip = await JSZip.loadAsync(doc.parsed.internal.originalBytes)
  const body = zip.file('word/document.xml')
  if (body) n += cleanMoveRangeMarkers(await body.async('string')).removed
  for (const xml of (await revisionParts(doc)).values()) n += cleanMoveRangeMarkers(xml).removed
  return n
}

/**
 * wrap_content_control / unwrap_content_control: the control is written on
 * save, so the op only records the change; the document body is untouched.
 */
function setContentControl(
  doc: OpenDocument,
  op: Record<string, unknown>,
  name: 'wrap_content_control' | 'unwrap_content_control',
): { error?: string; output?: string } {
  const { side } = doc
  const controls = side.contentControls ?? {}
  if (name === 'unwrap_content_control') {
    const tag = typeof op.tag === 'string' ? op.tag.trim() : ''
    if (!tag) return { error: 'unwrap_content_control needs a tag' }
    const anyShell = doc.parsed.blocks.some((b) =>
      (b.sdtShells ?? (b.sdtShell ? [b.sdtShell] : [])).some((shell) => shell.tag === tag),
    )
    if (!anyShell) {
      // an inline (run-level) control is real and `docs read` lists it under
      // inlineContentControls, so "no content control" would mislead; unwrap
      // is a block-level op (genoffice#2554)
      const inline = doc.parsed.blocks.some((b) =>
        (b.inlineContentControls ?? []).some((c) => c.tag === tag),
      )
      if (inline)
        return {
          error: `the content control tagged ${tag} is inline (run-level); inline controls are reported but not unwrapped — unwrap_content_control works on block-level controls`,
        }
      return { error: `no content control is tagged ${tag}` }
    }
    side.contentControls = { ...controls, unwrap: [...(controls.unwrap ?? []), { tag }] }
    return { output: `unwrap the content control tagged ${tag}` }
  }
  const start = Number(op.startBlockIndex)
  const end = Number(op.endBlockIndex ?? op.startBlockIndex)
  if (!Number.isInteger(start) || !Number.isInteger(end) || start < 0 || end < start) {
    return {
      error:
        'wrap_content_control needs startBlockIndex and endBlockIndex (endBlockIndex >= startBlockIndex)',
    }
  }
  const root = doc.editor.state.doc
  if (end >= root.childCount) {
    return { error: `block ${end} is past the end of the document (${root.childCount} blocks)` }
  }
  const docxIndexes: number[] = []
  for (let i = start; i <= end; i++) {
    const docxIndex = root.child(i).attrs.docxIndex
    if (typeof docxIndex !== 'number') {
      return { error: `block ${i} has no original document index, so it cannot be wrapped` }
    }
    docxIndexes.push(docxIndex)
  }
  const inRange = new Set(docxIndexes)
  for (const docxIndex of docxIndexes) {
    const group = doc.parsed.blocks[docxIndex]?.sdtShell?.group
    if (group === undefined) continue
    const straddles = doc.parsed.blocks.some(
      (b, i) => b.sdtShell?.group === group && !inRange.has(i),
    )
    if (straddles) {
      return {
        error: `blocks ${start}-${end} cut through an existing content control; wrap all of it or none of it`,
      }
    }
  }
  const spec: ContentControlSpec = {}
  if (typeof op.tag === 'string' && op.tag.trim()) spec.tag = op.tag.trim()
  if (typeof op.title === 'string' && op.title.trim()) spec.title = op.title.trim()
  if (op.lock !== undefined && op.lock !== null) {
    if (!isContentControlLock(op.lock)) {
      return {
        error: `unknown lock "${String(op.lock)}": none, sdtLocked, contentLocked or sdtContentLocked`,
      }
    }
    spec.lock = op.lock
  }
  side.contentControls = {
    ...controls,
    wrap: [...(controls.wrap ?? []), { docxIndexes, spec }],
  }
  return {
    output: `wrap blocks ${start}-${end} in a content control${spec.tag ? ` tagged ${spec.tag}` : ''}`,
  }
}

/**
 * accept_changes / reject_changes: the body goes through the editor; the parts it
 * never loads are rewritten as XML. Positional selectors (ids, blockIndex,
 * blockRange) address the body only.
 */
async function applyRevisionOp(
  doc: OpenDocument,
  op: Record<string, unknown>,
  mode: 'accept' | 'reject',
): Promise<{ output?: string; error?: string }> {
  const { op: _op, ...input } = op
  const ops = doc.mods.revisionOps
  const sel = ops.validateSelector(input)
  if ('error' in sel) return { error: sel.error }
  const bodyOnly = !!sel.ids || sel.blockIndex !== undefined || !!sel.blockRange
  const body = ops.applyRevisionSelection(doc.editor, sel, mode)
  let elsewhere = 0
  if (!bodyOnly) {
    const filter: RevisionXmlFilter = {
      ...(sel.author !== undefined ? { author: sel.author } : {}),
      ...(sel.type !== undefined ? { type: sel.type } : {}),
      ...(sel.before !== undefined ? { before: sel.before } : {}),
    }
    for (const [path, xml] of await revisionParts(doc)) {
      const r = applyTrackedChangesXml(xml, mode, filter)
      if (r.xml === xml) continue
      elsewhere += r.applied
      doc.side.revisionParts!.set(path, r.xml)
      doc.side.revisionPartsDirty.add(path)
    }
  }
  if ('error' in body && elsewhere === 0) {
    // A file whose only tracked-change markup is orphan move-range markers
    // reports no pending changes, but the save already drops those markers
    // (genoffice#2349): accepting / rejecting such a file should succeed and
    // let the save clean them instead of rejecting it (genoffice#2554 case 3).
    const orphans = await countOrphanMoveRangeMarkers(doc)
    if (orphans > 0)
      return {
        output: `No tracked changes remain. ${orphans} orphan move-range marker(s) will be dropped when the document is saved.`,
      }
    return { error: body.error }
  }
  const verb = mode === 'accept' ? 'Accepted' : 'Rejected'
  const done = 'error' in body ? [] : body.entries
  const parts: string[] = []
  if (done.length)
    parts.push(`${done.length} tracked change(s) (${done.map((e) => e.id).join(', ')})`)
  if (elsewhere) parts.push(`${elsewhere} in headers, footers and notes`)
  const left = ops.listRevisionEntries(doc.editor.state.doc)
  const leftElsewhere = await countRevisionsElsewhere(doc)
  const still: string[] = []
  if (left.length) still.push(`Still ${ops.describePending(left)}`)
  if (leftElsewhere)
    still.push(
      `${left.length ? 'and' : 'Still'} ${leftElsewhere} in headers, footers and notes${bodyOnly ? ' (ids address the body; all: true or author / type / before reach them)' : ''}`,
    )
  return {
    output: `${verb} ${parts.join(' and ')}. ${still.length ? `${still.join(' ')}.` : 'No tracked changes remain.'}`,
  }
}

/** edit_chart changes live in the chart's own part and its embedded workbook, not in the body XML */
async function chartPartPatches(
  doc: OpenDocument,
  patches: ReturnType<Modules['convert']['pmDocToSavePlan']>['chartPatches'],
): Promise<Pick<SaveOptions, 'partXml' | 'partBinary'>> {
  const partXml: Record<string, string> = {}
  const partBinary: Record<string, string> = {}
  const original = doc.parsed.internal.originalBytes
  for (const { partPath, patch } of patches) {
    const part = doc.parsed.extras.chartParts[partPath]
    if (!part) continue
    const patched = patchChartPartXml(part, patch)
    partXml[partPath] = patched
    const wbPath = await findChartWorkbookPath(original, partPath)
    const wb = wbPath ? await readDocxPartBase64(original, wbPath) : null
    const display = wb ? parseChartPartXml(patched, partPath) : null
    if (wbPath && wb && display) {
      const updated = await patchChartWorkbookXlsxBase64(
        wb,
        display.categories,
        display.series.map((s, i) => ({
          name: s.name ?? `Series${i + 1}`,
          values: s.values as (number | null)[],
        })),
      )
      if (updated) partBinary[wbPath] = updated
    }
  }
  return {
    ...(Object.keys(partXml).length ? { partXml } : {}),
    ...(Object.keys(partBinary).length ? { partBinary } : {}),
  }
}

export function closeDocument(doc: OpenDocument): void {
  doc.editor.destroy()
}

export interface BlockSummary {
  index: number
  type: string
  level?: number
  /** protected blocks: image, chart, field, formula … (targets for setImageProperties / edit_chart); a paragraph holding only a picture is an image too */
  kind?: string
  /** protected blocks: what the block is ("Text box", "SmartArt", "Embedded object" …) */
  label?: string
  text: string
  /** charts: what `edit_chart` changes (title, category labels, series names and values) */
  chart?: ChartData
  /** native tables: grid size, merged cells and the table style, for the table ops */
  table?: ReturnType<Modules['tableOps']['describeTable']>
  /** the block-level content control this block sits in (w:sdt), when it is in one */
  contentControl?: ContentControlSummary
  /**
   * every block-level control wrapping this block, outermost first; set
   * whenever the block sits in at least one control (so a single-control block
   * carries a one-element array, and contentControl keeps the outermost)
   */
  contentControls?: ContentControlSummary[]
  /** run-level (inline) controls inside this paragraph, read-only (their bytes stay in place) */
  inlineContentControls?: InlineContentControlSummary[]
  /** the text was clipped to the preview length; `--full` or `--max-chars` returns the rest */
  truncated?: true
}

/** a run-level (inline) w:sdt inside a paragraph */
export interface InlineContentControlSummary {
  tag: string
  title: string
  lock: string
  id: string
  /** the plain text inside the control */
  text: string
}

/** what a block-level content control (w:sdt) carries */
export interface ContentControlSummary {
  /** programmatic tag (w:sdtPr/w:tag) */
  tag: string
  /** human-visible title (w:sdtPr/w:alias) */
  title: string
  /** lock state (w:sdtPr/w:lock); empty when the control carries none */
  lock: string
  /** control id (w:sdtPr/w:id); empty when the control carries none */
  id: string
}

export const PREVIEW_CHARS = 200

/**
 * Text a non-text leaf contributes to a block's plain text. A soft line break
 * (Shift+Enter, <w:br/>) reads as "\n" so the two lines never run together;
 * page/column/wrap breaks and every other leaf keep contributing nothing.
 */
function plainLeafText(leaf: { type: { name: string }; attrs: Record<string, unknown> }): string {
  if (leaf.type.name !== 'hardBreak') return ''
  const { pageBreak, colBreak, wrapBreak, mathBreak } = leaf.attrs ?? {}
  return pageBreak || colBreak || wrapBreak || mathBreak ? '' : '\n'
}

/** The text of a block that an edit can change: a protected block has none, `docs read` only shows what it says. */
export function editableText(node: Editor['state']['doc']): string {
  // textContent skips leaves without a leafText; read the soft breaks back in
  return node.textBetween(0, node.content.size, '', plainLeafText)
}

/** Block list an agent targets ops at: index, node type, heading level, text (clipped to `maxChars`). */
export function describeDocument(
  doc: OpenDocument,
  range?: [number, number],
  maxChars = PREVIEW_CHARS,
): BlockSummary[] {
  const out: BlockSummary[] = []
  const root = doc.editor.state.doc
  const [start, end] = range ?? [0, root.childCount - 1]
  for (let i = start; i <= Math.min(end, root.childCount - 1); i++) {
    const node = root.child(i)
    const { text, truncated } = clipText(
      node.type.name === 'docProtected'
        ? protectedText(node.attrs)
        : node.type.name === 'docTable'
          ? doc.mods.tableOps.tableText(node, editableText)
          : editableText(node),
      maxChars,
    )
    const chart = node.attrs.chartDisplay as ChartDisplay | null | undefined
    out.push({
      index: i,
      type: node.type.name.replace(/^doc/, '').toLowerCase(),
      ...(typeof node.attrs.level === 'number' ? { level: node.attrs.level } : {}),
      ...(node.type.name === 'docProtected'
        ? {
            kind: protectedKind(node.attrs),
            ...(node.attrs.label ? { label: String(node.attrs.label) } : {}),
          }
        : doc.mods.docUtils.isPictureParagraph(node)
          ? { kind: 'image' }
          : {}),
      ...(chart ? { chart: chartData(chart, maxChars === Infinity) } : {}),
      ...(node.type.name === 'docTable' ? { table: doc.mods.tableOps.describeTable(node) } : {}),
      ...(contentControlOf(doc, node) ? { contentControl: contentControlOf(doc, node)! } : {}),
      ...(contentControlsOf(doc, node).length > 0
        ? { contentControls: contentControlsOf(doc, node) }
        : {}),
      ...(inlineControlsOf(doc, node).length > 0
        ? { inlineContentControls: inlineControlsOf(doc, node) }
        : {}),
      text,
      ...(truncated ? { truncated } : {}),
    })
  }
  return out
}

/** table styles defined in styles.xml (setTableStyle accepts the id or the name) */
export function listTableStyles(doc: OpenDocument): Array<{ id: string; name: string }> {
  return [...doc.parsed.styles.values()]
    .filter((s) => s.type === 'table')
    .map((s) => ({ id: s.styleId, name: s.name }))
}

/** the parsed block behind an editor block (the editor block keeps the body index of its original) */
function parsedBlockOf(doc: OpenDocument, block: Editor['state']['doc']) {
  const docxIndex = block.attrs.docxIndex
  if (typeof docxIndex !== 'number') return null
  return doc.parsed.blocks[docxIndex] ?? null
}

/** the content control (w:sdt) a block sits in: the editor block keeps the body index of its original, and the shell rides on it */
function contentControlOf(
  doc: OpenDocument,
  block: Editor['state']['doc'],
): ContentControlSummary | null {
  const shell = parsedBlockOf(doc, block)?.sdtShell
  if (!shell) return null
  return { tag: shell.tag, title: shell.alias, lock: shell.lock, id: shell.id }
}

/** every block-level control the block sits in, outermost first (a single control gives a one-element array) */
function contentControlsOf(
  doc: OpenDocument,
  block: Editor['state']['doc'],
): ContentControlSummary[] {
  const parsed = parsedBlockOf(doc, block)
  const chain = parsed?.sdtShells ?? (parsed?.sdtShell ? [parsed.sdtShell] : [])
  return chain.map((shell) => ({
    tag: shell.tag,
    title: shell.alias,
    lock: shell.lock,
    id: shell.id,
  }))
}

/** run-level controls inside the paragraph (read-only reporting) */
function inlineControlsOf(
  doc: OpenDocument,
  block: Editor['state']['doc'],
): InlineContentControlSummary[] {
  return parsedBlockOf(doc, block)?.inlineContentControls ?? []
}

/** native docx charts are passthrough blocks carrying chartDisplay; edit_chart targets them like AI-made ones */
function protectedKind(attrs: Record<string, unknown>): string {
  if (attrs.chartDisplay) return 'chart'
  return typeof attrs.blockType === 'string' ? attrs.blockType : 'protected'
}

/**
 * What a protected block says: a text box, a caption or a diagram keeps its words in
 * attributes, not in the editor's text, and an equation reads as LaTeX where it has one.
 */
function protectedText(attrs: Record<string, unknown>): string {
  const formula = attrs.formulaDisplay as { tokens?: string[]; latex?: string } | null | undefined
  if (formula?.latex) return formula.latex
  if (formula?.tokens?.length) return formula.tokens.join(' ')
  return typeof attrs.previewText === 'string' ? attrs.previewText.trim() : ''
}

export function blockRangeHtml(doc: OpenDocument, start: number, end: number): string {
  return doc.mods.protocol.serializeRangeToHtml(doc.editor, start, end)
}

export interface ExportHtml {
  html: string
  /** blocks Markdown cannot carry, by kind */
  skipped: { images: number; fields: number }
  /** formulas whose LaTeX was not recoverable; emitted as their token text */
  formulasAsText: number
}

/**
 * The whole document as HTML for a human-facing export. The AI protocol's
 * serializer describes protected blocks (images, fields, formulas without
 * LaTeX) with "[Protected …]" notes meant for the model; here they become a
 * math node, the field's visible text, or nothing, and inline <formula> tags
 * take the markdown editor's math markup.
 */
export function documentHtml(doc: OpenDocument): ExportHtml {
  const top = doc.editor.state.doc
  const parts: string[] = []
  const skipped = { images: 0, fields: 0 }
  let formulasAsText = 0
  let runStart = -1
  // without a mapper the serializer writes the model's `doc:B.I` picture refs, dead links in a file
  const image = () => {
    skipped.images++
    return null
  }
  const flush = (end: number) => {
    if (runStart >= 0)
      parts.push(doc.mods.protocol.serializeRangeToHtml(doc.editor, runStart, end, null, image))
    runStart = -1
  }
  top.forEach((node, _offset, index) => {
    if (node.type.name !== 'docProtected') {
      if (runStart < 0) runStart = index
      return
    }
    flush(index - 1)
    // pending tracked deletions are dropped, as serializeRangeToHtml drops them
    if (doc.mods.protocol.isTrackedDeleted(node)) return
    const formula = node.attrs.formulaDisplay as { tokens?: string[]; latex?: string } | null
    if (formula?.latex) {
      parts.push(`<div data-type="block-math" data-latex="${escapeHtml(formula.latex)}"></div>`)
    } else if (formula?.tokens?.length) {
      formulasAsText++
      parts.push(`<p>${escapeHtml(formula.tokens.join(' '))}</p>`)
    } else if (node.attrs.blockType === 'image') {
      skipped.images++
    } else {
      const preview = String(node.attrs.previewText ?? '')
        .replace(/\s+/g, ' ')
        .trim()
      if (preview) parts.push(`<p>${escapeHtml(preview)}</p>`)
      else skipped.fields++
    }
  })
  flush(top.childCount - 1)
  const html = doc.mods.exportMarkdown
    .withFootnotes(parts.join('\n'), {
      footnote: doc.side.footnotes,
      endnote: doc.side.endnotes,
    })
    // the protocol escapes & < > in formula text but not quotes, which would end the attribute
    .replace(
      /<formula>([\s\S]*?)<\/formula>/g,
      (_m, latex: string) =>
        `<span data-type="inline-math" data-latex="${latex.replace(/"/g, '&quot;')}"></span>`,
    )
  return { html, skipped, formulasAsText }
}

function escapeHtml(s: string): string {
  return s.replace(
    /[&<>"]/g,
    (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]!,
  )
}

/** Replaces the whole body with a restricted-HTML fragment (the create_document contract). */
export function fillFromHtml(doc: OpenDocument, html: string): number {
  const nodes = doc.mods.protocol.parseHtmlFragment(html, doc.numIds)
  if (nodes.length === 0) {
    throw new CliError(EXIT.usage, 'no content could be parsed from the HTML', undefined, {
      reason: 'invalid_argument',
    })
  }
  const last = doc.editor.state.doc.childCount - 1
  doc.mods.protocol.replaceBlockRange(doc.editor, 0, last, nodes)
  return nodes.length
}

export interface DocOpResult {
  index: number
  op: string
  output: string
}

export interface DocOpsOutcome {
  results: DocOpResult[]
  failures: OpFailure[]
  /** ops after the first rejection under stop_on_error, never attempted */
  skipped: number
}

const HTML_TOOLS = new Set(['insert_content', 'replace_blocks'])
/** app tools reachable headless besides the html pair; insert_image is built here (no renderer image bridge) */
const SIDE_TOOLS = new Set([
  'insert_chart',
  'edit_chart',
  'set_header_footer',
  'set_page_setup',
  'insert_section_break',
  'reply_comment',
  'resolve_comment',
  'add_comment',
  'delete_comment',
  'read_comments',
  'read_revisions',
  'accept_changes',
  'reject_changes',
  'define_style',
  'list_styles',
  'set_watermark',
  'insert_text_box',
  'insert_footnote',
  'insert_endnote',
  'delete_note',
  'edit_note',
  'read_notes',
])

/**
 * Block-level content controls (w:sdt). These are CLI-only ops: the app has
 * no AI tool for them, so the catalog carries their schema here.
 */
const CONTENT_CONTROL_OPS = ['wrap_content_control', 'unwrap_content_control'] as const

const CONTENT_CONTROL_SCHEMAS: Record<(typeof CONTENT_CONTROL_OPS)[number], JsonSchema> = {
  wrap_content_control: {
    type: 'object',
    properties: {
      startBlockIndex: {
        type: 'integer',
        description:
          'the first block of the range to wrap (0-based, as `genoffice docs read` numbers them)',
      },
      endBlockIndex: {
        type: 'integer',
        description: 'the last block of the range to wrap; defaults to startBlockIndex',
      },
      tag: {
        type: 'string',
        description: 'programmatic tag (w:sdtPr/w:tag): how a downstream check finds the control',
      },
      title: { type: 'string', description: 'human-visible title (w:sdtPr/w:alias)' },
      lock: {
        type: 'string',
        enum: ['none', 'sdtLocked', 'contentLocked', 'sdtContentLocked'],
        description: 'lock state; none writes no lock at all',
      },
    },
    required: ['startBlockIndex'],
  },
  unwrap_content_control: {
    type: 'object',
    properties: {
      tag: {
        type: 'string',
        description:
          'the tag of the control to unwrap (outermost or a nested inner control; the tag may repeat)',
      },
    },
    required: ['tag'],
  },
}

const CONTENT_CONTROL_NOTES: Record<(typeof CONTENT_CONTROL_OPS)[number], string> = {
  wrap_content_control:
    'put a block range into one block-level content control (w:sdt); the blocks stay editable and the control carries the tag/title/lock; `genoffice docs read` shows the control chain on every block in it (contentControls, outermost first) and run-level controls as inlineContentControls',
  unwrap_content_control:
    'remove every content control carrying that tag and leave its blocks as plain body blocks; nested controls unwrap level by level (unwrapping an inner tag keeps the outer shell around the content), inline/run-level controls are reported but not unwrapped',
}

/**
 * Package-level scrubs (remove_parts). CLI-only like the content controls: the
 * app has no AI tool for them, so the catalog carries their schema here.
 */
const PACKAGE_OPS = ['remove_parts'] as const

const PACKAGE_SCHEMAS: Record<(typeof PACKAGE_OPS)[number], JsonSchema> = {
  remove_parts: {
    type: 'object',
    properties: {
      kinds: {
        type: 'array',
        items: { type: 'string', enum: ['customXml', 'webExtensions'] },
        description:
          'part families to remove: customXml (template/DMS data stores: customXml/item*.xml + itemProps*.xml) or webExtensions (task panes/add-ins under word/webextensions/)',
      },
      paths: {
        type: 'array',
        items: { type: 'string' },
        description:
          'explicit part paths relative to the package root (no leading slash), e.g. "word/activeX/activeX1.bin"; unknown paths are ignored and listed',
      },
      dataBinding: {
        type: 'string',
        enum: ['refuse', 'strip'],
        description:
          'a removed customXml store can back content controls through w:dataBinding: refuse (default) fails the batch and names the controls, strip removes the binding and keeps the control and its text',
      },
    },
  },
}

const PACKAGE_NOTES: Record<(typeof PACKAGE_OPS)[number], string> = {
  remove_parts:
    'drop metadata-carrying package parts for a pre-filing scrub (customXml stores, web-extension/add-in parts, or explicit package paths); their relationships, [Content_Types].xml entries and empty folders go with them and every other part keeps its bytes; content controls bound to a removed customXml store refuse the batch unless dataBinding: "strip" unbinds them',
}

export interface ApplyOptions {
  ctx?: PathContext
  /** folder of the ops file, for relative image paths */
  baseDir?: string
  /** record content edits as tracked changes by this author */
  trackAuthor?: string
  mode?: BatchMode
}

/**
 * Every entry goes through the app's executeTool: apply_ops entries as an
 * `apply_ops` call, the html and side tools as themselves. That is what keeps
 * the tool layer's stale-document guard in step (it records the document it
 * last touched), so mixed batches behave like one in-app turn.
 *
 * A dry run executes the batch on the in-memory editor and simply never
 * saves: that is the only way index shifts from earlier entries are taken
 * into account when later ones are validated.
 */
export async function applyDocOps(
  doc: OpenDocument,
  ops: Record<string, unknown>[],
  opts: ApplyOptions = {},
): Promise<DocOpsOutcome> {
  const mode = opts.mode ?? 'atomic'
  const results: DocOpResult[] = []
  const failures: OpFailure[] = []
  const comments = commentsAccess(doc)
  const hf = headerFooterAccess(doc)
  const pageSetup = pageSetupAccess(doc)
  const extras = docExtras(doc)
  const notes = notesAccess(doc)
  const executeTool = (index: number, name: string, input: Record<string, unknown>) =>
    doc.mods.tools.executeTool(
      doc.editor,
      { id: `genoffice-${index}`, name, input },
      doc.numIds,
      opts.trackAuthor ? { author: opts.trackAuthor } : undefined,
      undefined,
      null,
      comments,
      hf,
      undefined,
      pageSetup,
      extras,
      notes,
    )
  for (const [index, op] of ops.entries()) {
    const name = typeof op.op === 'string' ? op.op : ''
    // a rejected op left the document as it was: the executor applies each call whole or not at all
    const rejected = (output: string): boolean => {
      const failure = classifyOpError(index, name, output)
      if (mode === 'atomic') {
        throw new CliError(
          EXIT.usage,
          `op ${index} (${name || '?'}) rejected: ${output}`,
          { failures: [failure] },
          { reason: failure.reason, suggestion: opSuggestion(failure, 'docs') },
        )
      }
      failures.push(failure)
      return true
    }
    let failed = false
    const story = storyScopes(op)
    const clash = storyEditClash(doc, name)
    if (clash) {
      failed = rejected(clash)
    } else if (story) {
      const r = story.scopes
        ? await findReplaceInStories(doc, op, story.scopes, {
            tracked: !!opts.trackAuthor,
            validate: (bodyOp) => {
              const check = doc.mods.ops.executeOps(doc.editor, [bodyOp], { dryRun: true })
              return check.ok ? null : (check.error ?? 'invalid op')
            },
            runBody: async (bodyOp) => {
              const exec = await executeTool(index, 'apply_ops', { ops: [bodyOp] })
              return {
                output: exec.output,
                error: !!exec.isError,
                none: /^No matching blocks/i.test(exec.output),
              }
            },
          })
        : { error: story.error }
      if (r.error) failed = rejected(r.error)
      else results.push({ index, op: name, output: r.output! })
    } else if (name === 'insert_image' || name === 'insert_picture') {
      const r = await insertImage(doc, op, opts, name === 'insert_picture')
      if (r.error) failed = rejected(r.error)
      else results.push({ index, op: name, output: r.output! })
    } else if (name === 'set_watermark' && typeof op.image === 'string') {
      const r = await setPictureWatermark(doc, op, opts)
      if (r.error) failed = rejected(r.error)
      else results.push({ index, op: name, output: r.output! })
    } else if (name === 'set_properties') {
      const r = setDocumentProperties(doc, op)
      if (r.error) failed = rejected(r.error)
      else results.push({ index, op: name, output: r.output! })
    } else if (name === 'remove_parts') {
      const r = await setRemoveParts(doc, op)
      if (r.error) failed = rejected(r.error)
      else results.push({ index, op: name, output: r.output! })
    } else if (name === 'wrap_content_control' || name === 'unwrap_content_control') {
      const r = setContentControl(doc, op, name)
      if (r.error) failed = rejected(r.error)
      else results.push({ index, op: name, output: r.output! })
    } else if (name === 'set_header_footer' && op.section !== undefined) {
      const r = setSectionHeaderFooter(doc, op)
      if (r.error) failed = rejected(r.error)
      else results.push({ index, op: name, output: r.output! })
    } else if (name === 'accept_changes' || name === 'reject_changes') {
      const r = await applyRevisionOp(doc, op, name === 'accept_changes' ? 'accept' : 'reject')
      if (r.error) failed = rejected(r.error)
      else results.push({ index, op: name, output: r.output! })
    } else {
      const call = HTML_TOOLS.has(name)
        ? { name, input: htmlToolInput(doc, name, op) }
        : SIDE_TOOLS.has(name)
          ? { name, input: sideToolInput(doc, name, op) }
          : { name: 'apply_ops', input: { ops: [op] } }
      const exec = await executeTool(index, call.name, call.input)
      // the in-app executor reports a target that matched nothing as a soft result; for a
      // scripted batch that is a wrong index, so the op counts as rejected
      if (exec.isError || /^No matching blocks/i.test(exec.output)) failed = rejected(exec.output)
      else results.push({ index, op: name, output: exec.output })
    }
    if (failed && mode === 'stop_on_error') {
      return { results, failures, skipped: ops.length - index - 1 }
    }
  }
  return { results, failures, skipped: 0 }
}

/**
 * set_properties: the docProps parts (core, extended, custom) are written on
 * save, so the op only records the change; the document body is untouched.
 */
function setDocumentProperties(
  doc: OpenDocument,
  op: Record<string, unknown>,
): { output?: string; error?: string } {
  let changes: PropertyChanges
  try {
    changes = parsePropertyChanges(op)
  } catch (err) {
    return { error: (err as Error).message }
  }
  doc.side.properties = mergePropertyChanges(doc.side.properties, changes)
  return { output: `set document properties: ${describePropertyChanges(changes)}` }
}

/** two set_properties ops in one batch compose: the later value wins, a later clear wipes the earlier values */
function mergePropertyChanges(
  current: PropertyChanges | undefined,
  next: PropertyChanges,
): PropertyChanges {
  if (!current || next.clear) return next
  const merged: PropertyChanges = { ...current }
  if (next.core) merged.core = { ...(current.core ?? {}), ...next.core }
  if (next.app) merged.app = { ...(current.app ?? {}), ...next.app }
  if (next.custom) merged.custom = { ...(current.custom ?? {}), ...next.custom }
  return merged
}

function describePropertyChanges(changes: PropertyChanges): string {
  const parts: string[] = []
  if (changes.clear === 'all') parts.push('clear all')
  for (const section of ['core', 'app', 'custom'] as const) {
    for (const [key, value] of Object.entries(changes[section] ?? {})) {
      parts.push(`${section}.${key}=${value === null ? 'null' : JSON.stringify(value)}`)
    }
  }
  return parts.join(', ')
}

const REMOVE_PARTS_KINDS = ['customXml', 'webExtensions'] as const

const REMOVE_PARTS_FIELDS = new Set(['op', 'paths', 'kinds', 'dataBinding'])

/** Validate a remove_parts op; kinds are de-duplicated and at least one selector is required. */
function parseRemovePartsOp(op: Record<string, unknown>): {
  options?: RemovePartsOptions
  error?: string
} {
  // a silently ignored field would make the scrub quieter than the caller
  // believes: an unknown field is an op error, not a warning (genoffice#2554)
  const unknownFields = Object.keys(op).filter((key) => !REMOVE_PARTS_FIELDS.has(key))
  if (unknownFields.length > 0)
    return {
      error: `remove_parts: unknown field(s) ${unknownFields.map((f) => JSON.stringify(f)).join(', ')} (op, paths, kinds, dataBinding)`,
    }
  const kinds: NonNullable<RemovePartsOptions['kinds']> = []
  if (op.kinds !== undefined) {
    if (!Array.isArray(op.kinds))
      return { error: 'remove_parts needs kinds as an array of customXml | webExtensions' }
    for (const kind of op.kinds) {
      if (!REMOVE_PARTS_KINDS.includes(kind as (typeof REMOVE_PARTS_KINDS)[number]))
        return {
          error: `remove_parts: unknown kind ${JSON.stringify(kind)} (customXml | webExtensions)`,
        }
      const known = kind as (typeof REMOVE_PARTS_KINDS)[number]
      if (!kinds.includes(known)) kinds.push(known)
    }
  }
  const paths: string[] = []
  if (op.paths !== undefined) {
    if (!Array.isArray(op.paths))
      return { error: 'remove_parts needs paths as an array of package paths' }
    for (const path of op.paths) {
      if (typeof path !== 'string' || !path.trim())
        return { error: 'remove_parts: every paths entry must be a non-empty package path' }
      const trimmed = path.trim()
      if (!paths.includes(trimmed)) paths.push(trimmed)
    }
  }
  if (kinds.length === 0 && paths.length === 0)
    return {
      error:
        'remove_parts needs kinds (customXml | webExtensions) or paths (package-relative part paths)',
    }
  if (op.dataBinding !== undefined && op.dataBinding !== 'refuse' && op.dataBinding !== 'strip')
    return { error: 'remove_parts: dataBinding must be "refuse" or "strip"' }
  const options: RemovePartsOptions = {}
  if (kinds.length > 0) options.kinds = kinds
  if (paths.length > 0) options.paths = paths
  if (op.dataBinding === 'refuse' || op.dataBinding === 'strip')
    options.dataBinding = op.dataBinding
  return { options }
}

/** two remove_parts ops in one batch compose: union of kinds/paths, the later explicit dataBinding wins */
function mergeRemoveParts(
  current: RemovePartsOptions | undefined,
  next: RemovePartsOptions,
): RemovePartsOptions {
  const kinds = [...(current?.kinds ?? [])]
  for (const kind of next.kinds ?? []) if (!kinds.includes(kind)) kinds.push(kind)
  const paths = [...(current?.paths ?? [])]
  for (const path of next.paths ?? []) if (!paths.includes(path)) paths.push(path)
  const merged: RemovePartsOptions = {}
  if (kinds.length > 0) merged.kinds = kinds
  if (paths.length > 0) merged.paths = paths
  const dataBinding = next.dataBinding ?? current?.dataBinding
  if (dataBinding) merged.dataBinding = dataBinding
  return merged
}

function describeControlBinding(binding: RemovedPartBinding): string {
  const label = binding.tag ? `"${binding.tag}"` : 'untagged control'
  const id = binding.controlId ? ` w:id ${binding.controlId}` : ''
  return `${label}${id} in ${binding.part}`
}

/** One-line plan/report for remove_parts (the dry-run plan keeps the first line). */
function describeRemovePartsPlan(plan: RemovePartsPlan, options: RemovePartsOptions): string {
  const families = options.kinds?.length ? ` [${options.kinds.join(', ')}]` : ''
  const paths =
    plan.removedPaths.length > 0 ? plan.removedPaths.join(', ') : 'nothing (already absent)'
  const action = options.dataBinding ?? 'refuse'
  const binding =
    plan.dataBindings.length > 0
      ? `; dataBinding: ${action} would unbind ${plan.dataBindings.length} control(s) (${plan.dataBindings.map(describeControlBinding).join(', ')})`
      : `; dataBinding: ${action} (no bound controls)`
  return `remove ${plan.removedPaths.length} package part(s)${families}: ${paths}${binding}`
}

/**
 * remove_parts: the parts are dropped in the final package pass on save, so the
 * op only records the change; the package is planned against the source bytes
 * here so the dry run lists the parts and a dataBinding refusal fails the batch
 * (nothing is written either way). Paths that miss the package or name parts
 * the package depends on are op errors — a scrub must not half-apply silently
 * (genoffice#2554).
 */
async function setRemoveParts(
  doc: OpenDocument,
  op: Record<string, unknown>,
): Promise<{ output?: string; error?: string }> {
  const parsed = parseRemovePartsOp(op)
  if (!parsed.options) return { error: parsed.error! }
  const merged = mergeRemoveParts(doc.side.removeParts, parsed.options)
  const plan = await planRemoveParts(doc.parsed.internal.originalBytes, merged)
  if (plan.refusedPaths.length > 0)
    return { error: removePartsRefusalMessageFor(plan.refusedPaths) }
  if (plan.unknownPaths.length > 0)
    return {
      error: `remove_parts: no such package part(s): ${plan.unknownPaths.join(', ')} (paths are package-relative file paths; globs and folders are not supported)`,
    }
  const strip = merged.dataBinding === 'strip'
  if (plan.dataBindings.length > 0 && !strip)
    return { error: removePartsRefusalMessage(plan.dataBindings) }
  doc.side.removeParts = merged
  return { output: describeRemovePartsPlan(plan, merged) }
}

/** the document properties (core, extended/app, custom) of the open document */
export function listProperties(doc: OpenDocument): DocumentProperties {
  return doc.parsed.properties
}

/** insert_content / insert_chart without a position append at the end; the in-app default ("after the cursor") has no meaning headless. */
function htmlToolInput(
  doc: OpenDocument,
  name: string,
  op: Record<string, unknown>,
): Record<string, unknown> {
  const { op: _op, ...input } = op
  if (name === 'insert_content' && input.afterBlockIndex === undefined) {
    input.afterBlockIndex = doc.editor.state.doc.childCount - 1
  }
  return input
}

function sideToolInput(
  doc: OpenDocument,
  name: string,
  op: Record<string, unknown>,
): Record<string, unknown> {
  const { op: _op, ...input } = op
  if (name === 'insert_chart' && input.afterBlockIndex === undefined) {
    input.afterBlockIndex = doc.editor.state.doc.childCount - 1
  }
  return input
}

const CLI_COMMENT_AUTHOR = 'AI Assistant'

const commentDate = (): string => new Date().toISOString().replace(/\.\d{3}Z$/, 'Z')

function commentsAccess(doc: OpenDocument): AiCommentsAccess {
  const { side } = doc
  return {
    list: () => side.comments,
    add: (range, text, meta) => {
      const id = doc.mods.comments.nextCommentId(side.comments)
      if (!doc.mods.comments.addCommentToRange(doc.editor, range.from, range.to, id)) return null
      side.comments.push({
        id,
        author: meta.author ?? CLI_COMMENT_AUTHOR,
        ...(meta.initials ? { initials: meta.initials } : {}),
        date: commentDate(),
        text,
      })
      side.commentsDirty = true
      return id
    },
    remove: (id) => {
      const victims = new Set([
        id,
        ...side.comments.filter((c) => c.parentId === id).map((c) => c.id),
      ])
      if (!side.comments.some((c) => c.id === id)) return false
      for (const v of victims) doc.mods.comments.removeCommentFromDoc(doc.editor, v)
      side.comments = side.comments.filter((c) => !victims.has(c.id))
      side.commentsDirty = true
      return true
    },
    reply: (parentId, text) => {
      const id = doc.mods.comments.nextCommentId(side.comments)
      if (!doc.mods.comments.addReplyToCommentRange(doc.editor, parentId, id)) return false
      side.comments.push({ id, author: CLI_COMMENT_AUTHOR, date: commentDate(), text, parentId })
      side.commentsDirty = true
      return true
    },
    resolve: (id) => {
      if (!side.comments.some((c) => c.id === id)) return false
      side.comments = side.comments.map((c) =>
        c.id === id || c.parentId === id ? { ...c, done: true } : c,
      )
      side.commentsDirty = true
      return true
    },
  }
}

function notesAccess(doc: OpenDocument): AiNotesAccess {
  const { side } = doc
  const listOf = (kind: NoteKind) => (kind === 'footnote' ? side.footnotes : side.endnotes)
  const setList = (kind: NoteKind, next: NoteInfo[]) => {
    if (kind === 'footnote') side.footnotes = next
    else side.endnotes = next
    side.notesDirty = true
  }
  return {
    list: listOf,
    add: (kind, text) => {
      const id = nextNoteId(listOf(kind))
      setList(kind, [...listOf(kind), { id, text }])
      return id
    },
    remove: (kind, id) => {
      if (!listOf(kind).some((n) => n.id === id)) return false
      setList(
        kind,
        listOf(kind).filter((n) => n.id !== id),
      )
      return true
    },
    replace: (kind, id, next) => {
      if (!listOf(kind).some((n) => n.id === id)) return false
      setList(
        kind,
        listOf(kind).map((n) => (n.id === id ? next : n)),
      )
      return true
    },
    protectedMarkBlock: (kind, id) =>
      doc.mods.noteOps.protectedNoteMarkBlock(
        doc.editor.state.doc,
        (block) => protectedXml(doc, block),
        kind,
        id,
      ),
  }
}

export interface NoteSummary {
  kind: NoteKind
  id: string
  /** display number by document order of the reference marks; absent when the text has no mark */
  num?: number
  blockIndex?: number
  text: string
}

/** Footnotes and endnotes with the block holding their reference mark; ids as delete_note takes them. */
export function listNotes(doc: OpenDocument): NoteSummary[] {
  const anchors = doc.mods.noteOps.noteAnchors(doc.editor.state.doc)
  // marks inside protected blocks are only in the block XML; the parse numbered those
  const inXml = new Map<string, number>()
  doc.editor.state.doc.forEach((block, _offset, blockIndex) => {
    if (block.type.name !== 'docProtected') return
    const xml = protectedXml(doc, block)
    for (const m of xml.matchAll(/<w:(footnote|endnote)Reference\b[^>]*\bw:id="([^"]+)"/g)) {
      inXml.set(`${m[1]}:${m[2]}`, blockIndex)
    }
  })
  const parsedNumbers = doc.parsed.noteNumbers as Record<string, number> | undefined
  const summarize = (kind: NoteKind, notes: NoteInfo[]) =>
    notes.map((n) => {
      const key = `${kind}:${n.id}`
      const a = anchors.get(key)
      const xmlBlock = inXml.get(key)
      const num = a?.num ?? parsedNumbers?.[key]
      const blockIndex = a?.blockIndex ?? xmlBlock
      return {
        kind,
        id: n.id,
        ...(num !== undefined ? { num } : {}),
        ...(blockIndex !== undefined ? { blockIndex } : {}),
        text: n.text,
      }
    })
  return [...summarize('footnote', doc.side.footnotes), ...summarize('endnote', doc.side.endnotes)]
}

export interface FieldSummary {
  blockIndex: number
  /** field keyword: SEQ, REF, DATE, PAGE, TOC … */
  type: string
  /** full instruction text */
  instr: string
  /** cached result as the document shows it */
  result: string
  /** Word recomputes the field when the file opens */
  dirty: boolean
  /** the field sits in a protected block (only Word or updateFields-free rebuilds change it) */
  protected?: true
}

const keywordOf = (instr: string) => /^\s*([A-Za-z]+)/.exec(instr)?.[1]?.toUpperCase() ?? ''

/** complex (fldChar) fields at depth 1 and fldSimple fields in a block's XML */
function xmlFields(xml: string): Array<Pick<FieldSummary, 'instr' | 'result' | 'dirty'>> {
  const out: Array<Pick<FieldSummary, 'instr' | 'result' | 'dirty'>> = []
  const decode = (t: string) =>
    t
      .replace(/&quot;/g, '"')
      .replace(/&apos;/g, "'")
      .replace(/&lt;/g, '<')
      .replace(/&gt;/g, '>')
      .replace(/&amp;/g, '&')
  let depth = 0
  let instr = ''
  let result: string | null = null
  let dirty = false
  const simple: Array<{ instr: string; dirty: boolean; result: string }> = []
  const re =
    /<w:fldChar\b([^>]*)\/?>|<w:instrText\b[^>]*>([\s\S]*?)<\/w:instrText>|<w:t\b[^>]*>([^<]*)<\/w:t>|<w:fldSimple\b([^>]*)>|<\/w:fldSimple>/g
  for (const m of xml.matchAll(re)) {
    if (m[1] !== undefined) {
      const type = /w:fldCharType="(\w+)"/.exec(m[1])?.[1]
      if (type === 'begin') {
        depth++
        if (depth === 1) {
          instr = ''
          result = null
          dirty = /\bw:dirty="(?:true|1)"/.test(m[1])
        }
      } else if (type === 'separate') {
        if (depth === 1) result = ''
      } else if (type === 'end') {
        if (depth === 1)
          out.push({ instr: decode(instr).trim(), result: decode(result ?? ''), dirty })
        depth = Math.max(0, depth - 1)
      }
    } else if (m[2] !== undefined) {
      if (depth === 1 && result === null) instr += m[2]
    } else if (m[3] !== undefined) {
      if (depth === 1 && result !== null) result += m[3]
      else if (depth === 0 && simple.length) simple[simple.length - 1]!.result += m[3]
    } else if (m[4] !== undefined) {
      simple.push({
        instr: decode(/\bw:instr="([^"]*)"/.exec(m[4])?.[1] ?? '').trim(),
        dirty: /\bw:dirty="(?:true|1)"/.test(m[4]),
        result: '',
      })
    } else {
      const done = simple.pop()
      if (done) out.push({ instr: done.instr, result: decode(done.result), dirty: done.dirty })
    }
  }
  return out
}

function protectedXml(doc: OpenDocument, block: Editor['state']['doc']): string {
  if (typeof block.attrs.genXml === 'string') return block.attrs.genXml
  const docxIndex = block.attrs.docxIndex
  return (typeof docxIndex === 'number' ? doc.parsed.blocks[docxIndex]?.originalXml : null) ?? ''
}

/** Every field with its block: editable inline fields from the editor, the rest from the block XML. */
export function listFields(doc: OpenDocument): FieldSummary[] {
  const out: FieldSummary[] = []
  doc.editor.state.doc.forEach((block, _offset, blockIndex) => {
    if (block.type.name === 'docProtected') {
      for (const f of xmlFields(protectedXml(doc, block))) {
        out.push({ blockIndex, type: keywordOf(f.instr), ...f, protected: true })
      }
      return
    }
    // a result split by formatting is one field: join text nodes that touch and carry the same mark
    type FieldMark = Editor['state']['doc']['marks'][number]
    let prev: { mark: FieldMark; end: number; field: FieldSummary } | null = null
    block.descendants((node, pos) => {
      if (!node.isText) return true
      const instr = node.marks.find((m) => m.type.name === 'instrField')
      const ref = node.marks.find((m) => m.type.name === 'refField')
      const mark = instr ?? ref
      if (!mark) return true
      if (prev && prev.end === pos && prev.mark.eq(mark)) {
        prev.field.result += node.text ?? ''
        prev.end += node.nodeSize
        return true
      }
      const field: FieldSummary = instr
        ? {
            blockIndex,
            type: keywordOf(String(instr.attrs.instr)),
            instr: String(instr.attrs.instr),
            result: node.text ?? '',
            dirty: instr.attrs.dirty === true,
          }
        : {
            blockIndex,
            type: 'REF',
            instr: mark.attrs.instr
              ? String(mark.attrs.instr).trim()
              : `REF ${String(mark.attrs.name)} \\h`,
            result: node.text ?? '',
            dirty: mark.attrs.dirty === true,
          }
      out.push(field)
      prev = { mark, end: pos + node.nodeSize, field }
      return true
    })
  })
  return out
}

const slotOf = (kind: 'header' | 'footer', view: HfView): HfSlot =>
  view === 'default' ? kind : `${kind}${view === 'first' ? 'First' : 'Even'}`

export interface HeaderFooterSectionState {
  index: number
  firstBlock: number
  lastBlock: number
  header: string
  footer: string
  headerFirst: string | null
  footerFirst: string | null
  headerEven: string | null
  footerEven: string | null
  readOnly?: HeaderFooterReadOnly
}

/** per slot, the text of its text boxes and bound controls: shown, never set by set_header_footer */
export type HeaderFooterReadOnly = Partial<
  Record<'header' | 'footer' | 'headerFirst' | 'footerFirst' | 'headerEven' | 'footerEven', string>
>

export interface HeaderFooterState {
  header: string
  footer: string
  headerFirst: string | null
  footerFirst: string | null
  headerEven: string | null
  footerEven: string | null
  titlePg: boolean
  evenOddHf: boolean
  multiSection: boolean
  readOnly?: HeaderFooterReadOnly
  /**
   * Per-section text, indexed the way set_header_footer{section} addresses sections
   * (0-based, the order `docs read --sections` lists). An edit that targeted one
   * section is visible here, so read and write agree.
   */
  sections: HeaderFooterSectionState[]
  /** the default header's watermark: text, picture, or none; pending set_watermark results included */
  watermark: WatermarkState
}

export type WatermarkState =
  | { kind: 'none'; text: null }
  | { kind: 'text'; text: string }
  | { kind: 'picture'; text: null; widthPt: number; heightPt: number; washout: boolean }

function watermarkState(doc: OpenDocument): WatermarkState {
  const { side, parsed } = doc
  if (side.watermark !== undefined) {
    const wm = side.watermark
    if (wm === null) return { kind: 'none', text: null }
    if ('image' in wm) {
      // the frame is sized against the page on save; report the natural size until then
      const box = { widthPt: (wm.image.widthPx * 72) / 96, heightPt: (wm.image.heightPx * 72) / 96 }
      const f = wm.scale === undefined ? 1 : wm.scale / 100
      return {
        kind: 'picture',
        text: null,
        widthPt: Math.round(box.widthPt * f * 100) / 100,
        heightPt: Math.round(box.heightPt * f * 100) / 100,
        washout: wm.washout !== false,
      }
    }
    return { kind: 'text', text: wm.text }
  }
  if (side.watermarkText) return { kind: 'text', text: side.watermarkText }
  const pic = parsed.watermarkPicture
  if (pic)
    return {
      kind: 'picture',
      text: null,
      widthPt: pic.widthPt,
      heightPt: pic.heightPt,
      washout: pic.washout,
    }
  return { kind: 'none', text: null }
}

/** Key of a pending per-section header/footer edit: its break paragraph (docxIndex) + kind + variant. */
function sectionHfKey(lastBlockIndex: number, kind: 'header' | 'footer', variant: HfView): string {
  return variant === 'default'
    ? `${lastBlockIndex}:${kind}`
    : `${lastBlockIndex}:${kind}:${variant}`
}

/**
 * The current value of one section's header/footer: that section's pending edit,
 * the nearest earlier section's part it inherits (Word's "same as previous"), or the
 * document-level strip of a document without header/footer references.
 */
function resolveSectionHf(
  doc: OpenDocument,
  sections: SectionInfo[],
  si: number,
  kind: 'header' | 'footer',
  variant: HfView,
): HeaderFooter | null {
  const { side, parsed } = doc
  const section = sections[si]!
  const own = side.hfSection.get(sectionHfKey(section.lastBlockIndex, kind, variant))
  if (own) return own.hf
  // the last section's pending edit lives in the trailing-options slots saveDocument reads
  if (si === sections.length - 1) {
    const slot = slotOf(kind, variant)
    if (side.hfDirty.has(slot)) return side.hf[slot] ?? null
  }
  // walking back from si, the nearest section with a pending part or a parsed reference owns it
  for (let i = si; i >= 0; i--) {
    const pending = side.hfSection.get(sectionHfKey(sections[i]!.lastBlockIndex, kind, variant))
    if (pending) return pending.hf
    const ref = (kind === 'header' ? sections[i]!.headerRefs : sections[i]!.footerRefs)[variant]
    if (!ref) continue
    const info = parsed.hfParts?.[ref]
    return info ? hfFromPart(info) : null
  }
  // Word inherits forward only: with a reference somewhere later, this section shows nothing
  const anyRef = sections.some(
    (s) => (kind === 'header' ? s.headerRefs : s.footerRefs)[variant] !== undefined,
  )
  return anyRef ? null : (side.hf[slotOf(kind, variant)] ?? null)
}

function sectionHfText(
  doc: OpenDocument,
  sections: SectionInfo[],
  si: number,
  kind: 'header' | 'footer',
  variant: HfView,
): string {
  const value = resolveSectionHf(doc, sections, si, kind, variant)
  return value ? doc.mods.hfText.hfEditText(value) : ''
}

export function headerFooterState(doc: OpenDocument): HeaderFooterState {
  const { side } = doc
  const textOf = (slot: HfSlot) => {
    const v = side.hf[slot]
    return v ? doc.mods.hfText.hfEditText(v) : ''
  }
  const sections = readSections(doc.parsed)
  const readOnlyOf = (
    values: Array<[keyof HeaderFooterReadOnly, HeaderFooter | null | undefined]>,
  ): { readOnly?: HeaderFooterReadOnly } => {
    const readOnly: HeaderFooterReadOnly = {}
    for (const [slot, value] of values) {
      const text = value ? doc.mods.hfText.hfShownOnlyText(value) : ''
      if (text) readOnly[slot] = text
    }
    return Object.keys(readOnly).length > 0 ? { readOnly } : {}
  }
  const slots = (first: boolean, pick: (slot: HfSlot) => HeaderFooter | null | undefined) =>
    readOnlyOf([
      ['header', pick('header')],
      ['footer', pick('footer')],
      ['headerFirst', first ? pick('headerFirst') : null],
      ['footerFirst', first ? pick('footerFirst') : null],
      ['headerEven', side.evenOddHf ? pick('headerEven') : null],
      ['footerEven', side.evenOddHf ? pick('footerEven') : null],
    ])
  const VIEW: Record<HfSlot, ['header' | 'footer', HfView]> = {
    header: ['header', 'default'],
    footer: ['footer', 'default'],
    headerFirst: ['header', 'first'],
    footerFirst: ['footer', 'first'],
    headerEven: ['header', 'even'],
    footerEven: ['footer', 'even'],
  }
  return {
    header: textOf('header'),
    footer: textOf('footer'),
    headerFirst: side.titlePg ? textOf('headerFirst') : null,
    footerFirst: side.titlePg ? textOf('footerFirst') : null,
    headerEven: side.evenOddHf ? textOf('headerEven') : null,
    footerEven: side.evenOddHf ? textOf('footerEven') : null,
    titlePg: side.titlePg,
    evenOddHf: side.evenOddHf,
    multiSection: sections.length > 1,
    ...slots(side.titlePg, (slot) => side.hf[slot]),
    sections: sections.map((section, index) => ({
      index,
      firstBlock: section.firstBlockIndex,
      lastBlock: section.lastBlockIndex,
      header: sectionHfText(doc, sections, index, 'header', 'default'),
      footer: sectionHfText(doc, sections, index, 'footer', 'default'),
      headerFirst: section.titlePg ? sectionHfText(doc, sections, index, 'header', 'first') : null,
      footerFirst: section.titlePg ? sectionHfText(doc, sections, index, 'footer', 'first') : null,
      headerEven: side.evenOddHf ? sectionHfText(doc, sections, index, 'header', 'even') : null,
      footerEven: side.evenOddHf ? sectionHfText(doc, sections, index, 'footer', 'even') : null,
      ...slots(section.titlePg, (slot) => resolveSectionHf(doc, sections, index, ...VIEW[slot])),
    })),
    watermark: watermarkState(doc),
  }
}

/** The default variant is written to the trailing section's part, as the app does for single-section documents. */
function headerFooterAccess(doc: OpenDocument): {
  read(): HeaderFooterState
  set(kind: 'header' | 'footer', view: HfView, text: string): string | null
} {
  const { side } = doc
  return {
    read: () => headerFooterState(doc),
    set: (kind, view, text) => {
      if (view === 'first' && !side.titlePg) {
        side.titlePg = true
        side.titlePgDirty = true
      }
      if (view === 'even' && !side.evenOddHf) {
        side.evenOddHf = true
        side.evenOddHfDirty = true
      }
      const slot = slotOf(kind, view)
      side.hf[slot] = doc.mods.hfText.applyHfText(side.hf[slot] ?? null, text)
      side.hfDirty.add(slot)
      return null
    },
  }
}

/**
 * set_header_footer with an explicit `section` (0-based, the numbering `docs read
 * --sections` prints). The edit is routed the way the app routes it: the trailing
 * section keeps using the save's trailing-options slots, every other section goes
 * through SaveOptions.sectionHf keyed by its break paragraph.
 */
function setSectionHeaderFooter(
  doc: OpenDocument,
  op: Record<string, unknown>,
): { output?: string; error?: string } {
  const kind = op.kind
  if (kind !== 'header' && kind !== 'footer') return { error: 'kind must be "header" or "footer"' }
  const view = op.view === undefined ? 'default' : op.view
  if (view !== 'default' && view !== 'first' && view !== 'even')
    return { error: 'view must be "default", "first" or "even"' }
  if (typeof op.text !== 'string') return { error: 'text must be a string' }
  // a doubly escaped newline arrives as the two characters backslash-n
  const text = op.text.includes('\n') ? op.text : op.text.replace(/\\n/g, '\n')
  if (text.length > 2000)
    return { error: 'text is too long for a header/footer (2000 characters max)' }
  const sections = readSections(doc.parsed)
  if (sections.length === 0) return { error: 'the document has no sections yet' }
  const section = op.section
  if (
    typeof section !== 'number' ||
    !Number.isInteger(section) ||
    section < 0 ||
    section >= sections.length
  )
    return {
      error: `section must be an integer 0-${sections.length - 1} (the document has ${sections.length} section${sections.length === 1 ? '' : 's'})`,
    }
  const { side } = doc
  const pageSetup = pageSetupAccess(doc)
  // a section break inserted earlier in this same batch exists only in the editor:
  // the engine's per-section save routing addresses parsed sections, so the indexes
  // would not line up
  if (pageSetup.list().length !== sections.length)
    return {
      error:
        'set_header_footer{section} addresses the saved sections; apply the section break in its own `genoffice docs apply` first, then edit the header/footer',
    }
  if (view === 'even' && !side.evenOddHf) {
    side.evenOddHf = true
    side.evenOddHfDirty = true
  }
  const next = doc.mods.hfText.applyHfText(
    resolveSectionHf(doc, sections, section, kind, view),
    text,
  )
  const slot = slotOf(kind, view)
  if (section === sections.length - 1) {
    if (view === 'first' && !sections[section]!.titlePg) {
      side.titlePg = true
      side.titlePgDirty = true
    }
    side.hf[slot] = next
    side.hfDirty.add(slot)
  } else {
    if (view === 'first' && !sections[section]!.titlePg) {
      // a first-page part is only used by a section carrying <w:titlePg/>
      const current = pageSetup.current(section)
      if (!current) return { error: `section ${section} does not exist` }
      const failure = pageSetup.set(section, { settings: current.settings, titlePg: true })
      if (failure) return { error: failure }
    }
    side.hfSection.set(sectionHfKey(sections[section]!.lastBlockIndex, kind, view), {
      lastBlockIndex: sections[section]!.lastBlockIndex,
      kind,
      variant: view,
      hf: next,
    })
  }
  const where = sections.length > 1 ? ` of section ${section} (0-based)` : ''
  return {
    output: `Updated the ${kind}${view !== 'default' ? ` (${view}-page variant)` : ''}${where}.`,
  }
}

const IMAGE_MIMES = new Set(['image/png', 'image/jpeg', 'image/gif'])

/**
 * The app's insert_image / insert_picture download through the renderer
 * bridge and measure with an <img>; neither exists here, so the node is built
 * from the bytes directly, then the executor is told the document is still
 * the one it saw. `picture` = the sized / floating insert_picture variant.
 */
async function insertImage(
  doc: OpenDocument,
  op: Record<string, unknown>,
  opts: ApplyOptions,
  picture = false,
): Promise<{ output?: string; error?: string }> {
  const url = typeof op.url === 'string' ? op.url.trim() : ''
  if (!url) return { error: 'url must be a local path, a data: URL or an http(s) URL' }
  if (!opts.ctx) return { error: 'image sources need a path context' }
  const source = await readImageSource(url, opts.ctx, opts.baseDir)
  if (!source) return { error: `image not found or not downloadable: ${url}` }
  const size = imageSize(source.bytes)
  if (!size || !source.mime || !IMAGE_MIMES.has(source.mime)) {
    return { error: 'unsupported image format (only png, jpg and gif can be embedded)' }
  }
  const at = doc.mods.floating.insertPosition(doc.editor, op.afterBlockIndex)
  if ('error' in at) return { error: at.error }
  const base64 = Buffer.from(source.bytes).toString('base64')
  const mime = source.mime as 'image/png' | 'image/jpeg' | 'image/gif'
  let float: FloatSpec | undefined
  if (picture && op.float !== undefined) {
    const r = doc.mods.floating.resolveFloat(op.float)
    if ('error' in r) return { error: r.error }
    float = r.float
  }
  const built = doc.mods.floating.pictureNode({
    base64,
    mime,
    naturalWidth: size.width,
    naturalHeight: size.height,
    label: picture ? 'Picture' : 'Image',
    ...(picture
      ? {
          width: op.width,
          height: op.height,
          float,
          ...(typeof op.altText === 'string' ? { altText: op.altText } : {}),
        }
      : { width: `${Math.min(size.width, Number(op.maxWidthPx) || 480)}px` }),
  })
  if ('error' in built) return { error: built.error }
  doc.editor.chain().insertContentAt(at.pos, built.node).run()
  doc.mods.tools.markDocSeen(doc.editor)
  return {
    output: `Inserted the ${float ? 'floating ' : ''}${picture ? 'picture' : 'image'} (${built.widthPx}x${built.heightPx}px) after block ${at.after}.`,
  }
}

/** set_watermark with an image: the app downloads through the renderer bridge; here the bytes come from a path / data: / http(s) URL. */
async function setPictureWatermark(
  doc: OpenDocument,
  op: Record<string, unknown>,
  opts: ApplyOptions,
): Promise<{ output?: string; error?: string }> {
  const url = String(op.image).trim()
  if (!url) return { error: 'image must be a local path, a data: URL or an http(s) URL' }
  if (!opts.ctx) return { error: 'image sources need a path context' }
  const source = await readImageSource(url, opts.ctx, opts.baseDir)
  if (!source) return { error: `image not found or not downloadable: ${url}` }
  const size = imageSize(source.bytes)
  if (!size || !source.mime || !IMAGE_MIMES.has(source.mime)) {
    return { error: 'unsupported image format (only png, jpg and gif can be embedded)' }
  }
  const resolved = doc.mods.floating.resolvePictureWatermark(op, {
    base64: Buffer.from(source.bytes).toString('base64'),
    mime: source.mime as 'image/png' | 'image/jpeg' | 'image/gif',
    widthPx: size.width,
    heightPx: size.height,
  })
  if ('error' in resolved) return { error: resolved.error }
  doc.side.watermark = resolved.spec
  return { output: `Picture watermark set (${size.width}x${size.height}px source).` }
}

type DocExtras = NonNullable<Parameters<Modules['tools']['executeTool']>[10]>

/** styles.xml catalog plus this batch's define_style entries, and the header watermark. */
function docExtras(doc: OpenDocument): DocExtras {
  return {
    styles: {
      list: () => listStyles(doc),
      upsert: (up) => {
        const prev = doc.side.styleUpserts.get(up.styleId)
        doc.side.styleUpserts.set(
          up.styleId,
          prev
            ? {
                ...prev,
                ...up,
                pPr: up.pPr || prev.pPr ? { ...prev.pPr, ...up.pPr } : undefined,
                rPr: up.rPr || prev.rPr ? { ...prev.rPr, ...up.rPr } : undefined,
              }
            : up,
        )
        return null
      },
    },
    watermark: {
      current: () => watermarkState(doc).text,
      set: (spec) => {
        doc.side.watermark = spec
        return null
      },
    },
  }
}

export interface StyleSummary {
  styleId: string
  name: string
  type: 'paragraph' | 'character' | 'table'
  basedOn?: string
  headingLevel?: number
  /** blocks (paragraphs, headings, list items, runs) carrying the style */
  inUse: number
  /** defined or changed by this batch, not saved yet */
  pending?: boolean
}

/** Every style the document defines (plus pending define_style entries), with usage counts. */
export function listStyles(doc: OpenDocument): StyleSummary[] {
  const counts = new Map<string, number>()
  const headings = new Map<number, number>()
  const bump = (id: string) => counts.set(id, (counts.get(id) ?? 0) + 1)
  doc.editor.state.doc.descendants((node) => {
    if (typeof node.attrs?.styleId === 'string' && node.attrs.styleId) bump(node.attrs.styleId)
    else if (node.type.name === 'docHeading') {
      const level = Number(node.attrs.level) || 1
      headings.set(level, (headings.get(level) ?? 0) + 1)
    }
    for (const mark of node.marks) {
      if (typeof mark.attrs?.styleId === 'string' && mark.attrs.styleId) bump(mark.attrs.styleId)
    }
    return true
  })
  const out = new Map<string, StyleSummary>()
  for (const s of doc.parsed.styles.values()) {
    if (s.linkedCharShell) continue
    let inUse = counts.get(s.styleId) ?? 0
    if (s.headingLevel && /^Heading[1-9]$/.test(s.styleId))
      inUse += headings.get(s.headingLevel) ?? 0
    out.set(s.styleId, {
      styleId: s.styleId,
      name: s.name,
      type: s.type,
      ...(s.basedOn ? { basedOn: s.basedOn } : {}),
      ...(s.headingLevel ? { headingLevel: s.headingLevel } : {}),
      inUse,
    })
  }
  const parsed = (id: string) => doc.parsed.styles.get(id)
  for (const up of doc.side.styleUpserts.values()) {
    const cur = out.get(up.styleId)
    const basedOn = up.basedOn === undefined ? cur?.basedOn : (up.basedOn ?? undefined)
    const headingLevel = pendingHeadingLevel(
      up.styleId,
      (id) => doc.side.styleUpserts.get(id),
      parsed,
    )
    out.set(up.styleId, {
      styleId: up.styleId,
      name: up.name ?? cur?.name ?? up.styleId,
      type: cur?.type ?? up.type ?? 'paragraph',
      ...(basedOn ? { basedOn } : {}),
      ...(headingLevel ? { headingLevel } : {}),
      inUse: cur?.inUse ?? counts.get(up.styleId) ?? 0,
      pending: true,
    })
  }
  return [...out.values()]
}

export interface CommentSummary extends CommentInfo {
  blockIndex?: number
  anchorText?: string
}

/** Every comment with the block its anchor sits in, ids as reply_comment / resolve_comment / delete_comment take them. */
export function listComments(doc: OpenDocument): CommentSummary[] {
  const anchors = doc.mods.protocol.commentAnchors(doc.editor)
  return doc.side.comments.map((c) => {
    const a = anchors.get(c.parentId ?? c.id)
    const base = { ...c, done: c.done === true }
    return a ? { ...base, blockIndex: a.blockIndex, anchorText: a.excerpt } : base
  })
}

export interface RevisionSummary {
  /** positional: r1 = first pending change in document order; renumbered after every edit */
  id: string
  type: 'insertion' | 'deletion' | 'formatting' | 'move'
  kind: string
  author: string
  date?: string
  blockIndex: number
  text: string
  /** formatting changes: `field: old → new` pairs */
  change?: string
}

/** Pending tracked changes in document order, ids as accept_changes / reject_changes take them. */
export function listRevisions(doc: OpenDocument): RevisionSummary[] {
  return doc.mods.revisionOps
    .listRevisionEntries(doc.editor.state.doc)
    .map(({ from: _from, to: _to, ...rest }) => rest)
}

const CONTENT_OPS = [
  'insert_content',
  'replace_blocks',
  'insert_image',
  'insert_picture',
  'insert_text_box',
  'insert_chart',
  'edit_chart',
  'set_header_footer',
  'set_page_setup',
  'insert_section_break',
  'set_watermark',
  'define_style',
  'add_comment',
  'reply_comment',
  'resolve_comment',
  'accept_changes',
  'reject_changes',
  'insert_footnote',
  'insert_endnote',
  'edit_note',
  'delete_note',
  'delete_comment',
  'set_properties',
] as const

const CONTENT_NOTES: Record<(typeof CONTENT_OPS)[number], string> = {
  insert_content: 'new blocks after an index (-1 = start of document; omitted = end of document)',
  replace_blocks:
    "rewrite a block range; the new blocks inherit the replaced blocks' paragraph and text formatting",
  insert_image:
    'url is a local path (absolute, or relative to the current directory then to the ops file), a data: URL or an http(s) URL; png/jpg/gif; scaled down to maxWidthPx; appended when afterBlockIndex is omitted',
  insert_picture:
    'sized / floating variant of insert_image (same url forms); width/height/float offsets take "2.54cm", "1in", "72pt", "96px" or points; float.anchor paragraph|page|margin, float.wrap square|tight|topAndBottom|behind|inFront',
  insert_text_box:
    'floating text box anchored after a block; x/y/width/height in cm/in/pt/px; anchor paragraph (default) or page; wrap topAndBottom (text resumes below) or none',
  set_watermark:
    'watermark behind every page, written into the page header (Word Design > Watermark): gray text (color "#RRGGBB", opacity 0-1, diagonal true/false) or a picture (image = local path / data: / http(s) URL; scale percent, default fits the margins; washout true/false); text null or image null removes it',
  define_style:
    'create or patch a style in styles.xml; only the given fields change; put it on paragraphs with the block op { op: "applyStyle", target, styleId }; `genoffice docs read --styles` lists ids',
  insert_chart:
    'native Word chart; values per series match the categories; appended when afterBlockIndex is omitted',
  edit_chart:
    'change the data of a chart block (`genoffice docs read` lists blocks with kind "chart" and their data; `--full` for long ones); counts must match the original, null keeps a position',
  set_header_footer:
    'plain text, \\n between lines, {PAGE} / {NUMPAGES} become page-number fields, "" clears; pictures, text boxes, data-bound controls and table rows are not part of the text and stay as they are (`genoffice docs read --header-footer` returns text-box and bound-control text under readOnly; it cannot be set here); view first/even switches the different-first-page / odd-even setting on; section picks one section (0-based, `genoffice docs read --sections`; omitted = the trailing section); `genoffice docs read --header-footer` shows the text of every section',
  set_page_setup:
    'paper (A3/A4/A5/B5/Letter/Legal/Tabloid) or width/height, orientation, margins {top,right,bottom,left,header,footer,gutter}, columns {count,spacing}, titlePg, pageNumberStart/pageNumberFormat; lengths as "2.54cm" / "1in" / "72pt" or twips; section or blockIndex picks one section, neither = all; `genoffice docs read --sections` lists them',
  insert_section_break:
    'the blocks after afterBlockIndex become a new section (a copy of the current setup, then change it with set_page_setup section: N); type nextPage (default) / continuous / evenPage / oddPage',
  add_comment:
    'new thread on a block, or on an exact text span inside it (occurrence picks one of several matches); the document text is untouched; author defaults to "AI Assistant"',
  reply_comment: 'ids from `genoffice docs read --comments`; replies attach to the thread root',
  resolve_comment: 'ids from `genoffice docs read --comments`',
  accept_changes:
    'selector: all: true, ids from `genoffice docs read --revisions` (positional, re-read after every edit), or author / type / blockIndex / blockRange / before; insertions become plain text, deleted text goes, moved text stays at its destination; all / author / type / before also cover headers, footers, footnotes and endnotes',
  reject_changes:
    'same selector as accept_changes; inserted text goes, deleted text comes back, formatting reverts',
  insert_footnote:
    'a superscript reference mark goes into blockIndex (right after afterText, else at the block end) and the note text prints at the page bottom; `genoffice docs read --notes` lists notes',
  insert_endnote: 'like insert_footnote, but the note text collects at the end of the document',
  edit_note:
    'findReplace inside one footnote or endnote (id from `genoffice docs read --notes`; kind only when a footnote and an endnote share the id): every occurrence of find becomes replace, the note keeps its id, reference mark and formatting; matchCase defaults to true',
  delete_note:
    'kind footnote|endnote and an id from `genoffice docs read --notes`; removes the reference mark too',
  delete_comment:
    'removes the comment and its anchor; a thread root with replies needs withReplies: true, a reply id removes just that reply',
  set_properties:
    'the document properties of the file: core (title, subject, creator, keywords, description, lastModifiedBy, revision, created, modified, category, contentStatus, identifier, language, version), app (template, totalTime, pages, words, characters, application, docSecurity, lines, paragraphs, scaleCrop, company, linksUpToDate, charactersWithSpaces, sharedDoc, hyperlinksChanged, hyperlinkBase, appVersion, manager) and custom (by name); a string sets a value, a number or boolean gives a typed custom value (i4/bool; an existing i4/i8/r8/bool/filetime/date property keeps its vt type when the value fits), null removes the property, clear: "all" empties all three parts; `genoffice docs read --properties` lists the current ones with their customTypes',
}

const AFTER_BLOCK_INDEX =
  'insert after this block index; -1 = start of document; omitted = end of document'

const INSERT_IMAGE_SCHEMA: JsonSchema = {
  type: 'object',
  properties: {
    url: { type: 'string', description: 'local path, data: URL or http(s) URL of a png/jpg/gif' },
    maxWidthPx: { type: 'integer', description: 'maximum width in px, default 480' },
    afterBlockIndex: { type: 'integer', description: AFTER_BLOCK_INDEX },
  },
  required: ['url'],
}

/** set_properties: the text values of a core/app property, by key (a string sets, null removes) */
const PROPERTY_VALUES: JsonSchema = {
  type: 'object',
  additionalProperties: { type: ['string', 'null'] },
}

/** set_properties.custom: text stays lpwstr, a number/boolean keeps or takes a typed vt value */
const CUSTOM_PROPERTY_VALUES: JsonSchema = {
  type: 'object',
  additionalProperties: { type: ['string', 'number', 'boolean', 'null'] },
}

const SET_PROPERTIES_SCHEMA: JsonSchema = {
  type: 'object',
  properties: {
    core: {
      ...PROPERTY_VALUES,
      description:
        'core properties by friendly key (title, subject, creator, keywords, description, lastModifiedBy, …); a string sets the value, null removes the element',
    },
    app: {
      ...PROPERTY_VALUES,
      description:
        'extended (app) properties by friendly key (company, template, application, manager, …); a string sets the value, null removes the element',
    },
    custom: {
      ...CUSTOM_PROPERTY_VALUES,
      description:
        'custom properties by name (MatterId, Reviewer, …): a string stores vt:lpwstr, a number vt:i4 (or i8/r8 when out of int32), a boolean vt:bool; an existing typed property keeps its vt type when the value fits it (i4/i8/r8/ui*/bool/filetime/date); null removes the property',
    },
    clear: {
      type: 'string',
      enum: ['all'],
      description: 'remove every property of all three parts',
    },
  },
}

/** insert_picture / set_watermark headless: the in-app schema, with the image source widened to local paths */
function insertPictureSchema(tool: JsonSchema, key: 'url' | 'image' = 'url'): JsonSchema {
  const copy = cliToolSchema(tool)
  const src = copy.properties?.[key]
  if (src)
    src.description =
      key === 'url'
        ? 'local path, data: URL or http(s) URL of a png/jpg/gif'
        : 'picture watermark: local path, data: URL or http(s) URL of a png/jpg/gif, centered behind the body; null removes the watermark'
  return copy
}

/** The in-app tool schemas describe the cursor default; headless, an omitted position appends. */
function cliToolSchema(schema: JsonSchema): JsonSchema {
  const copy = JSON.parse(JSON.stringify(schema)) as JsonSchema
  const after = copy.properties?.afterBlockIndex
  if (after) after.description = AFTER_BLOCK_INDEX
  return copy
}

/** The in-app toolSchema has no section selector; headless, one call can target any section (see setSectionHeaderFooter). */
function headerFooterSchema(schema: JsonSchema): JsonSchema {
  const copy = cliToolSchema(schema)
  copy.properties = {
    ...copy.properties,
    section: {
      type: 'integer',
      description:
        'write this section instead of the trailing one: 0-based index from `genoffice docs read --sections`; a section break inserted in the same batch must be saved first',
    },
  }
  return copy
}

/** The in-app signature knows the body only; the parts are patched here (docx-story-text). */
const FIND_REPLACE_PARTS_NOTE =
  'headless, target { scope: "headers" | "footers" | "comments" } or a list such as { scope: ["document", "headers", "footers", "comments"] } also reaches every header and footer part and the comment texts (replies included): the text is edited inside its runs, every other byte of those parts is kept and the result gives occurrences per part; a scope target takes no block selector, and --track does not cover these parts'

/** The engine signatures read `{ op: "name", fields }  // note`; the catalog keeps the two apart. */
function splitSignature(signature: string): { signature: string; note?: string } {
  const [sig, note] = signature.split(/\s+\/\/\s+/, 2)
  const fields = sig!.replace(/^\{\s*op:\s*"[^"]+",\s*/, '{ ')
  return note ? { signature: fields, note } : { signature: fields }
}

export async function docsCatalog(): Promise<{ catalog: OpCatalog; htmlRules: string }> {
  const mods = await docsModules()
  const block: OpEntry[] = mods.ops.opCatalog().map((d) => ({
    op: d.name,
    group: 'block',
    ...splitSignature(
      d.name === 'findReplace' ? `${d.signature}; ${FIND_REPLACE_PARTS_NOTE}` : d.signature,
    ),
    target: d.target,
    keys: [...d.keys],
  }))
  const tools = new Map(mods.tools.AGENT_TOOLS.map((t) => [t.name, t]))
  const content: OpEntry[] = CONTENT_OPS.map((op) => {
    const tool = tools.get(op)
    if (!tool && op !== 'insert_image' && op !== 'set_properties') {
      throw new Error(`docs op catalog: no tool named ${op}`)
    }
    const schema =
      op === 'insert_image'
        ? INSERT_IMAGE_SCHEMA
        : op === 'set_properties'
          ? SET_PROPERTIES_SCHEMA
          : op === 'insert_picture'
            ? insertPictureSchema(tool!.inputSchema as JsonSchema)
            : op === 'set_watermark'
              ? insertPictureSchema(tool!.inputSchema as JsonSchema, 'image')
              : op === 'set_header_footer'
                ? headerFooterSchema(tool!.inputSchema as JsonSchema)
                : cliToolSchema(tool!.inputSchema as JsonSchema)
    return {
      op,
      group: 'content',
      signature: signatureFromSchema(schema, []),
      note: CONTENT_NOTES[op],
      schema,
    }
  })
  const controls: OpEntry[] = CONTENT_CONTROL_OPS.map((op) => ({
    op,
    group: 'content-controls',
    signature: signatureFromSchema(CONTENT_CONTROL_SCHEMAS[op]),
    note: CONTENT_CONTROL_NOTES[op],
    schema: CONTENT_CONTROL_SCHEMAS[op],
  }))
  const packages: OpEntry[] = PACKAGE_OPS.map((op) => ({
    op,
    group: 'package',
    signature: signatureFromSchema(PACKAGE_SCHEMAS[op]),
    note: PACKAGE_NOTES[op],
    schema: PACKAGE_SCHEMAS[op],
  }))
  const groups = [
    {
      name: 'block',
      summary: 'edits of existing blocks, addressed by target',
      ops: block.map((o) => o.op),
    },
    {
      name: 'content',
      summary:
        'new content, pictures, text boxes, charts, header/footer, page setup, watermark, styles, comments, tracked changes, footnotes',
      ops: [...CONTENT_OPS],
    },
    {
      name: 'content-controls',
      summary: 'block-level content controls (w:sdt): wrap blocks in one, or unwrap it',
      ops: [...CONTENT_CONTROL_OPS],
    },
    {
      name: 'package',
      summary:
        'package parts: remove metadata-carrying custom XML / web-extension parts (pre-filing scrubs)',
      ops: [...PACKAGE_OPS],
    },
  ]
  return {
    catalog: withFingerprint({
      domain: 'docs',
      groups,
      ops: [...block, ...content, ...controls, ...packages],
    }),
    htmlRules: mods.protocol.HTML_RULES,
  }
}
