import { anchorWrapOf } from './anchor-wrap'
import { drawingRelSizeOf } from './relative-size'
import JSZip from 'jszip'
import { isEastAsianLangTag } from './char-class'
import type { JSZipObject } from 'jszip'
import { LAZY_MEDIA_PLACEHOLDER_BYTES, lazyMediaHashOf, lazyMediaUrl } from './lazy-media'
import { hasPermRanges, permRangeMap } from './perm-ranges'
import { parseCustGeom } from '@genoffice/pptx-engine/custgeom'
import { chartStageOf, parseChartPartXml } from './chart'
import { isRebuildableChart } from './chart-rebuild'
import { findInkRuns, stripInkRuns } from './ink'
import { isMetafileMime, MAX_METAFILE_RASTER_PX, metafileToDataUrl } from './metafile'
import { isTiffMime, tiffToDataUrlAsync } from './tiff'
import { readKeyCustomizations } from './key-customizations'
import { ommlEndsWithBreak, ommlFragmentsOf, ommlToLatex, ommlToMathML } from './math'
import { isMathTypeProgId, oleBytesToOmml } from './mtef'
import { equationNumberFields, mayHaveMathTypeNumbering } from './equation-number-fields'
import { readMathPr, type MathLimits, type MathPr } from './math-pr'
import { splitXmlChildren } from './generate'
import { effectBeyondTurn, turnedBoxOf, turnedExtentOf } from './picture-turn'
import {
  dropStoryOwnedRecords,
  liveTextOfDeletedBlock,
  readPropChangeXml,
  readTrackedChangeRecords,
} from './revision-xml'
import {
  NOTE_PART_PATH,
  parseNoteSeparator,
  parseNotesXml,
  type NoteParagraphReader,
} from './notes'
import { scanBody, type BodyElement } from './scan'
import {
  blockLinkFields,
  LINK_SOURCE_PREFIX,
  linkFieldRewrites,
  pictureLinkTarget,
} from './link-fields'
import { pictureHyperlinkOf, pictureLinkScope } from './picture-hyperlink'
import { HF_BLOCK_NAMES, type HfPartPlaces } from './hf-source'
import {
  hfReferenceRId,
  hfReferenceTags,
  hfReferenceType,
  notePropsFromXml,
  sectionSettingsFromXml,
  xmlFlagOn,
} from './section'
import {
  citationStyleOfXml,
  findSourcesPart,
  parseSourcesXml,
  type CitationStyleId,
} from './sources'
import {
  decodeSymbolFallbackText,
  decodeSymbolText,
  symbolCharsetFonts,
  symbolGlyph,
} from './symbol-fonts'
import { readZoteroDocumentData } from './zotero-doc-props'
import { emptyDocumentProperties, readDocumentProperties } from './doc-properties'
import { computeListMarkerInfos, type ListItemRef } from './list-markers'
import { FONT_TABLE_PART_PATH, parseFontTable, readEmbeddedFonts } from './font-table'
import {
  DEFAULT_THEME_COLORS,
  THEME_PART_PATH,
  readThemeColors,
  readThemeFonts,
  readThemeLineWidths,
} from './theme'
import {
  COMBINE_BRACKETS,
  PAGE_MARK,
  SECTION_PAGES_MARK,
  TEXTBOX_VERTS,
  TOTAL_PAGES_MARK,
} from './types'
import { assertZipWithinLimits, loadDocxZip } from './zip-load'
import { altChunkToDocx, hasAltChunkHtmlConverter } from './alt-chunk'
import type {
  FormulaDisplay,
  Block,
  ChartDisplay,
  DiagramDisplay,
  DiagramPara,
  DiagramShape,
  DocDefaults,
  FieldRun,
  FieldTextRun,
  InkInfo,
  InlineContentControl,
  NoteInfo,
  NoteSeparator,
  NoteRun,
  NoteProps,
  HfImage,
  HfLinkedPicture,
  PictureWatermarkInfo,
  HfTextBox,
  HfParagraph,
  HfSource,
  HfTableCell,
  HfTableFloat,
  HfTableRow,
  HfPartInfo,
  ListStyleInfo,
  NumberingDef,
  ParaAlign,
  ParaFormat,
  ParaFrame,
  ParaFrameBox,
  ImageEffects,
  ParsedDoc,
  CellBorder,
  CellBorders,
  CellMargins,
  RevisionInfo,
  RuleOverlay,
  Run,
  SectionSettings,
  SourceInfo,
  StrayIndent,
  StyleInfo,
  TableBorders,
  PropChangeInfo,
  TableCell,
  TableModel,
  TextboxDisplay,
  TextboxParaDisplay,
  ThemeColors,
  EqLayout,
  ThemeFonts,
  KinsokuCustom,
  MailMergeMainType,
  DrawingGrid,
} from './types'
import {
  isPictureWatermarkShape,
  readPictureWatermark,
  readWatermarkShape,
  readWatermarkText,
} from './watermark'
import { pictureParagraphRevision } from './picture-paragraph-revision'
import {
  attrsOf,
  boolProp,
  childrenOf,
  childrenThroughSdt,
  findChild,
  findChildren,
  nameOf,
  serializeXNode,
  textOf,
  underlineProp,
  deepXmlParser,
  xmlParser,
  type XNode,
} from './xml-utils'
import {
  applyBalancedDbcsSpacing,
  applyProtectedLeadingBreaks,
  bandWrappedBoxesBeforeTables,
  blockRunGroups,
  floatTableColumnSpan,
  normalizeImageZOrders,
} from './parse-block-passes'
import { encloseStyleOf, eqFieldToOmml, eqLayoutOf } from './eq-field'
import {
  additiveSpacingOf,
  directLineOf,
  directParaGeometry,
  applyTableLinkFlags,
  applyTocEntryNumbers,
  fieldDisplayOf,
  fieldLabel,
  rPrNodeOf,
  fieldStackAfter,
  indexFieldTracker,
  isIndexTabEntry,
  markInsideFieldCode,
  tagAttr,
  tocLevelOf,
} from './parse-fields'
import {
  EMU_PER_PT,
  EMU_PER_PX,
  autoColorOf,
  colorFrom,
  decodeEntities,
  decodeNumericCharRefs,
  lineTwipsOf,
  mathTokens,
  onOffOf,
  plainText,
  previewText,
  stripHash,
  type RelInfo,
} from './parse-xml-text'
import {
  EMU_PER_TWIP,
  IDENTITY_CTM,
  LINE_PRSTS,
  LINE_PRSTS_RE,
  DEFAULT_WRAP_DIST_EMU,
  MIN_WRAP_SLIVER_EMU,
  colorNodeHex,
  solidFillAlpha,
  composeGroupCtm,
  placedInGroups,
  placeGroupedBox,
  drawingAnchorMeta,
  gradFillApproxHex,
  shapeGradientOf,
  applyXfrmFlips,
  lineBoxOf,
  resolveAnchorPagePos,
  resolveAnchorPageYEmu,
  sideMarginXEmu,
  topLevelDrawings,
  w14GlowOf,
  w14ReflectionOf,
  w14ShadowOf,
  textFillBeyondColor,
  w14TextFillHex,
  w14TextFillOf,
  w14TextOutlineOf,
  type DrawingAnchorMeta,
  type ExtractTextboxOpts,
  type GroupCtm,
  type ResolvedAnchorPos,
  duotoneHexes,
  lineEndsOf,
  lineEndSizesOf,
  lnRefWidthPx,
  prstAdjustOf,
} from './parse-drawing-geometry'
import {
  IMAGE_RUN_CHILDREN,
  JC_ALIGN,
  MERGEFIELD_INSTR_RE,
  MERGE_RULE_INSTR_RE,
  MERGE_CONTROL_FIELD_RE,
  NO_FIELD_RESULT,
  ranRuleFields,
  CITATION_FIELD_RE,
  SIMPLE_INLINE_FIELD_RE,
  LINK_MARK_INSTR_RE,
  FORMULA_FIELD_RE,
  bareMergeFieldName,
  ZOTERO_INLINE_FIELD_RE,
  activeCharIndents,
  autoSpaceFlagsOf,
  autoSpaceMode,
  bookmarkNamesOf,
  noteMarkBookmarks,
  cellMarginsOf,
  charIndentsOf,
  checkboxStateOf,
  collectNodes,
  collectTopNodes,
  convertibleHyperlink,
  crossParaCommentMarkers,
  emptyParaMarkFont,
  EMPTY_EA_THEME_FONT,
  emptyParaSizeHalfPoints,
  hasLayoutRunContent,
  spaceOnlyRuns,
  breakOnlyRuns,
  LAYOUT_RUN_CONTENT_BESIDES_BREAKS,
  hostPageBreak,
  indentTwipsOf,
  isInvisibleEmptyShape,
  isInvisibleVmlPict,
  isThinRule,
  mergeCharIndents,
  mergeRuns,
  mergedBorderLinesOf,
  tableShdFill,
  onlyOleFields,
  onlyXeFields,
  paraBorderSidesOf,
  paraBordersOf,
  partXmlSpacePreserve,
  ptabDisplayStops,
  rawPPrOf,
  resolveCharIndents,
  type CharUnits,
  rubyFragmentsOf,
  rubyPartText,
  rowBandSizeOf,
  ruleDisplayOf,
  shdDisplayFill,
  shdPatternOf,
  splitImageRun,
  splitSymRun,
  staysVanished,
  allRunsVanished,
  stripTextboxes,
  tabStopsOf,
  tableLookOf,
  themedRFonts,
  builtInThemeFonts,
  txbxHasStructuredContent,
} from './parse-props'
import { styledCell } from './table-style-cells'
import {
  effectiveLineFormat,
  effectiveParaFormat,
  effectiveSpacingTwips,
  hfLineSources,
  resolveParagraphProps,
  resolveParagraphPropsXml,
  resolveRunProps,
  shadowCompare,
  directParaFormat,
  directRunFormat,
  type EffectivePPr,
  type TableCond,
  type EffectiveRPr,
  type ResolveCompat,
  type ResolveCtx,
  type ResolveDiff,
} from './resolve-props'
import {
  dropDoctype,
  parseComments,
  parseNumbering,
  parseProtection,
  parseRels,
  parseRemoveDateAndTime,
  parseRemovePersonalInfo,
  parseWriteProtection,
  resolveMainDocumentPath,
  resolveRelationshipTargetPath,
} from './parse-package'
import { parseSdtBlock, sdtMeta, sdtRanges, sdtTableXml, splitSdtParts } from './parse-sdt'
import { sdtCheckboxControl } from './checkbox-control'
import {
  DEFAULT_TABLE_CELL_MAR,
  cellTcwTwips,
  declaredTableWidths,
  hfCellWidth,
  hfTableGrid,
  rowGridEdges,
  tableWidthFields,
} from './table-widths'
import { paraCsFormat, parseStyles, runBorderOf, w14OpenTypeOf } from './parse-styles'
import {
  VML_PICT_RID_RE,
  VML_WORDART_RE,
  vmlColorHex,
  vmlCoordPair,
  anchorRelH,
  anchorRelV,
  vmlCoordPx,
  vmlFloatAnchor,
  vmlFloatingRule,
  vmlFraction,
  vmlGroupScale,
  vmlLineSvg,
  vmlPathSvg,
  vmlPathToNormD,
  vmlRotationDeg,
  vmlShapeDimPx,
  vmlShapeSvg,
  vmlShapeTypeTable,
  vmlStyleDimPx,
  vmlStyleProp,
  vmlWordArtBox,
  type VmlGroupScale,
  type VmlOrigin,
  type VmlPlacedSvg,
} from './parse-vml'

export { resolveMainDocumentPath } from './parse-package'
export { paraCsFormat, styleRunFormat } from './parse-styles'

export { assertZipWithinLimits }

// picture extents keep the authored size to 1/100 px: whole-px rounding lost up to 0.5 px per picture
const emuToPx = (emu: number): number => Math.round((emu / EMU_PER_PX) * 100) / 100

/** w:br w:type → run-text control char (\f page, \v column; else soft \n) */
const BREAK_CHAR: Record<string, string> = { page: '\f', column: '\v' }

/** a w:br that clears floats (Word's Text Wrapping break) travels as \u001e; w:clear means nothing on a page or column break */
export function breakCharOf(attrs: Record<string, string | undefined>): string {
  const typed = BREAK_CHAR[attrs['w:type'] ?? '']
  if (typed) return typed
  return attrs['w:clear'] ? '\u001e' : '\n'
}

const IMAGE_MIME: Record<string, string> = {
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  gif: 'image/gif',
  bmp: 'image/bmp',
  webp: 'image/webp',
  svg: 'image/svg+xml',
  emf: 'image/emf',
  wmf: 'image/wmf',
  emz: 'image/x-emz',
  wmz: 'image/x-wmz',
  tif: 'image/tiff',
  tiff: 'image/tiff',
}

const contentTypesCache = new WeakMap<
  JSZip,
  Promise<{ defaults: Map<string, string>; overrides: Map<string, string> }>
>()

function contentTypesOf(zip: JSZip) {
  let cached = contentTypesCache.get(zip)
  if (!cached) {
    cached = (async () => {
      const defaults = new Map<string, string>()
      const overrides = new Map<string, string>()
      const file = zip.file('[Content_Types].xml')
      if (!file) return { defaults, overrides }
      const parsed = xmlParser.parse(await file.async('string')) as XNode[]
      const root = parsed.find((n) => nameOf(n) === 'Types')
      for (const node of root ? findChildren(root, 'Default') : []) {
        const attrs = attrsOf(node)
        const ext = attrs['Extension']?.toLowerCase()
        if (ext && attrs['ContentType']) defaults.set(ext, attrs['ContentType'])
      }
      for (const node of root ? findChildren(root, 'Override') : []) {
        const attrs = attrsOf(node)
        if (attrs['PartName'] && attrs['ContentType'])
          overrides.set(attrs['PartName'], attrs['ContentType'])
      }
      return { defaults, overrides }
    })()
    contentTypesCache.set(zip, cached)
  }
  return cached
}

/**
 * Mime for an image part: extension table first, then [Content_Types].xml
 * Override/Default — covers parts with opaque extensions (media/*.bin).
 */
async function imagePartMime(zip: JSZip, path: string): Promise<string | undefined> {
  const ext = path.split('.').pop()?.toLowerCase() ?? ''
  const fromExt = IMAGE_MIME[ext]
  if (fromExt) return fromExt
  const { defaults, overrides } = await contentTypesOf(zip)
  const fromPart = overrides.get(`/${path}`) ?? defaults.get(ext)
  return fromPart?.startsWith('image/') ? fromPart : undefined
}

export interface ParseExtras {
  /** ranges of top-level body elements, aligned with docxIndex */
  elements: BodyElement[]
  opaqueRegions: Array<{ start: number; end: number }>
  /** original XML of chart parts referenced by chart blocks (partPath -> xml) */
  chartParts: Record<string, string>
  /** source-document hashes named by lazily served pictures */
  lazyMediaHashes: string[]
  /** HTML/MHT altChunk parts skipped for want of a converter (a Worker parse):
   *  the host reparses on the UI thread, where one is installed */
  altChunksNeedConverter?: number
  /** resolver shadow mode: disagreements between resolve-props and the legacy format path */
  resolveDiff?: ResolveDiff[]
}

export interface ParseOptions {
  /** expand w:altChunk parts into display blocks (off inside the chunk's own parse) */
  expandAltChunks?: boolean
  /** run the property resolver beside the legacy path and collect disagreements in extras.resolveDiff */
  shadowResolve?: boolean
}

export async function parseDocx(
  bytes: Uint8Array,
  options: ParseOptions = {},
): Promise<ParsedDoc & { extras: ParseExtras }> {
  const zip = await loadDocxZip(bytes)
  assertZipWithinLimits(zip)
  const docPath = await resolveMainDocumentPath(zip)
  if (!docPath) {
    const mime = (await zip.file('mimetype')?.async('string'))?.trim()
    if (mime?.startsWith('application/vnd.oasis.opendocument'))
      throw new Error(`OpenDocument file (${mime}), not OOXML — save as .docx to open`)
    throw new Error('not a docx: missing word/document.xml')
  }
  const documentXml = dropDoctype(await zip.file(docPath)!.async('string'))
  if (options.expandAltChunks !== false) {
    const whole = await wholeBodyChunkDocx(zip, docPath, documentXml)
    if (whole) return parseDocx(whole, { ...options, expandAltChunks: false })
  }

  const theme = await parseTheme(zip)
  const {
    styles,
    docDefaults,
    listStyles: listStyleHeads,
  } = await parseStyles(zip, theme.colors, theme.rFonts)
  const headingStyleIds = new Map<number, string>()
  let listParagraphStyleId: string | undefined
  for (const info of styles.values()) {
    if (info.headingLevel && !headingStyleIds.has(info.headingLevel)) {
      headingStyleIds.set(info.headingLevel, info.styleId)
    }
    if (!listParagraphStyleId && /^listparagraph$/i.test(info.styleId)) {
      listParagraphStyleId = info.styleId
    }
  }

  const rels = await parseRels(zip, docPath.replace(/([^/]+)$/, '_rels/$1.rels'))
  const { formats: numFormats, defs: numbering, picBullets } = await parseNumbering(zip)
  await resolvePicBullets(zip, numbering, picBullets)
  const listStyles: ListStyleInfo[] = listStyleHeads.map((head) => ({
    ...head,
    levels: (head.numId !== undefined && numbering.get(head.numId)?.levels) || {},
  }))
  const comments = await parseComments(zip)
  const protection = await parseProtection(zip)
  const writeProtection = await parseWriteProtection(zip)
  const removePersonalInfo = await parseRemovePersonalInfo(zip)
  const removeDateAndTime = await parseRemoveDateAndTime(zip)
  const { sources, style: citationStyle } = await parseSources(zip)
  // a damaged docProps/custom.xml must not keep the document from opening
  const zoteroDocumentData = await readZoteroDocumentData(zip).catch(() => '')
  const keyCustomizations = await readKeyCustomizations(zip).catch(() => undefined)
  // the same goes for the other docProps parts: a broken one is simply empty
  const properties = await readDocumentProperties(zip).catch(() => emptyDocumentProperties())
  const fontTableFile = zip.file(FONT_TABLE_PART_PATH)
  const fontTable = fontTableFile ? parseFontTable(await fontTableFile.async('string')) : []
  const embeddedFonts = await readEmbeddedFonts(zip, fontTable)

  const rangedCommentIds = new Set(
    [...documentXml.matchAll(/<w:commentRangeStart\b[^>]*\bw:id\s*=\s*["']([^"']+)["']/g)].map(
      (m) => m[1],
    ),
  )
  const referenceOnlyComments = new Set(
    comments.map((c) => c.id).filter((id) => !rangedCommentIds.has(id)),
  )

  const scan = scanBody(documentXml)
  const mediaByRid = await tableBlipMedia(scan.elements, documentXml, zip, rels, docPath)
  const oleMathByRid = await tableOleMath(scan.elements, documentXml, zip, rels, docPath)
  const externalTxbxByRid = await externalTxbxParts(documentXml, zip, rels, docPath)
  // sections end at their w:sectPr: the one governing an offset is the first
  // sectPr at or after it (page/margin-anchored drawing placement)
  const sectSlices = [...documentXml.matchAll(/<w:sectPr[^>]*\/>|<w:sectPr[\s\S]*?<\/w:sectPr>/g)]
  const gutterAtTop = await parseSettingsFlag(zip, 'w:gutterAtTop')
  const sectCache = new Map<number, SectionSettings>()
  const sectionAt = (docOffset: number): SectionSettings => {
    let i = sectSlices.findIndex((m) => (m.index ?? 0) + m[0].length > docOffset)
    if (i === -1) i = sectSlices.length - 1
    let settings = sectCache.get(i)
    if (!settings) {
      settings = sectionSettingsFromXml(i >= 0 ? sectSlices[i][0] : '', { gutterAtTop })
      sectCache.set(i, settings)
    }
    return settings
  }
  const elements: BodyElement[] = []
  const blocks: Block[] = []
  const zoteroFieldParagraphs = crossParagraphZoteroFields(scan.elements, documentXml)
  const linkRewrites = linkFieldRewrites(scan.elements, documentXml)
  const linkMarked = new Map<number, BodyElement>()
  const chartParts: Record<string, string> = {}
  const compatibilityMode = await parseCompatibilityMode(zip)
  const layoutSettings = await parseLayoutSettings(zip)
  const compat: ResolveCompat = {
    mode: compatibilityMode,
    additiveParaSpacing: layoutSettings.doNotUseHTMLParagraphAutoSpacing === true,
    indentNotNumberingTabStop: layoutSettings.indentNotNumberingTabStop === true,
  }
  const defaultParaStyle = [...styles.values()].find((s) => s.type === 'paragraph' && s.isDefault)
  const resolver: ResolveCtx = {
    styles,
    ...(defaultParaStyle ? { defaultParaStyle } : {}),
    docDefaults,
    numbering,
    themeFonts: theme.rFonts,
    themeColors: theme.colors,
    compat,
  }
  const symbolFallbackFonts = symbolCharsetFonts(fontTable)
  if (symbolFallbackFonts.size > 0) resolver.symbolFallbackFonts = symbolFallbackFonts
  const resolveDiff: ResolveDiff[] | undefined = options.shadowResolve ? [] : undefined
  // note paragraphs read through the same run extraction and resolver as the body
  const noteCtx = {
    rels: new Map(),
    noteNumbers: new Map(),
    themeColors: theme.colors,
    themeFonts: theme.rFonts,
    styles,
    xmlSpacePreserve: false,
    resolver,
  } as unknown as BuildContext
  const { notes: footnotes, separator: footnoteSeparator } = await parseNotesPart(
    zip,
    'footnote',
    noteCtx,
  )
  const { notes: endnotes, separator: endnoteSeparator } = await parseNotesPart(
    zip,
    'endnote',
    noteCtx,
  )
  const { footnoteProps, endnoteProps, settingsNoteProps } = await parseNoteProps(zip, documentXml)
  const { numbers: noteNumbers, formats: noteNumFmts } = noteNumbersOf(
    documentXml,
    footnotes,
    endnotes,
    settingsNoteProps,
  )
  // editing permission ranges, resolved once in document order (they cross blocks)
  const permRanges = hasPermRanges(documentXml)
    ? permRangeMap(documentXml, scan.elements)
    : undefined
  const buildCtx: BuildContext = {
    ...(permRanges ? { permTables: permRanges.tables } : {}),
    zip,
    compat,
    ...(layoutSettings.mathPr ? { mathLimits: layoutSettings.mathPr } : {}),
    resolver,
    ...(resolveDiff ? { resolveDiff } : {}),
    sourcePath: docPath,
    styles,
    rels,
    numFormats,
    numbering,
    chartParts,
    noteNumbers,
    noteNumFmts,
    compatibilityMode,
    themeColors: theme.colors,
    ...(theme.lineWidths ? { themeLineWidths: theme.lineWidths } : {}),
    themeFonts: theme.rFonts,
    mediaByRid,
    oleMathByRid,
    externalTxbxByRid,
    referenceOnlyComments,
    sectionAt,
    docDefaults,
    sdtGroupSeq: 0,
    ...(defaultParaStyle ? { defaultParaStyle } : {}),
    xmlSpacePreserve: partXmlSpacePreserve(documentXml, 'w:document'),
    ...(documentXml.includes('<v:shapetype')
      ? { vmlShapeTypes: vmlShapeTypeTable(documentXml) }
      : {}),
    nextZoteroFieldId:
      Math.max(0, ...[...zoteroFieldParagraphs.values()].map((field) => field.id)) + 1,
    ...(documentXml.includes(`w:name="${LINK_SOURCE_PREFIX}`)
      ? { linkSourceBookmarks: linkSourceBookmarkIds(documentXml) }
      : {}),
    // explicit breaks in any attribute order, plus Word's rendered-page hint
    // (catches natural pages in single-section docs); a false positive only
    // turns page-pinning off, which is the conservative direction
    firstPageBreakAt: (() => {
      const br = documentXml.search(
        /<w:br [^>]*w:type="page"|<w:pageBreakBefore[^>]*\/>|<w:lastRenderedPageBreak[^>]*\/>/,
      )
      const sect = documentXml.indexOf('</w:sectPr>')
      const cands = [br, sect].filter((i) => i !== -1)
      return cands.length > 0 ? Math.min(...cands) : undefined
    })(),
  }
  const inIndexField = indexFieldTracker()
  for (const el of scan.elements) {
    const xml = documentXml.slice(el.start, el.end)
    const sdtParts = el.name === 'w:sdt' ? splitSdtParts(xml) : null
    if (sdtParts) {
      const meta = sdtMeta(xml)
      const group = buildCtx.sdtGroupSeq++
      const firstPartIndex = elements.length
      for (const part of sdtParts) {
        const i = elements.length
        elements.push({ name: part.name, start: el.start + part.start, end: el.start + part.end })
        const childXml = xml.slice(part.childStart, part.childEnd)
        buildCtx.inIndexField = inIndexField(childXml)
        // real document offsets (not 0): sectionAt resolves page geometry by them
        const block = await buildBlock(
          { name: part.name, start: el.start + part.childStart, end: el.start + part.childEnd },
          i,
          childXml,
          buildCtx,
        )
        await attachImageVector(block, childXml, buildCtx)
        block.originalXml = xml.slice(part.start, part.end)
        // The control chain may be nested (an inner control around this child)
        // and a split control's bytes live on several parts: record the owning
        // block and offset per level so a specific level can be unwrapped later.
        const ownerIndex = (offset: number): number => {
          for (let k = 0; k < sdtParts.length; k++) {
            const candidate = sdtParts[k]!
            if (offset >= candidate.start && offset < candidate.end) return firstPartIndex + k
          }
          return i
        }
        const chain = part.chain.map((level, depth) => {
          const openBlock = ownerIndex(level.openStart)
          const closeBlock = ownerIndex(level.closeStart)
          return {
            ...level.shell,
            level: depth,
            group,
            openBlock,
            openOffset: level.openStart - sdtParts[openBlock - firstPartIndex]!.start,
            closeBlock,
            closeOffset: level.closeStart - sdtParts[closeBlock - firstPartIndex]!.start,
          }
        })
        // compatibility: the legacy shell slices are the bytes each part owns
        // around its child. A split control's outer open sits on the first part
        // and its outer close on the last; middle parts whose child is nested in
        // an inner control keep that inner control's wrapper fragments here
        // (the editor's group rebalance relies on them).
        block.sdtShell = {
          ...meta,
          openXml: xml.slice(part.start, part.childStart),
          closeXml: xml.slice(part.childEnd, part.end),
          group,
        }
        block.sdtShells = chain
        attachRevisionRecords(block, childXml)
        if (part.name === 'w:p') attachInlineContentControls(block, childXml)
        if (!block.label) block.label = meta.alias || meta.tag || 'Content control'
        blocks.push(block)
        buildCtx.floatTableAhead = floatTableColumnSpan(block, sectionAt(el.start))
      }
      continue
    }
    if (el.name === 'w:altChunk' && options.expandAltChunks !== false) {
      const expanded = await expandAltChunk(xml, zip, rels, styles, numbering, docPath)
      if (expanded.length > 0) {
        // the chunk element keeps its bytes under the first block; the rest
        // anchor to empty ranges so an untouched save re-emits nothing for them
        expanded.forEach((block, k) => {
          const i = elements.length
          elements.push(k === 0 ? el : { name: el.name, start: el.end, end: el.end })
          blocks.push({ ...block, id: `b${i}`, docxIndex: i })
        })
        continue
      }
    }
    const i = elements.length
    elements.push(el)
    buildCtx.inIndexField = inIndexField(xml)
    const marked = linkRewrites.get(el.start)
    const block = await buildBlock(
      el,
      i,
      marked ?? xml,
      buildCtx,
      zoteroFieldParagraphs.get(el.start),
    )
    if (marked) {
      block.originalXml = xml
      linkMarked.set(i, el)
    }
    await attachImageVector(block, xml, buildCtx)
    if (block.type === 'image') {
      const link = pictureLinkTarget(xml, rels)
      if (link) block.imageLink = link
      const hyperlink = pictureHyperlinkOf(xml, rels)
      if (hyperlink) block.imageHlink = hyperlink
      if (!/<wp:docPr\b/.test(xml)) block.imageNoHlink = true
    }
    if (el.name === 'w:p') attachInlineContentControls(block, xml)
    attachRevisionRecords(block, xml)
    if (permRanges?.paragraphs.has(el.start)) block.permEditable = true
    blocks.push(block)
    buildCtx.floatTableAhead = floatTableColumnSpan(block, sectionAt(el.start))
  }
  // a link field keeps its two markers only when both of its paragraphs stayed editable
  for (let pass = 0; linkMarked.size > 0 && pass <= linkMarked.size; pass++) {
    const loose = unpairedLinkMarkBlocks(blocks, linkMarked)
    if (loose.length === 0) break
    for (const i of loose) {
      const el = linkMarked.get(i)!
      linkMarked.delete(i)
      buildCtx.inIndexField = false
      buildCtx.floatTableAhead = undefined
      blocks[i] = await buildBlock(el, i, documentXml.slice(el.start, el.end), buildCtx)
    }
  }
  foldFieldCodeParagraphs(blocks, buildCtx)
  applyTocEntryNumbers(blocks, numbering)
  applyTableLinkFlags(blocks)
  bandWrappedBoxesBeforeTables(blocks)
  normalizeImageZOrders(blocks)
  applyProtectedLeadingBreaks(blocks)

  const readHf = (kind: 'header' | 'footer', hfType: 'default' | 'first' | 'even') =>
    readHeaderFooterPart(
      zip,
      documentXml,
      rels,
      kind,
      hfType,
      theme.colors,
      styles,
      compatibilityMode,
      theme.rFonts,
      resolver,
      docPath,
    )
  const header = await readHf('header', 'default')
  const footer = await readHf('footer', 'default')
  const headerFirst = await readHf('header', 'first')
  const footerFirst = await readHf('footer', 'first')
  const headerEven = await readHf('header', 'even')
  const footerEven = await readHf('footer', 'even')
  const titlePg = xmlFlagOn(documentXml, 'w:titlePg')
  const evenAndOddHeaders = await parseSettingsFlag(zip, 'w:evenAndOddHeaders')
  const mirrorMargins = await parseSettingsFlag(zip, 'w:mirrorMargins')
  const hideGrammaticalErrors = await parseSettingsFlag(zip, 'w:hideGrammaticalErrors')
  const trackRevisions = await parseSettingsFlag(zip, 'w:trackRevisions')
  const doNotTrackMoves = await parseSettingsFlag(zip, 'w:doNotTrackMoves')
  const mailMergeMainType = await parseMailMergeMainType(zip)
  const hfParts = await parseAllHfParts(
    zip,
    rels,
    styles,
    theme.colors,
    compatibilityMode,
    theme.rFonts,
    resolver,
    docPath,
  )
  if (layoutSettings.balanceDbcsSpacing) {
    const hfGroups: Array<Run[] | undefined> = []
    for (const part of [header, footer, headerFirst, footerFirst, headerEven, footerEven]) {
      for (const para of part?.paras ?? []) {
        hfGroups.push(para.runs)
        for (const cell of para.cells ?? []) hfGroups.push(...cell.paras)
      }
    }
    for (const part of Object.values(hfParts ?? {})) {
      for (const para of part.paras) {
        hfGroups.push(para.runs)
        for (const cell of para.cells ?? []) hfGroups.push(...cell.paras)
      }
    }
    applyBalancedDbcsSpacing([...blockRunGroups(blocks), ...hfGroups], docDefaults?.eastAsiaFont)
  }

  // ink annotations (freehand strokes): our own anchored floating pictures, restored
  // into an editable overlay layer instead of being shown as image blocks
  const inks: InkInfo[] = []
  for (const block of blocks) {
    if (block.docxIndex === null || !block.originalXml) continue
    for (const run of findInkRuns(block.originalXml)) {
      inks.push({
        anchorIndex: block.docxIndex,
        offsetXPx: run.offsetXPx,
        offsetYPx: run.offsetYPx,
        widthPx: run.widthPx,
        heightPx: run.heightPx,
        dataUrl: run.embedRId ? await mediaDataUrl(zip, rels, run.embedRId, docPath) : null,
        payload: run.payload,
      })
    }
  }

  return {
    blocks,
    zoteroDocumentData,
    ...(keyCustomizations ? { keyCustomizations } : {}),
    properties,
    comments,
    protection,
    writeProtection,
    removePersonalInfo,
    ...(removeDateAndTime ? { removeDateAndTime } : {}),
    footnotes,
    endnotes,
    ...(footnoteSeparator ? { footnoteSeparator } : {}),
    ...(endnoteSeparator ? { endnoteSeparator } : {}),
    ...([...rels.values()].some((rel) => rel.type.endsWith('/glossaryDocument'))
      ? { hasGlossary: true as const }
      : {}),
    ...(footnoteProps ? { footnoteProps } : {}),
    ...(endnoteProps ? { endnoteProps } : {}),
    noteNumbers: Object.fromEntries(noteNumbers),
    ...(noteNumFmts.size > 0 ? { noteNumFmts: Object.fromEntries(noteNumFmts) } : {}),
    ...(settingsNoteProps.footnote || settingsNoteProps.endnote ? { settingsNoteProps } : {}),
    sources,
    ...(citationStyle ? { citationStyle } : {}),
    inks,
    themeFonts: theme.fonts,
    ...(theme.lang ? { themeFontLang: theme.lang } : {}),
    themeColors: theme.colors,
    ...(fontTable.length > 0 ? { fontTable } : {}),
    ...(embeddedFonts.length > 0 ? { embeddedFonts } : {}),
    watermarkText: header?.watermark ?? null,
    watermarkPicture: header?.watermarkPicture ?? null,
    headerText: header?.text ?? null,
    headerParas: header?.paras ?? null,
    footerParas: footer?.paras ?? null,
    headerImages: header?.images ?? null,
    footerImages: footer?.images ?? null,
    footerText: footer?.text ?? null,
    footerHasPageNumber: footer?.hasPageNumber ?? false,
    headerHasPageNumber: header?.hasPageNumber ?? false,
    titlePg,
    evenAndOddHeaders,
    ...(mirrorMargins ? { mirrorMargins } : {}),
    ...(hideGrammaticalErrors ? { hideGrammaticalErrors } : {}),
    ...(trackRevisions ? { trackRevisions } : {}),
    ...(doNotTrackMoves ? { doNotTrackMoves } : {}),
    ...(gutterAtTop ? { gutterAtTop } : {}),
    ...(mailMergeMainType ? { mailMergeMainType } : {}),
    compatibilityMode,
    ...layoutSettings,
    headerFirst: hfPartInfo(headerFirst),
    footerFirst: hfPartInfo(footerFirst),
    headerEven: hfPartInfo(headerEven),
    footerEven: hfPartInfo(footerEven),
    hfParts,
    styles,
    docDefaults,
    headingStyleIds,
    listParagraphStyleId,
    numbering,
    ...(listStyles.length > 0 ? { listStyles } : {}),
    internal: {
      originalBytes: bytes,
      documentXml,
      bodyInnerStart: scan.innerStart,
      bodyInnerEnd: scan.innerEnd,
      bodyContentStart: scan.bodyContentStart,
      bodyContentEnd: scan.bodyContentEnd,
    },
    extras: {
      elements,
      opaqueRegions: scan.opaqueRegions,
      chartParts,
      lazyMediaHashes: [...(lazyHashesByZip.get(zip) ?? [])],
      ...(unconvertedChunksByZip.get(zip)
        ? { altChunksNeedConverter: unconvertedChunksByZip.get(zip) }
        : {}),
      ...(resolveDiff ? { resolveDiff } : {}),
    },
  }
}

interface BuildContext {
  zip: JSZip
  /** editing permission ranges: per top-level table start offset, one editable flag per w:tc */
  permTables?: ReadonlyMap<number, readonly boolean[]>
  sourcePath?: string
  styles: Map<string, StyleInfo>
  rels: Map<string, RelInfo>
  numFormats: Map<string, 'bullet' | 'ordered'>
  /** move ranges open at the current point of the body walk (a move may span paragraphs) */
  openMoves?: Array<{ id: string; name: string; side: 'from' | 'to' }>
  /** full per-level definitions, for level-aware kind classification */
  numbering: Map<string, NumberingDef>
  /** collector: chart part XML seen while building blocks (partPath -> xml) */
  chartParts: Record<string, string>
  /** "footnote:<id>" / "endnote:<id>" -> display number */
  noteNumbers: Map<string, number>
  /** "footnote:<id>" / "endnote:<id>" -> the number format its section states */
  noteNumFmts?: Map<string, string>
  /** live palette for w:themeColor resolution (built-in Office palette when the doc has no theme part) */
  themeColors?: ThemeColors | null
  /** theme line style widths (EMU) for a:lnRef resolution; Office's when absent */
  themeLineWidths?: readonly number[]
  /** theme font scheme for w:asciiTheme/... resolution */
  themeFonts?: ThemeFonts | null
  /** pre-resolved a:blip rId -> data/external URL for pictures inside w:tbl (extractCell is sync, media reads are async) */
  mediaByRid?: Map<string, string>
  /** pre-decoded MathType OLE o:OLEObject rId -> <m:oMath> OMML (extractRuns is sync, zip reads are async) */
  oleMathByRid?: Map<string, string>
  /** pre-fetched external textbox parts (wps:txbx r:txbx -> word/txbx*.xml content; extractTextboxes is sync) */
  externalTxbxByRid?: Map<string, string>
  /** comment ids anchored only by a bare w:commentReference (no range markers anywhere in document.xml, LibreOffice style) */
  referenceOnlyComments?: Set<string>
  /** page geometry of the section governing a document.xml byte offset (page/margin-anchored drawings) */
  sectionAt?: (docOffset: number) => SectionSettings
  /** styles.xml w:docDefaults (the Normal font size behind character-unit indents) */
  docDefaults?: DocDefaults
  /** the w:default paragraph style (Normal): its size is the unit of leftChars/rightChars */
  defaultParaStyle?: StyleInfo
  /** byte offset of the first explicit page/section break; content before it
   *  is on the first page (page-pinned cover art placement) */
  firstPageBreakAt?: number
  /** column span (twips) of a w:tblpPr table built just before the current block:
   *  it anchors to that block and shares its horizontal space */
  floatTableAhead?: { leftTwips: number; rightTwips: number }
  /** the element being built lies in the result of an INDEX field */
  inIndexField?: boolean
  /** next block-level control chain id: one id per w:sdt instance, shared by
   *  every level and every block of a split control */
  sdtGroupSeq: number
  /** settings.xml compatibilityMode (0 = legacy layout) */
  compatibilityMode?: number
  /** settings.xml compat flags the property resolver applies */
  compat?: ResolveCompat
  /** settings.xml m:intLim / m:naryLim, for n-ary operators without their own m:limLoc */
  mathLimits?: MathLimits
  /** effective-property resolver context (shared caches live on it) */
  resolver?: ResolveCtx
  /** shadow mode collector: resolver vs legacy format disagreements */
  resolveDiff?: ResolveDiff[]
  /** part root declares xml:space="preserve" (inherited XML scope; PDF converters
   *  rely on it instead of per-w:t attributes) */
  xmlSpacePreserve?: boolean
  /** document-wide v:shapetype templates (a shape may point at one declared in an earlier paragraph) */
  vmlShapeTypes?: ReadonlyMap<string, Record<string, string>>
  /** Per-document identity source for editable Zotero fields. */
  nextZoteroFieldId?: number
  /** w:id -> name of the bookmarks Paste link made (LINK_SOURCE_PREFIX), whose ends are read as runs */
  linkSourceBookmarks?: ReadonlyMap<string, string>
}

function linkSourceBookmarkIds(documentXml: string): Map<string, string> {
  const ids = new Map<string, string>()
  const named = new RegExp(`\\bw:name="(${LINK_SOURCE_PREFIX}\\d+)"`)
  const ended = new Set<string>()
  for (const m of documentXml.matchAll(/<w:bookmarkEnd\b[^>]*>/g)) {
    const id = /\bw:id="(\d+)"/.exec(m[0])?.[1]
    if (id) ended.add(id)
  }
  // the attributes in any order, and whatever else the tags carry
  for (const m of documentXml.matchAll(/<w:bookmarkStart\b[^>]*>/g)) {
    const name = named.exec(m[0])?.[1]
    const id = /\bw:id="(\d+)"/.exec(m[0])?.[1]
    if (name && id && ended.has(id)) ids.set(id, name)
  }
  return ids
}

/** numbering reference of a paragraph: direct w:numPr, falling back to the pStyle's
 * numPr (ListBullet/ListNumber style-driven lists carry no numPr on the paragraph).
 * numId="0" is Word's explicit "no numbering" and yields undefined. */
function listRefOf(
  ctx: BuildContext,
  pPr: XNode | undefined,
  styleId: string | undefined,
): { numId: string; ilvl: number } | undefined {
  const numPr = pPr ? findChild(pPr, 'w:numPr') : undefined
  const directNumId = numPr ? attrsOf(findChild(numPr, 'w:numId') ?? {})['w:val'] : undefined
  const directIlvl = numPr ? attrsOf(findChild(numPr, 'w:ilvl') ?? {})['w:val'] : undefined
  if (directNumId === '0') return undefined
  const styleNum = styleId ? ctx.styles.get(styleId)?.numPr : undefined
  const styleNumPr = styleNum === 'none' ? undefined : styleNum
  const numId = directNumId ?? styleNumPr?.numId
  if (!numId) return undefined
  const ilvl = directIlvl !== undefined ? parseInt(directIlvl, 10) || 0 : (styleNumPr?.ilvl ?? 0)
  return { numId, ilvl }
}

/** bullet/ordered classification of one list level (mixed lists differ per ilvl) */
function listKindOf(ctx: BuildContext, numId: string, ilvl: number): 'bullet' | 'ordered' {
  const fmt = ctx.numbering.get(numId)?.levels[ilvl]?.numFmt
  if (fmt !== undefined) return fmt === 'bullet' ? 'bullet' : 'ordered'
  return ctx.numFormats.get(numId) ?? 'bullet'
}

/** Range/marker elements that are invisible in Word when they land at body top level */
const INVISIBLE_BODY_MARKERS = new Set([
  'w:bookmarkStart',
  'w:bookmarkEnd',
  'w:commentRangeStart',
  'w:commentRangeEnd',
  'w:proofErr',
  'w:permStart',
  'w:permEnd',
  'w:moveFromRangeStart',
  'w:moveFromRangeEnd',
  'w:moveToRangeStart',
  'w:moveToRangeEnd',
  'w:customXmlInsRangeStart',
  'w:customXmlInsRangeEnd',
  'w:customXmlDelRangeStart',
  'w:customXmlDelRangeEnd',
])

const SECT_PR = /<w:sectPr\b[^>]*\/>|<w:sectPr\b[\s\S]*?<\/w:sectPr>/
const WHOLE_BODY_CHUNK = new RegExp(
  '^\\s*(<w:altChunk\\b[^>]*\\/>|<w:altChunk\\b[^>]*>[\\s\\S]*?<\\/w:altChunk>)' +
    '((?:\\s*(?:<w:p\\b[^>]*\\/>|<w:p\\b[^>]*>\\s*<\\/w:p>))*)' +
    `\\s*(${SECT_PR.source})?\\s*$`,
)

/**
 * A body that is one w:altChunk and nothing else is that chunk's document: its
 * docx (the chunk itself, or the host's conversion of it) under this file's
 * page setup. Opened as such, an edit saves into the content it changed; left
 * as a chunk beside its expansion, the save wrote the edited block after a
 * chunk that still held the old one. Null for any other body, or when the
 * page setup points at header or footer parts of this file.
 */
async function wholeBodyChunkDocx(
  zip: JSZip,
  docPath: string,
  documentXml: string,
): Promise<Uint8Array | null> {
  const bodyStart = documentXml.indexOf('<w:body>')
  const bodyEnd = documentXml.lastIndexOf('</w:body>')
  if (bodyStart === -1 || bodyEnd === -1) return null
  const body = WHOLE_BODY_CHUNK.exec(documentXml.slice(bodyStart + '<w:body>'.length, bodyEnd))
  if (!body) return null
  const [, chunk, emptyParas, sectPr = ''] = body
  if (/\sr:id\s*=/.test(sectPr)) return null
  const rId = /\br:id\s*=\s*["']([^"']+)["']/.exec(chunk)?.[1]
  if (!rId) return null
  try {
    const rels = await parseRels(zip, docPath.replace(/([^/]+)$/, '_rels/$1.rels'))
    const bytes = await altChunkToDocx(
      zip,
      rels,
      rId,
      async (path) => {
        const { defaults, overrides } = await contentTypesOf(zip)
        return overrides.get(`/${path}`) ?? defaults.get(path.split('.').pop()?.toLowerCase() ?? '')
      },
      docPath,
    )
    if (!bytes) return null
    const inner = await loadDocxZip(bytes)
    const innerPath = await resolveMainDocumentPath(inner)
    const innerXml = innerPath ? await inner.file(innerPath)!.async('string') : null
    const innerEnd = innerXml?.lastIndexOf('</w:body>') ?? -1
    if (!innerPath || !innerXml || innerEnd === -1) return null
    let contentEnd = innerEnd
    const lastSect = innerXml.lastIndexOf('<w:sectPr', innerEnd)
    const own = lastSect === -1 ? null : SECT_PR.exec(innerXml.slice(lastSect, innerEnd))
    if (own && innerXml.slice(lastSect + own[0].length, innerEnd).trim() === '') {
      contentEnd = lastSect
    }
    inner.file(
      innerPath,
      innerXml.slice(0, contentEnd) +
        emptyParas +
        (sectPr || innerXml.slice(contentEnd, innerEnd)) +
        innerXml.slice(innerEnd),
    )
    return await inner.generateAsync({ type: 'uint8array', compression: 'DEFLATE' })
  } catch {
    return null
  }
}

/**
 * Display blocks for a w:altChunk: the chunk becomes a docx (directly, or via
 * the host's HTML converter) and is parsed like a document of its own. Styles
 * and numbering it defines are adopted under ids the host does not use.
 */
async function expandAltChunk(
  xml: string,
  zip: JSZip,
  rels: Map<string, RelInfo>,
  styles: Map<string, StyleInfo>,
  numbering: Map<string, NumberingDef>,
  sourcePath = 'word/document.xml',
): Promise<Block[]> {
  const rId = /\br:id\s*=\s*["']([^"']+)["']/.exec(xml)?.[1]
  if (!rId) return []
  try {
    const bytes = await altChunkToDocx(
      zip,
      rels,
      rId,
      async (path) => {
        const { defaults, overrides } = await contentTypesOf(zip)
        return overrides.get(`/${path}`) ?? defaults.get(path.split('.').pop()?.toLowerCase() ?? '')
      },
      sourcePath,
    )
    if (!bytes) {
      // no converter here (a Worker parse): the host parses again where one is installed
      if (!hasAltChunkHtmlConverter()) {
        unconvertedChunksByZip.set(zip, (unconvertedChunksByZip.get(zip) ?? 0) + 1)
      }
      return []
    }
    const sub = await parseDocx(bytes, { expandAltChunks: false })
    for (const [id, info] of sub.styles) if (!styles.has(id)) styles.set(id, info)
    let nextNumId = 1
    for (const id of numbering.keys()) nextNumId = Math.max(nextNumId, (Number(id) || 0) + 1)
    // abstractNum ids are counter-sharing keys: keep chunk lists apart from host lists
    const abstractPrefix = `altChunk${nextNumId}:`
    const numIdMap = new Map<string, string>()
    const remap = <T extends { numId: string }>(list: T): T => {
      let mapped = numIdMap.get(list.numId)
      if (!mapped) {
        const def = sub.numbering.get(list.numId)
        mapped = String(nextNumId++)
        if (def) {
          numbering.set(mapped, {
            ...def,
            numId: mapped,
            abstractNumId: abstractPrefix + def.abstractNumId,
          })
        }
        numIdMap.set(list.numId, mapped)
      }
      return { ...list, numId: mapped }
    }
    const remapTable = (table: TableModel): void => {
      for (const row of table.rows) {
        for (const cell of row) {
          for (const para of cell.richParas ?? []) if (para.list) para.list = remap(para.list)
          for (const nested of cell.nestedTables ?? []) remapTable(nested)
        }
      }
    }
    const blocks = sub.blocks.filter((b) => !b.hidden)
    for (const block of blocks) {
      block.altChunk = true
      if (block.list) block.list = remap(block.list)
      if (block.table) remapTable(block.table)
    }
    return blocks
  } catch {
    return []
  }
}

/**
 * Run-level (inline) content controls inside a paragraph, read-only: their
 * tag/title/lock/id and inner text are reported, while the paragraph's bytes
 * (and therefore the run text/model) stay exactly as parsed.
 */
function inlineContentControlsOf(xml: string): InlineContentControl[] {
  const out: InlineContentControl[] = []
  for (const range of sdtRanges(xml)) {
    const content = xml.slice(range.openEnd, range.closeStart)
    // a w:sdt holding a paragraph or a table is a block container, not a
    // run-level control; the body/split paths already report those
    if (/<w:p[\s/>]|<w:tbl[\s>]/.test(content)) continue
    const meta = sdtMeta(xml.slice(range.openStart, range.closeEnd))
    out.push({
      tag: meta.tag,
      title: meta.alias,
      lock: meta.lock,
      id: meta.id,
      text: plainText(content),
    })
  }
  return out
}

function attachRevisionRecords(block: Block, xml: string): void {
  // a passthrough block's original bytes may carry tracked changes (a deleted
  // field, records inside unknown content): the summary attr is what lets the
  // editor list and resolve them (see readTrackedChangeRecords)
  if (block.type === 'passthrough') {
    const records = readTrackedChangeRecords(xml)
    // records the block's own textbox display models list and resolve
    // through the story path never ride the summary: once a decision
    // leaves the display model (a reject), a summary copy would re-list as
    // pending and Accept All could resolve it on the original bytes —
    // saving the opposite of what the editor shows
    const summary = dropStoryOwnedRecords(records, block.textboxes)
    if (summary.length > 0) block.revisionRecords = summary
  }
}

/** attach the inline controls of a paragraph block, when it has any */
function attachInlineContentControls(block: Block, xml: string): void {
  if (block.inlineContentControls || !/^<w:p[\s/>]/.test(xml)) return
  const inline = inlineContentControlsOf(xml)
  if (inline.length > 0) block.inlineContentControls = inline
}

async function buildBlock(
  el: BodyElement,
  index: number,
  xml: string,
  ctx: BuildContext,
  zoteroField?: ZoteroFieldParagraph,
): Promise<Block> {
  const block = await buildBlockOf(el, index, xml, ctx, zoteroField)
  // a picture paragraph inserted or deleted as a whole (its runs in w:ins /
  // w:del, its mark marked too) is a block revision: hidden in No Markup,
  // removed or kept as a unit by Accept / Reject
  if (block.type === 'image' && !block.blockRevision && el.name === 'w:p') {
    const revision = pictureParagraphRevision(xml)
    if (revision) block.blockRevision = revision
  }
  return block
}

async function buildBlockOf(
  el: BodyElement,
  index: number,
  xml: string,
  ctx: BuildContext,
  zoteroField?: ZoteroFieldParagraph,
): Promise<Block> {
  const base = { id: `b${index}`, docxIndex: index, originalXml: xml }

  if (el.name === 'w:ins' || el.name === 'w:del') {
    const openEnd = xml.indexOf('>') + 1
    const closeStart = xml.lastIndexOf(`</${el.name}>`)
    const child = splitXmlChildren(xml.slice(openEnd, closeStart)).find(
      (entry) => entry.name === 'w:p' || entry.name === 'w:tbl',
    )
    if (child) {
      // the wrapper is the deletion: the text it holds reads as the block's own
      const childXml = el.name === 'w:del' ? liveTextOfDeletedBlock(child.xml) : child.xml
      // wrapper offsets keep sectionAt on the right section for the inner block
      const inner = await buildBlock(
        { name: child.name, start: el.start, end: el.end },
        index,
        childXml,
        ctx,
      )
      let revisionAttrs: Record<string, string> = {}
      try {
        const parsed = xmlParser.parse(xml) as XNode[]
        const revisionNode = parsed.find((node) => nameOf(node) === el.name)
        if (revisionNode) revisionAttrs = attrsOf(revisionNode)
      } catch {
        /* malformed wrapper remains a protected passthrough */
      }
      inner.originalXml = xml
      inner.blockRevision = {
        kind: el.name === 'w:ins' ? 'ins' : 'del',
        author: revisionAttrs['w:author'] ?? '',
        ...(revisionAttrs['w:date'] ? { date: revisionAttrs['w:date'] } : {}),
        ...(revisionAttrs['w16du:dateUtc'] ? { dateUtc: revisionAttrs['w16du:dateUtc'] } : {}),
        ...(revisionAttrs['w:id'] ? { id: revisionAttrs['w:id'] } : {}),
      }
      return inner
    }
  }

  if (el.name === 'w:sectPr') {
    const sectPrChange = propChangeInfo(xml, 'w:sectPrChange')
    return {
      ...base,
      type: 'passthrough',
      label: 'Section properties',
      hidden: true,
      ...(sectPrChange ? { sectPrChange } : {}),
    }
  }
  if (el.name === 'w:tbl') {
    return {
      ...base,
      type: 'table',
      ...tableSummary(xml),
      table: extractTable(xml, ctx, el.start),
    }
  }

  // --- SDT (structured document tag): extract sdtContent paragraph as editable ---
  if (el.name === 'w:sdt') {
    // sdtContent that starts with a table (research-report templates wrap whole
    // tables in content controls): display as a real table. Untouched
    // it saves byte-identical; cell-text edits patch inside the sdt shell.
    const tblXml = sdtTableXml(xml)
    if (tblXml) {
      return {
        ...base,
        type: 'table',
        ...tableSummary(tblXml),
        table: extractTable(tblXml, ctx, el.start),
      }
    }
    const sdtResult = parseSdtBlock(xml)
    if (sdtResult) {
      const { shell, pXml, chain } = sdtResult
      // Build a synthetic BodyElement for the inner w:p; the sdt's own document
      // offsets keep sectionAt on the right section
      const syntheticEl: BodyElement = { name: 'w:p', start: el.start, end: el.end }
      // Build the block from the inner paragraph XML (keeps the sdt originalXml for passthrough)
      const innerBlock = await buildBlock(syntheticEl, index, pXml, ctx)
      // Attach the sdt shell and preserve the full sdt XML as the original
      innerBlock.originalXml = xml
      innerBlock.sdtShell = shell
      // A single-child control can still hold nested controls around its
      // paragraph: keep the whole chain with the bytes it owns (this block owns
      // the whole sdt xml in this path). No group id: a single block is not a
      // multi-block split and the editor's group logic must not treat it as one.
      innerBlock.sdtShells = chain.map((level, depth) => ({
        ...level.shell,
        level: depth,
        openBlock: index,
        openOffset: level.openStart,
        closeBlock: index,
        closeOffset: level.closeStart,
      }))
      attachInlineContentControls(innerBlock, pXml)
      // Label the block with the alias for UI affordance
      if (!innerBlock.label) {
        const aliasLabel = shell.alias || shell.tag || 'Content control'
        innerBlock.label = aliasLabel
      }
      return innerBlock
    }
    // No usable paragraph found → passthrough; keep the text visible at least.
    // A content-less sdt (w:sdtPr only, or empty sdtContent) renders as nothing
    // in Word, so it must not produce a visible placeholder chip.
    // the emptiness check stays on plainText: a lone tab or break with no
    // real text would otherwise flip this from invisible to a visible chip
    if (!plainText(xml).trim() && !xml.includes('<w:drawing') && !/<w:pict[\s>]/.test(xml)) {
      return { ...base, type: 'passthrough', label: 'Content control', invisibleMarker: true }
    }
    return { ...base, type: 'passthrough', label: 'Content control', previewText: previewText(xml) }
  }
  if (INVISIBLE_BODY_MARKERS.has(el.name)) {
    return { ...base, type: 'passthrough', label: el.name, invisibleMarker: true }
  }
  if (el.name === 'w:br') {
    // Word honors a <w:br> sitting directly in the body: page-type turns the page
    if (/w:type="page"/.test(xml)) {
      return {
        ...base,
        type: 'passthrough',
        label: 'Page break',
        fieldDisplay: { kind: 'pageBreak' },
      }
    }
    return { ...base, type: 'passthrough', label: el.name, invisibleMarker: true }
  }
  if (el.name !== 'w:p') {
    return { ...base, type: 'passthrough', label: el.name, previewText: '' }
  }

  // Feature-detect on XML with mc:Fallback stripped: Word pairs every modern
  // DrawingML shape (mc:Choice) with a legacy VML twin (<mc:Fallback><w:pict>),
  // so matching the raw bytes would misclassify every decorated paragraph as an
  // embedded object. Only detection uses this; saving still passes through the
  // original bytes untouched.
  // aidocs-ink runs are parsed separately into ParsedDoc.inks and re-emitted
  // from the save options; hide them from detection so an annotated text
  // paragraph stays an editable paragraph instead of a protected drawing.
  const detect = stripInkRuns(
    xml.includes('<mc:Fallback')
      ? xml.replace(/<mc:Fallback[^>]*>[\s\S]*?<\/mc:Fallback>/g, '')
      : xml,
  )
  // a drawingIndex counts drawings of the saved bytes: void when detection hid some (ink runs)
  const ownDrawings = (boxes: TextboxDisplay[]): TextboxDisplay[] => {
    if (detect === xml || !boxes.some((b) => b.drawingIndex !== undefined)) return boxes
    if (topLevelDrawings(detect).length === topLevelDrawings(xml).length) return boxes
    for (const box of boxes) {
      // nothing is left to address a shape without text or id by
      if (box.drawingIndex !== undefined && box.txbxIndex === undefined && !box.shapeId)
        box.readOnly = true
      delete box.drawingIndex
    }
    return boxes
  }

  // Paragraph: certain constructs are protected as whole passthrough blocks.
  // Regenerating them would silently drop structure (section breaks, fields,
  // footnote anchors...), which is exactly the kind of damage patch-save exists
  // to prevent.
  // Only a content-less section-break paragraph is protected: one with visible
  // text renders as a normal paragraph (Word shows its content on the section's
  // last page); its w:sectPr rides along in rawPPr, which mergePPrFormat keeps
  // verbatim on edits, so the section survives regeneration.
  if (detect.includes('<w:sectPr') && !plainText(detect).trim()) {
    // A picture is visible content too: full-bleed covers live in the very
    // paragraph that closes the cover section, and the chip dropped them.
    // Only a plain picture takes this route; charts, diagrams and shape text
    // need the display paths further down, which the sectPr chip still guards.
    if (!RICH_DRAWING_RE.test(detect) && (await hasResolvablePicture(detect, ctx)))
      return buildTextParagraph(base, xml, ctx, true, el.start)
    const sectPrChange = propChangeInfo(xml, 'w:sectPrChange')
    return {
      ...base,
      type: 'passthrough',
      label: 'Section break paragraph',
      previewText: '',
      ...(sectPrChange ? { sectPrChange } : {}),
    }
  }
  // Field chars inside textbox content don't make the paragraph itself a field
  // paragraph: research-report sidebars are VML textboxes embedding PAGE/date
  // fields, and those paragraphs must reach the textbox display path below
  //. Textbox blocks are protected passthrough anyway.
  const fieldDetect = detect.includes('<w:txbxContent') ? stripTextboxes(detect) : detect
  const hasFields =
    fieldDetect.includes('<w:fldChar') ||
    fieldDetect.includes('<w:fldSimple') ||
    fieldDetect.includes('<w:instrText')
  // Field paragraphs whose visible result is a picture (e.g. INCLUDEPICTURE)
  // should still display the image; the block stays protected either way.
  // Text after an in-line picture (a "Figure <SEQ>" caption sharing the
  // paragraph) rides along as the block's field display, like chart captions;
  // any other mix falls through to the field passthrough, whose preview keeps
  // the text instead of silently dropping it behind an image block.
  // Non-field drawing paragraphs take the drawing branch below, which keeps
  // mixed text + inline-image paragraphs editable.
  if (
    hasFields &&
    detect.includes('<w:drawing') &&
    !detect.includes('<c:chart') &&
    !detect.includes('r:dm=') &&
    !detect.includes('<dgm:')
  ) {
    const visible = plainText(stripTextboxes(detect)).trim()
    const drawingAt = detect.indexOf('<w:drawing')
    const trailingCaption =
      visible !== '' &&
      detect.includes('<wp:inline') &&
      !RICH_DRAWING_RE.test(detect) &&
      plainText(stripTextboxes(detect.slice(0, drawingAt))).trim() === ''
    const image = visible === '' || trailingCaption ? await extractImage(detect, ctx) : null
    if (image) {
      const caption = trailingCaption ? fieldDisplayOf(xml, ctx.styles, ctx.resolver) : undefined
      if (caption?.kind === 'text') {
        const runs = fieldResultRuns(xml, ctx, caption.left ?? '')
        if (runs) caption.runs = runs
      }
      if (!trailingCaption || caption?.kind === 'text') {
        return {
          ...base,
          type: 'image',
          label: 'Image',
          imageDataUrl: image,
          ...imageMeta(detect, ctx),
          ...(caption?.kind === 'text' ? { fieldDisplay: caption } : {}),
        }
      }
    }
  }
  const fieldPassthrough = (): Block => {
    const pStyle = tagAttr(xml, 'w:pStyle', 'w:val')
    const fieldDisplay = fieldDisplayOf(xml, ctx.styles, ctx.resolver, ctx.inIndexField)
    if (fieldDisplay?.kind === 'text') {
      const runs = fieldResultRuns(xml, ctx, fieldDisplay.left ?? '')
      if (runs) fieldDisplay.runs = runs
    }
    return {
      ...base,
      type: 'passthrough',
      label: fieldLabel(xml),
      previewText: previewText(xml),
      fieldDisplay,
      ...(pStyle ? { styleId: pStyle } : {}),
    }
  }
  // a chart sharing its paragraph with a caption field (SEQ) takes the chart
  // branch below, which keeps the caption as the block's field display
  const hasChart = detect.includes('<c:chart') || detect.includes('<cx:chart')
  if (hasFields && !hasChart && !zoteroField) {
    const node = mayHaveMathTypeNumbering(fieldDetect) ? textParagraphNode(xml) : undefined
    const fields = node && equationNumberFields(node)
    if (node && fields) {
      if (detect.includes('<w:object')) {
        await resolveBlipMedia(detect, ctx)
        await resolveOleMath(detect, ctx)
        const objects = detect.match(/<w:object\b[\s\S]*?<\/w:object>/g) ?? []
        if (!objects.every((object) => displayableOleObject(object, ctx))) return fieldPassthrough()
      }
      return buildTextParagraph(base, xml, ctx, true, el.start, undefined, { node, fields })
    }
    // Legacy field-form OLE ({ EMBED ... } / { LINK ... } around a w:object):
    // take the OLE display path so the packaged preview picture and its
    // declared size survive instead of a bare "Field (EMBED)" chip.
    if (detect.includes('<w:object') && onlyOleFields(fieldDetect)) {
      return {
        ...base,
        type: 'passthrough',
        label: 'Embedded object',
        previewText: previewText(detect),
        ...(await oleDisplay(detect, ctx)),
      }
    }
    // XE (index entry) fields are invisible markers; a paragraph whose only
    // fields are XE stays editable (extractRuns round-trips the markers).
    if (!onlyXeFields(detect)) return fieldPassthrough()
  }
  // TOC-styled paragraphs are part of a TOC field result even when they carry
  // no field chars themselves (entries with literal page numbers). Editing
  // them individually would corrupt the field, so they stay protected.
  // Word writes styleIds "TOC1".."TOC9"; Pages exports "TOC 1"/"TOC 2" (with
  // space); html2docx-style exports use opaque ids with the name "toc 1".
  const tocStyleId = tagAttr(xml, 'w:pStyle', 'w:val')
  if (tocStyleId && tocLevelOf(tocStyleId, ctx.styles) !== null) {
    return {
      ...base,
      type: 'passthrough',
      label: 'TOC entry',
      previewText: previewText(xml),
      fieldDisplay: fieldDisplayOf(xml, ctx.styles, ctx.resolver),
      styleId: tocStyleId,
    }
  }
  // the same for the entries of an index whose pages sit behind a tab: only its
  // first and last paragraphs carry the field chars
  if (tocStyleId && ctx.inIndexField && el.name === 'w:p' && isIndexTabEntry(xml, ctx.styles)) {
    return {
      ...base,
      type: 'passthrough',
      label: 'Index entry',
      previewText: previewText(xml),
      fieldDisplay: fieldDisplayOf(xml, ctx.styles, ctx.resolver, true),
      styleId: tocStyleId,
    }
  }
  // footnote / endnote references are editable: extractRuns turns them into
  // Run.noteRef markers that regenerate as w:footnoteReference / w:endnoteReference
  // Run-level w:ins / w:del are parsed into Run.ins / Run.del (editable).
  // Paragraph-property revisions (pPrChange / numberingChange / paragraph-mark
  // ins/del) live in pPr and survive editing via Block.rawPPr passthrough.
  // moveFrom / moveTo are now parsed as editable with move-revision markers.
  // Only run-level revision constructs the run model cannot round-trip stay
  // protected: run-property changes, a deleted field that does not fold into
  // one run (a partially deleted field, a stray w:delInstrText), table-cell ins/del.
  if (
    /<w:(cellIns|cellDel)[ />]/.test(detect) ||
    (detect.includes('<w:delInstrText') && !onlyXeFields(detect))
  ) {
    return {
      ...base,
      type: 'passthrough',
      label: 'Revised paragraph',
      previewText: previewText(detect),
    }
  }
  // display equations (oMathPara / math-only paragraphs) stay protected as a
  // whole; paragraphs mixing math with plain text fall through to
  // buildTextParagraph, where each m:oMath becomes an atomic inline math run
  if (
    detect.includes('<m:oMath') &&
    (detect.includes('<m:oMathPara') || plainText(detect).trim() === '')
  ) {
    const tokens = mathTokens(detect)
    const omml = ommlFragmentsOf(detect).join('')
    // 2D MathML only for pure equations; an oMathPara paragraph that also has
    // plain runs keeps the flat token strip so the surrounding text stays visible
    const mathml = plainText(detect).trim() === '' ? ommlToMathML(omml, ctx.mathLimits) : ''
    const latex = omml ? ommlToLatex(omml) : null
    const pPr = /<w:pPr>[\s\S]*?<\/w:pPr>/.exec(xml)?.[0] ?? ''
    const styleId = tagAttr(pPr, 'w:pStyle', 'w:val')
    const align = mathParaAlign(detect, pPr)
    const eff = resolveParagraphPropsXml(xml, resolverOf(ctx))
    const mathPara = detect.includes('<m:oMathPara')
    const jcDefault = mathPara && tagAttr(detect, 'm:jc', 'm:val') === undefined
    const paraAlign = eff.align === 'center' || eff.align === 'right' ? eff.align : 'left'
    return {
      ...base,
      type: 'passthrough',
      label: 'Equation',
      previewText: tokens.join(''),
      ...(styleId ? { styleId } : {}),
      formulaDisplay: {
        tokens,
        ...(mathml ? { mathml } : {}),
        ...(omml ? { omml } : {}),
        ...(latex ? { latex } : {}),
        sizeHalfPoints: mathSizeHalfPoints(omml, eff),
        ...(align ? { align } : {}),
        ...(mathPara ? { mathPara } : {}),
        ...(jcDefault ? { jcDefault, paraAlign } : {}),
        ...directParaGeometry(eff),
        ...additiveSpacingOf(resolverOf(ctx)),
      },
    }
  }
  if (detect.includes('<w:object') || /<w:pict[\s>]/.test(detect)) {
    // Legacy VML textboxes (v:shape/v:textbox) and WordArt (v:textpath) in
    // w:pict: extract the structured display model instead of flattening every
    // nested paragraph and table into one unreadable run — or degrading the
    // whole paragraph to an opaque chip. w:object (OLE) keeps the plain preview.
    if (
      !detect.includes('<w:object') &&
      (detect.includes('<w:txbxContent') ||
        VML_WORDART_RE.test(detect) ||
        hasFloatingVmlGeometry(detect))
    ) {
      // DrawingML pictures anchored next to the VML shape: resolve their media
      // and open the pictures gate, or the photos silently vanish from the page.
      // Host-level XML only — a picture nested in the textbox's own content
      // must not be lifted into a page-level photo box.
      const hostXml = stripTextboxes(detect)
      const anchoredPics =
        hostXml.includes('<w:drawing') &&
        (hostXml.includes('<pic:pic') || hostXml.includes('<a:blip'))
      if (anchoredPics || VML_PICT_RID_RE.test(hostXml)) await resolveBlipMedia(detect, ctx)
      const hostAlign = /<w:jc w:val="([^"]+)"/.exec(hostXml)?.[1]
      const textboxes = ownDrawings(
        extractTextboxes(
          detect,
          ctx,
          anchoredPics
            ? {
                shapes: true,
                pictures: true,
                align: hostAlign,
                section: ctx.sectionAt?.(el.start),
                docOffset: el.start,
                firstPage:
                  index > 0 &&
                  (ctx.firstPageBreakAt === undefined || el.start < ctx.firstPageBreakAt),
              }
            : {
                docOffset: el.start,
                ...(hasFloatingVmlGeometry(detect) ? { shapes: true } : {}),
                // pure VML paragraphs resolve mso-position keywords against the
                // section; a DrawingML twin keeps the section-free legacy placement
                ...(hostXml.includes('<w:drawing') ? {} : { section: ctx.sectionAt?.(el.start) }),
              },
        ),
      )
      const strayText = plainText(stripTextboxes(detect)).trim()
      // paragraphs mixing an inline VML picture with real text stay on the
      // editable run-image path below; boxes would drop the picture. Only a
      // v:imagedata with an r:id is a picture — WPS stamps a bare
      // <v:imagedata o:title=""/> on plain textbox shapes.
      // A picture inside a floating group floats with it.
      const keepForImages = strayText !== '' && VML_PICT_RID_RE.test(stripFloatingVmlGroups(detect))
      if (textboxes.length > 0 && !keepForImages) {
        // text the paragraph carries next to the shape (canvas + hyperlinks):
        // shown as a display-only line so it stays visible. A numbered anchor
        // paragraph is still an item of its list in Word, so its text rides as
        // strayRuns (marker + list geometry) instead of an unnumbered box
        const stray =
          strayText !== ''
            ? strayParaRuns(detect.replace(/<w:pict>[\s\S]*?<\/w:pict>/g, ''), ctx)
            : null
        const listStray =
          stray?.list && stray.runs.length > 0 ? { ...stray, list: stray.list } : null
        // text beside shapes that all float is the paragraph's own line: a box
        // line has none of its indents, tab stops, alignment or line rule
        const tabStray =
          !listStray && stray && stray.runs.length > 0 && textboxes.every((b) => b.floating)
            ? stray
            : null
        if (strayText !== '' && !listStray && !tabStray) {
          const strayBox = paragraphStrayBox(detect, ctx)
          if (strayBox) textboxes.push(strayBox)
        }
        // host paragraph jc only — a jc inside nested txbxContent must not
        // decide the outer block alignment
        const jc = /<w:jc w:val="([^"]+)"/.exec(stripTextboxes(detect))?.[1]
        return {
          ...base,
          type: 'passthrough',
          label: 'Text box',
          // floating shapes leave the flow, but Word still lays the anchor
          // paragraph out as an empty line of its own style and spacing
          ...(el.name === 'w:p'
            ? { anchorLine: tabStray ? strayAnchorLine(xml, ctx) : anchorLineOf(xml, ctx) }
            : {}),
          previewText: [
            ...(listStray || tabStray ? [strayText] : []),
            ...textboxes.flatMap((t) => t.paras.map((p) => p.runs.map((r) => r.text).join(''))),
          ].join('\n'),
          textboxes,
          ...(hostPageBreak(detect) ? { fieldDisplay: { kind: 'pageBreak' as const } } : {}),
          ...(jc === 'center'
            ? { imageAlign: 'center' as const }
            : jc === 'right' || jc === 'end'
              ? { imageAlign: 'right' as const }
              : {}),
          ...(listStray
            ? {
                strayRuns: listStray.runs,
                ...(listStray.styleId ? { strayStyleId: listStray.styleId } : {}),
                ...(listStray.indent ? { strayIndent: listStray.indent } : {}),
                ...(listStray.align ? { strayAlign: listStray.align } : {}),
                strayList: listStray.list,
              }
            : tabStray
              ? {
                  strayRuns: tabStray.runs,
                  ...(tabStray.styleId ? { strayStyleId: tabStray.styleId } : {}),
                  ...(tabStray.indent ? { strayIndent: tabStray.indent } : {}),
                  ...(tabStray.align ? { strayAlign: tabStray.align } : {}),
                }
              : {}),
        }
      }
    }
    // Plain VML picture (v:imagedata without OLE): stamps, watermark pictures,
    // Word-2003-era inline images. Render as a real image instead of an opaque
    // "Embedded object" chip (which loses both the picture and any run text).
    if (!detect.includes('<w:object') && VML_PICT_RID_RE.test(detect)) {
      const hasText = plainText(stripTextboxes(detect)).trim() !== ''
      if (hasText || !vmlImageMeta(detect).imageWrap) {
        // a picture in the line is a run of its paragraph, alone or beside text
        // (the pict fragment round-trips verbatim)
        await resolveBlipMedia(detect, ctx)
        const paragraph = buildTextParagraph(base, xml, ctx, true, el.start)
        // a lone picture no run could take (unresolved, or outside the runs read) is not dropped
        if (hasText || paragraph.runs?.some((r) => r.image)) return paragraph
      }
      // PDF-to-DOCX conversions put a whole page's table-grid VML pictures in
      // one paragraph. The first drives this image block and the rest ride as
      // display-only overlays sharing its original XML on save.
      const picts = [...detect.matchAll(/<w:pict\b[^>]*>[\s\S]*?<\/w:pict>/g)]
        .map((m) => m[0])
        .filter((pict) => VML_PICT_RID_RE.test(pict))
      const rId = /<v:imagedata[^>]*r:id="([^"]+)"/.exec(picts[0] ?? detect)?.[1]
      const image = rId
        ? await mediaDataUrl(ctx.zip, ctx.rels, rId, ctx.sourcePath ?? 'word/document.xml')
        : null
      if (image) {
        const meta = vmlImageMeta(detect, picts[0])
        const extras: NonNullable<Block['vmlExtraPictures']> = []
        for (const pict of picts.slice(1)) {
          if (!meta.imageWrap) break
          const extraRid = /<v:imagedata[^>]*r:id="([^"]+)"/.exec(pict)?.[1]
          if (!extraRid) continue
          const {
            imageWidthPx,
            imageHeightPx,
            imageOffsetXEmu,
            imageOffsetYEmu,
            imageRelH,
            imageRelV,
            imageWrap,
          } = vmlImageMeta(pict)
          if (
            !imageWidthPx ||
            !imageHeightPx ||
            imageOffsetXEmu == null ||
            imageOffsetYEmu == null ||
            (imageRelH !== 'page' && imageRelH !== 'margin') ||
            (imageRelV !== 'page' && imageRelV !== 'margin') ||
            (imageWrap !== 'behind' && imageWrap !== 'front')
          )
            continue
          const dataUrl = await mediaDataUrl(
            ctx.zip,
            ctx.rels,
            extraRid,
            ctx.sourcePath ?? 'word/document.xml',
          )
          if (dataUrl)
            extras.push({
              imageDataUrl: dataUrl,
              imageWidthPx,
              imageHeightPx,
              imageOffsetXEmu,
              imageOffsetYEmu,
              imageRelH,
              imageRelV,
              imageWrap,
            })
        }
        return {
          ...base,
          type: 'image',
          label: 'Image',
          imageDataUrl: image,
          ...meta,
          ...(hostPageBreak(detect) ? { fieldDisplay: { kind: 'pageBreak' as const } } : {}),
          ...(extras.length ? { vmlExtraPictures: extras } : {}),
        }
      }
    }
    if (
      !detect.includes('<w:object') &&
      plainText(detect).trim() === '' &&
      isInvisibleVmlPict(detect)
    ) {
      return {
        ...base,
        type: 'passthrough',
        label: 'Drawing object',
        invisibleMarker: true,
        ...(el.name === 'w:p' ? { anchorLine: anchorLineOf(xml, ctx) } : {}),
      }
    }
    // inline VML geometry (diamonds, arrows between words) and picts with no
    // drawable shape at all: the paragraph stays text, the shapes ride as
    // run images (SVG) so the text next to them keeps flowing
    if (!detect.includes('<w:object') && vmlPictsInlineOnly(detect, ctx.vmlShapeTypes)) {
      return buildTextParagraph(base, xml, ctx, true, el.start)
    }
    // VML horizontal rule (<hr> import: <v:rect o:hr="t">): Word lays the rule
    // picture on a line of its own that is one line of the rule run's font
    // (alone in the paragraph or wrapped under the runs), plus the paragraph
    // spacing — so it stays a text paragraph and the rule rides as a run image.
    // A passthrough chip dropped both the line and the spacing (~1 line short
    // per rule, cumulative page drift)
    if (!detect.includes('<w:object') && /<v:rect\b[^>]*\bo:hr="t"[^>]*>/.test(detect)) {
      if (detect.includes('<a:blip')) await resolveBlipMedia(detect, ctx)
      return buildTextParagraph(base, xml, ctx, true, el.start)
    }
    // OLE embed sharing the paragraph with real text or another drawing: an
    // "Embedded object" block renders only the preview picture, silently
    // dropping the rest. Keep the paragraph on the run-image path (the
    // w:object fragment round-trips verbatim). Only when every object's
    // preview resolved — otherwise the passthrough below at least keeps the
    // object bytes safe.
    if (
      detect.includes('<w:object') &&
      (plainText(stripTextboxes(detect)).trim() !== '' || detect.includes('<w:drawing'))
    ) {
      await resolveBlipMedia(detect, ctx)
      await resolveOleMath(detect, ctx)
      const objects = detect.match(/<w:object[\s\S]*?<\/w:object>/g) ?? []
      const displayable = objects.every((object) => displayableOleObject(object, ctx))
      if (displayable && objects.length > 0)
        return buildTextParagraph(base, xml, ctx, true, el.start)
    }
    const vmlRule =
      el.name === 'w:p' && !detect.includes('<w:object') && plainText(detect).trim() === ''
        ? vmlFloatingRule(detect)
        : null
    if (vmlRule) {
      return {
        ...base,
        type: 'passthrough',
        label: 'Drawing object',
        decorative: true,
        ...vmlRule,
        anchorLine: anchorLineOf(xml, ctx) ?? {},
      }
    }
    const ole = await oleDisplay(detect, ctx, xml)
    return {
      ...base,
      type: 'passthrough',
      label: ole.formulaDisplay ? 'Equation' : 'Embedded object',
      previewText: ole.formulaDisplay ? ole.formulaDisplay.tokens.join('') : previewText(detect),
      ...ole,
    }
  }
  if (detect.includes('<w:drawing')) {
    if (
      detect.includes('<c:chart') ||
      detect.includes('<cx:chart') ||
      detect.includes('r:dm=') ||
      detect.includes('<dgm:')
    ) {
      const isChart = detect.includes('<c:chart') || detect.includes('<cx:chart')
      // chartex (cx 2014 extension: sunburst/boxWhisker/waterfall…): Word pairs
      // the Choice with a pre-rendered picture fallback — exactly what other
      // renderers show. Prefer it; the data-model degrade only covers
      // fallback-less parts.
      if (isChart && !hasFields && detect.includes('/drawing/2014/chartex"')) {
        const fbImage = await extractImage(xml, ctx)
        if (fbImage) {
          return {
            ...base,
            type: 'image',
            label: 'Image',
            imageDataUrl: fbImage,
            ...imageMeta(xml, ctx),
          }
        }
      }
      const chartDisplay = isChart ? await extractChart(detect, ctx) : null
      // no drawable chart model (missing part, cache-less series): the caption
      // field paragraph renders as it did before charts took this branch
      if (isChart && !chartDisplay && hasFields) return fieldPassthrough()
      const caption =
        chartDisplay && plainText(stripTextboxes(detect)).trim() !== ''
          ? fieldDisplayOf(xml, ctx.styles, ctx.resolver)
          : undefined
      if (caption?.kind === 'text') {
        const runs = fieldResultRuns(xml, ctx, caption.left ?? '')
        if (runs) caption.runs = runs
      }
      const diagramText = isChart ? null : await extractDiagramText(detect, ctx)
      const diagramDisplay = isChart ? null : await extractDiagramDrawing(detect, ctx)
      // the diagram may share its paragraph with other anchored drawings
      // (photos, gallery shapes): extract those too, each at its own anchor,
      // instead of silently dropping everything but the diagram
      const frags = topLevelDrawings(detect)
      let siblingBoxes: TextboxDisplay[] = []
      if (!isChart && frags.length > 1) {
        if (diagramDisplay) {
          const dmFrag = frags.find((f) => f.includes('r:dm='))
          const meta = dmFrag ? drawingAnchorMeta(dmFrag) : {}
          if (meta.anchored) {
            diagramDisplay.offsetXEmu = meta.offsetXEmu
            diagramDisplay.offsetYEmu = meta.offsetYEmu
            diagramDisplay.floating = true
          }
        }
        await resolveBlipMedia(detect, ctx)
        siblingBoxes = ownDrawings(
          extractTextboxes(detect, ctx, {
            shapes: true,
            pictures: true,
            section: ctx.sectionAt?.(el.start),
            docOffset: el.start,
          }),
        )
      }
      return {
        ...base,
        type: 'passthrough',
        label: isChart ? 'Chart' : 'SmartArt',
        ...(chartDisplay ? { chartDisplay, previewText: chartDisplay.title ?? '' } : {}),
        ...(caption?.kind === 'text' ? { fieldDisplay: caption } : {}),
        ...(diagramText ? { previewText: diagramText } : {}),
        ...(diagramDisplay ? { diagramDisplay } : {}),
        ...(siblingBoxes.length > 0 ? { textboxes: siblingBoxes } : {}),
      }
    }
    // drawing canvas (lockedCanvas): scaled child geometry + raw-size text
    if (detect.includes('<lc:lockedCanvas')) {
      await resolveBlipMedia(detect, ctx)
      const canvas = extractLockedCanvas(detect, ctx)
      if (canvas) {
        const frags = topLevelDrawings(detect)
        const meta = frags.length > 0 ? drawingAnchorMeta(frags[0]) : {}
        if (meta.anchored) {
          // horizontal anchor offset only: LO renders these canvases from the
          // anchor paragraph's top, dropping the vertical offset
          canvas.offsetXEmu = meta.offsetXEmu
          if (meta.noWrap) canvas.floating = true
        }
        return {
          ...base,
          type: 'passthrough',
          label: 'Drawing object',
          diagramDisplay: canvas,
          previewText: canvas.shapes.flatMap((s) => s.texts ?? []).join('\n'),
        }
      }
    }
    const image = await extractImage(detect, ctx)
    // wps shapes would vanish on the plain-paragraph and single-image paths:
    // paragraphs carrying them prefer the box-extraction route below
    const hasWsp = detect.includes('<wps:wsp')
    // text next to a row of side-wrapped pictures covering the column: no text
    // fits beside the row, so the pictures band (photo-box route) instead of
    // stacking as CSS floats that cannot share a line
    let spanningPhotoRow = false
    if (image) {
      // shapes carrying textbox content alongside a blip (photo-framed quote
      // boxes, image-filled shapes with captions): an image block would drop
      // the text, so fall through to the textbox display below instead
      const boxed = detect.includes('<w:txbxContent')
        ? extractTextboxes(detect, ctx).some((t) =>
            t.paras.some(
              (p) =>
                p.runs.some((r) => r.text.trim() !== '') ||
                p.cells?.some((c) => c.paras.some((rs) => rs.some((r) => r.text.trim() !== ''))),
            ),
          )
        : false
      if (!boxed) {
        // picture(s) sharing the paragraph with real text — or several inline
        // pictures in one paragraph: an image block keeps only the first blip
        // and drops every text run, so stay an editable paragraph with
        // run-level images. Anchored (floating) pictures keep their wp:anchor
        // geometry on Run.image and float in the editor like Word.
        const multiPic = (detect.match(/<a:blip[ />]/g) ?? []).length > 1
        const hasText = plainText(stripTextboxes(detect)).trim() !== ''
        const drawings = topLevelDrawings(detect)
        const anchoredDrawings = drawings.filter((f) => f.includes('<wp:anchor')).length
        // logo row (one floating + inline pictures): the image block would keep only the floating blip
        const inlineBesideAnchor =
          anchoredDrawings === 1 &&
          drawings.some((f) => !f.includes('<wp:anchor') && f.includes('<pic:pic'))
        if (
          (hasText && !hasWsp) ||
          (multiPic && (!detect.includes('<wp:anchor') || (inlineBesideAnchor && !hasWsp)))
        ) {
          await resolveBlipMedia(detect, ctx)
          // inline pictures must keep flowing: the photo-box route freezes the
          // paragraph into one unsplittable protected block, so a gallery of
          // inline photos spanning several pages would be clipped to one
          const inlinePics = drawings.filter(
            (f) => !f.includes('<wp:anchor') && f.includes('<pic:pic'),
          ).length
          spanningPhotoRow =
            hasText &&
            anchoredDrawings >= 2 &&
            inlinePics === 0 &&
            extractTextboxes(detect, ctx, {
              pictures: true,
              section: ctx.sectionAt?.(el.start),
              docOffset: el.start,
            }).some((b) => b.bandBottomPx !== undefined)
          if (!spanningPhotoRow) return buildTextParagraph(base, xml, ctx, true, el.start)
        }
        // several separately-anchored pictures in one paragraph (photo walls):
        // the single-image block keeps only the first blip and drops the other
        // photos with their anchor offsets, so take the photo-box route below
        if (!hasWsp && anchoredDrawings === 0) {
          await resolveBlipMedia(detect, ctx)
          const paragraph = buildTextParagraph(base, xml, ctx, true, el.start)
          // a picture outside the runs read (an mc:Fallback, a wrapped run) stays a picture block
          if (paragraph.runs?.some((r) => r.image)) return paragraph
        }
        if (!hasWsp && anchoredDrawings <= 1) {
          const meta = imageMeta(detect, ctx)
          const sect = ctx.sectionAt?.(el.start)
          resolveSideMarginPicture(meta, detect, sect)
          if (
            (ctx.floatTableAhead &&
              pictureBesideFloatTable(meta, detect, ctx.floatTableAhead, sect)) ||
            pictureOverhangsColumn(meta, detect, sect)
          ) {
            meta.imageBand = true
            // the band positions by offset: resolve a wp:align pair into one
            // (page-top aligned cover art pins to the paper edge)
            if (meta.imageOffsetXEmu === undefined && sect)
              meta.imageOffsetXEmu = alignedPictureXEmu(meta, detect, sect)
            if (
              meta.imageOffsetYEmu === undefined &&
              /<wp:positionV[^>]*relativeFrom="page"[^>]*>\s*<wp:align>top<\/wp:align>/.test(detect)
            ) {
              meta.imageOffsetYEmu = 0
              meta.imageRelV = 'page'
            }
          }
          const sideWrapped = /^(?:square|tight|through)-(?:left|right)$/.test(meta.imageWrap ?? '')
          // Word lays out the anchor paragraph's own (empty) line beside a
          // side-wrapped picture and under a behind/in-front one alike
          const overlay = meta.imageWrap === 'front' || meta.imageWrap === 'behind'
          return {
            ...base,
            type: 'image',
            label: 'Image',
            imageDataUrl: image,
            ...meta,
            ...((sideWrapped && !meta.imageBand) || overlay
              ? { anchorLine: anchorLineOf(xml, ctx) }
              : {}),
          }
        }
      }
    }
    // picture fills inside shapes (a:blipFill) and sibling/grouped pic:pic
    // blips resolve from pre-fetched media
    if (detect.includes('<a:blip')) await resolveBlipMedia(detect, ctx)
    const hostXml = stripTextboxes(detect)
    const strayText = plainText(hostXml).trim()
    // blanks a run draws on (an underlined rule of spaces) are a line of text too
    const blanks = strayText === '' && plainText(hostXml) !== '' ? strayParaRuns(detect, ctx) : null
    const drawnBlanks = blanks?.runs.some((r) => r.underline || r.strike) ? blanks : null
    // shapes on: textless preset shapes (stars, triangles, block arrows,
    // anchored connectors) render instead of degrading to a chip; pictures on:
    // grouped/sibling pic:pic drawings render as photo boxes
    const textboxes = ownDrawings(
      extractTextboxes(detect, ctx, {
        shapes: true,
        pictures: true,
        // the editor aligns an inline group that has the line to itself
        // (inlineGroupWidthPx); beside text its shapes carry the offset
        align:
          strayText !== '' || drawnBlanks ? /<w:jc w:val="([^"]+)"/.exec(hostXml)?.[1] : undefined,
        section: ctx.sectionAt?.(el.start),
        docOffset: el.start,
        // page-pinning needs content ABOVE the anchor paragraph to matter: a
        // first-block anchor is already exact under the paragraph-origin path
        // (and stays aligned with the body text around it)
        firstPage:
          index > 0 && (ctx.firstPageBreakAt === undefined || el.start < ctx.firstPageBreakAt),
      }),
    )
    const boxTexts = textboxes.flatMap((t) =>
      t.paras.map((p) => p.runs.map((r) => r.text).join('')),
    )
    // Anchored decorative shape (underline rule, background box...) in a
    // paragraph that also carries real text: parse it as a normal paragraph so
    // the text stays readable/editable. The shape lives in runs we do not
    // regenerate — the block still saves byte-identical while untouched, and
    // only loses the decoration if the user actually edits this paragraph.
    // Content-carrying textboxes are the exception: the plain-paragraph path
    // would silently drop their text, so the block stays a textbox passthrough
    // (the stray text joins the preview instead of vanishing). Same for
    // wps-shape paragraphs that extracted visible boxes: dropping them loses
    // real page furniture (cards, dividers), so the text rides along as
    // display-only strayRuns instead.
    if (
      strayText !== '' &&
      !spanningPhotoRow &&
      !boxTexts.some((t) => t.trim() !== '') &&
      !(hasWsp && textboxes.length > 0)
    ) {
      const block = buildTextParagraph(base, xml, ctx, true, el.start)
      const ruleOverlays = anchoredRuleOverlays(detect, ctx)
      return ruleOverlays.length > 0 ? { ...block, ruleOverlays } : block
    }
    // Anchored textboxes (code boxes, callout cards): all visible text lives in
    // w:txbxContent. Extract a display-only model so content and box styling
    // render; the block stays protected and saves byte-identical. Text the
    // paragraph itself carries next to the boxes is kept as display-only runs
    // (strayRuns) so it doesn't vanish from the page.
    if (textboxes.length > 0) {
      // inline pictures sharing an anchored-drawing paragraph flow as stray run
      // images: a non-floating photo box would knock the whole block out of the
      // zero-height floating overlay (Word keeps them on the paragraph's line)
      const inlineRunPics =
        detect.includes('<wp:anchor') &&
        topLevelDrawings(detect).some(
          (f) =>
            !f.includes('<wp:anchor') && f.includes('<pic:pic') && !f.includes('<w:txbxContent'),
        )
      const stray =
        strayText !== '' || inlineRunPics ? strayParaRuns(detect, ctx, inlineRunPics) : drawnBlanks
      const meta = imageMeta(detect, ctx)
      // Word sizes the anchor paragraph's own line by its paragraph mark, so an
      // empty spacer paragraph (w:sz 2-6 carrying only a divider rule) keeps
      // its 1-3pt line instead of a default-size strut; a side-wrapped anchor
      // gets its line from the float path
      const sideFloat =
        /-(?:left|right)$/.test(meta.imageWrap ?? '') &&
        textboxes.length === 1 &&
        textboxes[0].wrapSide !== undefined
      const anchorLine =
        stray?.runs.length || (el.name === 'w:p' && !sideFloat)
          ? strayAnchorLine(xml, ctx)
          : undefined
      return {
        ...base,
        type: 'passthrough',
        label: 'Text box',
        previewText: (strayText !== '' ? [strayText, ...boxTexts] : boxTexts).join('\n'),
        textboxes,
        ...(/^<w:p\b[^>]*>\s*<w:pPr>(?:(?!<\/w:pPr>)[\s\S])*?<w:snapToGrid w:val="(?:0|false)"\s*\/>/.test(
          xml,
        )
          ? { anchorSnapToGrid: false as const }
          : {}),
        ...(hostPageBreak(detect) ? { fieldDisplay: { kind: 'pageBreak' as const } } : {}),
        // the line lays out with the anchor paragraph's spacing and line rule;
        // wp:positionV paragraph offsets count from the top of its
        // space-before (Word probe 2026-09-17)
        ...(anchorLine ? { anchorLine } : {}),
        ...(stray && stray.runs.length > 0
          ? {
              strayRuns: stray.runs,
              ...(stray.styleId ? { strayStyleId: stray.styleId } : {}),
              ...(stray.indent ? { strayIndent: stray.indent } : {}),
              ...(stray.align ? { strayAlign: stray.align } : {}),
              ...(stray.bidi ? { strayBidi: true as const } : {}),
              ...(stray.list ? { strayList: stray.list } : {}),
            }
          : {}),
        ...meta,
      }
    }
    // wps paragraph whose shapes all turned out invisible: fall back to the
    // plain image block the pre-shape path would have produced
    if (image) {
      return {
        ...base,
        type: 'image',
        label: 'Image',
        imageDataUrl: image,
        ...imageMeta(detect, ctx),
      }
    }
    // Picture whose media cannot be shown (rel missing / pointing at a
    // non-media part, or metafile conversion failed): empty frame at the
    // declared extent
    // instead of a bare chip. Bytes still pass through untouched.
    if (detect.includes('<a:blip') || detect.includes('<pic:pic')) {
      const docPr = /<wp:docPr [^>]*\/?>/.exec(detect)?.[0] ?? ''
      const alt = /\bdescr="([^"]+)"/.exec(docPr)?.[1] ?? /\bname="([^"]+)"/.exec(docPr)?.[1]
      return {
        ...base,
        type: 'passthrough',
        label: 'Image',
        brokenImage: true,
        ...(alt ? { previewText: decodeEntities(alt) } : {}),
        ...imageMeta(detect, ctx),
      }
    }
    if (isInvisibleEmptyShape(detect)) {
      return { ...base, type: 'passthrough', label: 'Drawing object', invisibleMarker: true }
    }
    const decorative = isThinRule(detect)
    // a floating rule (connector line) leaves the paragraph's own empty line in
    // the flow; Word lays the line out at its posOffset over that line
    const anchoredRule = decorative && el.name === 'w:p' && detect.includes('<wp:anchor')
    const ruleMeta = anchoredRule ? imageMeta(detect, ctx) : undefined
    return {
      ...base,
      type: 'passthrough',
      label: 'Drawing object',
      decorative,
      ...(decorative ? ruleDisplayOf(detect) : {}),
      ...(anchoredRule ? { anchorLine: anchorLineOf(xml, ctx) ?? {} } : {}),
      ...(ruleMeta?.imageOffsetYEmu !== undefined && ruleMeta.imageRelV === undefined
        ? { imageOffsetYEmu: ruleMeta.imageOffsetYEmu }
        : {}),
      ...(ruleMeta?.imageOffsetXEmu !== undefined && ruleMeta.imageRelH === undefined
        ? { imageOffsetXEmu: ruleMeta.imageOffsetXEmu }
        : {}),
    }
  }

  return buildTextParagraph(base, xml, ctx, false, el.start, zoteroField)
}

/** the blocks read with link markers whose markers do not pair up, or that did not stay paragraphs */
function unpairedLinkMarkBlocks(blocks: Block[], marked: Map<number, BodyElement>): number[] {
  const loose = new Set<number>()
  const open: number[] = []
  for (const i of [...marked.keys()].sort((a, b) => a - b)) {
    const block = blocks[i]
    if (block.type !== 'paragraph') {
      loose.add(i)
      continue
    }
    for (const run of block.runs ?? []) {
      if (run.linkBegin !== undefined) open.push(i)
      else if (run.linkEnd) {
        const begin = open.pop()
        if (begin === undefined || loose.has(begin)) loose.add(i)
      }
    }
  }
  for (const i of open) loose.add(i)
  return [...loose]
}

type ZoteroFieldPart = NonNullable<Run['zoteroFieldPart']>

interface ZoteroFieldParagraph {
  id: number
  instruction: string
  part: ZoteroFieldPart
}

/** Find complex Zotero fields whose cached result crosses top-level paragraphs. */
function crossParagraphZoteroFields(
  bodyElements: BodyElement[],
  documentXml: string,
): Map<number, ZoteroFieldParagraph> {
  const result = new Map<number, ZoteroFieldParagraph>()
  let nextId = 1
  let active: { depth: number; instruction: string; paragraphStarts: number[] } | undefined
  const tokenRe = /<w:fldChar\b[^>]*>|<w:instrText\b[^>]*>[\s\S]*?<\/w:instrText>/g

  for (const el of bodyElements) {
    if (el.name !== 'w:p') {
      active = undefined
      continue
    }
    const xml = documentXml.slice(el.start, el.end)
    if (active) active.paragraphStarts.push(el.start)

    for (const match of xml.matchAll(tokenRe)) {
      const token = match[0]
      if (token.startsWith('<w:instrText')) {
        if (active?.depth === 1) {
          active.instruction += decodeEntities(token.replace(/<[^>]+>/g, ''))
        }
        continue
      }
      const fieldType = /\bw:fldCharType\s*=\s*["'](begin|separate|end)["']/.exec(token)?.[1]
      if (fieldType === 'begin') {
        if (active) active.depth++
        else active = { depth: 1, instruction: '', paragraphStarts: [el.start] }
      } else if (fieldType === 'end' && active) {
        active.depth--
        if (active.depth === 0) {
          const paragraphs = [...new Set(active.paragraphStarts)]
          const instruction = active.instruction.trim()
          if (paragraphs.length > 1 && ZOTERO_INLINE_FIELD_RE.test(instruction)) {
            const id = nextId++
            paragraphs.forEach((start, index) => {
              const part: ZoteroFieldPart =
                index === 0 ? 'begin' : index === paragraphs.length - 1 ? 'end' : 'inside'
              result.set(start, { id, instruction, part })
            })
          }
          active = undefined
        }
      }
    }
  }
  return result
}

/**
 * Effective heading level 1-9 (Word TOC/outline semantics): direct pPr
 * w:outlineLvl wins (9 = body text), then the style's level, then a built-in
 * HeadingN styleId the document never defined.
 */
/** the tracked paragraph-property change (w:pPrChange) a paragraph's w:pPr holds: who, when, and the modeled old properties */
function pPrChangeInfoOf(pPr: XNode | undefined, ctx: BuildContext): Block['pPrChangeInfo'] {
  const pPrChangeEl = pPr ? findChild(pPr, 'w:pPrChange') : undefined
  if (!pPrChangeEl) return undefined
  const attrs = attrsOf(pPrChangeEl)
  const info: NonNullable<Block['pPrChangeInfo']> = { author: attrs['w:author'] ?? '' }
  if (attrs['w:date']) info.date = attrs['w:date']
  if (attrs['w16du:dateUtc']) info.dateUtc = attrs['w16du:dateUtc']
  if (attrs['w:id']) info.id = attrs['w:id']
  const oldPPr = findChild(pPrChangeEl, 'w:pPr')
  if (!oldPPr) return info
  const old: NonNullable<NonNullable<Block['pPrChangeInfo']>['old']> = {
    ...(extractParaFormat(oldPPr) ?? {}),
  }
  const oldStyleId = attrsOf(findChild(oldPPr, 'w:pStyle') ?? {})['w:val']
  if (oldStyleId) old.styleId = oldStyleId
  const oldNumPr = findChild(oldPPr, 'w:numPr')
  const oldNumId = oldNumPr ? attrsOf(findChild(oldNumPr, 'w:numId') ?? {})['w:val'] : undefined
  if (oldNumId) {
    old.type = 'docListItem'
    old.numId = oldNumId
    old.ilvl = parseInt(attrsOf(findChild(oldNumPr!, 'w:ilvl') ?? {})['w:val'] ?? '0', 10) || 0
    old.kind = listKindOf(ctx, oldNumId, old.ilvl)
  } else {
    const oldLevel = headingLevelOf(oldPPr, oldStyleId, ctx)
    if (oldLevel) {
      old.type = 'docHeading'
      old.level = oldLevel
    } else if (oldStyleId) {
      old.type = 'docParagraph'
    }
  }
  if (Object.keys(old).length > 0) info.old = old
  return info
}

function headingLevelOf(
  pPr: XNode | undefined,
  styleId: string | undefined,
  ctx: BuildContext,
): number | undefined {
  const direct = pPr ? attrsOf(findChild(pPr, 'w:outlineLvl') ?? {})['w:val'] : undefined
  if (direct !== undefined) {
    const lvl = parseInt(direct, 10)
    return lvl >= 0 && lvl <= 8 ? lvl + 1 : undefined
  }
  if (!styleId) return undefined
  const info = ctx.styles.get(styleId)
  if (info) return info.headingLevel
  const m = /^Heading([1-9])$/i.exec(styleId)
  return m ? parseInt(m[1], 10) : undefined
}

/** heading level owed to a direct w:outlineLvl alone (the style contributes none) */
function outlineOnlyHeading(
  pPr: XNode | undefined,
  styleId: string | undefined,
  ctx: BuildContext,
): boolean {
  if (!pPr || !findChild(pPr, 'w:outlineLvl')) return false
  return headingLevelOf(undefined, styleId, ctx) === undefined
}

/** w:cs face of a run without its own: character style, paragraph style (or the
 * default one), then docDefaults — an empty theme cs slot there already resolved
 * to the script-table face (Word: Arabic under minorBidi "" + bidi ar-SA = Arial) */
function inheritedCsFont(
  rStyleId: string | undefined,
  pStyleId: string | undefined,
  ctx: BuildContext,
): string | undefined {
  const styles = ctx.styles
  const para = pStyleId ? styles?.get(pStyleId) : defaultParaStyle(styles)
  return (
    (rStyleId ? styles?.get(rStyleId)?.display?.csFont : undefined) ??
    para?.display?.csFont ??
    ctx.docDefaults?.csFont
  )
}

const defaultParaStyleCache = new WeakMap<Map<string, StyleInfo>, StyleInfo | null>()
function defaultParaStyle(styles?: Map<string, StyleInfo>): StyleInfo | undefined {
  if (!styles) return undefined
  let s = defaultParaStyleCache.get(styles)
  if (s === undefined) {
    s = [...styles.values()].find((i) => i.isDefault && i.type === 'paragraph') ?? null
    defaultParaStyleCache.set(styles, s)
  }
  return s ?? undefined
}

/**
 * Shadow mode: read the paragraph's own w:pPr through the legacy reader and
 * record where it disagrees with the resolver's direct view. No effect on the
 * parsed model.
 */
function shadowParaFormat(
  ctx: BuildContext,
  surface: NonNullable<ResolveDiff['surface']>,
  pPr: XNode | undefined,
  styleBidi: boolean | undefined,
  resolved: ParaFormat | undefined,
  runs: Run[],
): void {
  if (!ctx.resolveDiff) return
  const legacy = extractParaFormat(pPr ?? {}, ctx.themeColors, styleBidi)
  const diffs = shadowCompare(legacy, resolved)
  if (diffs.length === 0) return
  const text = runs
    .map((r) => r.text)
    .join('')
    .slice(0, 40)
  for (const d of diffs) ctx.resolveDiff.push({ ...d, surface, text })
}

/** the legacy reader's style-chain bidi: numbering level, paragraph style, docDefaults */
function styleBidiOf(
  ctx: BuildContext,
  styleId: string | undefined,
  listRef: { numId: string; ilvl: number } | undefined,
): boolean | undefined {
  const levelBidi = listRef
    ? ctx.numbering.get(listRef.numId)?.levels[listRef.ilvl]?.bidi
    : undefined
  const paraStyle = styleId ? ctx.styles.get(styleId) : ctx.defaultParaStyle
  return levelBidi ?? paraStyle?.display?.bidi ?? ctx.docDefaults?.bidi
}

/** the paragraph's direct ParaFormat off the resolver, plus the w:pPr-only keys */
function resolvedParaFormat(
  eff: EffectivePPr,
  pPr: XNode | undefined,
  theme: ThemeColors | null | undefined,
): ParaFormat | undefined {
  const format: ParaFormat = { ...directParaFormat(eff), ...(pPr ? pPrOnlyFormat(pPr, theme) : {}) }
  return Object.keys(format).length > 0 ? format : undefined
}

/** parse a w:p as editable text content (paragraph / heading / listItem) */
/** Word's built-in text size when neither docDefaults nor the default style sets one */
const WORD_DEFAULT_SIZE_HALF_POINTS = 20

/**
 * Twips per "character" for a paragraph's character-unit indents (Word for Mac
 * probe, 2026-09-02). The special indents follow the first text run — its w:sz
 * plus its w:spacing letter spacing; an empty run does not count and the
 * paragraph mark never does (a run-less paragraph falls back to its mark, then
 * its style). Left/right follow the default paragraph style's size, whatever
 * the paragraph's own style or runs say. Under a linesAndChars document grid
 * every character advances by charSpace/4096 pt more, and so do both units
 * (snapToGrid off included).
 */
function normalSizeHalfPoints(ctx: BuildContext): number {
  return (
    ctx.defaultParaStyle?.display?.sizeHalfPoints ??
    ctx.docDefaults?.sizeHalfPoints ??
    WORD_DEFAULT_SIZE_HALF_POINTS
  )
}

/** an oMathPara follows its m:jc (Word default centerGroup, emitted explicitly so the
 *  paragraph style's alignment cannot win); a bare math-only paragraph is inline maths
 *  in Word and follows the paragraph's own w:jc (default left) */
function mathParaAlign(paragraphXml: string, pPr: string): FormulaDisplay['align'] {
  if (paragraphXml.includes('<m:oMathPara')) {
    const jc = tagAttr(paragraphXml, 'm:jc', 'm:val')
    return jc === 'left' || jc === 'right' || jc === 'center' ? jc : 'centerGroup'
  }
  const jc = tagAttr(pPr, 'w:jc', 'w:val')
  return jc === 'center' ? 'center' : jc === 'right' || jc === 'end' ? 'right' : 'left'
}

/** display maths size: first w:sz inside the OMML (m:r or m:ctrlPr), else the paragraph
 *  mark resolved through its chain (direct, style, docDefaults) */
function mathSizeHalfPoints(omml: string, eff: EffectivePPr): number {
  const explicit = parseInt(tagAttr(omml, 'w:sz', 'w:val') ?? '', 10)
  if (Number.isFinite(explicit)) return Math.max(1, explicit)
  return eff.mark.sizeHalfPoints
}

/** the document's resolver context (one per parse; shared caches live on it) */
function resolverOf(ctx: BuildContext): ResolveCtx {
  return (ctx.resolver ??= {
    styles: ctx.styles,
    ...(ctx.defaultParaStyle ? { defaultParaStyle: ctx.defaultParaStyle } : {}),
    ...(ctx.docDefaults ? { docDefaults: ctx.docDefaults } : {}),
    numbering: ctx.numbering,
    themeFonts: ctx.themeFonts,
    themeColors: ctx.themeColors,
    compat: ctx.compat ?? {
      mode: ctx.compatibilityMode ?? 0,
      additiveParaSpacing: false,
      indentNotNumberingTabStop: false,
    },
  })
}

/** the document resolver scoped to a table's cells (shared caches) */
function cellResolverOf(
  ctx: BuildContext,
  tableStyleId: string | undefined,
  cond: TableCond[],
): ResolveCtx {
  const base = resolverOf(ctx)
  base.cache ??= new WeakMap()
  base.styleMemo ??= new Map()
  return { ...base, table: { ...(tableStyleId ? { styleId: tableStyleId } : {}), cond } }
}

/** a paragraph resolved for its runs: the resolver context the runs read through */
interface ParaResolve {
  eff: EffectivePPr
  rctx: ResolveCtx
}

/** per-paragraph run resolution: one EffectiveRPr per distinct rPr slice */
interface RunResolve extends ParaResolve {
  memo: Map<string, EffectiveRPr>
  /** the paragraph style chain's w:rtl (the inherited value of a run without its own flag) */
  paraRtl: boolean | undefined
  /** shadow mode collector */
  diff?: ResolveDiff[]
}

function runResolveOf(ctx: BuildContext, pNode: XNode, para: ParaResolve | undefined): RunResolve {
  const rctx = para?.rctx ?? resolverOf(ctx)
  const eff = para?.eff ?? resolveParagraphProps(findChild(pNode, 'w:pPr'), rctx)
  const paraStyle = eff.styleId ? rctx.styles.get(eff.styleId) : rctx.defaultParaStyle
  return {
    eff,
    rctx,
    memo: new Map(),
    paraRtl: paraStyle?.display?.rtl ?? rctx.docDefaults?.rtl,
    ...(ctx.resolveDiff ? { diff: ctx.resolveDiff } : {}),
  }
}

/** the direct run fields the resolver reads for extractRun */
const DIRECT_RUN_KEYS = [
  'bold',
  'italic',
  'sizeHalfPoints',
  'underline',
  'strike',
  'caps',
  'charSpacingTwips',
  'kernHalfPoints',
  'vertAlign',
  'font',
  'fontAscii',
  'eastAsiaFont',
  'eaSlotEmpty',
  'csFont',
] as const

function effectiveRunOf(res: RunResolve, rPr: XNode | undefined, key = ''): EffectiveRPr {
  const hit = res.memo.get(key)
  if (hit) return hit
  const eff = resolveRunProps(rPr, res.eff, res.rctx)
  res.memo.set(key, eff)
  return eff
}

/**
 * Size (half-points) the paragraph mark declares for an empty line or a list
 * marker: its own w:sz, or the Cs chain when the mark is w:rtl itself (Word:
 * a `<w:sz 36/><w:rtl/>` mark under a szCs=24 style lays a 12pt empty line).
 */
function markSizeOf(eff: EffectivePPr, pPr: XNode | undefined): number | undefined {
  if (eff.mark.source.sizeHalfPoints === 'direct') return eff.mark.sizeHalfPoints
  const markRPr = pPr ? findChild(pPr, 'w:rPr') : undefined
  if (eff.bidi || (markRPr && onOffOf(markRPr, 'w:rtl') === true)) return eff.mark.sizeHalfPoints
  return undefined
}

/** Colour and highlight the paragraph mark itself declares: a list marker is drawn with them */
function markPaintOf(
  eff: EffectivePPr,
  pPr: XNode | undefined,
): Pick<ParaFormat, 'markColor' | 'markHighlight'> {
  const markRPr = pPr ? findChild(pPr, 'w:rPr') : undefined
  const highlight = markRPr ? attrsOf(findChild(markRPr, 'w:highlight') ?? {})['w:val'] : undefined
  return {
    ...(eff.mark.source.color === 'direct' && eff.mark.color ? { markColor: eff.mark.color } : {}),
    ...(highlight && highlight !== 'none' ? { markHighlight: highlight } : {}),
  }
}

/**
 * Fold the resolved paragraph into the direct-only ParaFormat: the display
 * flags the renderer reads per paragraph (autoSpace, wordWrap, overflowPunct,
 * eastAsiaLang), the style chain's tab stops (inherited), and the twips the
 * character-unit indents resolve to. Everything else stays what the paragraph's
 * own w:pPr declares; the style chain cascades through the renderer's CSS.
 */
function foldEffectiveFormat(
  format: ParaFormat | undefined,
  pPr: XNode | undefined,
  eff: EffectivePPr,
): ParaFormat {
  const out: ParaFormat = format ? { ...format } : {}
  // a paragraph without its own w:bidi takes the resolved direction; the
  // generator needs the flag to write the logical jc Word expects
  if (eff.bidi && !out.bidi && !out.bidiInherited) {
    out.bidiInherited = true
    if (out.align === 'left' || out.align === 'right')
      out.align = out.align === 'left' ? 'right' : 'left'
  }
  const autoSpace = autoSpaceMode(eff.autoSpaceDE, eff.autoSpaceDN)
  if (autoSpace !== undefined && autoSpace !== true) out.autoSpace = autoSpace
  if (!eff.wordWrap && out.wordWrap === undefined) out.wordWrap = false
  if (!eff.overflowPunct && out.overflowPunct === undefined) out.overflowPunct = false
  // docDefaults w:lang stays off the paragraph: the renderer's default already covers it
  if (
    out.eastAsiaLang === undefined &&
    eff.eastAsiaLang &&
    eff.source.eastAsiaLang !== 'docDefaults'
  )
    out.eastAsiaLang = eff.eastAsiaLang
  const direct = out.tabStops ?? []
  const inherited = eff.tabStops
    .filter((s) => !direct.some((d) => d.pos === s.pos))
    .map((s) => ({ ...s, inherited: true as const }))
  if (inherited.length > 0) out.tabStops = [...direct, ...inherited].sort((a, b) => a.pos - b.pos)
  const chars = eff.indent.chars
  if (chars) {
    if (chars.left !== undefined || chars.hanging !== undefined) out.indentLeft = eff.indent.left
    // an explicit zero (direct w:firstLine/hanging="0") cancels the style
    // indent and must survive as a value, unlike an unset first line
    if (eff.indent.firstLine !== 0 || eff.source.indentFirstLine === 'direct')
      out.indentFirstLine = eff.indent.firstLine
    else delete out.indentFirstLine
    if (chars.right !== undefined) out.indentRight = eff.indent.right
    // the save path cancels these when it rebuilds w:ind in twips
    out.charIndents = chars
    // the editor's direct-formatting mirror: only what the paragraph's own
    // w:ind declares (an indent the style chain provides must not become
    // direct formatting on a round trip)
    const own = charIndentsOf(pPr ? findChild(pPr, 'w:ind') : undefined)
    if (own) out.directCharIndents = own
  }
  out.effective = eff
  return out
}

function paraStyleDisplay(ctx: BuildContext, styleId: string | undefined) {
  return (styleId ? ctx.styles?.get(styleId) : ctx.defaultParaStyle)?.display
}

/** Cs size an rtl paragraph mark falls back to (emptyParaSizeHalfPoints) */
function paraCsSize(ctx: BuildContext, styleId: string | undefined): number {
  return paraCsFormat(paraStyleDisplay(ctx, styleId), ctx.docDefaults).sizeHalfPoints
}

/** size of the paragraph's first text run: explicit w:sz, else its character style, else
 *  the paragraph mark of an empty paragraph, else the paragraph style, else Normal */
function paraTextSizeHalfPoints(
  ctx: BuildContext,
  runs: Run[],
  pNode: XNode,
  pPr: XNode | undefined,
  styleId: string | undefined,
): number {
  const styleSize = styleId
    ? ctx.styles.get(styleId)?.display?.sizeHalfPoints
    : ctx.defaultParaStyle?.display?.sizeHalfPoints
  const first = runs.find((r) => r.text !== '')
  return (
    first?.sizeHalfPoints ??
    (first?.styleId ? ctx.styles.get(first.styleId)?.display?.sizeHalfPoints : undefined) ??
    (first ? undefined : emptyParaSizeHalfPoints(pNode, pPr, false, paraCsSize(ctx, styleId))) ??
    styleSize ??
    normalSizeHalfPoints(ctx)
  )
}

function charUnitsOf(
  ctx: BuildContext,
  runs: Run[],
  pNode: XNode,
  pPr: XNode | undefined,
  styleId: string | undefined,
  docOffset: number | undefined,
): CharUnits {
  const grid = docOffset !== undefined ? ctx.sectionAt?.(docOffset).docGrid : undefined
  const gridDelta =
    grid?.type === 'linesAndChars' && grid.charSpace ? (grid.charSpace / 4096) * 20 : 0
  const normal = normalSizeHalfPoints(ctx)
  const first = runs.find((r) => r.text !== '')
  const run = paraTextSizeHalfPoints(ctx, runs, pNode, pPr, styleId)
  return {
    run: run * 10 + (first?.charSpacingTwips ?? 0) + gridDelta,
    normal: normal * 10 + gridDelta,
  }
}

/**
 * Fold a paragraph's character-unit indents (the ones its style chain declares,
 * layered under the direct w:ind *Chars attributes) into the format's twips
 * fields. Only a *Chars attribute — an explicit zero included — replaces a
 * style's character indent; a direct twips w:firstLine / w:left leaves it in
 * force (probed: Word lays a style firstLineChars paragraph with a direct
 * w:firstLine="420" at two characters). Style character indents stay off list
 * items, like the style-indent CSS: numbering owns their indent.
 */
function withCharIndents(
  format: ParaFormat | undefined,
  ctx: BuildContext,
  pNode: XNode,
  pPr: XNode | undefined,
  styleId: string | undefined,
  runs: Run[],
  opts: { list: boolean; docOffset?: number },
): ParaFormat | undefined {
  const direct = charIndentsOf(pPr ? findChild(pPr, 'w:ind') : undefined)
  const style = opts.list
    ? undefined
    : (styleId ? ctx.styles.get(styleId) : ctx.defaultParaStyle)?.display?.indentChars
  const chars = activeCharIndents(mergeCharIndents(style, direct))
  if (!chars) return format
  return {
    ...resolveCharIndents(
      format,
      chars,
      charUnitsOf(ctx, runs, pNode, pPr, styleId, opts.docOffset),
    ),
    // the save path cancels these when it rebuilds w:ind in twips
    charIndents: chars,
    // the editor's direct-formatting mirror: only what the paragraph's own
    // w:ind declares (an indent the style chain provides must not become
    // direct formatting on a round trip)
    ...(direct ? { directCharIndents: direct } : {}),
  }
}

/**
 * Side-wrapped picture sharing its anchor paragraph's column with a floating
 * table: when the widest remaining gap is a sliver no text fits beside them,
 * so Word resumes the text below both instead of stacking the picture under
 * the table (which is where a CSS float that cannot sit beside it would land).
 */
/** column-relative X extent (EMU) of a side-wrapped anchored picture in a single-column section */
function pictureColumnGeom(
  meta: ImageMeta,
  xml: string,
  sect: SectionSettings | undefined,
): { x: number; right: number; distL: number; distR: number; colWEmu: number } | null {
  if (!sect || sect.columns > 1) return null
  if (!/^(?:square|tight|through)-/.test(meta.imageWrap ?? '')) return null
  if (!meta.imageWidthPx) return null
  const colWEmu = (sect.pageWidth - sect.marginLeft - sect.marginRight) * EMU_PER_TWIP
  const fromPage = /<wp:positionH[^>]*relativeFrom="page"/.test(xml)
  const x =
    meta.imageOffsetXEmu !== undefined
      ? meta.imageOffsetXEmu - (fromPage ? sect.marginLeft * EMU_PER_TWIP : 0)
      : alignedPictureXEmu(meta, xml, sect)
  if (x === undefined) return null
  // text keeps clear of the box a turned picture covers (Word turns the extent
  // about its centre), not of the wp:extent
  const bboxW = turnedBoxOf(
    meta.imageWidthPx,
    meta.imageHeightPx ?? meta.imageWidthPx,
    (meta.imageHeightPx && meta.imageRotDeg) || 0,
  ).w
  const inset = ((meta.imageWidthPx - bboxW) / 2) * EMU_PER_PX
  return {
    x: x + inset,
    right: x + inset + bboxW * EMU_PER_PX,
    distL: meta.imageWrapDistLeftEmu ?? 0,
    distR: meta.imageWrapDistRightEmu ?? 0,
    colWEmu,
  }
}

/** column-relative X (EMU) of a `wp:align` positioned anchor (no posOffset):
 *  left/center/right (inside/outside read as left/right) within the column,
 *  margin box or paper */
function alignedPictureXEmu(
  meta: ImageMeta,
  xml: string,
  sect: SectionSettings,
): number | undefined {
  const posH = /<wp:positionH[^>]*relativeFrom="([^"]+)"[^>]*>([\s\S]*?)<\/wp:positionH>/.exec(xml)
  const align = posH && /<wp:align>(\w+)<\/wp:align>/.exec(posH[2])?.[1]
  if (!align || !meta.imageWidthPx) return undefined
  const colWEmu = (sect.pageWidth - sect.marginLeft - sect.marginRight) * EMU_PER_TWIP
  const fromPage = posH[1] === 'page'
  const frameX = fromPage ? -sect.marginLeft * EMU_PER_TWIP : 0
  const frameW = fromPage ? sect.pageWidth * EMU_PER_TWIP : colWEmu
  const picW = meta.imageWidthPx * EMU_PER_PX
  if (align === 'center') return Math.round(frameX + (frameW - picW) / 2)
  if (align === 'right' || align === 'outside') return Math.round(frameX + frameW - picW)
  return frameX
}

/**
 * A picture anchored to a side-margin strip (relativeFrom leftMargin /
 * rightMargin) restated from the text area's left edge, the origin the
 * renderer places block pictures from; it hugs the side its strip is on.
 */
function resolveSideMarginPicture(
  meta: ImageMeta,
  xml: string,
  sect: SectionSettings | undefined,
): void {
  const anchor = drawingAnchorMeta(xml)
  const x = sideMarginXEmu(anchor, sect)
  if (x === undefined) return
  meta.imageOffsetXEmu = x
  meta.imageRelH = 'margin'
  delete meta.imagePosH
  if (meta.imageWrap) meta.imageWrap = anchorWrapOf(xml, true)
}

function pictureBesideFloatTable(
  meta: ImageMeta,
  xml: string,
  table: { leftTwips: number; rightTwips: number },
  sect: SectionSettings | undefined,
): boolean {
  const geo = pictureColumnGeom(meta, xml, sect)
  if (!geo) return false
  const colWEmu = geo.colWEmu
  const picture: [number, number] = [geo.x - geo.distL, geo.right + geo.distR]
  const tbl: [number, number] = [table.leftTwips * EMU_PER_TWIP, table.rightTwips * EMU_PER_TWIP]
  const spans = [tbl, picture].sort((a, b) => a[0] - b[0])
  let gap = 0
  let cursor = 0
  for (const [a, b] of spans) {
    gap = Math.max(gap, a - cursor)
    cursor = Math.max(cursor, b)
  }
  return Math.max(gap, colWEmu - cursor) < MIN_WRAP_SLIVER_EMU
}

/** picture reaching past a column edge with no text room left beside it (cover
 *  art pinned to the paper): a CSS float would cap it at the column, so it takes
 *  the band route and keeps its extent */
function pictureOverhangsColumn(
  meta: ImageMeta,
  xml: string,
  sect: SectionSettings | undefined,
): boolean {
  const geo = pictureColumnGeom(meta, xml, sect)
  if (!geo || (geo.x >= 0 && geo.right <= geo.colWEmu)) return false
  return Math.max(geo.x - geo.distL, geo.colWEmu - geo.right - geo.distR) < MIN_WRAP_SLIVER_EMU
}

/** stroke of a VML horizontal rule (<v:rect o:hr="t"> opening tag) */
function vmlHrRule(hrRect: string): NonNullable<NonNullable<Run['image']>['rule']> {
  const fill = /fillcolor="#?([0-9A-Fa-f]{6})"/.exec(hrRect)?.[1]
  const hPt = parseFloat(/height:([\d.]+)pt/.exec(hrRect)?.[1] ?? '')
  // width:0 means "fill the available width"
  const wPt = parseFloat(/width:([\d.]+)pt/.exec(hrRect)?.[1] ?? '')
  const align = /o:hralign="(center|right)"/.exec(hrRect)?.[1] as 'center' | 'right' | undefined
  return {
    ...(fill ? { colorHex: fill.toUpperCase() } : {}),
    ...(hPt > 0 ? { thicknessPx: Math.max(1, Math.round((hPt / 72) * 96)) } : {}),
    ...(wPt > 0 ? { widthPx: Math.round((wPt / 72) * 96) } : {}),
    ...(wPt > 0 && align ? { align } : {}),
  }
}

// Math fragment source for a paragraph: the run walk never enters mc:Fallback
// or w:txbxContent, so their m:oMath copies are dropped to keep fragment indexes
// aligned with the visited nodes.
function mathSourceXmlOf(xml: string): string {
  return stripTextboxes(
    xml.includes('<mc:Fallback')
      ? xml.replace(/<mc:Fallback[^>]*>[\s\S]*?<\/mc:Fallback>/g, '')
      : xml,
  )
}

function textParagraphNode(xml: string): XNode | undefined | null {
  try {
    return (xmlParser.parse(xml) as XNode[]).find((n) => nameOf(n) === 'w:p')
  } catch {
    return null
  }
}

function paragraphMathFragments(xml: string, numbered: boolean): string[] {
  if (!numbered) return ommlFragmentsOf(xml)
  if (!xml.includes('<m:oMath')) return []
  // The numbered-field grammar accepts math only as direct paragraph children.
  // Keep each display group, including its shared alignment and all its zones.
  const inner = xml.slice(xml.indexOf('>') + 1, xml.lastIndexOf('</w:p>'))
  return splitXmlChildren(inner)
    .filter(({ name }) => name === 'm:oMath' || name === 'm:oMathPara')
    .map(({ xml }) => xml)
}

function buildTextParagraph(
  base: Pick<Block, 'id' | 'docxIndex' | 'originalXml'>,
  xml: string,
  ctx: BuildContext,
  withImages = false,
  docOffset?: number,
  zoteroField?: ZoteroFieldParagraph,
  prepared?: { node: XNode; fields: ReadonlyMap<XNode, Run | null> },
): Block {
  const pNode = prepared?.node ?? textParagraphNode(xml)
  if (!pNode) {
    const label = pNode === null ? 'Paragraph' : 'Unknown paragraph'
    return { ...base, type: 'passthrough', label, previewText: previewText(xml) }
  }

  const pPr = findChild(pNode, 'w:pPr')
  const styleId = pPr ? attrsOf(findChild(pPr, 'w:pStyle') ?? {})['w:val'] : undefined
  const rctx = resolverOf(ctx)
  const eff0 = resolveParagraphProps(pPr, rctx)
  // a hidden paragraph still consumes its list number (Word: zero height, no
  // marker, counter advances), so the numbering reference rides along
  const hiddenParagraph = (): Block => {
    const list = listRefOf(ctx, pPr, styleId)
    return {
      ...base,
      type: 'passthrough',
      label: 'Hidden paragraph',
      invisibleMarker: true,
      ...(list ? { strayList: list } : {}),
    }
  }
  // Whole paragraph hidden: a style-chain w:vanish on the mark (z-TopofForm /
  // z-BottomofForm HTML form markers, a vanish-carrying default style) hides
  // the runs with it; a direct mark w:vanish only collapses an empty paragraph
  // (label/card templates end on one) or a paragraph whose every run is
  // hidden too - Word gives none of them any height, and a normal line there
  // can push a phantom trailing page.
  if (
    eff0.hidden &&
    staysVanished(xml) &&
    (eff0.mark.source.vanish !== 'direct' ||
      (plainText(xml).trim() === '' && !hasLayoutRunContent(pNode)) ||
      allRunsVanished(pNode))
  ) {
    return hiddenParagraph()
  }
  const listRef = listRefOf(ctx, pPr, styleId)
  const direct = resolvedParaFormat(eff0, pPr, ctx.themeColors)
  let format = direct
  const rawPPr = rawPPrOf(xml)
  const mathXml = mathSourceXmlOf(xml)
  const runs = extractRuns(
    pNode,
    ctx,
    paragraphMathFragments(mathXml, !!prepared?.fields),
    rubyFragmentsOf(mathXml),
    withImages,
    zoteroField,
    { eff: eff0, rctx },
    prepared?.fields,
  )
  shadowParaFormat(ctx, 'body', pPr, styleBidiOf(ctx, styleId, listRef), direct, runs)
  const spaceOnly = runs.length > 0 && spaceOnlyRuns(runs) && !hasLayoutRunContent(pNode)
  // a paragraph holding only page/column breaks lays its break line like an
  // empty one: by the mark's face and size, else the break run's
  const breakOnly =
    runs.length > 0 &&
    breakOnlyRuns(runs) &&
    !hasLayoutRunContent(pNode, LAYOUT_RUN_CONTENT_BESIDES_BREAKS)
  if (runs.length === 0 || spaceOnly || breakOnly) {
    // the mark sizes the line; a run-less line without a sized mark still takes
    // the dropped empty / break run's w:sz (Word sizes 1pt spacer lines by it)
    const emptySz =
      markSizeOf(eff0, pPr) ??
      (spaceOnly
        ? undefined
        : emptyParaSizeHalfPoints(pNode, undefined, false, paraCsSize(ctx, styleId)))
    if (emptySz) format = { ...(format ?? {}), emptyRunSizeHalfPoints: emptySz }
    const emptyFont = emptyParaMarkFont(pNode, pPr, ctx.themeFonts, spaceOnly)
    if (emptyFont) format = { ...(format ?? {}), emptyRunFontFamily: emptyFont }
  }

  // w:ptab absolute-position tabs (TOC dot leaders to the right margin): the run
  // text carries them as '\t'; surface each as a display-only margin-relative
  // stop so the renderer can align at the column center/edge and draw the leader
  const ptabStops = ptabDisplayStops(pNode)
  if (ptabStops.length > 0) {
    const stops = format?.tabStops ? [...format.tabStops] : []
    for (const st of ptabStops) {
      if (!stops.some((s) => s.rel === 'margin' && s.pos === st.pos)) stops.push(st)
    }
    format = { ...(format ?? {}), tabStops: stops }
  }

  // allowOverlap="0" colliding with a sibling anchor (tdf#134114): Word displaces
  // the object out of the other's box instead of stacking the wrapped floats
  // vertically; approximate with a front overlay at the collider's bottom (it may
  // hang into the margin, like Word). Horizontal overlap is presumed — the align
  // gallery drops the X, so only the declared vertical ranges are compared.
  {
    const wrapped = runs.filter(
      (r) => r.image?.wrap && r.image.wrap !== 'front' && r.image.wrap !== 'behind',
    )
    if (wrapped.length > 1) {
      for (const r of wrapped) {
        const img = r.image!
        if (!img.noOverlap) continue
        const top = (img.offsetYEmu ?? 0) / EMU_PER_PX
        const hit = wrapped.find((o) => {
          if (o === r || o.image!.noOverlap) return false
          const oTop = (o.image!.offsetYEmu ?? 0) / EMU_PER_PX
          return top < oTop + (o.image!.heightPx ?? 0) && oTop < top + (img.heightPx ?? 0)
        })
        if (!hit) continue
        img.wrap = 'front'
        img.offsetXEmu = 0
        // the collider float renders at its line top (run floats ignore posOffset)
        img.offsetYEmu = Math.round(((hit.image!.heightPx ?? 0) + 2) * EMU_PER_PX)
      }
    }
  }
  const { bookmarks, hiddenBookmarks } = bookmarkNamesOf(stripTextboxes(xml), runs)
  const { commentStarts, commentEnds } = crossParaCommentMarkers(
    stripTextboxes(xml),
    new Set(runs.flatMap((run) => run.commentIds ?? [])),
  )

  // --- move revision detection ---
  // A paragraph with moveFrom/moveTo at run level gets a block-level marker
  // for visual styling (strikethrough+red bg for moveFrom, green bg for moveTo).
  let moveRevision: 'from' | 'to' | undefined
  if (/<w:moveFrom[\s/>]/.test(xml)) moveRevision = 'from'
  else if (/<w:moveTo[\s/>]/.test(xml)) moveRevision = 'to'

  const pPrChangeInfo = pPrChangeInfoOf(pPr, ctx)

  // --- deleted / inserted paragraph mark (w:pPr/w:rPr/w:del, w:pPr/w:rPr/w:ins) ---
  const paraMarkRevision = (tag: string): Block['paraMarkDel'] => {
    const pRPr = pPr ? findChild(pPr, 'w:rPr') : undefined
    const el = pRPr ? findChild(pRPr, tag) : undefined
    if (!el) return undefined
    const a = attrsOf(el)
    const info: NonNullable<Block['paraMarkDel']> = { author: a['w:author'] ?? '' }
    if (a['w:date']) info.date = a['w:date']
    if (a['w16du:dateUtc']) info.dateUtc = a['w16du:dateUtc']
    if (a['w:id']) info.id = a['w:id']
    return info
  }
  const paraMarkDel = paraMarkRevision('w:del') ?? paraMarkRevision('w:moveFrom')
  const paraMarkIns = paraMarkRevision('w:ins') ?? paraMarkRevision('w:moveTo')
  const paraMarkRPrChange = paraMarkRevision('w:rPrChange')
  const propChangeIn = (holder: string, tag: string): PropChangeInfo | undefined => {
    const el = pPr ? findChild(findChild(pPr, holder) ?? {}, tag) : undefined
    if (!el) return undefined
    const a = attrsOf(el)
    return {
      author: a['w:author'] ?? '',
      ...(a['w:date'] ? { date: a['w:date'] } : {}),
      ...(a['w16du:dateUtc'] ? { dateUtc: a['w16du:dateUtc'] } : {}),
      ...(a['w:id'] ? { id: a['w:id'] } : {}),
    }
  }
  const numberingChange = propChangeIn('w:numPr', 'w:numberingChange')
  const sectPrChange = propChangeIn('w:sectPr', 'w:sectPrChange')

  // character-unit indents scale with the first text run, so the full
  // resolution waits for the runs
  const eff = eff0.indent.chars
    ? resolveParagraphProps(pPr, rctx, {
        charUnits: charUnitsOf(ctx, runs, pNode, pPr, styleId, docOffset),
      })
    : eff0
  format = foldEffectiveFormat(format, pPr, eff)
  const markSz = listRef ? markSizeOf(eff, pPr) : undefined
  if (markSz) format.markSizeHalfPoints = markSz
  if (listRef) Object.assign(format, markPaintOf(eff, pPr))
  /** extra revision fields shared across all return paths */
  const revExtras = {
    ...(moveRevision ? { moveRevision } : {}),
    ...(pPrChangeInfo ? { pPrChangeInfo } : {}),
    ...(paraMarkDel ? { paraMarkDel } : {}),
    ...(paraMarkIns ? { paraMarkIns } : {}),
    ...(paraMarkRPrChange ? { paraMarkRPrChange } : {}),
    ...(numberingChange ? { numberingChange } : {}),
    ...(sectPrChange ? { sectPrChange } : {}),
  }
  if (listRef) {
    const kind = listKindOf(ctx, listRef.numId, listRef.ilvl)
    return {
      ...base,
      type: 'listItem',
      styleId,
      list: { kind, numId: listRef.numId, ilvl: listRef.ilvl },
      format,
      rawPPr,
      bookmarks,
      hiddenBookmarks,
      commentStarts,
      commentEnds,
      runs,
      ...revExtras,
    }
  }

  // heading?
  const headingLevel = headingLevelOf(pPr, styleId, ctx)
  if (headingLevel) {
    return {
      ...base,
      type: 'heading',
      level: headingLevel,
      ...(outlineOnlyHeading(pPr, styleId, ctx) ? { outlineOnly: true } : {}),
      styleId,
      format,
      rawPPr,
      bookmarks,
      hiddenBookmarks,
      commentStarts,
      commentEnds,
      runs,
      ...revExtras,
    }
  }

  return {
    ...base,
    type: 'paragraph',
    styleId,
    format,
    rawPPr,
    bookmarks,
    hiddenBookmarks,
    commentStarts,
    commentEnds,
    runs,
    ...revExtras,
  }
}

/**
 * Text runs the anchor paragraph carries alongside content textboxes
 * (heading text sharing its paragraph with an anchored sidebar). Display-only:
 * the block still saves byte-identical.
 */
function strayParaRuns(
  paragraphXml: string,
  ctx: BuildContext,
  withImages = false,
): {
  runs: Run[]
  styleId?: string
  indent?: StrayIndent
  align?: ParaAlign
  bidi?: true
  list?: { numId: string; ilvl: number }
} | null {
  try {
    let strayXml = stripTextboxes(paragraphXml)
    // inline run images only — anchored drawings already render as boxes
    if (withImages) {
      for (const frag of topLevelDrawings(strayXml)) {
        if (frag.includes('<wp:anchor')) strayXml = strayXml.replace(frag, '')
      }
    }
    const parsed = xmlParser.parse(strayXml) as XNode[]
    const pNode = parsed.find((n) => nameOf(n) === 'w:p')
    if (!pNode) return null
    const runs = extractRuns(pNode, ctx, [], [], withImages).filter((r) => r.text !== '' || r.image)
    if (runs.length === 0) return null
    const pPr = findChild(pNode, 'w:pPr')
    const styleId = pPr ? attrsOf(findChild(pPr, 'w:pStyle') ?? {})['w:val'] : undefined
    // the anchor paragraph's own w:ind shapes the stray line (a wrap column
    // carved out with a large right indent must not run under the box); an
    // explicit zero cancels the style's indent like any direct value
    const eff = resolveParagraphProps(pPr, resolverOf(ctx))
    const g = directParaGeometry(eff)
    const indent: StrayIndent | undefined =
      g.indentLeftTwips !== undefined ||
      g.indentRightTwips !== undefined ||
      g.indentFirstLineTwips !== undefined
        ? {
            ...(g.indentLeftTwips !== undefined ? { leftTwips: g.indentLeftTwips } : {}),
            ...(g.indentRightTwips !== undefined ? { rightTwips: g.indentRightTwips } : {}),
            ...(g.indentFirstLineTwips !== undefined
              ? { firstLineTwips: g.indentFirstLineTwips }
              : {}),
          }
        : undefined
    const align = eff.align
    const list = listRefOf(ctx, pPr, styleId)
    return {
      runs,
      ...(styleId ? { styleId } : {}),
      ...(indent ? { indent } : {}),
      ...(align ? { align } : {}),
      ...(eff.bidi ? { bidi: true as const } : {}),
      ...(list ? { list } : {}),
    }
  } catch {
    return null
  }
}

/** the text color every paragraph inherits: the default paragraph style's, else rPrDefault's */
function declaredDefaultColor(ctx: BuildContext): string | undefined {
  const color = ctx.defaultParaStyle?.display?.color ?? ctx.docDefaults?.color
  return color && color !== 'auto' ? color : undefined
}

/** paragraphs (and tables, one display line per row) of a w:txbxContent node */
/** @param docOffset host paragraph's document.xml offset (section grid for character indents) */
function txbxContentParas(
  content: XNode,
  ctx: BuildContext,
  docOffset?: number,
): TextboxParaDisplay[] {
  const out: TextboxParaDisplay[] = []
  const listItems: TxbxListItem[] = []
  collectTxbxParas(content, ctx, docOffset, out, listItems)
  if (listItems.length === 0) return out
  // counters run per textbox: its sub-editor renders the markers, so the
  // document-wide sequence of the main editor is out of reach
  const infos = computeListMarkerInfos(
    listItems.map((item) => item.ref),
    ctx.numbering,
  )
  listItems.forEach(({ para, ref, textSizeHalf }, i) => {
    const info = infos[i]
    if (!info) return
    const level = ctx.numbering.get(ref.numId ?? '')?.levels[Math.max(0, ref.ilvl)]
    para.listMarker = {
      text: info.text,
      // identity + kind ride along so an edit inside the sub-editor can keep,
      // clear or re-point the paragraph's w:numPr on save
      ...(ref.numId != null ? { numId: ref.numId } : {}),
      ilvl: Math.max(0, ref.ilvl),
      ...(level
        ? { kind: level.numFmt === 'bullet' ? ('bullet' as const) : ('ordered' as const) }
        : {}),
      ...(info.symbolFont ? { symbol: true } : {}),
      ...(info.picBulletSrc ? { picBulletSrc: info.picBulletSrc } : {}),
      ...(level?.indentLeft !== undefined ? { indentLeft: level.indentLeft } : {}),
      ...(level?.indentRight !== undefined ? { indentRight: level.indentRight } : {}),
      ...(level?.hanging ? { hanging: level.hanging } : {}),
      ...(level?.firstLine ? { firstLine: level.firstLine } : {}),
      ...(level?.szHalfPoints ? { szHalfPoints: level.szHalfPoints } : {}),
      ...(level?.szHalfPoints && level.szHalfPoints > textSizeHalf ? { oversized: true } : {}),
      ...(level?.suff && level.suff !== 'tab' ? { suff: level.suff } : {}),
    }
  })
  return out
}

interface TxbxListItem {
  para: TextboxParaDisplay
  ref: ListItemRef
  textSizeHalf: number
}

function collectTxbxParas(
  content: XNode,
  ctx: BuildContext,
  docOffset: number | undefined,
  out: TextboxParaDisplay[],
  listItems: TxbxListItem[],
): void {
  for (const child of childrenOf(content)) {
    const name = nameOf(child)
    if (name === 'w:p') {
      // withImages: inline drawings in textbox paragraphs (form checkboxes)
      // must become run images or they are dropped — and lost on first edit
      const para: TextboxParaDisplay = { runs: extractRuns(child, ctx, [], [], true) }
      const pPr = findChild(child, 'w:pPr')
      const styleId = pPr ? attrsOf(findChild(pPr, 'w:pStyle') ?? {})['w:val'] : undefined
      const listRef = listRefOf(ctx, pPr, styleId)
      const levelBidi = listRef
        ? ctx.numbering.get(listRef.numId)?.levels[listRef.ilvl]?.bidi
        : undefined
      // pPr-less paragraphs too: the Normal style's character indents apply to them
      // in a textbox just as in the body
      Object.assign(
        para,
        withCharIndents(
          pPr
            ? extractParaFormat(
                pPr,
                ctx.themeColors,
                levelBidi ??
                  (styleId ? ctx.styles.get(styleId)?.display?.bidi : undefined) ??
                  ctx.docDefaults?.bidi,
              )
            : undefined,
          ctx,
          child,
          pPr,
          styleId,
          para.runs,
          {
            list: !!listRef,
            docOffset,
          },
        ),
      )
      if (styleId) para.styleId = styleId
      // tracked paragraph-property change: the record summary rides the display
      // model so the review list can show it, and the old formatting (modeled
      // subset) is what a reject restores in the editor — the save-side revert
      // swaps the whole pPr from the record in the original bytes (genoffice#2892)
      const pPrChange = pPr ? findChild(pPr, 'w:pPrChange') : undefined
      if (pPrChange) {
        const attrs = attrsOf(pPrChange)
        para.pPrChangeInfo = {
          ...(attrs['w:id'] ? { id: attrs['w:id'] } : {}),
          ...(attrs['w:author'] ? { author: attrs['w:author'] } : {}),
          ...(attrs['w:date'] ? { date: attrs['w:date'] } : {}),
        }
        const oldPpr = findChild(pPrChange, 'w:pPr')
        if (oldPpr)
          // an old pPr with no modeled keys still counts ({}): Word writes an
          // empty <w:pPr/> for "no direct formatting before the change", and a
          // reject must restore that state, not fall back to accept (genoffice#2892)
          para.pPrChangeOld =
            extractParaFormat(
              oldPpr,
              ctx.themeColors,
              levelBidi ??
                (styleId ? ctx.styles.get(styleId)?.display?.bidi : undefined) ??
                ctx.docDefaults?.bidi,
            ) ?? {}
      }
      if (spaceOnlyRuns(para.runs) && !hasLayoutRunContent(child)) {
        const markSz = emptyParaSizeHalfPoints(child, pPr, true)
        if (markSz) para.emptyRunSizeHalfPoints = markSz
      }
      if (listRef) {
        listItems.push({
          para,
          ref: listRef,
          textSizeHalf: paraTextSizeHalfPoints(ctx, para.runs, child, pPr, styleId),
        })
      }
      out.push(para)
    } else if (name === 'w:tbl') {
      out.push(...txbxTableParas(child, ctx))
    } else if (name === 'w:sdt') {
      const inner = findChild(child, 'w:sdtContent')
      if (inner) collectTxbxParas(inner, ctx, docOffset, out, listItems)
    }
  }
}

/**
 * Table inside a textbox: the same layout-table rows as a header/footer
 * table (cell columns from tblGrid / tcW, per-cell borders, margins, shading),
 * one display paragraph per row. Nested tables flatten into their host cell.
 */
function txbxTableParas(tbl: XNode, ctx: BuildContext): TextboxParaDisplay[] {
  return hfTableRowParagraphs(tbl, ctx, ctx.compatibilityMode ?? 0).map((p) => ({
    runs: [],
    cells: p.cells,
    row: p.row,
  }))
}

/** a paragraph the box shows: text runs or a table row */
function txbxParaVisible(p: TextboxParaDisplay): boolean {
  return p.runs.length > 0 || (p.cells?.length ?? 0) > 0
}

/** the XML without its floating v:group elements, nested groups included */
function stripFloatingVmlGroups(xml: string): string {
  const tag = /<v:group\b[^>]*>|<\/v:group>/g
  let out = ''
  let kept = 0
  let depth = 0
  let cut = -1
  for (let m = tag.exec(xml); m; m = tag.exec(xml)) {
    const open = m[0][1] !== '/'
    if (cut < 0) {
      if (open && /\bstyle="[^"]*position:\s*absolute/.test(m[0]) && !m[0].endsWith('/>')) {
        cut = m.index
        depth = 1
      }
      continue
    }
    if (open) {
      if (!m[0].endsWith('/>')) depth++
    } else if (--depth === 0) {
      out += xml.slice(kept, cut)
      kept = m.index + m[0].length
      cut = -1
    }
  }
  return out + xml.slice(kept)
}

/** a textless top-level v:shape/rect/roundrect/oval/line placed with position:absolute */
function hasFloatingVmlGeometry(xml: string): boolean {
  if (VML_PICT_RID_RE.test(xml) || xml.includes('<w:txbxContent')) return false
  if (/<v:(?:shape|rect|roundrect|oval)\b[^>]*\bstyle="[^"]*position:\s*absolute/.test(xml))
    return true
  return (
    /<v:line\b[^>]*\bstyle="[^"]*position:\s*absolute/.test(xml) && vmlFloatingRule(xml) === null
  )
}

/**
 * Every w:pict of the paragraph either draws nothing (no shape instance) or
 * is an inline shape the SVG path can render: the paragraph stays a text
 * paragraph and buildRun turns the shapes into run images.
 */
function vmlPictsInlineOnly(
  xml: string,
  shapeTypes: ReadonlyMap<string, Record<string, string>> | undefined,
): boolean {
  const picts = xml.match(/<w:pict[\s>][\s\S]*?<\/w:pict>|<w:pict\s*\/>/g) ?? []
  if (picts.length === 0 || VML_PICT_RID_RE.test(xml)) return false
  return picts.every((pict) => {
    const body = pict.replace(/<v:shapetype\b[\s\S]*?<\/v:shapetype>|<v:shapetype\b[^>]*\/>/g, '')
    if (!/<v:\w+/.test(body)) return true
    return !/position:\s*absolute/.test(pict) && vmlShapeSvg(pict, shapeTypes) !== null
  })
}

/**
 * Display-only line for text a paragraph carries alongside its VML shapes
 * (canvas + trailing hyperlinks): the shape XML is stripped and the remaining
 * runs rendered as a boxless read-only paragraph, so the text stays visible.
 */
function paragraphStrayBox(pXml: string, ctx: BuildContext): TextboxDisplay | null {
  const stripped = stripTextboxes(pXml).replace(/<w:pict>[\s\S]*?<\/w:pict>/g, '')
  let parsed: XNode[]
  try {
    parsed = xmlParser.parse(stripped) as XNode[]
  } catch {
    return null
  }
  const pNodes: XNode[] = []
  collectNodes(parsed, 'w:p', pNodes)
  if (pNodes.length === 0) return null
  const para: TextboxParaDisplay = { runs: extractRuns(pNodes[0], ctx) }
  const pPr = findChild(pNodes[0], 'w:pPr')
  if (pPr) Object.assign(para, extractParaFormat(pPr, ctx.themeColors))
  if (!para.runs.some((r) => r.text.trim() !== '')) return null
  return {
    paras: [para],
    readOnly: true,
    insetTopPx: 0,
    insetRightPx: 0,
    insetBottomPx: 0,
    insetLeftPx: 0,
  }
}

const vmlFlagOff = (value: string | undefined): boolean =>
  value === 'f' || value === 'false' || value === '0'

function vmlStrokeChildOff(shape: XNode): boolean {
  const stroke = findChild(shape, 'v:stroke')
  return stroke !== undefined && vmlFlagOff(attrsOf(stroke)['on'])
}

/** v:shape strokeweight ("0.75pt", "2px", bare = pt) → CSS px */
function vmlStrokeWeightPx(value: string | undefined): number | undefined {
  const m = /^\s*([\d.]+)\s*(pt|px)?\s*$/.exec(value ?? '')
  if (!m) return undefined
  const n = parseFloat(m[1]!)
  if (!Number.isFinite(n) || n <= 0) return undefined
  return Math.round((m[2] === 'px' ? n : (n / 72) * 96) * 100) / 100
}

/**
 * Word-specific VML placement of a top-level absolute shape:
 * mso-position-horizontal keywords resolve against the column, margin or page
 * box (default relative "text" = column), and page/margin-relative numeric
 * offsets become absolute page positions like the DrawingML posOffset path.
 */
function applyVmlMsoPosition(box: TextboxDisplay, style: string, sect: SectionSettings): void {
  const posH = /mso-position-horizontal:(\w+)/.exec(style)?.[1]
  const relH = /mso-position-horizontal-relative:(\w+)/.exec(style)?.[1] ?? 'text'
  const relV = /mso-position-vertical-relative:(\w+)/.exec(style)?.[1] ?? 'text'
  const marL = sect.marginLeft * EMU_PER_TWIP
  const colW = (sect.pageWidth - sect.marginLeft - sect.marginRight) * EMU_PER_TWIP
  const fromPage = relH === 'page'
  if (fromPage || relH === 'margin' || sect.columns <= 1) {
    const originX = fromPage ? -marL : 0
    const spanW = fromPage ? sect.pageWidth * EMU_PER_TWIP : colW
    const wEmu = box.widthPx !== undefined ? box.widthPx * EMU_PER_PX : undefined
    if (posH === 'left' || posH === 'inside') box.offsetXEmu = Math.round(originX)
    else if ((posH === 'right' || posH === 'outside') && wEmu !== undefined)
      box.offsetXEmu = Math.round(originX + spanW - wEmu)
    else if (posH === 'center' && wEmu !== undefined)
      box.offsetXEmu = Math.round(originX + (spanW - wEmu) / 2)
    else if (fromPage) box.offsetXEmu = Math.round((box.offsetXEmu ?? 0) + originX)
    // absolute on the page: a column-translated anchor must not drag the box along
    if (fromPage || relH === 'margin') box.pageRelX = true
  }
  const posV = /mso-position-vertical:(\w+)/.exec(style)?.[1]
  const numericV = posV === undefined || posV === 'absolute'
  if ((relV === 'page' || relV === 'margin') && numericV) {
    if (relV === 'page') {
      box.offsetYEmu = Math.round((box.offsetYEmu ?? 0) - sect.marginTop * EMU_PER_TWIP)
    }
    box.pageRelV = true
    box.pageRelVFrom = relV
  }
}

function extractTextboxes(
  xml: string,
  ctx: BuildContext,
  opts?: ExtractTextboxOpts,
): TextboxDisplay[] {
  // wrapSquare gate keeps converter-emitted decorative rules on the thin-rule path
  const hasLineShapes = xml.includes('<wp:wrapSquare') && LINE_PRSTS_RE.test(xml)
  const hasCanvasText = xml.includes('<a:txSp')
  const hasVmlWordArt = VML_WORDART_RE.test(xml)
  if (
    !xml.includes('<w:txbxContent') &&
    !hasLineShapes &&
    !hasCanvasText &&
    !hasVmlWordArt &&
    !(opts?.shapes || opts?.pictures)
  ) {
    return []
  }

  const frags = topLevelDrawings(xml)
  // a paragraph anchoring several drawings never stacks them: every anchored
  // shape floats at its own offset (single wrapSquare boxes keep the flow
  // placement the editor has always used)
  const multiDrawing = frags.length > 1

  const out: TextboxDisplay[] = []
  // every w:txbxContent consumes one save-path ordinal (box emitted or not),
  // mirroring how patchTextboxParas counts the non-fallback segments
  let txbxOrdinal = 0

  /** one wps:wsp (already parsed) → display box; null when it renders nothing */
  const buildWpsBox = (
    shape: XNode,
    groupFill?: string,
    nested?: boolean,
    ctm?: GroupCtm | null,
    loneShape?: boolean,
  ): TextboxDisplay | null => {
    // a grouped shape's xfrm lives in the group's child space (chOff/chExt):
    // sizes are measured in drawing EMU, before any rounding to px
    const grouped = !!ctm
    const scaleX = ctm?.sx ?? 1
    const scaleY = ctm?.sy ?? 1
    const contents: XNode[] = []
    collectNodes(childrenOf(shape), 'w:txbxContent', contents)
    // only top-level contents of a top-level shape consume a save-path
    // ordinal: xmlSegments never descends into a segment, so neither a
    // textbox nested inside another nor a shape living inside some other
    // box's w:txbxContent may advance the counter
    const topContents: XNode[] = []
    collectTopNodes(childrenOf(shape), 'w:txbxContent', topContents)
    const ordinal = txbxOrdinal
    if (!nested) txbxOrdinal += topContents.length
    // external textbox part (wps:txbx r:txbx, word/txbx*.xml): its root
    // w14:txbx carries the w:p list directly. Display-only — it stays out of
    // topContents, so the box takes no save ordinal and turns readOnly below.
    if (contents.length === 0) {
      const extRid = attrsOf(findChild(shape, 'wps:txbx') ?? {})['r:txbx']
      const extXml = extRid ? ctx.externalTxbxByRid?.get(extRid) : undefined
      if (extXml) {
        try {
          const nodes = xmlParser.parse(extXml) as XNode[]
          const root = nodes.find((n) => nameOf(n)?.endsWith(':txbx'))
          if (root) contents.push(root)
        } catch {
          /* unreadable part: fall through to the textless-shape path */
        }
      }
    }
    const spPr = findChild(shape, 'wps:spPr')
    const prstOf = spPr ? attrsOf(findChild(spPr, 'a:prstGeom') ?? {})['prst'] : undefined
    const custGeomNode = spPr ? findChild(spPr, 'a:custGeom') : undefined
    if (contents.length === 0) {
      if (prstOf && LINE_PRSTS.has(prstOf)) {
        if (hasLineShapes) return lineBoxOf(shape, ctx.themeColors, ctm, ctx.themeLineWidths)
        if (!opts?.shapes) return null
        // anchored gallery connector: a real vertical extent, flips, or arrow
        // ends mark a drawn connector; plain near-flat lines stay on the
        // decorative thin-rule path
        const xfrm = findChild(spPr ?? {}, 'a:xfrm')
        const cy = parseInt(attrsOf(findChild(xfrm ?? {}, 'a:ext') ?? {})['cy'] ?? '', 10)
        const xa = attrsOf(xfrm ?? {})
        const flipped = ['flipH', 'flipV'].some((k) => xa[k] === '1' || xa[k] === 'true')
        const ln = findChild(spPr ?? {}, 'a:ln')
        const arrowed = ['a:headEnd', 'a:tailEnd'].some((name) => {
          const type = attrsOf(findChild(ln ?? {}, name) ?? {})['type']
          return !!type && type !== 'none'
        })
        return (Number.isFinite(cy) && cy * scaleY > 130000) || flipped || arrowed
          ? lineBoxOf(shape, ctx.themeColors, ctm, ctx.themeLineWidths)
          : null
      }
      if (hasLineShapes && !opts?.shapes) return null
      if (!opts?.shapes || (!prstOf && !custGeomNode)) return null
      if (prstOf === 'rect') {
        // near-flat rects stay on the decorative thin-rule path; a real
        // rectangle (pattern/solid-filled swatch, tdf dml-shape-fillpattern)
        // renders like any other textless preset shape
        const xfrm = findChild(spPr ?? {}, 'a:xfrm')
        const cy = parseInt(attrsOf(findChild(xfrm ?? {}, 'a:ext') ?? {})['cy'] ?? '', 10)
        // a filled strip sharing its paragraph (or group) with other drawings
        // is drawn geometry — Word masks part of a sibling picture with it —
        // and nothing else would paint it (the decorative-rule path only
        // takes a lone drawing paragraph)
        const filledSibling = (grouped || multiDrawing) && !!findChild(spPr ?? {}, 'a:solidFill')
        if (!filledSibling && (!Number.isFinite(cy) || cy * scaleY <= 130000)) return null
      }
    }
    const box: TextboxDisplay = { paras: [] }
    if (!nested && topContents.length > 0) box.txbxIndex = ordinal
    if (nested) box.readOnly = true
    const shapeId = attrsOf(findChild(shape, 'wps:cNvPr') ?? {})['id']
    if (!nested && shapeId) box.shapeId = shapeId
    if (spPr) {
      if (!findChild(spPr, 'a:noFill')) {
        // a:pattFill approximates to its foreground color (same tradeoff as gradFill)
        const pattFill = findChild(spPr, 'a:pattFill')
        const fill =
          colorNodeHex(findChild(spPr, 'a:solidFill'), ctx.themeColors) ??
          gradFillApproxHex(spPr, ctx.themeColors) ??
          (pattFill ? colorNodeHex(findChild(pattFill, 'a:fgClr'), ctx.themeColors) : undefined) ??
          // a:grpFill inherits the enclosing wpg group's fill
          (findChild(spPr, 'a:grpFill') ? groupFill : undefined)
        if (fill) box.fill = fill
        const gradient = shapeGradientOf(spPr, ctx.themeColors)
        if (gradient) box.fillGradient = gradient
        const alpha = solidFillAlpha(findChild(spPr, 'a:solidFill'))
        if (fill && alpha !== undefined) box.fillAlpha = alpha
        const blipFill = findChild(spPr, 'a:blipFill')
        if (blipFill) {
          const rId = attrsOf(findChild(blipFill, 'a:blip') ?? {})['r:embed']
          const dataUrl = rId ? ctx.mediaByRid?.get(rId) : undefined
          if (dataUrl) {
            box.fillImageDataUrl = dataUrl
            if (findChild(blipFill, 'a:tile')) box.fillTile = true
          }
        }
      }
      const ln = findChild(spPr, 'a:ln')
      if (ln && !findChild(ln, 'a:noFill')) {
        const border = colorNodeHex(findChild(ln, 'a:solidFill'), ctx.themeColors)
        if (border) box.borderColor = border
        const w = parseInt(attrsOf(ln)['w'] ?? '', 10)
        if (Number.isFinite(w) && w > 0) {
          box.borderWidthPx = Math.round((w / EMU_PER_PX) * 100) / 100
        }
        const dash = attrsOf(findChild(ln, 'a:prstDash') ?? {})['val']
        if (dash && dash !== 'solid') {
          box.borderDash = /dot/i.test(dash) ? 'dotted' : 'dashed'
          box.borderDashStyle = dash
        }
      }
      // shape-style references (wps:style): theme fill/line for shapes whose
      // spPr declares no explicit color (Word gallery shapes)
      const styleNode = findChild(shape, 'wps:style')
      if (styleNode) {
        if (!box.fill && !box.fillImageDataUrl && !findChild(spPr, 'a:noFill')) {
          const ref = findChild(styleNode, 'a:fillRef')
          if (parseInt(attrsOf(ref ?? {})['idx'] ?? '0', 10) > 0) {
            const fill = colorNodeHex(ref, ctx.themeColors)
            if (fill) box.fill = fill
          }
        }
        if (!box.borderColor && !(ln && findChild(ln, 'a:noFill'))) {
          const ref = findChild(styleNode, 'a:lnRef')
          if (parseInt(attrsOf(ref ?? {})['idx'] ?? '0', 10) > 0) {
            const border = colorNodeHex(ref, ctx.themeColors)
            if (border) box.borderColor = border
          }
        }
        // an outline without a width of its own keeps the theme line style's
        if (box.borderColor && box.borderWidthPx === undefined) {
          const themed = lnRefWidthPx(shape, ctx.themeLineWidths)
          if (themed) box.borderWidthPx = themed
        }
        // a:fontRef is where a gallery shape's text color comes from — the default
        // blue shape references lt1, which is why Word and PowerPoint show white text
        // on it without writing a color on any run. Runs with their own w:color win.
        const fontColor = colorNodeHex(findChild(styleNode, 'a:fontRef'), ctx.themeColors)
        // only automatic text takes it: a color the document defaults declare outranks it
        if (fontColor && !declaredDefaultColor(ctx)) box.textColor = fontColor
      }
      const prst = prstOf
      if (prst && prst !== 'rect') {
        box.prst = prst
        // arc only: the one preset whose adjusted outline is checked against Word; the text
        // rectangle and picture clip of the others still follow the default adjusts
        const adjust = prst === 'arc' ? prstAdjustOf(spPr) : undefined
        if (adjust) box.prstAdjust = adjust
        const ends = ln ? lineEndsOf(ln) : undefined
        if (ends) box.lineEnds = ends
        const endSizes = ln ? lineEndSizesOf(ln) : undefined
        if (endSizes) box.lineEndSizes = endSizes
      }
      const xfrm = findChild(spPr, 'a:xfrm')
      if (custGeomNode) {
        const extAttrs = attrsOf(findChild(xfrm ?? {}, 'a:ext') ?? {})
        const geom = parseCustGeom(
          serializeXNode(spPr),
          parseInt(extAttrs['cx'] ?? '', 10) || 0,
          parseInt(extAttrs['cy'] ?? '', 10) || 0,
        )
        if (geom) box.pathData = geom
      }
      const rot = parseInt(attrsOf(xfrm ?? {})['rot'] ?? '', 10)
      if (Number.isFinite(rot) && rot !== 0) box.rotDeg = Math.round(rot / 60000)
      applyXfrmFlips(box, attrsOf(xfrm ?? {}))
      const ext = findChild(xfrm ?? {}, 'a:ext')
      const cx = ext ? parseInt(attrsOf(ext)['cx'] ?? '', 10) : NaN
      if (Number.isFinite(cx) && cx > 0) box.widthPx = Math.round((cx * scaleX) / EMU_PER_PX)
      // Word clips overflowing text unless the shape auto-fits its content;
      // carrying the fixed height keeps tall sparse boxes from exploding layout
      const bodyPrNode = findChild(shape, 'wps:bodyPr')
      const autoFit = bodyPrNode ? !!findChild(bodyPrNode, 'a:spAutoFit') : false
      const cy = ext ? parseInt(attrsOf(ext)['cy'] ?? '', 10) : NaN
      if (!autoFit && Number.isFinite(cy) && cy > 0) {
        box.heightPx = Math.round((cy * scaleY) / EMU_PER_PX)
        box.minHeightPx = box.heightPx
      }
    }
    const bodyPr = findChild(shape, 'wps:bodyPr')
    if (bodyPr) {
      const attrs = attrsOf(bodyPr)
      const inset = (name: string): number | undefined => {
        const emu = parseInt(attrs[name] ?? '', 10)
        return Number.isFinite(emu) && emu >= 0
          ? Math.round((emu / EMU_PER_PX) * 100) / 100
          : undefined
      }
      box.insetLeftPx = inset('lIns')
      box.insetTopPx = inset('tIns')
      box.insetRightPx = inset('rIns')
      box.insetBottomPx = inset('bIns')
      if (attrs['anchor'] === 'b') box.vAlign = 'bottom'
      else if (attrs['anchor'] === 'ctr') box.vAlign = 'center'
      const vert = TEXTBOX_VERTS.find((v) => v === attrs['vert'])
      if (vert) box.vert = vert
    }
    for (const content of contents)
      box.paras.push(...txbxContentParas(content, ctx, opts?.docOffset))
    if (contents.some(txbxHasStructuredContent)) box.readOnly = true
    // a textbox nested inside this one flattens into paras above: a commit
    // would rewrite the outer w:p list and destroy the nested shape
    if (contents.length > topContents.length) box.readOnly = true
    if (contents.length === 0) {
      // textless preset shape: keep it if the geometry has any visible ink
      if (!box.fill && !box.borderColor && !box.fillImageDataUrl) return null
      // no w:txbxContent to patch — editable only when the save path has a shape to
      // inject a fresh wps:txbx into: by the cNvPr id, or, for a drawing that is one
      // shape (Word writes no id on those), by the drawing's ordinal
      if (!box.shapeId && (nested || grouped || !loneShape)) box.readOnly = true
      // Word centers shape text: without an explicit anchor the live preview
      // and the anchor="ctr" the inject path writes agree
      else if (!box.vAlign && !(bodyPr && attrsOf(bodyPr)['anchor'])) box.vAlign = 'center'
      return box
    }
    if (box.paras.some(txbxParaVisible)) return box
    // text-empty box: keep visible ink (a full-page white box must occupy its
    // extent instead of degrading to a chip); its w:txbxContent stays
    // addressable, so typing into the empty shape still commits
    if (!box.fill && !box.borderColor && !box.fillImageDataUrl) return null
    box.paras = []
    return box
  }

  const applyAnchor = (
    box: TextboxDisplay,
    meta: DrawingAnchorMeta,
    pagePos: ResolvedAnchorPos | null,
    grouped = false,
  ): void => {
    if (!meta.anchored) return
    if (meta.behind) box.behind = true
    if (meta.noWrap) box.noWrap = true
    if (meta.outsideCell) box.outsideCell = true
    if (meta.z !== undefined) box.z = meta.z
    // first-page page-anchored cover art: raw page coordinates, rendered
    // against the page box (doc-protected-pagepinned)
    if (meta.pageXEmu !== undefined) {
      box.offsetXEmu = (box.offsetXEmu ?? 0) + meta.pageXEmu
      box.offsetYEmu = (box.offsetYEmu ?? 0) + (meta.pageYEmu ?? 0)
      box.floating = true
      box.pagePinned = true
      return
    }
    // page/margin-anchored drawing sitting outside the body column (Word
    // resume sidebars): absolute placement at the resolved position instead
    // of stacking in the flow, wrap kind notwithstanding
    // page/margin-relative X is absolute on the page in Word: a
    // column-translated anchor block must not drag the box sideways
    const relXAbsolute = meta.relH === 'page' || meta.relH === 'margin'
    if (pagePos?.outsideColumn) {
      // group children already carry a group-relative offset: the anchor adds
      box.offsetXEmu = (box.offsetXEmu ?? 0) + pagePos.xEmu
      box.offsetYEmu = (box.offsetYEmu ?? 0) + (pagePos.yEmu ?? meta.offsetYEmu ?? 0)
      box.floating = true
      if (relXAbsolute) box.pageRelX = true
      return
    }
    const sideXEmu = sideMarginXEmu(meta, opts?.section)
    if (sideXEmu !== undefined) {
      box.offsetXEmu = (box.offsetXEmu ?? 0) + sideXEmu
      box.pageRelX = true
    } else if (meta.offsetXEmu !== undefined) {
      box.offsetXEmu = (box.offsetXEmu ?? 0) + meta.offsetXEmu
      if (relXAbsolute) box.pageRelX = true
      if (meta.relH === 'page') box.pageRelXFrom = 'page'
    }
    // page/margin-relative V places the box on its anchor's page in Word
    // whatever the wrap kind (wrap only decides how body text flows around
    // it). A wrapped one floats at that position instead of stacking into the
    // flow at the anchor paragraph (cover bands drawn margin-shifted) — but
    // only where floating cannot lay body text over it: the box lies wholly
    // outside the body area, spans the column (text only above/below), or is
    // a topAndBottom band covering the body top (its band is exact). A narrow
    // in-column wrapped box keeps the flow placement: text cannot wrap around
    // an absolute box, and its band would be relative to an unknown anchor.
    const pageAbsV = opts?.section !== undefined && (meta.relV === 'page' || meta.relV === 'margin')
    const alignedYEmu =
      pageAbsV && meta.offsetYEmu === undefined
        ? resolveAnchorPageYEmu(meta, opts?.section)
        : undefined
    let pageVFloat = false
    // band only inside the body area: a box clear of it excludes no text
    let pageVBand = false
    let anchorTopBand = false
    if (pageAbsV && !meta.noWrap && opts?.section) {
      const s = opts.section
      // column / body-top space: page-relative X/Y are exact here (only the
      // anchor paragraph's own position is unknown)
      const x =
        (box.offsetXEmu ?? 0) +
        (pagePos !== null && !pagePos.outsideColumn && meta.offsetXEmu === undefined
          ? pagePos.xEmu
          : 0)
      const y = (box.offsetYEmu ?? 0) + (meta.offsetYEmu ?? alignedYEmu ?? 0)
      const w = box.widthPx !== undefined ? box.widthPx * EMU_PER_PX : meta.extentXEmu
      const h =
        box.heightPx !== undefined
          ? box.heightPx * EMU_PER_PX
          : !grouped
            ? meta.extentYEmu
            : undefined
      const colW = (s.pageWidth - s.marginLeft - s.marginRight) * EMU_PER_TWIP
      const bodyH = (s.pageHeight - s.marginTop - s.marginBottom) * EMU_PER_TWIP
      if (w !== undefined && w > 0 && h !== undefined && h > 0) {
        const outsideBody =
          y + h <= 0 || y >= bodyH || (s.columns <= 1 && (x + w <= 0 || x >= colW))
        const spans =
          s.columns <= 1 &&
          !grouped &&
          x < MIN_WRAP_SLIVER_EMU &&
          colW - x - w < MIN_WRAP_SLIVER_EMU
        // a band hanging from above the body top, or starting inside the
        // anchor paragraph's first line (Word keeps the line and flows the
        // next paragraphs below the box): the anchor is taken to sit at the
        // body top either way
        anchorTopBand = meta.topBottom === true && y + h > 0 && y <= anchorFirstLineEmu(xml, ctx)
        pageVFloat = outsideBody || spans || anchorTopBand
        pageVBand = pageVFloat && !outsideBody
      }
    }
    // margin-aligned X (wp:align left/center/right) on a floating drawing (photo
    // rows): resolve against the margin box; in-flow wrapSquare boxes keep the
    // legacy flow placement (a group's shapes always float at their offsets)
    if (
      pagePos !== null &&
      !pagePos.outsideColumn &&
      meta.offsetXEmu === undefined &&
      (meta.topBottom || meta.noWrap || multiDrawing || pageVFloat || grouped)
    ) {
      box.offsetXEmu = (box.offsetXEmu ?? 0) + pagePos.xEmu
      if (relXAbsolute) box.pageRelX = true
    }
    if (meta.offsetYEmu !== undefined) box.offsetYEmu = (box.offsetYEmu ?? 0) + meta.offsetYEmu
    // wp:align / pctPosVOffset against the page or margin box on a floating
    // box: the resolved body-top offset, re-pinned onto the anchor's page like
    // a posOffset (in-flow boxes keep ignoring it)
    if (alignedYEmu !== undefined && (meta.noWrap || multiDrawing || pageVFloat)) {
      box.offsetYEmu = (box.offsetYEmu ?? 0) + alignedYEmu
      box.pageRelV = true
      box.pageRelVFrom = meta.relV === 'page' ? 'page' : 'margin'
    }
    // page/margin-relative posOffset V is absolute on the anchor's page in
    // Word; rendered from the anchor paragraph it needs the canvas re-pin
    if (
      (meta.relV === 'page' || meta.relV === 'margin') &&
      meta.offsetYEmu !== undefined &&
      !meta.alignV
    ) {
      box.pageRelV = true
      box.pageRelVFrom = meta.relV
    }
    // wrapSquare box spanning (nearly) the whole column: no text fits in the
    // leftover sliver, so Word floats the box at its offset (the anchor line
    // stays under it) and lays text above/below — reserve the band like
    // wrapTopAndBottom instead of stacking the box into the flow (or, in a
    // multi-drawing paragraph, overlaying the flow with zero footprint).
    // A multi-drawing paragraph covers the column with the UNION of its boxes
    // (half-width sign-off frames side by side): the wrapSquare ones band too.
    // A group wraps as one rectangle, the drawing's extent, whatever room its
    // shapes leave between them; each shape then bands its own rows.
    let ownSpansColumn = false
    let squareSpansColumn = false
    const sect = opts?.section
    if (!meta.noWrap && !meta.topBottom && sect && sect.columns <= 1) {
      const colWEmu = (sect.pageWidth - sect.marginLeft - sect.marginRight) * EMU_PER_TWIP
      const wEmu = grouped
        ? meta.extentXEmu
        : box.widthPx !== undefined
          ? box.widthPx * EMU_PER_PX
          : meta.extentXEmu
      const xEmu = grouped
        ? (sideXEmu ?? meta.offsetXEmu ?? (pagePos && !pagePos.outsideColumn ? pagePos.xEmu : 0))
        : (box.offsetXEmu ?? 0)
      ownSpansColumn =
        wEmu !== undefined &&
        wEmu > 0 &&
        xEmu < MIN_WRAP_SLIVER_EMU &&
        colWEmu - xEmu - wEmu < MIN_WRAP_SLIVER_EMU
      squareSpansColumn =
        ownSpansColumn || (!grouped && multiDrawing && anchorUnionSpansColumn(sect))
    }
    // wrapTopAndBottom (Word): body text is excluded from the box's whole
    // vertical band. The box floats at its offset and the anchor paragraph
    // reserves flow height down to the box bottom (union over its boxes).
    if (
      (meta.topBottom || squareSpansColumn) &&
      (meta.relV === 'paragraph' || meta.relV === 'line' || pageVBand)
    ) {
      // wp:extent cy covers the whole drawing: a usable height fallback only
      // for an ungrouped shape (each group child would claim the group height)
      const h =
        box.heightPx ??
        (!grouped && meta.extentYEmu !== undefined
          ? Math.round(meta.extentYEmu / EMU_PER_PX)
          : undefined)
      if (h !== undefined) {
        const top = Math.round((box.offsetYEmu ?? 0) / EMU_PER_PX)
        // a page-relative top counts from the body top (anchor paragraph
        // assumed there): only a box covering that origin (a band hanging
        // from the page top) bands exactly; reserving down to a box lower on
        // the page would blank all the flow above it
        if (top + h > 0 && (!pageAbsV || top <= 0 || anchorTopBand)) {
          box.bandTopPx = top
          box.bandBottomPx = top + h
          // only a box that spans the column BY ITSELF may overflow the page
          // bottom (Word keeps it on its anchor's page); a union band (side by
          // side frames) is pushed whole to the next page like Word
          if (ownSpansColumn && !meta.topBottom) box.bandOverflow = true
        }
      }
      box.floating = true
    }
    if (meta.noWrap || multiDrawing || pageVFloat) box.floating = true
    if (meta.topBottom && box.floating && pageAbsV && box.bandBottomPx === undefined && !grouped)
      box.pageBand = true
    if (!meta.noWrap && !meta.topBottom) {
      box.wrapSides = true
      if (box.floating) {
        const d = (v: number | undefined, dflt: number) =>
          Math.round(((v ?? dflt) / EMU_PER_PX) * 10) / 10
        box.wrapDistPx = {
          l: d(meta.distLEmu, DEFAULT_WRAP_DIST_EMU),
          r: d(meta.distREmu, DEFAULT_WRAP_DIST_EMU),
          t: d(meta.distTEmu, 0),
          b: d(meta.distBEmu, 0),
        }
      }
    }
    // in-column wrapSquare box: Word flows the body text beside it (from the
    // anchor paragraph on) instead of stacking it into the flow — a CSS float
    // on the side with less room, when the other side keeps a usable column
    if (
      box.wrapSides &&
      !box.floating &&
      !grouped &&
      sect &&
      sect.columns <= 1 &&
      meta.relV !== 'page' &&
      meta.relV !== 'margin' &&
      meta.alignH !== 'center'
    ) {
      const colWEmu = (sect.pageWidth - sect.marginLeft - sect.marginRight) * EMU_PER_TWIP
      const wEmu = box.widthPx !== undefined ? box.widthPx * EMU_PER_PX : meta.extentXEmu
      if (wEmu !== undefined && wEmu > 0) {
        const xEmu =
          meta.alignH === 'right'
            ? colWEmu - wEmu
            : meta.alignH === 'left'
              ? 0
              : (box.offsetXEmu ?? 0)
        const distL = meta.distLEmu ?? DEFAULT_WRAP_DIST_EMU
        const distR = meta.distREmu ?? DEFAULT_WRAP_DIST_EMU
        const leftGap = xEmu - distL
        const rightGap = colWEmu - xEmu - wEmu - distR
        const side = leftGap >= rightGap ? 'right' : 'left'
        if ((side === 'right' ? leftGap : rightGap) >= MIN_WRAP_SLIVER_EMU) {
          box.wrapSide = side
          box.wrapEdgePx = (side === 'right' ? colWEmu - xEmu - wEmu : xEmu) / EMU_PER_PX
          box.wrapGapPx = (side === 'right' ? distL : distR) / EMU_PER_PX
        }
      }
    }
  }

  // union of the paragraph's anchored drawing extents: when the widest
  // remaining horizontal gap in the column is a sliver, no text fits beside
  // the boxes and Word lays it above/below the row
  let unionSpans: boolean | undefined
  const anchorUnionSpansColumn = (sect: SectionSettings): boolean => {
    if (unionSpans !== undefined) return unionSpans
    const colWEmu = (sect.pageWidth - sect.marginLeft - sect.marginRight) * EMU_PER_TWIP
    const iv = fragMetas
      .filter((m) => m.anchored && m.offsetXEmu !== undefined && (m.extentXEmu ?? 0) > 0)
      .map((m): [number, number] => [m.offsetXEmu!, m.offsetXEmu! + m.extentXEmu!])
      .sort((a, b) => a[0] - b[0])
    let gap = 0
    let cursor = 0
    for (const [a, b] of iv) {
      gap = Math.max(gap, a - cursor)
      cursor = Math.max(cursor, b)
    }
    gap = Math.max(gap, colWEmu - cursor)
    unionSpans = iv.length > 0 && gap < MIN_WRAP_SLIVER_EMU
    return unionSpans
  }

  // first-page cover art with a page-relative V anchor: keep RAW page
  // coordinates and pin the boxes to the page box itself. Any paragraph- or
  // body-top-relative rendering re-adds whatever sits above the anchor
  // paragraph (logo lines, empty leads) and shifts the whole composition.
  // All-or-nothing per paragraph: the un-positioned pagepinned wrapper would
  // break any sibling drawing still positioned from the paragraph origin.
  const pinnable = (m: DrawingAnchorMeta): boolean =>
    m.anchored === true &&
    (m.noWrap === true || m.behind === true || multiDrawing) &&
    m.relV === 'page' &&
    (m.relH === 'page' || m.relH === 'margin')
  const fragMetas = frags.map(drawingAnchorMeta)
  const anchoredMetas = fragMetas.filter((m) => m.anchored)
  const pinAll =
    opts?.firstPage === true &&
    opts.section !== undefined &&
    anchoredMetas.length > 0 &&
    anchoredMetas.every(pinnable)
  // page-relative posOffset measures from the page edge; boxes render from
  // the column/paragraph origin, so keeping the raw value double-counts the
  // margins (X is exact; Y approximates the anchor paragraph at body top,
  // strictly closer than the raw page offset). One pass up front keeps every
  // consumer -- applyAnchor, the column-span test, the anchor union -- in the
  // same column space; pinned metas keep raw page coordinates.
  if (opts?.section) {
    for (const m of fragMetas) {
      if (pinAll && pinnable(m)) continue
      if (m.relH === 'page' && m.offsetXEmu !== undefined && !m.alignH) {
        m.offsetXEmu -= opts.section.marginLeft * EMU_PER_TWIP
      }
      if (m.relV === 'page' && m.offsetYEmu !== undefined && !m.alignV) {
        m.offsetYEmu -= opts.section.marginTop * EMU_PER_TWIP
      }
    }
  }

  for (const [fragIndex, frag] of frags.entries()) {
    let parsedFrag: XNode[]
    try {
      parsedFrag = xmlParser.parse(frag) as XNode[]
    } catch {
      continue
    }
    const meta = fragMetas[fragIndex]
    if (pinAll && pinnable(meta) && opts?.section) {
      const marL = opts.section.marginLeft * EMU_PER_TWIP
      const marT = opts.section.marginTop * EMU_PER_TWIP
      const aligned = resolveAnchorPagePos(meta, opts.section)
      meta.pageXEmu =
        aligned !== null
          ? aligned.xEmu + marL
          : (meta.relH === 'margin' ? marL : 0) + (meta.offsetXEmu ?? 0)
      // aligned V resolves on its own: a posOffset X leaves `aligned` null
      const alignedYEmu = resolveAnchorPageYEmu(meta, opts.section)
      meta.pageYEmu = alignedYEmu !== undefined ? alignedYEmu + marT : (meta.offsetYEmu ?? 0)
    }
    const pagePos = meta.pageXEmu === undefined ? resolveAnchorPagePos(meta, opts?.section) : null
    let wspCount = 0
    const extentCy = parseInt(/<wp:extent[^>]*cy="(\d+)"/.exec(frag)?.[1] ?? '', 10)
    const inlineExtentPx = !meta.anchored && extentCy > 0 ? emuToPx(extentCy) : 0
    const extentCx = parseInt(/<wp:extent[^>]*cx="(\d+)"/.exec(frag)?.[1] ?? '', 10)
    const inlineExtentWidthPx =
      inlineExtentPx > 0 && frags.length === 1 && extentCx > 0 ? emuToPx(extentCx) : 0
    // An inline wpg group's children carry group-local EMU offsets starting at 0.
    // Word places the whole group according to the host paragraph's w:jc, while
    // our floating boxes measure from the column's left edge: shift them by the
    // centring/right-alignment margin of the group within the column (#3535 C08-07).
    const align = opts?.align
    let groupShiftEmu = 0
    if (
      !meta.anchored &&
      frags.length === 1 &&
      opts?.section &&
      (align === 'center' || align === 'right' || align === 'end') &&
      extentCx > 0
    ) {
      const colWEmu =
        (opts.section.pageWidth - opts.section.marginLeft - opts.section.marginRight) * EMU_PER_TWIP
      if (colWEmu > extentCx) {
        groupShiftEmu =
          align === 'center' ? Math.round((colWEmu - extentCx) / 2) : Math.round(colWEmu - extentCx)
      }
    }
    const fragRelSize = drawingRelSizeOf(frag)
    const groupPath: number[] = []
    const loneShape = (frag.match(/<wps:wsp[\s>]/g) ?? []).length === 1
    const pushShape = (
      shape: XNode,
      ctm: GroupCtm | null,
      groupFill?: string,
      nested?: boolean,
    ): void => {
      wspCount++
      const box = buildWpsBox(shape, groupFill, nested, ctm, loneShape)
      if (!box) return
      if (ctm) {
        const xfrm = findChild(findChild(shape, 'wps:spPr') ?? {}, 'a:xfrm')
        const off = attrsOf(findChild(xfrm ?? {}, 'a:off') ?? {})
        const x = parseInt(off['x'] ?? '', 10)
        const y = parseInt(off['y'] ?? '', 10)
        if (Number.isFinite(x)) box.offsetXEmu = Math.round(ctm.tx + x * ctm.sx) + groupShiftEmu
        if (Number.isFinite(y)) box.offsetYEmu = Math.round(ctm.ty + y * ctm.sy)
        const placed = placedInGroups(xfrm, ctm)
        if (placed) placeGroupedBox(box, placed)
        // grouped shapes place absolutely at their mapped offset like Word
        box.floating = true
        box.grouped = true
        if (groupPath.length > 0) box.groupPath = [...groupPath]
        if (inlineExtentPx > 0) box.inlineExtentPx = inlineExtentPx
        if (inlineExtentWidthPx > 0) box.inlineExtentWidthPx = inlineExtentWidthPx
      } else if (!nested) {
        box.drawingIndex = fragIndex
        if (meta.anchored && fragRelSize) box.sizeRel = fragRelSize
      }
      applyAnchor(box, meta, pagePos, ctm !== null)
      out.push(box)
    }
    // grouped pic:pic (photo inside a wpg group): a photo box at the mapped
    // child offset, painted in document order between its sibling shapes
    const pushPic = (node: XNode, ctm: GroupCtm | null): void => {
      const blip = findChild(findChild(node, 'pic:blipFill') ?? {}, 'a:blip')
      const blipAttrs = attrsOf(blip ?? {})
      const rId = blipAttrs['r:embed'] ?? blipAttrs['r:link']
      const dataUrl = rId ? ctx.mediaByRid?.get(rId) : undefined
      if (!dataUrl) return
      const xfrm = findChild(findChild(node, 'pic:spPr') ?? {}, 'a:xfrm')
      const ext = attrsOf(findChild(xfrm ?? {}, 'a:ext') ?? {})
      const cx = parseInt(ext['cx'] ?? '', 10)
      const cy = parseInt(ext['cy'] ?? '', 10)
      if (!(cx > 0) || !(cy > 0)) return
      const rot = parseInt(attrsOf(xfrm ?? {})['rot'] ?? '', 10)
      const picId = attrsOf(findChild(findChild(node, 'pic:nvPicPr') ?? {}, 'pic:cNvPr') ?? {})[
        'id'
      ]
      const duotone = duotoneHexes(findChild(blip ?? {}, 'a:duotone'), ctx.themeColors)
      const box: TextboxDisplay = {
        paras: [],
        readOnly: true,
        picture: true,
        ...(ctm ? { grouped: true } : {}),
        ...(picId ? { shapeId: picId } : {}),
        fillImageDataUrl: dataUrl,
        ...(duotone ? { fillImageDuotone: duotone } : {}),
        widthPx: emuToPx(cx * (ctm?.sx ?? 1)),
        heightPx: emuToPx(cy * (ctm?.sy ?? 1)),
        insetTopPx: 0,
        insetRightPx: 0,
        insetBottomPx: 0,
        insetLeftPx: 0,
      }
      if (Number.isFinite(rot) && rot !== 0) box.rotDeg = Math.round(rot / 60000)
      applyXfrmFlips(box, attrsOf(xfrm ?? {}))
      if (ctm) {
        const off = attrsOf(findChild(xfrm ?? {}, 'a:off') ?? {})
        const x = parseInt(off['x'] ?? '', 10)
        const y = parseInt(off['y'] ?? '', 10)
        if (Number.isFinite(x)) box.offsetXEmu = Math.round(ctm.tx + x * ctm.sx) + groupShiftEmu
        if (Number.isFinite(y)) box.offsetYEmu = Math.round(ctm.ty + y * ctm.sy)
        const placed = placedInGroups(xfrm, ctm)
        if (placed) placeGroupedBox(box, placed)
        box.floating = true
        if (groupPath.length > 0) box.groupPath = [...groupPath]
        if (inlineExtentPx > 0) box.inlineExtentPx = inlineExtentPx
        if (inlineExtentWidthPx > 0) box.inlineExtentWidthPx = inlineExtentWidthPx
      }
      applyAnchor(box, meta, pagePos, ctm !== null)
      out.push(box)
    }
    // document-order walk (box order must match w:txbxContent order for the
    // patch-save mapping), carrying the enclosing wpg group transform and
    // fill; anything below a wps:wsp lives inside its txbx → nested
    const walkShapes = (
      nodes: XNode[],
      ctm: GroupCtm | null,
      groupFill?: string,
      nested = false,
    ): void => {
      for (const node of nodes) {
        const name = nameOf(node)
        if (name === 'wps:wsp') pushShape(node, ctm, groupFill, nested)
        if (name === 'pic:pic' && opts?.pictures && ctm) pushPic(node, ctm)
        if (name === 'wpg:wgp' || name === 'wpg:grpSp') {
          const fill =
            colorNodeHex(
              findChild(findChild(node, 'wpg:grpSpPr') ?? {}, 'a:solidFill'),
              ctx.themeColors,
            ) ?? groupFill
          const inner = composeGroupCtm(node, ctm ?? IDENTITY_CTM) ?? ctm
          if (inner && !nested) {
            // each box remembers the way down to it: the child it descends from, group by group
            let index = 0
            for (const child of childrenOf(node)) {
              const member = ['wps:wsp', 'pic:pic', 'wpg:grpSp'].includes(nameOf(child) ?? '')
              if (member) groupPath.push(index++)
              walkShapes([child], inner, fill, nested)
              if (member) groupPath.pop()
            }
          } else {
            walkShapes(childrenOf(node), inner, fill, nested)
          }
        } else {
          walkShapes(childrenOf(node), ctm, groupFill, nested || name === 'wps:wsp')
        }
      }
    }
    walkShapes(parsedFrag, null)
    // picture-only drawing sharing a multi-drawing paragraph: a photo box.
    // Inline pics in a paragraph that also anchors drawings stay out — they
    // flow as stray run images, keeping every box floating (overlay layout)
    if (
      opts?.pictures &&
      wspCount === 0 &&
      frag.includes('<pic:pic') &&
      (meta.anchored || !xml.includes('<wp:anchor'))
    ) {
      const rId =
        /<a:blip[^>]*r:embed\s*=\s*["']([^"']+)["']/.exec(frag)?.[1] ??
        /<a:blip[^>]*r:link\s*=\s*["']([^"']+)["']/.exec(frag)?.[1]
      const dataUrl = rId ? ctx.mediaByRid?.get(rId) : undefined
      const extentTag = /<wp:extent[^>]*\/?>/.exec(frag)?.[0] ?? ''
      const extCx = parseInt(/\bcx\s*=\s*["'](\d+)["']/.exec(extentTag)?.[1] ?? '', 10)
      const extCy = parseInt(/\bcy\s*=\s*["'](\d+)["']/.exec(extentTag)?.[1] ?? '', 10)
      if (dataUrl && Number.isFinite(extCx) && Number.isFinite(extCy)) {
        const picId = /<pic:cNvPr\b[^>]*\bid="([^"]+)"/.exec(frag)?.[1]
        const fragDuotone = blipEffectsOf(frag, ctx.themeColors)?.duotone
        const box: TextboxDisplay = {
          paras: [],
          readOnly: true,
          picture: true,
          ...(picId ? { shapeId: picId } : {}),
          drawingIndex: fragIndex,
          fillImageDataUrl: dataUrl,
          ...(fragDuotone ? { fillImageDuotone: fragDuotone } : {}),
          widthPx: emuToPx(extCx),
          heightPx: emuToPx(extCy),
          insetTopPx: 0,
          insetRightPx: 0,
          insetBottomPx: 0,
          insetLeftPx: 0,
        }
        // rotation lives on the pic's own xfrm (same read as imageMeta)
        const picSpPr = /<pic:spPr[^>]*>([\s\S]*?)<\/pic:spPr>/.exec(frag)?.[1] ?? ''
        const picXfrm = /<a:xfrm([^>]*)>/.exec(picSpPr)?.[1]
        const rot = parseInt(/\brot="(-?\d+)"/.exec(picXfrm ?? '')?.[1] ?? '', 10)
        if (Number.isFinite(rot) && rot !== 0) box.rotDeg = Math.round(rot / 60000)
        if (/\bflipH="(?:1|true)"/.test(picXfrm ?? '')) box.flipH = true
        if (/\bflipV="(?:1|true)"/.test(picXfrm ?? '')) box.flipV = true
        // Word clips the photo to its preset geometry (rounded, flowchart...)
        const picPrst = /<a:prstGeom\b[^>]*\bprst="([^"]+)"/.exec(picSpPr)?.[1]
        if (picPrst && picPrst !== 'rect') box.prst = picPrst
        applyAnchor(box, meta, pagePos)
        out.push(box)
      }
    }
  }

  // legacy VML shapes (w:pict, outside w:drawing fragments)
  let parsed: XNode[] | null = null
  if (/<v:(?:shape|rect|roundrect|oval|line)\b/.test(xml)) {
    try {
      parsed = xmlParser.parse(xml) as XNode[]
    } catch {
      parsed = null
    }
  }
  if (parsed) {
    const shapeTypes: XNode[] = []
    collectNodes(parsed, 'v:shapetype', shapeTypes)
    const vmlShapeTypeAttrs = (type: string | undefined): Record<string, string> => {
      const id = type?.startsWith('#') ? type.slice(1) : undefined
      const node = id ? shapeTypes.find((t) => attrsOf(t)['id'] === id) : undefined
      return node ? attrsOf(node) : (id && ctx.vmlShapeTypes?.get(id)) || {}
    }
    const vmlShapeTypeLookup = {
      get: (id: string) => {
        const a = vmlShapeTypeAttrs(`#${id}`)
        return Object.keys(a).length > 0 ? a : undefined
      },
    }
    // shared placement: top-level absolute shapes float at their pt margins;
    // group children float at the group origin plus scaled group coordinates
    const placeVmlBox = (
      box: TextboxDisplay,
      style: string,
      scale: VmlGroupScale | null,
      origin: VmlOrigin | null,
    ): void => {
      if (!scale && /position:absolute/.test(style)) {
        box.floating = true
        const mx = parseFloat(/margin-left:(-?[\d.]+)pt/.exec(style)?.[1] ?? '')
        const my = parseFloat(/margin-top:(-?[\d.]+)pt/.exec(style)?.[1] ?? '')
        if (Number.isFinite(mx)) box.offsetXEmu = Math.round(mx * EMU_PER_PT)
        if (Number.isFinite(my)) box.offsetYEmu = Math.round(my * EMU_PER_PT)
        if (opts?.section) applyVmlMsoPosition(box, style, opts.section)
      } else if (scale && origin) {
        floatVmlBox(
          box,
          vmlCoordPx(style, 'left', scale, origin),
          vmlCoordPx(style, 'top', scale, origin),
          origin,
        )
      }
    }
    const floatVmlBox = (box: TextboxDisplay, xPx: number, yPx: number, origin: VmlOrigin) => {
      box.floating = true
      box.offsetXEmu = Math.round(xPx * EMU_PER_PX)
      box.offsetYEmu = Math.round(yPx * EMU_PER_PX)
      if (origin.pageRelV) {
        box.pageRelV = true
        if (origin.pageRelVFrom) box.pageRelVFrom = origin.pageRelVFrom
      }
      if (origin.pageRelX) box.pageRelX = true
    }
    const vmlSvgBox = (svg: VmlPlacedSvg, xPx: number, yPx: number, origin: VmlOrigin): void => {
      const box: TextboxDisplay = {
        paras: [],
        readOnly: true,
        fillImageDataUrl: svg.dataUrl,
        widthPx: svg.widthPx,
        heightPx: svg.heightPx,
        insetTopPx: 0,
        insetRightPx: 0,
        insetBottomPx: 0,
        insetLeftPx: 0,
      }
      floatVmlBox(box, xPx + svg.xPx, yPx + svg.yPx, origin)
      out.push(box)
    }
    // a top-level floating drawing: placed like any absolute shape, then moved
    // by the drawing's own offset from that box
    const vmlTopLevelSvgBox = (svg: VmlPlacedSvg, style: string, wrap?: string): void => {
      const box: TextboxDisplay = {
        paras: [],
        readOnly: true,
        fillImageDataUrl: svg.dataUrl,
        widthPx: vmlShapeDimPx(style, 'width', null) ?? svg.widthPx,
        heightPx: svg.heightPx,
        insetTopPx: 0,
        insetRightPx: 0,
        insetBottomPx: 0,
        insetLeftPx: 0,
      }
      if (/z-index:\s*-/.test(style)) box.behind = true
      placeVmlBox(box, style, null, null)
      box.widthPx = svg.widthPx
      box.offsetXEmu = Math.round((box.offsetXEmu ?? 0) + svg.xPx * EMU_PER_PX)
      box.offsetYEmu = Math.round((box.offsetYEmu ?? 0) + svg.yPx * EMU_PER_PX)
      // top-and-bottom wrap: the anchor paragraph reserves the flow down to the drawing's bottom
      if (wrap === 'topAndBottom' && !box.pageRelV) {
        const top = Math.round(box.offsetYEmu / EMU_PER_PX)
        if (top + svg.heightPx > 0) {
          box.bandTopPx = top
          box.bandBottomPx = Math.round(top + svg.heightPx)
        }
      }
      out.push(box)
    }
    const vmlTopLevelLineBox = (line: XNode): void => {
      const a = attrsOf(line)
      const style = a['style'] ?? ''
      if (!/position:\s*absolute/.test(style) || /visibility:\s*hidden/.test(style)) return
      const point = (v: string | undefined): [number, number] | undefined => {
        const [x, y] = (v ?? '').split(',').map((t) => vmlLengthPx(t))
        return x !== undefined && y !== undefined ? [x, y] : undefined
      }
      const from = point(a['from'])
      const to = point(a['to'])
      const w = vmlLengthPx(vmlStyleProp(style, 'width')) ?? 0
      const h = vmlLengthPx(vmlStyleProp(style, 'height')) ?? 0
      const flip = vmlStyleProp(style, 'flip') ?? ''
      const [x1, x2] = flip.includes('x') ? [w, 0] : [0, w]
      const [y1, y2] = flip.includes('y') ? [h, 0] : [0, h]
      const svg =
        from && to
          ? vmlLineSvg(a, vmlChildAttrs(line, 'v:stroke'), from[0], from[1], to[0], to[1])
          : vmlLineSvg(a, vmlChildAttrs(line, 'v:stroke'), x1, y1, x2, y2)
      if (svg) vmlTopLevelSvgBox(svg, style)
    }
    const vmlChildAttrs = (shape: XNode, name: string): Record<string, string> =>
      attrsOf(findChild(shape, name) ?? {})
    // the shape image keeps what the path drawing has no word for: a gradient, the default coordinate size
    const vmlPathSvgCovers = (shape: XNode, a: Record<string, string>): boolean => {
      const fill = vmlChildAttrs(shape, 'v:fill')
      const off = (v: string | undefined) => v === 'f' || v === 'false' || v === '0'
      return (
        vmlCoordPair({ ...vmlShapeTypeAttrs(a['type']), ...a }['coordsize']) !== undefined &&
        (off(a['filled']) || off(fill['on']) || (fill['type'] ?? 'solid') === 'solid')
      )
    }
    // a group's v:line: from / to in group coordinates, else the style box's diagonal
    const vmlLineBox = (line: XNode, scale: VmlGroupScale, origin: VmlOrigin): void => {
      const a = attrsOf(line)
      const style = a['style'] ?? ''
      if (/visibility:\s*hidden/.test(style)) return
      const point = (v: string | undefined): [number, number] | undefined => {
        const m = /^\s*(-?[\d.]+)[,\s]+(-?[\d.]+)\s*$/.exec(v ?? '')
        return m
          ? [origin.x + parseFloat(m[1]!) * scale.sx, origin.y + parseFloat(m[2]!) * scale.sy]
          : undefined
      }
      let from = point(a['from'])
      let to = point(a['to'])
      if (!from || !to) {
        const num = (key: string): number =>
          parseFloat(new RegExp(`(?:^|;)\\s*${key}:(-?[\\d.]+)(?=;|$)`).exec(style)?.[1] ?? '')
        const w = num('width')
        const h = num('height')
        if (!Number.isFinite(w) || !Number.isFinite(h)) return
        const x = vmlCoordPx(style, 'left', scale, origin)
        const y = vmlCoordPx(style, 'top', scale, origin)
        const flip = vmlStyleProp(style, 'flip') ?? ''
        const x2 = x + w * scale.sx
        const y2 = y + h * scale.sy
        from = [flip.includes('x') ? x2 : x, flip.includes('y') ? y2 : y]
        to = [flip.includes('x') ? x : x2, flip.includes('y') ? y : y2]
      }
      const svg = vmlLineSvg(a, vmlChildAttrs(line, 'v:stroke'), from[0], from[1], to[0], to[1])
      if (svg) vmlSvgBox(svg, 0, 0, origin)
    }
    // VML picture shape (v:imagedata with an r:id): a photo box, like the
    // DrawingML pushPic path — dropping it loses real page content
    const vmlPicBox = (
      shape: XNode,
      scale: VmlGroupScale | null,
      origin: VmlOrigin | null,
    ): boolean => {
      const rId = attrsOf(findChild(shape, 'v:imagedata') ?? {})['r:id']
      const dataUrl = rId ? ctx.mediaByRid?.get(rId) : undefined
      if (!dataUrl) return false
      const style = attrsOf(shape)['style'] ?? ''
      const box: TextboxDisplay = {
        paras: [],
        readOnly: true,
        fillImageDataUrl: dataUrl,
        insetTopPx: 0,
        insetRightPx: 0,
        insetBottomPx: 0,
        insetLeftPx: 0,
      }
      const w = vmlShapeDimPx(style, 'width', scale)
      if (w) box.widthPx = w
      const h = vmlShapeDimPx(style, 'height', scale)
      if (h) box.heightPx = h
      placeVmlBox(box, style, scale, origin)
      out.push(box)
      return true
    }
    // textless VML geometry with a visible fill or stroke (callout tabs,
    // path-drawn table backdrops): rendered, not silently dropped
    const vmlGeomBox = (
      shape: XNode,
      scale: VmlGroupScale | null,
      origin: VmlOrigin | null,
    ): void => {
      const a = attrsOf(shape)
      const style = a['style'] ?? ''
      if (a['o:hr'] === 't' || /visibility:\s*hidden/.test(style)) return
      // a picture shape (t75) whose image did not resolve draws no frame
      if (a['o:spt'] === '75' || /_x0000_t75\b/.test(a['type'] ?? '')) return
      // floating top-level shapes draw like header/footer shapes: the SVG path
      // keeps VML's default black stroke, gradients and shapetype geometry.
      // Canvas children (unitless dims) and inline shapes (run images) stay
      // on the box path below.
      const shapeXml = !scale && /position:\s*absolute/.test(style) ? serializeXNode(shape) : null
      const drawable = shapeXml !== null && !isInvisibleVmlPict(shapeXml)
      // a path counted from its own coordinate origin maps onto the box and may run past it
      const originPath =
        a['path'] !== undefined &&
        (vmlCoordPair(a['coordorigin']) ?? []).some((v) => v !== 0) &&
        ((scale !== null && origin !== null) || drawable)
      const svg =
        shapeXml && drawable && !(originPath && vmlPathSvgCovers(shape, a))
          ? vmlShapeSvg(shapeXml, vmlShapeTypeLookup)
          : null
      if (svg) {
        const box: TextboxDisplay = {
          paras: [],
          readOnly: true,
          fillImageDataUrl: svg.dataUrl,
          widthPx: svg.widthPx,
          heightPx: svg.heightPx,
          insetTopPx: 0,
          insetRightPx: 0,
          insetBottomPx: 0,
          insetLeftPx: 0,
        }
        if (/z-index:\s*-/.test(style)) box.behind = true
        const rot = vmlRotationDeg(style)
        if (rot != null) box.rotDeg = rot
        placeVmlBox(box, style, scale, origin)
        out.push(box)
        return
      }
      if (originPath) {
        const w = vmlShapeDimPx(style, 'width', scale)
        const h = vmlShapeDimPx(style, 'height', scale)
        const drawn =
          w && h
            ? vmlPathSvg(
                { ...vmlShapeTypeAttrs(a['type']), ...a },
                vmlChildAttrs(shape, 'v:stroke'),
                vmlChildAttrs(shape, 'v:fill'),
                w,
                h,
              )
            : null
        if (drawn && scale && origin) {
          vmlSvgBox(
            drawn,
            vmlCoordPx(style, 'left', scale, origin),
            vmlCoordPx(style, 'top', scale, origin),
            origin,
          )
        } else if (drawn) {
          vmlTopLevelSvgBox(drawn, style, vmlChildAttrs(shape, 'w10:wrap')['type'])
        }
        if (drawn || scale) return
      }
      const fill = a['filled'] === 'f' ? undefined : vmlColorHex(a['fillcolor'])
      // VML strokes default on/black; like the textbox path, only canvas
      // (group) children get that default — top-level shapes need an explicit
      // strokecolor so converter placeholder furniture stays invisible
      const stroke =
        a['stroked'] === 'f'
          ? undefined
          : (vmlColorHex(a['strokecolor']) ?? (scale ? '000000' : undefined))
      // white unstroked placeholders draw nothing in Word (isInvisibleVmlPict)
      if ((!fill || fill.toUpperCase() === 'FFFFFF') && !stroke) return
      const w = vmlShapeDimPx(style, 'width', scale)
      const h = vmlShapeDimPx(style, 'height', scale)
      if (!w || !h) return
      const box: TextboxDisplay = {
        paras: [],
        readOnly: true,
        widthPx: w,
        heightPx: h,
        minHeightPx: h,
        insetTopPx: 0,
        insetRightPx: 0,
        insetBottomPx: 0,
        insetLeftPx: 0,
      }
      if (fill) box.fill = fill
      if (stroke) box.borderColor = stroke
      const name = nameOf(shape)
      if (name === 'v:roundrect') box.prst = 'roundRect'
      else if (name === 'v:oval') box.prst = 'ellipse'
      const path = a['path']
      if (path) {
        const cs = vmlCoordPair(a['coordsize'])
        const co = vmlCoordPair(a['coordorigin']) ?? [0, 0]
        const d = cs ? vmlPathToNormD(path, cs[0], cs[1], co[0], co[1]) : undefined
        // an unconvertible path must not degrade to a solid bounding box
        if (!d) return
        box.pathData = { path: d }
      }
      placeVmlBox(box, style, scale, origin)
      out.push(box)
    }
    // Children of a v:group (drawing canvas) position/size in the group's own
    // coordinate space (unitless style values); the scale maps them to px.
    const vmlBox = (
      shape: XNode,
      scale: VmlGroupScale | null,
      origin: VmlOrigin | null,
      nested: boolean,
    ): void => {
      const shapeAttrs = attrsOf(shape)
      const style = shapeAttrs['style'] ?? ''
      const contents: XNode[] = []
      collectNodes(childrenOf(shape), 'w:txbxContent', contents)
      if (contents.length === 0) {
        const wordArt = vmlWordArtBox(shape)
        if (wordArt) {
          out.push(wordArt)
          return
        }
        // a shape nested inside some textbox's content must not escape onto
        // the page as a sibling box
        if (nested) return
        if (vmlPicBox(shape, scale, origin)) return
        vmlGeomBox(shape, scale, origin)
        return
      }
      const topContents: XNode[] = []
      collectTopNodes(childrenOf(shape), 'w:txbxContent', topContents)
      const box: TextboxDisplay = { paras: [] }
      if (!nested) {
        box.txbxIndex = txbxOrdinal
        txbxOrdinal += topContents.length
      }
      if (nested || contents.length > topContents.length) box.readOnly = true
      // VML shape: geometry from the style attribute, colors from fillcolor/strokecolor
      const w = vmlShapeDimPx(style, 'width', scale)
      if (w) box.widthPx = w
      const h = vmlShapeDimPx(style, 'height', scale)
      // mso-fit-shape-to-text: Word resizes the shape to its text, so the
      // declared height is stale and the box sizes to content like autofit
      const fitToText = /mso-fit-shape-to-text:\s*t/.test(
        attrsOf(findChild(shape, 'v:textbox') ?? {})['style'] ?? '',
      )
      if (h && !fitToText) {
        box.heightPx = h
        box.minHeightPx = h
      }
      const typeAttrs = vmlShapeTypeAttrs(shapeAttrs['type'])
      const inherited = (name: string) => shapeAttrs[name] ?? typeAttrs[name]
      const fill = vmlColorHex(inherited('fillcolor'))
      if (fill && !vmlFlagOff(inherited('filled'))) box.fill = fill
      const shapeName = nameOf(shape)
      if (shapeName === 'v:roundrect') box.prst = 'roundRect'
      else if (shapeName === 'v:oval') box.prst = 'ellipse'
      // VML strokes default to on/black (Word draws every textbox frame that
      // is not switched off on the shape, its shapetype or a v:stroke child)
      if (!vmlFlagOff(inherited('stroked')) && !vmlStrokeChildOff(shape)) {
        const stroke = vmlChildAttrs(shape, 'v:stroke')
        box.borderColor =
          vmlColorHex(inherited('strokecolor')) ?? vmlColorHex(stroke['color']) ?? '000000'
        const weight =
          vmlStrokeWeightPx(inherited('strokeweight')) ?? vmlStrokeWeightPx(stroke['weight'])
        if (weight !== undefined) box.borderWidthPx = weight
      }
      const inset = attrsOf(findChild(shape, 'v:textbox') ?? {})['inset']?.split(',')
      if (inset) {
        const side = (i: number): number | undefined => vmlLengthPx(inset[i])
        const [l, t, r, b] = [side(0), side(1), side(2), side(3)]
        if (l !== undefined) box.insetLeftPx = l
        if (t !== undefined) box.insetTopPx = t
        if (r !== undefined) box.insetRightPx = r
        if (b !== undefined) box.insetBottomPx = b
      }
      // absolutely positioned VML shape: leaves the flow like a wp:anchor box
      // (page banners stack at full height otherwise, tdf 1194 family).
      // Canvas (v:group) children float at their scaled group coordinates.
      placeVmlBox(box, style, scale, origin)
      for (const content of contents)
        box.paras.push(...txbxContentParas(content, ctx, opts?.docOffset))
      if (contents.some(txbxHasStructuredContent)) box.readOnly = true
      // a text-empty box still paints its ink (a filled banner shape holding
      // one blank paragraph); white unstroked placeholders stay invisible
      const inked =
        (box.fill !== undefined && box.fill.toUpperCase() !== 'FFFFFF') || !!box.borderColor
      if (box.paras.some(txbxParaVisible) || inked) out.push(box)
    }
    const walkVml = (
      nodes: XNode[],
      scale: VmlGroupScale | null,
      origin: VmlOrigin | null,
      nested = false,
    ): void => {
      for (const node of nodes) {
        const name = nameOf(node)
        if (name === 'v:group') {
          const gScale = vmlGroupScale(node, scale)
          const gAttrs = attrsOf(node)
          const gStyle = gAttrs['style'] ?? ''
          let gOrigin: VmlOrigin | null = null
          if (gScale && scale && origin) {
            // nested group: placed in the parent group's coordinate space
            gOrigin = {
              ...origin,
              x: vmlCoordPx(gStyle, 'left', scale, origin),
              y: vmlCoordPx(gStyle, 'top', scale, origin),
            }
          } else if (gScale && /position:absolute/.test(gStyle)) {
            const mx = parseFloat(/margin-left:(-?[\d.]+)pt/.exec(gStyle)?.[1] ?? '')
            const my = parseFloat(/margin-top:(-?[\d.]+)pt/.exec(gStyle)?.[1] ?? '')
            const at: TextboxDisplay = {
              paras: [],
              offsetXEmu: Number.isFinite(mx) ? Math.round(mx * EMU_PER_PT) : 0,
              offsetYEmu: Number.isFinite(my) ? Math.round(my * EMU_PER_PT) : 0,
            }
            // a percent width follows the page, so the declared one cannot align the group
            const gw = /mso-width-percent:/.test(gStyle)
              ? undefined
              : vmlShapeDimPx(gStyle, 'width', null)
            if (gw) at.widthPx = gw
            if (opts?.section) applyVmlMsoPosition(at, gStyle, opts.section)
            gOrigin = { x: at.offsetXEmu! / EMU_PER_PX, y: at.offsetYEmu! / EMU_PER_PX }
            if (at.pageRelV) {
              gOrigin.pageRelV = true
              if (at.pageRelVFrom) gOrigin.pageRelVFrom = at.pageRelVFrom
            }
            if (at.pageRelX) gOrigin.pageRelX = true
          } else if (gScale && !nested) {
            // inline canvas: reserve its flow footprint so the floated
            // children overlay it instead of collapsing the paragraph
            const w = vmlShapeDimPx(gStyle, 'width', scale)
            const h = vmlShapeDimPx(gStyle, 'height', scale)
            if (w && h) {
              out.push({
                paras: [],
                readOnly: true,
                widthPx: w,
                heightPx: h,
                minHeightPx: h,
                insetTopPx: 0,
                insetRightPx: 0,
                insetBottomPx: 0,
                insetLeftPx: 0,
              })
              const ind = parseInt(
                /<w:ind\b[^>]*\bw:(?:left|start)="(\d+)"/.exec(stripTextboxes(xml))?.[1] ?? '',
                10,
              )
              gOrigin = { x: ind > 0 ? ind / 15 : 0, y: 0 }
            }
          }
          // children position from coordorigin, not 0,0 (drawing canvases)
          if (gScale && gOrigin) {
            const co = /^\s*(-?\d+)[,\s]+(-?\d+)/.exec(gAttrs['coordorigin'] ?? '')
            if (co) {
              gOrigin = {
                ...gOrigin,
                x: gOrigin.x - parseInt(co[1]!, 10) * gScale.sx,
                y: gOrigin.y - parseInt(co[2]!, 10) * gScale.sy,
              }
            }
          }
          walkVml(childrenOf(node), gScale ?? scale, gScale ? gOrigin : null, nested)
          continue
        }
        if (
          name === 'v:shape' ||
          name === 'v:rect' ||
          name === 'v:roundrect' ||
          name === 'v:oval'
        ) {
          vmlBox(node, scale, origin, nested)
        } else if (name === 'v:line' && !nested) {
          if (scale && origin) vmlLineBox(node, scale, origin)
          else if (!scale) vmlTopLevelLineBox(node)
        }
        // below a w:txbxContent = inside some box: consumes no save ordinal
        walkVml(childrenOf(node), scale, origin, nested || name === 'w:txbxContent')
      }
    }
    walkVml(parsed, null, null)
  }

  // lockedCanvas text shapes (a:txSp): DrawingML a:p/a:r/a:t text bodies inside
  // a drawing canvas (logo lockups etc.) that neither the wps nor the VML path
  // sees. Display-only, so all characters at least remain visible.
  if (hasCanvasText) {
    let parsedAll: XNode[]
    try {
      parsedAll = xmlParser.parse(xml) as XNode[]
    } catch {
      return out
    }
    const txSps: XNode[] = []
    collectNodes(parsedAll, 'a:txSp', txSps)
    for (const sp of txSps) {
      const body = findChild(sp, 'a:txBody')
      if (!body) continue
      const paras: TextboxParaDisplay[] = []
      for (const p of childrenOf(body)) {
        if (nameOf(p) !== 'a:p') continue
        const runs: Run[] = []
        for (const r of childrenOf(p)) {
          if (nameOf(r) !== 'a:r') continue
          const t = findChild(r, 'a:t')
          const text = t ? decodeNumericCharRefs(textOf(t)) : ''
          if (text === '') continue
          const run: Run = { text }
          const rPr = findChild(r, 'a:rPr')
          if (rPr) {
            const a = attrsOf(rPr)
            const sz = parseInt(a['sz'] ?? '', 10)
            // a:sz is in hundredths of a point
            if (Number.isFinite(sz) && sz > 0) run.sizeHalfPoints = Math.round(sz / 50)
            if (a['b'] === '1') run.bold = true
            const latin = attrsOf(findChild(rPr, 'a:latin') ?? {})['typeface']
            if (latin && !latin.startsWith('+')) run.font = latin
          }
          runs.push(run)
        }
        if (runs.length > 0) {
          const algn = attrsOf(findChild(p, 'a:pPr') ?? {})['algn']
          paras.push({
            runs,
            ...(algn === 'ctr' ? { align: 'center' as const } : {}),
          })
        }
      }
      if (paras.length > 0) out.push({ paras, readOnly: true })
    }
  }
  return out
}

/**
 * The paragraph's own empty line: Word keeps it beside a side-wrapped picture
 * (or under an invisible pict) and sizes it by the paragraph mark alone — the
 * anchored drawing run's w:sz does not count.
 */
/** generous single-line height (EMU) of the drawing paragraph: mark size x 1.3 x auto multiple */
function anchorFirstLineEmu(xml: string, ctx: BuildContext): number {
  const eff = resolveParagraphPropsXml(xml, resolverOf(ctx))
  const line = eff.spacing.line
  const mult = line?.rule === 'auto' ? Math.max(1, line.raw / 240) : 1
  return (eff.mark.sizeHalfPoints / 2) * 1.3 * mult * EMU_PER_PT
}

function anchorLineOf(xml: string, ctx: BuildContext): Block['anchorLine'] {
  let parsed: XNode[]
  try {
    parsed = xmlParser.parse(xml) as XNode[]
  } catch {
    return undefined
  }
  const pNode = parsed.find((n) => nameOf(n) === 'w:p')
  if (!pNode) return undefined
  const pPr = findChild(pNode, 'w:pPr')
  const styleId = pPr ? attrsOf(findChild(pPr, 'w:pStyle') ?? {})['w:val'] : undefined
  let format = pPr ? extractParaFormat(pPr) : undefined
  // the mark's own size (w:szCs for an rtl mark) sizes the empty line
  const mark = resolveParagraphProps(pPr, resolverOf(ctx)).mark
  if (mark.source.sizeHalfPoints === 'direct')
    format = { ...(format ?? {}), emptyRunSizeHalfPoints: mark.sizeHalfPoints }
  const markFont = emptyParaMarkFont(pNode, pPr, ctx.themeFonts, true)
  if (markFont) format = { ...(format ?? {}), emptyRunFontFamily: markFont }
  const clear = /<w:br\b[^>]*\bw:clear="(all|left|right)"/.exec(xml)?.[1] as
    'all' | 'left' | 'right' | undefined
  return {
    ...(styleId ? { styleId } : {}),
    ...(format ? { format } : {}),
    ...(clear ? { clear } : {}),
  }
}

/**
 * Anchored thin lines a text paragraph carries (fill-in blanks drawn as zero-height
 * wps lines next to "Party A:"). Word positions them from the column left and the
 * paragraph top regardless of the paragraph's indent; page/margin-relative anchors
 * stay out (they do not follow the paragraph).
 */
function anchoredRuleOverlays(xml: string, ctx: BuildContext): RuleOverlay[] {
  const out: RuleOverlay[] = []
  let eff: EffectivePPr | undefined
  for (const frag of topLevelDrawings(xml)) {
    if (!frag.includes('<wp:anchor') || !isThinRule(frag)) continue
    if (frag.includes('<pic:pic') || frag.includes('<w:txbxContent')) continue
    const meta = drawingAnchorMeta(frag)
    if (meta.offsetXEmu === undefined || meta.offsetYEmu === undefined) continue
    if ((meta.relH && meta.relH !== 'column') || (meta.relV && meta.relV !== 'paragraph')) continue
    eff ??= resolveParagraphPropsXml(xml, resolverOf(ctx))
    const display = ruleDisplayOf(frag)
    out.push({
      xPx: Math.round(meta.offsetXEmu / EMU_PER_PX - eff.indent.left / 15),
      yPx: Math.round((meta.offsetYEmu / EMU_PER_PX) * 100) / 100,
      widthPx: display.ruleWidthPx ?? Math.round((meta.extentXEmu ?? 0) / EMU_PER_PX),
      spaceBeforePx: Math.round((eff.spacing.before / 15) * 100) / 100,
      ...(display.ruleThicknessPx ? { thicknessPx: display.ruleThicknessPx } : {}),
      ...(display.ruleColorHex ? { colorHex: display.ruleColorHex } : {}),
    })
  }
  return out
}

/** anchor line of a stray textbox paragraph with the style chain's tab stops
 *  merged in (direct stops win per position, w:val=clear removes) — the
 *  display-only stray line has no style lookup of its own */
function strayAnchorLine(xml: string, ctx: BuildContext): Block['anchorLine'] {
  const line = anchorLineOf(xml, ctx)
  const style = line?.styleId ? ctx.styles.get(line.styleId)?.display : undefined
  if (!line || !style) return line
  const format = { ...(line.format ?? {}) }
  const styleStops = style.tabStops ?? []
  if (styleStops.length) {
    const direct = format.tabStops ?? []
    format.tabStops = [
      ...styleStops.filter((t) => !direct.some((d) => d.pos === t.pos)),
      ...direct.filter((t) => t.val !== 'clear'),
    ]
  }
  // stops are margin-relative: the tab grid needs the effective left indent,
  // style-inherited included
  if (format.indentLeft === undefined && style.indentLeftTwips !== undefined)
    format.indentLeft = style.indentLeftTwips
  return { ...line, format }
}

/** w:framePr sized frame (not a drop cap): the box Word lays the paragraph out in */
function frameBoxOf(pPr: XNode): ParaFrameBox | undefined {
  const framePr = findChild(pPr, 'w:framePr')
  if (!framePr) return undefined
  const a = attrsOf(framePr)
  if (a['w:dropCap']) return undefined
  const twips = (name: string): number | undefined => {
    const v = parseInt(a[name] ?? '', 10)
    return Number.isFinite(v) && v > 0 ? v : undefined
  }
  const out: ParaFrameBox = {}
  const w = twips('w:w')
  const h = twips('w:h')
  if (w) out.wTwips = w
  if (h) {
    out.hTwips = h
    if (a['w:hRule'] === 'exact') out.hRule = 'exact'
  }
  if (!w && !h) return undefined
  const hSpace = twips('w:hSpace')
  const vSpace = twips('w:vSpace')
  if (hSpace) out.hSpaceTwips = hSpace
  if (vSpace) out.vSpaceTwips = vSpace
  // the frame keeps the paragraph's own flow position only when anchored to
  // the text; page/margin frames carry absolute offsets this does not place
  if (a['w:vAnchor'] === 'text' && /^(around|auto|through|tight)$/.test(a['w:wrap'] ?? '')) {
    out.floatSide = a['w:xAlign'] === 'right' || a['w:xAlign'] === 'outside' ? 'right' : 'left'
  }
  return out
}

/** @param styleBidi w:bidi of the paragraph's style chain (only the direct flag is modeled) */
function extractParaFormat(
  pPr: XNode,
  theme?: ThemeColors | null,
  styleBidi?: boolean,
): ParaFormat | undefined {
  const format: ParaFormat = {}
  const bidiOwn = onOffOf(pPr, 'w:bidi')
  if (bidiOwn !== undefined) format.bidi = bidiOwn
  else if (styleBidi) format.bidiInherited = true
  const jc = attrsOf(findChild(pPr, 'w:jc') ?? {})['w:val']
  if (jc && JC_ALIGN[jc]) format.align = JC_ALIGN[jc]
  // Word quirk: in bidi paragraphs w:jc left/right are logical values (start/end); convert to visual direction
  if (
    (format.bidi || format.bidiInherited) &&
    (format.align === 'left' || format.align === 'right')
  ) {
    format.align = format.align === 'left' ? 'right' : 'left'
  }
  const spacing = findChild(pPr, 'w:spacing')
  if (spacing) {
    const attrs = attrsOf(spacing)
    const rule = (attrs['w:lineRule'] ?? 'auto') as 'auto' | 'atLeast' | 'exact'
    const line = lineTwipsOf(attrs['w:line'])
    if (line > 0) {
      format.lineRawTwips = line
      if (rule === 'auto') {
        format.lineSpacing = Math.round((line / 240) * 100) / 100
        format.lineRule = 'auto'
      } else {
        format.lineRule = rule
        // lineSpacing in 'auto' sense is not applicable for atLeast/exact, keep undefined
      }
    } else if (line === 0 && rule === 'atLeast') {
      // w:line="0" atLeast: layout no-op (natural line height) BUT it opts the
      // paragraph out of docGrid snapping (LO probe); keep the rule so the
      // renderer can tell it apart from an undeclared (snapping) paragraph
      format.lineRule = 'atLeast'
      format.lineRawTwips = 0
    }
    // autospacing=1: Word ignores the literal and uses its HTML auto value (14pt,
    // measured font-size independent; adjacent auto margins collapse, and they
    // collapse to 0 between two list items — the renderer applies those rules).
    // Tri-state: an explicit "0" overrides a style-chain auto. The literal is
    // still modeled so unchanged spacing round-trips byte-for-byte.
    const autoOf = (v: string | undefined): boolean | undefined =>
      v === undefined ? undefined : v === '1' || v === 'true'
    const autoBefore = autoOf(attrs['w:beforeAutospacing'])
    if (autoBefore !== undefined) format.spaceBeforeAuto = autoBefore
    const autoAfter = autoOf(attrs['w:afterAutospacing'])
    if (autoAfter !== undefined) format.spaceAfterAuto = autoAfter
    const before = parseInt(attrs['w:before'] ?? '', 10)
    if (before >= 0 && attrs['w:before'] !== undefined) format.spaceBefore = before
    const after = parseInt(attrs['w:after'] ?? '', 10)
    if (after >= 0 && attrs['w:after'] !== undefined) format.spaceAfter = after
  }
  const ind = findChild(pPr, 'w:ind')
  if (ind) {
    const { left, right, firstLine } = indentTwipsOf(ind)
    if (left !== undefined) format.indentLeft = left
    if (right !== undefined) format.indentRight = right
    if (firstLine !== undefined) format.indentFirstLine = firstLine
  }
  {
    // tri-state: an explicit w:val="0" must override a style-chain true
    const pbb = onOffOf(pPr, 'w:pageBreakBefore')
    if (pbb !== undefined) format.pageBreakBefore = pbb
    const kn = onOffOf(pPr, 'w:keepNext')
    if (kn !== undefined) format.keepNext = kn
    const kl = onOffOf(pPr, 'w:keepLines')
    if (kl !== undefined) format.keepLines = kl
    const sln = onOffOf(pPr, 'w:suppressLineNumbers')
    if (sln !== undefined) format.suppressLineNumbers = sln
  }
  unresolvedFlags(pPr, format)
  // snapToGrid: default ON; only store when explicitly set to OFF
  if (onOffOf(pPr, 'w:snapToGrid') === false) format.snapToGrid = false
  // widowControl: Word default is ON; tri-state so an explicit on overrides a
  // style chain that turns it off
  const wc = onOffOf(pPr, 'w:widowControl')
  if (wc !== undefined) format.widowControl = wc
  {
    // tri-state: an explicit w:val="0" must override a style-chain true (Word
    // honors the direct spacing again — deliberate blank-page/-1-page driver)
    const ctx = onOffOf(pPr, 'w:contextualSpacing')
    if (ctx !== undefined) format.contextualSpacing = ctx
  }
  const autoSpace = autoSpaceFlagsOf(pPr)
  if (autoSpace.de !== undefined) format.autoSpaceDE = autoSpace.de
  if (autoSpace.dn !== undefined) format.autoSpaceDN = autoSpace.dn
  const autoSpaceAll = autoSpaceMode(autoSpace.de, autoSpace.dn)
  if (autoSpaceAll !== undefined) format.autoSpace = autoSpaceAll
  const wordWrap = onOffOf(pPr, 'w:wordWrap')
  if (wordWrap !== undefined) {
    format.wordWrap = wordWrap
    format.wordWrapDirect = wordWrap
  }
  const overflowPunct = onOffOf(pPr, 'w:overflowPunct')
  if (overflowPunct !== undefined) {
    format.overflowPunct = overflowPunct
    format.overflowPunctDirect = overflowPunct
  }
  Object.assign(format, pPrOnlyFormat(pPr, theme))
  return Object.keys(format).length > 0 ? format : undefined
}

/** direct pPr flags read off the paragraph alone (the resolver does not carry them) */
function unresolvedFlags(pPr: XNode, format: ParaFormat): void {
  const sah = onOffOf(pPr, 'w:suppressAutoHyphens')
  if (sah !== undefined) format.suppressAutoHyphens = sah
  const mi = onOffOf(pPr, 'w:mirrorIndents')
  if (mi !== undefined) format.mirrorIndents = mi
  const ari = onOffOf(pPr, 'w:adjustRightInd')
  if (ari !== undefined) format.adjustRightInd = ari
  const collapsed = onOffOf(pPr, 'w15:collapsed')
  if (collapsed !== undefined) format.collapsed = collapsed
}

/** the w:pPr keys the resolver does not model (shading, borders, tab stops, frames, flow) */
function pPrOnlyFormat(pPr: XNode, theme?: ThemeColors | null): ParaFormat {
  const format: ParaFormat = {}
  const kinsoku = onOffOf(pPr, 'w:kinsoku')
  if (kinsoku !== undefined) format.kinsoku = kinsoku
  const topLinePunct = onOffOf(pPr, 'w:topLinePunct')
  if (topLinePunct !== undefined) format.topLinePunct = topLinePunct
  const textAlignment = attrsOf(findChild(pPr, 'w:textAlignment') ?? {})['w:val']
  if (textAlignment) format.textAlignment = textAlignment
  unresolvedFlags(pPr, format)
  const shd = findChild(pPr, 'w:shd')
  if (shd) {
    const fill = attrsOf(shd)['w:fill']
    if (fill && fill !== 'auto') format.shadingFill = stripHash(fill)
    // pattern shading (pctNN/stripes): white 20pt text on w:shd pct70 was
    // invisible with the fill-only read (real_run2/61 Font Cascade)
    const display = shdDisplayFill(shd, theme)
    if (display && display !== format.shadingFill) format.shadingDisplay = display
    if (!display) format.shadingClear = true
    const pattern = shdPatternOf(shd)
    if (pattern) format.shadingPattern = pattern
  }
  const sides = paraBorderSidesOf(pPr)
  if (sides) Object.assign(format, paraBordersOf(sides))
  const stops = tabStopsOf(pPr)
  if (stops) format.tabStops = stops
  const frameBox = frameBoxOf(pPr)
  if (frameBox) format.frameBox = frameBox
  // Drop cap: w:framePr w:dropCap="drop"|"margin"
  const framePr = findChild(pPr, 'w:framePr')
  if (framePr) {
    const dropCapVal = attrsOf(framePr)['w:dropCap']
    if (dropCapVal === 'drop' || dropCapVal === 'margin') {
      const lines = parseInt(attrsOf(framePr)['w:lines'] ?? '3', 10) || 3
      const hSpace = parseInt(attrsOf(framePr)['w:hSpace'] ?? '', 10)
      format.dropCap = {
        type: dropCapVal as 'drop' | 'margin',
        lines,
        ...(hSpace > 0 ? { hSpace } : {}),
      }
    } else {
      const frame = paraFrameOf(attrsOf(framePr))
      if (frame) format.frame = frame
    }
  }
  const flow = attrsOf(findChild(pPr, 'w:textDirection') ?? {})['w:val']
  if (flow === 'tbRl' || flow === 'tbRlV' || flow === 'btLr') format.textDirection = flow
  return format
}

/** positioned frame from w:framePr attributes; frames without a width are not modeled */
function paraFrameOf(a: Record<string, string>): ParaFrame | undefined {
  const num = (k: string) => {
    const n = parseInt(a[k] ?? '', 10)
    return Number.isFinite(n) ? n : undefined
  }
  const w = num('w:w')
  if (!w || w <= 0) return undefined
  const frame: ParaFrame = { wTwips: w, xTwips: num('w:x') ?? 0, yTwips: num('w:y') ?? 0 }
  const h = num('w:h')
  if (h && h > 0) {
    frame.hTwips = h
    frame.hRule = a['w:hRule'] === 'exact' ? 'exact' : 'atLeast'
  }
  const hAnchor = a['w:hAnchor']
  if (hAnchor === 'margin' || hAnchor === 'text') frame.hAnchor = hAnchor
  const vAnchor = a['w:vAnchor']
  if (vAnchor === 'margin' || vAnchor === 'text') frame.vAnchor = vAnchor
  const wrap = a['w:wrap']
  if (
    wrap === 'around' ||
    wrap === 'through' ||
    wrap === 'notBeside' ||
    wrap === 'auto' ||
    wrap === 'tight'
  )
    frame.wrap = wrap
  const hSpace = num('w:hSpace')
  if (hSpace) frame.hSpaceTwips = hSpace
  const vSpace = num('w:vSpace')
  if (vSpace) frame.vSpaceTwips = vSpace
  const xAlign = a['w:xAlign']
  if (
    xAlign === 'left' ||
    xAlign === 'center' ||
    xAlign === 'right' ||
    xAlign === 'inside' ||
    xAlign === 'outside'
  )
    frame.xAlign = xAlign
  const yAlign = a['w:yAlign']
  if (
    yAlign === 'top' ||
    yAlign === 'center' ||
    yAlign === 'bottom' ||
    yAlign === 'inside' ||
    yAlign === 'outside' ||
    yAlign === 'inline'
  )
    frame.yAlign = yAlign
  if (a['w:anchorLock'] === '1' || a['w:anchorLock'] === 'true') frame.anchorLock = true
  // PDF conversions omit the default page anchors and wrap=none. A width
  // alone is still an in-flow frame, even though its model offsets default to 0.
  if (
    num('w:x') != null &&
    num('w:y') != null &&
    !frame.hTwips &&
    !frame.hAnchor &&
    !frame.vAnchor &&
    !frame.wrap &&
    !frame.xAlign &&
    !frame.yAlign
  )
    frame.pagePositioned = true
  return frame
}

/**
 * Formatted result runs of a protected text-field paragraph (display only). The
 * field machinery is folded away by extractRuns (cached results keep their rPr,
 * so an italic journal title inside a citation stays italic). Only accepted when
 * the runs reproduce the visible text exactly: the editing commit compares the
 * rendered text against `visible`, so tabs/breaks (absent from plainText) fall
 * back to the plain string.
 */
const PARA_XML_RE = /^<w:p(?:\s[^>]*)?>([\s\S]*)<\/w:p>$/

/**
 * Paragraph marks inside field code are hidden in Word: the paragraphs show as
 * one under the last mark's properties. Blocks stay separate for saving; the
 * tail shows the joined result, the earlier ones render as nothing.
 */
function foldFieldCodeParagraphs(blocks: Block[], ctx: BuildContext): void {
  const paraInner = (block: Block): string | null => {
    if (block.type !== 'passthrough' || block.sdtShell || block.hidden) return null
    return PARA_XML_RE.exec(block.originalXml ?? '')?.[1] ?? null
  }
  for (let i = 0; i < blocks.length; i++) {
    const headInner = paraInner(blocks[i])
    if (headInner === null) continue
    let stack = fieldStackAfter(stripTextboxes(headInner), [])
    if (!markInsideFieldCode(stack)) continue
    let end = i
    while (markInsideFieldCode(stack) && end + 1 < blocks.length) {
      const inner = paraInner(blocks[end + 1])
      if (inner === null) break
      end++
      stack = fieldStackAfter(stripTextboxes(inner), stack)
    }
    if (markInsideFieldCode(stack)) continue
    const tail = blocks[end]
    const body = blocks
      .slice(i, end + 1)
      .map((b) => paraInner(b)!.replace(/^<w:pPr>[\s\S]*?<\/w:pPr>/, ''))
      .join('')
    const pPr = /^<w:pPr>[\s\S]*?<\/w:pPr>/.exec(paraInner(tail)!)?.[0] ?? ''
    const joined = `<w:p>${pPr}${body}</w:p>`
    const fieldDisplay = fieldDisplayOf(joined, ctx.styles, ctx.resolver)
    if (fieldDisplay?.kind === 'text') {
      const runs = fieldResultRuns(joined, ctx, fieldDisplay.left ?? '')
      if (runs) fieldDisplay.runs = runs
    }
    tail.fieldDisplay = fieldDisplay
    tail.previewText = previewText(joined)
    tail.label = fieldLabel(joined)
    for (let k = i; k < end; k++) {
      blocks[k].invisibleMarker = true
      delete blocks[k].fieldDisplay
    }
    i = end
  }
}

/** Run keys that are content or field machinery, not formatting a field result inherits */
const XE_INSTR_RE = /^\s*XE\s+(?:"([^"]*)"|(\S+))([\s\S]*)$/
/** an index entry run: its text, and the switches that follow it when it has any */
const xeRun = (xe: RegExpExecArray): Run => {
  const switches = (xe[3] ?? '').trim()
  return { text: '', xeTerm: xe[1] ?? xe[2], ...(switches ? { xeSwitches: switches } : {}) }
}
/** a table of authorities citation: everything after TA is kept as written */
/** the layout with the field it was read from, and the fit that field's sizes show */
function eqLayoutWithXml(
  layout: NonNullable<ReturnType<typeof eqLayoutOf>>,
  xml: string,
): EqLayout {
  const style = layout.kind === 'enclose' ? encloseStyleOf(xml, layout.a, layout.b) : undefined
  return { ...layout, ...(style ? { style } : {}), xml }
}

const TA_INSTR_RE = /^\s*TA\s+(\S[\s\S]*?)\s*$/
/** the direct bold / italic / underline of a field code run */
function instrRunFormat(node: XNode): Omit<FieldTextRun, 'text'> {
  const rPr = findChild(node, 'w:rPr')
  const on = (tag: string, bare: boolean): boolean => {
    const el = rPr && findChild(rPr, tag)
    if (!el) return false
    const val = attrsOf(el)['w:val']
    return val === undefined ? bare : !/^(?:0|false|none)$/.test(String(val))
  }
  return {
    ...(on('w:b', true) ? { bold: true } : {}),
    ...(on('w:i', true) ? { italic: true } : {}),
    ...(on('w:u', false) ? { underline: true } : {}),
  }
}

/** the long citation (\l "...") of a TA field in its formatted pieces; undefined when it is plain */
function taLongRuns(parts: FieldTextRun[]): FieldTextRun[] | undefined {
  const joined = parts.map((p) => p.text).join('')
  const open = /\\l\s+"/.exec(joined)
  if (!open) return undefined
  const from = open.index + open[0].length
  const to = joined.indexOf('"', from)
  if (to <= from) return undefined
  const out: FieldTextRun[] = []
  let at = 0
  for (const part of parts) {
    const text = part.text.slice(Math.max(0, from - at), Math.max(0, to - at))
    at += part.text.length
    if (!text) continue
    const last = out[out.length - 1]
    if (
      last &&
      !!last.bold === !!part.bold &&
      !!last.italic === !!part.italic &&
      !!last.underline === !!part.underline
    )
      last.text += text
    else out.push({ ...part, text })
  }
  return out.some((r) => r.bold || r.italic || r.underline) ? out : undefined
}

const TC_INSTR_RE = /^\s*TC\s+(\S[\s\S]*?)\s*$/
const REF_INSTR_RE = /^\s*REF\s+(?:"([^"]+)"|([^\s\\]+))/

const RESULT_FORMAT_SKIP = new Set([
  'text',
  'image',
  'math',
  'sym',
  'ruby',
  'eqLayout',
  'noteRef',
  'xeTerm',
  'taInstr',
  'taRuns',
  'tcInstr',
  'linkBegin',
  'linkEnd',
  'refField',
  'refInstr',
  'instrField',
  'fldBeginXml',
  'fldDirty',
  'fldLock',
  'sdtCheckboxXml',
  'commentIds',
  'ins',
  'del',
  'link',
])

function fieldResultRuns(xml: string, ctx: BuildContext, visible: string): FieldRun[] | null {
  let parsed: XNode[]
  try {
    parsed = xmlParser.parse(stripTextboxes(xml)) as XNode[]
  } catch {
    return null
  }
  const pNode = parsed.find((n) => nameOf(n) === 'w:p')
  if (!pNode) return null
  const runs: FieldRun[] = []
  for (const r of extractRuns(pNode, ctx)) {
    if (r.text === '' || r.vanish) continue
    const run: FieldRun = { text: r.text }
    if (r.bold !== undefined) run.bold = r.bold
    if (r.italic !== undefined) run.italic = r.italic
    if (r.underline) run.underline = true
    if (r.color) run.color = r.color
    if (r.sizeHalfPoints) run.sizeHalfPoints = r.sizeHalfPoints
    if (r.font) run.font = r.font
    if (r.fontAscii) run.fontAscii = r.fontAscii
    if (r.csFont) run.csFont = r.csFont
    if (r.effRtl) run.effRtl = true
    if (r.link) run.link = r.link
    if (r.styleId) run.styleId = r.styleId
    if (r.math) run.math = r.math
    runs.push(run)
  }
  // plainText trims the visible result: trim the run edges the same way
  while (runs.length > 0) {
    const first = runs[0]
    first.text = first.text.replace(/^\s+/, '')
    if (first.text !== '') break
    runs.shift()
  }
  while (runs.length > 0) {
    const last = runs[runs.length - 1]
    last.text = last.text.replace(/\s+$/, '')
    if (last.text !== '') break
    runs.pop()
  }
  if (runs.length === 0 || runs.map((r) => r.text).join('') !== visible) return null
  return runs
}

function extractRuns(
  pNode: XNode,
  ctx: BuildContext,
  mathFragments: string[] = [],
  rubyFragments: string[] = [],
  withImages = false,
  zoteroField?: ZoteroFieldParagraph,
  para?: ParaResolve,
  protectedFields?: ReadonlyMap<XNode, Run | null>,
): Run[] {
  const runs: Run[] = []
  let mathIndex = 0
  let mathParaDepth = 0
  let rubyIndex = 0
  const pStyleId = attrsOf(findChild(findChild(pNode, 'w:pPr') ?? {}, 'w:pStyle') ?? {})['w:val']
  const res = runResolveOf(ctx, pNode, para)
  // Comments are only tracked when the whole range lives inside this paragraph:
  // a regenerated paragraph can then re-emit its own markers, while ranges that
  // span paragraphs are left untouched (their runs get no commentIds).
  const starts = new Set<string>()
  const ends = new Set<string>()
  const collectRangeIds = (nodes: XNode[]) => {
    for (const node of nodes) {
      const name = nameOf(node)
      if (name === 'w:commentRangeStart' || name === 'w:commentRangeEnd') {
        const id = attrsOf(node)['w:id']
        if (id) (name === 'w:commentRangeStart' ? starts : ends).add(id)
      }
      collectRangeIds(childrenOf(node))
    }
  }
  collectRangeIds(childrenOf(pNode))
  const complete = new Set([...starts].filter((id) => ends.has(id)))
  let onMarks: Map<string, string[]> | undefined
  const markBookmarks = () =>
    (onMarks ??= hasDeepChild(pNode, new Set(['w:bookmarkStart']))
      ? noteMarkBookmarks(serializeXNode(pNode))
      : new Map())
  // the paragraph's SET / ASK fields Word has run, by their place among its rule fields
  let ranRules: Set<number> | undefined
  let ruleFields = 0
  const ruleHasRun = (nth: number) =>
    (ranRules ??= hasDeepChild(pNode, new Set(['w:bookmarkStart']))
      ? ranRuleFields(serializeXNode(pNode)).fields
      : new Set<number>()).has(nth)
  const activeComments = new Set<string>()
  type RevCtx = { ins?: RevisionInfo; del?: RevisionInfo }
  // inline field state: XE folds into Run.xeTerm, REF (cross-reference) into Run.refField
  let fieldDepth = zoteroField && zoteroField.part !== 'begin' ? 1 : 0
  let fieldInstr = zoteroField?.instruction ?? ''
  /** the outer field's code run by run, with each run's direct formatting */
  let fieldInstrRuns: FieldTextRun[] = []
  let fieldSeparated = zoteroField !== undefined && zoteroField.part !== 'begin'
  let fieldCached = ''
  // a mail-merge IF: the instruction with each nested MERGEFIELD operand as
  // «Name», or null once the field turns out not to be one
  let mergeIf: string | null = null
  let nestedInstr = ''
  let nestedSeparated = false
  let fieldNested = false
  let fieldCachedRuns: Run[] = []
  let fieldBeginRun: XNode | null = null
  /** the runs of the field being read, begin to end */
  let fieldRunNodes: XNode[] = []
  let fieldDirty = false
  let fieldLock = false
  const eqField = (instr: string) => (/^\s*EQ\b/i.test(instr) ? eqFieldToOmml(instr) : null)
  // formatting of the field result: the first cached run, else the field code's rPr
  const resultFormat = (): Partial<Run> => {
    let src: Run | null | undefined = fieldCachedRuns[0]
    if (!src && fieldBeginRun) {
      const rPr = findChild(fieldBeginRun, 'w:rPr')
      src = buildRun(
        { 'w:r': [...(rPr ? [rPr] : []), { 'w:t': [{ '#text': 'x' }] }] },
        undefined,
        ctx.themeColors,
        ctx.themeFonts,
        undefined,
        res,
        ctx.xmlSpacePreserve,
      )
    }
    if (!src) return {}
    return Object.fromEntries(Object.entries(src).filter(([k]) => !RESULT_FORMAT_SKIP.has(k)))
  }
  // reference-only comments (bare w:commentReference, LibreOffice style) anchor
  // on the nearest run; refs seen before any run attach to the next one
  let pendingRefIds: string[] = []
  const addCommentIds = (run: Run, ids: string[]) => {
    run.commentIds = [...new Set([...(run.commentIds ?? []), ...ids])].sort()
  }
  const pushRun = (run: Run, rev?: RevCtx) => {
    if (activeComments.size > 0) run.commentIds = [...activeComments].sort()
    if (pendingRefIds.length > 0) {
      addCommentIds(run, pendingRefIds)
      pendingRefIds = []
    }
    if (rev?.ins) run.ins = rev.ins
    if (rev?.del) run.del = rev.del
    runs.push(run)
  }
  const pushZoteroCachedRuns = (part: ZoteroFieldPart, rev?: RevCtx) => {
    const cachedRuns = fieldCachedRuns.length > 0 ? fieldCachedRuns : [{ text: fieldCached || ' ' }]
    const id = zoteroField?.id ?? ctx.nextZoteroFieldId ?? 1
    if (!zoteroField) ctx.nextZoteroFieldId = id + 1
    cachedRuns.forEach((cached, index) => {
      let runPart: ZoteroFieldPart = part
      if (part === 'single' && cachedRuns.length > 1) {
        runPart = index === 0 ? 'begin' : index === cachedRuns.length - 1 ? 'end' : 'inside'
      } else if (part === 'begin' && index > 0) runPart = 'inside'
      else if (part === 'end' && index < cachedRuns.length - 1) runPart = 'inside'
      pushRun(
        {
          ...cached,
          instrField: (zoteroField?.instruction ?? fieldInstr).trim(),
          zoteroFieldId: id,
          zoteroFieldPart: runPart,
        },
        rev,
      )
    })
  }
  const handleRun = (node: XNode, link: Run['link'] | undefined, rev?: RevCtx) => {
    const fldChar = findChild(node, 'w:fldChar')
    if (fieldDepth === 0) fieldRunNodes = []
    if (fldChar || fieldDepth > 0) fieldRunNodes.push(node)
    if (fldChar) {
      const type = attrsOf(fldChar)['w:fldCharType']
      if (type === 'begin') {
        fieldDepth++
        if (fieldDepth === 2) {
          fieldNested = true
          nestedInstr = ''
          nestedSeparated = false
          if (fieldSeparated) mergeIf = null
        } else if (fieldDepth > 2) mergeIf = null
        if (fieldDepth === 1) {
          fieldNested = false
          fieldInstr = ''
          fieldInstrRuns = []
          mergeIf = ''
          fieldSeparated = false
          fieldCached = ''
          fieldCachedRuns = []
          fieldBeginRun = node
          fieldDirty = /^(?:true|1)$/.test(String(attrsOf(fldChar)['w:dirty'] ?? ''))
          fieldLock = /^(?:true|1)$/.test(String(attrsOf(fldChar)['w:fldLock'] ?? ''))
        }
      } else if (type === 'separate') {
        if (fieldDepth === 1) fieldSeparated = true
        else if (fieldDepth === 2) nestedSeparated = true
      } else if (type === 'end') {
        fieldDepth = Math.max(0, fieldDepth - 1)
        if (fieldDepth === 1 && mergeIf !== null) {
          const name = bareMergeFieldName(nestedInstr)
          mergeIf = name === null ? null : `${mergeIf}«${name}»`
        }
        if (fieldDepth === 0) {
          let merge: RegExpExecArray | null
          const xe = XE_INSTR_RE.exec(fieldInstr)
          const ta = TA_INSTR_RE.exec(fieldInstr)
          const tc = TC_INSTR_RE.exec(fieldInstr)
          const ref = REF_INSTR_RE.exec(fieldInstr)
          const hyper = convertibleHyperlink(fieldInstr)
          const linkMark = LINK_MARK_INSTR_RE.exec(fieldInstr)
          if (linkMark) {
            pushRun(
              linkMark[1] === 'END'
                ? { text: '', xeTerm: '', linkEnd: true }
                : {
                    text: '',
                    xeTerm: '',
                    linkBegin: linkMark[2] ?? '',
                    ...(fieldLock ? { fldLock: true } : {}),
                  },
              rev,
            )
          } else if (xe) pushRun(xeRun(xe), rev)
          else if (ta) {
            const taRuns = taLongRuns(fieldInstrRuns)
            pushRun({ text: '', xeTerm: '', taInstr: ta[1], ...(taRuns ? { taRuns } : {}) }, rev)
          } else if (tc) pushRun({ text: '', xeTerm: '', tcInstr: tc[1] }, rev)
          else if (ref) {
            const name = ref[1] ?? ref[2]
            pushRun(
              {
                text: fieldCached || name,
                refField: name,
                refInstr: fieldInstr,
                ...(fieldDirty ? { fldDirty: true } : {}),
                ...(fieldLock ? { fldLock: true } : {}),
              },
              rev,
            )
          } else if (hyper) {
            // fold the field into plain link runs (the cached result keeps its
            // formatting); regeneration emits w:hyperlink + a fresh rel
            const linkVal: Run['link'] = {
              href: hyper.href,
              ...(hyper.tooltip ? { tooltip: hyper.tooltip } : {}),
            }
            if (fieldCachedRuns.length > 0) {
              for (const cached of fieldCachedRuns) pushRun({ ...cached, link: linkVal }, rev)
            } else pushRun({ text: hyper.href, link: linkVal }, rev)
          } else if (/^\s*FORMCHECKBOX\s*$/.test(fieldInstr)) {
            // Legacy checkbox form field: no cached result — Word draws the box
            // from ffData. Display a glyph; write the begin run back verbatim.
            const state = checkboxStateOf(fieldBeginRun)
            if (state) {
              const glyph = state.checked ? '☒' : '☐'
              // sizeAuto boxes take the field's own rPr (the begin run): an
              // unformatted glyph would lay at the paragraph default size
              const rPr = findChild(fieldBeginRun!, 'w:rPr')
              const glyphRun = buildRun(
                { 'w:r': [...(rPr ? [rPr] : []), { 'w:t': [{ '#text': glyph }] }] },
                link,
                ctx.themeColors,
                ctx.themeFonts,
                undefined,
                res,
                ctx.xmlSpacePreserve,
              )
              pushRun(
                {
                  ...(glyphRun ?? { text: glyph }),
                  instrField: 'FORMCHECKBOX',
                  fldBeginXml: serializeXNode(fieldBeginRun!),
                },
                rev,
              )
            }
          } else if (ZOTERO_INLINE_FIELD_RE.test(fieldInstr)) {
            if (zoteroField) pushZoteroCachedRuns(zoteroField.part, rev)
            else pushZoteroCachedRuns('single', rev)
          } else if (!fieldNested && CITATION_FIELD_RE.test(fieldInstr)) {
            // the cached result keeps its runs (an italic title), as a Zotero citation's does
            pushZoteroCachedRuns('single', rev)
          } else if ((merge = MERGEFIELD_INSTR_RE.exec(fieldInstr))) {
            // Mail merge: Word fills the result in from a data source, so an
            // unmerged main document caches nothing. Show the guillemet
            // placeholder Word uses instead of an empty run; the value is not
            // dirtied because only the merge itself can supply it.
            pushRun(
              {
                ...resultFormat(),
                text: fieldCached || `«${merge[1] ?? merge[2]}»`,
                instrField: fieldInstr.trim(),
                ...(fieldDirty ? { fldDirty: true } : {}),
                ...(fieldLock ? { fldLock: true } : {}),
                ...(link ? { link } : {}),
              },
              rev,
            )
          } else if (mergeIf !== null && MERGE_RULE_INSTR_RE.test(mergeIf)) {
            pushRun(
              {
                ...resultFormat(),
                text: fieldCached || (/^\s*IF\b/.test(mergeIf) ? ' ' : NO_FIELD_RESULT),
                instrField: mergeIf.trim(),
                ...(fieldDirty ? { fldDirty: true } : {}),
                ...(fieldLock ? { fldLock: true } : {}),
                ...(link ? { link } : {}),
              },
              rev,
            )
          } else if (!fieldNested && MERGE_CONTROL_FIELD_RE.test(fieldInstr)) {
            const held = ruleHasRun(ruleFields++)
            pushRun(
              {
                ...resultFormat(),
                text: held ? NO_FIELD_RESULT : fieldCached || NO_FIELD_RESULT,
                ...(held ? { fldBookmarkText: fieldCached } : {}),
                instrField: fieldInstr.trim(),
                ...(link ? { link } : {}),
              },
              rev,
            )
          } else if (
            SIMPLE_INLINE_FIELD_RE.test(fieldInstr) ||
            // a table formula; one built from other fields keeps its runs as they are
            (!fieldNested && FORMULA_FIELD_RE.test(fieldInstr))
          ) {
            // an unformatted result run would drop to the paragraph default size
            pushRun(
              {
                ...resultFormat(),
                text: fieldCached || ' ',
                instrField: fieldInstr.trim(),
                ...(fieldDirty ? { fldDirty: true } : {}),
                ...(fieldLock ? { fldLock: true } : {}),
                ...(link ? { link } : {}),
              },
              rev,
            )
          } else if (eqLayoutOf(fieldInstr)) {
            // enclosed or combined characters: the field's own runs save as they are
            const layout = eqLayoutOf(fieldInstr)!
            pushRun(
              {
                ...resultFormat(),
                text: layout.kind === 'enclose' ? layout.b : layout.a + layout.b,
                eqLayout: eqLayoutWithXml(layout, fieldRunNodes.map(serializeXNode).join('')),
              },
              rev,
            )
          } else if (eqField(fieldInstr)) {
            const eq = eqField(fieldInstr)!
            pushRun({ ...resultFormat(), text: eq.text, math: { omml: eq.omml } }, rev)
          } else if (fieldInstr.trim() === '') {
            // an instruction-less field (genoffice#2099 left citations this way)
            // keeps its result as an empty-instruction run, not a passthrough
            pushRun(
              {
                ...resultFormat(),
                text: fieldCached || ' ',
                instrField: '',
                ...(link ? { link } : {}),
              },
              rev,
            )
          } else if (fieldCachedRuns.length > 0) {
            // any other field (HYPERLINK with switches, ASK / FILLIN, the
            // mail-merge control fields NEXT / SKIPIF...): the cached result is
            // still the visible text — keep it as plain runs. Body paragraphs
            // with these fields stay on the passthrough path (onlyXeFields
            // rejects them), so this only feeds display-only contexts such as
            // table cells and textbox content.
            for (const cached of fieldCachedRuns) pushRun(cached, rev)
          }
          fieldInstr = ''
          fieldSeparated = false
          fieldCached = ''
          fieldCachedRuns = []
          fieldBeginRun = null
        }
      }
      return
    }
    if (fieldDepth > 0) {
      // keep the fragment index aligned even for ruby inside a field cache
      if (findChild(node, 'w:ruby')) rubyIndex++
      // the instruction of a tracked-deleted field arrives as w:delInstrText
      const instr = findChild(node, 'w:instrText') ?? findChild(node, 'w:delInstrText')
      if (instr) {
        const text = textOf(instr)
        fieldInstr += text
        if (fieldDepth === 1) {
          fieldInstrRuns.push({ text, ...instrRunFormat(node) })
          if (mergeIf !== null) mergeIf = /[«»]/.test(text) ? null : mergeIf + text
        } else if (fieldDepth === 2 && !nestedSeparated) nestedInstr += text
      } else if (fieldSeparated && fieldDepth === 1) {
        // REF/HYPERLINK cached result is the display text; other fields' caches are dropped
        const cached = buildRun(
          node,
          link,
          ctx.themeColors,
          ctx.themeFonts,
          undefined,
          res,
          ctx.xmlSpacePreserve,
        )
        for (const piece of cached ? symbolFallbackRuns(cached) : []) {
          // a result folded into one run keeps the face but not sym: it carries the codes themselves
          fieldCached += symbolStandIns.has(piece)
            ? String.fromCodePoint(parseInt(piece.sym!.char, 16))
            : piece.text
          fieldCachedRuns.push(piece)
        }
      }
      return
    }
    const rubyNode = findChild(node, 'w:ruby')
    if (rubyNode) {
      const xml = rubyFragments[rubyIndex++]
      const base = rubyPartText(rubyNode, 'w:rubyBase')
      const rt = rubyPartText(rubyNode, 'w:rt')
      // no fragment (textbox paths): degrade to the base characters
      if (base) pushRun(xml ? { text: base, ruby: { rt, xml } } : { text: base }, rev)
      return
    }
    const noteRefNode =
      findChild(node, 'w:footnoteReference') ?? findChild(node, 'w:endnoteReference')
    if (noteRefNode) {
      const kind = nameOf(noteRefNode) === 'w:footnoteReference' ? 'footnote' : 'endnote'
      const id = attrsOf(noteRefNode)['w:id']
      if (id) {
        const num = ctx.noteNumbers.get(`${kind}:${id}`)
        const numFmt = ctx.noteNumFmts?.get(`${kind}:${id}`)
        const bookmarks = markBookmarks().get(`${kind}:${id}`)
        // the marker's rPr rides along verbatim (rStyle FootnoteReference, the
        // fonts, the size): the run skips buildRun, so without this the
        // properties exist nowhere and any edit to the paragraph restyles the
        // marker to a bare superscript
        const markerRPr = findChild(node, 'w:rPr')
        const custom = /^(?:1|true|on)$/.test(attrsOf(noteRefNode)['w:customMarkFollows'] ?? '')
        const customMark = custom
          ? childrenOf(node)
              .filter((c) => nameOf(c) === 'w:t')
              .map((c) => decodeNumericCharRefs(textOf(c)))
              .join('')
          : undefined
        pushRun(
          {
            text: customMark ?? String(num ?? '*'),
            noteRef: {
              kind,
              id,
              ...(customMark !== undefined ? { customMark } : {}),
              ...(numFmt && customMark === undefined ? { numFmt } : {}),
              ...(bookmarks ? { bookmarks } : {}),
            },
            ...(markerRPr ? { rawRPr: serializeXNode(markerRPr) } : {}),
          },
          rev,
        )
        return
      }
    }
    const commentRef = findChild(node, 'w:commentReference')
    if (commentRef) {
      const id = attrsOf(commentRef)['w:id']
      if (id && ctx.referenceOnlyComments?.has(id)) {
        const prev = runs[runs.length - 1]
        if (prev) addCommentIds(prev, [id])
        else pendingRefIds.push(id)
      }
    }
    // Run.image is singular: a run carrying several drawings/picts must split
    // into one run per picture, or every picture past the first is dropped —
    // and permanently lost from the file once the paragraph is edited
    const nodes = (
      withImages &&
      childrenOf(node).filter((c) => IMAGE_RUN_CHILDREN.has(nameOf(c) ?? '')).length > 1
        ? splitImageRun(node)
        : [node]
    ).flatMap(splitSymRun)
    for (const part of nodes) {
      const run = buildRun(
        part,
        link,
        ctx.themeColors,
        ctx.themeFonts,
        // a part without pictures has no media map, but its VML rules
        // (image runs without media) must still be modelled
        withImages ? (ctx.mediaByRid ?? NO_MEDIA) : undefined,
        res,
        ctx.xmlSpacePreserve,
        ctx.vmlShapeTypes,
        withImages ? ctx.oleMathByRid : undefined,
      )
      if (run) {
        if (run.image) {
          // a header or footer part reads its pictures with a media map of its own relationships
          const partRels = ctx.mediaByRid ? hfMediaRels.get(ctx.mediaByRid) : undefined
          const hyperlink = pictureHyperlinkOf(run.image.xml, partRels ?? ctx.rels)
          if (hyperlink) run.image.hyperlink = hyperlink
        }
        // only a w:rtl run reads the cs slot, and it does so for all its text
        // (Latin included); without it Word lays even Arabic text in the
        // ascii/hAnsi face at w:sz
        if (!run.csFont && run.cs) {
          const cs = inheritedCsFont(run.styleId, pStyleId, ctx)
          if (cs) run.csFont = cs
        }
        for (const piece of symbolFallbackRuns(run)) pushRun(piece, rev)
      }
    }
  }
  // w:fldSimple carrying an instruction the complex-field path folds (XE,
  // REF, simple inline fields) becomes the same run, so the paragraph stays
  // editable and the field survives regeneration; other instructions keep
  // their cached result as plain runs
  const foldSimpleField = (node: XNode, link: Run['link'] | undefined, rev?: RevCtx) => {
    const instr = decodeNumericCharRefs(String(attrsOf(node)['w:instr'] ?? ''))
    const xe = XE_INSTR_RE.exec(instr)
    const ta = TA_INSTR_RE.exec(instr)
    const tc = TC_INSTR_RE.exec(instr)
    const ref = REF_INSTR_RE.exec(instr)
    const merge = MERGEFIELD_INSTR_RE.exec(instr)
    if (!xe && !ta && !tc && !ref && !merge && !SIMPLE_INLINE_FIELD_RE.test(instr)) {
      walk(childrenOf(node), link, rev)
      return
    }
    const first = runs.length
    walk(childrenOf(node), link, rev)
    const cached = runs.splice(first)
    const text = cached.map((r) => r.text).join('')
    const format = cached[0]
      ? Object.fromEntries(Object.entries(cached[0]).filter(([k]) => !RESULT_FORMAT_SKIP.has(k)))
      : {}
    const dirty = /^(?:true|1)$/.test(String(attrsOf(node)['w:dirty'] ?? ''))
    const locked = /^(?:true|1)$/.test(String(attrsOf(node)['w:fldLock'] ?? ''))
    if (xe) pushRun(xeRun(xe), rev)
    else if (ta) pushRun({ text: '', xeTerm: '', taInstr: ta[1] }, rev)
    else if (tc) pushRun({ text: '', xeTerm: '', tcInstr: tc[1] }, rev)
    else if (ref) {
      const name = ref[1] ?? ref[2]
      pushRun(
        {
          ...format,
          text: text || name,
          refField: name,
          refInstr: ` ${instr.trim()} `,
          ...(dirty ? { fldDirty: true } : {}),
          ...(locked ? { fldLock: true } : {}),
          ...(link ? { link } : {}),
        },
        rev,
      )
    } else if (merge) {
      pushRun(
        {
          ...format,
          text: text || `«${merge[1] ?? merge[2]}»`,
          instrField: instr.trim(),
          ...(dirty ? { fldDirty: true } : {}),
          ...(locked ? { fldLock: true } : {}),
          ...(link ? { link } : {}),
        },
        rev,
      )
    } else {
      pushRun(
        {
          ...format,
          text: text || ' ',
          instrField: instr.trim(),
          ...(dirty ? { fldDirty: true } : {}),
          ...(locked ? { fldLock: true } : {}),
          ...(link ? { link } : {}),
        },
        rev,
      )
    }
  }
  const walk = (nodes: XNode[], link?: Run['link'], rev?: RevCtx) => {
    for (const node of nodes) {
      const field = protectedFields?.get(node)
      if (field !== undefined) {
        if (field) pushRun(field, rev)
        continue
      }
      const name = nameOf(node)
      if (name === 'w:commentRangeStart' || name === 'w:commentRangeEnd') {
        const id = attrsOf(node)['w:id']
        if (id && complete.has(id)) {
          if (name === 'w:commentRangeStart') activeComments.add(id)
          else activeComments.delete(id)
        }
      } else if (
        ctx.linkSourceBookmarks &&
        (name === 'w:bookmarkStart' || name === 'w:bookmarkEnd')
      ) {
        const range = ctx.linkSourceBookmarks.get(attrsOf(node)['w:id'] ?? '')
        if (range)
          runs.push({
            text: '',
            xeTerm: '',
            rangeMark: { name: range, ...(name === 'w:bookmarkEnd' ? { end: true as const } : {}) },
          })
      } else if (name === 'w:ins' || name === 'w:del') {
        const attrs = attrsOf(node)
        const info: RevisionInfo = { author: attrs['w:author'] ?? '' }
        if (attrs['w:date']) info.date = attrs['w:date']
        if (attrs['w16du:dateUtc']) info.dateUtc = attrs['w16du:dateUtc']
        if (attrs['w:id']) info.id = attrs['w:id']
        const next: RevCtx = name === 'w:ins' ? { ...rev, ins: info } : { ...rev, del: info }
        walk(childrenOf(node), link, next)
      } else if (name === 'w:moveFromRangeStart' || name === 'w:moveToRangeStart') {
        const attrs = attrsOf(node)
        const open = (ctx.openMoves ??= [])
        open.push({
          id: attrs['w:id'] ?? '',
          name: attrs['w:name'] ?? `move${attrs['w:id'] ?? ''}`,
          side: name === 'w:moveFromRangeStart' ? 'from' : 'to',
        })
      } else if (name === 'w:moveFromRangeEnd' || name === 'w:moveToRangeEnd') {
        const id = attrsOf(node)['w:id'] ?? ''
        const open = ctx.openMoves ?? []
        const at = open.map((m) => m.id).lastIndexOf(id)
        if (at >= 0) open.splice(at, 1)
      } else if (name === 'w:moveFrom' || name === 'w:moveTo') {
        // moveFrom is a deletion at the source, moveTo an insertion at the
        // destination; the shared range name pairs them for accept / reject
        const attrs = attrsOf(node)
        const info: RevisionInfo = { author: attrs['w:author'] ?? '' }
        if (attrs['w:date']) info.date = attrs['w:date']
        if (attrs['w16du:dateUtc']) info.dateUtc = attrs['w16du:dateUtc']
        if (attrs['w:id']) info.id = attrs['w:id']
        const side = name === 'w:moveFrom' ? 'from' : 'to'
        const range = [...(ctx.openMoves ?? [])].reverse().find((m) => m.side === side)
        info.move = range?.name ?? attrs['w:name'] ?? `move${attrs['w:id'] ?? ''}`
        const next: RevCtx = side === 'from' ? { ...rev, del: info } : { ...rev, ins: info }
        walk(childrenOf(node), link, next)
      } else if (name === 'w:r') {
        handleRun(node, link, rev)
      } else if (name === 'm:oMath' || (protectedFields && name === 'm:oMathPara')) {
        // atomic inline formula; the raw fragment saves verbatim on regeneration
        const omml = mathFragments[mathIndex++]
        if (omml) {
          const sz = parseInt(tagAttr(omml, 'w:sz', 'w:val') ?? '', 10)
          pushRun(
            {
              text: mathTokens(omml).join(''),
              math: {
                omml,
                ...(mathParaDepth > 0 || name === 'm:oMathPara' ? { display: true } : {}),
                ...(ommlEndsWithBreak(omml) ? { breakAfter: true } : {}),
              },
              ...(Number.isFinite(sz) ? { sizeHalfPoints: Math.max(1, sz) } : {}),
            },
            rev,
          )
        }
      } else if (name === 'w:hyperlink') {
        const attrs = attrsOf(node)
        const rId = attrs['r:id']
        const anchor = attrs['w:anchor']
        const tooltip = attrs['w:tooltip']
        const href = rId
          ? `${ctx.rels.get(rId)?.target ?? ''}${anchor ? `#${anchor}` : ''}`
          : anchor
            ? `#${anchor}`
            : ''
        const first = runs.length
        const history = attrs['w:history']
        const targetFrame = attrs['w:tgtFrame']
        const docLocation = attrs['w:docLocation']
        walk(
          childrenOf(node),
          {
            href,
            rId,
            ...(rId && anchor !== undefined ? { anchor } : {}),
            ...(rId && history !== undefined ? { history } : {}),
            ...(targetFrame !== undefined ? { targetFrame } : {}),
            ...(docLocation !== undefined ? { docLocation } : {}),
            ...(tooltip ? { tooltip } : {}),
          },
          rev,
        )
        // Word paints a bookmark link only through its character style: an
        // unstyled run (TOC entries under \h) keeps the paragraph's ink
        if (!rId && anchor) {
          for (const run of runs.slice(first)) {
            if (run.link && !run.styleId) run.link = { ...run.link, plain: true }
          }
        }
      } else if (name === 'w:sdt' && sdtCheckboxControl(node)) {
        // one glyph run per control, whatever the content held; the state, not
        // the file's text, picks the glyph, as Word does when it draws the box
        const control = sdtCheckboxControl(node)!
        const first = runs.length
        walk(childrenOf(node), link, rev)
        const base = runs.slice(first).find((r) => r.text.trim() !== '') ?? runs[first]
        runs.length = first
        pushRun({ ...(base ?? {}), text: control.glyph, sdtCheckboxXml: control.sdtPrXml }, rev)
      } else if (
        name === 'w:smartTag' ||
        name === 'w:customXml' ||
        name === 'w:sdt' ||
        name === 'w:sdtContent' ||
        name === 'w:dir' ||
        name === 'w:bdo'
      ) {
        walk(childrenOf(node), link, rev)
      } else if (name === 'm:oMathPara') {
        // display equation inside a cell paragraph: its m:oMath runs flag
        // display so the wrapper regenerates and the renderer uses display style
        mathParaDepth++
        walk(childrenOf(node), link, rev)
        mathParaDepth--
      } else if (name === 'w:fldSimple') {
        // single-element field form: the children are the cached result runs
        // (Word shows them until the field refreshes) — MERGEFIELD address
        // labels, DATE stamps... Dropping them blanks mail-merge documents.
        // Skip only inside an enclosing complex field's instruction phase.
        if (fieldDepth === 0) foldSimpleField(node, link, rev)
        else if (fieldSeparated) walk(childrenOf(node), link, rev)
      } else if (name === 'w:br') {
        // Word honors a <w:br> sitting outside any <w:r> (direct child of w:p / w:ins)
        pushRun({ text: breakCharOf(attrsOf(node)) }, rev)
      }
    }
  }
  walk(childrenOf(pNode))
  if (zoteroField && fieldDepth > 0 && zoteroField.part !== 'end') {
    pushZoteroCachedRuns(zoteroField.part)
  } else if (fieldDepth > 0 && fieldSeparated) {
    // a field whose result runs on into the next paragraph (BIBLIOGRAPHY) has no
    // fldChar end here; Word still shows the cached result of this paragraph
    for (const cached of fieldCachedRuns) pushRun(cached)
  }
  return mergeRuns(runs)
}

/** Word probe (2026-09-03): a literal newline inside w:t renders as one space
 *  (never a line break); without xml:space="preserve" in scope Word also drops
 *  the element's leading/trailing whitespace and shows a literal tab as a space */
function wtText(raw: string, preserve: boolean): string {
  const text = raw.replace(/\r\n?|\n/g, ' ')
  return preserve ? text : text.replace(/^[ \t]+|[ \t]+$/g, '').replace(/\t/g, ' ')
}

const NO_MEDIA: ReadonlyMap<string, string> = new Map()

const TEXT_EFFECTS = ['outline', 'emboss', 'imprint', 'shadow'] as const

function buildRun(
  rNode: XNode,
  link: Run['link'] | undefined,
  theme: ThemeColors | null | undefined,
  themeFonts: ThemeFonts | null | undefined,
  mediaByRid: ReadonlyMap<string, string> | undefined,
  res: RunResolve,
  partPreserve?: boolean,
  vmlShapeTypes?: ReadonlyMap<string, Record<string, string>>,
  oleMathByRid?: ReadonlyMap<string, string>,
): Run | null {
  let text = ''
  let sym: (Run['sym'] & { glyph: string }) | null | undefined
  for (const child of childrenOf(rNode)) {
    const name = nameOf(child)
    if (name === 'w:t' || name === 'w:delText') {
      const own = attrsOf(child)['xml:space']
      text += wtText(
        decodeNumericCharRefs(textOf(child)),
        own === 'preserve' || (own === undefined && partPreserve === true),
      )
    } else if (name === 'w:tab' || name === 'w:ptab') text += '\t'
    // In-paragraph page breaks (w:br w:type="page") are encoded as \f and preserved; column/soft breaks become \n
    else if (name === 'w:br') text += breakCharOf(attrsOf(child))
    else if (name === 'w:cr') text += '\n'
    else if (name === 'w:noBreakHyphen') text += '\u2011'
    else if (name === 'w:softHyphen') text += '\u00ad'
    else if (name === 'w:sym') {
      const a = attrsOf(child)
      const glyph = symbolGlyph(a['w:font'] ?? '', a['w:char'] ?? '')
      if (glyph !== null) {
        text += glyph
        sym = sym === undefined ? { font: a['w:font'] ?? '', char: a['w:char']!, glyph } : null
      }
    }
  }
  let image: Run['image']
  let oleMath: { omml: string; oleXml: string; oleProgId: string } | undefined
  if (mediaByRid) {
    // Word wraps modern drawings in mc:AlternateContent (Choice + VML twin)
    const choice = findChild(findChild(rNode, 'mc:AlternateContent') ?? {}, 'mc:Choice')
    const drawing = findChild(rNode, 'w:drawing') ?? (choice && findChild(choice, 'w:drawing'))
    if (drawing) {
      const drawingXml = serializeXNode(drawing)
      // a picture that is embedded and linked shows its own bytes; the link only names the file
      const linkRId = /<a:blip[^>]*\br:link\s*=\s*["']([^"']+)["']/.exec(drawingXml)?.[1]
      const rId = /<a:blip[^>]*\br:embed\s*=\s*["']([^"']+)["']/.exec(drawingXml)?.[1] ?? linkRId
      const dataUrl = rId ? mediaByRid.get(rId) : undefined
      if (dataUrl) {
        image = { dataUrl, xml: drawingXml }
        const linkTarget = linkRId ? mediaByRid.get(linkRId) : undefined
        if (linkTarget && !linkTarget.startsWith('data:')) image.linkTarget = linkTarget
        const svgRId = svgBlipRIdOf(drawingXml)
        const vectorUrl = svgRId ? mediaByRid.get(svgRId) : undefined
        if (vectorUrl) image.vectorUrl = vectorUrl
        const layers = groupPictureLayers(drawing, mediaByRid)
        if (layers) image.layers = layers
        else {
          const effects = blipEffectsOf(drawingXml, theme)
          if (effects) image.effects = effects
          const fillRect = blipFillRectOf(drawingXml)
          if (fillRect) image.fillRect = fillRect
          if (rId && metafileRIds.get(mediaByRid)?.has(rId)) image.metafile = true
        }
        const extentTag = /<wp:extent[^>]*\/?>/.exec(drawingXml)?.[0] ?? ''
        const cx = Number(/\bcx\s*=\s*["'](\d+)["']/.exec(extentTag)?.[1] ?? NaN)
        const cy = Number(/\bcy\s*=\s*["'](\d+)["']/.exec(extentTag)?.[1] ?? NaN)
        if (cx > 0) image.widthPx = emuToPx(cx)
        if (cy > 0) image.heightPx = emuToPx(cy)
        const border = picBorderOf(drawingXml)
        if (border) image.border = border
        const xf = picTransformOf(drawingXml)
        if (xf.rotDeg !== undefined) image.rotDeg = xf.rotDeg
        if (xf.flipH) image.flipH = true
        if (xf.flipV) image.flipV = true
        const effect = inlineEffectExtentPx(drawingXml)
        if (effect.top) image.effectTopPx = effect.top
        if (effect.bottom) image.effectBottomPx = effect.bottom
        // anchored (floating) picture kept as a run image: carry the wrap kind
        // and anchor offsets so the editor can float it instead of inlining
        Object.assign(image, runPictureAnchorOf(drawingXml))
      }
    }
    // legacy VML picture (w:pict + v:imagedata, Word 2003 era / stamps) or an
    // inline OLE embed (w:object, whose preview is also a v:imagedata): same
    // run-level image treatment; the fragment round-trips verbatim on save
    if (!image) {
      // a run can carry several (an empty w:pict next to the real w:object):
      // take the first with a resolvable preview picture
      const picts = [
        findChild(rNode, 'w:pict'),
        findChild(rNode, 'w:object'),
        ...(choice ? [findChild(choice, 'w:pict'), findChild(choice, 'w:object')] : []),
      ].filter((n): n is XNode => n !== undefined)
      for (const pict of picts) {
        const pictXml = serializeXNode(pict)
        // MathType / Equation Editor OLE embed whose MTEF stream decoded to OMML:
        // render as native vector math while carrying the original <w:object> for
        // byte-preserving round-trip on save.
        if (nameOf(pict) === 'w:object' && oleMathByRid && text === '') {
          const oleTarget = oleMathTargetOf(pictXml)
          const omml = oleTarget ? oleMathByRid.get(oleTarget.rId) : undefined
          if (omml) {
            oleMath = { omml, oleXml: pictXml, oleProgId: oleTarget!.progId }
            break
          }
        }
        const rId = /<v:imagedata[^>]*r:id="([^"]+)"/.exec(pictXml)?.[1]
        const dataUrl = rId ? mediaByRid.get(rId) : undefined
        if (dataUrl) {
          image = { dataUrl, xml: pictXml }
          const style = /<v:shape [^>]*style="([^"]*)"/.exec(pictXml)?.[1] ?? ''
          const w = parseFloat(/(?:^|;)width:([\d.]+)pt/.exec(style)?.[1] ?? '')
          const h = parseFloat(/(?:^|;)height:([\d.]+)pt/.exec(style)?.[1] ?? '')
          // w:object declares its size in twips when the v:shape style is absent
          const objAttrs = /<w:object\b[^>]*>/.exec(pictXml)?.[0] ?? ''
          const wTw = parseInt(/w:dxaOrig="(\d+)"/.exec(objAttrs)?.[1] ?? '', 10)
          const hTw = parseInt(/w:dyaOrig="(\d+)"/.exec(objAttrs)?.[1] ?? '', 10)
          if (w > 0) image.widthPx = Math.round((w / 72) * 96)
          else if (wTw > 0) image.widthPx = Math.round(wTw / 15)
          if (h > 0) image.heightPx = Math.round((h / 72) * 96)
          else if (hTw > 0) image.heightPx = Math.round(hTw / 15)
          break
        }
        const hrRect = /<v:rect\b[^>]*\bo:hr="t"[^>]*>/.exec(pictXml)?.[0]
        if (hrRect) {
          image = { dataUrl: '', xml: pictXml, rule: vmlHrRule(hrRect) }
          break
        }
        // textless inline VML geometry: floating shapes belong to extractTextboxes
        if (nameOf(pict) === 'w:pict' && !/position:\s*absolute/.test(pictXml)) {
          const shape = vmlShapeSvg(pictXml, vmlShapeTypes)
          if (shape) {
            image = {
              dataUrl: shape.dataUrl,
              xml: pictXml,
              widthPx: shape.widthPx,
              heightPx: shape.heightPx,
            }
            const rot = vmlRotationDeg(shape.style)
            if (rot != null) image.rotDeg = rot
            break
          }
        }
      }
    }
  }
  if (text === '' && !image && !oleMath) return null

  const rPr = findChild(rNode, 'w:rPr')
  const run: Run = { text: oleMath ? mathTokens(oleMath.omml).join('') : text }
  // only a run that is nothing but one w:sym stays a symbol run
  if (sym && text === sym.glyph) run.sym = { font: sym.font, char: sym.char }
  if (image) run.image = image
  if (link) run.link = link
  if (rPr) run.rawRPr = serializeXNode(rPr)
  if (oleMath) {
    run.math = {
      omml: oleMath.omml,
      oleXml: oleMath.oleXml,
      oleProgId: oleMath.oleProgId,
      ...(run.rawRPr ? { oleRawRPr: run.rawRPr } : {}),
    }
  }
  // the chain-resolved view: rtl selection, inherited hidden text and borders
  // come from here, the direct fields below are what saves
  const eff = effectiveRunOf(res, rPr, run.rawRPr)
  run.effective = eff
  if (image && !image.wrap) {
    // the extra under a picture line follows the drawing run's face and size, the mark's last
    const mark = res.eff.mark
    const font = eff.fonts.ascii ?? mark.fonts.ascii
    if (font) image.lineFont = font
    const eastAsia = eff.fonts.eastAsia ?? mark.fonts.eastAsia
    if (eastAsia) image.lineFontEastAsia = eastAsia
    const declared = (r: EffectiveRPr) => (r.source.sizeHalfPoints !== 'builtin' ? r : undefined)
    const size = (declared(eff) ?? declared(mark))?.sizeHalfPoints
    if (size) image.lineSizeHalfPoints = size
  }
  if (eff.cs) run.cs = true
  if (eff.rtl) run.effRtl = true
  if (eff.vanish) run.vanish = true
  if (eff.snapToGrid === false) run.offGrid = true
  if (eff.bdr) run.bdr = eff.bdr
  const cs = eff.cs
  if (rPr) {
    const styles = res.rctx.styles
    const rStyle = attrsOf(findChild(rPr, 'w:rStyle') ?? {})['w:val']
    if (rStyle) run.styleId = rStyle
    // w:specVanish (style separator) keeps the run visible
    const vanishOwn = onOffOf(rPr, 'w:specVanish') === true ? undefined : onOffOf(rPr, 'w:vanish')
    if (vanishOwn !== undefined) run.vanishOwn = vanishOwn
    const snapOwn = onOffOf(rPr, 'w:snapToGrid')
    if (snapOwn !== undefined) run.snapToGridOwn = snapOwn
    const ownBdr = findChild(rPr, 'w:bdr')
    if (ownBdr) run.bdrOwn = runBorderOf(ownBdr) ?? null
    const fitText = findChild(rPr, 'w:fitText')
    if (fitText) run.fitTextTwips = Math.max(0, parseInt(attrsOf(fitText)['w:val'] ?? '', 10) || 0)
    const eaLayout = findChild(rPr, 'w:eastAsianLayout')
    if (eaLayout) {
      const ea = attrsOf(eaLayout)
      const on = (v: string | undefined) => v === '1' || v === 'true' || v === 'on'
      const id = parseInt(ea['w:id'] ?? '', 10)
      const brackets = COMBINE_BRACKETS.find((b) => b === ea['w:combineBrackets'])
      run.eaLayout = {
        ...(on(ea['w:combine']) ? { combine: true as const } : {}),
        ...(on(ea['w:combine']) && brackets ? { brackets } : {}),
        ...(on(ea['w:vert']) ? { vert: true as const } : {}),
        ...(on(ea['w:vert']) && on(ea['w:vertCompress']) ? { vertCompress: true as const } : {}),
        ...(Number.isFinite(id) ? { id } : {}),
      }
    }
    const ownLang = findChild(rPr, 'w:lang')
    if (ownLang) {
      const la = attrsOf(ownLang)
      run.lang = {
        ...(la['w:val'] ? { val: la['w:val'] } : {}),
        ...(la['w:eastAsia'] ? { eastAsia: la['w:eastAsia'] } : {}),
        ...(la['w:bidi'] ? { bidi: la['w:bidi'] } : {}),
      }
    }
    const ownNoProof = findChild(rPr, 'w:noProof')
    if (ownNoProof) run.noProof = !/^(0|false|off)$/.test(attrsOf(ownNoProof)['w:val'] ?? '')
    const eaLang =
      attrsOf(findChild(rPr, 'w:lang') ?? {})['w:eastAsia'] ??
      (rStyle ? styles.get(rStyle)?.display?.eastAsiaLang : undefined)
    if (eaLang) run.eastAsiaLang = eaLang
    // Word picks the whole property set by w:rtl (probed, Word for Mac 2026-08):
    // rtl runs read w:bCs/w:iCs/w:szCs with no fallback to w:b/w:i/w:sz; non-rtl
    // runs read the base props and ignore the Cs twins entirely. Script content
    // and paragraph w:bidi play no part. Font slot choice is separate.
    const inheritedRtl = (rStyle ? styles.get(rStyle)?.display?.rtl : undefined) ?? res.paraRtl
    Object.assign(run, directRunFormat(eff))
    if (res.diff) {
      for (const d of shadowCompare(
        legacyDirectRunFormat(rPr, cs, themeFonts),
        run,
        DIRECT_RUN_KEYS,
      ))
        res.diff.push({ ...d, surface: 'run', text: run.text.slice(0, 40) })
    }
    const color = colorFrom(rPr, theme) ?? w14TextFillHex(rPr, theme) ?? autoColorOf(rPr)
    if (color) run.color = color
    if (color && theme && attrsOf(findChild(rPr, 'w:color') ?? {})['w:themeColor']) {
      run.themeColor = color
    }
    const rfAttrs = attrsOf(findChild(rPr, 'w:rFonts') ?? {})
    const rf = themedRFonts(rfAttrs, themeFonts)
    // record which resolved values came from theme refs (per winning slot)
    const fontThemed = rf.eastAsia !== undefined ? rf.themed?.eastAsia : rf.themed?.ascii
    const fontAsciiThemed = rf.themed?.ascii
    if ((fontThemed && run.font) || (fontAsciiThemed && run.fontAscii)) {
      run.themeRFonts = {
        ...(fontThemed && run.font ? { font: run.font } : {}),
        ...(fontAsciiThemed && run.fontAscii ? { fontAscii: run.fontAscii } : {}),
      }
    }
    // complex-script slot: literal attribute only — theme refs (w:cstheme) stay in
    // rawRPr so untouched runs keep their original bytes
    if (rfAttrs['w:cs']) run.fontCs = rfAttrs['w:cs']
    const rtl = onOffOf(rPr, 'w:rtl')
    if (rtl !== undefined) run.rtl = rtl
    const wScale = parseInt(attrsOf(findChild(rPr, 'w:w') ?? {})['w:val'] ?? '', 10)
    if (wScale > 0 && wScale !== 100) run.charScalePct = wScale
    const highlight = attrsOf(findChild(rPr, 'w:highlight') ?? {})['w:val']
    if (highlight && highlight !== 'none') run.highlight = highlight
    const shdNode = findChild(rPr, 'w:shd')
    const shdFill = attrsOf(shdNode ?? {})['w:fill']
    if (shdFill && shdFill !== 'auto') run.shading = stripHash(shdFill)
    const shdDisplay = shdDisplayFill(shdNode, theme)
    if (shdDisplay && shdDisplay !== run.shading) run.shadingDisplay = shdDisplay
    const outline = w14TextOutlineOf(rPr, theme)
    if (outline) run.textOutline = outline
    const textFill = textFillBeyondColor(w14TextFillOf(rPr, theme), colorFrom(rPr, theme))
    if (textFill) run.textFill = textFill
    const effect = TEXT_EFFECTS.find((e) => onOffOf(rPr, `w:${e}`))
    if (effect) run.textEffect = effect
    const dstrike = onOffOf(rPr, 'w:dstrike')
    if (dstrike !== undefined) run.dstrike = dstrike
    const glow = w14GlowOf(rPr, theme)
    if (glow) run.glow = glow
    const shadow = w14ShadowOf(rPr, theme)
    if (shadow) run.textShadow = shadow
    const reflection = w14ReflectionOf(rPr)
    if (reflection) run.textReflection = reflection
    const position = parseInt(attrsOf(findChild(rPr, 'w:position') ?? {})['w:val'] ?? '', 10)
    if (position) run.positionHalfPoints = position
    const em = attrsOf(findChild(rPr, 'w:em') ?? {})['w:val']
    if (em && em !== 'none') run.em = em as NonNullable<Run['em']>
    const u = attrsOf(findChild(rPr, 'w:u') ?? {})
    if (u['w:val'] && u['w:val'] !== 'none') {
      if (u['w:val'] !== 'single') run.underlineStyle = u['w:val']
      if (u['w:color'] && u['w:color'] !== 'auto') run.underlineColor = stripHash(u['w:color'])
    }
    const otf = w14OpenTypeOf(rPr)
    if (otf) run.otf = otf
    const rPrChange = findChild(rPr, 'w:rPrChange')
    if (rPrChange) {
      const a = attrsOf(rPrChange)
      const oldRPr = findChild(rPrChange, 'w:rPr')
      const old: NonNullable<Run['rPrChange']>['old'] = {}
      if (oldRPr) {
        // the pre-revision snapshot decodes under the same rtl selection
        const ocs = (onOffOf(oldRPr, 'w:rtl') ?? inheritedRtl) === true
        if (boolProp(oldRPr, ocs ? 'w:bCs' : 'w:b')) old.bold = true
        if (boolProp(oldRPr, ocs ? 'w:iCs' : 'w:i')) old.italic = true
        if (underlineProp(oldRPr)) old.underline = true
        if (boolProp(oldRPr, 'w:strike')) old.strike = true
        const oc = colorFrom(oldRPr, theme) ?? w14TextFillHex(oldRPr, theme) ?? autoColorOf(oldRPr)
        if (oc) old.color = oc
        const osz = attrsOf(findChild(oldRPr, ocs ? 'w:szCs' : 'w:sz') ?? {})['w:val']
        if (osz) old.sizeHalfPoints = parseInt(osz, 10) || undefined
        const ofonts = attrsOf(findChild(oldRPr, 'w:rFonts') ?? {})
        const of = ofonts['w:eastAsia'] ?? ofonts['w:ascii']
        if (of) old.font = of
        if (ofonts['w:ascii']) old.fontAscii = ofonts['w:ascii']
        const ospc = parseInt(attrsOf(findChild(oldRPr, 'w:spacing') ?? {})['w:val'] ?? '', 10)
        if (Number.isFinite(ospc)) old.charSpacingTwips = ospc
        const owScale = parseInt(attrsOf(findChild(oldRPr, 'w:w') ?? {})['w:val'] ?? '', 10)
        if (owScale > 0 && owScale !== 100) old.charScalePct = owScale
        const ohighlight = attrsOf(findChild(oldRPr, 'w:highlight') ?? {})['w:val']
        if (ohighlight && ohighlight !== 'none') old.highlight = ohighlight
        const overtAlign = attrsOf(findChild(oldRPr, 'w:vertAlign') ?? {})['w:val']
        if (overtAlign === 'superscript' || overtAlign === 'subscript') old.vertAlign = overtAlign
        const ostyle = attrsOf(findChild(oldRPr, 'w:rStyle') ?? {})['w:val']
        if (ostyle) old.styleId = ostyle
        const ocaps = onOffOf(oldRPr, 'w:caps')
        const osmall = onOffOf(oldRPr, 'w:smallCaps')
        if (ocaps === true) old.caps = 'all'
        else if (osmall === true) old.caps = 'small'
        else if (ocaps === false || osmall === false) old.caps = 'none'
        if (boolProp(oldRPr, 'w:dstrike')) old.dstrike = true
        const ovanish =
          onOffOf(oldRPr, 'w:specVanish') === true ? undefined : onOffOf(oldRPr, 'w:vanish')
        if (ovanish !== undefined) old.vanishOwn = ovanish
        const osnap = onOffOf(oldRPr, 'w:snapToGrid')
        if (osnap !== undefined) old.snapToGridOwn = osnap
        const okern = attrsOf(findChild(oldRPr, 'w:kern') ?? {})['w:val']
        if (okern !== undefined) old.kernHalfPoints = parseInt(okern, 10) || 0
        const opos = parseInt(attrsOf(findChild(oldRPr, 'w:position') ?? {})['w:val'] ?? '', 10)
        if (opos) old.positionHalfPoints = opos
        const oshd = attrsOf(findChild(oldRPr, 'w:shd') ?? {})['w:fill']
        if (oshd && oshd !== 'auto') old.shading = stripHash(oshd)
        const ortl = onOffOf(oldRPr, 'w:rtl')
        if (ortl !== undefined) old.rtl = ortl
        const oldStyle = attrsOf(findChild(oldRPr, 'w:rStyle') ?? {})['w:val']
        const oldChainRtl =
          (oldStyle ? styles.get(oldStyle)?.display?.rtl : undefined) ?? res.paraRtl
        if ((ortl ?? oldChainRtl) === true) old.effRtl = true
        if (oc && theme && attrsOf(findChild(oldRPr, 'w:color') ?? {})['w:themeColor'])
          old.themeColor = oc
      }
      if (!oldRPr && res.paraRtl === true) old.effRtl = true
      run.rPrChange = {
        author: a['w:author'] ?? '',
        ...(a['w:date'] ? { date: a['w:date'] } : {}),
        ...(a['w16du:dateUtc'] ? { dateUtc: a['w16du:dateUtc'] } : {}),
        ...(a['w:id'] ? { id: a['w:id'] } : {}),
        ...(Object.keys(old).length > 0 ? { old } : {}),
        ...(oldRPr ? { oldRPr: childrenOf(oldRPr).map(serializeXNode).join('') } : {}),
      }
    }
  }
  // Symbol-encoded fonts (Symbol/Wingdings…): swap the glyph codes for their Unicode
  // equivalents and drop the font, so the text survives systems without those fonts.
  // Pictographs stay in the font: installed, it draws Word's exact glyph, and the
  // stand-in would be a colour emoji. The Latin slots draw these glyphs (run.font
  // is eastAsia-first and a w:eastAsia="Times New Roman" twin is routine); the
  // PUA codes sit in the high-ANSI range, so a lone w:hAnsi counts here
  const directHAnsi = rPr
    ? themedRFonts(attrsOf(findChild(rPr, 'w:rFonts') ?? {}), themeFonts).hAnsi
    : undefined
  const symFont = run.fontAscii ?? directHAnsi ?? run.font
  if (symFont && !run.sym) {
    const decoded = decodeSymbolText(symFont, run.text, { textGlyphsOnly: true })
    if (decoded !== null) {
      run.text = decoded
      delete run.font
      delete run.fontAscii
      delete run.fontCs
      if (run.rawRPr) run.rawRPr = run.rawRPr.replace(/<w:rFonts[^>]*\/>/, '')
      // Symbol is cut to Times metrics; the paragraph's own face (a CJK one,
      // half-em brackets) would re-wrap lines the Symbol glyphs fit
      if (/^symbol$/i.test(symFont.trim())) run.metricFace = 'Times New Roman'
    }
  }
  const fallbackFont = symFont ?? eff.fonts.ascii
  if (
    fallbackFont &&
    !run.sym &&
    !run.image &&
    res.rctx.symbolFallbackFonts?.has(fallbackFont.trim().toLowerCase())
  ) {
    const decoded = decodeSymbolFallbackText(run.text)
    if (decoded !== null) {
      // one glyph stays a symbol of its face (saved as w:sym, drawn by the face when installed)
      if ([...run.text].length === 1) {
        if (decoded !== ' ') {
          run.sym = {
            font: fallbackFont,
            char: run.text.codePointAt(0)!.toString(16).toUpperCase(),
          }
          symbolStandIns.add(run)
        }
        run.text = decoded
      } else pendingSymbolFallback.set(run, fallbackFont)
    }
  }
  return run
}

/** runs of several codes in a missing symbol-charset face, waiting to be split per glyph */
const pendingSymbolFallback = new WeakMap<Run, string>()
/** symbol runs whose text is a Symbol stand-in for a code of a missing face */
const symbolStandIns = new WeakSet<Run>()

/** one run per glyph, so each saves as the w:sym of its own code instead of its stand-in letter */
function symbolFallbackRuns(run: Run): Run[] {
  const font = pendingSymbolFallback.get(run)
  if (!font) return [run]
  const out: Run[] = []
  for (const ch of run.text) {
    const mapped = decodeSymbolFallbackText(ch)
    const last = out[out.length - 1]
    if (mapped === null || mapped === ' ') {
      const text = mapped ?? ch
      if (last && !last.sym) last.text += text
      else out.push({ ...run, text })
    } else {
      const piece = {
        ...run,
        text: mapped,
        sym: { font, char: ch.codePointAt(0)!.toString(16).toUpperCase() },
      }
      symbolStandIns.add(piece)
      out.push(piece)
    }
  }
  return out
}

/** shadow mode: extractRun's former direct rPr reader for the keys the resolver now owns */
function legacyDirectRunFormat(
  rPr: XNode,
  cs: boolean,
  themeFonts: ThemeFonts | null | undefined,
): Run {
  const run: Run = { text: '' }
  const bold = onOffOf(rPr, cs ? 'w:bCs' : 'w:b')
  if (bold !== undefined) run.bold = bold
  const italic = onOffOf(rPr, cs ? 'w:iCs' : 'w:i')
  if (italic !== undefined) run.italic = italic
  if (underlineProp(rPr)) run.underline = true
  else if (attrsOf(findChild(rPr, 'w:u') ?? {})['w:val'] === 'none') run.underline = false
  const strike = onOffOf(rPr, 'w:strike')
  if (strike !== undefined) run.strike = strike
  const sz = parseInt(attrsOf(findChild(rPr, cs ? 'w:szCs' : 'w:sz') ?? {})['w:val'] ?? '', 10)
  // Word clamps w:sz to one half-point: sz=0 lays out at 0.5pt, not at the default size
  if (Number.isFinite(sz)) run.sizeHalfPoints = Math.max(1, sz)
  const rfAttrs = attrsOf(findChild(rPr, 'w:rFonts') ?? {})
  const rf = themedRFonts(rfAttrs, themeFonts)
  // w:hAnsi alone never stands in for the ascii slot: Word inherits ascii from the
  // style chain and uses hAnsi only for the high-ANSI range (probe 2026-11-02)
  const font = rf.eastAsia ?? rf.ascii
  if (font) run.font = font
  if (rf.eastAsia) run.eastAsiaFont = rf.eastAsia
  if (rf.eaSlotEmpty && font && font === rf.eastAsia) run.eaSlotEmpty = true
  if (rf.ascii) run.fontAscii = rf.ascii
  // theme-resolved cs font for display consumers
  if (rf.cs) run.csFont = rf.cs
  const spc = parseInt(attrsOf(findChild(rPr, 'w:spacing') ?? {})['w:val'] ?? '', 10)
  // an explicit 0 must beat the style's letter spacing
  if (!Number.isNaN(spc)) run.charSpacingTwips = spc
  const kern = attrsOf(findChild(rPr, 'w:kern') ?? {})['w:val']
  if (kern !== undefined) run.kernHalfPoints = parseInt(kern, 10) || 0
  // w:caps wins over w:smallCaps when both are on (Word)
  const capsOn = onOffOf(rPr, 'w:caps')
  const smallCapsOn = onOffOf(rPr, 'w:smallCaps')
  if (capsOn) run.caps = 'all'
  else if (smallCapsOn) run.caps = 'small'
  else if (capsOn === false || smallCapsOn === false) run.caps = 'none'
  const vertAlign = attrsOf(findChild(rPr, 'w:vertAlign') ?? {})['w:val']
  if (vertAlign === 'superscript' || vertAlign === 'subscript') run.vertAlign = vertAlign
  return run
}

function tableSummary(xml: string): { label: string; previewText: string } {
  const rows = (xml.match(/<w:tr[\s>]/g) ?? []).length
  const firstRow = /<w:tr[\s>][\s\S]*?<\/w:tr>/.exec(xml)?.[0] ?? ''
  const cols = (firstRow.match(/<w:tc[\s>]/g) ?? []).length
  return { label: `Table ${rows}×${cols}`, previewText: previewText(xml).slice(0, 120) }
}

/**
 * Display-only table structure. Nested tables render as read-only sub-tables
 * inside their cell; the exact original bytes are what get saved, so lossiness
 * here only affects on-screen rendering.
 *
 * @param docOffset the table's document.xml offset: cell paragraphs resolve
 *   their character-unit indents under that section's document grid
 */
function extractTable(xml: string, ctx: BuildContext, docOffset?: number): TableModel | undefined {
  // whole try: hostile depth inside a cell paragraph can overflow the
  // run-extraction recursion — degrade to a protected block, not a failed document
  try {
    const parsed = deepXmlParser.parse(xml) as XNode[]
    const tbl = parsed.find((n) => nameOf(n) === 'w:tbl')
    if (!tbl) return undefined
    const model = extractTableModel(tbl, ctx, 1, docOffset)
    if (!model) return undefined
    const rawTrPrs: Array<string | null> = model.rows.map(() => null)
    attachRawTablePr(xml, model, rawTrPrs)
    if (rawTrPrs.some((r) => r !== null)) model.rawTrPrs = rawTrPrs
    return model
  } catch {
    return undefined
  }
}

/** One w:tbl node → display model (shared by top-level tables and tables nested in cells) */
/** Real documents rarely nest past 3-4 levels; below the cap the subtree flattens so stress files (POI nests 5000) cannot blank the page. */
const MAX_TABLE_NEST_DEPTH = 8

/** Whole subtree → 1×1 sub-table of plain paragraph texts (iterative: the subtree can be thousands of levels deep). */
function flattenedTableModel(tbl: XNode): TableModel | undefined {
  const paras: string[] = []
  const PARA_END: XNode = {}
  let buf: string | null = null
  const stack: XNode[] = [tbl]
  while (stack.length > 0) {
    const node = stack.pop()!
    if (node === PARA_END) {
      paras.push(buf ?? '')
      buf = null
      continue
    }
    if ('#text' in node) {
      if (buf !== null) buf += String(node['#text'])
      continue
    }
    if (buf === null && nameOf(node) === 'w:p') {
      buf = ''
      stack.push(PARA_END)
    }
    const kids = childrenOf(node)
    for (let i = kids.length - 1; i >= 0; i--) stack.push(kids[i])
  }
  if (paras.length === 0) return undefined
  const cell: TableCell = {
    paras,
    richParas: paras.map((text) => ({ runs: text === '' ? [] : [{ text }] })),
  }
  // autofit: without it the synthetic table collapses to a sliver and wraps every word
  return { rows: [[cell]], autoLayout: true }
}

function extractTableModel(
  tbl: XNode,
  ctx: BuildContext,
  depth = 1,
  docOffset?: number,
): TableModel | undefined {
  const tblPrNode = findChild(tbl, 'w:tblPr')
  const tblInd = attrsOf(findChild(tblPrNode ?? {}, 'w:tblInd') ?? {})
  const tblIndTwips = !tblInd['w:type'] || tblInd['w:type'] === 'dxa' ? Number(tblInd['w:w']) : NaN
  const cellMar = cellMarginsOf(findChild(tblPrNode ?? {}, 'w:tblCellMar'))
  // Borders/margins from the table style (styles.xml, basedOn chain included): fallback
  // when the document level declares none
  const styleIdEarly = attrsOf(findChild(tblPrNode ?? {}, 'w:tblStyle') ?? {})['w:val']
  const styleTable = styleIdEarly ? ctx.styles.get(styleIdEarly)?.tableDisplay : undefined
  const effCellMar = cellMar ?? styleTable?.cellMarTwips
  const spacingOf = (node: XNode | undefined) => {
    const a = attrsOf(findChild(node ?? {}, 'w:tblCellSpacing') ?? {})
    const w = !a['w:type'] || a['w:type'] === 'dxa' ? Number(a['w:w']) : NaN
    return w > 0 ? w : undefined
  }
  const firstTr = childrenThroughSdt(tbl, 'w:tr')[0]
  const tblSpacing =
    spacingOf(tblPrNode) ?? (firstTr ? spacingOf(findChild(firstTr, 'w:trPr')) : undefined)
  const sect = docOffset !== undefined ? ctx.sectionAt?.(docOffset) : undefined
  const declared = declaredTableWidths(tbl, tblPrNode, {
    sect,
    tblIndTwips,
    cellMar: effCellMar,
    legacy: (ctx.compatibilityMode ?? 0) < 15,
    tblSpacing,
  })
  const tblBorders = mergedBorderLinesOf(tblPrNode, 'w:tblBorders', true, ctx.themeColors)
  const tblJc = attrsOf(findChild(tblPrNode ?? {}, 'w:jc') ?? {})['w:val']
  const tblAlign =
    tblJc === 'center' ? 'center' : tblJc === 'right' || tblJc === 'end' ? 'right' : undefined
  const tblpPr = attrsOf(findChild(tblPrNode ?? {}, 'w:tblpPr') ?? {})
  let floatSide: TableModel['floatSide']
  let floatPos: TableModel['floatPos']
  if (Object.keys(tblpPr).length > 0) {
    const xSpec = tblpPr['w:tblpXSpec']
    // no alignment keyword: an absolute X past mid-body (~9360 twips of usable
    // width on Letter/A4) means the table hugs the right side
    floatSide =
      xSpec === 'right' || xSpec === 'outside' || (!xSpec && Number(tblpPr['w:tblpX']) > 4680)
        ? 'right'
        : 'left'
    const x = Number(tblpPr['w:tblpX'])
    const y = Number(tblpPr['w:tblpY'])
    const distanceTwips: CellMargins = {}
    const distanceAttrs = {
      top: 'w:topFromText',
      right: 'w:rightFromText',
      bottom: 'w:bottomFromText',
      left: 'w:leftFromText',
    } as const
    for (const [side, attr] of Object.entries(distanceAttrs) as Array<
      [keyof CellMargins, (typeof distanceAttrs)[keyof typeof distanceAttrs]]
    >) {
      const value = Number(tblpPr[attr])
      if (Number.isFinite(value) && value >= 0) distanceTwips[side] = value
    }
    const horzAnchor = tblpPr['w:horzAnchor']
    const ySpec = tblpPr['w:tblpYSpec']
    const xSpecOk =
      xSpec === 'left' ||
      xSpec === 'center' ||
      xSpec === 'right' ||
      xSpec === 'inside' ||
      xSpec === 'outside'
    const ySpecOk =
      ySpec === 'top' ||
      ySpec === 'center' ||
      ySpec === 'bottom' ||
      ySpec === 'inside' ||
      ySpec === 'outside'
    // a keyword Y with no vertAnchor aligns to the margin box in Word (cover
    // page gallery tables sit at the bottom margin); a numeric Y stays text-relative
    const vertAnchor = tblpPr['w:vertAnchor'] ?? (ySpecOk ? 'margin' : undefined)
    floatPos = {
      xTwips: Number.isFinite(x) ? x : 0,
      yTwips: Number.isFinite(y) ? y : 0,
      ...(horzAnchor === 'page' || horzAnchor === 'margin' || horzAnchor === 'text'
        ? { horzAnchor }
        : {}),
      ...(vertAnchor === 'page' || vertAnchor === 'margin' || vertAnchor === 'text'
        ? { vertAnchor }
        : {}),
      ...(xSpecOk ? { xSpec } : {}),
      ...(ySpecOk ? { ySpec } : {}),
      ...(Object.keys(distanceTwips).length > 0 ? { distanceTwips } : {}),
    }
  }

  let cellSpacing = tblSpacing
  const tblFill = tableShdFill(findChild(tblPrNode ?? {}, 'w:shd'), ctx.themeColors)
  const tableStyleId = attrsOf(findChild(tblPrNode ?? {}, 'w:tblStyle') ?? {})['w:val']

  const rows: TableCell[][] = []
  // per-cell w:tcW (dxa twips), aligned with rows: grid-repair input
  const rowTcws: Array<Array<number | undefined>> = []
  const rowEdges: Array<ReturnType<typeof rowGridEdges>> = []
  const rowExceptions: Array<RowPropExceptions | null> = []
  const rowHeightsTwips: Array<number | null> = []
  const rowHeightRules: NonNullable<TableModel['rowHeightRules']> = []
  const repeatHeaderRows: boolean[] = []
  const rowCantSplit: boolean[] = []
  const rowRevisions: NonNullable<TableModel['rowRevisions']> = []
  const trs = childrenThroughSdt(tbl, 'w:tr')
  const spanOf = (tc: XNode): number =>
    Number(attrsOf(findChild(findChild(tc, 'w:tcPr') ?? {}, 'w:gridSpan') ?? {})['w:val']) || 1
  const trCells = trs.map((tr) => childrenThroughSdt(tr, 'w:tc'))
  const rowCount = trCells.filter((tcs) => tcs.length > 0).length
  const totalCols = Math.max(0, ...trCells.map((tcs) => tcs.reduce((n, tc) => n + spanOf(tc), 0)))
  const look = tblLookFlags(tblPrNode)
  const hMergeContinues = (tc: XNode): boolean => {
    const h = findChild(findChild(tc, 'w:tcPr') ?? {}, 'w:hMerge')
    return !!h && attrsOf(h)['w:val'] !== 'restart'
  }
  // permission-range flags are resolved per w:tc in this same order (perm-ranges.ts)
  const permFlags =
    depth === 1 && docOffset !== undefined ? ctx.permTables?.get(docOffset) : undefined
  let tcOrdinal = 0
  for (const [i, tr] of trs.entries()) {
    const cells: TableCell[] = []
    const tcws: Array<number | undefined> = []
    const tcs = trCells[i]
    let col = 0
    for (const [j, tc] of tcs.entries()) {
      const permEditable = permFlags?.[tcOrdinal++] === true
      const span = spanOf(tc)
      // the conditions see the visual span: legacy w:hMerge continue cells fold into
      // this one below, so a restart reaching the last column still gets lastCol
      let visSpan = span
      for (let k = j + 1; k < tcs.length && hMergeContinues(tcs[k]); k++) visSpan += spanOf(tcs[k])
      const conds = cellConds(look, rows.length, rowCount, col, visSpan, totalCols)
      col += span
      const cell = extractCell(tc, ctx, depth, docOffset, tableStyleId, conds)
      const tcw = cellTcwTwips(tc)
      const prev = cells[cells.length - 1]
      // Legacy horizontal merge: continue cells fold into the cell to their left (same effect
      // as gridSpan)
      if (cell.hMerge === 'continue' && prev) {
        if (permEditable) prev.permEditable = true
        prev.colSpan = (prev.colSpan ?? 1) + (cell.colSpan ?? 1)
        const prevW = tcws[tcws.length - 1]
        tcws[tcws.length - 1] = prevW !== undefined && tcw !== undefined ? prevW + tcw : undefined
        continue
      }
      if (permEditable) cell.permEditable = true
      cells.push(cell)
      tcws.push(tcw)
    }
    if (cells.length > 0) {
      rows.push(cells)
      rowTcws.push(tcws)
      rowEdges.push(rowGridEdges(tr))
      rowExceptions.push(tablePropExceptionsOf(findChild(tr, 'w:tblPrEx'), ctx.themeColors))
      const trPr = findChild(tr, 'w:trPr')
      cellSpacing = cellSpacing ?? spacingOf(trPr)
      const trH = trPr ? attrsOf(findChild(trPr, 'w:trHeight') ?? {}) : {}
      const h = Number(trH['w:val'])
      const hasH = Number.isFinite(h) && h > 0
      // Word clamps trHeight to 31680 twips / 22in (MS-OI29500 2.1.51); some generators leak EMU-scale values here
      rowHeightsTwips.push(hasH ? Math.min(h, 31680) : null)
      rowHeightRules.push(hasH ? (trH['w:hRule'] === 'exact' ? 'exact' : 'atLeast') : null)
      repeatHeaderRows.push(trPr ? boolProp(trPr, 'w:tblHeader') : false)
      rowCantSplit.push(trPr ? boolProp(trPr, 'w:cantSplit') : false)
      rowRevisions.push(trPr ? rowRevisionOf(trPr) : null)
    }
  }
  if (rows.length === 0) return undefined
  applyRowPropExceptions(rows, rowExceptions)
  applyTableStyleDisplay(rows, findChild(tbl, 'w:tblPr'), ctx)
  // w:gridBefore/w:gridAfter offset rows within the grid: placeholder cells keep
  // the offset visible (inserted after style banding so real cells keep their look)
  if (rowEdges.some((e) => e.before > 0 || e.after > 0)) {
    rows.forEach((cells, i) => {
      const e = rowEdges[i]
      if (e.before > 0) {
        cells.unshift({ paras: [], gridGap: true, ...(e.before > 1 ? { colSpan: e.before } : {}) })
        rowTcws[i].unshift(e.wBefore)
      }
      if (e.after > 0) {
        cells.push({ paras: [], gridGap: true, ...(e.after > 1 ? { colSpan: e.after } : {}) })
        rowTcws[i].push(e.wAfter)
      }
    })
  }
  // reconciles the cells' colSpan before the model takes the rows
  const widthFields = tableWidthFields(tbl, declared, rows, rowTcws)
  const effBorders = tblBorders ?? styleTable?.borders
  const model: TableModel = { rows, ...widthFields }
  // lines the table only has from its style are drawn, never written back as its own
  if (!tblBorders && styleTable?.borders) model.bordersFromStyle = true
  const rowBandSize = rowBandSizeOf(tblPrNode)
  if (rowBandSize) model.rowBandSize = rowBandSize
  if (effCellMar) model.cellMarTwips = effCellMar
  if (cellSpacing) model.cellSpacingTwips = cellSpacing
  if (tblFill) model.fill = tblFill
  if (effBorders) model.borders = effBorders
  if (tblAlign) model.align = tblAlign
  if (floatSide) model.floatSide = floatSide
  if (floatPos) model.floatPos = floatPos
  if (Number.isFinite(tblIndTwips) && tblIndTwips !== 0) model.indentTwips = tblIndTwips
  const tblStyle = attrsOf(findChild(findChild(tbl, 'w:tblPr') ?? {}, 'w:tblStyle') ?? {})['w:val']
  if (tblStyle) model.tblStyleId = tblStyle
  model.tableLook = tableLookOf(tblPrNode)
  if (tblPrNode && boolProp(tblPrNode, 'w:bidiVisual')) model.bidiVisual = true
  if (rowHeightsTwips.some((h) => h !== null)) {
    model.rowHeightsTwips = rowHeightsTwips
    model.rowHeightRules = rowHeightRules
  }
  model.repeatHeaderRows = repeatHeaderRows
  if (rowCantSplit.some(Boolean)) model.rowCantSplit = rowCantSplit
  if (rowRevisions.some((r) => r !== null)) model.rowRevisions = rowRevisions
  const caption = attrsOf(findChild(tblPrNode ?? {}, 'w:tblCaption') ?? {})['w:val']
  if (caption) model.caption = caption
  const description = attrsOf(findChild(tblPrNode ?? {}, 'w:tblDescription') ?? {})['w:val']
  if (description) model.description = description
  return model
}

/** trPr w:ins / w:del → row-level revision (inserted/deleted row) */
function rowRevisionOf(trPr: XNode): ({ kind: 'ins' | 'del' } & RevisionInfo) | null {
  for (const kind of ['ins', 'del'] as const) {
    const node = findChild(trPr, `w:${kind}`)
    if (!node) continue
    const a = attrsOf(node)
    return {
      kind,
      author: a['w:author'] ?? '',
      ...(a['w:date'] ? { date: a['w:date'] } : {}),
      ...(a['w16du:dateUtc'] ? { dateUtc: a['w16du:dateUtc'] } : {}),
      ...(a['w:id'] ? { id: a['w:id'] } : {}),
    }
  }
  return null
}

/**
 * Attach each cell's rawTcPr and each row's rawTrPr from the original table XML (byte
 * fidelity: surgically patched on regeneration so unmodeled tcMar/textDirection/
 * tblHeader etc. are not lost). Uses depth-aware splitXmlChildren so nested tables do
 * not misalign; gives up when row/column counts disagree with the parse result
 * (conservative — never attach to the wrong cell).
 */
function attachRawTablePr(xml: string, model: TableModel, rawTrPrs: Array<string | null>): void {
  const rows = model.rows
  const open = /<w:tbl[\s>]/.exec(xml)
  if (!open) return
  const innerStart = xml.indexOf('>', open.index) + 1
  const innerEnd = xml.lastIndexOf('</w:tbl>')
  if (innerStart <= 0 || innerEnd < 0) return
  const tblKids = splitXmlChildren(xml.slice(innerStart, innerEnd))
  const tblPr = tblKids.find((c) => c.name === 'w:tblPr')
  const tblPrChange = tblPr && propChangeInfo(tblPr.xml, 'w:tblPrChange')
  if (tblPrChange) model.tblPrChange = tblPrChange
  // table-layout: allow — the grid's revision mark, not its widths
  const tblGrid = tblKids.find((c) => c.name === 'w:tblGrid')
  const tblGridChange = tblGrid && propChangeInfo(tblGrid.xml, 'w:tblGridChange')
  if (tblGridChange) model.tblGridChange = tblGridChange
  const trs = tblKids.filter((c) => c.name === 'w:tr')
  if (trs.length !== rows.length) return
  const rowPrChanges: Array<PropChangeInfo | null> = rows.map(() => null)
  const rawTblPrExs: Array<string | null> = rows.map(() => null)
  const rowTblPrExChanges: Array<PropChangeInfo | null> = rows.map(() => null)
  trs.forEach((tr, ri) => {
    const trOpenEnd = tr.xml.indexOf('>') + 1
    const trInner = tr.xml.slice(trOpenEnd, tr.xml.lastIndexOf('</w:tr>'))
    const kids = splitXmlChildren(trInner)
    const trPr = kids.find((k) => k.name === 'w:trPr')
    if (trPr) {
      rawTrPrs[ri] = trPr.xml
      rowPrChanges[ri] = propChangeInfo(trPr.xml, 'w:trPrChange') ?? null
    }
    const tblPrEx = kids.find((k) => k.name === 'w:tblPrEx')
    if (tblPrEx) {
      rawTblPrExs[ri] = tblPrEx.xml
      rowTblPrExChanges[ri] = propChangeInfo(tblPrEx.xml, 'w:tblPrExChange') ?? null
    }
    const tcs = kids.filter((k) => k.name === 'w:tc')
    // gridGap placeholders have no w:tc in the source: align against real cells only
    const targets = rows[ri].filter((cell) => !cell.gridGap)
    if (tcs.length !== targets.length) return
    tcs.forEach((tc, ci) => {
      const tcOpenEnd = tc.xml.indexOf('>') + 1
      const tcInner = tc.xml.slice(tcOpenEnd, tc.xml.lastIndexOf('</w:tc>'))
      const tcPr = splitXmlChildren(tcInner).find((k) => k.name === 'w:tcPr')
      if (!tcPr) return
      targets[ci].rawTcPr = tcPr.xml
      const tcPrChange = propChangeInfo(tcPr.xml, 'w:tcPrChange')
      if (tcPrChange) targets[ci].tcPrChange = tcPrChange
      const cellMerge = propChangeInfo(tcPr.xml, 'w:cellMerge')
      if (cellMerge) targets[ci].cellMerge = cellMerge
    })
  })
  if (rowPrChanges.some(Boolean)) model.rowPrChanges = rowPrChanges
  if (rawTblPrExs.some(Boolean)) model.rawTblPrExs = rawTblPrExs
  if (rowTblPrExChanges.some(Boolean)) model.rowTblPrExChanges = rowTblPrExChanges
}

function propChangeInfo(xml: string, changeName: string): PropChangeInfo | undefined {
  const record = readPropChangeXml(xml, changeName)
  if (!record) return undefined
  const { oldXml, ...info } = record
  return oldXml ? { ...info, oldXml } : info
}

/**
 * Layer the referenced table style's fills / first-row formatting under the
 * cells' explicit properties, honoring the w:tblLook flags. Display-only:
 * untouched tables still save byte-identically.
 */
interface TblLookFlags {
  firstRowOn: boolean
  lastRowOn: boolean
  firstColOn: boolean
  lastColOn: boolean
  hBandOn: boolean
}

/** w:tblLook: which conditional formats of the table style the table opts into */
function tblLookFlags(tblPr: XNode | undefined): TblLookFlags {
  const look = tblPr ? attrsOf(findChild(tblPr, 'w:tblLook') ?? {}) : {}
  const bits = parseInt(look['w:val'] ?? '', 16)
  const flag = (attr: string, bit: number, dflt: boolean): boolean =>
    look[attr] !== undefined
      ? look[attr] !== '0' && look[attr] !== 'false'
      : Number.isFinite(bits)
        ? (bits & bit) !== 0
        : dflt
  return {
    firstRowOn: flag('w:firstRow', 0x20, true),
    lastRowOn: flag('w:lastRow', 0x40, false),
    firstColOn: flag('w:firstColumn', 0x80, true),
    lastColOn: flag('w:lastColumn', 0x100, false),
    hBandOn: !flag('w:noHBand', 0x200, false),
  }
}

/** the conditions a cell sits under, lowest precedence first (columns, then rows: Word
 *  lets rows beat columns and the first row beat the last) */
function cellConds(
  look: TblLookFlags,
  r: number,
  rowCount: number,
  col: number,
  span: number,
  totalCols: number,
): TableCond[] {
  const out: TableCond[] = []
  if (look.lastColOn && col + span === totalCols) out.push('lastCol')
  if (look.firstColOn && col === 0) out.push('firstCol')
  if (look.lastRowOn && r === rowCount - 1) out.push('lastRow')
  if (look.firstRowOn && r === 0) out.push('firstRow')
  return out
}

/** w:tblPrEx — table properties one row overrides (the raw bytes still round-trip) */
interface RowPropExceptions {
  borders?: TableBorders
  cellMarTwips?: CellMargins
  fill?: string
}

function tablePropExceptionsOf(
  tblPrEx: XNode | undefined,
  theme?: ThemeColors | null,
): RowPropExceptions | null {
  if (!tblPrEx) return null
  const out: RowPropExceptions = {}
  const borders = mergedBorderLinesOf(tblPrEx, 'w:tblBorders', true, theme)
  if (borders) out.borders = borders
  const mar = cellMarginsOf(findChild(tblPrEx, 'w:tblCellMar'))
  if (mar) out.cellMarTwips = mar
  const fill = tableShdFill(findChild(tblPrEx, 'w:shd'), theme)
  if (fill) out.fill = fill
  return Object.keys(out).length > 0 ? out : null
}

/**
 * Word draws a row's w:tblPrEx borders/margins/shading in place of the table-level
 * ones: resolved onto the row's cells (explicit tcPr stays on top, the table style
 * below). Outer sides map to the table edge, inner ones to insideH/insideV, so a row
 * under an exception-free row still meets it with the insideH line (Word draws the
 * insideH, not the top, between a plain header row and the first exception row).
 */
function applyRowPropExceptions(
  rows: TableCell[][],
  exceptions: Array<RowPropExceptions | null>,
): void {
  rows.forEach((row, r) => {
    const ex = exceptions[r]
    if (!ex) return
    const b = ex.borders
    row.forEach((cell, c) => {
      if (b) {
        const sides: CellBorders = {}
        const top = r === 0 ? b.top : b.insideH
        const bottom = r === rows.length - 1 ? b.bottom : b.insideH
        const left = c === 0 ? b.left : b.insideV
        const right = c === row.length - 1 ? b.right : b.insideV
        if (top) sides.top = top
        if (bottom) sides.bottom = bottom
        if (left) sides.left = left
        if (right) sides.right = right
        if (Object.keys(sides).length > 0) cell.borders = { ...sides, ...(cell.borders ?? {}) }
      }
      if (ex.cellMarTwips) cell.cellMarTwips = { ...ex.cellMarTwips, ...(cell.cellMarTwips ?? {}) }
      if (ex.fill && cell.fill === undefined) cell.fill = ex.fill
    })
  })
}

function applyTableStyleDisplay(
  rows: TableCell[][],
  tblPr: XNode | undefined,
  ctx: BuildContext,
): void {
  if (!tblPr) return
  const styleId = attrsOf(findChild(tblPr, 'w:tblStyle') ?? {})['w:val']
  const ts = styleId ? ctx.styles.get(styleId)?.tableDisplay : undefined
  if (!ts) return

  const look = tableLookOf(tblPr)
  const bandSize = rowBandSizeOf(tblPr) ?? ts.rowBandSize ?? 1
  const totalCols = Math.max(
    ...rows.map((row) => row.reduce((sum, c) => sum + (c.colSpan ?? 1), 0)),
  )
  // the grid column each cell starts on, for the vertical merges below it
  const starts = rows.map((row) => {
    let col = 0
    return row.map((cell) => {
      const at = col
      col += cell.colSpan ?? 1
      return at
    })
  })
  const continues = (r: number, col: number) =>
    rows[r]?.some((cell, c) => starts[r]![c] === col && cell.vMerge === 'continue') ?? false
  rows.forEach((row, r) => {
    row.forEach((cell, c) => {
      const col = starts[r]![c]!
      const span = cell.colSpan ?? 1
      let rowSpan = 1
      if (cell.vMerge === 'restart') while (continues(r + rowSpan, col)) rowSpan++
      // the style's look goes on the style layer: the cell's own w:shd and
      // w:tcBorders stay the only formatting of its own, and only they are saved
      const styled = styledCell(ts, look, {
        row: r,
        rowSpan,
        rows: rows.length,
        col,
        span,
        cols: totalCols,
        bandSize,
      })
      if (styled.fill) cell.styleFill = styled.fill
      if (styled.borders) cell.styleBorders = styled.borders
      if (styled.bold) {
        cell.styleBold = true
        if (cell.bold === undefined) cell.bold = true
      }
      if (styled.color) {
        cell.styleColor = styled.color
        if (!cell.color) cell.color = styled.color
      }
      // explicit tcMar stays on top
      if (styled.cellMarTwips) {
        cell.cellMarTwips = { ...styled.cellMarTwips, ...(cell.cellMarTwips ?? {}) }
      }
    })
  })
}

const ANCHOR_HOSTS = new Set(['w:drawing', 'w:pict'])
const MATH_HOSTS = new Set(['m:oMath'])
const COMMENT_RANGE_ENDS = new Set(['w:commentRangeStart', 'w:commentRangeEnd'])
const TXBX_CONTENT = new Set(['w:txbxContent'])
const WP_INLINE = new Set(['wp:inline'])
const WP_ANCHOR = new Set(['wp:anchor'])
/** the <w:drawing> elements of a header/footer part, in the order HfImage.drawing counts them */
export const HF_DRAWING_RE = /<w:drawing[\s>][\s\S]*?<\/w:drawing>/g

/**
 * A HF_DRAWING_RE match the strip can move and resize: one floating picture
 * with its own extents. A text box or group is not one, and neither is a
 * fragment the lazy match cut at the </w:drawing> of a picture nested in a
 * text box (its extents are the box's).
 */
export function hfMovablePictureFrag(frag: string): boolean {
  return (
    /<wp:anchor[\s>]/.test(frag) &&
    /<a:blip[\s>]/.test(frag) &&
    (frag.match(/<pic:pic[\s>]/g) ?? []).length === 1 &&
    !/<(?:wps:|wpg:|w:txbxContent[\s>])/.test(frag)
  )
}

/** a HF_DRAWING_RE match that is one picture and nothing else: the link of its blip is the picture's */
export function hfSinglePictureFrag(frag: string): boolean {
  return (
    (frag.match(/<a:blip[\s>]/g) ?? []).length === 1 &&
    (frag.match(/<pic:pic[\s>]/g) ?? []).length === 1 &&
    !/<(?:wps:|wpg:|w:txbxContent[\s>])/.test(frag)
  )
}

/** a HF_DRAWING_RE match whose picture can hold a hyperlink: one picture, with the wp:docPr the link is kept on */
export function hfHyperlinkPictureFrag(frag: string): boolean {
  return hfSinglePictureFrag(frag) && /<wp:docPr[\s/>]/.test(frag)
}

const drawingDocPr = (frag: string): string | undefined =>
  /<wp:docPr\s[^>]*\bid="([^"]+)"/.exec(frag)?.[1]

/** the pictures of a header/footer part that are linked to files, by the ordinal of their drawing */
export function hfLinkedPictures(
  partXml: string,
  rels: ReadonlyMap<string, { target: string; targetMode?: string }>,
): HfLinkedPicture[] {
  if (!/\br:link\s*=/.test(partXml)) return []
  const frags = partXml.match(HF_DRAWING_RE) ?? []
  const ids = frags.map(drawingDocPr)
  const out: HfLinkedPicture[] = []
  frags.forEach((frag, drawing) => {
    const target = hfSinglePictureFrag(frag) ? pictureLinkTarget(frag, rels) : null
    if (target === null) return
    const docPr = ids[drawing]
    const unique = docPr !== undefined && ids.indexOf(docPr) === ids.lastIndexOf(docPr)
    out.push({ drawing, target, ...(unique ? { docPr } : {}) })
  })
  return out
}

/** wp:docPr ids of the anchored drawings in a layout-table row / on a cell-run image (binds HfImage.anchorPara) */
const hfRowAnchorIds = new WeakMap<HfParagraph, string[]>()
const hfImageAnchorId = new WeakMap<HfImage, string>()
/** wp:docPr ids of inline pictures kept on a text paragraph's runs (not in the part image list) */
const hfRunImageIds = new WeakMap<HfParagraph[], Set<string>>()
/** the paragraphs of a part that hold only pictures in the line, in order: the wp:docPr ids of
 *  their pictures, how many paragraphs of the part's list come before each, and its spacing (twips) */
const hfPictureLines = new WeakMap<
  HfParagraph[],
  Array<{
    ids: string[]
    before: number
    spaceBefore?: number
    spaceAfter?: number
    at: string
    lead?: true
  }>
>()
function inlineDocPrIds(node: XNode): string[] {
  const inlines: XNode[] = []
  collectNodes(childrenOf(node), 'wp:inline', inlines)
  return inlines.flatMap((a) => attrsOf(findChild(a, 'wp:docPr') ?? {})['id'] ?? [])
}
/** the relationships of the part a header/footer media map was read for (its pictures' hyperlinks) */
const hfMediaRels = new WeakMap<ReadonlyMap<string, string>, ReadonlyMap<string, RelInfo>>()
function anchorDocPrIds(node: XNode): string[] {
  const anchors: XNode[] = []
  collectNodes(childrenOf(node), 'wp:anchor', anchors)
  return anchors.flatMap((a) => attrsOf(findChild(a, 'wp:docPr') ?? {})['id'] ?? [])
}

/** depth-first search for any descendant with one of the given names */
function hasDeepChild(node: XNode, names: Set<string>): boolean {
  return hasDeepChildOutside(node, names)
}

/** any descendant floating VML picture shape (watermarks): drawn at its anchor,
 *  never in the flow. Textbox shapes are excluded: their own content decides. */
function hasFloatingVmlPicture(node: XNode): boolean {
  for (const child of childrenOf(node)) {
    const name = nameOf(child)
    if (
      name?.startsWith('v:') &&
      /position:\s*absolute/.test(attrsOf(child)['style'] ?? '') &&
      !hasDeepChild(child, TXBX_CONTENT)
    ) {
      return true
    }
    if (hasFloatingVmlPicture(child)) return true
  }
  return false
}

/** like hasDeepChild, but does not descend into `skip` subtrees (e.g. textbox content) */
function hasDeepChildOutside(node: XNode, names: Set<string>, skip?: Set<string>): boolean {
  for (const child of childrenOf(node)) {
    const name = nameOf(child)
    if (name && names.has(name)) return true
    if (name && skip?.has(name)) continue
    if (hasDeepChildOutside(child, names, skip)) return true
  }
  return false
}

function extractCell(
  tc: XNode,
  ctx: BuildContext,
  depth: number,
  docOffset?: number,
  tableStyleId?: string,
  conds: TableCond[] = [],
): TableCell {
  const cell: TableCell = { paras: [] }
  const richParas: NonNullable<TableCell['richParas']> = []
  const rctx = cellResolverOf(ctx, tableStyleId, conds)

  const tcPr = findChild(tc, 'w:tcPr')
  if (tcPr) {
    const span = Number(attrsOf(findChild(tcPr, 'w:gridSpan') ?? {})['w:val'])
    if (span > 1) cell.colSpan = span
    const vMerge = findChild(tcPr, 'w:vMerge')
    if (vMerge) {
      cell.vMerge = attrsOf(vMerge)['w:val'] === 'restart' ? 'restart' : 'continue'
    }
    const fill = tableShdFill(findChild(tcPr, 'w:shd'), ctx.themeColors)
    if (fill) cell.fill = fill
    const vAlign = attrsOf(findChild(tcPr, 'w:vAlign') ?? {})['w:val']
    if (vAlign === 'center' || vAlign === 'bottom' || vAlign === 'top') cell.vAlign = vAlign
    const tcMar = cellMarginsOf(findChild(tcPr, 'w:tcMar'))
    if (tcMar) cell.cellMarTwips = tcMar
    const dir = attrsOf(findChild(tcPr, 'w:textDirection') ?? {})['w:val']
    if (dir === 'tbRl' || dir === 'tbRlV') cell.textDirection = 'tbRl'
    else if (dir === 'btLr' || dir === 'btLrV') cell.textDirection = 'btLr'
    if (boolProp(tcPr, 'w:hideMark')) cell.hideMark = true
    if (boolProp(tcPr, 'w:tcFitText')) cell.fitText = true
    if (boolProp(tcPr, 'w:noWrap')) cell.noWrap = true
    // table-layout: allow — cell properties carried to the model as declared
    if (attrsOf(findChildren(tcPr, 'w:tcW').at(-1) ?? {})['w:type'] === 'pct') cell.widthPct = true
    const hMerge = findChild(tcPr, 'w:hMerge')
    if (hMerge) cell.hMerge = attrsOf(hMerge)['w:val'] === 'restart' ? 'restart' : 'continue'
    const borders = mergedBorderLinesOf(tcPr, 'w:tcBorders', false, ctx.themeColors)
    if (borders) cell.borders = borders
    for (const kind of ['ins', 'del'] as const) {
      const node = findChild(tcPr, kind === 'ins' ? 'w:cellIns' : 'w:cellDel')
      if (!node) continue
      const a = attrsOf(node)
      cell.cellRevision = {
        kind,
        author: a['w:author'] ?? '',
        ...(a['w:date'] ? { date: a['w:date'] } : {}),
        ...(a['w16du:dateUtc'] ? { dateUtc: a['w16du:dateUtc'] } : {}),
        ...(a['w:id'] ? { id: a['w:id'] } : {}),
      }
      break
    }
  }

  // Tables nested in a cell: parsed as read-only sub-tables (byte fidelity is the
  // outer table's responsibility); anchors record their position among the paragraphs
  const nested: TableModel[] = []
  const nestedAnchors: number[] = []
  let sawBold = false
  let sawNonBold = false
  const runColors = new Set<string>()
  const textParaJcs = new Set<string>()
  for (const block of childrenThroughSdt(tc, ['w:p', 'w:tbl'])) {
    if (nameOf(block) === 'w:tbl') {
      const model =
        depth >= MAX_TABLE_NEST_DEPTH
          ? flattenedTableModel(block)
          : extractTableModel(block, ctx, depth + 1, docOffset)
      if (model) {
        nested.push(model)
        nestedAnchors.push(cell.paras.length)
      }
      continue
    }
    let p = block
    // anchored shapes/textboxes in cell paragraphs (blip images already ride the
    // runs): Word renders them inside the cell and grows the row to hold them
    // (tdf134277). Their w:txbxContent is stripped from the paragraph so the box
    // text does not additionally render as plain cell text.
    if (hasDeepChild(p, ANCHOR_HOSTS)) {
      // Word pairs every DrawingML shape with a VML twin in mc:Fallback: strip the
      // fallback like buildBlock's detect, or each shape extracts twice
      const rawPXml = serializeXNode(p)
      const pXml = rawPXml.includes('<mc:Fallback')
        ? rawPXml.replace(/<mc:Fallback[^>]*>[\s\S]*?<\/mc:Fallback>/g, '')
        : rawPXml
      if (pXml.includes('<wp:anchor') || /<w:pict[\s>]/.test(pXml)) {
        // two or more pictures anchored in one cell paragraph sit at their own
        // offsets (side by side in Word); as run images they would float one
        // below the other and grow the row
        const pictures =
          topLevelDrawings(pXml).filter((f) => f.includes('<wp:anchor') && f.includes('<pic:pic'))
            .length >= 2
        const boxes = extractTextboxes(pXml, ctx, { shapes: true, pictures, docOffset })
        if (boxes.length > 0) {
          cell.anchoredBoxes = [...(cell.anchoredBoxes ?? []), ...boxes]
          // positionV relativeFrom="paragraph" measures from the anchor
          // paragraph, not the cell top: remember which paragraph hosts each box
          cell.anchoredBoxAnchors = [
            ...(cell.anchoredBoxAnchors ?? []),
            ...boxes.map(() => cell.paras.length),
          ]
          const drawings = topLevelDrawings(pXml)
          const anchored = drawings.filter(
            (f) => f.includes('<wp:anchor') && (pictures || !f.includes('<pic:pic')),
          )
          // VML boxes and shapes in line have no anchored drawing of their own to be saved from
          const lifts =
            !/<w:pict[\s>]/.test(pXml) &&
            drawings.every((f) => anchored.includes(f) || !/<wps:wsp[\s>]|<wpg:wgp[\s>]/.test(f))
          const source = lifts
            ? `<w:p>${anchored.map((f) => `<w:r>${f}</w:r>`).join('')}</w:p>`
            : null
          cell.anchoredBoxXml = [...(cell.anchoredBoxXml ?? []), ...boxes.map(() => source)]
          // the boxes now display separately: drop the anchored drawings (and
          // textbox picts) from the paragraph node so their inner text/offsets
          // don't leak into the cell's own runs; inline drawings stay for images
          try {
            let txml = pXml
            for (const frag of topLevelDrawings(txml)) {
              // a lone anchored picture is no shape box: it stays on the run-image path
              if (frag.includes('<wp:anchor') && (pictures || !frag.includes('<pic:pic'))) {
                txml = txml.split(frag).join('')
              }
            }
            txml = txml.replace(
              /<w:pict>(?:(?!<\/w:pict>)[\s\S])*?<w:txbxContent>[\s\S]*?<\/w:pict>/g,
              '',
            )
            const stripped = (xmlParser.parse(txml) as XNode[])[0]
            if (stripped && nameOf(stripped) === 'w:p') p = stripped
          } catch {
            /* keep the original paragraph node */
          }
        }
      }
    }
    const paraText = textOf(p)
    cell.paras.push(paraText)
    const pPr = findChild(p, 'w:pPr')
    const cellStyleId = pPr ? attrsOf(findChild(pPr, 'w:pStyle') ?? {})['w:val'] : undefined
    const cellRef = listRefOf(ctx, pPr, cellStyleId)
    const list = cellRef
      ? {
          kind: listKindOf(ctx, cellRef.numId, cellRef.ilvl),
          numId: cellRef.numId,
          ilvl: cellRef.ilvl,
        }
      : undefined
    const eff0 = resolveParagraphProps(pPr, rctx)
    // equations in cells: the m:oMath fragments the run walk turns into atomic
    // math runs (without them the walk yields nothing and the formula is lost)
    const fields = equationNumberFields(p)
    const mathFragments = hasDeepChild(p, MATH_HOSTS)
      ? paragraphMathFragments(mathSourceXmlOf(serializeXNode(p)), !!fields)
      : []
    const runs = extractRuns(
      p,
      ctx,
      mathFragments,
      [],
      true,
      undefined,
      { eff: eff0, rctx },
      fields,
    )
    const eff = eff0.indent.chars
      ? resolveParagraphProps(pPr, rctx, {
          charUnits: charUnitsOf(ctx, runs, p, pPr, cellStyleId, docOffset),
        })
      : eff0
    const direct = resolvedParaFormat(eff0, pPr, ctx.themeColors)
    shadowParaFormat(ctx, 'cell', pPr, styleBidiOf(ctx, cellStyleId, cellRef), direct, runs)
    const format = foldEffectiveFormat(direct, pPr, eff)
    const spaceOnly = runs.length > 0 && spaceOnlyRuns(runs) && !hasLayoutRunContent(p)
    const markSized = runs.length === 0 || spaceOnly
    const emptySz = markSized
      ? (markSizeOf(eff, pPr) ??
        (spaceOnly
          ? undefined
          : emptyParaSizeHalfPoints(p, undefined, false, paraCsSize(ctx, cellStyleId))))
      : undefined
    const emptyFont = markSized ? emptyParaMarkFont(p, pPr, ctx.themeFonts, spaceOnly) : undefined
    const markSz = cellRef ? markSizeOf(eff, pPr) : undefined
    // bookmark anchors opening in the cell paragraph (REF/TOC targets): carried
    // on the model like the body paragraphs' names so a cell rebuild re-emits
    // them instead of silently dropping the anchor its REF fields point at
    const cellBookmarkNames = hasDeepChild(p, new Set(['w:bookmarkStart']))
      ? bookmarkNamesOf(stripTextboxes(serializeXNode(p)), runs)
      : { bookmarks: undefined, hiddenBookmarks: undefined }
    const cellCommentEnds = hasDeepChild(p, COMMENT_RANGE_ENDS)
      ? crossParaCommentMarkers(
          stripTextboxes(serializeXNode(p)),
          new Set(runs.flatMap((run) => run.commentIds ?? [])),
        )
      : null
    const cellPPrChange = pPrChangeInfoOf(pPr, ctx)
    richParas.push({
      ...format,
      ...(cellPPrChange ? { pPrChange: JSON.stringify(cellPPrChange) } : {}),
      ...(cellStyleId ? { styleId: cellStyleId } : {}),
      ...(cellBookmarkNames.bookmarks ? { bookmarks: cellBookmarkNames.bookmarks } : {}),
      ...(cellBookmarkNames.hiddenBookmarks
        ? { hiddenBookmarks: cellBookmarkNames.hiddenBookmarks }
        : {}),
      ...(cellCommentEnds?.commentStarts ? { commentStarts: cellCommentEnds.commentStarts } : {}),
      ...(cellCommentEnds?.commentEnds ? { commentEnds: cellCommentEnds.commentEnds } : {}),
      ...(emptySz ? { emptyRunSizeHalfPoints: emptySz } : {}),
      ...(emptyFont ? { emptyRunFontFamily: emptyFont } : {}),
      ...(markSz ? { markSizeHalfPoints: markSz } : {}),
      ...(cellRef ? markPaintOf(eff, pPr) : {}),
      ...(list ? { list } : {}),
      runs,
    })
    if (paraText !== '') textParaJcs.add(attrsOf(findChild(pPr ?? {}, 'w:jc') ?? {})['w:val'] ?? '')
    for (const r of findChildren(p, 'w:r')) {
      const rPr = findChild(r, 'w:rPr')
      if (rPr && boolProp(rPr, 'w:b')) sawBold = true
      else sawNonBold = true
      if (textOf(r) !== '') runColors.add((rPr && colorFrom(rPr, ctx.themeColors)) ?? 'none')
    }
  }
  // cell.align only when every text paragraph declares the same jc; a first-wins
  // td-level text-align would leak onto the cell's jc-less paragraphs
  if (textParaJcs.size === 1) {
    const jc = textParaJcs.values().next().value
    if (jc === 'center' || jc === 'right' || jc === 'left' || jc === 'justify') cell.align = jc
  }
  cell.richParas = richParas
  if (nested.length > 0) {
    cell.nestedTables = nested
    cell.nestedTableAnchors = nestedAnchors.map((a) => Math.min(a, cell.paras.length))
  }
  if (sawBold && !sawNonBold) cell.bold = true
  // cell.color only when every text run agrees (mixed colors stay run-level)
  if (runColors.size === 1) {
    const only = runColors.values().next().value as string
    if (only !== 'none') cell.color = only
  }
  return cell
}

function hfPartInfo(
  part: { text: string; hasPageNumber: boolean; paras: HfParagraph[]; images?: HfImage[] } | null,
): HfPartInfo | null {
  if (!part) return null
  return {
    text: part.text,
    hasPageNumber: part.hasPageNumber,
    paras: part.paras,
    ...(part.images?.length ? { images: part.images } : {}),
  }
}

/**
 * display-only images of a header/footer part (logos etc.): resolves a:blip r:embed
 * and VML v:imagedata r:id from the part's own rels; watermarks (v:textpath) excluded.
 * The save path does not go through here -- image paragraphs keep their original bytes
 * when the part is regenerated.
 */
/** cell-run anchors: bind each image to the strip row holding its anchor (HfImage.anchorPara) */
function bindHfImageAnchors(images: HfImage[], paras: HfParagraph[]): HfImage[] {
  for (const image of images) {
    const id = hfImageAnchorId.get(image)
    if (!id) continue
    const at = paras.findIndex((p) => hfRowAnchorIds.get(p)?.includes(id))
    if (at >= 0) image.anchorPara = at
  }
  return images
}

async function hfImages(
  zip: JSZip,
  partPath: string,
  partXml: string,
  paras?: HfParagraph[],
  resolver?: ResolveCtx,
): Promise<HfImage[]> {
  if (
    !partXml.includes('<a:blip') &&
    !partXml.includes('<wps:wsp') &&
    !/<w:(?:pict|object)[\s>]/.test(partXml)
  ) {
    return []
  }
  const relsPath = partPath.replace(/([^/]+)$/, '_rels/$1.rels')
  const rels = await parseRels(zip, relsPath)
  // inline pictures in layout tables (nested ones included) live on their cell
  // runs (hfTableRowParagraphs); floating ones still position through this
  // part-level list
  const tbls = hfTblRanges(partXml)
  const onCellRun = (at: number) => tbls.some(([s, e]) => at > s && at < e)
  const runImageIds = paras ? hfRunImageIds.get(paras) : undefined
  const pictureLines = paras ? hfPictureLines.get(paras) : undefined
  const onTextRun = (frag: string) => {
    const id = /<wp:docPr\s[^>]*\bid="([^"]+)"/.exec(frag)?.[1]
    return id != null && !!runImageIds?.has(id)
  }
  // mc:AlternateContent: the Choice is authoritative; its Fallback re-emits the
  // same picture (an anchored logo shape falls back to an inline copy), doubling
  // the drawn image and inflating the strip's reserved height (prod100r4/43).
  // Fallback content only counts when nothing in the same block's Choice
  // resolved (mac Word PDF Choice + PNG Fallback keeps working: those blips
  // share one w:drawing and are tried in order above).
  const acs = Array.from(
    partXml.matchAll(/<mc:AlternateContent[\s>][\s\S]*?<\/mc:AlternateContent>/g),
    (m) => {
      const fb = /<mc:Fallback>[\s\S]*?<\/mc:Fallback>/.exec(m[0])
      return {
        start: m.index!,
        end: m.index! + m[0].length,
        fbStart: fb ? m.index! + fb.index : -1,
        fbEnd: fb ? m.index! + fb.index + fb[0].length : -1,
      }
    },
  )
  const acAt = (at: number) => acs.findIndex((a) => at > a.start && at < a.end)
  const inFallbackOf = (at: number) => acs.findIndex((a) => at > a.fbStart && at < a.fbEnd)
  const choiceProduced = new Set<number>()
  /** true = skip this match (its Choice sibling already produced an image) */
  const fallbackDup = (at: number): boolean => {
    const fb = inFallbackOf(at)
    return fb >= 0 && choiceProduced.has(fb)
  }
  const recordProduced = (at: number) => {
    const ac = acAt(at)
    if (ac >= 0 && inFallbackOf(at) < 0) choiceProduced.add(ac)
  }
  const out: HfImage[] = []
  const zOf = new Map<HfImage, number>()
  const stackOf = (frag: string): number | undefined => {
    const z = Number(/<wp:anchor[^>]*\brelativeHeight="(\d+)"/.exec(frag)?.[1] ?? NaN)
    return Number.isFinite(z) ? z : undefined
  }
  /** w:jc of the paragraph containing offset `at` (inline images follow it) */
  const paraAlignAt = (at: number): HfImage['align'] => {
    const pStart = Math.max(partXml.lastIndexOf('<w:p ', at), partXml.lastIndexOf('<w:p>', at))
    if (pStart < 0) return undefined
    const head = partXml.slice(pStart, at)
    const jc = /<w:jc w:val="(\w+)"/.exec(head)?.[1]
    const own = jc === 'left' || jc === 'center' || jc === 'right' ? jc : undefined
    const eff = resolver ? resolveParagraphPropsXml(head, resolver) : undefined
    if (!eff?.bidi) return own
    // right-to-left: the resolved side (w:jc is logical there), the right without one
    return eff.align === 'left' || eff.align === 'center' ? eff.align : 'right'
  }
  let drawingOrdinal = -1
  for (const m of partXml.matchAll(HF_DRAWING_RE)) {
    const frag = m[0]
    drawingOrdinal++
    if (fallbackDup(m.index!)) continue
    if (!/<wp:anchor[\s>]/.test(frag) && onCellRun(m.index!)) continue
    if (!/<wp:anchor[\s>]/.test(frag) && onTextRun(frag)) continue
    if (/<wp:anchor[\s>]/.test(frag) && frag.includes('<wpg:wgp')) {
      const children = await hfGroupPictures(zip, rels, frag, partPath)
      if (children) {
        const z = stackOf(frag)
        if (z !== undefined) for (const child of children) zOf.set(child, z)
        out.push(...children)
        recordProduced(m.index!)
        continue
      }
    }
    // mc:AlternateContent may hold several blips (mac Word: PDF Choice + PNG
    // Fallback); use the first one whose media resolves
    let dataUrl: string | null = null
    for (const b of frag.matchAll(/<a:blip[^>]*r:embed\s*=\s*["']([^"']+)["']/g)) {
      dataUrl = await mediaDataUrl(zip, rels, b[1], partPath)
      if (dataUrl) break
    }
    // textless vector decorations (wpg group of custGeom shapes) render as one SVG
    if (!dataUrl) dataUrl = hfShapeDrawingSvg(frag)
    if (!dataUrl) continue
    const image: HfImage = { dataUrl }
    const extent = /<wp:extent[^>]*\/?>/.exec(frag)?.[0] ?? ''
    const cx = parseInt(/\bcx\s*=\s*["'](\d+)["']/.exec(extent)?.[1] ?? '', 10)
    const cy = parseInt(/\bcy\s*=\s*["'](\d+)["']/.exec(extent)?.[1] ?? '', 10)
    if (Number.isFinite(cx) && cx > 0) image.widthPx = emuToPx(cx)
    if (Number.isFinite(cy) && cy > 0) image.heightPx = emuToPx(cy)
    // a:srcRect source crop: two same-image anchors cropped to different
    // regions read as duplicated pictures without it (prod100r1 sample 90)
    const srcRect = /<a:srcRect\s[^>]*\/>/.exec(frag)?.[0]
    if (srcRect) {
      const crop = {
        l: rectFrac(srcRect, 'l'),
        t: rectFrac(srcRect, 't'),
        r: rectFrac(srcRect, 'r'),
        b: rectFrac(srcRect, 'b'),
      }
      if (crop.l || crop.t || crop.r || crop.b) image.crop = crop
    }
    if (/<wp:anchor[\s>]/.test(frag)) {
      image.floating = true
      const z = stackOf(frag)
      if (z !== undefined) zOf.set(image, z)
      const anchorTag = /<wp:anchor[^>]*>/.exec(frag)?.[0] ?? ''
      if (/behindDoc="(?:1|true)"/.test(anchorTag)) image.behind = true
      const wrap = /<wp:wrap(None|Square|Tight|Through|TopAndBottom)[\s/>]/.exec(frag)?.[1]
      if (wrap) {
        image.wrap = wrap === 'TopAndBottom' ? 'topBottom' : (wrap.toLowerCase() as HfImage['wrap'])
      }
      const dist = (attr: string) =>
        Math.round(Number(new RegExp(`\\b${attr}="(\\d+)"`).exec(anchorTag)?.[1] ?? 0) / EMU_PER_PX)
      const wrapDistPx = { l: dist('distL'), r: dist('distR'), t: dist('distT'), b: dist('distB') }
      if (Object.values(wrapDistPx).some((v) => v > 0)) image.wrapDistPx = wrapDistPx
      readAnchorPos(frag, image)
      // the strip can move and resize it (patchHfPicturesXml finds it again by this ordinal)
      if (hfMovablePictureFrag(frag)) image.drawing = drawingOrdinal
      // inside a layout-table cell, column/margin offsets measure from that cell's text column
      if (image.posXPx != null && image.posHRel === 'margin' && onCellRun(m.index!)) {
        image.posXPx += hfCellColumnLeftPx(partXml, m.index!)
      }
      // layoutInCell: Word measures page / margin offsets from the cell's corner
      if (onCellRun(m.index!) && !/\blayoutInCell="(?:0|false)"/.test(anchorTag)) {
        if (image.posXPx != null && image.posHRel === 'page') {
          image.posHRel = 'margin'
          image.posXPx += hfCellColumnLeftPx(partXml, m.index!)
        }
        if (image.posYPx != null && (image.posVRel === 'page' || image.posVRel === 'margin')) {
          image.posVRel = 'paragraph'
        }
      }
      if (image.posVRel === 'paragraph' && image.posYPx != null && onCellRun(m.index!)) {
        const id = /<wp:docPr\s[^>]*\bid="([^"]+)"/.exec(frag)?.[1]
        if (id) hfImageAnchorId.set(image, id)
      }
    } else {
      const align = paraAlignAt(m.index!)
      if (align) image.align = align
      // the line of pictures it stands on, where that line stands among the paragraphs
      const id = drawingDocPr(frag)
      const n = id == null ? -1 : (pictureLines?.findIndex((l) => l.ids.includes(id)) ?? -1)
      if (n >= 0) {
        const { ids: _ids, ...line } = pictureLines![n]
        image.line = { n, ...line }
      }
    }
    if (hfSinglePictureFrag(frag) && pictureLinkTarget(frag, rels) !== null)
      image.linkDrawing = drawingOrdinal
    // one picture with a wp:docPr can lead somewhere (HeaderFooter.pictureHyperlinks finds it by this ordinal)
    if (hfHyperlinkPictureFrag(frag)) {
      image.hlinkDrawing = drawingOrdinal
      const scope = pictureLinkScope(partXml, m.index!, frag)
      const hlink = pictureHyperlinkOf(partXml.slice(scope.from, scope.to), rels)
      if (hlink) image.hlink = hlink
    }
    // the picture's own turn (pic a:xfrm rot), about the centre of its wp:extent
    const turn = picTransformOf(frag).rotDeg
    if (turn) image.rotationDeg = turn
    recordProduced(m.index!)
    out.push(image)
  }
  // an inline OLE embed (w:object) previews through the same v:imagedata as a
  // legacy VML picture; Word paints the preview in the strip like any picture
  for (const m of partXml.matchAll(
    /<w:pict[\s>][\s\S]*?<\/w:pict>|<w:object[\s>][\s\S]*?<\/w:object>/g,
  )) {
    const frag = m[0]
    if (fallbackDup(m.index!)) continue
    if (frag.includes('<v:textpath')) {
      const wm = readWatermarkShape(frag)
      if (wm) {
        recordProduced(m.index!)
        out.push(wm)
      }
      continue
    }
    if (!/position:\s*absolute/.test(frag) && onCellRun(m.index!)) continue
    const rId = /<v:imagedata[^>]*r:id="([^"]+)"/.exec(frag)?.[1]
    if (!rId) {
      // textless vector shape (mc:Fallback twin of a wps shape the Choice
      // path could not draw, or a plain VML decoration)
      const shape = vmlShapeSvg(frag)
      if (!shape || !/position:\s*absolute/.test(shape.style)) continue
      const image: HfImage = {
        dataUrl: shape.dataUrl,
        widthPx: shape.widthPx,
        heightPx: shape.heightPx,
        floating: true,
      }
      if (/z-index:\s*-/.test(shape.style)) image.behind = true
      const rot = vmlRotationDeg(shape.style)
      if (rot != null) image.rotationDeg = rot
      vmlFloatAnchor(shape.style, image)
      recordProduced(m.index!)
      out.push(image)
      continue
    }
    const dataUrl = await mediaDataUrl(zip, rels, rId, partPath)
    if (!dataUrl) continue
    // VML dimensions live in the v:shape style attribute (pt, in, cm...)
    const style = /<v:shape[^>]*style="([^"]*)"/.exec(frag)?.[1] ?? ''
    const image: HfImage = { dataUrl }
    const w = vmlStyleDimPx(style, 'width')
    const h = vmlStyleDimPx(style, 'height')
    // w:object declares its size in twips when the v:shape style is absent
    const objAttrs = /<w:object\b[^>]*>/.exec(frag)?.[0] ?? ''
    const wTw = parseInt(/w:dxaOrig="(\d+)"/.exec(objAttrs)?.[1] ?? '', 10)
    const hTw = parseInt(/w:dyaOrig="(\d+)"/.exec(objAttrs)?.[1] ?? '', 10)
    if (w) image.widthPx = w
    else if (wTw > 0) image.widthPx = Math.round(wTw / 15)
    if (h) image.heightPx = h
    else if (hTw > 0) image.heightPx = Math.round(hTw / 15)
    // absolute-positioned shapes (picture watermarks): must not stack into the
    // header strip nor count toward the header height estimate
    if (/position:absolute/.test(style)) {
      image.floating = true
      if (/z-index:\s*-/.test(style)) image.behind = true
      if (isPictureWatermarkShape(frag)) image.watermark = true
      const rot = vmlRotationDeg(style)
      if (rot != null) image.rotationDeg = rot
      vmlFloatAnchor(style, image)
    } else {
      const align = paraAlignAt(m.index!)
      if (align) image.align = align
    }
    const imagedata = /<v:imagedata[^>]*>/.exec(frag)?.[0] ?? ''
    const gain = vmlFraction(/\sgain="([^"]*)"/.exec(imagedata)?.[1])
    const blackLevel = vmlFraction(/\sblacklevel="([^"]*)"/.exec(imagedata)?.[1])
    if (gain != null || blackLevel != null) {
      image.washout = { gain: gain ?? 1, blackLevel: blackLevel ?? 0 }
    }
    recordProduced(m.index!)
    out.push(image)
  }
  return hfImagesInStackOrder(out, zOf)
}

/** Anchored drawings paint by wp:anchor relativeHeight, not markup order: the
 *  ranked ones trade places among their own slots, lowest first. */
function hfImagesInStackOrder<T extends object>(images: T[], zOf: Map<T, number>): T[] {
  const slots = images.flatMap((image, i) => (zOf.has(image) ? [i] : []))
  const ranked = slots.map((i) => images[i]).sort((a, b) => zOf.get(a)! - zOf.get(b)!)
  const out = [...images]
  slots.forEach((slot, k) => (out[slot] = ranked[k]))
  return out
}

/** wp:anchor wp:positionH/V of a header/footer image: wp:align keeps the VML-style
 *  alignment fields, wp:posOffset (EMU) becomes a px offset from the page edge or
 *  margin box (horizontal paragraph/column/character origins approximate to margin;
 *  vertical paragraph/line keeps 'paragraph' so body push-down can measure from the
 *  header strip top). */
function readAnchorPos(
  frag: string,
  image: Pick<HfImage, 'posH' | 'posV' | 'posXPx' | 'posYPx' | 'posHRel' | 'posVRel'>,
): void {
  for (const axis of ['H', 'V'] as const) {
    const m = new RegExp(
      `<wp:position${axis}[^>]*relativeFrom="([^"]+)"[^>]*>([\\s\\S]*?)</wp:position${axis}>`,
    ).exec(frag)
    if (!m) continue
    const align = /<wp:align>(\w+)<\/wp:align>/.exec(m[2])?.[1]
    const offset = /<wp:posOffset>(-?\d+)<\/wp:posOffset>/.exec(m[2])?.[1]
    if (align) {
      if (axis === 'H' && (align === 'left' || align === 'center' || align === 'right')) {
        image.posH = align
        image.posHRel = anchorRelH(m[1])
      }
      if (axis === 'V' && (align === 'top' || align === 'center' || align === 'bottom')) {
        image.posV = align
        image.posVRel = anchorRelV(m[1])
      }
    } else if (offset != null) {
      const px = Math.round(Number(offset) / EMU_PER_PX)
      if (axis === 'H') {
        image.posXPx = px
        image.posHRel = anchorRelH(m[1])
      } else {
        image.posYPx = px
        image.posVRel = anchorRelV(m[1])
      }
    }
  }
}

/**
 * Anchored wpg group of pictures (logo strips): one HfImage per child picture
 * at its own mapped offset, size and a:srcRect crop. Reading the group as one
 * image stretched the first (cropped) picture over the whole group extent.
 * Null (caller falls back to the single-image path) unless the anchor uses
 * posOffset on both axes and every child picture has a plain xfrm.
 */
async function hfGroupPictures(
  zip: JSZip,
  rels: Map<string, RelInfo>,
  frag: string,
  sourcePath = 'word/document.xml',
): Promise<HfImage[] | null> {
  const body = frag.replace(/<mc:Fallback[^>]*>[\s\S]*?<\/mc:Fallback>/g, '')
  const anchor: Pick<HfImage, 'posH' | 'posV' | 'posXPx' | 'posYPx' | 'posHRel' | 'posVRel'> = {}
  readAnchorPos(body, anchor)
  if (anchor.posXPx == null || anchor.posYPx == null) return null
  const attrNum = (tag: string, key: string): number | null => {
    const v = new RegExp(`${key}="(-?\\d+)"`).exec(tag)?.[1]
    return v == null ? null : parseInt(v, 10)
  }
  const grpXfrm = /<wpg:grpSpPr[^>]*>[\s\S]*?<a:xfrm[^>]*>([\s\S]*?)<\/a:xfrm>/.exec(body)?.[1]
  if (!grpXfrm) return null
  const el = (name: string) => new RegExp(`<a:${name}[^>]*/>`).exec(grpXfrm)?.[0] ?? ''
  const ext = { x: attrNum(el('ext'), 'cx') ?? 0, y: attrNum(el('ext'), 'cy') ?? 0 }
  const chExt = { x: attrNum(el('chExt'), 'cx') ?? 0, y: attrNum(el('chExt'), 'cy') ?? 0 }
  const sx = ext.x > 0 && chExt.x > 0 ? ext.x / chExt.x : 1
  const sy = ext.y > 0 && chExt.y > 0 ? ext.y / chExt.y : 1
  const tx = (attrNum(el('off'), 'x') ?? 0) - (attrNum(el('chOff'), 'x') ?? 0) * sx
  const ty = (attrNum(el('off'), 'y') ?? 0) - (attrNum(el('chOff'), 'y') ?? 0) * sy
  const anchorTag = /<wp:anchor[^>]*>/.exec(body)?.[0] ?? ''
  const behind = /behindDoc="(?:1|true)"/.test(anchorTag)
  const wrap = /<wp:wrap(None|Square|Tight|Through|TopAndBottom)[\s/>]/.exec(body)?.[1]
  const out: HfImage[] = []
  for (const pm of body.matchAll(/<pic:pic[\s>][\s\S]*?<\/pic:pic>/g)) {
    const pic = pm[0]
    const xfrm = /<pic:spPr[^>]*>[\s\S]*?<a:xfrm([^>]*)>([\s\S]*?)<\/a:xfrm>/.exec(pic)
    if (!xfrm || /\brot="-?[1-9]/.test(xfrm[1])) return null
    const off = /<a:off[^>]*\/>/.exec(xfrm[2])?.[0] ?? ''
    const size = /<a:ext[^>]*\/>/.exec(xfrm[2])?.[0] ?? ''
    const cx = (attrNum(size, 'cx') ?? 0) * sx
    const cy = (attrNum(size, 'cy') ?? 0) * sy
    if (cx <= 0 || cy <= 0) return null
    const rId = /<a:blip[^>]*r:embed\s*=\s*["']([^"']+)["']/.exec(pic)?.[1]
    const dataUrl = rId ? await mediaDataUrl(zip, rels, rId, sourcePath) : null
    if (!dataUrl) continue
    const image: HfImage = {
      dataUrl,
      widthPx: emuToPx(cx),
      heightPx: emuToPx(cy),
      floating: true,
      posXPx: anchor.posXPx + Math.round(((attrNum(off, 'x') ?? 0) * sx + tx) / EMU_PER_PX),
      posYPx: anchor.posYPx + Math.round(((attrNum(off, 'y') ?? 0) * sy + ty) / EMU_PER_PX),
      posHRel: anchor.posHRel,
      posVRel: anchor.posVRel,
    }
    if (behind) image.behind = true
    if (wrap) {
      image.wrap = wrap === 'TopAndBottom' ? 'topBottom' : (wrap.toLowerCase() as HfImage['wrap'])
    }
    const srcRect = /<a:srcRect\s[^>]*\/>/.exec(pic)?.[0]
    if (srcRect) {
      const crop = {
        l: rectFrac(srcRect, 'l'),
        t: rectFrac(srcRect, 't'),
        r: rectFrac(srcRect, 'r'),
        b: rectFrac(srcRect, 'b'),
      }
      if (crop.l || crop.t || crop.r || crop.b) image.crop = crop
    }
    out.push(image)
  }
  return out.length > 0 ? out : null
}

/**
 * Textless vector decoration in a header/footer drawing (wpg group of solid-fill
 * custGeom wps shapes, e.g. corner ornament groups) composed into one SVG data
 * URL at the wp:extent size. Bails (null) on any unsupported piece — rotation,
 * flips, text content, missing fill/geometry — so partial art never renders.
 */
function hfShapeDrawingSvg(frag: string): string | null {
  if (!frag.includes('<wps:wsp') || frag.includes('<w:txbxContent')) return null
  // Word pairs DrawingML shapes with a VML twin in mc:Fallback
  const body = frag.replace(/<mc:Fallback[^>]*>[\s\S]*?<\/mc:Fallback>/g, '')
  const attrNum = (tag: string, key: string): number | null => {
    const v = new RegExp(`${key}="(-?\\d+)"`).exec(tag)?.[1]
    return v == null ? null : parseInt(v, 10)
  }
  const extent = /<wp:extent[^>]*\/?>/.exec(body)?.[0] ?? ''
  const extCx = attrNum(extent, 'cx') ?? 0
  const extCy = attrNum(extent, 'cy') ?? 0
  if (extCx <= 0 || extCy <= 0) return null
  if (/rot="-?[1-9]|flipH="(?:1|true)"|flipV="(?:1|true)"/.test(body)) return null
  // group child space -> drawing space (wpg:grpSpPr a:xfrm)
  let sx = 1
  let sy = 1
  let tx = 0
  let ty = 0
  const grpXfrm = /<wpg:grpSpPr[^>]*>[\s\S]*?<a:xfrm[^>]*>([\s\S]*?)<\/a:xfrm>/.exec(body)?.[1]
  if (grpXfrm) {
    const el = (name: string) => new RegExp(`<a:${name}[^>]*/>`).exec(grpXfrm)?.[0] ?? ''
    const ext = { x: attrNum(el('ext'), 'cx') ?? 0, y: attrNum(el('ext'), 'cy') ?? 0 }
    const chExt = { x: attrNum(el('chExt'), 'cx') ?? 0, y: attrNum(el('chExt'), 'cy') ?? 0 }
    sx = ext.x > 0 && chExt.x > 0 ? ext.x / chExt.x : 1
    sy = ext.y > 0 && chExt.y > 0 ? ext.y / chExt.y : 1
    const off = { x: attrNum(el('off'), 'x') ?? 0, y: attrNum(el('off'), 'y') ?? 0 }
    const chOff = { x: attrNum(el('chOff'), 'x') ?? 0, y: attrNum(el('chOff'), 'y') ?? 0 }
    tx = off.x - chOff.x * sx
    ty = off.y - chOff.y * sy
  }
  const px = (emu: number) => Math.round((emu / EMU_PER_PX) * 100) / 100
  /** normalized 0..1 path tokens -> px path inside the shape's rect */
  const placePath = (d: string, x: number, y: number, w: number, h: number): string => {
    let axis = 0
    return d
      .split(' ')
      .map((tok) => {
        const n = Number(tok)
        if (!Number.isFinite(n)) {
          axis = 0
          return tok
        }
        return String(
          axis++ % 2 === 0
            ? Math.round((x + n * w) * 100) / 100
            : Math.round((y + n * h) * 100) / 100,
        )
      })
      .join(' ')
  }
  const paths: string[] = []
  for (const s of body.matchAll(/<wps:wsp[\s>][\s\S]*?<\/wps:wsp>/g)) {
    const wsp = s[0]
    const spPr = /<wps:spPr[\s\S]*?<\/wps:spPr>/.exec(wsp)?.[0] ?? ''
    const xfrm = /<a:xfrm[^>]*>[\s\S]*?<\/a:xfrm>/.exec(spPr)?.[0] ?? ''
    const off = /<a:off[^>]*\/>/.exec(xfrm)?.[0] ?? ''
    const ext = /<a:ext[^>]*\/>/.exec(xfrm)?.[0] ?? ''
    const cx = attrNum(ext, 'cx') ?? 0
    const cy = attrNum(ext, 'cy') ?? 0
    const lnTag = /<a:ln[\s>][\s\S]*?<\/a:ln>/.exec(spPr)?.[0] ?? ''
    const fill = /<a:solidFill>\s*<a:srgbClr val="([0-9A-Fa-f]{6})"/.exec(
      spPr.replace(lnTag, ''),
    )?.[1]
    // open rule shapes (cy=0 horizontal lines) carry only a stroke, colored
    // either inline or through the wps:style line reference
    let stroke = ''
    const lnW = lnTag && !lnTag.includes('<a:noFill') ? (attrNum(lnTag, 'w') ?? 0) : 0
    if (lnW > 0) {
      const color =
        /<a:solidFill>\s*<a:srgbClr val="([0-9A-Fa-f]{6})"/.exec(lnTag)?.[1] ??
        /<a:lnRef idx="[1-9]\d*">\s*<a:srgbClr val="([0-9A-Fa-f]{6})"/.exec(wsp)?.[1]
      if (color) stroke = ` stroke="#${color}" stroke-width="${px(lnW)}"`
    }
    if (!fill && !stroke) return null
    if (cx < 0 || cy < 0 || cx + cy <= 0) return null
    if ((cx === 0 || cy === 0) && !stroke) return null
    const geom = parseCustGeom(wsp, cx, cy)
    const d = [geom?.path, geom?.fillPath].filter(Boolean).join(' ')
    if (!d) return null
    // a zero-extent rule's centered stroke would hang half outside the box
    // the <img> clips to; the group extent is sized for the stroke, so centre it
    const x = px((attrNum(off, 'x') ?? 0) * sx + tx + (cx === 0 ? lnW / 2 : 0))
    const y = px((attrNum(off, 'y') ?? 0) * sy + ty + (cy === 0 ? lnW / 2 : 0))
    paths.push(
      `<path d="${placePath(d, x, y, px(cx * sx), px(cy * sy))}" fill="${fill ? `#${fill}` : 'none'}"${stroke}/>`,
    )
  }
  if (paths.length === 0) return null
  const svg =
    `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${px(extCx)} ${px(extCy)}">` +
    paths.join('') +
    '</svg>'
  return `data:image/svg+xml,${encodeURIComponent(svg)}`
}

/** [start, end) spans of top-level w:tbl elements (nesting-aware) */
/**
 * Tracked deletions of drawings in a header/footer part leave the strip (a
 * deleted logo run no longer pushes the body down; the image scanners read the
 * same stripped XML). Deleted text runs stay and parse as Run.del so the
 * markup views and the sub-editor round trip can treat them as revisions.
 */
function stripHfDeletions(xml: string): string {
  if (!/<w:(?:del|moveFrom)[\s>]/.test(xml)) return xml
  return xml.replace(/<w:(del|moveFrom)(?=[\s>])(?:[^>/]|\/(?!>))*>[\s\S]*?<\/w:\1>/g, (block) =>
    /<w:(?:drawing|pict|object)[\s>]/.test(block) ? '' : block,
  )
}

function hfTblRanges(xml: string): Array<[number, number]> {
  const out: Array<[number, number]> = []
  const re = /<w:tbl[\s>]|<\/w:tbl>/g
  let depth = 0
  let start = 0
  for (let m = re.exec(xml); m; m = re.exec(xml)) {
    if (m[0] === '</w:tbl>') {
      if (depth > 0 && --depth === 0) out.push([start, m.index + m[0].length])
    } else {
      if (depth === 0) start = m.index
      depth++
    }
  }
  return out
}

/** px from the margin to the text column of the table cell holding offset `at`:
 *  w:tblInd plus the grid columns of the cells before it in its row (the
 *  border sits a cell margin left of the text, which cancels the cell's own
 *  left margin; nested tables in earlier cells are skipped) */
function hfCellColumnLeftPx(xml: string, at: number): number {
  // innermost table still open at `at`, with its first row and the row holding `at`
  const open: Array<{ start: number; firstRow: number; row: number }> = []
  const re = /<w:tbl[\s>]|<\/w:tbl>|<w:tr[\s>]/g
  for (let m = re.exec(xml); m && m.index < at; m = re.exec(xml)) {
    if (m[0] === '</w:tbl>') open.pop()
    else if (m[0].startsWith('<w:tbl')) open.push({ start: m.index, firstRow: -1, row: -1 })
    else if (open.length > 0) {
      const t = open[open.length - 1]
      if (t.firstRow < 0) t.firstRow = m.index
      t.row = m.index
    }
  }
  const tbl = open[open.length - 1]
  if (!tbl || tbl.row < 0) return 0
  const { start: tblStart, row: rowStart } = tbl
  const head = xml.slice(tblStart, tbl.firstRow)
  const tblInd =
    parseInt(/<w:tblInd\b[^>]*\bw:w\s*=\s*["'](-?\d+)["']/.exec(head)?.[1] ?? '0', 10) || 0
  const grid = Array.from(
    (/<w:tblGrid>([\s\S]*?)<\/w:tblGrid>/.exec(head)?.[1] ?? '').matchAll(
      /<w:gridCol\b[^>]*\bw:w\s*=\s*["'](\d+)["']/g,
    ),
    (g) => parseInt(g[1], 10),
  )
  const before = xml.slice(rowStart, at).replace(/<w:tbl[\s>][\s\S]*?<\/w:tbl>/g, '')
  let cols = 0
  const cells = Array.from(before.matchAll(/<w:tc[\s>]([\s\S]*?)(?=<w:p[\s>]|<w:tc[\s>]|$)/g))
  for (const cell of cells.slice(0, -1)) {
    cols +=
      parseInt(/<w:gridSpan\b[^>]*\bw:val\s*=\s*["'](\d+)["']/.exec(cell[1])?.[1] ?? '1', 10) || 1
  }
  const twips = tblInd + grid.slice(0, cols).reduce((a, b) => a + b, 0)
  return Math.round(twips / 15)
}

/** Pre-resolved image media (rId -> data/external URL) for pictures inside a
 *  header/footer part's layout tables, so the sync cell-run extraction can
 *  attach them (mirrors tableBlipMedia). */
async function hfTableMedia(
  zip: JSZip,
  partPath: string,
  partXml: string,
): Promise<Map<string, string> | undefined> {
  if (!partXml.includes('<w:tbl') && !partXml.includes('<wp:inline')) return undefined
  if (!partXml.includes('<a:blip') && !partXml.includes('<v:imagedata')) return undefined
  const rels = await parseRels(zip, partPath.replace(/([^/]+)$/, '_rels/$1.rels'))
  const out = new Map<string, string>()
  // inline pictures sharing a text paragraph become run images too, so a part
  // without tables still needs its media
  const ranges = partXml.includes('<w:tbl') ? hfTblRanges(partXml) : []
  if (partXml.includes('<wp:inline')) ranges.push([0, partXml.length])
  for (const [start, end] of ranges) {
    const slice = partXml.slice(start, end)
    const refs = [
      ...slice.matchAll(/<a:blip[^>]*r:embed\s*=\s*["']([^"']+)["']/g),
      ...slice.matchAll(/<a:blip[^>]*r:link\s*=\s*["']([^"']+)["']/g),
      ...slice.matchAll(/<v:imagedata[^>]*r:id\s*=\s*["']([^"']+)["']/g),
    ]
    for (const m of refs) {
      const rId = m[1]
      if (out.has(rId)) continue
      const rel = rels.get(rId)
      if (!rel) continue
      if (rel.targetMode === 'External' || /^https?:\/\//i.test(rel.target)) {
        out.set(rId, rel.target)
        continue
      }
      const dataUrl = await mediaDataUrl(zip, rels, rId, partPath)
      if (dataUrl) {
        out.set(rId, dataUrl)
        await noteMetafile(out, zip, rels, rId, partPath)
      }
    }
  }
  if (out.size > 0) hfMediaRels.set(out, rels)
  return out.size > 0 ? out : undefined
}

/** settings.xml compatSetting compatibilityMode (0 when absent = legacy layout) */
async function parseCompatibilityMode(zip: JSZip): Promise<number> {
  const file = zip.file('word/settings.xml')
  if (!file) return 0
  const xml = await file.async('string')
  // attribute order is generator-specific (w:val may precede w:name)
  for (const tag of xml.match(/<w:compatSetting\b[^>]*>/g) ?? []) {
    if (!/\sw:name="compatibilityMode"/.test(tag)) continue
    const val = /\sw:val="(\d+)"/.exec(tag)
    if (val) return parseInt(val[1], 10)
  }
  return 0
}

/** settings.xml w:autoHyphenation + w:defaultTabStop (absent = Word's 720 twips) */
function readKinsokuCustom(xml: string): KinsokuCustom | undefined {
  const read = (name: string) => {
    const tag = new RegExp(`<w:${name}\\b[^>]*>`).exec(xml)?.[0]
    if (!tag) return null
    return {
      lang: /\sw:lang="([^"]*)"/.exec(tag)?.[1] ?? '',
      val: decodeEntities(/\sw:val="([^"]*)"/.exec(tag)?.[1] ?? ''),
    }
  }
  const before = read('noLineBreaksBefore')
  const after = read('noLineBreaksAfter')
  if (!before && !after) return undefined
  return {
    lang: before?.lang || after?.lang || '',
    before: before?.val ?? '',
    after: after?.val ?? '',
  }
}

function readDrawingGrid(xml: string): DrawingGrid | undefined {
  const num = (name: string) => {
    const val = new RegExp(`<w:${name}\\b[^>]*\\sw:val="(-?\\d+)"`).exec(xml)?.[1]
    return val === undefined ? undefined : parseInt(val, 10)
  }
  const grid: DrawingGrid = {
    horizontalSpacing: num('drawingGridHorizontalSpacing'),
    verticalSpacing: num('drawingGridVerticalSpacing'),
    displayHorizontalEvery: num('displayHorizontalDrawingGridEvery'),
    displayVerticalEvery: num('displayVerticalDrawingGridEvery'),
    ownOrigin: xmlFlagOn(xml, 'w:doNotUseMarginsForDrawingGridOrigin') || undefined,
    horizontalOrigin: num('drawingGridHorizontalOrigin'),
    verticalOrigin: num('drawingGridVerticalOrigin'),
  }
  for (const key of Object.keys(grid) as Array<keyof DrawingGrid>)
    if (grid[key] === undefined) delete grid[key]
  return Object.keys(grid).length > 0 ? grid : undefined
}

async function parseLayoutSettings(zip: JSZip): Promise<{
  autoHyphenation?: boolean
  hyphenationZoneTwips?: number
  doNotHyphenateCaps?: boolean
  consecutiveHyphenLimit?: number
  defaultTabStopTwips?: number
  balanceDbcsSpacing?: boolean
  useFELayout?: boolean
  compressPunctuation?: boolean
  compressKana?: boolean
  strictFirstAndLastChars?: boolean
  kinsokuCustom?: KinsokuCustom
  drawingGrid?: DrawingGrid
  adjustLineHeightInTable?: boolean
  indentNotNumberingTabStop?: boolean
  doNotExpandShiftReturn?: boolean
  doNotUseHTMLParagraphAutoSpacing?: boolean
  overrideTableStyleFontSizeAndJustification?: boolean
  trackBottomHyphenation?: boolean
  mathPr?: MathPr
}> {
  const file = zip.file('word/settings.xml')
  if (!file) return {}
  const xml = await file.async('string')
  const compatOn = (name: string) =>
    (xml.match(/<w:compatSetting\b[^>]*>/g) ?? []).some(
      (tag) => tag.includes(` w:name="${name}"`) && /\sw:val="(?:1|true|on)"/.test(tag),
    )
  const overrideTableStyle = compatOn('overrideTableStyleFontSizeAndJustification')
  // [MS-DOCX] 2.3.8: an absent useWord2013TrackBottomHyphenation counts as true (the
  // hyphenated line moves to the next page or column); 2.3.7: allowHyphenationAtTrackBottom
  // on overrides it. LibreOffice imports the same mapping (tdf#160518).
  const compatPresent = (name: string) =>
    (xml.match(/<w:compatSetting\b[^>]*>/g) ?? []).some((tag) => tag.includes(` w:name="${name}"`))
  const trackBottom =
    !compatOn('allowHyphenationAtTrackBottom') &&
    (!compatPresent('useWord2013TrackBottomHyphenation') ||
      compatOn('useWord2013TrackBottomHyphenation'))
  const tab = /<w:defaultTabStop[^>]*w:val="(-?\d+)"/.exec(xml)
  const zone = /<w:hyphenationZone[^>]*w:val="(\d+)"/.exec(xml)
  const hyphenLimit = /<w:consecutiveHyphenLimit[^>]*w:val="(\d+)"/.exec(xml)
  const csc = /<w:characterSpacingControl[^>]*w:val="(\w+)"/.exec(xml)
  const mathPr = readMathPr(xml)
  const kinsokuCustom = readKinsokuCustom(xml)
  const drawingGrid = readDrawingGrid(xml)
  return {
    ...(mathPr ? { mathPr } : {}),
    ...(xmlFlagOn(xml, 'w:autoHyphenation') ? { autoHyphenation: true } : {}),
    ...(zone ? { hyphenationZoneTwips: parseInt(zone[1], 10) } : {}),
    ...(xmlFlagOn(xml, 'w:doNotHyphenateCaps') ? { doNotHyphenateCaps: true } : {}),
    ...(hyphenLimit ? { consecutiveHyphenLimit: parseInt(hyphenLimit[1], 10) } : {}),
    ...(tab ? { defaultTabStopTwips: parseInt(tab[1], 10) } : {}),
    ...(xmlFlagOn(xml, 'w:balanceSingleByteDoubleByteWidth') ? { balanceDbcsSpacing: true } : {}),
    ...(xmlFlagOn(xml, 'w:useFELayout') ? { useFELayout: true } : {}),
    ...(csc && csc[1].startsWith('compressPunctuation') ? { compressPunctuation: true } : {}),
    ...(csc && csc[1] === 'compressPunctuationAndJapaneseKana' ? { compressKana: true } : {}),
    ...(xmlFlagOn(xml, 'w:strictFirstAndLastChars') ? { strictFirstAndLastChars: true } : {}),
    ...(kinsokuCustom ? { kinsokuCustom } : {}),
    ...(drawingGrid ? { drawingGrid } : {}),
    ...(xmlFlagOn(xml, 'w:adjustLineHeightInTable') ? { adjustLineHeightInTable: true } : {}),
    ...(xmlFlagOn(xml, 'w:doNotUseIndentAsNumberingTabStop')
      ? { indentNotNumberingTabStop: true }
      : {}),
    ...(xmlFlagOn(xml, 'w:doNotExpandShiftReturn') ? { doNotExpandShiftReturn: true } : {}),
    ...(xmlFlagOn(xml, 'w:doNotUseHTMLParagraphAutoSpacing')
      ? { doNotUseHTMLParagraphAutoSpacing: true }
      : {}),
    ...(overrideTableStyle ? { overrideTableStyleFontSizeAndJustification: true } : {}),
    ...(trackBottom ? { trackBottomHyphenation: true } : {}),
  }
}

/** effective document-wide footnotePr / endnotePr: settings.xml overlaid by the final body sectPr */
async function parseNoteProps(
  zip: JSZip,
  documentXml: string,
): Promise<{
  footnoteProps?: NoteProps
  endnoteProps?: NoteProps
  settingsNoteProps: { footnote?: NoteProps; endnote?: NoteProps }
}> {
  const settingsXml = (await zip.file('word/settings.xml')?.async('string')) ?? ''
  // a tracked w:sectPrChange embeds the previous sectPr after the live one
  const bodyXml = documentXml.replace(/<w:sectPrChange\b[\s\S]*?<\/w:sectPrChange>/g, '')
  const at = bodyXml.lastIndexOf('<w:sectPr')
  const lastSectPr = at >= 0 ? bodyXml.slice(at) : ''
  const merged = (tag: 'w:footnotePr' | 'w:endnotePr'): NoteProps | undefined => {
    const base = notePropsFromXml(settingsXml, tag)
    const own = notePropsFromXml(lastSectPr, tag)
    return base || own ? { ...base, ...own } : undefined
  }
  const footnoteProps = merged('w:footnotePr')
  const endnoteProps = merged('w:endnotePr')
  const footnote = notePropsFromXml(settingsXml, 'w:footnotePr')
  const endnote = notePropsFromXml(settingsXml, 'w:endnotePr')
  const settingsNoteProps = { ...(footnote ? { footnote } : {}), ...(endnote ? { endnote } : {}) }
  return {
    ...(footnoteProps ? { footnoteProps } : {}),
    ...(endnoteProps ? { endnoteProps } : {}),
    settingsNoteProps,
  }
}

/**
 * Display numbers and number formats for note reference markers. Word counts
 * references in body order; each section numbers its own by the settings.xml
 * properties overlaid by its sectPr's: the number is its numStart plus the
 * running count, and the count starts over where a section says
 * numRestart=eachSect (a section-break paragraph's own references still belong
 * to the section it closes; nested paragraphs in textboxes do not end it). A
 * note is numbered at its first reference; later references reuse it. Notes
 * never referenced in the body keep their part-order number; references to a
 * missing note are not counted. eachPage cannot be resolved before pagination
 * and counts as continuous.
 */
function noteNumbersOf(
  documentXml: string,
  footnotes: NoteInfo[],
  endnotes: NoteInfo[],
  base: { footnote?: NoteProps; endnote?: NoteProps },
): { numbers: Map<string, number>; formats: Map<string, string> } {
  const numbers = new Map<string, number>()
  const formats = new Map<string, string>()
  footnotes.forEach((n, i) => numbers.set(`footnote:${n.id}`, i + 1))
  endnotes.forEach((n, i) => numbers.set(`endnote:${n.id}`, i + 1))
  const count = { footnote: 0, endnote: 0 }
  const numbered = new Set<string>()
  // a section's properties sit in the sectPr that closes it, after its references
  let pending: Array<{ kind: 'footnote' | 'endnote'; key: string }> = []
  const closeSection = (sectPr: string) => {
    for (const kind of ['footnote', 'endnote'] as const) {
      const props = { ...base[kind], ...notePropsFromXml(sectPr, `w:${kind}Pr`) }
      if (props.numRestart === 'eachSect') count[kind] = 0
      for (const ref of pending) {
        if (ref.kind !== kind) continue
        numbers.set(ref.key, (props.numStart ?? 1) + count[kind]++)
        if (props.numFmt) formats.set(ref.key, props.numFmt)
      }
    }
    pending = []
  }
  let depth = 0
  let sectDepth = -1
  let sectPr = ''
  let sectPrEnd = 0
  const re =
    /<w:(footnote|endnote)Reference\b([^>]*?)\/?>|<w:sectPr[\s/>]|<w:p(?:\s[^>]*)?\/?>|<\/w:p>/g
  for (const m of documentXml.matchAll(re)) {
    if (m[0].startsWith('<w:sectPr')) {
      // the previous sectPr inside a tracked w:sectPrChange is not a section of its own
      if (m.index < sectPrEnd) continue
      ;[sectPr, sectPrEnd] = liveSectPrAt(documentXml, m.index)
      if (depth === 0) closeSection(sectPr)
      else sectDepth = depth
      continue
    }
    if (m[0].startsWith('<w:p')) {
      if (!m[0].endsWith('/>')) depth++
      continue
    }
    if (m[0] === '</w:p>') {
      depth--
      if (sectDepth > depth) {
        sectDepth = -1
        closeSection(sectPr)
      }
      continue
    }
    const kind = m[1] as 'footnote' | 'endnote'
    if (/w:customMarkFollows="(?:1|true)"/.test(m[2])) continue
    const id = /w:id="([^"]+)"/.exec(m[2])?.[1]
    const key = `${kind}:${id}`
    if (!id || !numbers.has(key) || numbered.has(key)) continue
    numbered.add(key)
    pending.push({ kind, key })
  }
  closeSection('')
  return { numbers, formats }
}

/**
 * The sectPr that opens at `at` without the tracked previous one it may carry,
 * and where the scan is past it.
 */
function liveSectPrAt(xml: string, at: number): [string, number] {
  const openEnd = xml.indexOf('>', at)
  const close = xml.indexOf('</w:sectPr>', at)
  if (openEnd < 0 || close < 0 || xml[openEnd - 1] === '/') return ['', at]
  const change = xml.indexOf('<w:sectPrChange', at)
  if (change < 0 || change > close) return [xml.slice(at, close), close]
  const changeEnd = xml.indexOf('</w:sectPrChange>', change)
  return [xml.slice(at, change), changeEnd < 0 ? close : changeEnd]
}

/** settings.xml on/off flag such as <w:evenAndOddHeaders/> (w:val="0|false" counts as off) */
const MAIL_MERGE_MAIN_TYPES: readonly MailMergeMainType[] = [
  'catalog',
  'envelopes',
  'mailingLabels',
  'formLetters',
  'email',
  'fax',
]

/** settings.xml w:mailMerge w:mainDocumentType, when the document is a mail-merge main document */
async function parseMailMergeMainType(zip: JSZip): Promise<MailMergeMainType | undefined> {
  const xml = (await zip.file('word/settings.xml')?.async('string')) ?? ''
  const val = /<w:mailMerge[\s>][\s\S]*?<w:mainDocumentType\b[^>]*\bw:val="([^"]*)"/.exec(xml)?.[1]
  return MAIL_MERGE_MAIN_TYPES.find((type) => type === val)
}

async function parseSettingsFlag(zip: JSZip, tag: string): Promise<boolean> {
  const file = zip.file('word/settings.xml')
  if (!file) return false
  return xmlFlagOn(await file.async('string'), tag)
}

/** A complex field in the part XML: its own span, its own instruction text and
 *  the fields nested inside it. */
interface FieldFrame {
  /** where the begin element starts */
  start: number
  /** where the end element ends */
  end: number
  /** the field's own instruction text (its own instrText runs only) */
  instr: string
  /** where the field's own separate element starts; -1 when it has none */
  separateStart: number
  /** where the field's own separate element ends; -1 when it has none */
  separateEnd: number
  /** the fields nested inside this one, in the order they appear */
  children: FieldFrame[]
}

/** The field tokens of a part: the fldChar markers and the instruction runs.
 *  The element bodies are bounded (a fldChar carries no content, an instrText
 *  carries its instruction), so the scan never walks the whole part twice. */
const FIELD_TOKEN_RE =
  /<w:fldChar\b[^>]*?\/>|<w:fldChar\b[^>]*?>\s*<\/w:fldChar>|<w:instrText\b[^>]*>[\s\S]*?<\/w:instrText>/g

/**
 * The complex fields of a part, as a tree. A field's span runs from its begin
 * to the end that closes it — counting the nested fields, so a child's end
 * does not close the parent (genoffice#2458). Each field carries only its own
 * instruction text: a nested child's instruction belongs to the child.
 */
function parseFieldTree(xml: string): FieldFrame[] {
  const roots: FieldFrame[] = []
  const stack: FieldFrame[] = []
  for (const match of xml.matchAll(FIELD_TOKEN_RE)) {
    const token = match[0]
    const at = match.index
    if (token.startsWith('<w:instrText')) {
      const top = stack[stack.length - 1]
      if (top) top.instr += token.replace(/<[^>]+>/g, '')
      continue
    }
    const type = /\bw:fldCharType\s*=\s*["'](begin|separate|end)["']/.exec(token)?.[1]
    if (type === 'begin') {
      const frame: FieldFrame = {
        start: at,
        end: -1,
        instr: '',
        separateStart: -1,
        separateEnd: -1,
        children: [],
      }
      const parent = stack[stack.length - 1]
      if (parent) parent.children.push(frame)
      else roots.push(frame)
      stack.push(frame)
      continue
    }
    if (type === 'separate') {
      const top = stack[stack.length - 1]
      if (top && top.separateEnd < 0) {
        top.separateStart = at
        top.separateEnd = at + token.length
      }
      continue
    }
    if (type === 'end') {
      const frame = stack.pop()
      if (frame) frame.end = at + token.length
    }
  }
  return roots
}

/**
 * A region of the part with the fields inside it rewritten: every nested field
 * is replaced by its display text.
 */
function renderFieldRegion(
  xml: string,
  from: number,
  to: number,
  children: FieldFrame[],
  page: { hasPageNumber: boolean },
): string {
  let text = ''
  let pos = from
  for (const child of children) {
    if (child.start < from || child.end > to) continue
    text += xml.slice(pos, child.start)
    text += renderField(xml, child, page)
    pos = child.end
  }
  return text + xml.slice(pos, to)
}

/** stands for `w:fldChar` in a field that is kept as a field while the others are flattened */
const KEPT_FLD_CHAR = 'w:keptFldChar'

/**
 * The display text of one field: a page-number marker for a PAGE/NUMPAGES
 * field, its cached result for anything else. A field's instruction is field
 * code and never displays, so the nested fields inside it drop out with it —
 * only the ones inside the cached result are rewritten.
 */
function renderField(xml: string, field: FieldFrame, page: { hasPageNumber: boolean }): string {
  const span = xml.slice(field.start, field.end)
  const cached = field.separateEnd < 0 ? '' : xml.slice(field.separateEnd, field.end)
  // Word formats the number with the result run's rPr; the separate run's
  // rPr (first in the span) is only the field-code formatting
  const resultRun = cached
    .match(/<w:r(?:\s[^>]*)?>[\s\S]*?<\/w:r>/g)
    ?.find((run) => run.includes('<w:t'))
  const rPr =
    (resultRun && /<w:rPr>[\s\S]*?<\/w:rPr>/.exec(resultRun)?.[0]) ||
    (/<w:rPr>[\s\S]*?<\/w:rPr>/.exec(span)?.[0] ?? '')
  // the span starts inside the begin run and ends inside the end run, so
  // the replacement closes/reopens the enclosing w:r to stay balanced
  // (the leftover edge runs end up empty and are dropped later)
  const emit = (inner: string) => `</w:r>${inner}<w:r>`
  // a locked page field shows the number it was saved with, not the page it stands on:
  // it stays a field with its result (Word's Lock Fields), its markers set aside from the strip below
  if (
    /^\s*(?:PAGE|NUMPAGES|SECTIONPAGES)\b/i.test(field.instr) &&
    field.children.length === 0 &&
    field.separateEnd >= 0 &&
    /\bw:fldLock\s*=\s*["'](?:true|1)["']/.test(/^<w:fldChar\b[^>]*>/.exec(span)?.[0] ?? '')
  )
    return span.replace(/<(\/?)w:fldChar\b/g, `<$1${KEPT_FLD_CHAR}`)
  // classify by the leading keyword: a nested child field's PAGE inside a
  // DOCPROPERTY instruction must not make the parent a PAGE field
  // (genoffice#2458 — the span is matched by nesting depth, so the parent's
  // instruction is its own and the child's instruction stays the child's)
  if (/^\s*SECTIONPAGES\b/i.test(field.instr)) {
    return emit(`<w:r>${rPr}<w:t>${SECTION_PAGES_MARK}</w:t></w:r>`)
  }
  if (/^\s*NUMPAGES\b/i.test(field.instr)) {
    return emit(`<w:r>${rPr}<w:t>${TOTAL_PAGES_MARK}</w:t></w:r>`)
  }
  if (/^\s*PAGE\b/i.test(field.instr)) {
    page.hasPageNumber = true
    return emit(`<w:r>${rPr}<w:t>${PAGE_MARK}</w:t></w:r>`)
  }
  // Keep the original run boundaries: separate/result/end may share a run,
  // whose rPr is outside this span. Rewrapping only complete result runs
  // drops those edge fragments and their formatting.
  if (field.separateEnd < 0) return emit('')
  const prefix = xml.slice(field.start, field.separateEnd)
  const instruction = prefix
    .replace(/<w:t(?:\s[^>]*)?>[\s\S]*?<\/w:t>/g, '')
    .replace(/<w:instrText[^>]*>[\s\S]*?<\/w:instrText>/g, '')
    .replace(/<w:fldChar[^>]*?(?:\/>|>[\s\S]*?<\/w:fldChar>)/g, '')
  const result = renderFieldRegion(xml, field.separateEnd, field.end, field.children, page)
  return instruction + result.replace(/<w:fldChar[^>]*?(?:\/>|>[\s\S]*?<\/w:fldChar>)/g, '')
}

/** header/footer part XML -> display content (PAGE fields shown as PAGE_MARK) */
function hfContentFromXml(
  xml: string,
  kind: 'header' | 'footer',
  theme?: ThemeColors | null,
  styles?: Map<string, StyleInfo>,
  tableMedia?: Map<string, string>,
  compatibilityMode = 0,
  themeFonts?: ThemeFonts | null,
  resolver?: ResolveCtx,
): {
  text: string
  hasPageNumber: boolean
  watermark: string | null
  watermarkPicture: PictureWatermarkInfo | null
  paras: HfParagraph[]
} {
  // Rewrite each field span (begin..end) for display. PAGE and NUMPAGES become
  // private-use markers (the renderer substitutes real numbers; a literal '#'
  // in the part text must never be mistaken for the field), dropping their
  // stale cached results; other fields (DATE, STYLEREF, ...) keep their cached
  // result runs (Word refreshes them on open). fldChar attribute matching is
  // tolerant (Pages writes w:fldLock="0" etc.; LibreOffice writes the begin
  // marker as an empty element pair, not self-closing).
  // hasPageNumber is set by the same match that emits PAGE_MARK, so the two
  // can't drift (Word may split "PAGE" across several instrText runs).
  let hasPageNumber = false
  // mc:AlternateContent carries the same textbox twice (DrawingML Choice + VML
  // Fallback); keeping both prints the content twice (e.g. duplicated "— PAGE —"
  // page numbers), so only the Choice branch feeds text/paragraph extraction
  let cleaned = xml.replace(/<mc:Fallback[^>]*>[\s\S]*?<\/mc:Fallback>/g, '')
  // rewrite the complex fields by nesting depth: a child's end must not close
  // its parent (genoffice#2458 — the lazy begin-to-end span stopped at the
  // nested end and took the child's separate/cache for the parent's)
  if (cleaned.includes('<w:fldChar')) {
    const page = { hasPageNumber: false }
    const roots = parseFieldTree(cleaned)
    let out = ''
    let pos = 0
    for (const field of roots) {
      if (field.end < 0) continue
      out += cleaned.slice(pos, field.start)
      out += renderField(cleaned, field, page)
      pos = field.end
    }
    out += cleaned.slice(pos)
    cleaned = out
    hasPageNumber = page.hasPageNumber
  }
  // <w:fldSimple w:instr=" PAGE "> single-element field form
  cleaned = cleaned.replace(
    /<w:fldSimple[^>]*w:instr\s*=\s*["']([^"']*)["'][^>]*(?:\/>|>([\s\S]*?)<\/w:fldSimple>)/g,
    (whole, instr: string, inner: string | undefined) => {
      const rPr = inner ? (/<w:rPr>[\s\S]*?<\/w:rPr>/.exec(inner)?.[0] ?? '') : ''
      if (/^\s*SECTIONPAGES\b/i.test(instr))
        return `<w:r>${rPr}<w:t>${SECTION_PAGES_MARK}</w:t></w:r>`
      if (/^\s*NUMPAGES\b/i.test(instr)) return `<w:r>${rPr}<w:t>${TOTAL_PAGES_MARK}</w:t></w:r>`
      if (/^\s*PAGE\b/i.test(instr)) {
        hasPageNumber = true
        return `<w:r>${rPr}<w:t>${PAGE_MARK}</w:t></w:r>`
      }
      return inner ?? whole
    },
  )
  // legacy <w:pgNum/> run element (pre-field page number) renders as a PAGE field
  cleaned = cleaned.replace(/<w:pgNum\s*\/>/g, () => {
    hasPageNumber = true
    return `<w:t>${PAGE_MARK}</w:t>`
  })
  return {
    text: plainText(cleaned),
    hasPageNumber,
    watermark: kind === 'header' ? readWatermarkText(xml) : null,
    watermarkPicture: kind === 'header' ? readPictureWatermark(xml) : null,
    // strip leftover field chars so the page marker parses as plain text
    paras: hfParagraphs(
      cleaned
        .replace(/<w:fldChar[^>]*?(?:\/>|>\s*<\/w:fldChar>)/g, '')
        .replaceAll(KEPT_FLD_CHAR, 'w:fldChar'),
      theme,
      styles,
      tableMedia,
      compatibilityMode,
      themeFonts,
      resolver,
    ),
  }
}

/** Plain-text content of a header/footer part referenced by any sectPr. */
async function readHeaderFooterPart(
  zip: JSZip,
  documentXml: string,
  rels: Map<string, RelInfo>,
  kind: 'header' | 'footer',
  hfType: 'default' | 'first' | 'even' = 'default',
  theme?: ThemeColors | null,
  styles?: Map<string, StyleInfo>,
  compatibilityMode = 0,
  themeFonts?: ThemeFonts | null,
  resolver?: ResolveCtx,
  sourcePath = 'word/document.xml',
): Promise<{
  text: string
  hasPageNumber: boolean
  watermark: string | null
  watermarkPicture: PictureWatermarkInfo | null
  paras: HfParagraph[]
  images?: HfImage[]
} | null> {
  const refs = hfReferenceTags(documentXml, kind)
  const typed = refs.find((r) => hfReferenceType(r) === hfType)
  // untyped references count as default (w:type is technically required but often
  // omitted); non-schema w:type="odd" is Word's default (odd-page) part too
  const ref =
    hfType === 'default'
      ? (typed ??
        refs.find((r) => hfReferenceType(r) === 'odd') ??
        refs.find((r) => hfReferenceType(r) === undefined))
      : typed
  if (!ref) return null
  const rId = hfReferenceRId(ref)
  const target = rId ? rels.get(rId)?.target : undefined
  if (!target) return null
  const path = resolveRelationshipTargetPath(sourcePath, target)
  if (!path) return null
  const file = zip.file(path)
  if (!file) return null
  const xml = stripHfDeletions(await file.async('string'))
  const content = hfContentFromXml(
    xml,
    kind,
    theme,
    styles,
    await hfTableMedia(zip, path, xml),
    compatibilityMode,
    themeFonts,
    resolver,
  )
  const images = bindHfImageAnchors(
    await hfImages(zip, path, xml, content.paras, resolver),
    content.paras,
  )
  return images.length > 0 ? { ...content, images } : content
}

/** All header/footer parts by rId (multi-section docs look them up via each section's sectPr refs) */
async function parseAllHfParts(
  zip: JSZip,
  rels: Map<string, RelInfo>,
  styles: Map<string, StyleInfo> | undefined,
  theme?: ThemeColors | null,
  compatibilityMode = 0,
  themeFonts?: ThemeFonts | null,
  resolver?: ResolveCtx,
  sourcePath = 'word/document.xml',
): Promise<Record<string, HfPartInfo>> {
  const out: Record<string, HfPartInfo> = {}
  for (const [rId, rel] of rels) {
    const kind = rel.type.endsWith('/header')
      ? 'header'
      : rel.type.endsWith('/footer')
        ? 'footer'
        : null
    if (!kind) continue
    const path = resolveRelationshipTargetPath(sourcePath, rel.target)
    if (!path) continue
    const file = zip.file(path)
    if (!file) continue
    const raw = await file.async('string')
    const xml = stripHfDeletions(raw)
    const content = hfContentFromXml(
      xml,
      kind,
      theme,
      styles,
      await hfTableMedia(zip, path, xml),
      compatibilityMode,
      themeFonts,
      resolver,
    )
    const images = bindHfImageAnchors(
      await hfImages(zip, path, xml, content.paras, resolver),
      content.paras,
    )
    // a drawing dropped with a tracked deletion would shift the ordinals the save counts
    const linked =
      xml === raw && /\br:link\s*=/.test(xml)
        ? hfLinkedPictures(xml, await parseRels(zip, path.replace(/([^/]+)$/, '_rels/$1.rels')))
        : []
    // fields are counted in the bytes the save edits: not in a part read without its deletions
    const linkFields = xml === raw ? blockLinkFields(xml) : []
    out[rId] = {
      text: content.text,
      hasPageNumber: content.hasPageNumber,
      paras: content.paras,
      ...(images.length > 0 ? { images } : {}),
      ...(linked.length > 0 ? { linkedPictures: linked } : {}),
      ...(linkFields.length > 0 ? { linkFields } : {}),
    }
  }
  return out
}

/** Word merges style-chain and direct tab stops (direct wins per position; w:val="clear" removes) */
function mergeTabStops(
  style: import('./types').TabStop[] | undefined,
  direct: import('./types').TabStop[] | undefined,
): import('./types').TabStop[] | undefined {
  if (!style?.length || !direct?.length) {
    const only = direct ?? style
    return only?.filter((s) => s.val !== 'clear')
  }
  const merged = [...style.filter((s) => !direct.some((o) => o.pos === s.pos)), ...direct]
    .filter((s) => s.val !== 'clear')
    .sort((a, b) => a.pos - b.pos)
  // duplicated positions inside one list (seen in production pPr) collapse to the first
  const out = merged.filter((s, i) => i === 0 || s.pos !== merged[i - 1].pos)
  return out.length > 0 ? out : undefined
}

/** rich paragraphs of a header/footer part (watermark/drawing paragraphs skipped) */
/** Word's Header/Footer styles reset Normal's line spacing (w:line=240): strip
 *  lines are sized by the style chain when the paragraph declares none */
/** display-only style layer: Word's built-in Header/Footer styles carry the
 *  center/right tab stops (and sometimes w:jc); direct pPr wins per property */
function hfParaStyleLayers(
  pNode: XNode,
  styles: Map<string, StyleInfo> | undefined,
): { direct: ParaFormat | undefined; d: StyleInfo['display'] } {
  const pPr = findChild(pNode, 'w:pPr')
  const direct = pPr ? extractParaFormat(pPr) : undefined
  const styleId = pPr ? attrsOf(findChild(pPr, 'w:pStyle') ?? {})['w:val'] : undefined
  return { direct, d: styleId ? styles?.get(styleId)?.display : undefined }
}

/** Face sizing an empty strip paragraph's line. Word lays the mark with its
 *  East Asian font only under w:hint="eastAsia" AND an East Asian w:lang
 *  (probe 2026-10-27: a hinted mark under lang en-US in a Korean document is a
 *  Latin-height line, not a Malgun one); otherwise the Latin font. Decided
 *  only for hinted marks and marks whose two slots name one face; other marks
 *  keep the strip's document line factor. */
function hfEmptyMarkFont(pPr: XNode | undefined, ctx: BuildContext): string | undefined {
  const rPr = pPr ? findChild(pPr, 'w:rPr') : undefined
  const hinted = attrsOf(findChild(rPr ?? {}, 'w:rFonts') ?? {})['w:hint'] === 'eastAsia'
  const mark = resolveParagraphProps(pPr, resolverOf(ctx)).mark
  const { fonts } = mark
  // an empty theme slot that only reaches the generic stand-in has no real face
  const ea =
    fonts.eaSlotEmpty && fonts.eastAsia === EMPTY_EA_THEME_FONT ? undefined : fonts.eastAsia
  // without the hint the mark's own (direct or style) Latin face sizes the
  // line: four Times New Roman sz 16 marks push the body 4 x 9.2, not 4 x 9.76
  // (Word probe 2026-10-29); a docDefaults face is the strip's inherited face
  if (!hinted) {
    const src = mark.source.ascii
    const declared = src === 'direct' || src === 'paraStyle' || src === 'tableStyle'
    return declared ? fonts.ascii : ea && ea === fonts.ascii ? ea : undefined
  }
  const eaLang = isEastAsianLangTag(mark.eastAsiaLang)
  return (eaLang ? ea : undefined) ?? fonts.ascii
}

/** display format of a strip paragraph: the direct pPr with the geometry the
 *  resolver settles through the style chain, docDefaults and compat (spacing,
 *  line, alignment, indents, borders) laid over it */
function hfStyledParaFormat(pNode: XNode, ctx: BuildContext): ParaFormat {
  const pPr = findChild(pNode, 'w:pPr')
  const direct = pPr ? extractParaFormat(pPr) : undefined
  const rctx = resolverOf(ctx)
  const eff = resolveParagraphProps(pPr, rctx)
  const ownShd = !!pPr && findChild(pPr, 'w:shd') !== undefined
  return {
    ...withoutResolvedGeometry(direct),
    ...effectiveParaFormat(eff, rctx.compat, { lineSources: hfLineSources(eff, false) }),
    // display only: a saved strip keeps the fill on its style
    ...(!ownShd && eff.shading ? { shadingDisplay: eff.shading } : {}),
  }
}

/** direction a paragraph takes from its style chain, with the side its w:jc
 *  then means; empty for a left-to-right paragraph, whose own format stands */
function hfChainDirection(
  pPr: XNode | undefined,
  ctx: BuildContext,
): Pick<ParaFormat, 'bidi' | 'align'> {
  const eff = resolveParagraphProps(pPr, resolverOf(ctx))
  if (!eff.bidi) return {}
  return { bidi: true, ...(eff.align ? { align: eff.align } : {}) }
}

function withoutResolvedGeometry(direct: ParaFormat | undefined): Partial<ParaFormat> {
  if (!direct) return {}
  const {
    align: _align,
    bidi: _bidi,
    indentLeft: _il,
    indentRight: _ir,
    indentFirstLine: _if,
    spaceBefore: _sb,
    spaceAfter: _sa,
    lineRule: _lr,
    lineRawTwips: _lt,
    lineSpacing: _ls,
    borders: _b,
    borderLines: _bl,
    borderPad: _bp,
    borderReset: _br,
    ...rest
  } = direct
  return rest
}

const hfPartShapes = new WeakMap<HfParagraph[], string[]>()

function hfBlocks(root: XNode, shape: string[]): Array<{ node: XNode; source: HfSource }> {
  const out: Array<{ node: XNode; source: HfSource }> = []
  const visit = (parent: XNode, prefix: string, bound: boolean): void => {
    let index = 0
    for (const child of childrenOf(parent)) {
      const name = nameOf(child)
      if (name === undefined || !HF_BLOCK_NAMES.has(name)) continue
      const at = `${prefix}${index++}`
      shape.push(`${at}:${name}`)
      if (name === 'w:p' || name === 'w:tbl')
        out.push({ node: child, source: bound ? { at, bound: true } : { at } })
      else if (name === 'w:customXml') visit(child, `${at}/`, bound)
      else {
        const content = findChild(child, 'w:sdtContent')
        const pr = findChild(child, 'w:sdtPr')
        const binding = pr && (findChild(pr, 'w:dataBinding') ?? findChild(pr, 'w15:dataBinding'))
        if (content) visit(content, `${at}/`, bound || !!binding)
      }
    }
  }
  visit(root, '', false)
  return out
}

/** the save asks the reader, so the two cannot disagree on which paragraphs the model has */
export function hfPartPlaces(partXml: string): HfPartPlaces {
  const styles = new Map<string, StyleInfo>()
  const resolver: ResolveCtx = {
    styles,
    numbering: new Map(),
    compat: { mode: 0, additiveParaSpacing: false, indentNotNumberingTabStop: false },
  }
  const { paras } = hfContentFromXml(
    stripHfDeletions(partXml),
    'footer',
    null,
    styles,
    undefined,
    0,
    null,
    resolver,
  )
  return {
    places: paras.flatMap((para) =>
      para.source && !para.cells
        ? [
            {
              at: para.source.at,
              ...(para.source.box ? { box: true as const } : {}),
              ...(para.source.bound ? { fixed: true as const } : {}),
              ...(para.lineOnly ? { lineOnly: true as const } : {}),
            },
          ]
        : [],
    ),
    shape: (hfPartShapes.get(paras) ?? []).join(' '),
  }
}

function hfParagraphs(
  partXml: string,
  theme?: ThemeColors | null,
  styles?: Map<string, StyleInfo>,
  tableMedia?: Map<string, string>,
  compatibilityMode = 0,
  themeFonts?: ThemeFonts | null,
  resolver?: ResolveCtx,
): HfParagraph[] {
  let parsed: XNode[]
  try {
    parsed = xmlParser.parse(partXml) as XNode[]
  } catch {
    return []
  }
  const root = parsed.find((n) => nameOf(n) === 'w:hdr' || nameOf(n) === 'w:ftr')
  if (!root) return []
  // header parts have their own rels; hyperlink targets are not resolved here
  const ctx = {
    rels: new Map(),
    noteNumbers: new Map(),
    themeColors: theme,
    themeFonts,
    styles,
    xmlSpacePreserve: attrsOf(root)['xml:space'] === 'preserve',
    ...(resolver ? { resolver } : {}),
  } as unknown as BuildContext
  const out: HfParagraph[] = []
  const runImageIds = new Set<string>()
  hfRunImageIds.set(out, runImageIds)
  const pictureLines: NonNullable<ReturnType<typeof hfPictureLines.get>> = []
  hfPictureLines.set(out, pictureLines)
  // text-anchored floating tables (w:tblpPr) hang off the paragraph that
  // follows them in markup; Word draws that paragraph first, so their rows are
  // deferred past it. Page/margin-anchored ones sit at their own coordinates
  // and the strip flow continues below them in markup order.
  const deferred: HfParagraph[] = []
  const flushDeferred = () => {
    out.push(...deferred)
    deferred.length = 0
  }
  let tblIndex = 0
  const shape: string[] = []
  hfPartShapes.set(out, shape)
  // paragraphs may sit inside (nested) w:sdt content controls (OpenXML SDK footers)
  let sawText = false
  for (const { node, source } of hfBlocks(root, shape)) {
    const { at } = source
    const name = nameOf(node)
    if (name === 'w:tbl') {
      // layout tables (logo | title | date rows): one display paragraph per row
      const rows = hfTableRowParagraphs(
        node,
        tableMedia ? ({ ...ctx, mediaByRid: tableMedia } as BuildContext) : ctx,
        compatibilityMode,
        tblIndex++,
      )
      for (const row of rows) row.source = source
      const float = hfTableFloatOf(findChild(node, 'w:tblPr'))
      if (float && (float.vertAnchor ?? 'text') === 'text') deferred.push(...rows)
      else out.push(...rows)
      continue
    }
    if (name !== 'w:p') continue
    const pNode = node
    let runs = extractRuns(pNode, ctx)
    // Word lays an inline picture out at its run position (after a tab, on the
    // text line); only a picture sharing its paragraph with text takes this
    // path, picture-only paragraphs stay on the part-level image list
    if (runs.length > 0 && tableMedia && hasDeepChildOutside(pNode, WP_INLINE, TXBX_CONTENT)) {
      runs = extractRuns(
        pNode,
        { ...ctx, mediaByRid: tableMedia } as BuildContext,
        [],
        [],
        true,
      ).flatMap((r) => {
        if (!r.image) return r
        if (/<wp:inline[\s>]/.test(r.image.xml)) {
          const id = /<wp:docPr\s[^>]*\bid="([^"]+)"/.exec(r.image.xml)?.[1]
          if (id) runImageIds.add(id)
          return r
        }
        const { image: _image, ...rest } = r
        return rest.text === '' ? [] : rest
      })
    }
    const boxed = hasDeepChild(pNode, TXBX_CONTENT) ? textboxParagraphs(pNode, ctx) : []
    for (const p of boxed) p.source = { ...source, box: true }
    // runs carrying only w:rPr are a blank line like a bare w:p (genoffice#2116)
    if (
      runs.length === 0 &&
      !hfOnlyEmptyRuns(pNode) &&
      (findChild(pNode, 'w:r') || findChild(pNode, 'w:pict'))
    ) {
      // Government-style footers keep their text (e.g. the "— PAGE —" page number)
      // inside a VML textbox shape; surface those inner paragraphs instead of dropping
      // the content. Watermark / decorative drawing paragraphs still skip.
      // A paragraph carrying only floating boxes, anchored drawings (logo
      // groups) or a floating VML shape (picture watermark) keeps its own line
      // in Word (often collapsed by w:spacing w:line): the body starts below
      // that line. Word probe 2026-09-23: a Normal-style header paragraph whose
      // only content is a picture watermark reserves a full 22.56pt line.
      if (
        (boxed.length > 0 || hasDeepChild(pNode, WP_ANCHOR) || hasFloatingVmlPicture(pNode)) &&
        boxed.every((p) => p.box) &&
        !hasDeepChildOutside(pNode, WP_INLINE, TXBX_CONTENT)
      ) {
        for (const p of boxed) p.box!.anchorPara = out.length
        out.push({ ...hfStyledParaFormat(pNode, ctx), runs: [], lineOnly: true, source })
      } else if (hasDeepChildOutside(pNode, WP_INLINE, TXBX_CONTENT)) {
        // pictures alone in their paragraph stay on the part's picture list: the
        // list tells the line each stands on, here, between the paragraphs of the text
        const ids = inlineDocPrIds(pNode)
        if (ids.length > 0) {
          const { spaceBefore, spaceAfter } = hfStyledParaFormat(pNode, ctx)
          pictureLines.push({
            ids,
            before: out.length,
            ...(spaceBefore ? { spaceBefore } : {}),
            ...(spaceAfter ? { spaceAfter } : {}),
            at,
            ...(sawText ? {} : { lead: true as const }),
          })
        }
      }
      out.push(...boxed)
      flushDeferred()
      continue
    }
    // floating boxes sharing the paragraph with text: surfaced after it and
    // anchored to it (paragraph-relative offsets measure from that paragraph)
    const anchoredBoxes = boxed.filter((p) => p.box)
    for (const p of anchoredBoxes) p.box!.anchorPara = out.length
    const pPr = findChild(pNode, 'w:pPr')
    const { direct, d } = hfParaStyleLayers(pNode, styles)
    // absolute position tabs (w:ptab): carry their own alignment, ignore stops.
    // Indexed by overall tab order — regular w:tab occupies a slot as undefined,
    // so mixed tab/ptab paragraphs keep their alignments on the right segment.
    const ptabAligns: Array<'left' | 'center' | 'right' | undefined> = []
    let sawPtab = false
    const walkTabs = (n: XNode): void => {
      for (const c of childrenOf(n)) {
        const name = nameOf(c)
        if (name === 'w:pPr') continue
        if (name === 'w:tab') ptabAligns.push(undefined)
        else if (name === 'w:ptab') {
          sawPtab = true
          const a = attrsOf(c)['w:alignment']
          ptabAligns.push(a === 'center' ? 'center' : a === 'right' ? 'right' : 'left')
        } else walkTabs(c)
      }
    }
    walkTabs(pNode)
    // w:framePr frames (page-number "1" floated at the right margin): the frame
    // shares the following paragraph's flow line instead of stacking above it
    const framePr = pPr ? findChild(pPr, 'w:framePr') : undefined
    const frameAttrs = framePr ? attrsOf(framePr) : undefined
    const xAlign = frameAttrs && !frameAttrs['w:dropCap'] ? frameAttrs['w:xAlign'] : undefined
    const frameXAlign =
      xAlign === 'right' || xAlign === 'outside'
        ? ('right' as const)
        : xAlign === 'center'
          ? ('center' as const)
          : xAlign === 'left' || xAlign === 'inside'
            ? ('left' as const)
            : undefined
    const mergedStops = mergeTabStops(d?.tabStops, direct?.tabStops)
    // a blank strip line is sized by its paragraph mark, else by the style's run
    // size; space-only runs never size a line, so such a paragraph is blank too
    // (Word probe 2026-10-29: a sz 32 space under a sz 16 mark is a sz 16 line)
    const styleId = pPr ? attrsOf(findChild(pPr, 'w:pStyle') ?? {})['w:val'] : undefined
    const blank = runs.every((r) => !r.image && /^[ \u00a0\u3000]*$/.test(r.text))
    const emptySz = blank
      ? (emptyParaSizeHalfPoints(pNode, pPr) ??
        (styleId ? styles?.get(styleId)?.display?.sizeHalfPoints : undefined))
      : undefined
    const emptyFont = blank ? hfEmptyMarkFont(pPr, ctx) : undefined
    out.push({
      ...hfStyledParaFormat(pNode, ctx),
      ...(mergedStops ? { tabStops: mergedStops } : {}),
      ...(sawPtab ? { ptabAligns } : {}),
      ...(frameXAlign ? { frameXAlign } : {}),
      ...(emptySz ? { emptyRunSizeHalfPoints: emptySz } : {}),
      ...(emptyFont ? { emptyRunFont: emptyFont } : {}),
      ...(styleId && styles?.has(styleId) ? { styleId } : {}),
      runs,
      source,
    })
    sawText = true
    out.push(...anchoredBoxes)
    flushDeferred()
  }
  flushDeferred()
  // empty paragraphs stay, even when the whole part is blank: Word lays them
  // out and their height pushes the body when it exceeds the margin
  return out
}

type HfRawCell = {
  tc: XNode
  tcPr?: XNode
  gridStart: number
  span: number
  widthTwips: number
  widthIsPct: boolean
  vMergeContinue: boolean
  borders?: CellBorders
}

const NO_BORDER: CellBorder = { style: 'none' }

function hfOnlyEmptyRuns(pNode: XNode): boolean {
  return childrenOf(pNode).every((c) => {
    const name = nameOf(c)
    if (name === 'w:pPr') return true
    return name === 'w:r' && childrenOf(c).every((rc) => nameOf(rc) === 'w:rPr')
  })
}

function hfLine(b: CellBorder | undefined): CellBorder | undefined {
  return b && b.style !== 'none' && b.style !== 'nil' ? b : undefined
}

/** Resolved per-side borders of a layout-table cell (w:tcBorders over
 *  w:tblBorders): each line shared between two cells is assigned to one of
 *  them (the earlier cell's right / bottom) so it never paints twice, and
 *  a vertically merged cell keeps no line through its interior. */
function hfCellBorders(
  rows: HfRawCell[][],
  r: number,
  c: number,
  tbl: TableBorders | undefined,
): CellBorders | undefined {
  const cell = rows[r][c]
  const own = cell.borders
  const below = rows[r + 1]
  const covering = (row: HfRawCell[], col: number) =>
    row.find((x) => x.gridStart <= col && col < x.gridStart + x.span)
  let bottom: CellBorder | undefined
  if (!below) bottom = own?.bottom ?? tbl?.bottom
  else {
    for (let col = cell.gridStart; col < cell.gridStart + cell.span; col++) {
      const under = covering(below, col)
      const line = under?.vMergeContinue
        ? NO_BORDER
        : (own?.bottom ?? under?.borders?.top ?? tbl?.insideH)
      if (hfLine(line)) {
        bottom = line
        break
      }
      bottom ??= line
    }
  }
  const next = rows[r][c + 1]
  const right = next
    ? (own?.right ?? next.borders?.left ?? tbl?.insideV)
    : (own?.right ?? tbl?.right)
  // inner lines belong to the cell above / to the left (own top and left feed
  // their resolution there); only the table's first row and column paint them
  const top = r === 0 ? (own?.top ?? tbl?.top) : undefined
  const left = c === 0 ? (own?.left ?? tbl?.left) : undefined
  const out: CellBorders = {}
  if (hfLine(top)) out.top = top
  if (hfLine(left)) out.left = left
  if (hfLine(bottom)) out.bottom = bottom
  if (hfLine(right)) out.right = right
  return Object.keys(out).length > 0 ? out : undefined
}

/** header/footer top-level table → one paragraph per row, cells as columns */
function hfTableRowParagraphs(
  tbl: XNode,
  ctx: BuildContext,
  compatibilityMode: number,
  tblIndex?: number,
): HfParagraph[] {
  const tblPr = findChild(tbl, 'w:tblPr')
  const styleId = attrsOf(findChild(tblPr ?? {}, 'w:tblStyle') ?? {})['w:val']
  const styleTable = styleId ? ctx.styles?.get(styleId)?.tableDisplay : undefined
  const tblBorders = mergedBorderLinesOf(tblPr, 'w:tblBorders', true) ?? styleTable?.borders
  const tblMar = cellMarginsOf(findChild(tblPr ?? {}, 'w:tblCellMar')) ?? styleTable?.cellMarTwips
  const tblInd = attrsOf(findChild(tblPr ?? {}, 'w:tblInd') ?? {})
  const indRaw = !tblInd['w:type'] || tblInd['w:type'] === 'dxa' ? Number(tblInd['w:w']) : 0
  // legacy layout (Word 2010 and before) measures tblInd to the cell text, so
  // the left border sits one cell margin further out; Word 2013+ to the border
  const indentTwips =
    (Number.isFinite(indRaw) ? indRaw : 0) -
    // table-layout: allow — the table's indent, not a column width
    (compatibilityMode >= 15 ? 0 : (tblMar?.left ?? DEFAULT_TABLE_CELL_MAR))
  const bidiVisual = boolProp(tblPr ?? {}, 'w:bidiVisual')
  const tblJc = attrsOf(findChild(tblPr ?? {}, 'w:jc') ?? {})['w:val']
  const align =
    tblJc === 'center' ? 'center' : tblJc === 'right' || tblJc === 'end' ? 'right' : undefined
  const float = hfTableFloatOf(tblPr)
  const rowBase: HfTableRow = {
    indentTwips,
    tabOverflow: compatibilityMode >= 15 ? 'wrap' : 'clip',
    ...(bidiVisual ? { bidiVisual: true } : {}),
    ...(align ? { align } : {}),
    ...(float ? { float } : {}),
    ...(resolverOf(ctx).compat.additiveParaSpacing ? { additiveSpacing: true } : {}),
  }
  const { gridCols, tblWidth, pctWidth } = hfTableGrid(tbl, tblPr)
  if (tblWidth > 0) rowBase.widthTwips = tblWidth
  const trs = childrenThroughSdt(tbl, 'w:tr')
  const rawRows: HfRawCell[][] = trs.map((tr) => {
    let col = 0
    return childrenThroughSdt(tr, 'w:tc').map((tc) => {
      const tcPr = findChild(tc, 'w:tcPr')
      const span = Number(attrsOf(findChild(tcPr ?? {}, 'w:gridSpan') ?? {})['w:val']) || 1
      const { widthTwips, widthIsPct } = hfCellWidth(tcPr, gridCols, col, span)
      const vMerge = findChild(tcPr ?? {}, 'w:vMerge')
      const cell: HfRawCell = {
        tc,
        tcPr,
        gridStart: col,
        span,
        widthTwips,
        widthIsPct,
        vMergeContinue: Boolean(vMerge) && attrsOf(vMerge!)['w:val'] !== 'restart',
        borders: mergedBorderLinesOf(tcPr, 'w:tcBorders', false),
      }
      col += span
      return cell
    })
  })
  // w:left / w:right borders are physical sides: resolve neighbours in visual order
  const visualRows = bidiVisual ? rawRows.map((row) => [...row].reverse()) : rawRows
  // declared widths hold as absolute columns unless the table (or a cell) is
  // sized as a percentage of the strip; then the cells share the row
  const absolute =
    !pctWidth && rawRows.every((row) => row.every((c) => !c.widthIsPct && c.widthTwips > 0))
  const out: HfParagraph[] = []
  rawRows.forEach((raw, r) => {
    const trPr = findChild(trs[r], 'w:trPr')
    const trHeight = attrsOf(findChild(trPr ?? {}, 'w:trHeight') ?? {})
    const heightTwips = Number(trHeight['w:val'])
    const row: HfTableRow = {
      ...rowBase,
      ...(heightTwips > 0
        ? { heightTwips, heightRule: trHeight['w:hRule'] === 'exact' ? 'exact' : 'atLeast' }
        : {}),
      ...(tblIndex != null ? { source: { tbl: tblIndex, tr: r } } : {}),
    }
    const total = raw.reduce((s, c) => s + c.widthTwips, 0)
    const cells = raw.map((rc, c): HfTableCell => {
      const content = hfCellContent(rc.tc, ctx, styleId)
      const vAlign = attrsOf(findChild(rc.tcPr ?? {}, 'w:vAlign') ?? {})['w:val']
      const tcMar = cellMarginsOf(findChild(rc.tcPr ?? {}, 'w:tcMar'))
      const mar = tblMar || tcMar ? { ...tblMar, ...tcMar } : undefined
      const borders = hfCellBorders(visualRows, r, bidiVisual ? raw.length - 1 - c : c, tblBorders)
      const vSpan = rc.vMergeContinue ? 1 : hfVSpanOf(rawRows, r, rc.gridStart)
      return {
        ...content,
        ...(vSpan > 1 ? { vSpan } : {}),
        ...(rc.vMergeContinue ? { vMergeContinue: true as const } : {}),
        ...(total > 0 && rc.widthTwips > 0 ? { widthPct: (rc.widthTwips / total) * 100 } : {}),
        ...(absolute ? { widthTwips: rc.widthTwips } : {}),
        ...(borders ? { borders } : {}),
        ...(vAlign === 'center' || vAlign === 'bottom' ? { vAlign } : {}),
        ...(mar ? { marTwips: mar } : {}),
      }
    })
    // bordered / shaded-only rows still render (banner bars with no text)
    if (
      cells.some(
        (c) =>
          c.paras.some((rs) => rs.some((r) => r.text !== '' || r.image)) || c.fill || c.borders,
      )
    ) {
      const rowPara: HfParagraph = { runs: [], cells, row }
      out.push(rowPara)
      const ids = anchorDocPrIds(trs[r])
      if (ids.length > 0) hfRowAnchorIds.set(rowPara, ids)
    }
  })
  return out
}

/** rows a w:vMerge restart cell at `col` spans: itself plus the continuation cells below */
function hfVSpanOf(rows: HfRawCell[][], r: number, col: number): number {
  let span = 1
  for (let k = r + 1; k < rows.length; k++) {
    const under = rows[k].find((x) => x.gridStart <= col && col < x.gridStart + x.span)
    if (!under?.vMergeContinue) break
    span++
  }
  return span
}

/** w:tblpPr of a header/footer layout table; undefined when the table is in flow */
function hfTableFloatOf(tblPr: XNode | undefined): HfTableFloat | undefined {
  const pos = findChild(tblPr ?? {}, 'w:tblpPr')
  if (!pos) return undefined
  const a = attrsOf(pos)
  const anchor = (v: string | undefined) =>
    v === 'page' || v === 'margin' || v === 'text' ? v : undefined
  const x = Number(a['w:tblpX'])
  const y = Number(a['w:tblpY'])
  const xSpec = a['w:tblpXSpec']
  const horzAnchor = anchor(a['w:horzAnchor'])
  const vertAnchor = anchor(a['w:vertAnchor'])
  return {
    ...(Number.isFinite(x) ? { xTwips: x } : {}),
    ...(Number.isFinite(y) ? { yTwips: y } : {}),
    ...(horzAnchor ? { horzAnchor } : {}),
    ...(vertAnchor ? { vertAnchor } : {}),
    ...(xSpec === 'left' ||
    xSpec === 'center' ||
    xSpec === 'right' ||
    xSpec === 'inside' ||
    xSpec === 'outside'
      ? { xSpec }
      : {}),
  }
}

/** Cell content in document order, nested layout tables flattened into the cell
 *  (their cell text, alignment and shading would otherwise be dropped). */
function hfCellContent(
  tc: XNode,
  ctx: BuildContext,
  tableStyleId?: string,
): {
  paras: Run[][]
  paraProps?: HfTableCell['paraProps']
  align?: HfTableCell['align']
  fill?: string
  locked?: true
} {
  const paras: Run[][] = []
  const paraProps: NonNullable<HfTableCell['paraProps']> = []
  let align: HfTableCell['align']
  const shd = attrsOf(findChild(findChild(tc, 'w:tcPr') ?? {}, 'w:shd') ?? {})['w:fill']
  let fill = shd && shd !== 'auto' ? stripHash(shd) : undefined
  let sawNested = false
  const rctx = cellResolverOf(ctx, tableStyleId, [])
  const nodes = childrenThroughSdt(tc, ['w:p', 'w:tbl'])
  for (const node of nodes) {
    if (nameOf(node) === 'w:tbl') {
      sawNested = true
      const nestedStyle = attrsOf(findChild(findChild(node, 'w:tblPr') ?? {}, 'w:tblStyle') ?? {})[
        'w:val'
      ]
      for (const tr of childrenThroughSdt(node, 'w:tr')) {
        for (const inner of childrenThroughSdt(tr, 'w:tc')) {
          const c = hfCellContent(inner, ctx, nestedStyle)
          paras.push(...c.paras)
          paraProps.push(...(c.paraProps ?? c.paras.map(() => undefined)))
          align ??= c.align
          fill ??= c.fill
        }
      }
      continue
    }
    // anchored pictures stay in the part-level image list (page positioning);
    // a run carrying both text and an anchored drawing keeps its text
    paras.push(
      extractRuns(node, ctx, [], [], true).flatMap((r) => {
        if (
          !r.image ||
          (!/<wp:anchor[\s>]/.test(r.image.xml) && !/position:\s*absolute/.test(r.image.xml))
        )
          return r
        const { image: _image, ...rest } = r
        return rest.text === '' ? [] : rest
      }),
    )
    const pPr = findChild(node, 'w:pPr')
    const eff = resolveParagraphProps(pPr, rctx)
    const sp = effectiveSpacingTwips(eff, rctx.compat)
    // Word drops HTML auto spacing at the cell's top and bottom edge
    if (node === nodes[0] && eff.spacing.beforeAuto) sp.before = 0
    if (node === nodes[nodes.length - 1] && eff.spacing.afterAuto) sp.after = 0
    // the paragraph / table style's run size: runs without their own w:sz
    // inherit it, docDefaults stay with the strip base size
    const styleSize =
      eff.mark.source.sizeHalfPoints === 'paraStyle' ||
      eff.mark.source.sizeHalfPoints === 'tableStyle'
        ? eff.mark.sizeHalfPoints
        : undefined
    const bdr = eff.borders ? paraBordersOf(eff.borders) : undefined
    const props: NonNullable<HfTableCell['paraProps']>[number] = {
      ...(eff.align ? { align: eff.align } : {}),
      ...(eff.bidi ? { bidi: true } : {}),
      ...(eff.indent.left ? { indentLeft: eff.indent.left } : {}),
      ...(eff.indent.right ? { indentRight: eff.indent.right } : {}),
      ...(eff.indent.firstLine ? { indentFirstLine: eff.indent.firstLine } : {}),
      ...(bdr?.borders ? { borders: bdr.borders } : {}),
      ...(bdr?.borderLines ? { borderLines: bdr.borderLines } : {}),
      ...(bdr?.borderPad ? { borderPad: bdr.borderPad } : {}),
      ...(sp.before ? { spaceBefore: sp.before } : {}),
      ...(sp.after ? { spaceAfter: sp.after } : {}),
      ...(eff.tabStops.length ? { tabStops: eff.tabStops } : {}),
      ...effectiveLineFormat(
        hfLineSources(eff, true).includes(eff.source.line) ? eff.spacing.line : undefined,
      ),
      ...(eff.styleId ? { styleId: eff.styleId } : {}),
      ...(styleSize ? { sizeHalfPoints: styleSize } : {}),
      ...(eff.wordWrap === false ? { wordWrap: false } : {}),
    }
    paraProps.push(Object.keys(props).length > 0 ? props : undefined)
    if (!align && props.align) align = props.align
  }
  // the mandatory empty paragraph after a nested table is layout noise
  if (sawNested) {
    while (paras.length > 0 && paras[paras.length - 1].length === 0) {
      paras.pop()
      paraProps.pop()
    }
  }
  return {
    paras,
    ...(paraProps.some(Boolean) ? { paraProps } : {}),
    ...(align ? { align } : {}),
    ...(fill ? { fill } : {}),
    ...(sawNested ? { locked: true } : {}),
  }
}

/** text paragraphs nested inside textbox shapes (VML v:textbox / DrawingML wps:txbx → w:txbxContent) */
function textboxParagraphs(pNode: XNode, ctx: BuildContext): HfParagraph[] {
  const out: HfParagraph[] = []
  const walk = (node: XNode, box: HfTextBox | undefined) => {
    const name = nameOf(node)
    if (name === 'w:txbxContent') {
      for (const inner of findChildren(node, 'w:p')) {
        const runs = extractRuns(inner, ctx)
        if (runs.length === 0) continue
        const pPr = findChild(inner, 'w:pPr')
        // content of a floating box draws at the anchor, not in the strip flow:
        // it must not push the body down (Word), only display does
        out.push({
          ...(pPr ? extractParaFormat(pPr, ctx.themeColors) : {}),
          ...hfChainDirection(pPr, ctx),
          runs,
          ...(box ? { boxAnchored: true, box } : {}),
        })
      }
      return
    }
    let next = box
    if (name === 'wp:anchor') next = hfTextBoxOfAnchor(node)
    else if (name?.startsWith('v:') && /position:\s*absolute/.test(attrsOf(node)['style'] ?? '')) {
      next = hfTextBoxOfVml(node)
    } else if (box && name === 'wps:bodyPr') {
      readBodyPr(node, box)
    } else if (box && name === 'v:textbox') {
      readVmlInset(node, box)
    }
    for (const child of childrenOf(node)) walk(child, next)
  }
  walk(pNode, undefined)
  return out
}

let hfTextBoxSeq = 0
/** Word's textbox text insets (0.1in / 0.05in) when the shape declares none */
const TEXTBOX_INSETS_PX = [9.6, 4.8, 9.6, 4.8]

/** placement of a header/footer textbox from its wp:anchor */
function hfTextBoxOfAnchor(anchor: XNode): HfTextBox {
  const box: HfTextBox = { id: ++hfTextBoxSeq }
  const attrs = attrsOf(anchor)
  if (attrs['behindDoc'] === '1' || attrs['behindDoc'] === 'true') box.behind = true
  const ext = attrsOf(findChild(anchor, 'wp:extent') ?? {})
  const cx = parseInt(ext['cx'] ?? '', 10)
  const cy = parseInt(ext['cy'] ?? '', 10)
  if (cx > 0) box.widthPx = Math.round(cx / EMU_PER_PX)
  if (cy > 0) box.heightPx = Math.round(cy / EMU_PER_PX)
  // the shape's own spPr carries the display transform and outline: the
  // rotation and stroke the strip renderer draws (Word turns header shapes
  // like body ones — a rotated banner must not read as a straight one)
  const wsp = findChild(
    findChild(findChild(anchor, 'a:graphic') ?? {}, 'a:graphicData') ?? {},
    'wps:wsp',
  )
  const spPr = findChild(wsp ?? {}, 'wps:spPr')
  if (spPr) {
    const rot = parseInt(attrsOf(findChild(spPr, 'a:xfrm') ?? {})['rot'] ?? '', 10)
    if (Number.isFinite(rot) && rot !== 0) box.rotDeg = Math.round(rot / 60000)
    const ln = findChild(spPr, 'a:ln')
    const lnW = parseInt(ln ? (attrsOf(ln)['w'] ?? '') : '', 10)
    if (Number.isFinite(lnW) && lnW > 0) box.borderWidthPx = emuToPx(lnW)
    const stroke = attrsOf(findChild(findChild(ln ?? {}, 'a:solidFill') ?? {}, 'a:srgbClr') ?? {})[
      'val'
    ]
    if (stroke) box.borderColor = stroke
  }
  for (const child of childrenOf(anchor)) {
    const wrap = /^wp:wrap(None|Square|Tight|Through|TopAndBottom)$/.exec(nameOf(child) ?? '')?.[1]
    if (wrap)
      box.wrap = wrap === 'TopAndBottom' ? 'topBottom' : (wrap.toLowerCase() as HfTextBox['wrap'])
  }
  readAnchorPos(serializeXNode(anchor), box)
  return box
}

/** placement of a header/footer textbox from an absolutely positioned VML shape's style */
/** VML CSS length in px: pt / in / cm / mm / px / pc, unitless = pt (Word writes bare 0) */
function vmlLengthPx(raw: string | undefined): number | undefined {
  const m = /^\s*(-?[\d.]+)\s*(pt|in|cm|mm|px|pc)?\s*$/.exec(raw ?? '')
  if (!m) return undefined
  const v = parseFloat(m[1])
  if (!Number.isFinite(v)) return undefined
  const perIn: Record<string, number> = { pt: 72, in: 1, cm: 2.54, mm: 25.4, px: 96, pc: 6 }
  return Math.round((v / (perIn[m[2] ?? 'pt'] ?? 72)) * 96 * 100) / 100
}

function hfTextBoxOfVml(shape: XNode): HfTextBox {
  const box: HfTextBox = { id: ++hfTextBoxSeq }
  const style = attrsOf(shape)['style'] ?? ''
  const px = (prop: string): number | undefined => {
    const v = vmlLengthPx(new RegExp(`(?:^|;)\\s*${prop}:([^;]+)`).exec(style)?.[1])
    return v === undefined ? undefined : Math.round(v)
  }
  const w = px('width')
  const h = px('height')
  if (w !== undefined && w > 0) box.widthPx = w
  if (h !== undefined && h > 0) box.heightPx = h
  if (/z-index:\s*-/.test(style)) box.behind = true
  const posH = /mso-position-horizontal:(\w+)/.exec(style)?.[1]
  const posV = /mso-position-vertical:(\w+)/.exec(style)?.[1]
  const relH = /mso-position-horizontal-relative:([\w-]+)/.exec(style)?.[1]
  const relV = /mso-position-vertical-relative:([\w-]+)/.exec(style)?.[1]
  const x = px('margin-left')
  const y = px('margin-top')
  if (posH === 'left' || posH === 'center' || posH === 'right') box.posH = posH
  else if (x !== undefined) {
    box.posXPx = x
    box.posHRel = anchorRelH(relH)
  }
  if (posV === 'top' || posV === 'center' || posV === 'bottom') box.posV = posV
  else if (y !== undefined) {
    box.posYPx = y
    box.posVRel = relV === 'margin' ? 'margin' : anchorRelV(relV ?? 'text')
  }
  const wrap = attrsOf(findChild(shape, 'w10:wrap') ?? {})['type']
  if (wrap === 'none' || wrap === 'square' || wrap === 'tight' || wrap === 'through')
    box.wrap = wrap
  else if (wrap === 'topAndBottom') box.wrap = 'topBottom'
  // the VML shape's own style carries the same display transform and stroke
  // as a DrawingML spPr (legacy .doc conversions rotate banners this way);
  // the shared helper normalizes the negative / 360+ and 1/65536-degree forms
  const rot = vmlRotationDeg(style)
  if (rot != null) box.rotDeg = rot
  // stroke lives on the shape's attributes (style-attribute stroke props are a
  // form Word does not write), gated like the body path: VML strokes default
  // to on/black unless stroked="f" or a v:stroke child switches them off
  const shapeAttrs = attrsOf(shape)
  if (!vmlFlagOff(shapeAttrs['stroked']) && !vmlStrokeChildOff(shape)) {
    box.borderColor = vmlColorHex(shapeAttrs['strokecolor']) ?? '000000'
    const weight = vmlStrokeWeightPx(shapeAttrs['strokeweight'])
    if (weight !== undefined) box.borderWidthPx = weight
  }
  return box
}

/** wps:bodyPr insets (EMU) and vertical anchor of a DrawingML textbox */
function readBodyPr(bodyPr: XNode, box: HfTextBox): void {
  const a = attrsOf(bodyPr)
  const ins = (name: string, dflt: number) => {
    const v = parseInt(a[name] ?? '', 10)
    return Math.round(((Number.isFinite(v) ? v : dflt) / EMU_PER_PX) * 100) / 100
  }
  box.insets = [ins('lIns', 91440), ins('tIns', 45720), ins('rIns', 91440), ins('bIns', 45720)]
  if (a['anchor'] === 'ctr') box.vAlign = 'center'
  else if (a['anchor'] === 'b') box.vAlign = 'bottom'
  if (a['wrap'] === 'none') box.nowrap = true
  if (findChild(bodyPr, 'a:spAutoFit')) box.autofit = true
}

/** v:textbox inset="l,t,r,b" (pt / in / unitless pt; missing entries keep Word's defaults) */
function readVmlInset(textbox: XNode, box: HfTextBox): void {
  if (/mso-fit-shape-to-text:\s*t/.test(attrsOf(textbox)['style'] ?? '')) box.autofit = true
  const raw = attrsOf(textbox)['inset']
  if (!raw) return
  const parts = raw.split(',')
  box.insets = TEXTBOX_INSETS_PX.map((d, i) => vmlLengthPx(parts[i]) ?? d) as [
    number,
    number,
    number,
    number,
  ]
}

async function parseNotesPart(
  zip: JSZip,
  kind: 'footnote' | 'endnote',
  ctx: BuildContext,
): Promise<{ notes: NoteInfo[]; separator?: NoteSeparator }> {
  const file = zip.file(NOTE_PART_PATH[kind])
  if (!file) return { notes: [] }
  const xml = await file.async('string')
  const read = noteParagraphReader(ctx)
  const separator = parseNoteSeparator(xml, kind, read)
  return { notes: parseNotesXml(xml, kind, read), ...(separator ? { separator } : {}) }
}

/** reader for a notes part on its own (no styles: builtin defaults; tests, tools) */
export function standaloneNoteParagraphReader(): NoteParagraphReader {
  const styles = new Map<string, StyleInfo>()
  return noteParagraphReader({
    rels: new Map(),
    noteNumbers: new Map(),
    styles,
    xmlSpacePreserve: false,
    resolver: {
      styles,
      numbering: new Map(),
      compat: { mode: 0, additiveParaSpacing: false, indentNotNumberingTabStop: false },
    },
  } as unknown as BuildContext)
}

/** NoteParagraphReader over a <w:p> slice: extractRuns for the text, the
 *  resolver (FootnoteText / EndnoteText chain, docDefaults) for the base
 *  run look and the paragraph spacing */
function noteParagraphReader(ctx: BuildContext): NoteParagraphReader {
  const rctx = resolverOf(ctx)
  return (pXml) => {
    let pNode: XNode | undefined
    try {
      pNode = (xmlParser.parse(pXml) as XNode[]).find((n) => nameOf(n) === 'w:p')
    } catch {
      pNode = undefined
    }
    const pPr = pNode ? findChild(pNode, 'w:pPr') : undefined
    const eff = resolveParagraphProps(pPr, rctx)
    const base = resolveRunProps(undefined, eff, rctx)
    const runs = pNode
      ? extractRuns(pNode, ctx)
          .filter((r) => r.text && !r.image)
          .map((r) => noteRunOf(r, base))
      : []
    const sp = effectiveSpacingTwips(eff, rctx.compat)
    const line = eff.spacing.line
    const { left, right, firstLine } = eff.indent
    return {
      runs,
      ...(eff.styleId ? { styleId: eff.styleId } : {}),
      ...(eff.bidi ? { bidi: true } : {}),
      format: {
        ...(eff.align ? { align: eff.align } : {}),
        ...(left ? { indentLeftTwips: left } : {}),
        ...(right ? { indentRightTwips: right } : {}),
        ...(firstLine ? { indentFirstLineTwips: firstLine } : {}),
        ...(eff.widowControl ? {} : { widowControl: false as const }),
        ...(eff.keepLines ? { keepLines: true as const } : {}),
      },
      spacing: {
        beforeTwips: sp.before,
        afterTwips: sp.after,
        ...(line ? { lineRule: line.rule, lineRawTwips: line.raw } : {}),
      },
    }
  }
}

/** a note display run: the run's direct look over the paragraph's resolved base */
function noteRunOf(run: Run, base: EffectiveRPr): NoteRun {
  const out: NoteRun = { text: run.text }
  const cs = run.effective?.cs ? run.effective : undefined
  if (run.bold ?? cs?.bold ?? base.bold) out.bold = true
  if (run.italic ?? cs?.italic ?? base.italic) out.italic = true
  if (run.underline ?? base.underline) out.underline = true
  if (run.strike ?? base.strike) out.strike = true
  const color = run.color ?? base.color
  if (color && /^[0-9A-Fa-f]{6}$/.test(color)) out.color = color.toUpperCase()
  const size =
    run.sizeHalfPoints ??
    cs?.sizeHalfPoints ??
    (base.source.sizeHalfPoints !== 'builtin' ? base.sizeHalfPoints : undefined)
  if (size) out.sizeHalfPoints = size
  const fontAscii = run.fontAscii ?? base.fonts.ascii
  if (fontAscii) out.fontAscii = fontAscii
  const caps = run.caps ?? base.caps
  if (caps === 'all' || caps === 'small') out.caps = caps
  if (run.textOutline) out.textOutline = run.textOutline
  const vertAlign = run.effective?.vertAlign ?? run.vertAlign
  if (vertAlign) out.vertAlign = vertAlign
  if (run.ins) out.ins = run.ins
  if (run.del) out.del = run.del
  return out
}

async function parseSources(
  zip: JSZip,
): Promise<{ sources: SourceInfo[]; style: CitationStyleId | null }> {
  const path = await findSourcesPart(zip)
  if (!path) return { sources: [], style: null }
  const xml = await zip.file(path)!.async('string')
  return { sources: parseSourcesXml(xml), style: citationStyleOfXml(xml) }
}

async function parseTheme(zip: JSZip): Promise<{
  fonts: ThemeFonts | null
  colors: ThemeColors | null
  /** a:lnStyleLst widths (EMU) that a shape's a:lnRef idx picks from */
  lineWidths?: number[]
  /** the theme w:rFonts references resolve against: the document's, else Word's own */
  rFonts: ThemeFonts
  /** w:themeFontLang of a document with no theme part */
  lang?: Pick<ThemeFonts, 'eaLang' | 'bidiLang'>
}> {
  // no theme part: Word still resolves schemeClr/themeColor references
  // against the built-in Office palette, so a missing part must not null out
  // the color context (themeless docx4j/mc test docs, sample real_run2 09/10)
  const file = zip.file(THEME_PART_PATH)
  const xml = file ? await file.async('string') : undefined
  const fonts = xml ? readThemeFonts(xml) : null
  const { eaLang, bidiLang } = await readThemeFontLang(zip)
  const rFonts = fonts ?? builtInThemeFonts()
  if (eaLang) rFonts.eaLang = eaLang
  if (bidiLang) rFonts.bidiLang = bidiLang
  const colors = xml ? readThemeColors(xml) : { ...DEFAULT_THEME_COLORS }
  const lang = !fonts && (eaLang || bidiLang) ? { eaLang, bidiLang } : undefined
  const lineWidths = xml ? readThemeLineWidths(xml) : undefined
  return { fonts, colors, rFonts, ...(lineWidths ? { lineWidths } : {}), ...(lang ? { lang } : {}) }
}

/** settings.xml w:themeFontLang w:eastAsia / w:bidi */
async function readThemeFontLang(zip: JSZip): Promise<{ eaLang?: string; bidiLang?: string }> {
  const file = zip.file('word/settings.xml')
  if (!file) return {}
  const tag = /<w:themeFontLang\b[^>]*>/.exec(await file.async('string'))?.[0]
  if (!tag) return {}
  return {
    eaLang: /\bw:eastAsia="([^"]+)"/.exec(tag)?.[1],
    bidiLang: /\bw:bidi="([^"]+)"/.exec(tag)?.[1],
  }
}

/** display size (wp:extent), paragraph alignment and wrap mode of an image paragraph */
type ImageMeta = Pick<
  Block,
  | 'imageWidthPx'
  | 'imageHeightPx'
  | 'imageBand'
  | 'imageLeadingText'
  | 'imageLeadingFont'
  | 'imageLeadingExplicitSpaceWidthPx'
  | 'imageLeadingImplicitSpaceCount'
  | 'imageParagraphIndentLeft'
  | 'imageParagraphIndentRight'
  | 'imageParagraphIndentFirstLine'
  | 'imageParagraphSpaceBefore'
  | 'imageParagraphSpaceAfter'
  | 'imageParagraphSpaceBeforeAuto'
  | 'imageParagraphSpaceAfterAuto'
  | 'imageParagraphAdditiveSpacing'
  | 'imageParagraphLineTwips'
  | 'imageParagraphLineRule'
  | 'imageMarkFont'
  | 'imageMarkFontEastAsia'
  | 'imageMarkSizeHalfPoints'
  | 'imageEffectExtentTopPx'
  | 'imageEffectExtentBottomPx'
  | 'imageAlign'
  | 'imageIndentLeftTwips'
  | 'imageWrap'
  | 'imageWrapDistTopEmu'
  | 'imageWrapDistBottomEmu'
  | 'imageWrapDistLeftEmu'
  | 'imageWrapDistRightEmu'
  | 'imageZOrder'
  | 'imageOffsetXEmu'
  | 'imageOffsetYEmu'
  | 'imageRelV'
  | 'imageRelH'
  | 'imageAnchorLocked'
  | 'imagePosH'
  | 'imagePosV'
  | 'imageRotDeg'
  | 'imageFlipH'
  | 'imageFlipV'
  | 'imageAlt'
  | 'imageCrop'
  | 'imageEffects'
  | 'imageFillRect'
  | 'imageBorder'
> & {
  /** wp:anchor allowOverlap="0": Word displaces the object out of a colliding anchor's box */
  imageNoOverlap?: boolean
}

/** a:lum / a:grayscl / a:biLevel / a:duotone inside the picture's a:blip → display recolor */
function blipEffectsOf(xml: string, theme?: ThemeColors | null): ImageEffects | undefined {
  // a self-closing first blip must not span to a later picture's closing tag
  const blip = /<a:blip\b[^>]*[^/>]>([\s\S]*?)<\/a:blip>/.exec(xml)?.[1]
  if (!blip) return undefined
  const out: ImageEffects = {}
  const lum = /<a:lum\b[^>]*\/?>/.exec(blip)?.[0]
  if (lum) {
    const bright = rectFrac(lum, 'bright')
    const contrast = rectFrac(lum, 'contrast')
    if (bright) out.bright = bright
    if (contrast) out.contrast = contrast
  }
  if (/<a:grayscl\b/.test(blip)) out.grayscale = true
  const biLevel = /<a:biLevel\b[^>]*\/?>/.exec(blip)?.[0]
  if (biLevel) out.biLevelThresh = /\bthresh="/.test(biLevel) ? rectFrac(biLevel, 'thresh') : 0.5
  const duotoneXml = /<a:duotone>[\s\S]*?<\/a:duotone>/.exec(blip)?.[0]
  const duotone = duotoneXml && duotoneHexes((xmlParser.parse(duotoneXml) as XNode[])[0], theme)
  if (duotone) out.duotone = duotone
  return Object.keys(out).length > 0 ? out : undefined
}

/** a:stretch/a:fillRect of the first picture fill that declares one, as fractions of the box */
function blipFillRectOf(xml: string): { l: number; t: number; r: number; b: number } | undefined {
  const fillRect = /<a:stretch>\s*<a:fillRect\s[^>]*\/>/.exec(xml)?.[0]
  if (!fillRect) return undefined
  const fr = {
    l: rectFrac(fillRect, 'l'),
    t: rectFrac(fillRect, 't'),
    r: rectFrac(fillRect, 'r'),
    b: rectFrac(fillRect, 'b'),
  }
  return fr.l || fr.t || fr.r || fr.b ? fr : undefined
}

/** a:srcRect / a:fillRect attribute (1000ths of a percent; some writers emit decimals) → fraction */
function rectFrac(tag: string, name: string): number {
  const v = parseFloat(new RegExp(`\\b${name}="(-?[\\d.]+)"`).exec(tag)?.[1] ?? '')
  return Number.isFinite(v) ? v / 100000 : 0
}

/**
 * Picture outline (a:ln with a solid fill on the pic's own spPr, so a sibling
 * textbox outline in the same drawing is not picked up); rendered as a CSS
 * border, display-only like crop. Theme-colored (schemeClr) outlines stay
 * unrendered.
 */
function picBorderOf(xml: string): { color: string; widthPt: number } | undefined {
  const picSpPr = /<pic:spPr[^>]*>([\s\S]*?)<\/pic:spPr>/.exec(xml)?.[1]
  const picLn = picSpPr ? /<a:ln\b[^>]*>[\s\S]*?<\/a:ln>/.exec(picSpPr)?.[0] : undefined
  if (!picLn || /<a:noFill\s*\/>/.test(picLn)) return undefined
  const color = /<a:solidFill>\s*<a:srgbClr val="([0-9A-Fa-f]{6})"/.exec(picLn)?.[1]
  if (!color) return undefined
  const w = parseInt(/<a:ln\b[^>]*\bw="(\d+)"/.exec(picLn)?.[1] ?? '', 10)
  // DrawingML default stroke width is 0.75pt (9525 EMU)
  return {
    color: color.toUpperCase(),
    widthPt: Number.isFinite(w) && w > 0 ? w / EMU_PER_PT : 0.75,
  }
}

/**
 * A wpg group made only of pictures (a photo over its drop-shadow bitmap, a
 * collage): each picture mapped through the group transform into fractions of
 * the wp:extent box, bottom first. One blip would hide the others; null leaves
 * a group with shapes, nesting or turned pictures to the other paths.
 */
function groupPictureLayers(
  drawing: XNode,
  mediaByRid: ReadonlyMap<string, string>,
): NonNullable<Run['image']>['layers'] | null {
  const first = (root: XNode, name: string): XNode | undefined => {
    const found: XNode[] = []
    collectNodes([root], name, found)
    return found[0]
  }
  const group = first(drawing, 'wpg:wgp')
  if (!group) return null
  const pics: XNode[] = []
  collectNodes([group], 'pic:pic', pics)
  if (pics.length < 2 || first(group, 'wps:wsp') || first(group, 'wpg:grpSp')) return null
  const extent = attrsOf(first(drawing, 'wp:extent') ?? {})
  const extCx = parseInt(extent['cx'] ?? '', 10)
  const extCy = parseInt(extent['cy'] ?? '', 10)
  if (!(extCx > 0) || !(extCy > 0)) return null
  const ctm = composeGroupCtm(group, IDENTITY_CTM)
  if (!ctm) return null
  const frac = (v: number) => Math.round(v * 10000) / 10000
  const layers: NonNullable<NonNullable<Run['image']>['layers']> = []
  for (const pic of pics) {
    const blip = attrsOf(findChild(findChild(pic, 'pic:blipFill') ?? {}, 'a:blip') ?? {})
    const rId = blip['r:embed'] ?? blip['r:link']
    const dataUrl = rId ? mediaByRid.get(rId) : undefined
    if (!dataUrl) return null
    const xfrm = findChild(findChild(pic, 'pic:spPr') ?? {}, 'a:xfrm')
    const a = attrsOf(xfrm ?? {})
    if ((parseInt(a['rot'] ?? '', 10) || 0) !== 0 || a['flipH'] || a['flipV']) return null
    const off = attrsOf(findChild(xfrm ?? {}, 'a:off') ?? {})
    const ext = attrsOf(findChild(xfrm ?? {}, 'a:ext') ?? {})
    const cx = parseInt(ext['cx'] ?? '', 10)
    const cy = parseInt(ext['cy'] ?? '', 10)
    if (!(cx > 0) || !(cy > 0)) return null
    const src = attrsOf(findChild(findChild(pic, 'pic:blipFill') ?? {}, 'a:srcRect') ?? {})
    const side = (name: string): number => {
      const v = parseFloat(src[name] ?? '')
      return Number.isFinite(v) ? v / 100000 : 0
    }
    const crop = { l: side('l'), t: side('t'), r: side('r'), b: side('b') }
    // an outset (negative side) shows nothing more of the bitmap: left to the plain stretch
    const cropped =
      Object.values(crop).every((v) => v >= 0) &&
      Object.values(crop).some((v) => v > 0) &&
      crop.l + crop.r < 1 &&
      crop.t + crop.b < 1
    layers.push({
      dataUrl,
      x: frac((ctm.tx + (parseInt(off['x'] ?? '', 10) || 0) * ctm.sx) / extCx),
      y: frac((ctm.ty + (parseInt(off['y'] ?? '', 10) || 0) * ctm.sy) / extCy),
      w: frac((cx * ctm.sx) / extCx),
      h: frac((cy * ctm.sy) / extCy),
      ...(cropped ? { crop, aspect: frac((cx * ctm.sx) / (cy * ctm.sy)) } : {}),
    })
  }
  return layers
}

/** rotation/flip live on the pic's own xfrm (an anchored textbox sibling has its own wps xfrm) */
export function picTransformOf(xml: string): { rotDeg?: number; flipH?: boolean; flipV?: boolean } {
  const picXfrm = /<pic:spPr[^>]*>[\s\S]*?<a:xfrm([^>]*)>/.exec(xml)?.[1]
  if (!picXfrm) return {}
  const out: { rotDeg?: number; flipH?: boolean; flipV?: boolean } = {}
  const rot = parseInt(/\brot="(-?\d+)"/.exec(picXfrm)?.[1] ?? '', 10)
  if (Number.isFinite(rot) && rot !== 0) out.rotDeg = ((Math.round(rot / 60000) % 360) + 360) % 360
  if (/\bflipH="(?:1|true)"/.test(picXfrm)) out.flipH = true
  if (/\bflipV="(?:1|true)"/.test(picXfrm)) out.flipV = true
  return out
}

/** the floating geometry an anchored picture carries on Run.image */
export type RunPictureAnchor = Pick<
  NonNullable<Run['image']>,
  | 'wrap'
  | 'offsetXEmu'
  | 'offsetYEmu'
  | 'relV'
  | 'relH'
  | 'posH'
  | 'posV'
  | 'wrapDistTopEmu'
  | 'wrapDistBottomEmu'
  | 'wrapDistLeftEmu'
  | 'wrapDistRightEmu'
  | 'lineCenterV'
  | 'noOverlap'
  | 'zOrder'
>

/**
 * Wrap kind and anchor offsets of a run-level <w:drawing> (empty for an
 * in-line picture). The save diffs the editor's geometry against this, so a
 * picture nobody moved keeps its bytes.
 */
export function runPictureAnchorOf(drawingXml: string): RunPictureAnchor {
  const anchor: RunPictureAnchor = {}
  if (!/<wp:anchor[\s>]/.test(drawingXml)) return anchor
  const meta = imageMeta(drawingXml)
  if (meta.imageWrap) anchor.wrap = meta.imageWrap
  if (meta.imageOffsetXEmu !== undefined) anchor.offsetXEmu = meta.imageOffsetXEmu
  if (meta.imageOffsetYEmu !== undefined) anchor.offsetYEmu = meta.imageOffsetYEmu
  if (meta.imageRelV) anchor.relV = meta.imageRelV
  if (meta.imageRelH) anchor.relH = meta.imageRelH
  if (meta.imagePosH) anchor.posH = meta.imagePosH
  if (meta.imagePosV) anchor.posV = meta.imagePosV
  if (meta.imageWrapDistTopEmu !== undefined) anchor.wrapDistTopEmu = meta.imageWrapDistTopEmu
  if (meta.imageWrapDistBottomEmu !== undefined)
    anchor.wrapDistBottomEmu = meta.imageWrapDistBottomEmu
  if (meta.imageWrapDistLeftEmu !== undefined) anchor.wrapDistLeftEmu = meta.imageWrapDistLeftEmu
  if (meta.imageWrapDistRightEmu !== undefined) anchor.wrapDistRightEmu = meta.imageWrapDistRightEmu
  // Word centers the object on the anchor line (tdf#162551: the picture
  // juts above the line rather than hanging below it)
  if (
    /<wp:positionV[^>]*relativeFrom\s*=\s*["']line["'][^>]*>\s*<wp:align>center<\/wp:align>/.test(
      drawingXml,
    )
  )
    anchor.lineCenterV = true
  if (meta.imageNoOverlap) anchor.noOverlap = true
  if (meta.imageZOrder !== undefined) anchor.zOrder = meta.imageZOrder
  return anchor
}

/** what wp:effectExtent of an in-line drawing adds above and below its line (px), past the turn's own share */
function inlineEffectExtentPx(xml: string): { top: number; bottom: number } {
  const inline = /<wp:inline\b[\s\S]*/.exec(xml)?.[0]
  const turned = inline && turnedExtentOf(inline)
  if (!turned) return { top: 0, bottom: 0 }
  // the turn's own share follows from the angle, in the editor as in the file
  const more = effectBeyondTurn(inline, turned)
  const px = (emu: number): number => Math.round((emu / EMU_PER_PX) * 100) / 100
  return { top: px(more.t), bottom: px(more.b) }
}

function imageMeta(xml: string, ctx?: BuildContext): ImageMeta {
  const meta: ImageMeta = {}
  const drawingAt = xml.search(/<w:(?:drawing|pict)[\s>]/)
  if (drawingAt >= 0 && /^<w:p[\s>]/.test(xml)) {
    const leadingXml = xml.slice(0, drawingAt)
    // a leading tab keeps its line when the picture does not fit beside it
    const leadingText = plainText(
      leadingXml.replace(/<w:tab\s*\/>|<w:tab>\s*<\/w:tab>/g, '<w:t>\t</w:t>'),
    )
    if (leadingText !== '') meta.imageLeadingText = leadingText
    const leadingFonts = [...leadingXml.matchAll(/<w:rFonts\b[^>]*\/?>/g)].at(-1)?.[0]
    meta.imageLeadingFont =
      /w:eastAsia="([^"]+)"/.exec(leadingFonts ?? '')?.[1] ??
      /w:ascii="([^"]+)"/.exec(leadingFonts ?? '')?.[1]
    let explicitSpaceWidthPx = 0
    let implicitSpaceCount = 0
    for (const runMatch of leadingXml.matchAll(/<w:r(?:\s[^>]*)?>([\s\S]*?)<\/w:r>/g)) {
      const runBody = runMatch[1]
      const text = plainText(`<w:r>${runBody}</w:r>`)
      if (!/^[ ]+$/.test(text)) continue
      const rPr = /<w:rPr\b[^>]*>[\s\S]*?<\/w:rPr>/.exec(runBody)?.[0]
      const sizeHalfPoints = Number(/<w:sz\b[^>]*w:val="(\d+)"/.exec(rPr ?? '')?.[1] ?? NaN)
      if (Number.isFinite(sizeHalfPoints)) {
        // Word's CJK single-byte spaces are half-em: half-points / 3 = CSS px.
        explicitSpaceWidthPx += (text.length * sizeHalfPoints) / 3
      } else {
        implicitSpaceCount += text.length
      }
    }
    if (explicitSpaceWidthPx > 0) {
      meta.imageLeadingExplicitSpaceWidthPx = explicitSpaceWidthPx
    }
    if (implicitSpaceCount > 0) meta.imageLeadingImplicitSpaceCount = implicitSpaceCount
    if (ctx) {
      const rctx = resolverOf(ctx)
      // the host pPr only: a text box's own paragraphs carry their own properties
      const hostPPr = /^<w:p\b[^>]*>\s*(<w:pPr>[\s\S]*?<\/w:pPr>)/.exec(xml)?.[1] ?? ''
      const eff = resolveParagraphPropsXml(hostPPr, rctx)
      const g = directParaGeometry(eff)
      const floating = /<wp:anchor[\s>]/.test(xml)
      // an in-line picture sits on a text line, which takes the chain's indents
      // (style, docDefaults) like any other: a centered picture under a
      // docDefaults first-line indent shifts right by half of it in Word. The
      // wrapper has no data-style to bring them, so they travel inline; a float
      // positions against the column and keeps only its direct ones
      const indent =
        !floating && !eff.indent.chars
          ? {
              indentLeftTwips: eff.indent.left,
              indentRightTwips: eff.indent.right,
              indentFirstLineTwips: eff.indent.firstLine,
            }
          : g
      // zero indents stay off the model: the wrapper has no style indent to cancel
      if (indent.indentLeftTwips) meta.imageParagraphIndentLeft = indent.indentLeftTwips
      if (indent.indentRightTwips) meta.imageParagraphIndentRight = indent.indentRightTwips
      if (indent.indentFirstLineTwips)
        meta.imageParagraphIndentFirstLine = indent.indentFirstLineTwips
      // the picture node carries no data-style, so the chain's spacing (style,
      // docDefaults, builtin 0) has to travel inline. An unstyled floating
      // picture takes only its direct spacing: the base rule skips floats
      // because the anchor line inside already carries the default spacing
      const chain = !floating || eff.styleId !== undefined
      const direct = (k: string) => eff.source[k] === 'direct'
      if (chain || direct('spaceBefore') || direct('spaceBeforeAuto')) {
        meta.imageParagraphSpaceBefore = eff.spacing.before
        if (eff.spacing.beforeAuto) meta.imageParagraphSpaceBeforeAuto = true
      }
      if (chain || direct('spaceAfter') || direct('spaceAfterAuto')) {
        meta.imageParagraphSpaceAfter = eff.spacing.after
        if (eff.spacing.afterAuto) meta.imageParagraphSpaceAfterAuto = true
      }
      if (rctx.compat.additiveParaSpacing) meta.imageParagraphAdditiveSpacing = true
      const line = directLineOf(eff)
      if (line.lineRawTwips !== undefined) {
        meta.imageParagraphLineTwips = line.lineRawTwips
        meta.imageParagraphLineRule = line.lineRule
      }
      // the (m - 1) x single extra under an auto-multiple picture line follows the
      // drawing run's face and size (inherited through the paragraph style), not
      // the paragraph mark's: a Calibri 12 mark over a Book Antiqua 10 style adds
      // 12.1 pt, not 14.65 (Word, two-picture pages)
      const runStart = leadingXml.search(/<w:r(?:\s[^>]*)?>(?:(?!<\/w:r>)[\s\S])*$/)
      const run = resolveRunProps(
        runStart >= 0 ? rPrNodeOf(leadingXml.slice(runStart)) : undefined,
        eff,
        rctx,
      )
      // the mark is the last resort when neither the run chain nor the defaults declare a face
      const font = run.fonts.ascii ?? eff.mark.fonts.ascii
      if (font) meta.imageMarkFont = font
      const eastAsia = run.fonts.eastAsia ?? eff.mark.fonts.eastAsia
      if (eastAsia) meta.imageMarkFontEastAsia = eastAsia
      const declared = (r: EffectiveRPr) => (r.source.sizeHalfPoints !== 'builtin' ? r : undefined)
      const sz = (declared(run) ?? declared(eff.mark))?.sizeHalfPoints
      if (sz) meta.imageMarkSizeHalfPoints = sz
      if (eff.align === 'center' || eff.align === 'right') meta.imageAlign = eff.align
      // an inline text box starts at the host paragraph's indent like any inline content
      if (g.indentLeftTwips && g.indentLeftTwips > 0) meta.imageIndentLeftTwips = g.indentLeftTwips
    }
  }
  const extent = /<wp:extent[^>]*\/?>/.exec(xml)?.[0]
  if (extent) {
    const cx = parseInt(/\bcx\s*=\s*["'](\d+)["']/.exec(extent)?.[1] ?? '', 10)
    const cy = parseInt(/\bcy\s*=\s*["'](\d+)["']/.exec(extent)?.[1] ?? '', 10)
    if (Number.isFinite(cx) && cx > 0) meta.imageWidthPx = emuToPx(cx)
    if (Number.isFinite(cy) && cy > 0) meta.imageHeightPx = emuToPx(cy)
  }
  const effect = inlineEffectExtentPx(xml)
  if (effect.top) meta.imageEffectExtentTopPx = effect.top
  if (effect.bottom) meta.imageEffectExtentBottomPx = effect.bottom
  const xf = picTransformOf(xml)
  if (xf.rotDeg !== undefined) meta.imageRotDeg = xf.rotDeg
  if (xf.flipH) meta.imageFlipH = true
  if (xf.flipV) meta.imageFlipV = true
  const descr = /<wp:docPr\b[^>]*?\bdescr="([^"]*)"/.exec(xml)?.[1]
  if (descr) meta.imageAlt = decodeEntities(descr)
  const border = picBorderOf(xml)
  if (border) meta.imageBorder = border
  // source crop (a:srcRect) and fill placement (a:stretch/a:fillRect): applied
  // by the renderer as an overflow-hidden window over a scaled/offset image
  const srcRect = /<a:srcRect\s[^>]*\/>/.exec(xml)?.[0]
  if (srcRect) {
    const crop = {
      l: rectFrac(srcRect, 'l'),
      t: rectFrac(srcRect, 't'),
      r: rectFrac(srcRect, 'r'),
      b: rectFrac(srcRect, 'b'),
    }
    if (crop.l || crop.t || crop.r || crop.b) meta.imageCrop = crop
  }
  const effects = blipEffectsOf(xml, ctx?.themeColors)
  if (effects) meta.imageEffects = effects
  const fillRect = blipFillRectOf(xml)
  if (fillRect) meta.imageFillRect = fillRect
  const anchor = /<wp:anchor[^>]*>/.exec(xml)?.[0]
  if (anchor) {
    const wrapDistance = (attr: string): number | undefined => {
      const value = Number(new RegExp(`\\b${attr}\\s*=\\s*["'](\\d+)["']`).exec(anchor)?.[1] ?? NaN)
      return Number.isFinite(value) ? value : undefined
    }
    meta.imageWrapDistTopEmu = wrapDistance('distT')
    meta.imageWrapDistBottomEmu = wrapDistance('distB')
    meta.imageWrapDistLeftEmu = wrapDistance('distL')
    meta.imageWrapDistRightEmu = wrapDistance('distR')
    if (/allowOverlap\s*=\s*["'](?:0|false)["']/.test(anchor)) meta.imageNoOverlap = true
    if (/\blocked\s*=\s*["'](?:1|true)["']/.test(anchor)) meta.imageAnchorLocked = true
    // relativeHeight = 251658240 base + zOrder; keep the delta so overlapping
    // anchors round-trip their paint order and the editor can reorder them
    const relHeight = Number(/relativeHeight\s*=\s*["'](\d+)["']/.exec(anchor)?.[1] ?? NaN)
    if (Number.isFinite(relHeight)) {
      const z = relHeight - 251658240
      if (z !== 0) meta.imageZOrder = z
    }
    meta.imageWrap = anchorWrapOf(xml)
    // Parse numeric posOffset for free-position floating images
    const posHBody = /<wp:positionH[^>]*>([\s\S]*?)<\/wp:positionH>/.exec(xml)?.[1] ?? ''
    const posVBody = /<wp:positionV[^>]*>([\s\S]*?)<\/wp:positionV>/.exec(xml)?.[1] ?? ''
    const offsetX = /<wp:posOffset>(-?\d+)<\/wp:posOffset>/.exec(posHBody)?.[1]
    const offsetY = /<wp:posOffset>(-?\d+)<\/wp:posOffset>/.exec(posVBody)?.[1]
    if (offsetX !== undefined) meta.imageOffsetXEmu = parseInt(offsetX, 10)
    if (offsetY !== undefined) meta.imageOffsetYEmu = parseInt(offsetY, 10)
    // margin-relative wp:align pair = Word position-gallery preset
    const posHFrom = /<wp:positionH[^>]*relativeFrom="([^"]+)"/.exec(xml)?.[1]
    const posVFrom = /<wp:positionV[^>]*relativeFrom="([^"]+)"/.exec(xml)?.[1]
    const alignH = /<wp:align>(left|center|right)<\/wp:align>/.exec(posHBody)?.[1]
    const alignV = /<wp:align>(top|center|bottom)<\/wp:align>/.exec(posVBody)?.[1]
    // line-relative offsets measure from the anchor line, paragraph-relative
    // ones from the paragraph top above its spacing-before (the renderer
    // distinguishes them; both default to the hosting paragraph's box)
    if (
      (posVFrom === 'page' || posVFrom === 'margin' || posVFrom === 'line') &&
      offsetY !== undefined &&
      !alignV
    )
      meta.imageRelV = posVFrom
    // wp:align on the page/margin bands is a page position like a posOffset
    // (probe 2026-10-29: center/bottom of the margin band = body centre /
    // body bottom, top = the band top); the renderer resolves it on the
    // anchor's page. A column/paragraph-relative keyword aligns in the column.
    if ((posVFrom === 'page' || posVFrom === 'margin') && alignV && offsetY === undefined) {
      meta.imageRelV = posVFrom
      meta.imagePosV = alignV as ImageMeta['imagePosV']
    }
    if ((posHFrom === 'page' || posHFrom === 'margin') && offsetX !== undefined && !alignH)
      meta.imageRelH = posHFrom
    if (alignH && offsetX === undefined) {
      if (posHFrom === 'page' || posHFrom === 'margin') meta.imageRelH = posHFrom
      meta.imagePosH = alignH as ImageMeta['imagePosH']
    }
  }
  return meta
}

/**
 * VML picture geometry (v:shape style) → the DrawingML ImageMeta model, so
 * legacy stamps/watermark pictures reuse the floating-image render path.
 * Only the high-frequency subset: width/height, absolute position offsets,
 * behind-text z-index, and margin-relative centering.
 */
function vmlImageMeta(xml: string, pict = xml): ImageMeta {
  const meta: ImageMeta = {}
  const style = /<v:shape [^>]*style="([^"]*)"/.exec(pict)?.[1] ?? ''
  const w = parseFloat(/(?:^|;)width:([\d.]+)pt/.exec(style)?.[1] ?? '')
  const h = parseFloat(/(?:^|;)height:([\d.]+)pt/.exec(style)?.[1] ?? '')
  if (w > 0) meta.imageWidthPx = Math.round((w / 72) * 96)
  if (h > 0) meta.imageHeightPx = Math.round((h / 72) * 96)
  const jc = /<w:jc w:val="([^"]+)"/.exec(xml)?.[1]
  if (jc === 'center') meta.imageAlign = 'center'
  else if (jc === 'right' || jc === 'end') meta.imageAlign = 'right'
  if (/position:absolute/.test(style)) {
    meta.imageWrap = /z-index:\s*-/.test(style) ? 'behind' : 'front'
    const mx = parseFloat(/margin-left:(-?[\d.]+)pt/.exec(style)?.[1] ?? '')
    const my = parseFloat(/margin-top:(-?[\d.]+)pt/.exec(style)?.[1] ?? '')
    if (Number.isFinite(mx)) meta.imageOffsetXEmu = Math.round(mx * EMU_PER_PT)
    if (Number.isFinite(my)) meta.imageOffsetYEmu = Math.round(my * EMU_PER_PT)
    const posH = /mso-position-horizontal:(\w+)/.exec(style)?.[1]
    const posV = /mso-position-vertical:(\w+)/.exec(style)?.[1]
    const relH = /mso-position-horizontal-relative:(\w+)/.exec(style)?.[1]
    const relV = /mso-position-vertical-relative:(\w+)/.exec(style)?.[1]
    // Aspose/PDF conversions draw table grids as VML images positioned at
    // absolute page coordinates: keep the page/margin anchor so the existing
    // floating-picture placement resolves margin-left/top against the page
    // instead of defaulting to column/paragraph.
    if (posH === 'absolute' && (relH === 'page' || relH === 'margin') && Number.isFinite(mx))
      meta.imageRelH = relH
    if (posV === 'absolute' && (relV === 'page' || relV === 'margin') && Number.isFinite(my))
      meta.imageRelV = relV
    if (
      (relH === 'margin' || relH === 'page') &&
      (relV === 'margin' || relV === 'page') &&
      (posH === 'left' || posH === 'center' || posH === 'right') &&
      (posV === 'top' || posV === 'center' || posV === 'bottom')
    ) {
      meta.imagePosH = posH
      meta.imagePosV = posV
    }
  }
  return meta
}

/** rIds of a media map whose part is an EMF / WMF (the map holds their rasters) */
const metafileRIds = new WeakMap<ReadonlyMap<string, string>, Set<string>>()

async function noteMetafile(
  media: Map<string, string>,
  zip: JSZip,
  rels: Map<string, RelInfo>,
  rId: string,
  sourcePath: string,
): Promise<void> {
  const rel = rels.get(rId)
  const path = rel && resolveRelationshipTargetPath(sourcePath, rel.target)
  if (!path || !isMetafileMime(await imagePartMime(zip, path))) return
  let ids = metafileRIds.get(media)
  if (!ids) metafileRIds.set(media, (ids = new Set()))
  ids.add(rId)
}

/** resolve an image relationship id to a data URL (embedded parts only) */
async function mediaDataUrl(
  zip: JSZip,
  rels: Map<string, RelInfo>,
  rId: string,
  sourcePath = 'word/document.xml',
): Promise<string | null> {
  const rel = rels.get(rId)
  if (!rel || rel.targetMode === 'External') return null
  const partPath = resolveRelationshipTargetPath(sourcePath, rel.target)
  return partPath ? mediaPartDataUrl(zip, partPath) : null
}

/** one string per media part: a picture anchored on thousands of paragraphs
 * (pdf2docx output) otherwise holds thousands of base64 copies and OOMs the renderer */
const mediaDataUrlCache = new WeakMap<JSZip, Map<string, Promise<string | null>>>()

function mediaPartDataUrl(zip: JSZip, partPath: string): Promise<string | null> {
  let cache = mediaDataUrlCache.get(zip)
  if (!cache) mediaDataUrlCache.set(zip, (cache = new Map()))
  let pending = cache.get(partPath)
  if (!pending) {
    pending = readMediaPartDataUrl(zip, partPath)
    cache.set(partPath, pending)
  }
  return pending
}

async function readMediaPartDataUrl(zip: JSZip, partPath: string): Promise<string | null> {
  const file = zip.file(partPath)
  if (!file) return null
  const mime = await imagePartMime(zip, partPath)
  if (!mime) return null
  if (isMetafileMime(mime))
    return metafileToDataUrl(await file.async('arraybuffer'), mime, {
      maxSidePx: MAX_METAFILE_RASTER_PX,
    })
  if (isTiffMime(mime)) return tiffToDataUrlAsync(await file.async('arraybuffer'))
  return mediaPartSrc(zip, file, partPath, mime)
}

/** picture URL for a media part: a lazy-media placeholder points at the
 *  source document's part, anything else inlines the bytes */
const lazyHashesByZip = new WeakMap<JSZip, Set<string>>()
/** w:altChunk HTML/MHT parts left unexpanded because no converter is installed */
const unconvertedChunksByZip = new WeakMap<JSZip, number>()

async function mediaPartSrc(
  zip: JSZip,
  file: JSZipObject,
  partPath: string,
  mime: string,
): Promise<string> {
  const declared = (file as unknown as { _data?: { uncompressedSize?: number } })._data
    ?.uncompressedSize
  if (declared === LAZY_MEDIA_PLACEHOLDER_BYTES) {
    const hash = lazyMediaHashOf(await file.async('uint8array'))
    if (hash) {
      let seen = lazyHashesByZip.get(zip)
      if (!seen) lazyHashesByZip.set(zip, (seen = new Set()))
      seen.add(hash)
      return lazyMediaUrl(hash, partPath)
    }
  }
  return `data:${mime};base64,${await file.async('base64')}`
}

/** attach the media data URL of each w:numPicBullet to the levels referencing it */
async function resolvePicBullets(
  zip: JSZip,
  numbering: Map<string, NumberingDef>,
  picBullets: Map<number, string>,
): Promise<void> {
  if (picBullets.size === 0) return
  const rels = await parseRels(zip, 'word/_rels/numbering.xml.rels')
  const srcById = new Map<number, string>()
  for (const [id, rId] of picBullets) {
    const src = await mediaDataUrl(zip, rels, rId, 'word/numbering.xml')
    if (src) srcById.set(id, src)
  }
  for (const def of numbering.values()) {
    for (const level of Object.values(def.levels)) {
      if (level.picBulletId === undefined || level.picBulletSrc) continue
      const src = srcById.get(level.picBulletId)
      if (src) level.picBulletSrc = src
    }
  }
}

/**
 * Pre-fetch external textbox parts referenced by `<wps:txbx r:txbx="…"/>`
 * (older Word builds store the w:p list in word/txbx*.xml instead of an
 * inline w:txbxContent; extractTextboxes is sync).
 */
async function externalTxbxParts(
  documentXml: string,
  zip: JSZip,
  rels: Map<string, RelInfo>,
  sourcePath = 'word/document.xml',
): Promise<Map<string, string>> {
  const out = new Map<string, string>()
  for (const m of documentXml.matchAll(/<wps:txbx\b[^>]*\br:txbx="([^"]+)"/g)) {
    const rId = m[1]
    if (out.has(rId)) continue
    const rel = rels.get(rId)
    if (!rel || rel.targetMode === 'External') continue
    const path = resolveRelationshipTargetPath(sourcePath, rel.target)
    const file = path ? zip.file(path) : null
    if (file) out.set(rId, await file.async('string'))
  }
  return out
}

/**
 * Pre-resolve blip rIds found inside w:tbl (extractCell is sync, media reads
 * are async). Scoped to tables to bound memory.
 */
async function tableBlipMedia(
  elements: BodyElement[],
  documentXml: string,
  zip: JSZip,
  rels: Map<string, RelInfo>,
  sourcePath = 'word/document.xml',
): Promise<Map<string, string>> {
  const out = new Map<string, string>()
  const rIds = new Set<string>()
  for (const el of elements) {
    if (el.name !== 'w:tbl' && el.name !== 'w:sdt') continue
    let slice = documentXml.slice(el.start, el.end)
    if (el.name === 'w:sdt') {
      const from = slice.indexOf('<w:tbl')
      if (from === -1) continue
      slice = slice.slice(from, slice.lastIndexOf('</w:tbl>') + '</w:tbl>'.length)
    }
    // embed and link apart: a blip carrying both names two relationships
    for (const m of slice.matchAll(/<a:blip[^>]*r:embed\s*=\s*["']([^"']+)["']/g)) rIds.add(m[1])
    for (const m of slice.matchAll(/<a:blip[^>]*r:link\s*=\s*["']([^"']+)["']/g)) rIds.add(m[1])
    for (const m of slice.matchAll(SVG_BLIP_RE)) rIds.add(m[1])
    // legacy VML pictures and OLE previews inside cells (w:pict / w:object)
    for (const m of slice.matchAll(/<v:imagedata[^>]*r:id\s*=\s*["']([^"']+)["']/g)) rIds.add(m[1])
  }
  for (const rId of rIds) {
    const rel = rels.get(rId)
    if (!rel) continue
    if (rel.targetMode === 'External' || /^https?:\/\//i.test(rel.target)) {
      out.set(rId, rel.target)
      continue
    }
    const dataUrl = await mediaDataUrl(zip, rels, rId, sourcePath)
    if (dataUrl) {
      out.set(rId, dataUrl)
      await noteMetafile(out, zip, rels, rId, sourcePath)
    }
  }
  return out
}

function oleMathTargetOf(frag: string): { rId: string; progId: string } | null {
  const tag = /<o:OLEObject\b[^>]*>/.exec(frag)?.[0]
  if (!tag) return null
  const progId = /\bProgID\s*=\s*["']([^"']+)["']/.exec(tag)?.[1]
  const rId = /\br:id\s*=\s*["']([^"']+)["']/.exec(tag)?.[1]
  if (!rId || !isMathTypeProgId(progId)) return null
  return { rId, progId: progId! }
}

async function decodeOleMathPart(
  zip: JSZip,
  rels: Map<string, RelInfo>,
  rId: string,
  sourcePath: string,
): Promise<string | null> {
  const rel = rels.get(rId)
  if (!rel || rel.targetMode === 'External') return null
  const path = resolveRelationshipTargetPath(sourcePath, rel.target)
  const file = path ? zip.file(path) : null
  if (!file) return null
  const bytes = await file.async('uint8array')
  return oleBytesToOmml(bytes)
}

/** pre-decode MathType OLE embeds inside tables (mirrors tableBlipMedia) */
async function tableOleMath(
  elements: BodyElement[],
  documentXml: string,
  zip: JSZip,
  rels: Map<string, RelInfo>,
  sourcePath: string,
): Promise<Map<string, string>> {
  const out = new Map<string, string>()
  const rIds = new Set<string>()
  for (const el of elements) {
    if (el.name !== 'w:tbl' && el.name !== 'w:sdt') continue
    let slice = documentXml.slice(el.start, el.end)
    if (el.name === 'w:sdt') {
      const from = slice.indexOf('<w:tbl')
      if (from === -1) continue
      slice = slice.slice(from, slice.lastIndexOf('</w:tbl>') + '</w:tbl>'.length)
    }
    if (!slice.includes('<o:OLEObject')) continue
    for (const m of slice.matchAll(/<o:OLEObject\b[^>]*>/g)) {
      const target = oleMathTargetOf(m[0])
      if (target) rIds.add(target.rId)
    }
  }
  for (const rId of rIds) {
    const omml = await decodeOleMathPart(zip, rels, rId, sourcePath)
    if (omml) out.set(rId, omml)
  }
  return out
}

function displayableOleObject(object: string, ctx: BuildContext): boolean {
  const target = oleMathTargetOf(object)
  if (target && ctx.oleMathByRid?.has(target.rId)) return true
  const rId = /<v:imagedata[^>]*r:id="([^"]+)"/.exec(object)?.[1]
  return rId !== undefined && ctx.mediaByRid?.has(rId) === true
}

/** resolve a paragraph's MathType OLE rIds into ctx.oleMathByRid so extractRuns (sync) can build math runs */
async function resolveOleMath(xml: string, ctx: BuildContext): Promise<void> {
  if (!xml.includes('<o:OLEObject')) return
  const map = (ctx.oleMathByRid ??= new Map())
  const sourcePath = ctx.sourcePath ?? 'word/document.xml'
  for (const m of xml.matchAll(/<o:OLEObject\b[^>]*>/g)) {
    const target = oleMathTargetOf(m[0])
    if (!target || map.has(target.rId)) continue
    const omml = await decodeOleMathPart(ctx.zip, ctx.rels, target.rId, sourcePath)
    if (omml) map.set(target.rId, omml)
  }
}

/** the SVG a blip names beside its bitmap (Office 2016 svgBlip extension) */
const SVG_BLIP_RE = /<\w+:svgBlip\b[^>]*r:embed\s*=\s*["']([^"']+)["']/g

/** rId of the SVG part of the first picture of a drawing, when its blip names one */
function svgBlipRIdOf(xml: string): string | undefined {
  const blip = /<a:blip\b[^>]*?(\/?)>/.exec(xml)
  if (!blip || blip[1]) return undefined
  const end = xml.indexOf('</a:blip>', blip.index)
  if (end === -1) return undefined
  return new RegExp(SVG_BLIP_RE.source).exec(xml.slice(blip.index, end))?.[1]
}

/** the picture of an image block as its SVG, when the file carries one */
async function attachImageVector(block: Block, xml: string, ctx: BuildContext): Promise<void> {
  if (block.type !== 'image' || !block.imageDataUrl) return
  const path = relPartPath(ctx, svgBlipRIdOf(xml))
  const url = path ? await mediaPartDataUrl(ctx.zip, path) : null
  if (url) block.imageVectorUrl = url
  const part = relPartPath(ctx, /<a:blip\b[^>]*?\br:embed="([^"]+)"/.exec(xml)?.[1])
  if (part && isMetafileMime(await imagePartMime(ctx.zip, part))) block.imageMetafile = true
}

/** drawing kinds that need a display path of their own rather than a run image */
const RICH_DRAWING_RE = /<c:chart|<cx:chart|<dgm:|r:dm=|<lc:lockedCanvas|<wps:wsp|<w:txbxContent/

/** true when the paragraph holds a picture whose media resolves (media is cached for extractRuns) */
async function hasResolvablePicture(xml: string, ctx: BuildContext): Promise<boolean> {
  if (!/<a:blip[^>]*r:(?:embed|link)\s*=\s*["']|<v:imagedata[^>]*r:id\s*=\s*["']/.test(xml))
    return false
  await resolveBlipMedia(xml, ctx)
  const media = ctx.mediaByRid
  if (!media) return false
  for (const m of xml.matchAll(
    /<a:blip[^>]*r:(?:embed|link)\s*=\s*["']([^"']+)["']|<v:imagedata[^>]*r:id\s*=\s*["']([^"']+)["']/g,
  )) {
    const rId = m[1] ?? m[2]
    if (rId && media.has(rId)) return true
  }
  return false
}

/** resolve a paragraph's blip/VML-imagedata rIds into ctx.mediaByRid so extractRuns (sync) can build image runs */
async function resolveBlipMedia(xml: string, ctx: BuildContext): Promise<void> {
  const media = ctx.mediaByRid
  if (!media) return
  // embed and link matched separately: on a blip carrying both, the greedy
  // combined pattern only captured the link and left the embedded part unresolved
  const refs = [
    ...xml.matchAll(/<a:blip[^>]*r:embed\s*=\s*["']([^"']+)["']/g),
    ...xml.matchAll(/<a:blip[^>]*r:link\s*=\s*["']([^"']+)["']/g),
    ...xml.matchAll(/<v:imagedata[^>]*r:id\s*=\s*["']([^"']+)["']/g),
    ...xml.matchAll(SVG_BLIP_RE),
  ]
  for (const m of refs) {
    const rId = m[1]
    if (media.has(rId)) continue
    const rel = ctx.rels.get(rId)
    if (!rel) continue
    if (rel.targetMode === 'External' || /^https?:\/\//i.test(rel.target)) {
      media.set(rId, rel.target)
      continue
    }
    const sourcePath = ctx.sourcePath ?? 'word/document.xml'
    const dataUrl = await mediaDataUrl(ctx.zip, ctx.rels, rId, sourcePath)
    if (dataUrl) {
      media.set(rId, dataUrl)
      await noteMetafile(media, ctx.zip, ctx.rels, rId, sourcePath)
    }
  }
}

async function extractImage(xml: string, ctx: BuildContext): Promise<string | null> {
  // embedded (r:embed -> word/media/...) or linked (r:link -> external URL)
  const rId =
    /<a:blip[^>]*r:embed\s*=\s*["']([^"']+)["']/.exec(xml)?.[1] ??
    /<a:blip[^>]*r:link\s*=\s*["']([^"']+)["']/.exec(xml)?.[1]
  if (!rId) return null
  const rel = ctx.rels.get(rId)
  if (!rel) return null

  // linked pictures (Word downloads them on open; we let <img> do the same)
  if (rel.targetMode === 'External' || /^https?:\/\//i.test(rel.target)) {
    return rel.target
  }

  const path = resolveRelationshipTargetPath(ctx.sourcePath ?? 'word/document.xml', rel.target)
  return path ? mediaPartDataUrl(ctx.zip, path) : null
}

/** resolve a document rel to its zip path ("word/…"), or null for external targets */
function relPartPath(ctx: BuildContext, rId: string | undefined): string | null {
  const rel = rId ? ctx.rels.get(rId) : undefined
  if (!rel || rel.targetMode === 'External') return null
  return resolveRelationshipTargetPath(ctx.sourcePath ?? 'word/document.xml', rel.target)
}

/**
 * SmartArt degrade: the node texts from the diagram data part (r:dm)
 * become the preview, so the reader still sees the labels the diagram holds.
 * Texts are ordered by walking the diagram's parent-child connections
 * (dgm:cxn srcOrd) — the file order of dgm:pt nodes is arbitrary, while
 * renderers lay shapes out in tree order.
 */
async function extractDiagramText(xml: string, ctx: BuildContext): Promise<string | null> {
  const path = relPartPath(ctx, /r:dm\s*=\s*["']([^"']+)["']/.exec(xml)?.[1])
  const file = path ? ctx.zip.file(path) : null
  if (!file) return null
  const dataXml = await file.async('string')
  // node texts by modelId (pres/transition points carry no content text)
  const ptTexts = new Map<string, string>()
  for (const m of dataXml.matchAll(/<dgm:pt modelId="([^"]+)"([^>]*)>([\s\S]*?)<\/dgm:pt>/g)) {
    if (/type="(?:pres|parTrans|sibTrans)"/.test(m[2])) continue
    const s = (m[3].match(/<a:t>[^<]*<\/a:t>/g) ?? [])
      .map((t) => decodeEntities(t.slice(5, -6)))
      .join('')
      .trim()
    if (s) ptTexts.set(m[1], s)
  }
  // parent-child edges: cxns without an explicit type (default parOf); typed
  // cxns (presOf/presParOf...) are layout wiring, not the content tree
  const children = new Map<string, Array<{ ord: number; id: string }>>()
  const hasParent = new Set<string>()
  for (const m of dataXml.matchAll(/<dgm:cxn [^>]*\/?>/g)) {
    const tag = m[0]
    if (/type="(?!parOf")/.test(tag)) continue
    const src = /srcId="([^"]+)"/.exec(tag)?.[1]
    const dst = /destId="([^"]+)"/.exec(tag)?.[1]
    if (!src || !dst) continue
    const ord = parseInt(/srcOrd="(\d+)"/.exec(tag)?.[1] ?? '0', 10)
    if (!children.has(src)) children.set(src, [])
    children.get(src)!.push({ ord, id: dst })
    hasParent.add(dst)
  }
  const texts: string[] = []
  const seen = new Set<string>()
  const visit = (id: string) => {
    if (seen.has(id)) return
    seen.add(id)
    const t = ptTexts.get(id)
    if (t) texts.push(t)
    for (const c of (children.get(id) ?? []).sort((a, b) => a.ord - b.ord)) visit(c.id)
  }
  for (const root of children.keys()) if (!hasParent.has(root)) visit(root)
  // isolated points (no tree info) keep file order
  for (const [id, t] of ptTexts) if (!seen.has(id)) texts.push(t)
  return texts.length > 0 ? texts.join('\n') : null
}

/**
 * SmartArt visual degrade: Word saves the resolved layout in a companion
 * diagrams/drawingN.xml (dsp:sp shapes with absolute geometry, fills incl.
 * pictures, and text bodies). Rendering those shapes reproduces the diagram
 * without a layout engine. Returns null when the part is absent (then only
 * the text degrade shows).
 */
/**
 * Drawing canvas (a:graphicData lockedCanvas): children carry absolute EMU
 * geometry in the canvas child-coordinate space (grpSpPr chOff/chExt), mapped
 * onto the drawing's wp:extent. Geometry scales through that mapping; text
 * keeps its raw font size and overflows the scaled boxes (LO behavior — the
 * canvas is usually authored far larger than the extent it is placed at).
 */
function extractLockedCanvas(xml: string, ctx: BuildContext): DiagramDisplay | null {
  const ci = xml.indexOf('<lc:lockedCanvas')
  if (ci === -1) return null
  const end = xml.indexOf('</lc:lockedCanvas>', ci)
  if (end === -1) return null
  // display size: the nearest wp:extent before the canvas (its own inline/anchor)
  const extTags = [...xml.slice(0, ci).matchAll(/<wp:extent[^>]*\/?>/g)].map((m) => m[0])
  const extTag = extTags[extTags.length - 1] ?? ''
  const extCx = parseInt(/\bcx\s*=\s*["'](\d+)["']/.exec(extTag)?.[1] ?? '', 10)
  const extCy = parseInt(/\bcy\s*=\s*["'](\d+)["']/.exec(extTag)?.[1] ?? '', 10)
  if (!Number.isFinite(extCx) || !Number.isFinite(extCy) || extCx <= 0 || extCy <= 0) return null
  let parsed: XNode[]
  try {
    parsed = xmlParser.parse(xml.slice(ci, end + '</lc:lockedCanvas>'.length)) as XNode[]
  } catch {
    return null
  }
  const canvasNode = parsed.find((n) => nameOf(n) === 'lc:lockedCanvas')
  if (!canvasNode) return null
  const grpXfrm = findChild(findChild(canvasNode, 'a:grpSpPr') ?? {}, 'a:xfrm')
  const emuAttr = (node: XNode | undefined, name: string, fallback: number): number => {
    const v = parseInt(attrsOf(node ?? {})[name] ?? '', 10)
    return Number.isFinite(v) ? v : fallback
  }
  const chOffX = emuAttr(findChild(grpXfrm ?? {}, 'a:chOff'), 'x', 0)
  const chOffY = emuAttr(findChild(grpXfrm ?? {}, 'a:chOff'), 'y', 0)
  const chExtCx = emuAttr(findChild(grpXfrm ?? {}, 'a:chExt'), 'cx', extCx)
  const chExtCy = emuAttr(findChild(grpXfrm ?? {}, 'a:chExt'), 'cy', extCy)
  const scaleX = chExtCx > 0 ? extCx / chExtCx : 1
  const scaleY = chExtCy > 0 ? extCy / chExtCy : 1
  const shapes: DiagramShape[] = []
  for (const child of childrenOf(canvasNode)) {
    const name = nameOf(child)
    if (name !== 'a:sp' && name !== 'a:pic') continue
    const spPr = findChild(child, 'a:spPr')
    const xfrm = findChild(spPr ?? {}, 'a:xfrm')
    const off = findChild(xfrm ?? {}, 'a:off')
    const ext = findChild(xfrm ?? {}, 'a:ext')
    if (!off || !ext) continue
    const shape: DiagramShape = {
      xPx: Math.round(((emuAttr(off, 'x', 0) - chOffX) * scaleX) / EMU_PER_PX),
      yPx: Math.round(((emuAttr(off, 'y', 0) - chOffY) * scaleY) / EMU_PER_PX),
      wPx: Math.round((emuAttr(ext, 'cx', 0) * scaleX) / EMU_PER_PX),
      hPx: Math.round((emuAttr(ext, 'cy', 0) * scaleY) / EMU_PER_PX),
    }
    if (shape.wPx <= 0 || shape.hPx <= 0) continue
    const rot = parseInt(attrsOf(xfrm!)['rot'] ?? '', 10)
    if (Number.isFinite(rot) && rot !== 0) shape.rotDeg = Math.round(rot / 60000)
    if (isOnValue(attrsOf(xfrm!)['flipH'])) shape.flipH = true
    if (isOnValue(attrsOf(xfrm!)['flipV'])) shape.flipV = true
    const prst = attrsOf(findChild(spPr ?? {}, 'a:prstGeom') ?? {})['prst']
    if (prst && prst !== 'rect') shape.prst = prst
    if (name === 'a:pic') {
      const rId = attrsOf(findChild(findChild(child, 'a:blipFill') ?? {}, 'a:blip') ?? {})[
        'r:embed'
      ]
      const dataUrl = rId ? ctx.mediaByRid?.get(rId) : undefined
      if (dataUrl) shape.imageDataUrl = dataUrl
    } else if (spPr && !findChild(spPr, 'a:noFill')) {
      const fill =
        colorNodeHex(findChild(spPr, 'a:solidFill'), ctx.themeColors) ??
        gradFillApproxHex(spPr, ctx.themeColors)
      if (fill) shape.fillHex = fill
    }
    const body = findChild(findChild(child, 'a:txSp') ?? {}, 'a:txBody')
    if (body) {
      const texts: string[] = []
      let sizePt: number | undefined
      let color: string | undefined
      for (const p of findChildren(body, 'a:p')) {
        const parts: string[] = []
        for (const r of findChildren(p, 'a:r')) {
          const t = findChild(r, 'a:t')
          if (t) parts.push(decodeNumericCharRefs(textOf(t)))
          const rPr = findChild(r, 'a:rPr')
          if (rPr && sizePt === undefined) {
            const sz = parseInt(attrsOf(rPr)['sz'] ?? '', 10)
            // raw canvas font size (hundredths of a point), deliberately unscaled
            if (Number.isFinite(sz) && sz > 0) sizePt = Math.round(sz / 100)
            const c = colorNodeHex(findChild(rPr, 'a:solidFill'), ctx.themeColors)
            if (c) color = c
          }
        }
        if (parts.join('').trim() !== '') texts.push(parts.join(''))
      }
      if (texts.length > 0) {
        shape.texts = texts
        if (sizePt) shape.fontSizePt = sizePt
        if (color) shape.textColorHex = color
      }
    }
    shapes.push(shape)
  }
  if (shapes.length === 0) return null
  // LO parity for severely overflowing canvas text (the canvas is authored
  // several times larger than its placed extent, so raw-size text dwarfs the
  // scaled boxes): LO stacks the text shapes as columns, each next column
  // starting about halfway down the previous column's text run. Reproducing
  // that stacking keeps the glyph reading order identical to LO's render.
  const textShapes = shapes.filter((s) => s.texts?.length && s.fontSizePt)
  const colGeom = (s: DiagramShape): { lines: number; pitchPx: number } => {
    const fontPx = (s.fontSizePt! * 96) / 72
    const charsPerLine = Math.max(1, Math.floor(s.wPx / (fontPx * 0.72)))
    const chars = (s.texts ?? []).join('').length
    return { lines: Math.ceil(chars / charsPerLine), pitchPx: fontPx * 1.2 }
  }
  const overflowing = textShapes.filter((s) => {
    const g = colGeom(s)
    return g.lines * g.pitchPx > 2 * s.hPx
  })
  if (overflowing.length > 0) {
    // the first overflowing column anchors at the canvas top (LO ignores the
    // scaled box offset once the text no longer fits the box)
    overflowing[0].yPx = 0
    for (let i = 1; i < overflowing.length; i++) {
      const prev = overflowing[i - 1]
      const g = colGeom(prev)
      overflowing[i].yPx = Math.round(prev.yPx + Math.ceil(g.lines / 2) * g.pitchPx - 23)
    }
    // single-letter-per-line columns explode into per-letter shapes ordered
    // top-down: the exported PDF then emits glyphs in painter order like LO,
    // and text extraction reads the interleaved columns identically
    for (const s of overflowing) {
      const g = colGeom(s)
      const chars = [...(s.texts ?? []).join('')]
      if (g.lines < chars.length) continue // wraps more than one char per line
      const at = shapes.indexOf(s)
      if (at === -1) continue
      const letters: DiagramShape[] = chars.map((ch, i) => ({
        xPx: s.xPx,
        yPx: Math.round(s.yPx + i * g.pitchPx),
        wPx: s.wPx,
        hPx: Math.ceil(g.pitchPx),
        texts: [ch],
        ...(s.fontSizePt ? { fontSizePt: s.fontSizePt } : {}),
        ...(s.textColorHex ? { textColorHex: s.textColorHex } : {}),
      }))
      shapes.splice(at, 1, ...letters)
    }
    shapes.sort((a, b) => a.yPx - b.yPx)
  }
  return {
    widthPx: emuToPx(extCx),
    heightPx: emuToPx(extCy),
    shapes,
    canvas: true,
  }
}

function isOnValue(v: string | undefined): boolean {
  return v === '1' || v === 'true'
}

function diagramParaOf(text: string, pPr: XNode | undefined): DiagramPara {
  const para: DiagramPara = { text }
  if (!pPr) return para
  const a = attrsOf(pPr)
  if (a['algn'] === 'l') para.align = 'left'
  else if (a['algn'] === 'ctr') para.align = 'center'
  else if (a['algn'] === 'r') para.align = 'right'
  else if (a['algn'] === 'just' || a['algn'] === 'dist') para.align = 'justify'
  if (a['rtl'] === '1') para.rtl = true
  const bullet = attrsOf(findChild(pPr, 'a:buChar') ?? {})['char']
  // one glyph: some writers repeat the character
  const glyph = bullet ? [...decodeNumericCharRefs(bullet)][0] : undefined
  if (glyph) para.bullet = glyph
  const marL = parseInt(a['marL'] ?? '', 10)
  if (Number.isFinite(marL) && marL !== 0) para.marginPx = Math.round(marL / EMU_PER_PX)
  const indent = parseInt(a['indent'] ?? '', 10)
  if (Number.isFinite(indent) && indent !== 0) para.indentPx = Math.round(indent / EMU_PER_PX)
  return para
}

function diagramTextBoxOf(
  txXfrm: XNode | undefined,
  shapeRot: number,
): DiagramShape['textBox'] | undefined {
  const off = txXfrm ? findChild(txXfrm, 'a:off') : undefined
  const ext = txXfrm ? findChild(txXfrm, 'a:ext') : undefined
  if (!txXfrm || !off || !ext) return undefined
  const px = (node: XNode, name: string): number =>
    Math.round(parseInt(attrsOf(node)[name] ?? '0', 10) / EMU_PER_PX)
  const box = { xPx: px(off, 'x'), yPx: px(off, 'y'), wPx: px(ext, 'cx'), hPx: px(ext, 'cy') }
  if (box.wPx <= 0 || box.hPx <= 0) return undefined
  const txRot = parseInt(attrsOf(txXfrm)['rot'] ?? '', 10)
  const total = (Number.isFinite(shapeRot) ? shapeRot : 0) + (Number.isFinite(txRot) ? txRot : 0)
  const deg = ((Math.round(total / 60000) % 360) + 360) % 360
  return deg ? { ...box, rotDeg: deg } : box
}

async function extractDiagramDrawing(
  xml: string,
  ctx: BuildContext,
): Promise<DiagramDisplay | null> {
  const dmPath = relPartPath(ctx, /r:dm\s*=\s*["']([^"']+)["']/.exec(xml)?.[1])
  if (!dmPath) return null
  const drawingPath = dmPath.replace(/data(\d*)\.xml$/, 'drawing$1.xml')
  const file = drawingPath !== dmPath ? ctx.zip.file(drawingPath) : null
  if (!file) return null
  // the owning drawing's extent is the last one before its dgm:relIds (a
  // paragraph can hold several drawings)
  const dmAt = xml.search(/r:dm\s*=/)
  const extentTags = [
    ...(dmAt >= 0 ? xml.slice(0, dmAt) : xml).matchAll(/<wp:extent[^>]*\/?>/g),
  ].map((m) => m[0])
  const extentTag = extentTags[extentTags.length - 1] ?? ''
  const extCx = parseInt(/\bcx\s*=\s*["'](\d+)["']/.exec(extentTag)?.[1] ?? '', 10)
  const extCy = parseInt(/\bcy\s*=\s*["'](\d+)["']/.exec(extentTag)?.[1] ?? '', 10)
  const extent = Number.isFinite(extCx) && Number.isFinite(extCy) ? [extCx, extCy] : undefined
  const widthPx = extent ? Math.round(extent[0] / EMU_PER_PX) : 0
  const heightPx = extent ? Math.round(extent[1] / EMU_PER_PX) : 0
  if (!widthPx || !heightPx) return null
  let parsed: XNode[]
  try {
    parsed = xmlParser.parse(await file.async('string')) as XNode[]
  } catch {
    return null
  }
  // picture fills resolve through the drawing part's own rels (../media/...)
  const relsPath = drawingPath.replace(/([^/]+)$/, '_rels/$1.rels')
  const rels = await parseRels(ctx.zip, relsPath)
  const mediaOf = async (rId: string): Promise<string | null> => {
    const rel = rels.get(rId)
    if (!rel || rel.targetMode === 'External') return null
    const path = resolveRelationshipTargetPath(drawingPath, rel.target)
    if (!path) return null
    const f = ctx.zip.file(path)
    if (!f) return null
    const mime = await imagePartMime(ctx.zip, path)
    if (!mime) return null
    if (isMetafileMime(mime))
      return metafileToDataUrl(await f.async('arraybuffer'), mime, {
        maxSidePx: MAX_METAFILE_RASTER_PX,
      })
    return mediaPartSrc(ctx.zip, f, path, mime)
  }
  const sps: XNode[] = []
  collectNodes(parsed, 'dsp:sp', sps)
  const shapes: DiagramShape[] = []
  for (const sp of sps) {
    const spPr = findChild(sp, 'dsp:spPr')
    if (!spPr) continue
    const xfrm = findChild(spPr, 'a:xfrm')
    const off = xfrm ? findChild(xfrm, 'a:off') : undefined
    const ext = xfrm ? findChild(xfrm, 'a:ext') : undefined
    if (!off || !ext) continue
    const shape: DiagramShape = {
      xPx: Math.round(parseInt(attrsOf(off)['x'] ?? '0', 10) / EMU_PER_PX),
      yPx: Math.round(parseInt(attrsOf(off)['y'] ?? '0', 10) / EMU_PER_PX),
      wPx: Math.round(parseInt(attrsOf(ext)['cx'] ?? '0', 10) / EMU_PER_PX),
      hPx: Math.round(parseInt(attrsOf(ext)['cy'] ?? '0', 10) / EMU_PER_PX),
    }
    const prst = attrsOf(findChild(spPr, 'a:prstGeom') ?? {})['prst']
    if (prst) shape.prst = prst
    // connectors carry cy="0"/cx="0"; only they may be zero-extent
    const isLine = prst === 'line' || (prst?.includes('Connector') ?? false)
    if ((shape.wPx <= 0 || shape.hPx <= 0) && !(isLine && (shape.wPx > 0 || shape.hPx > 0)))
      continue
    const rot = parseInt(attrsOf(xfrm!)['rot'] ?? '', 10)
    if (Number.isFinite(rot) && rot !== 0) shape.rotDeg = Math.round(rot / 60000)
    if (isOnValue(attrsOf(xfrm!)['flipH'])) shape.flipH = true
    if (isOnValue(attrsOf(xfrm!)['flipV'])) shape.flipV = true
    const ln = findChild(spPr, 'a:ln')
    if (ln && !findChild(ln, 'a:noFill')) {
      const lnHex = colorNodeHex(findChild(ln, 'a:solidFill'), ctx.themeColors)
      if (lnHex) {
        shape.lnHex = lnHex
        const w = parseInt(attrsOf(ln)['w'] ?? '', 10)
        shape.lnWPx = Number.isFinite(w) && w > 0 ? Math.max(1, Math.round(w / EMU_PER_PX)) : 1
      }
    }
    const blipFill = findChild(spPr, 'a:blipFill')
    if (blipFill) {
      const rId = attrsOf(findChild(blipFill, 'a:blip') ?? {})['r:embed']
      const dataUrl = rId ? await mediaOf(rId) : null
      if (dataUrl) {
        shape.imageDataUrl = dataUrl
        const fr = /<a:fillRect\s[^>]*\/>/.exec(serializeXNode(blipFill))?.[0]
        if (fr) {
          const rect = {
            l: rectFrac(fr, 'l'),
            t: rectFrac(fr, 't'),
            r: rectFrac(fr, 'r'),
            b: rectFrac(fr, 'b'),
          }
          if (rect.l || rect.t || rect.r || rect.b) shape.fillRect = rect
        }
      }
    } else {
      const solid = findChild(spPr, 'a:solidFill')
      const srgb = solid ? attrsOf(findChild(solid, 'a:srgbClr') ?? {})['val'] : undefined
      const scheme = solid ? attrsOf(findChild(solid, 'a:schemeClr') ?? {})['val'] : undefined
      if (srgb) shape.fillHex = srgb
      else if (scheme) shape.fillHex = colorNodeHex(solid, ctx.themeColors) ?? '9AB5E4'
      else if (!solid) {
        const grad = gradFillApproxHex(spPr, ctx.themeColors)
        if (grad) shape.fillHex = grad
      }
    }
    const body = findChild(sp, 'dsp:txBody')
    if (body) {
      const texts: string[] = []
      const paras: DiagramPara[] = []
      let sizePt: number | undefined
      let color: string | undefined
      let bold = false
      for (const p of findChildren(body, 'a:p')) {
        const parts: string[] = []
        for (const r of findChildren(p, 'a:r')) {
          const t = findChild(r, 'a:t')
          if (t) parts.push(decodeNumericCharRefs(textOf(t)))
          const rPr = findChild(r, 'a:rPr')
          if (rPr && sizePt === undefined) {
            const sz = parseInt(attrsOf(rPr)['sz'] ?? '', 10)
            if (Number.isFinite(sz) && sz > 0) sizePt = Math.round(sz / 100)
            const fill = findChild(rPr, 'a:solidFill')
            const c =
              (fill ? attrsOf(findChild(fill, 'a:srgbClr') ?? {})['val'] : undefined) ??
              colorNodeHex(fill, ctx.themeColors)
            if (c) color = c
            bold = attrsOf(rPr)['b'] === '1'
          }
        }
        if (parts.join('').trim() !== '') {
          texts.push(parts.join(''))
          paras.push(diagramParaOf(parts.join(''), findChild(p, 'a:pPr')))
        }
      }
      if (texts.length > 0) {
        shape.texts = texts
        if (sizePt) shape.fontSizePt = sizePt
        // a run without its own fill takes the style's font colour, else tx1;
        // on an unfilled shape the text keeps following the page text colour
        const fontRef = findChild(findChild(sp, 'dsp:style') ?? {}, 'a:fontRef')
        color ??= colorNodeHex(fontRef, ctx.themeColors)
        if (!color && fontRef && shape.fillHex) color = ctx.themeColors?.dk1 ?? '000000'
        if (color) shape.textColorHex = color
        const textBox = diagramTextBoxOf(findChild(sp, 'dsp:txXfrm'), rot)
        if (textBox) {
          shape.textBox = textBox
          shape.paras = paras
          if (bold) shape.textBold = true
          const bodyPr = attrsOf(findChild(body, 'a:bodyPr') ?? {})
          const anchor = bodyPr['anchor']
          if (anchor === 't' || anchor === 'ctr' || anchor === 'b') shape.textAnchor = anchor
          const ins = (name: string, dflt: number): number => {
            const v = parseInt(bodyPr[name] ?? '', 10)
            return Math.round((Number.isFinite(v) ? v : dflt) / EMU_PER_PX)
          }
          shape.textInsetsPx = {
            l: ins('lIns', 91440),
            t: ins('tIns', 45720),
            r: ins('rIns', 91440),
            b: ins('bIns', 45720),
          }
        }
      }
    }
    shapes.push(shape)
  }
  return shapes.length > 0 ? { widthPx, heightPx, shapes } : null
}

/**
 * OLE embed degrade: the original packages a preview picture
 * (v:imagedata) and declares its kind (o:OLEObject ProgID) — surface both
 * instead of a bare type label.
 */
async function oleDisplay(
  xml: string,
  ctx: BuildContext,
  fullParaXml = xml,
): Promise<
  Pick<
    Block,
    | 'imageDataUrl'
    | 'oleProgId'
    | 'imageWidthPx'
    | 'imageHeightPx'
    | 'imageAlign'
    | 'formulaDisplay'
    | 'styleId'
  >
> {
  const out: Pick<
    Block,
    | 'imageDataUrl'
    | 'oleProgId'
    | 'imageWidthPx'
    | 'imageHeightPx'
    | 'imageAlign'
    | 'formulaDisplay'
    | 'styleId'
  > = {}
  const progId = /<o:OLEObject[^>]*ProgID="([^"]+)"/.exec(xml)?.[1]
  if (progId) out.oleProgId = progId
  // MathType / Equation Editor OLE embed: decode MTEF binary to OMML -> MathML
  // so it renders as crisp vector math while keeping the original <w:object>
  // untouched on save. Falls through cleanly to the preview picture on null.
  const oleTarget = oleMathTargetOf(xml)
  if (oleTarget) {
    const omml = await decodeOleMathPart(
      ctx.zip,
      ctx.rels,
      oleTarget.rId,
      ctx.sourcePath ?? 'word/document.xml',
    )
    if (omml) {
      const tokens = mathTokens(omml)
      const mathml = ommlToMathML(omml, ctx.mathLimits)
      if (mathml) {
        const latex = ommlToLatex(omml)
        const pPr = /<w:pPr>[\s\S]*?<\/w:pPr>/.exec(fullParaXml)?.[0] ?? ''
        const styleId = tagAttr(pPr, 'w:pStyle', 'w:val')
        const eff = resolveParagraphPropsXml(fullParaXml, resolverOf(ctx))
        const sz = parseInt(tagAttr(xml, 'w:sz', 'w:val') ?? '', 10)
        const sizeHalfPoints = Number.isFinite(sz) ? Math.max(1, sz) : mathSizeHalfPoints(omml, eff)
        const align =
          eff.align === 'center' || eff.align === 'right' || eff.align === 'left'
            ? eff.align
            : 'left'
        if (styleId) out.styleId = styleId
        out.formulaDisplay = {
          tokens,
          mathml,
          omml,
          ...(latex ? { latex } : {}),
          ...(sizeHalfPoints ? { sizeHalfPoints } : {}),
          align,
          oleMathType: true,
          ...directParaGeometry(eff),
          ...additiveSpacingOf(resolverOf(ctx)),
        }
      }
    }
  }
  const path = relPartPath(ctx, /<v:imagedata[^>]*r:id="([^"]+)"/.exec(xml)?.[1])
  const file = path ? ctx.zip.file(path) : null
  if (file && path) {
    const mime = await imagePartMime(ctx.zip, path)
    if (isMetafileMime(mime)) {
      const converted = await metafileToDataUrl(await file.async('arraybuffer'), mime, {
        maxSidePx: MAX_METAFILE_RASTER_PX,
      })
      if (converted) out.imageDataUrl = converted
    } else if (mime) {
      out.imageDataUrl = await mediaPartSrc(ctx.zip, file, path, mime)
    }
  }
  // Word draws the preview at the declared size — v:shape style (pt), falling
  // back to w:object dxaOrig/dyaOrig (twips). Without it the metafile preview's
  // intrinsic pixels (2x dpiScale) blow up to the full content width.
  const style = /<v:shape [^>]*style="([^"]*)"/.exec(xml)?.[1] ?? ''
  const wPt = parseFloat(/(?:^|;)width:([\d.]+)pt/.exec(style)?.[1] ?? '')
  const hPt = parseFloat(/(?:^|;)height:([\d.]+)pt/.exec(style)?.[1] ?? '')
  const objAttrs = /<w:object\b[^>]*>/.exec(xml)?.[0] ?? ''
  const wTw = parseInt(/w:dxaOrig="(\d+)"/.exec(objAttrs)?.[1] ?? '', 10)
  const hTw = parseInt(/w:dyaOrig="(\d+)"/.exec(objAttrs)?.[1] ?? '', 10)
  const w = wPt > 0 ? (wPt / 72) * 96 : wTw > 0 ? wTw / 15 : 0
  const h = hPt > 0 ? (hPt / 72) * 96 : hTw > 0 ? hTw / 15 : 0
  if (w > 0) out.imageWidthPx = Math.round(w)
  if (h > 0) out.imageHeightPx = Math.round(h)
  const jc = /<w:jc w:val="([^"]+)"/.exec(xml)?.[1]
  if (jc === 'center') out.imageAlign = 'center'
  else if (jc === 'right' || jc === 'end') out.imageAlign = 'right'
  return out
}

/**
 * Load and parse the chart part referenced by a chart drawing paragraph.
 * The part's original XML is kept in ctx.chartParts so data edits can be
 * patched into it at save time (the body paragraph itself never changes).
 */
async function extractChart(xml: string, ctx: BuildContext): Promise<ChartDisplay | null> {
  const rId = /<cx?:chart [^>]*r:id="([^"]+)"/.exec(xml)?.[1]
  const rel = rId ? ctx.rels.get(rId) : undefined
  if (!rel || rel.targetMode === 'External') return null
  const path = resolveRelationshipTargetPath(ctx.sourcePath ?? 'word/document.xml', rel.target)
  if (!path) return null
  const file = ctx.zip.file(path)
  if (!file) return null
  const partXml = await file.async('string')
  const display = parseChartPartXml(partXml, path, ctx.themeColors)
  if (display) {
    // chartex (cx:) parts are display-only degrades: the data-edit patcher
    // speaks classic c: syntax, so keeping them out makes edits no-ops
    // instead of corruption (one of ours is written anew, not patched)
    if (isRebuildableChart(partXml, display)) display.rebuildable = true
    if (display.rebuildable || !partXml.includes('<cx:chartSpace')) ctx.chartParts[path] = partXml
    const extentTag = /<wp:extent[^>]*\/?>/.exec(xml)?.[0] ?? ''
    const cx = parseInt(/\bcx\s*=\s*["'](\d+)["']/.exec(extentTag)?.[1] ?? '', 10)
    const cy = parseInt(/\bcy\s*=\s*["'](\d+)["']/.exec(extentTag)?.[1] ?? '', 10)
    if (Number.isFinite(cx) && cx > 0) display.widthPx = Math.round(cx / EMU_PER_PX)
    if (Number.isFinite(cy) && cy > 0) display.heightPx = Math.round(cy / EMU_PER_PX)
    const slash = path.lastIndexOf('/')
    const relsXml = await ctx.zip
      .file(`${path.slice(0, slash)}/_rels/${path.slice(slash + 1)}.rels`)
      ?.async('string')
    const stage = chartStageOf(
      partXml,
      await ctx.zip.file(THEME_PART_PATH)?.async('string'),
      !!relsXml && /relationships\/chartStyle"/.test(relsXml),
      display,
    )
    if (stage) {
      display.stage = stage
      display.stageCategories = [...display.categories]
    }
  }
  return display
}
