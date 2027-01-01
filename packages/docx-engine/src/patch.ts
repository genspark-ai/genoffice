import JSZip from 'jszip'
import {
  applyLinkFieldEdits,
  pictureLinkToken,
  resolvePictureLinkTokens,
  withPictureLink,
} from './link-fields'
import {
  hasPictureHyperlinkToken,
  pictureLinkScope,
  resolvePictureHyperlinkTokens,
  setPictureHyperlink,
  type PictureHyperlink,
} from './picture-hyperlink'
import { bindUnboundPrefixes, ignorePrefix, rootNamespaces } from './xml-namespaces'
import { maxDrawingId, regroupDrawings, type DrawingGroup } from './group-drawings'
import {
  applyRevisionResolutions,
  cleanMoveRangeMarkers,
  resolvePropChangeXml,
} from './revision-xml'
import { REDACT_EL, REDACT_NS, REDACT_PREFIX } from '@genoffice/agent-core/redact-range'
import {
  applyImageWrap,
  setAnchorWrapDistances,
  generateParagraphXml,
  inlineRunsXml,
  mergePPrFormat,
  splitXmlChildren,
  inlinePictureDrawingXml,
  NEW_PICTURE_SVG_SUFFIX,
  NEW_PICTURE_TOKEN_PREFIX,
  patchTableCellTexts,
  svgBlipExt,
  type CellParaPatch,
} from './generate'
import { hfHeldParagraphs, hfWithHeld, type HfHeldContent } from './hf-held-content'
import {
  hfMarkedPlaces,
  hfPlaceBytes,
  hfPlacedContent,
  hfReadMarks,
  isHfProtectedPara,
} from './hf-source'
import {
  NOTE_CONTENT_TYPE,
  NOTE_PART_PATH,
  NOTE_REL_TYPE,
  buildNotesXml,
  rootAttributes,
  type NoteKind,
} from './notes'
import { wholeParagraphDeletion } from './picture-paragraph-revision'
import {
  INK_MEDIA_PREFIX,
  anchoredInkRunXml,
  injectInkRunsIntoParagraph,
  stripInkRuns,
} from './ink'
import { resolveRelationshipTargetPath } from './parse-package'
import {
  applyRemoveParts,
  planRemoveParts,
  removePartsRefusalMessageFor,
  type RemovePartsOptions,
} from './remove-parts'
import {
  HF_DRAWING_RE,
  assertZipWithinLimits,
  hfHyperlinkPictureFrag,
  hfPartPlaces,
  hfSinglePictureFrag,
  resolveMainDocumentPath,
  type ParseExtras,
} from './parse'
import { cleanupDocxOwnedResources, referencedRelationshipIds } from './resource-cleanup'
import {
  KEY_CUSTOMIZATIONS_CONTENT_TYPE,
  KEY_CUSTOMIZATIONS_PART_PATH,
  KEY_CUSTOMIZATIONS_REL_TYPE,
  keyCustomizationsPath,
} from './key-customizations'
import { loadDocxZip } from './zip-load'
import {
  BLANK_NUMBERING_XML,
  abstractNumXml,
  listStyleAbstractNumXml,
  listStyleXml,
  customLevelXml,
  mergeLevelXml,
  numPicBulletXml,
  type CustomNumberingLevel,
} from './blank'
import {
  applyPageNumType,
  applySectionNoteProps,
  applySectionSettings,
  defaultSectPrXml,
  applySettingsNoteProps,
  applySectionStartType,
  applyTitlePg,
  hfReferenceRId,
  hfReferenceTags,
  hfReferenceType,
  injectIntoSectPr,
} from './section'
import {
  CUSTOM_XML_REL_TYPE,
  buildSourcesItemPropsXml,
  buildSourcesXml,
  findSourcesPart,
  type CitationStyleId,
} from './sources'
import {
  THEME_CONTENT_TYPE,
  THEME_PART_PATH,
  THEME_REL_TYPE,
  editedThemeXml,
  type ThemeFormat,
} from './theme'
import {
  buildChartPartXml,
  buildChartWorkbookXlsxBase64,
  CHART_WORKBOOK_REL_TYPE,
  scatterXValues,
} from './chart'
import type {
  CommentInfo,
  DocProtection,
  KinsokuCustom,
  MailMergeMainType,
  DrawingGrid,
  WriteProtection,
  GeneratedBlock,
  HeaderFooter,
  HfPictureLink,
  HfParagraph,
  Run,
  NewChart,
  NewImage,
  NewInkImage,
  NoteInfo,
  NoteProps,
  ParsedDoc,
  RevisionInfo,
  SdtShell,
  PageNumberChapter,
  SectionSettings,
  SourceInfo,
  StyleInfo,
  ThemeColors,
  ThemeFonts,
} from './types'
import { PAGE_MARK, SECTION_PAGES_MARK, TOTAL_PAGES_MARK } from './types'
import { patchParagraphTexts } from './text-patch'
import { balanceFieldChars } from './field-balance'
import {
  builtInHfStyleUpsert,
  NEW_STYLES_XML,
  mergeDefaultFontsXml,
  dropStyleRefsXml,
  hasStyleXml,
  styleRemovalIds,
  upsertStyleXml,
  type DefaultFonts,
  type StyleUpsert,
} from './style-upsert'
import { builtInHeadingStyleUpsert } from './builtin-quick-styles'
import {
  WATERMARK_NS,
  isPictureWatermark,
  isWatermarkChild,
  pictureWatermarkParagraphXml,
  readPictureWatermark,
  watermarkParagraphXml,
  type Watermark,
} from './watermark'
import { escapeXmlAttr, escapeXmlText } from './xml-utils'
import {
  buildContentControlXml,
  nextContentControlId,
  splitContentControlHalves,
  type ContentControlSpec,
} from './content-control'
import {
  CUSTOM_PROPERTIES_CONTENT_TYPE,
  CUSTOM_PROPERTIES_PATH,
  CUSTOM_PROPERTIES_REL_TYPE,
  patchZoteroDocumentDataXml,
} from './zotero-doc-props'
import { applyPropertyChanges, type PropertyChanges } from './doc-properties'
import { patchHfPictureAlignXml, patchHfPicturesXml } from './run-picture'
import {
  injectIntoParagraph,
  paragraphPermMarkers,
  restoreParagraphPermMarkers,
} from './perm-ranges'
import { restoreLostInlineControls } from './inline-sdt-restore'
import { saveMathPr, type MathPrEdit } from './math-pr'

/**
 * Relationship attributes are read quote-agnostically and with any spacing
 * around `=`, because a .rels part may legally spell them either way. An
 * id read as "absent" is worse than no read at all: the counter that hands out
 * new rIds restarts below one that is already taken, and the save emits a
 * duplicate Id into the same part. Same rule as the pptx engine's reader.
 */
const RELATIONSHIP_ID_NUMBER = /\bId\s*=\s*(["'])rId(\d+)\1/g
const RELATIONSHIP_ID = /\bId\s*=\s*(["'])([^"']*)\1/
const RELATIONSHIP_TYPE = /\bType\s*=\s*(["'])([^"']*)\1/
const RELATIONSHIP_TARGET = /\bTarget\s*=\s*(["'])([^"']*)\1/

/** One <Relationship .../> empty tag, either quote style. */
const RELATIONSHIP_TAG = /<Relationship\b[^>]*\/>/g

/**
 * wp:docPr/@id of a drawing, either quote style. Read to find the ids the
 * document already owns, for the same reason as RELATIONSHIP_ID_NUMBER above:
 * an id read as "absent" is worse than no read at all, because a new picture
 * then mints one that is already in use.
 */
const DRAWING_DOCPR_ID = /<wp:docPr\s[^>]*?\bid\s*=\s*(["'])(\d+)\1/g

/** w:id of a bookmark endpoint, either quote style */
const BOOKMARK_ID = /<w:bookmark(?:Start|End)\s[^>]*?\bid\s*=\s*(["'])(\d+)\1/g

/** wp:docPr/@id of a newly embedded picture is DOCPR_ID_BASE + its sequence */
const DOCPR_ID_BASE = 9000

/**
 * CT_Settings child sequence (ECMA-376 17.15.1.78), in schema order. The type is
 * an xsd:sequence, so a child written at the wrong position makes Word offer to
 * repair the part. Local names, because a settings part may spell its elements
 * with the w: prefix or with a default namespace.
 */
const SETTINGS_CHILD_ORDER = [
  'writeProtection',
  'view',
  'zoom',
  'removePersonalInformation',
  'removeDateAndTime',
  'doNotDisplayPageBoundaries',
  'displayBackgroundShape',
  'printPostScriptOverText',
  'printFractionalCharacterWidth',
  'printFormsData',
  'embedTrueTypeFonts',
  'embedSystemFonts',
  'saveSubsetFonts',
  'saveFormsData',
  'mirrorMargins',
  'alignBordersAndEdges',
  'bordersDoNotSurroundHeader',
  'bordersDoNotSurroundFooter',
  'gutterAtTop',
  'hideSpellingErrors',
  'hideGrammaticalErrors',
  'activeWritingStyle',
  'proofState',
  'formsDesign',
  'attachedTemplate',
  'linkStyles',
  'stylePaneFormatFilter',
  'stylePaneSortMethod',
  'documentType',
  'mailMerge',
  'revisionView',
  'trackRevisions',
  'doNotTrackMoves',
  'doNotTrackFormatting',
  'documentProtection',
  'autoFormatOverride',
  'styleLockTheme',
  'styleLockQFSet',
  'defaultTabStop',
  'autoHyphenation',
  'consecutiveHyphenLimit',
  'hyphenationZone',
  'doNotHyphenateCaps',
  'showEnvelope',
  'summaryLength',
  'clickAndTypeStyle',
  'defaultTableStyle',
  'evenAndOddHeaders',
  'bookFoldRevPrinting',
  'bookFoldPrinting',
  'bookFoldPrintingSheets',
  'drawingGridHorizontalSpacing',
  'drawingGridVerticalSpacing',
  'displayHorizontalDrawingGridEvery',
  'displayVerticalDrawingGridEvery',
  'doNotUseMarginsForDrawingGridOrigin',
  'drawingGridHorizontalOrigin',
  'drawingGridVerticalOrigin',
  'doNotShadeFormData',
  'noPunctuationKerning',
  'characterSpacingControl',
  'printTwoOnOne',
  'strictFirstAndLastChars',
  'noLineBreaksAfter',
  'noLineBreaksBefore',
  'savePreviewPicture',
  'doNotValidateAgainstSchema',
  'saveInvalidXml',
  'ignoreMixedContent',
  'alwaysShowPlaceholderText',
  'doNotDemarcateInvalidXml',
  'saveXmlDataOnly',
  'useXSLTWhenSaving',
  'saveThroughXslt',
  'showXMLTags',
  'alwaysMergeEmptyNamespace',
  'updateFields',
  'hdrShapeDefaults',
  'footnotePr',
  'endnotePr',
  'compat',
  'docVars',
  'rsids',
  'mathPr',
  'uiCompat97To2003',
  'attachedSchema',
  'themeFontLang',
  'clrSchemeMapping',
  'doNotIncludeSubdocsInStats',
  'doNotAutoCompressPictures',
  'forceUpgrade',
  'captions',
  'readModeInkLockDown',
  'smartTagType',
  'schemaLibrary',
  'shapeDefaults',
  'doNotEmbedSmartTags',
  'decimalSymbol',
  'listSeparator',
] as const

/** an element start tag anywhere in the part, capturing the local name */
const ELEMENT_LOCAL_NAME = /<(?:[A-Za-z0-9._-]+:)?([A-Za-z0-9._-]+)[\s/>]/g

/** rank of a CT_Settings child; -1 for a child this list does not model */
function settingsChildRank(localName: string): number {
  return (SETTINGS_CHILD_ORDER as readonly string[]).indexOf(localName)
}

/**
 * Insert `childXml` as a child of the w:settings root at its CT_Settings
 * position, leaving every other child byte-identical. Each apply* used to
 * insert right after the open tag, so whichever ran last took the first slot
 * and a save touching several settings came out in the reverse of the sequence.
 */
function insertSettingsChild(xml: string, localName: string, childXml: string): string {
  const rank = settingsChildRank(localName)
  for (const m of xml.matchAll(ELEMENT_LOCAL_NAME)) {
    // Anchor on a child whose position this list knows: an unmodeled element
    // (including the w:settings root itself) could sit anywhere in the
    // sequence, so it is not a safe place to cut.
    if (settingsChildRank(m[1]) > rank) {
      const at = m.index
      return xml.slice(0, at) + childXml + xml.slice(at)
    }
  }
  // nothing modeled to order against: land last, or after the root open tag
  const close = xml.match(/<\/(?:[A-Za-z0-9._-]+:)?settings>/)
  if (close?.index !== undefined) {
    return xml.slice(0, close.index) + childXml + xml.slice(close.index)
  }
  return xml.replace(/(<([A-Za-z0-9._-]+:)?settings\b[^>]*>)/, `$1${childXml}`)
}

/**
 * The <Relationship> tag carrying a given Id, either quote style and with any
 * spacing around `=`. Used both to reclaim the relationship a superseded
 * watermark owned and to tell which ids the part already hands out, so the two
 * stay consistent: an id the reclaim failed to free is never the one reissued.
 */
const relTagWithId = (id: string): RegExp =>
  new RegExp(`<Relationship\\s[^>]*\\bId\\s*=\\s*(["'])${id}\\1[^>]*/>`)

/** The `<Relationship ` half of relTagWithId's shape, which anchors a candidate tag. */
const RELATIONSHIP_TAG_MARKER = /<Relationship\s/

/**
 * An exact `Id="rIdN"` inside a candidate tag. The id text is captured
 * verbatim, so a zero-padded `rId02` is kept distinct from `rId2` exactly as
 * relTagWithId's literal comparison keeps them distinct.
 */
const RELATIONSHIP_TAG_ID = /\bId\s*=\s*(["'])(rId\d+)\1/g

/**
 * Every relationship id a .rels part already hands out. One pass over the part,
 * answering the same question as relTagWithId for every id at once: a tag only
 * counts when it opens with `<Relationship `, self-closes, and spells that id
 * inside itself, so the ids the allocator treats as taken stay exactly the ids
 * the reclaim can free. Testing one candidate id at a time instead costs a full
 * scan of the part per candidate, which is quadratic in the relationship count -
 * a few MB of relationships then takes minutes to allocate a single id.
 */
const occupiedRelIds = (relsXml: string): Set<string> => {
  const taken = new Set<string>()
  let pos = 0
  while (pos < relsXml.length) {
    const gt = relsXml.indexOf('>', pos)
    if (gt === -1) break
    // relTagWithId's `[^>]*` cannot cross a `>`, so one candidate tag is one
    // `>`-delimited run, and it only matches when that run self-closes
    if (relsXml[gt - 1] === '/') {
      const chunk = relsXml.slice(pos, gt)
      const marker = chunk.search(RELATIONSHIP_TAG_MARKER)
      if (marker !== -1) {
        RELATIONSHIP_TAG_ID.lastIndex = marker
        let m: RegExpExecArray | null
        while ((m = RELATIONSHIP_TAG_ID.exec(chunk)) !== null) taken.add(m[2])
      }
    }
    pos = gt + 1
  }
  return taken
}

/**
 * Lowest id from rId1 this part does not already hand out, so a gap is reused
 * rather than skipped. Deliberately not maxRelId + 1: that never fills a gap and
 * starts at rId1001 for an absent part, so it would hand out a different id
 * than the part's own numbering implies.
 */
export const nextFreeRelId = (relsXml: string): string => {
  const taken = occupiedRelIds(relsXml)
  let n = 1
  while (taken.has(`rId${n}`)) n++
  return `rId${n}`
}

export type ParsedDocFull = ParsedDoc & { extras: ParseExtras }

/** run properties of the comment reference marks, by comment id: the model does not hold them */
function commentReferenceRPr(documentXml: string): Map<string, string> {
  const marks =
    /(<w:rPr>(?:(?!<\/?w:rPr>)[\s\S])*<\/w:rPr>)\s*<w:commentReference\s[^>]*?w:id="([^"]*)"/g
  return new Map([...documentXml.matchAll(marks)].map((m) => [m[2]!, m[1]!]))
}

function restoreCommentReferenceStyles(xml: string, rPrById: ReadonlyMap<string, string>): string {
  if (rPrById.size === 0) return xml
  return xml.replace(
    /<w:r>(<w:commentReference w:id="([^"]*)"\/>)/g,
    (_, mark: string, id: string) => `<w:r>${rPrById.get(id) ?? ''}${mark}`,
  )
}

/** the original body block a save block came from, when it has one */
function saveBlockDocxIndex(fb: SaveBlock): number | undefined {
  if (fb.kind === 'original') return fb.docxIndex
  if (fb.kind === 'generated' || fb.kind === 'xml') return fb.docxIndex
  return undefined
}

/**
 * Editing-permission markers of top-level paragraphs that are gone (joined
 * into the paragraph above, or deleted) go to the nearest paragraph still
 * there. An end moves back to the paragraph before the one that was removed,
 * so a range whose last paragraph was merged into the one above still closes
 * after the merged paragraph. Without it the start stayed, the end vanished,
 * and on reopen the range ran to the end of the document, unlocking it all. A
 * start moves forward to the next paragraph. Markers still in the body stay
 * where they are; each one is written once.
 */
function rehomeLostPermMarkers(
  parts: string[],
  placed: ReadonlyArray<{ part: number; docxIndex: number | undefined }>,
  elements: ReadonlyArray<{ name: string; start: number; end: number }>,
  documentXml: string,
): void {
  const kept = new Set(placed.map((p) => p.docxIndex).filter((i) => i !== undefined))
  const isParagraph = (part: number) =>
    /^<w:p[\s>]/.test(parts[part]!) && parts[part]!.endsWith('</w:p>')
  let body = parts.join('')
  elements.forEach((el, index) => {
    if (el.name !== 'w:p' || kept.has(index)) return
    const { starts, ends } = paragraphPermMarkers(documentXml.slice(el.start, el.end))
    const lostStarts = starts.filter((m) => !body.includes(m))
    const lostEnds = ends.filter((m) => !body.includes(m))
    if (lostStarts.length === 0 && lostEnds.length === 0) return
    // the first block that came after the removed paragraph in the original
    const next = placed.findIndex((p) => p.docxIndex !== undefined && p.docxIndex > index)
    const before = (next === -1 ? placed : placed.slice(0, next)).filter((p) => isParagraph(p.part))
    const after = (next === -1 ? [] : placed.slice(next)).filter((p) => isParagraph(p.part))
    const endHome = before[before.length - 1] ?? after[0]
    const startHome = after[0] ?? before[before.length - 1]
    if (lostEnds.length > 0 && endHome) {
      // a paragraph after the removed one takes the end at its start: nothing of it is covered
      parts[endHome.part] =
        endHome === before[before.length - 1]
          ? injectIntoParagraph(parts[endHome.part]!, '', lostEnds.join(''))
          : injectIntoParagraph(parts[endHome.part]!, lostEnds.join(''), '')
    }
    if (lostStarts.length > 0 && startHome) {
      parts[startHome.part] =
        startHome === after[0]
          ? injectIntoParagraph(parts[startHome.part]!, lostStarts.join(''), '')
          : injectIntoParagraph(parts[startHome.part]!, '', lostStarts.join(''))
    }
    body = parts.join('')
  })
}

/** Body content in final editor order (hidden trailing elements are appended automatically). */
export type SaveBlock = (
  | { kind: 'original'; docxIndex: number }
  | { kind: 'generated'; block: GeneratedBlock; docxIndex?: number }
  /** self-contained OOXML fragment created by the editor (e.g. a new table);
   *  docxIndex marks the source block (kept when a section-break paragraph is
   *  rewritten, used to inject per-section header references); replaceImage
   *  swaps the fragment's picture bytes in place (new media part, a:blip
   *  re-pointed) so crop/background-removal keep the original drawing XML */
  | {
      kind: 'xml'
      xml: string
      docxIndex?: number
      /** svgBase64: the new bytes as an SVG, written beside the bitmap */
      replaceImage?: { base64: string; mime: NewImage['mime']; svgBase64?: string }
      /** the outside file the fragment's picture is linked to from now on; null breaks the link */
      imageLink?: string | null
    }
  /** a new inline image; bytes become word/media/... + relationship */
  | { kind: 'image'; image: NewImage }
  /** several anchored pictures sharing one holder paragraph (page-pinned floats
   *  of a rebuilt page): one block instead of one empty paragraph per picture */
  | { kind: 'images'; images: NewImage[] }
  /** a new embedded chart; data becomes word/charts/chartN.xml + relationship */
  | { kind: 'chart'; chart: NewChart; extentPx?: { w: number; h: number } }
) & {
  /** Top-level tracked insertion/deletion wrapper. */
  revision?: { kind: 'ins' | 'del' } & RevisionInfo
}

export interface SaveOptions {
  /** save timestamp (ISO), written to docProps/core.xml dcterms:modified; default = now */
  savedAt?: string
  /**
   * Block-level content controls (w:sdt) for the saved body. `wrap` puts the
   * listed body blocks into one new control (the blocks stay individually
   * editable). `unwrap` removes the wrapper of every control with that tag and
   * leaves its blocks as plain body children; nested controls are unwrapped
   * level by level (unwrapping an inner tag keeps the outer shell, unwrapping
   * the outer tag keeps inner controls as their blocks' own shells) and a tag
   * that appears more than once is unwrapped everywhere. Inline (run-level)
   * controls are reported read-only and are not unwrapped by this option.
   */
  contentControls?: {
    wrap?: Array<{ docxIndexes: number[]; spec: ContentControlSpec }>
    unwrap?: Array<{ tag: string }>
  }
  /** first revision id the save may mint; a caller that assigned ids itself passes the one after its last */
  revisionIdFloor?: number
  /** total page count at save time: the cached result written into NUMPAGES fields (viewers that do not recompute fields show it); default 1 */
  pageCount?: number
  /** bytes of pictures the editor placed inside existing paragraphs (table cells),
   *  keyed by the placeholder token their drawing XML carries (NEW_PICTURE_TOKEN_PREFIX) */
  newPictures?: Record<string, { base64: string; mime: NewImage['mime']; svgBase64?: string }>
  /** Zotero document preferences; written as Word-compatible 255-character custom-property chunks */
  zoteroDocumentData?: string
  /** replace the trailing w:sectPr with this XML before the field-level options below apply (headless editors that keep the sectPr itself) */
  trailingSectPr?: string
  /** resolve the trailing sectPr's tracked w:sectPrChange: accept drops the record, reject restores the previous sectPr */
  trailingSectPrChange?: 'accept' | 'reject'
  /** rewrite page size / margins in the trailing w:sectPr */
  section?: SectionSettings
  /** last-section start type (w:type); rewrites the trailing sectPr when inserting a continuous section break; undefined = keep */
  sectionStartType?: 'nextPage' | 'continuous' | 'evenPage' | 'oddPage' | 'nextColumn'
  /** last-section page numbering (w:pgNumType): both fmt/start unset = remove the tag; undefined = keep */
  pgNumType?: { fmt?: string; start?: number; chapter?: PageNumberChapter | null }
  /** page color: hex without '#' to set, null to remove, undefined to keep as-is */
  pageColor?: string | null
  /** replace/create the default page header (single centered line); undefined = keep */
  header?: HeaderFooter
  /** replace/create the default page footer; undefined = keep */
  footer?: HeaderFooter
  /** first-page header/footer parts (w:type="first"); undefined = keep */
  headerFirst?: HeaderFooter
  footerFirst?: HeaderFooter
  /** even-page header/footer parts (w:type="even"); undefined = keep */
  headerEven?: HeaderFooter
  footerEven?: HeaderFooter
  /** "different first page": set/remove w:titlePg in the trailing sectPr */
  titlePg?: boolean
  /**
   * Per-section header/footer edits (non-last sections of multi-section docs, default
   * variant). lastBlockIndex locates the section's break paragraph: if the section
   * already has a matching reference, the referenced part is rewritten (earlier sections
   * sharing the part change with it — Word's "same as previous" semantics); if there is
   * no reference (inherited from the previous section), a new part is created and the
   * reference injected into this section's sectPr (the section becomes independent,
   * earlier sections are unaffected).
   */
  sectionHf?: Array<{
    lastBlockIndex: number
    kind: 'header' | 'footer'
    hf: HeaderFooter
    /** w:type of the reference; absent = default */
    variant?: 'default' | 'first' | 'even'
  }>
  /**
   * Word's "Link to Previous" switched on: drop the section's own header/footer
   * reference of that variant so it inherits the previous section's part again.
   * lastBlockIndex locates the sectPr (a break paragraph or the trailing sectPr).
   */
  sectionHfUnlink?: Array<{
    lastBlockIndex: number
    kind: 'header' | 'footer'
    variant?: 'default' | 'first' | 'even'
  }>
  /** "different odd & even pages": set/remove settings.xml w:evenAndOddHeaders */
  evenAndOddHeaders?: boolean
  /** mirrored facing pages: set/remove settings.xml w:mirrorMargins */
  mirrorMargins?: boolean
  /** Hide Grammar Errors: set/remove settings.xml w:hideGrammaticalErrors */
  hideGrammaticalErrors?: boolean
  /** Track Changes left on at save time: set/remove settings.xml w:trackRevisions */
  trackRevisions?: boolean
  /** Track moves: remove/set settings.xml w:doNotTrackMoves */
  trackMoves?: boolean
  /** automatic hyphenation of the whole document: set/remove settings.xml w:autoHyphenation */
  autoHyphenation?: boolean
  /** the finer hyphenation rules of settings.xml; only the fields given are written */
  hyphenation?: {
    /** false writes w:doNotHyphenateCaps */
    caps?: boolean
    /** w:consecutiveHyphenLimit; 0 = no limit (the element is removed) */
    consecutiveLimit?: number
    /** w:hyphenationZone, twips */
    zoneTwips?: number
  }
  /** the gap between default tab stops, twips: settings.xml w:defaultTabStop */
  defaultTabStopTwips?: number
  /** section gutters sit at the top of the page instead of the binding side: set/remove settings.xml w:gutterAtTop */
  gutterAtTop?: boolean
  /** the document is a mail-merge main document of that kind (settings.xml w:mailMerge w:mainDocumentType); null: it is none */
  mailMergeMainType?: MailMergeMainType | null
  /** justified East Asian lines compress punctuation: settings.xml w:characterSpacingControl */
  compressPunctuation?: boolean
  /** with compressPunctuation: the value written is compressPunctuationAndJapaneseKana */
  compressKana?: boolean
  /** Word's Strict kinsoku level: set/remove settings.xml w:strictFirstAndLastChars */
  strictFirstAndLastChars?: boolean
  /** Word's Custom kinsoku level: set settings.xml w:noLineBreaksBefore / After, null removes them */
  kinsokuCustom?: KinsokuCustom | null
  /** the drawing grid: every settings.xml grid element is set from it, a field left out is removed */
  drawingGrid?: DrawingGrid
  /** the document's equation defaults: settings.xml m:mathPr (only the fields that changed are written) */
  mathPr?: MathPrEdit
  /**
   * Inject the newly created header/footer references into EVERY body sectPr
   * that has none (not just the trailing one). Generated multi-section
   * documents (pdf2docx) need the same header on every section: sections
   * inherit forward from the previous section only, so a reference on the
   * trailing sectPr alone leaves all earlier sections blank.
   */
  hfAllSections?: boolean
  /**
   * Append numbering definitions to word/numbering.xml (when the part is missing, it is
   * created from the blank template, including rel/ContentType). newDefs = brand-new
   * abstractNum + w:num (new lists); restartNums = new w:num pointing at an existing
   * abstractNum + startOverride (restart numbering). Append-only: existing entries keep
   * their original bytes.
   */
  numbering?: {
    /** with levels, generates the abstractNum from custom levels (multilevel list / bullet library); otherwise uses the blank-template style */
    newDefs?: Array<{ numId: string; kind: 'bullet' | 'ordered'; levels?: CustomNumberingLevel[] }>
    restartNums?: Array<{
      numId: string
      abstractNumId: string
      startOverrides: Record<number, number>
    }>
    /** replace one w:lvl of an existing abstractNum (Adjust List Indents / define on an existing list) */
    levelEdits?: Array<{ abstractNumId: string; ilvl: number; level: CustomNumberingLevel }>
    /** new w:numPicBullet images referenced by levels' picBulletId */
    picBullets?: Array<{ id: number; base64: string; mime: NewImage['mime'] }>
    /**
     * Lists that follow a named list style: a w:num over a new abstractNum carrying only
     * w:numStyleLink. `define` also writes the style (type "numbering"), its abstractNum
     * (w:styleLink + levels) and the style's own w:num, when styles.xml has no such style.
     */
    styleNums?: Array<{
      numId: string
      styleId: string
      define?: { name: string; numId: string; levels: CustomNumberingLevel[]; custom?: boolean }
    }>
    /** list styles defined before any list follows them: style, abstractNum and the style's w:num; user-made unless `builtIn` */
    styleDefs?: Array<{
      styleId: string
      name: string
      numId: string
      levels: CustomNumberingLevel[]
      builtIn?: boolean
    }>
    /**
     * List styles deleted from the document: the w:style goes; the abstractNum that defined it
     * and the ones that followed it stay as ordinary definitions with the levels written out.
     */
    removedStyles?: string[]
  }
  /** create/modify styles: surgical upsert of word/styles.xml by styleId (replace when present, else append) */
  styleUpserts?: StyleUpsert[]
  defaultFonts?: DefaultFonts
  /**
   * Replace whole zip parts by path (e.g. patched chart parts from
   * patchChartPartXml). Only paths that already exist in the package are
   * rewritten; unknown paths are ignored.
   */
  partXml?: Record<string, string>
  /**
   * Replace whole zip parts with binary data (base64) — used to update
   * embedded xlsx workbooks alongside patched chart parts.
   * Only paths already present in the package are rewritten; unknown paths are
   * ignored.
   */
  partBinary?: Record<string, string>
  /**
   * Full desired comment list; word/comments.xml is regenerated from it
   * (plain-text bodies). undefined = keep the part byte-identical.
   */
  comments?: CommentInfo[]
  /** editing restriction; null removes w:documentProtection, undefined keeps */
  protection?: DocProtection | null
  /** password to modify / read-only recommended; null removes w:writeProtection, undefined keeps */
  writeProtection?: WriteProtection | null
  /**
   * settings.xml w:removePersonalInformation flag; undefined keeps the current value.
   * Whenever the flag is effective (set here or already in the document), the save
   * removes known author and organization metadata throughout the final package.
   */
  removePersonalInfo?: boolean
  /**
   * Full desired footnote / endnote lists; the part is regenerated from them
   * (separator entries preserved). undefined = keep byte-identical.
   */
  footnotes?: NoteInfo[]
  endnotes?: NoteInfo[]
  /**
   * Note placement and numbering for the whole document (w:footnotePr / w:endnotePr):
   * the fields given are set in settings.xml and in every section of the body.
   */
  noteProps?: { footnote?: NoteProps; endnote?: NoteProps }
  /**
   * The same, for settings.xml alone: the caller writes each section's own
   * properties through its section settings.
   */
  settingsNoteProps?: { footnote?: NoteProps; endnote?: NoteProps }
  /**
   * Watermark in every active section header: a string / text spec / picture spec
   * sets it, null removes it, undefined keeps each header's existing watermark.
   */
  watermark?: Watermark | null
  /**
   * Full desired ink-annotation list (freehand strokes), as floating anchored pictures.
   * Existing aidocs-ink runs are stripped and re-emitted from this list, so
   * passing [] removes all our ink. undefined = keep whatever is in the file.
   */
  inks?: NewInkImage[]
  /**
   * Drawings to save as one group each. A member's `block` indexes the body
   * blocks passed in; a group whose members cannot be merged is left as
   * separate drawings.
   */
  groups?: DrawingGroup[]
  /** blocks that stand for drawings of the paragraph before them: saved inside that paragraph */
  carried?: number[]
  /** the whole Customizations part (keyboard assignments), replacing or creating it */
  keyCustomizations?: string
  /** full bibliography source list; regenerates the b:Sources customXml part */
  sources?: SourceInfo[]
  /** the citation style picked for the sources part (its SelectedStyle); needs `sources` */
  sourcesStyle?: CitationStyleId
  /** theme font pair; patches (or creates) word/theme/theme1.xml */
  themeFonts?: ThemeFonts
  /** theme color scheme; patches (or creates) word/theme/theme1.xml */
  themeColors?: ThemeColors
  /** theme name and format scheme of a whole-theme pick */
  themeFormat?: ThemeFormat
  /**
   * Document properties to write into the docProps parts: a string sets a
   * property, null removes it, clear: "all" empties all three parts. undefined
   * keeps every property as it is.
   */
  properties?: PropertyChanges
  /**
   * Remove metadata-carrying package parts (customXml stores, web-extension
   * parts, explicit paths) in the final package pass, together with their
   * relationships, content-type entries and empty folders. Content controls
   * bound to a removed customXml store refuse the save by default; pass
   * dataBinding: 'strip' to unbind them and keep their text.
   */
  removeParts?: RemovePartsOptions
}

const HYPERLINK_REL_TYPE =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink'
const IMAGE_REL_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image'
const HF_REL_TYPE = {
  header: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/header',
  footer: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer',
} as const
export type { StyleUpsert } from './style-upsert'

const NUMBERING_REL_TYPE =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering'
const STYLES_REL_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles'
const COMMENTS_EXT_REL_TYPE =
  'http://schemas.microsoft.com/office/2011/relationships/commentsExtended'
const COMMENTS_REL_TYPE =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments'
const SETTINGS_REL_TYPE =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings'
import {
  CHARTEX_CONTENT_TYPE,
  CHARTEX_GRAPHIC_URI,
  CHARTEX_MC_NS,
  CHARTEX_REL_TYPE,
  CHART_COLOR_STYLE_CONTENT_TYPE,
  CHART_COLOR_STYLE_REL_TYPE,
  CHART_STYLE_CONTENT_TYPE,
  CHART_STYLE_REL_TYPE,
  buildChartColorStylePartXml,
  buildChartStylePartXml,
  buildChartexPartXml,
} from './chartex-build'

const CHART_REL_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart'
const CHART_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml'
const XLSX_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'

/** Swap one w:lvl inside the named abstractNum; a missing level is appended in ilvl order */
function replaceAbstractNumLevel(
  xml: string,
  abstractNumId: string,
  ilvl: number,
  level: CustomNumberingLevel,
): string {
  const absRe = new RegExp(
    `<w:abstractNum [^>]*w:abstractNumId="${abstractNumId.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}"[^>]*>[\\s\\S]*?</w:abstractNum>`,
  )
  const abs = absRe.exec(xml)
  if (!abs) return xml
  const lvlRe = new RegExp(
    `<w:lvl [^>]*w:ilvl="${ilvl}"[^>]*>[\\s\\S]*?</w:lvl>|<w:lvl [^>]*w:ilvl="${ilvl}"[^>]*/>`,
  )
  let body = abs[0]
  const existing = lvlRe.exec(body)?.[0]
  if (existing) body = body.replace(existing, () => mergeLevelXml(existing, level, ilvl))
  else {
    const lvlXml = customLevelXml(level, ilvl)
    const later = new RegExp(`<w:lvl [^>]*w:ilvl="(\\d)"`, 'g')
    let insertAt = body.lastIndexOf('</w:abstractNum>')
    for (const m of body.matchAll(later)) {
      if (parseInt(m[1], 10) > ilvl) {
        insertAt = m.index!
        break
      }
    }
    body = body.slice(0, insertAt) + lvlXml + body.slice(insertAt)
  }
  return xml.replace(abs[0], () => body)
}

/**
 * numbering.xml once a list style is deleted: its defining abstractNum drops
 * w:styleLink, and each abstractNum that only pointed at the style
 * (w:numStyleLink) takes a copy of the levels, so every w:num still resolves.
 */
export function unlinkListStyleXml(xml: string, styleId: string): string {
  const id = escapeXmlAttr(styleId).replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
  const styleLink = new RegExp(`<w:styleLink\\s+w:val=(["'])${id}\\1\\s*/>`)
  const numStyleLink = new RegExp(`<w:numStyleLink\\s+w:val=(["'])${id}\\1\\s*/>`)
  const abstracts = /<w:abstractNum\b[^>]*>[\s\S]*?<\/w:abstractNum>/g
  const defining = [...xml.matchAll(abstracts)].find((m) => styleLink.test(m[0]))?.[0]
  const levels = defining?.match(/<w:lvl\b[^>]*(?:\/>|>[\s\S]*?<\/w:lvl>)/g)?.join('') ?? ''
  return xml.replace(abstracts, (abs) => {
    if (styleLink.test(abs)) return abs.replace(styleLink, '')
    if (!numStyleLink.test(abs)) return abs
    const own = /<w:lvl\b/.test(abs)
    return (
      abs
        .replace(numStyleLink, '')
        // a function: level text and style names may hold `$&`, which a replacement string expands
        .replace('</w:abstractNum>', () => `${own ? '' : levels}</w:abstractNum>`)
    )
  })
}

const MEDIA_CONTENT_TYPE: Record<string, string> = {
  png: 'image/png',
  gif: 'image/gif',
  svg: 'image/svg+xml',
}

const IMAGE_EXT: Record<NewImage['mime'], string> = {
  'image/png': 'png',
  'image/jpeg': 'jpg',
  'image/gif': 'gif',
}

/**
 * Given the original docx bytes and a chart part path (e.g.
 * "word/charts/chart1.xml"), returns the zip-relative path of the embedded
 * workbook (e.g. "word/charts/embeddings/workbook1.xlsx") by reading the
 * chart's rels file, or null when no workbook relationship exists.
 */
export async function findChartWorkbookPath(
  docxBytes: Uint8Array,
  chartPath: string,
): Promise<string | null> {
  try {
    const zip = await loadDocxZip(docxBytes)
    // chart path: word/charts/chart1.xml → rels: word/charts/_rels/chart1.xml.rels
    const dir = chartPath.substring(0, chartPath.lastIndexOf('/'))
    const file = chartPath.substring(chartPath.lastIndexOf('/') + 1)
    const relsPath = `${dir}/_rels/${file}.rels`
    const relsFile = zip.file(relsPath)
    if (!relsFile) return null
    const relsXml = await relsFile.async('text')
    // find Relationship with Type ending in /package; attribute order is the
    // producer's choice, so Type and Target are read off the tag separately
    for (const tag of relsXml.match(RELATIONSHIP_TAG) ?? []) {
      const type = RELATIONSHIP_TYPE.exec(tag)?.[2]
      if (!type?.endsWith('/package')) continue
      const target = RELATIONSHIP_TARGET.exec(tag)?.[2]
      if (target) return resolveRelationshipTargetPath(chartPath, target)
    }
    return null
  } catch {
    return null
  }
}

/**
 * Read the raw base64 bytes of a zip part from a docx file.
 * Returns null if the part doesn't exist.
 */
export async function readDocxPartBase64(
  docxBytes: Uint8Array,
  path: string,
): Promise<string | null> {
  try {
    const zip = await loadDocxZip(docxBytes)
    const file = zip.file(path)
    if (!file) return null
    const bytes = await file.async('uint8array')
    let binary = ''
    for (let i = 0; i < bytes.length; i++) binary += String.fromCharCode(bytes[i])
    return btoa(binary)
  } catch {
    return null
  }
}

const CORE_PROPS_PATH = 'docProps/core.xml'

/**
 * docProps/core.xml: only a real save to disk updates dcterms:modified and cp:revision;
 * all other fields stay as-is. Missing tags are not injected (avoids touching the root
 * element namespaces); returns null = no change.
 */
function patchCoreProps(xml: string, savedAt?: string): string | null {
  const iso = (savedAt ?? new Date().toISOString()).replace(/\.\d{3}Z$/, 'Z')
  let out = xml.replace(/(<dcterms:modified[^>]*>)[^<]*(<\/dcterms:modified>)/, `$1${iso}$2`)
  out = out.replace(/(<cp:revision>)(\d+)(<\/cp:revision>)/, (_m, open, n, close) => {
    const next = parseInt(n, 10) + 1
    return Number.isFinite(next) ? `${open}${next}${close}` : `${open}${n}${close}`
  })
  return out === xml ? null : out
}

/** the paragraph style unstyled paragraphs resolve to (w:default), by id */
function defaultParagraphStyleId(styles: ReadonlyMap<string, StyleInfo>): string | undefined {
  for (const info of styles.values())
    if (info.type === 'paragraph' && info.isDefault) return info.styleId
  return undefined
}

/**
 * Word's built-in Header / Footer styles a saved header or footer paragraph
 * names while the document defines neither them nor a pending upsert of them.
 */
export function missingHfStyles(
  options: SaveOptions,
  styles: ReadonlyMap<string, StyleInfo>,
  pending: readonly StyleUpsert[] = [],
): Array<'header' | 'footer'> {
  const parts = [
    options.header,
    options.footer,
    options.headerFirst,
    options.footerFirst,
    options.headerEven,
    options.footerEven,
    ...(options.sectionHf ?? []).map((e) => e.hf),
  ]
  const named = new Set<string>()
  for (const hf of parts) for (const p of hf?.paras ?? []) if (p.styleId) named.add(p.styleId)
  const defined = (id: string) => styles.has(id) || pending.some((u) => u.styleId === id)
  return (['header', 'footer'] as const).filter((kind) => {
    const id = kind === 'header' ? 'Header' : 'Footer'
    return named.has(id) && !defined(id)
  })
}

/**
 * Heading levels the generated body uses that the document has no heading
 * style for. An explicit styleId (a custom heading style) and an outline-only
 * heading (written as w:outlineLvl) carry themselves.
 */
export function missingHeadingLevels(
  blocks: readonly SaveBlock[],
  headingStyleIds: ReadonlyMap<number, string>,
): number[] {
  const missing = new Set<number>()
  for (const fb of blocks) {
    if (fb.kind !== 'generated') continue
    const { block } = fb
    if (block.type !== 'heading' || block.outlineOnly || block.styleId) continue
    const level = Math.min(Math.max(block.level ?? 1, 1), 9)
    if (!headingStyleIds.has(level)) missing.add(level)
  }
  return [...missing].sort((a, b) => a - b)
}

/**
 * Paragraph-patch save.
 *
 * - Blocks marked 'original' are copied as the exact substring of the original
 *   word/document.xml (byte-for-byte after UTF-8 re-encode).
 * - Blocks marked 'generated' become fresh OOXML fragments referencing only
 *   styles that exist in the document — a heading level the document has no
 *   style for gets Word's built-in definition added to word/styles.xml.
 * - 'xml' blocks are self-contained fragments inserted verbatim; 'image' blocks
 *   additionally add media entries and relationships.
 * - Every other zip entry is copied without modification.
 * - If nothing changed at all, the original file bytes are returned untouched.
 */
export async function saveDocx(
  parsed: ParsedDocFull,
  finalBlocks: SaveBlock[],
  options: SaveOptions = {},
): Promise<Uint8Array> {
  const { documentXml, originalBytes, bodyContentStart, bodyContentEnd } = parsed.internal
  const { elements, opaqueRegions } = parsed.extras
  const scrubPersonalInfo = options.removePersonalInfo ?? parsed.removePersonalInfo ?? false
  const scrubDates = parsed.removeDateAndTime ?? false

  const visibleOriginalOrder = parsed.blocks.filter((b) => !b.hidden).map((b) => b.docxIndex)
  const isUnchanged =
    finalBlocks.length === visibleOriginalOrder.length &&
    finalBlocks.every(
      (fb, i) =>
        fb.kind === 'original' &&
        fb.docxIndex === visibleOriginalOrder[i] &&
        fb.revision === undefined,
    ) &&
    options.section === undefined &&
    options.trailingSectPr === undefined &&
    options.trailingSectPrChange === undefined &&
    options.zoteroDocumentData === undefined &&
    options.sectionStartType === undefined &&
    options.pgNumType === undefined &&
    options.pageColor === undefined &&
    options.header === undefined &&
    options.footer === undefined &&
    options.headerFirst === undefined &&
    options.footerFirst === undefined &&
    options.headerEven === undefined &&
    options.footerEven === undefined &&
    options.titlePg === undefined &&
    (options.sectionHf === undefined || options.sectionHf.length === 0) &&
    (options.sectionHfUnlink === undefined || options.sectionHfUnlink.length === 0) &&
    options.numbering === undefined &&
    (options.groups === undefined || options.groups.length === 0) &&
    (options.carried === undefined || options.carried.length === 0) &&
    options.defaultFonts === undefined &&
    (options.styleUpserts === undefined || options.styleUpserts.length === 0) &&
    options.evenAndOddHeaders === undefined &&
    options.mirrorMargins === undefined &&
    options.hideGrammaticalErrors === undefined &&
    options.trackRevisions === undefined &&
    options.trackMoves === undefined &&
    options.autoHyphenation === undefined &&
    options.hyphenation === undefined &&
    options.defaultTabStopTwips === undefined &&
    options.gutterAtTop === undefined &&
    options.mailMergeMainType === undefined &&
    options.compressPunctuation === undefined &&
    options.strictFirstAndLastChars === undefined &&
    options.kinsokuCustom === undefined &&
    options.drawingGrid === undefined &&
    options.mathPr === undefined &&
    options.comments === undefined &&
    options.protection === undefined &&
    options.writeProtection === undefined &&
    options.removePersonalInfo === undefined &&
    options.footnotes === undefined &&
    options.endnotes === undefined &&
    options.noteProps === undefined &&
    options.settingsNoteProps === undefined &&
    options.watermark === undefined &&
    options.inks === undefined &&
    options.sources === undefined &&
    options.keyCustomizations === undefined &&
    options.themeFonts === undefined &&
    options.themeColors === undefined &&
    options.themeFormat === undefined &&
    options.properties === undefined &&
    options.contentControls === undefined &&
    (options.partXml === undefined || Object.keys(options.partXml).length === 0) &&
    (options.partBinary === undefined || Object.keys(options.partBinary).length === 0)
  if (isUnchanged && !scrubPersonalInfo) {
    // remove_parts may be the only requested change: when nothing matches, the
    // package is already scrubbed and the original bytes are the right answer
    if (options.removeParts === undefined) {
      // the final save drops orphan move-range markers (cleanStoryMoveRanges);
      // a document that only carries them must not take the no-op shortcut, or
      // an accept / reject would report success yet save the junk back
      // (genoffice#2554: the markers ride in the body, so the body is the check)
      if (cleanMoveRangeMarkers(documentXml).removed === 0) return originalBytes
    } else {
      const plan = await planRemoveParts(originalBytes, options.removeParts)
      // an op-level check already refuses these; this is the engine invariant:
      // a save never applies a remove_parts set that names a structural part
      if (plan.refusedPaths.length > 0)
        throw new Error(removePartsRefusalMessageFor(plan.refusedPaths))
      if (plan.removedPaths.length === 0) return originalBytes
    }
  }

  const zip = await loadDocxZip(originalBytes)
  assertZipWithinLimits(zip)
  const docPath = (await resolveMainDocumentPath(zip)) ?? 'word/document.xml'

  const customPropertiesEntry = zip.file(CUSTOM_PROPERTIES_PATH)
  const shouldWriteZoteroData =
    options.zoteroDocumentData !== undefined &&
    (options.zoteroDocumentData !== '' || customPropertiesEntry !== null)
  const customPropertiesXml = shouldWriteZoteroData
    ? patchZoteroDocumentDataXml(
        customPropertiesEntry ? await customPropertiesEntry.async('string') : null,
        options.zoteroDocumentData!,
      )
    : null
  const customPropertiesIsNew = customPropertiesXml !== null && customPropertiesEntry === null
  const rootRelsPath = '_rels/.rels'
  let rootRelsXml: string | null = null
  if (customPropertiesIsNew) {
    const rootRelsEntry = zip.file(rootRelsPath)
    if (rootRelsEntry) {
      rootRelsXml = await rootRelsEntry.async('string')
      if (!rootRelsXml.includes(CUSTOM_PROPERTIES_REL_TYPE)) {
        const rId = `rId${maxRelId(rootRelsXml) + 1}`
        rootRelsXml = rootRelsXml.replace(
          '</Relationships>',
          `<Relationship Id="${rId}" Type="${CUSTOM_PROPERTIES_REL_TYPE}" Target="${CUSTOM_PROPERTIES_PATH}"/></Relationships>`,
        )
      }
    }
  }

  // Relationship allocation for newly created hyperlinks and images.
  const relsPath = docPath.replace(/([^/]+)$/, '_rels/$1.rels')
  const relsFile = zip.file(relsPath)
  // fall back to an empty part so newly allocated rIds are never dangling
  let relsXml = relsFile
    ? await relsFile.async('string')
    : '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'
  const newRels: Array<{ rId: string; type: string; target: string; external: boolean }> = []
  let nextRelNum = maxRelId(relsXml) + 1
  const allocateHyperlinkRel = (href: string): string => {
    const existing = newRels.find((r) => r.external && r.target === href)
    if (existing) return existing.rId
    const rId = `rId${nextRelNum++}`
    newRels.push({ rId, type: HYPERLINK_REL_TYPE, target: href, external: true })
    return rId
  }
  /** a picture's hyperlink: an address is an external target, `#name` a place in this document */
  const relatePictureHyperlink = (href: string): string => {
    if (!href.startsWith('#')) return allocateHyperlinkRel(href)
    const existing = newRels.find(
      (r) => !r.external && r.type === HYPERLINK_REL_TYPE && r.target === href,
    )
    if (existing) return existing.rId
    const rId = `rId${nextRelNum++}`
    newRels.push({ rId, type: HYPERLINK_REL_TYPE, target: href, external: false })
    return rId
  }

  // A heading the editor made in a document whose styles.xml has no heading
  // style for that level (converter output, lean generators) would otherwise
  // save as a bare paragraph and reopen as body text: the generator writes a
  // heading as its level's style reference, and the gallery/AI leave styleId
  // empty for a level the document does not define. Create Word's built-in
  // definition for each such level so the paragraph carries it.
  const headingStyleIds = new Map(parsed.headingStyleIds)
  // one defined in this session is the document's own, not a missing one
  for (const { styleId, remove } of options.styleUpserts ?? []) {
    const level = Number(/^Heading([1-9])$/.exec(styleId)?.[1])
    if (level && !remove && !headingStyleIds.has(level)) headingStyleIds.set(level, styleId)
  }
  const headingUpserts: StyleUpsert[] = []
  for (const level of missingHeadingLevels(finalBlocks, headingStyleIds)) {
    const up = builtInHeadingStyleUpsert(
      level,
      defaultParagraphStyleId(parsed.styles),
      !!(parsed.themeFonts ?? options.themeFonts),
    )
    headingUpserts.push(up)
    headingStyleIds.set(level, up.styleId)
  }
  // a new header/footer paragraph names Word's built-in Header / Footer style:
  // a document without it gets Word's definition, as Word adds it on first use
  const hfUpserts = missingHfStyles(options, parsed.styles, options.styleUpserts).map((kind) =>
    builtInHfStyleUpsert(kind, defaultParagraphStyleId(parsed.styles)),
  )
  const styleUpserts = [...(options.styleUpserts ?? []), ...headingUpserts, ...hfUpserts]

  // A rebuilt table or pasted numbering field can already own bookmark IDs
  // above the original document's. Reserve them before generating new bookmarks.
  const preRenderedXml = finalBlocks
    .flatMap((b) => {
      if (b.kind === 'xml') return b.xml
      if (b.kind === 'generated') return b.block.runs.flatMap((r) => r.mathTypeFieldXml ?? [])
      return []
    })
    .join('')
  const genCtx = {
    headingStyleIds,
    listParagraphStyleId: parsed.listParagraphStyleId,
    allocateHyperlinkRel,
    allocateBookmarkId: nextBookmarkIdAllocator(documentXml + preRenderedXml),
    allocateRevisionId: nextRevisionIdAllocator(
      [documentXml, ...(await storyPartsXml(zip))],
      options.revisionIdFloor,
    ),
  }

  const commentRefRPr = commentReferenceRPr(documentXml)

  const newMedia: Array<{ path: string; base64: string }> = []
  const usedExtensions = new Set<string>()
  // identical bytes embed ONE media part (repeated logos / per-page backgrounds)
  const mediaRelByContent = new Map<string, string>()
  const mediaPathByContent = new Map<string, string>()
  let imageSeq = nextImageSeq(zip)
  // docPr ids are minted from their own counter, so it has to start clear of
  // both the media sequence and the ids already in the document
  let docPrSeq = nextDocPrSeq(zip, documentXml)
  /** Land image bytes as a media part (no relationship); identical bytes share one part. */
  const landMedia = (image: {
    base64: string
    mime: NewImage['mime']
    sourcePart?: string
  }): string => {
    if (image.sourcePart) return image.sourcePart
    const contentKey = `${image.mime}:${image.base64}`
    let mediaPath = mediaPathByContent.get(contentKey)
    if (mediaPath === undefined) {
      const ext = IMAGE_EXT[image.mime]
      mediaPath = `word/media/aidocs${imageSeq++}.${ext}`
      newMedia.push({ path: mediaPath, base64: image.base64 })
      usedExtensions.add(ext)
      mediaPathByContent.set(contentKey, mediaPath)
    }
    return mediaPath
  }
  /** Land image bytes as a media part + document relationship; returns the rId.
   *  Identical bytes reuse ONE media part (repeated logos / per-page backgrounds). */
  const embedImageMedia = (image: {
    base64: string
    mime: NewImage['mime']
    sourcePart?: string
  }): string => {
    const contentKey = image.sourcePart
      ? `part:${image.sourcePart}`
      : `${image.mime}:${image.base64}`
    let rId = mediaRelByContent.get(contentKey)
    if (rId === undefined) {
      const mediaPath = landMedia(image)
      rId = `rId${nextRelNum++}`
      newRels.push({
        rId,
        type: IMAGE_REL_TYPE,
        target: mediaPath.replace(/^word\//, ''),
        external: false,
      })
      mediaRelByContent.set(contentKey, rId)
    }
    return rId
  }
  const linkImageFile = (target: string): string => {
    const rId = `rId${nextRelNum++}`
    newRels.push({ rId, type: IMAGE_REL_TYPE, target, external: true })
    return rId
  }
  const svgPathByContent = new Map<string, string>()
  const landSvg = (svgBase64: string): string => {
    let mediaPath = svgPathByContent.get(svgBase64)
    if (mediaPath === undefined) {
      mediaPath = `word/media/aidocs${imageSeq++}.svg`
      newMedia.push({ path: mediaPath, base64: svgBase64 })
      usedExtensions.add('svg')
      svgPathByContent.set(svgBase64, mediaPath)
    }
    return mediaPath
  }
  const svgRelByContent = new Map<string, string>()
  const embedSvg = (svgBase64: string): string => {
    let rId = svgRelByContent.get(svgBase64)
    if (rId === undefined) {
      const mediaPath = landSvg(svgBase64)
      rId = `rId${nextRelNum++}`
      newRels.push({
        rId,
        type: IMAGE_REL_TYPE,
        target: mediaPath.replace(/^word\//, ''),
        external: false,
      })
      svgRelByContent.set(svgBase64, rId)
    }
    return rId
  }
  const embedImage = (image: NewImage): string => {
    const rId = embedImageMedia(image)
    const svgRId = image.svgBase64 ? embedSvg(image.svgBase64) : undefined
    // dedup means imageSeq does not advance for repeated bytes — docPr ids need their own counter
    const docPrId = DOCPR_ID_BASE + ++docPrSeq
    const ps = image.paraSpacing
    const spacingAttrs: string[] = []
    if (ps?.beforeTwips && ps.beforeTwips > 0)
      spacingAttrs.push(`w:before="${Math.round(ps.beforeTwips)}"`)
    if (ps?.afterTwips !== undefined && ps.afterTwips >= 0)
      spacingAttrs.push(`w:after="${Math.round(ps.afterTwips)}"`)
    if (ps?.lineTwips && ps.lineRule)
      spacingAttrs.push(`w:line="${Math.round(ps.lineTwips)}"`, `w:lineRule="${ps.lineRule}"`)
    // schema order inside pPr: w:spacing before w:jc
    const spacing = spacingAttrs.length > 0 ? `<w:spacing ${spacingAttrs.join(' ')}/>` : ''
    const jc = image.align && image.align !== 'left' ? `<w:jc w:val="${image.align}"/>` : ''
    const pPr = spacing || jc ? `<w:pPr>${spacing}${jc}</w:pPr>` : ''
    const drawing = inlinePictureDrawingXml({ ...image, rId, svgRId, docPrId })
    const xml = `<w:p>${pPr}<w:r>${drawing}</w:r></w:p>`
    // posH/posV are the margin-relative align pair (Word position presets);
    // applyImageWrap itself prefers posOffset when both are set, mirroring the
    // original-image patch path (imagePatchOf)
    const marginAlign =
      image.posOffsetEmu === undefined && image.posH && image.posV
        ? { h: image.posH, v: image.posV }
        : undefined
    if (!image.wrap) return xml
    const anchored = applyImageWrap(xml, image.wrap, image.posOffsetEmu, marginAlign, image.zOrder)
    return image.wrapDistEmu ? setAnchorWrapDistances(anchored, image.wrapDistEmu) : anchored
  }
  /** Pictures the editor inserted into existing paragraphs (table cells) carry
   *  a placeholder token for r:embed and the docPr id; land their bytes and
   *  swap in the real ids. Two drawings never share a token, so the docPr id
   *  minted per token stays unique. */
  const resolveNewPictures = (xml: string): string => {
    const pictures = options.newPictures
    if (!pictures || !xml.includes(NEW_PICTURE_TOKEN_PREFIX)) return xml
    const docPrIdOf = (token: string): number => {
      let id = newPictureDocPrIds.get(token)
      if (id === undefined) {
        id = DOCPR_ID_BASE + ++docPrSeq
        newPictureDocPrIds.set(token, id)
      }
      return id
    }
    return xml
      .replace(
        new RegExp(`r:embed="(${NEW_PICTURE_TOKEN_PREFIX}[0-9]+)${NEW_PICTURE_SVG_SUFFIX}"`, 'g'),
        (whole, token: string) => {
          const svg = pictures[token]?.svgBase64
          return svg ? `r:embed="${embedSvg(svg)}"` : whole
        },
      )
      .replace(
        new RegExp(`(r:embed|id|name)="(Picture )?(${NEW_PICTURE_TOKEN_PREFIX}[0-9]+)"`, 'g'),
        (whole, attr: string, prefix: string | undefined, token: string) => {
          const picture = pictures[token]
          if (!picture) return whole
          if (attr === 'r:embed') return `r:embed="${embedImageMedia(picture)}"`
          return `${attr}="${prefix ?? ''}${docPrIdOf(token)}"`
        },
      )
  }
  const newPictureDocPrIds = new Map<string, number>()
  /** the pictures' runs collected into the first picture's holder paragraph */
  const embedImages = (images: NewImage[]): string => {
    const paras = images.map((image) =>
      image.hyperlink ? setPictureHyperlink(embedImage(image), image.hyperlink) : embedImage(image),
    )
    if (paras.length <= 1) return paras[0] ?? ''
    const runOf = (para: string) => para.slice(para.indexOf('<w:r>'), para.lastIndexOf('</w:p>'))
    const first = paras[0]
    return (
      first.slice(0, first.lastIndexOf('</w:p>')) + paras.slice(1).map(runOf).join('') + '</w:p>'
    )
  }

  // ---- new embedded charts: chart part + workbook + relationship + drawing paragraph ----
  const newChartParts: Array<{ path: string; xml: string; contentType: string }> = []
  const newChartWorkbooks: Array<{
    xlsxPath: string
    relsPath: string
    relsXml: string
    base64: string
  }> = []
  const embedChart = async (
    chart: NewChart,
    extentPx?: { w: number; h: number },
  ): Promise<string> => {
    // a chart of the 2014 extension is a part of its own kind, with its own names
    const ex = chart.layout
    const stem = ex ? 'chartEx' : 'chart'
    let n = 1
    while (
      zip.file(`word/charts/${stem}${n}.xml`) ||
      newChartParts.some((p) => p.path === `word/charts/${stem}${n}.xml`)
    ) {
      n++
    }
    const path = `word/charts/${stem}${n}.xml`
    const rId = `rId${nextRelNum++}`
    newRels.push({
      rId,
      type: ex ? CHARTEX_REL_TYPE : CHART_REL_TYPE,
      target: `charts/${stem}${n}.xml`,
      external: false,
    })

    // Build embedded workbook and create chart rels part
    // a scatter chart's x column is numbers: the chart part's c:xVal cache points at it
    const wbBase64 = await buildChartWorkbookXlsxBase64(
      chart.categories,
      chart.series,
      chart.kind === 'scatter' ? scatterXValues(chart.categories) : undefined,
    )
    const xlsxPath = `word/charts/embeddings/${ex ? 'workbookEx' : 'workbook'}${n}.xlsx`
    const wbRId = 'rId1'
    // Word refuses a chartEx part that has no chart style and colour style beside it
    const styleRels = ex
      ? `<Relationship Id="rId2" Type="${CHART_STYLE_REL_TYPE}" Target="styleEx${n}.xml"/>` +
        `<Relationship Id="rId3" Type="${CHART_COLOR_STYLE_REL_TYPE}" Target="colorsEx${n}.xml"/>`
      : ''
    const chartRelsXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      `<Relationship Id="${wbRId}" Type="${CHART_WORKBOOK_REL_TYPE}" Target="embeddings/${ex ? 'workbookEx' : 'workbook'}${n}.xlsx"/>` +
      styleRels +
      '</Relationships>'
    if (ex)
      newChartParts.push(
        {
          path: `word/charts/styleEx${n}.xml`,
          xml: buildChartStylePartXml(),
          contentType: CHART_STYLE_CONTENT_TYPE,
        },
        {
          path: `word/charts/colorsEx${n}.xml`,
          xml: buildChartColorStylePartXml(),
          contentType: CHART_COLOR_STYLE_CONTENT_TYPE,
        },
      )
    newChartParts.push(
      ex
        ? { path, xml: buildChartexPartXml(chart, ex, wbRId), contentType: CHARTEX_CONTENT_TYPE }
        : { path, xml: buildChartPartXml(chart, wbRId), contentType: CHART_CONTENT_TYPE },
    )
    newChartWorkbooks.push({
      xlsxPath,
      relsPath: `word/charts/_rels/${stem}${n}.xml.rels`,
      relsXml: chartRelsXml,
      base64: wbBase64,
    })

    const docPrId = DOCPR_ID_BASE + ++docPrSeq
    const cx = extentPx ? Math.max(1, Math.round(extentPx.w * 9525)) : 5486400
    const cy = extentPx ? Math.max(1, Math.round(extentPx.h * 9525)) : 3200400
    if (ex) {
      // only a reader that knows the extension takes the drawing; the namespaces are declared
      // here because the document's root may not carry them
      return (
        '<w:p><w:r><mc:AlternateContent ' +
        'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">' +
        `<mc:Choice xmlns:cx1="${CHARTEX_MC_NS}" Requires="cx1">` +
        '<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">' +
        `<wp:extent cx="${cx}" cy="${cy}"/>` +
        `<wp:docPr id="${docPrId}" name="Chart ${docPrId}"/>` +
        '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
        `<a:graphicData uri="${CHARTEX_GRAPHIC_URI}">` +
        `<cx:chart xmlns:cx="${CHARTEX_GRAPHIC_URI}" r:id="${rId}"/>` +
        '</a:graphicData></a:graphic></wp:inline></w:drawing>' +
        '</mc:Choice><mc:Fallback/></mc:AlternateContent></w:r></w:p>'
      )
    }
    return (
      '<w:p><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">' +
      `<wp:extent cx="${cx}" cy="${cy}"/>` +
      `<wp:docPr id="${docPrId}" name="Chart ${docPrId}"/>` +
      '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
      '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">' +
      `<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="${rId}"/>` +
      '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>'
    )
  }

  // ---- ink annotations: floating anchored pictures, re-emitted wholesale ----
  const inksByBlock = new Map<number, NewInkImage[]>()
  for (const ink of options.inks ?? []) {
    const list = inksByBlock.get(ink.blockIndex)
    if (list) list.push(ink)
    else inksByBlock.set(ink.blockIndex, [ink])
  }
  // Ink media get their own name prefix: every ink save strips + re-emits the
  // whole layer, so old word/media/aidocsink*.png parts (and their rels) are
  // dropped from the output instead of accumulating as orphans.
  let inkSeq = 1
  /** allocate media + relationship for one ink PNG, return its anchored run */
  const inkRunXml = (ink: NewInkImage): string => {
    const mediaPath = `word/media/${INK_MEDIA_PREFIX}${inkSeq++}.png`
    const rId = `rId${nextRelNum++}`
    newRels.push({
      rId,
      type: IMAGE_REL_TYPE,
      target: mediaPath.replace(/^word\//, ''),
      external: false,
    })
    newMedia.push({ path: mediaPath, base64: ink.base64 })
    usedExtensions.add('png')
    return anchoredInkRunXml(ink, rId, 9000 + inkSeq)
  }

  // ---- header / footer: overwrite the existing default part or create one ----
  const sectBlock = parsed.blocks.find((b) => b.hidden && b.originalXml?.includes('<w:sectPr'))
  const trailingSectPr = sectBlock?.originalXml ?? ''
  const relTargets = new Map<string, string>()
  if (relsXml) {
    for (const tag of relsXml.match(RELATIONSHIP_TAG) ?? []) {
      const id = RELATIONSHIP_ID.exec(tag)?.[2]
      const target = RELATIONSHIP_TARGET.exec(tag)?.[2]
      if (id && target) relTargets.set(id, target)
    }
  }
  const hfParts: Array<{ path: string; xml: string }> = []
  const hfRefTags: string[] = []
  const hfOverrides: string[] = []
  /** header-part rels rewritten for a picture watermark (path -> xml) */
  const hfRelsOut = new Map<string, string>()
  // the page box the watermark is fitted to must be the one this save writes
  const savedSectPr = options.section
    ? applySectionSettings(options.trailingSectPr ?? trailingSectPr, options.section)
    : (options.trailingSectPr ?? trailingSectPr)
  const sectAttr = (tag: RegExp, key: string): number | null => {
    const el = tag.exec(savedSectPr)?.[0]
    const v = el ? new RegExp(`\\sw:${key}="(-?\\d+)"`).exec(el)?.[1] : undefined
    return v ? parseInt(v, 10) : null
  }
  const pgW = sectAttr(/<w:pgSz\b[^>]*>/, 'w')
  const pgH = sectAttr(/<w:pgSz\b[^>]*>/, 'h')
  const marginBoxPt =
    pgW && pgH
      ? {
          widthPt:
            (pgW -
              (sectAttr(/<w:pgMar\b[^>]*>/, 'left') ?? 1440) -
              (sectAttr(/<w:pgMar\b[^>]*>/, 'right') ?? 1440)) /
            20,
          heightPt:
            (pgH -
              (sectAttr(/<w:pgMar\b[^>]*>/, 'top') ?? 1440) -
              (sectAttr(/<w:pgMar\b[^>]*>/, 'bottom') ?? 1440)) /
            20,
        }
      : null
  /**
   * The watermark paragraph XML for a header part: undefined = keep the part's
   * own watermark, '' = remove it, otherwise the regenerated sdt. A picture
   * watermark lands its media part and an image relationship in the part's
   * own rels; a superseded picture watermark's relationship is dropped.
   */
  const watermarkXmlFor = async (
    watermark: Watermark | null | undefined,
    partPath: string,
    originalXml: string | null,
  ): Promise<string | undefined> => {
    if (watermark === undefined) return undefined
    const relsPath = partPath.replace(/^word\/([^/]+)$/, 'word/_rels/$1.rels')
    const relsFile = zip.file(relsPath)
    let relsXml =
      (await relsFile?.async('string')) ??
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'
    let relsChanged = false
    const old = originalXml ? readPictureWatermark(originalXml) : null
    if (
      old &&
      (originalXml!.match(new RegExp(`r:id\\s*=\\s*(["'])${old.rId}\\1`, 'g')) ?? []).length === 1
    ) {
      const before = relsXml
      relsXml = relsXml.replace(relTagWithId(old.rId), '')
      relsChanged = relsXml !== before
    }
    let xml: string
    if (watermark === null) xml = ''
    else if (!isPictureWatermark(watermark)) xml = watermarkParagraphXml(watermark)
    else {
      const mediaPath = landMedia(watermark.image)
      const rId = nextFreeRelId(relsXml)
      relsXml = relsXml.replace(
        '</Relationships>',
        `<Relationship Id="${rId}" Type="${IMAGE_REL_TYPE}" Target="${mediaPath.replace(/^word\//, '')}"/></Relationships>`,
      )
      relsChanged = true
      xml = pictureWatermarkParagraphXml(watermark, rId, marginBoxPt)
    }
    if (relsChanged) hfRelsOut.set(relsPath, relsXml)
    return xml
  }
  /** pictures the editor inserted into a header/footer part: land the bytes, add
   *  the image relationship to the part's own rels and swap in the real ids */
  const resolveHfNewPictures = async (partPath: string, xml: string, hf: HeaderFooter) => {
    const pictures: NonNullable<HeaderFooter['newPictures']> = {
      ...hf.newPictures,
      ...hfPictureLinkBytes(hf),
    }
    const linked = resolvePictureLinkTokens(xml, () => '') !== xml
    if (!linked && !xml.includes(NEW_PICTURE_TOKEN_PREFIX) && !hasPictureHyperlinkToken(xml))
      return xml
    const relsPath = partPath.replace(/([^/]+)$/, '_rels/$1.rels')
    let relsXml =
      hfRelsOut.get(relsPath) ??
      (await zip.file(relsPath)?.async('string')) ??
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'
    relsXml = relsXml.replace(/<Relationships\b([^>]*)\/>/, '<Relationships$1></Relationships>')
    const rIds = new Map<string, string>()
    const docPrIds = new Map<string, number>()
    // a Target resolves against the part's folder, and media sits under word/
    const up = '../'.repeat(Math.max(0, partPath.split('/').length - 2))
    const relate = (key: string, mediaPath: string): string => {
      let rId = rIds.get(key)
      if (rId === undefined) {
        rId = nextFreeRelId(relsXml)
        relsXml = relsXml.replace(
          '</Relationships>',
          `<Relationship Id="${rId}" Type="${IMAGE_REL_TYPE}" Target="${up}${mediaPath.replace(/^word\//, '')}"/></Relationships>`,
        )
        rIds.set(key, rId)
      }
      return rId
    }
    // a picture linked to a file names it through a relationship of this part
    const withLinks = resolvePictureLinkTokens(xml, (target) => {
      const key = `link:${target}`
      let rId = rIds.get(key)
      if (rId === undefined) {
        rId = nextFreeRelId(relsXml)
        const rel = `<Relationship Id="${rId}" Type="${IMAGE_REL_TYPE}" Target="${escapeXmlAttr(target)}" TargetMode="External"/></Relationships>`
        relsXml = relsXml.replace('</Relationships>', () => rel)
        rIds.set(key, rId)
      }
      return rId
    })
    // a picture that leads somewhere names the place through a relationship of this part too
    const withClicks = resolvePictureHyperlinkTokens(withLinks, (href) => {
      const key = `hlink:${href}`
      let rId = rIds.get(key)
      if (rId === undefined) {
        rId = nextFreeRelId(relsXml)
        const mode = href.startsWith('#') ? '' : ' TargetMode="External"'
        const rel = `<Relationship Id="${rId}" Type="${HYPERLINK_REL_TYPE}" Target="${escapeXmlAttr(href)}"${mode}/></Relationships>`
        relsXml = relsXml.replace('</Relationships>', () => rel)
        rIds.set(key, rId)
      }
      return rId
    })
    const withSvg = withClicks.replace(
      new RegExp(`r:embed="(${NEW_PICTURE_TOKEN_PREFIX}[0-9]+)${NEW_PICTURE_SVG_SUFFIX}"`, 'g'),
      (whole, token: string) => {
        const svg = pictures[token]?.svgBase64
        return svg ? `r:embed="${relate(token + NEW_PICTURE_SVG_SUFFIX, landSvg(svg))}"` : whole
      },
    )
    const out = withSvg.replace(
      new RegExp(`(r:embed|id|name)="(Picture )?(${NEW_PICTURE_TOKEN_PREFIX}[0-9]+)"`, 'g'),
      (whole, attr: string, prefix: string | undefined, token: string) => {
        const picture = pictures[token]
        if (!picture) return whole
        if (attr === 'r:embed') return `r:embed="${relate(token, landMedia(picture))}"`
        let id = docPrIds.get(token)
        if (id === undefined) {
          id = DOCPR_ID_BASE + ++docPrSeq
          docPrIds.set(token, id)
        }
        return `${attr}="${prefix ?? ''}${id}"`
      },
    )
    if (rIds.size > 0) hfRelsOut.set(relsPath, relsXml)
    return out
  }
  /** an existing part after a strip edit: moved / resized floating pictures are
   *  patched into their drawings, and a picture-only edit keeps the text bytes */
  const editedHfPartXml = (
    kind: 'header' | 'footer',
    hf: HeaderFooter,
    originalXml: string | null,
    basis?: HfBasis,
  ): string => {
    const moved =
      originalXml && hf.pictureEdits
        ? patchHfPicturesXml(originalXml, hf.pictureEdits)
        : originalXml
    const linked = moved && hf.pictureLinks ? patchHfPictureLinksXml(moved, hf.pictureLinks) : moved
    const led =
      linked && hf.pictureHyperlinks
        ? patchHfPictureHyperlinksXml(linked, hf.pictureHyperlinks)
        : linked
    const base = led && hf.linkFieldEdits ? applyLinkFieldEdits(led, hf.linkFieldEdits) : led
    const aligned = base ? patchHfPictureAlignXml(base, hf.pictureAlign) : base
    if (aligned && (hf.pictureOnly || hf.keepContent)) return aligned
    if (aligned && hf.replaces) return replacedHfPartXml(kind, hf, aligned, options.pageCount)
    return headerFooterPartXml(kind, hf, undefined, aligned, options.pageCount, basis)
  }
  const planHeaderFooter = async (
    kind: 'header' | 'footer',
    hf: HeaderFooter | undefined,
    hfType: 'default' | 'first' | 'even' = 'default',
  ) => {
    if (hf === undefined) return
    const refs = hfReferenceTags(trailingSectPr, kind)
    // non-schema w:type="odd" and untyped references count as default (mirrors parse)
    const existing =
      refs.find((r) => hfReferenceType(r) === hfType) ??
      (hfType === 'default'
        ? (refs.find((r) => hfReferenceType(r) === 'odd') ??
          refs.find((r) => hfReferenceType(r) === undefined))
        : undefined)
    const rId = existing ? hfReferenceRId(existing) : undefined
    const target = rId ? relTargets.get(rId) : undefined
    if (target) {
      const path = resolveRelationshipTargetPath(docPath, target)
      if (!path) return
      const file = zip.file(path)
      const basis = hfSaveBasis(
        hf,
        file ? await file.async('string') : null,
        parsed.hfParts?.[rId!]?.paras,
      )
      const partXml = await resolveHfNewPictures(
        path,
        editedHfPartXml(kind, basis.hf, basis.originalXml, basis),
        hf,
      )
      hfParts.push({ path, xml: partXml })
    } else {
      let n = 1
      while (
        zip.file(`word/${kind}${n}.xml`) ||
        hfParts.some((p) => p.path === `word/${kind}${n}.xml`)
      )
        n++
      const filename = `${kind}${n}.xml`
      const partXml = await resolveHfNewPictures(
        `word/${filename}`,
        headerFooterPartXml(kind, hf, undefined, null, options.pageCount),
        hf,
      )
      const newRId = `rId${nextRelNum++}`
      newRels.push({ rId: newRId, type: HF_REL_TYPE[kind], target: filename, external: false })
      hfParts.push({ path: `word/${filename}`, xml: partXml })
      hfRefTags.push(`<w:${kind}Reference w:type="${hfType}" r:id="${newRId}"/>`)
      hfOverrides.push(
        `<Override PartName="/word/${filename}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}+xml"/>`,
      )
    }
  }
  // Header text edits keep each part's own watermark. Apply a pending watermark
  // separately, after all section references and text edits have landed.
  await planHeaderFooter('header', options.header)
  await planHeaderFooter('footer', options.footer)
  await planHeaderFooter('header', options.headerFirst, 'first')
  await planHeaderFooter('footer', options.footerFirst, 'first')
  await planHeaderFooter('header', options.headerEven, 'even')
  await planHeaderFooter('footer', options.footerEven, 'even')

  // ---- Per-section header/footer (non-last sections): with a reference, rewrite the
  // part; without one, create a part + inject the reference ----
  const sectionRefTags = new Map<number, string[]>()
  const unlinkSectionHf = (xml: string, docxIndex: number): string => {
    let out = xml
    for (const u of options.sectionHfUnlink ?? []) {
      if (u.lastBlockIndex !== docxIndex) continue
      out = removeHfReference(out, u.kind, u.variant ?? 'default')
    }
    return out
  }
  for (const edit of options.sectionHf ?? []) {
    const block = parsed.blocks.find((b) => b.docxIndex === edit.lastBlockIndex)
    const sectPr =
      block?.originalXml?.match(/<w:sectPr[^>]*\/>|<w:sectPr[\s\S]*?<\/w:sectPr>/)?.[0] ?? ''
    const refs = hfReferenceTags(sectPr, edit.kind)
    const variant = edit.variant ?? 'default'
    // non-schema w:type="odd" and untyped references count as default (mirrors parse)
    const existing =
      refs.find((r) => hfReferenceType(r) === variant) ??
      (variant === 'default'
        ? (refs.find((r) => hfReferenceType(r) === 'odd') ??
          refs.find((r) => hfReferenceType(r) === undefined))
        : undefined)
    const rId = existing ? hfReferenceRId(existing) : undefined
    const target = rId ? relTargets.get(rId) : undefined
    if (target) {
      const path = resolveRelationshipTargetPath(docPath, target)
      if (!path) continue
      const file = zip.file(path)
      const basis = hfSaveBasis(
        edit.hf,
        file ? await file.async('string') : null,
        parsed.hfParts?.[rId!]?.paras,
      )
      hfParts.push({
        path,
        xml: await resolveHfNewPictures(
          path,
          editedHfPartXml(edit.kind, basis.hf, basis.originalXml, basis),
          edit.hf,
        ),
      })
    } else {
      let n = 1
      while (
        zip.file(`word/${edit.kind}${n}.xml`) ||
        hfParts.some((p) => p.path === `word/${edit.kind}${n}.xml`)
      )
        n++
      const filename = `${edit.kind}${n}.xml`
      const partXml = await resolveHfNewPictures(
        `word/${filename}`,
        headerFooterPartXml(edit.kind, edit.hf, undefined, null, options.pageCount),
        edit.hf,
      )
      const newRId = `rId${nextRelNum++}`
      newRels.push({ rId: newRId, type: HF_REL_TYPE[edit.kind], target: filename, external: false })
      hfParts.push({ path: `word/${filename}`, xml: partXml })
      hfOverrides.push(
        `<Override PartName="/word/${filename}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${edit.kind}+xml"/>`,
      )
      const tags = sectionRefTags.get(edit.lastBlockIndex) ?? []
      tags.push(`<w:${edit.kind}Reference w:type="${variant}" r:id="${newRId}"/>`)
      sectionRefTags.set(edit.lastBlockIndex, tags)
    }
  }

  // ---- numbering: append numbering definitions (create the part from the blank
  // template when missing) ----
  const numberingPath = 'word/numbering.xml'
  const styleNums = options.numbering?.styleNums ?? []
  const styleDefs = options.numbering?.styleDefs ?? []
  const removedListStyles = options.numbering?.removedStyles ?? []
  const listStyleXmls: string[] = []
  let numberingXmlOut: string | null = null
  let numberingIsNew = false
  let numberingRelsOut: { path: string; xml: string; isNew: boolean } | null = null
  if (
    (options.numbering?.newDefs?.length ?? 0) > 0 ||
    (options.numbering?.restartNums?.length ?? 0) > 0 ||
    (options.numbering?.levelEdits?.length ?? 0) > 0 ||
    (options.numbering?.picBullets?.length ?? 0) > 0 ||
    styleNums.length > 0 ||
    styleDefs.length > 0
  ) {
    const file = zip.file(numberingPath)
    let xml = file ? await file.async('string') : null
    if (xml === null) {
      xml = BLANK_NUMBERING_XML
      numberingIsNew = true
      newRels.push({
        rId: `rId${nextRelNum++}`,
        type: NUMBERING_REL_TYPE,
        target: 'numbering.xml',
        external: false,
      })
    }
    // New abstractNum ids are assigned by the engine (the App only ever sees abstracts
    // referenced by a w:num)
    let maxAbs = -1
    for (const m of xml.matchAll(/<w:abstractNum [^>]*w:abstractNumId="(\d+)"/g)) {
      maxAbs = Math.max(maxAbs, parseInt(m[1], 10))
    }
    const absXmls: string[] = []
    const numXmls: string[] = []
    // the renderer names a not-yet-saved definition's abstractNum "pending-<numId>"
    const pendingAbs = new Map<string, string>()
    for (const def of options.numbering?.newDefs ?? []) {
      const absId = String(++maxAbs)
      pendingAbs.set(`pending-${def.numId}`, absId)
      absXmls.push(abstractNumXml(absId, def.kind, def.levels))
      numXmls.push(`<w:num w:numId="${def.numId}"><w:abstractNumId w:val="${absId}"/></w:num>`)
    }
    if (styleNums.length > 0 || styleDefs.length > 0) {
      const stylesXml = (await zip.file('word/styles.xml')?.async('string')) ?? ''
      const defined = new Set<string>()
      const defineStyle = (
        styleId: string,
        define: { name: string; numId: string; levels: CustomNumberingLevel[]; custom?: boolean },
      ) => {
        if (defined.has(styleId) || hasStyleXml(stylesXml, styleId)) return
        defined.add(styleId)
        const absId = String(++maxAbs)
        absXmls.push(listStyleAbstractNumXml(absId, { styleLink: styleId }, define.levels))
        numXmls.push(`<w:num w:numId="${define.numId}"><w:abstractNumId w:val="${absId}"/></w:num>`)
        listStyleXmls.push(listStyleXml(styleId, define))
      }
      for (const def of styleDefs) defineStyle(def.styleId, { ...def, custom: !def.builtIn })
      for (const link of styleNums) {
        const { styleId, define } = link
        if (define) defineStyle(styleId, define)
        const absId = String(++maxAbs)
        pendingAbs.set(`pending-${link.numId}`, absId)
        absXmls.push(listStyleAbstractNumXml(absId, { numStyleLink: styleId }))
        numXmls.push(`<w:num w:numId="${link.numId}"><w:abstractNumId w:val="${absId}"/></w:num>`)
      }
    }
    for (const r of options.numbering?.restartNums ?? []) {
      const absId = pendingAbs.get(r.abstractNumId) ?? r.abstractNumId
      if (absId.startsWith('pending-')) continue
      const overrides = Object.entries(r.startOverrides)
        .map(
          ([ilvl, v]) =>
            `<w:lvlOverride w:ilvl="${ilvl}"><w:startOverride w:val="${v}"/></w:lvlOverride>`,
        )
        .join('')
      numXmls.push(
        `<w:num w:numId="${r.numId}"><w:abstractNumId w:val="${absId}"/>${overrides}</w:num>`,
      )
    }
    for (const edit of options.numbering?.levelEdits ?? []) {
      if (edit.abstractNumId.startsWith('pending-')) continue
      xml = replaceAbstractNumLevel(xml, edit.abstractNumId, edit.ilvl, edit.level)
    }
    if ((options.numbering?.picBullets?.length ?? 0) > 0) {
      const relsPath = 'word/_rels/numbering.xml.rels'
      const relsFile = zip.file(relsPath)
      let relsXml = relsFile
        ? await relsFile.async('string')
        : '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'
      let relNum = 1
      for (const m of relsXml.matchAll(RELATIONSHIP_ID_NUMBER))
        relNum = Math.max(relNum, parseInt(m[2], 10) + 1)
      const picXmls: string[] = []
      for (const pic of options.numbering?.picBullets ?? []) {
        const mediaPath = landMedia(pic)
        const rId = `rId${relNum++}`
        relsXml = relsXml.replace(
          '</Relationships>',
          `<Relationship Id="${rId}" Type="${IMAGE_REL_TYPE}" Target="${escapeXmlAttr(mediaPath.replace(/^word\//, ''))}"/></Relationships>`,
        )
        picXmls.push(numPicBulletXml(pic.id, rId))
      }
      // Schema order: numPicBullet* precedes abstractNum*
      xml = /<w:abstractNum[\s>]/.test(xml)
        ? xml.replace(/<w:abstractNum[\s>]/, (m) => picXmls.join('') + m)
        : xml.replace('</w:numbering>', `${picXmls.join('')}</w:numbering>`)
      numberingRelsOut = { path: relsPath, xml: relsXml, isNew: !relsFile }
    }
    // Schema order: abstractNum* comes before num* — insert new abstracts before the first w:num
    if (absXmls.length > 0) {
      xml = /<w:num[\s>]/.test(xml)
        ? xml.replace(/<w:num[\s>]/, (m) => absXmls.join('') + m)
        : xml.replace('</w:numbering>', () => `${absXmls.join('')}</w:numbering>`)
    }
    xml = xml.replace('</w:numbering>', `${numXmls.join('')}</w:numbering>`)
    numberingXmlOut = xml
  }
  if (removedListStyles.length > 0) {
    let xml = numberingXmlOut ?? (await zip.file(numberingPath)?.async('string')) ?? null
    if (xml !== null) {
      for (const styleId of removedListStyles) xml = unlinkListStyleXml(xml, styleId)
      numberingXmlOut = xml
    }
  }

  // ---- styles: surgical upsert of word/styles.xml (create/modify styles) ----
  const stylesPath = 'word/styles.xml'
  let stylesXmlOut: string | null = null
  let stylesIsNew = false
  const removedStyleIds: string[] = []
  if (
    styleUpserts.length > 0 ||
    options.defaultFonts !== undefined ||
    listStyleXmls.length > 0 ||
    (removedListStyles.length > 0 && zip.file(stylesPath))
  ) {
    const file = zip.file(stylesPath)
    if (!file) {
      stylesIsNew = true
      newRels.push({
        rId: `rId${nextRelNum++}`,
        type: STYLES_REL_TYPE,
        target: 'styles.xml',
        external: false,
      })
    }
    let xml = file
      ? await file.async('string')
      : '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' + NEW_STYLES_XML
    for (const up of styleUpserts) {
      if (up.remove) removedStyleIds.push(...styleRemovalIds(xml, up.styleId))
      xml = upsertStyleXml(xml, up)
    }
    for (const styleId of removedListStyles) xml = upsertStyleXml(xml, { styleId, remove: true })
    if (listStyleXmls.length > 0)
      xml = xml.replace('</w:styles>', () => `${listStyleXmls.join('')}</w:styles>`)
    stylesXmlOut = options.defaultFonts ? mergeDefaultFontsXml(xml, options.defaultFonts) : xml
  }

  // ---- comments: regenerate word/comments.xml from the full desired list ----
  const commentsPath = 'word/comments.xml'
  const commentsExtPath = 'word/commentsExtended.xml'
  let commentsXml: string | null = null
  let commentsIsNew = false
  let commentsRelsXml: string | null = null
  let commentsRelsIsNew = false
  let commentsExtXml: string | null = null
  let commentsExtIsNew = false
  if (options.comments) {
    // Ensure every comment has a paraId (the commentsExtended link key; old comments
    // carry theirs in the original bytes)
    let paraSeq = 1
    const withParaIds = options.comments.map((c) =>
      c.paraId
        ? c
        : {
            ...c,
            paraId: (0x10000000 + paraSeq++ * 0x1111 + parseInt(c.id, 10))
              .toString(16)
              .toUpperCase()
              .padStart(8, '0'),
          },
    )
    // comment pictures: the bytes land as media parts and their relationships
    // live in the comments part's own rels file, not the document's (genoffice#2040)
    const commentsFile = zip.file(commentsPath)
    const imageRuns = new Map<string, string>()
    const imageComments = withParaIds.filter((c) => c.image)
    // a comment whose text AND picture bytes are both unchanged keeps its
    // original XML verbatim — resolve what the original carried so the loop
    // below can tell a kept picture from a new one
    const originalImageBytesOf = new Map<string, string | null>()
    const keptImageRuns = new Map<string, string>()
    const originalCommentsXml = commentsFile ? await commentsFile.async('string') : null
    if (originalCommentsXml) {
      const origRelsFile = zip.file('word/_rels/comments.xml.rels')
      const origRels = origRelsFile ? await origRelsFile.async('string') : null
      for (const m of originalCommentsXml.match(/<w:comment\s[^>]*>[\s\S]*?<\/w:comment>/g) ?? []) {
        const id = /w:id="([^"]+)"/.exec(m)?.[1]
        if (!id) continue
        const blipRel = /r:embed="([^"]+)"/.exec(m)?.[1]
        const rel =
          blipRel && origRels
            ? new RegExp(`<Relationship\\b[^>]*Id="${blipRel}"[^>]*/>`).exec(origRels)?.[0]
            : undefined
        const target = rel ? /Target="([^"]+)"/.exec(rel)?.[1] : undefined
        const mediaFile = target ? zip.file(`word/${target.replace(/^\/?(?:word\/)?/, '')}`) : null
        originalImageBytesOf.set(id, mediaFile ? await mediaFile.async('base64') : null)
        const drawing = /<w:drawing>[\s\S]*?<\/w:drawing>/.exec(m)?.[0]
        if (drawing) keptImageRuns.set(id, `<w:r>${drawing}</w:r>`)
      }
    }
    if (imageComments.length > 0) {
      const commentsRelsPath = 'word/_rels/comments.xml.rels'
      const relsFile = zip.file(commentsRelsPath)
      const relsXml: string | null = relsFile ? await relsFile.async('string') : null
      if (!relsXml) commentsRelsIsNew = true
      let relSeq = 0
      for (const m of (relsXml ?? '').matchAll(/Id="rId(\d+)"/g)) {
        relSeq = Math.max(relSeq, parseInt(m[1]!, 10))
      }
      const added: string[] = []
      for (const c of imageComments) {
        const image = c.image!
        if (originalImageBytesOf.get(c.id) === image.base64) continue
        const mediaPath = landMedia({ base64: image.base64, mime: image.mime })
        usedExtensions.add(IMAGE_EXT[image.mime])
        const rId = `rId${++relSeq}`
        added.push(
          `<Relationship Id="${rId}" Type="${IMAGE_REL_TYPE}" Target="${mediaPath.replace(/^word\//, '')}"/>`,
        )
        const drawing = inlinePictureDrawingXml({
          rId,
          docPrId: DOCPR_ID_BASE + ++docPrSeq,
          widthPx: image.widthPx,
          heightPx: image.heightPx,
        })
        imageRuns.set(c.id, `<w:r>${drawing}</w:r>`)
      }
      commentsRelsXml = (
        relsXml ??
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'
      ).replace('</Relationships>', `${added.join('')}</Relationships>`)
    }
    commentsXml = buildCommentsXml(
      withParaIds,
      commentsFile ? await commentsFile.async('string') : null,
      imageRuns,
      keptImageRuns,
    )
    if (!zip.file(commentsPath)) {
      commentsIsNew = true
      newRels.push({
        rId: `rId${nextRelNum++}`,
        type: COMMENTS_REL_TYPE,
        target: 'comments.xml',
        external: false,
      })
    }
    // Regenerate commentsExtended.xml in step when replies/resolved flags exist, or the
    // part already exists
    const needExt =
      zip.file(commentsExtPath) !== null ||
      withParaIds.some((c) => c.parentId !== undefined || c.done !== undefined)
    if (needExt) {
      commentsExtXml = buildCommentsExtendedXml(withParaIds)
      if (!zip.file(commentsExtPath)) {
        commentsExtIsNew = true
        newRels.push({
          rId: `rId${nextRelNum++}`,
          type: COMMENTS_EXT_REL_TYPE,
          target: 'commentsExtended.xml',
          external: false,
        })
      }
    }
  }

  // ---- footnotes / endnotes: regenerate the part from the full desired list ----
  const notesParts: Array<{ path: string; xml: string; isNew: boolean; kind: NoteKind }> = []
  const planNotes = async (kind: NoteKind, notes: NoteInfo[] | undefined) => {
    if (!notes) return
    const path = NOTE_PART_PATH[kind]
    const file = zip.file(path)
    const originalXml = file ? await file.async('string') : null
    const otherXml = notes.some((n) => n.origin && n.origin.kind !== kind)
      ? ((await zip
          .file(NOTE_PART_PATH[kind === 'footnote' ? 'endnote' : 'footnote'])
          ?.async('string')) ?? null)
      : null
    const stylesXml = otherXml ? ((await zip.file('word/styles.xml')?.async('string')) ?? '') : ''
    const styleIds = new Set([...stylesXml.matchAll(/w:styleId="([^"]+)"/g)].map((m) => m[1]))
    notesParts.push({
      path,
      xml: buildNotesXml(kind, notes, originalXml, { xml: otherXml, styleIds }),
      isNew: !file,
      kind,
    })
    if (!file) {
      newRels.push({
        rId: `rId${nextRelNum++}`,
        type: NOTE_REL_TYPE[kind],
        target: path.replace(/^word\//, ''),
        external: false,
      })
    }
  }
  await planNotes('footnote', options.footnotes)
  await planNotes('endnote', options.endnotes)

  // ---- bibliography sources: the b:Sources customXml part ----
  let sourcesPart: { path: string; propsPath: string; xml: string; isNew: boolean } | null = null
  if (options.sources) {
    const existing = await findSourcesPart(zip)
    const xml = buildSourcesXml(
      options.sources,
      existing ? await zip.file(existing)!.async('string') : null,
      options.sourcesStyle,
    )
    if (existing) {
      const n = /item(\d+)\.xml$/.exec(existing)?.[1] ?? '1'
      sourcesPart = { path: existing, propsPath: `customXml/itemProps${n}.xml`, xml, isNew: false }
    } else {
      let n = 1
      while (zip.file(`customXml/item${n}.xml`)) n++
      sourcesPart = {
        path: `customXml/item${n}.xml`,
        propsPath: `customXml/itemProps${n}.xml`,
        xml,
        isNew: true,
      }
      newRels.push({
        rId: `rId${nextRelNum++}`,
        type: CUSTOM_XML_REL_TYPE,
        target: `../customXml/item${n}.xml`,
        external: false,
      })
    }
  }

  // ---- theme fonts / colors: patch or create word/theme/theme1.xml ----
  let themePart: { xml: string; isNew: boolean } | null = null
  if (options.themeFonts || options.themeColors || options.themeFormat) {
    const themeFile = zip.file(THEME_PART_PATH)
    themePart = {
      xml: editedThemeXml(await themeFile?.async('string'), {
        fonts: options.themeFonts,
        colors: options.themeColors,
        format: options.themeFormat,
      }),
      isNew: !themeFile,
    }
    if (!themeFile) {
      newRels.push({
        rId: `rId${nextRelNum++}`,
        type: THEME_REL_TYPE,
        target: 'theme/theme1.xml',
        external: false,
      })
    }
  }

  let keysPart: { path: string; xml: string; isNew: boolean } | null = null
  if (options.keyCustomizations !== undefined) {
    const existing = await keyCustomizationsPath(zip)
    keysPart = {
      path: existing ?? KEY_CUSTOMIZATIONS_PART_PATH,
      xml: options.keyCustomizations,
      isNew: !existing,
    }
    if (!existing) {
      newRels.push({
        rId: `rId${nextRelNum++}`,
        type: KEY_CUSTOMIZATIONS_REL_TYPE,
        target: 'customizations.xml',
        external: false,
      })
    }
  }

  const retainedIndexes = new Set<number>()
  for (const block of finalBlocks) {
    if (block.kind === 'original') retainedIndexes.add(block.docxIndex)
    else if (
      (block.kind === 'xml' || block.kind === 'generated') &&
      block.docxIndex !== undefined
    ) {
      retainedIndexes.add(block.docxIndex)
    }
  }
  for (const block of parsed.blocks) {
    if (block.hidden && block.docxIndex !== null) retainedIndexes.add(block.docxIndex)
  }
  // an sdt shell is re-emitted from its raw openXml/closeXml bytes, so opaque
  // markup inside the shell (a comment in w:sdtPr) is already carried along
  const sdtShellByIndex = new Map<number, SdtShell>()
  for (const block of parsed.blocks) {
    if (block.sdtShell && block.docxIndex !== null)
      sdtShellByIndex.set(block.docxIndex, block.sdtShell)
  }
  const insideSdtShell = (index: number, region: { start: number; end: number }): boolean => {
    const shell = sdtShellByIndex.get(index)
    const element = elements[index]
    if (!shell || !element) return false
    return (
      region.end <= element.start + shell.openXml.length ||
      region.start >= element.end - shell.closeXml.length
    )
  }
  const opaqueBefore = new Map<number, string[]>()
  const opaqueAfter = new Map<number, string[]>()
  const nestedOpaque = new Map<number, string[]>()
  const detachedOpaque: string[] = []
  for (const region of opaqueRegions) {
    if (region.start < bodyContentStart || region.end > bodyContentEnd) continue
    const containingIndex = elements.findIndex(
      (element) => region.start >= element.start && region.end <= element.end,
    )
    const xml = documentXml.slice(region.start, region.end)
    if (containingIndex !== -1) {
      if (insideSdtShell(containingIndex, region)) continue
      if (retainedIndexes.has(containingIndex)) {
        const regions = nestedOpaque.get(containingIndex) ?? []
        regions.push(xml)
        nestedOpaque.set(containingIndex, regions)
      } else {
        detachedOpaque.push(xml)
      }
      continue
    }
    let afterIndex = -1
    let beforeIndex = -1
    for (let index = 0; index < elements.length; index++) {
      if (elements[index].end <= region.start) afterIndex = index
      if (elements[index].start >= region.end) {
        beforeIndex = index
        break
      }
    }
    if (afterIndex !== -1 && retainedIndexes.has(afterIndex)) {
      const regions = opaqueAfter.get(afterIndex) ?? []
      regions.push(xml)
      opaqueAfter.set(afterIndex, regions)
    } else if (beforeIndex !== -1 && retainedIndexes.has(beforeIndex)) {
      const regions = opaqueBefore.get(beforeIndex) ?? []
      regions.push(xml)
      opaqueBefore.set(beforeIndex, regions)
    } else {
      detachedOpaque.push(xml)
    }
  }

  // Block-level content controls: a new control wraps the blocks of one range,
  // an unwrap drops the wrapper of every control carrying that tag. Both work
  // on the emitted bytes, so the blocks inside stay individually editable.
  // Nested controls unwrap level by level (matching an inner tag keeps the
  // outer shell; matching the outermost keeps inner controls as the blocks'
  // own shells) and a tag that appears more than once is unwrapped everywhere.
  const unwrapTags = new Set((options.contentControls?.unwrap ?? []).map((u) => u.tag))
  // A split control keeps its open bytes on one block and its close bytes on
  // another, so strip by the owning block + offset: the closing bytes of
  // nested controls are identical strings and content matching would remove
  // the wrong level.
  interface UnwrapSlice {
    offset: number
    length: number
    xml: string
  }
  const unwrapSlicesByIndex = new Map<number, UnwrapSlice[]>()
  // fragments saved without a docxIndex (self-contained editor xml) are
  // stripped by content: prefix first, then suffix, like the shell contract
  const unwrapShellBytes: string[] = []
  const addUnwrapSlice = (
    docxIndex: number | undefined,
    offset: number | undefined,
    xml: string,
  ): void => {
    if (!xml) return
    if (!unwrapShellBytes.includes(xml)) unwrapShellBytes.push(xml)
    if (docxIndex === undefined || offset === undefined) return
    const slices = unwrapSlicesByIndex.get(docxIndex) ?? []
    if (slices.some((slice) => slice.offset === offset && slice.length === xml.length)) return
    slices.push({ offset, length: xml.length, xml })
    unwrapSlicesByIndex.set(docxIndex, slices)
  }
  for (const block of parsed.blocks) {
    const chain = block.sdtShells ?? (block.sdtShell ? [block.sdtShell] : [])
    for (const shell of chain) {
      if (!unwrapTags.has(shell.tag)) continue
      addUnwrapSlice(shell.openBlock, shell.openOffset, shell.openXml)
      addUnwrapSlice(shell.closeBlock, shell.closeOffset, shell.closeXml)
    }
  }
  const stripUnwrappedBytes = (xml: string): string => {
    for (const bytes of unwrapShellBytes) {
      if (xml.startsWith(bytes)) xml = xml.slice(bytes.length)
      else if (xml.endsWith(bytes)) xml = xml.slice(0, xml.length - bytes.length)
    }
    return xml
  }
  // an edited block saves as its original xml (shell bytes included), so the
  // shell is stripped from whichever block kind carries it
  const stripUnwrappedShell = (xml: string, docxIndex: number | undefined): string => {
    // a fragment without a docxIndex carries its own shell bytes: strip by
    // content. A known block only owns the slices recorded for it (a block
    // outside the unwrapped control must stay byte-identical).
    if (docxIndex === undefined) return stripUnwrappedBytes(xml)
    const slices = unwrapSlicesByIndex.get(docxIndex)
    if (!slices || slices.length === 0) return xml
    for (const slice of [...slices].sort((a, b) => b.offset - a.offset)) {
      if (xml.slice(slice.offset, slice.offset + slice.length) === slice.xml) {
        xml = xml.slice(0, slice.offset) + xml.slice(slice.offset + slice.length)
        continue
      }
      // the emitted xml no longer matches the original slice (edited block):
      // fall back to the first exact occurrence
      const at = xml.indexOf(slice.xml)
      if (at !== -1) xml = xml.slice(0, at) + xml.slice(at + slice.xml.length)
    }
    return xml
  }
  let nextControlId = nextContentControlId(documentXml)
  const controlWraps = (options.contentControls?.wrap ?? []).map((w) => {
    const shell = buildContentControlXml({
      ...w.spec,
      id: w.spec.id ?? String(nextControlId++),
    })
    const indexes = new Set(w.docxIndexes)
    // the first and the last emitted block of the range carry the wrapper
    let first = -1
    let last = -1
    for (let i = 0; i < finalBlocks.length; i++) {
      const docxIndex = saveBlockDocxIndex(finalBlocks[i]!)
      if (docxIndex === undefined || !indexes.has(docxIndex)) continue
      if (first === -1) first = i
      last = i
    }
    return { indexes, shell, first, last }
  })

  // A rebuilt paragraph keeps its editing-permission markers. When one original
  // paragraph became several blocks (a split), starts go to the first of them
  // and ends to the last, so every marker id stays unique.
  const permSpan = new Map<number, { first: number; last: number }>()
  if (documentXml.includes('<w:perm')) {
    finalBlocks.forEach((fb, i) => {
      if (fb.kind !== 'generated' || fb.docxIndex === undefined) return
      const span = permSpan.get(fb.docxIndex)
      if (span) span.last = i
      else permSpan.set(fb.docxIndex, { first: i, last: i })
    })
  }

  const parts: string[] = [...detachedOpaque]
  /** where each final block landed in `parts` (lost permission markers are re-homed by it) */
  const placed: Array<{ part: number; docxIndex: number | undefined }> = []
  for (let i = 0; i < finalBlocks.length; i++) {
    const fb = finalBlocks[i]
    let xml: string
    let fbDocxIndex: number | undefined
    if (fb.kind === 'original') {
      const el = elements[fb.docxIndex]
      if (!el) throw new Error(`invalid docxIndex ${fb.docxIndex}`)
      xml = documentXml.slice(el.start, el.end)
      fbDocxIndex = fb.docxIndex
      if (unwrapSlicesByIndex.size > 0) xml = stripUnwrappedShell(xml, fb.docxIndex)
    } else if (fb.kind === 'generated') {
      if (fb.docxIndex !== undefined) fbDocxIndex = fb.docxIndex
      xml = restoreCommentReferenceStyles(generateParagraphXml(fb.block, genCtx), commentRefRPr)
      const span = fb.docxIndex !== undefined ? permSpan.get(fb.docxIndex) : undefined
      const sourceEl = span ? elements[fb.docxIndex!] : undefined
      if (span && sourceEl?.name === 'w:p') {
        xml = restoreParagraphPermMarkers(documentXml.slice(sourceEl.start, sourceEl.end), xml, {
          starts: span.first === i,
          ends: span.last === i,
        })
      }
      // If the original paragraph was inside a w:sdt shell, re-wrap it. The
      // chain is flattened here to the outermost shell (nested regenerated
      // paragraphs inside several controls are not re-wrapped; an untouched
      // block keeps its chain byte-identically through the original path).
      const shell = fb.block.sdtShell
      if (shell && !unwrapTags.has(shell.tag)) {
        xml = shell.openXml + xml + shell.closeXml
      }
    } else if (fb.kind === 'xml') {
      xml = unwrapSlicesByIndex.size > 0 ? stripUnwrappedShell(fb.xml, fb.docxIndex) : fb.xml
      fbDocxIndex = fb.docxIndex
      if (fb.replaceImage) {
        const { svgBase64, ...bitmap } = fb.replaceImage
        xml = retargetImageBlip(
          xml,
          embedImageMedia(bitmap),
          svgBase64 ? embedSvg(svgBase64) : undefined,
        )
      }
      if (fb.imageLink !== undefined)
        xml = withPictureLink(xml, fb.imageLink === null ? null : linkImageFile(fb.imageLink))
    } else if (fb.kind === 'chart') {
      xml = await embedChart(fb.chart, fb.extentPx)
    } else if (fb.kind === 'images') {
      xml = embedImages(fb.images)
    } else {
      xml = embedImage(fb.image)
      if (fb.image.linkTarget) xml = withPictureLink(xml, linkImageFile(fb.image.linkTarget))
      if (fb.image.hyperlink) xml = setPictureHyperlink(xml, fb.image.hyperlink)
    }
    xml = resolvePictureLinkTokens(resolveNewPictures(xml), linkImageFile)
    xml = resolvePictureHyperlinkTokens(xml, relatePictureHyperlink)
    // Inject newly created per-section header/footer references into the section's sectPr
    // (the reference must be the first sectPr child)
    const refTags = fbDocxIndex !== undefined ? sectionRefTags.get(fbDocxIndex) : undefined
    if (refTags && refTags.length > 0) {
      xml = injectIntoSectPr(xml, refTags.join(''))
    }
    if (fbDocxIndex !== undefined) xml = unlinkSectionHf(xml, fbDocxIndex)
    // The ink list is authoritative: old aidocs-ink runs go away, the desired
    // set is re-injected at its (possibly new) anchor paragraphs.
    if (options.inks !== undefined) xml = stripInkRuns(xml)
    // check anchor viability BEFORE allocating media, so a non-paragraph
    // anchor doesn't leave orphan relationship/media entries behind
    const blockInks = inksByBlock.get(i)
    if (blockInks && /^<w:p[\s/>]/.test(xml)) {
      const injected = injectInkRunsIntoParagraph(xml, blockInks.map(inkRunXml).join(''))
      if (injected !== null) xml = injected
    }
    if (fb.revision && !new RegExp(`^<w:${fb.revision.kind}(?:\\s|>)`).test(xml)) {
      const revision = fb.revision
      const attrs = revisionAttributes(revision)
      // Word's shape for a whole text paragraph is the run marks plus the
      // record on the paragraph mark (w:pPr/w:rPr) — a w:ins wrapper around
      // w:p is the shape for tables, and neither Word nor LibreOffice
      // resolves it as a tracked change on a paragraph.
      // a control that opens or closes on this block stays around the record
      const { head, body, tail } = splitContentControlHalves(xml)
      // Word does not open a file with live text (w:t) inside a deletion, nor one with
      // deleted text in a text box
      const held =
        revision.kind === 'del'
          ? body.replace(
              /<w:txbxContent[\s>][\s\S]*?<\/w:txbxContent>|<(\/?)w:(t|instrText)(?=[\s>/])/g,
              (whole, slash: string, name?: string) =>
                name ? `<${slash}w:${name === 't' ? 'delText' : 'delInstrText'}` : whole,
            )
          : body
      const mark = (part: string): string =>
        wrapRuns(part, `<w:${revision.kind}${attrs}>`, `</w:${revision.kind}>`)
      // Word keeps the empty line of a paragraph with one deletion around it. It goes with
      // its mark and each run struck, where what is deleted already stays as it is
      const struck =
        revision.kind === 'del' && isLoneParagraph(body)
          ? held
              .split(/(<w:del\b[^>]*>[\s\S]*?<\/w:del>)/)
              .map((part, i) => (i % 2 ? part : mark(part)))
              .join('')
          : ''
      const deleted = struck && markParagraphRevision(struck, 'del', attrs)
      if (wholeParagraphDeletion(deleted)) {
        xml = head + deleted + tail
      } else if (/^<w:p[\s/>]/.test(body) && new RegExp(`<w:${revision.kind}[\\s>]`).test(body)) {
        xml = head + markParagraphRevision(body, revision.kind, attrs) + tail
      } else if (revision.kind === 'ins' && isLoneParagraph(body) && /<w:r[\s>]/.test(body)) {
        // Word stops responding on a table of contents under one insertion around its paragraphs
        xml = head + markParagraphRevision(mark(body), 'ins', attrs) + tail
      } else {
        xml = `${head}<w:${revision.kind}${attrs}>${held}</w:${revision.kind}>${tail}`
      }
    }
    if (fbDocxIndex !== undefined && fb.kind !== 'original') {
      const nested = (nestedOpaque.get(fbDocxIndex) ?? []).join('')
      if (nested) xml = insertBeforeClosingTag(xml, nested)
    }
    if (fbDocxIndex !== undefined) {
      const leadingOpaque = (opaqueBefore.get(fbDocxIndex) ?? []).join('')
      const trailingOpaque = (opaqueAfter.get(fbDocxIndex) ?? []).join('')
      if (leadingOpaque || trailingOpaque) xml = leadingOpaque + xml + trailingOpaque
    }
    // a new block-level content control opens before the first block of its
    // range and closes after the last one
    for (const wrap of controlWraps) {
      if (wrap.first === i) xml = wrap.shell.openXml + xml
      if (wrap.last === i) xml = xml + wrap.shell.closeXml
    }
    placed.push({ part: parts.length, docxIndex: fbDocxIndex })
    parts.push(xml)
  }
  // before regrouping: `placed` indexes `parts` as built above
  if (documentXml.includes('<w:perm')) rehomeLostPermMarkers(parts, placed, elements, documentXml)
  if (documentXml.includes('<w:sdt'))
    restoreLostInlineControls(parts, placed, elements, documentXml)
  if (options.groups?.length || options.carried?.length) {
    const lead = detachedOpaque.length
    const at = <T extends { block: number }>(item: T): T => ({ ...item, block: item.block + lead })
    const regrouped = regroupDrawings(
      parts,
      (options.groups ?? []).map((group) => ({ members: group.members.map(at) })),
      (options.carried ?? []).map((block) => block + lead),
      Math.max(maxDrawingId(documentXml), maxDrawingId(parts.join(''))) + 1,
    )
    parts.splice(0, parts.length, ...regrouped)
  }
  const withSectionEdits = (sectPr: string, docxIndex: number): string => {
    let xml = options.trailingSectPr || sectPr
    if (options.trailingSectPrChange)
      xml = resolvePropChangeXml(xml, 'w:sectPrChange', options.trailingSectPrChange)
    if (options.section) xml = applySectionSettings(xml, options.section)
    if (options.sectionStartType) xml = applySectionStartType(xml, options.sectionStartType)
    if (options.pgNumType)
      xml = applyPageNumType(
        xml,
        options.pgNumType.fmt,
        options.pgNumType.start,
        options.pgNumType.chapter,
      )
    if (options.titlePg !== undefined) xml = applyTitlePg(xml, options.titlePg)
    // headerReference/footerReference must be the first sectPr children
    if (hfRefTags.length > 0) xml = injectIntoSectPr(xml, hfRefTags.join(''))
    return unlinkSectionHf(xml, docxIndex)
  }
  // Trailing hidden elements (w:sectPr) always keep their original bytes and position,
  // unless the editor changed the page setup.
  let closed = false
  for (const block of parsed.blocks) {
    if (block.hidden && block.docxIndex !== null) {
      const el = elements[block.docxIndex]
      let xml = documentXml.slice(el.start, el.end)
      if (xml.includes('<w:sectPr')) {
        closed = true
        xml = withSectionEdits(xml, block.docxIndex)
      }
      const index = block.docxIndex
      if (index !== null) {
        const leadingOpaque = (opaqueBefore.get(index) ?? []).join('')
        const trailingOpaque = (opaqueAfter.get(index) ?? []).join('')
        if (leadingOpaque || trailingOpaque) xml = leadingOpaque + xml + trailingOpaque
      }
      parts.push(xml)
    }
  }
  // a body with no w:sectPr has nowhere to keep the last section's page setup: it gets one
  const lastSectionEdited =
    options.trailingSectPr ||
    options.section ||
    options.sectionStartType ||
    options.pgNumType ||
    options.titlePg ||
    hfRefTags.length > 0
  if (!closed && lastSectionEdited) parts.push(withSectionEdits(defaultSectPrXml(), -1))

  let newDocumentXml =
    documentXml.slice(0, bodyContentStart) +
    balanceFieldChars(parts.join('')) +
    documentXml.slice(bodyContentEnd)

  // every ref-less body sectPr picks up the new header/footer references
  // (the trailing sectPr already received them above and is skipped by the
  // lookahead; sections that carry their own references keep them)
  if (options.hfAllSections && hfRefTags.length > 0) {
    newDocumentXml = newDocumentXml.replace(
      /(<w:sectPr(?:\s[^>]*)?>)(?!<w:headerReference|<w:footerReference)/g,
      `$1${hfRefTags.join('')}`,
    )
  }

  if (options.watermark !== undefined) {
    // Missing references inherit the previous section's same variant, including
    // first/even headers while that variant is disabled in an intermediate section.
    const inherited = new Map<string, string>()
    const touched = new Set<string>()
    const sections = [
      ...newDocumentXml.matchAll(/<w:sectPr\b[^>]*\/>|<w:sectPr\b[^>]*>[\s\S]*?<\/w:sectPr>/g),
    ]
    const replacements: string[] = []
    const even = options.evenAndOddHeaders ?? parsed.evenAndOddHeaders ?? false
    for (const match of sections) {
      let sectionXml = match[0]
      for (const ref of hfReferenceTags(sectionXml, 'header')) {
        const type = hfReferenceType(ref)
        const id = hfReferenceRId(ref)
        if (id) inherited.set(type === 'odd' || type === undefined ? 'default' : type, id)
      }
      const titleTag = /<w:titlePg\b[^>]*\/?\s*>/.exec(sectionXml)?.[0]
      const first = titleTag && !/\bw:val\s*=\s*["'](?:0|false|off)["']/.test(titleTag)
      const variants = ['default', ...(first ? ['first'] : []), ...(even ? ['even'] : [])]
      for (const variant of variants) {
        const id = inherited.get(variant)
        const target = id
          ? (relTargets.get(id) ?? newRels.find((r) => r.rId === id)?.target)
          : undefined
        let path = target ? resolveRelationshipTargetPath(docPath, target) : null
        if (!path) {
          // Removing a watermark must not materialize otherwise blank headers.
          if (options.watermark === null || id) continue
          let n = 1
          while (
            zip.file(`word/header${n}.xml`) ||
            hfParts.some((p) => p.path === `word/header${n}.xml`)
          )
            n++
          const filename = `header${n}.xml`
          path = `word/${filename}`
          const rId = `rId${nextRelNum++}`
          newRels.push({ rId, type: HF_REL_TYPE.header, target: filename, external: false })
          hfOverrides.push(
            `<Override PartName="/${path}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>`,
          )
          sectionXml = injectIntoSectPr(
            sectionXml,
            `<w:headerReference w:type="${variant}" r:id="${rId}"/>`,
          )
          inherited.set(variant, rId)
        }
        if (touched.has(path)) continue
        touched.add(path)
        // Apply after header text edits, so a batch can edit both without losing
        // either change. Shared/inherited parts are rewritten exactly once.
        const pending = hfParts.find((p) => p.path === path)
        const originalXml = pending?.xml ?? (await zip.file(path)?.async('string')) ?? null
        const wmXml = await watermarkXmlFor(options.watermark, path, originalXml)
        const xml = originalXml
          ? patchWatermarkInPart(originalXml, wmXml!)
          : headerFooterPartXml('header', { text: '' }, wmXml)
        if (xml === null) continue
        if (pending) pending.xml = xml
        else hfParts.push({ path, xml })
      }
      replacements.push(sectionXml)
    }
    let sectionIndex = 0
    newDocumentXml = newDocumentXml.replace(
      /<w:sectPr\b[^>]*\/>|<w:sectPr\b[^>]*>[\s\S]*?<\/w:sectPr>/g,
      () => replacements[sectionIndex++]!,
    )
  }

  if (options.comments !== undefined) {
    newDocumentXml = removeDeletedCommentMarkers(
      newDocumentXml,
      new Set(options.comments.map((comment) => comment.id)),
    )
  }

  // editor-generated formulas need the math namespace on the document root;
  // docx produced by non-Word generators may not declare it
  // text effects set in the editor are Word 2010 markup: the root has to declare it
  if (newDocumentXml.includes('<w14:') && !/<w:document[^>]*xmlns:w14=/.test(newDocumentXml)) {
    newDocumentXml = newDocumentXml.replace(
      /<w:document /,
      '<w:document xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" ',
    )
  }
  if (newDocumentXml.includes('<m:') && !/<w:document[^>]*xmlns:m=/.test(newDocumentXml)) {
    newDocumentXml = newDocumentXml.replace(
      /<w:document /,
      '<w:document xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" ',
    )
  }

  // The same for the "withheld from the model" marker. An undeclared prefix is
  // not a warning, it is a parse error: Word and LibreOffice both offer to
  // repair the file and drop the run that carried it, which loses the reader's
  // mark and hands the span back to the model on the next open.
  //
  // `mc:Ignorable` is the mechanism OOXML provides for exactly this — an
  // element in a namespace the consumer does not know is skipped rather than
  // treated as a schema violation, so the label rides along without the
  // border's run failing a strict validator.
  //
  // A root that already declares `xmlns:mc` (every Word-saved file does) must
  // not get a second one: a duplicate attribute is the same parse error this
  // block exists to prevent. Its existing Ignorable list is extended instead.
  if (
    newDocumentXml.includes(`<${REDACT_EL}`) &&
    !new RegExp(`<w:document[^>]*xmlns:${REDACT_PREFIX}=`).test(newDocumentXml)
  ) {
    const root = /<w:document\b[^>]*>/.exec(newDocumentXml)?.[0]
    if (root) {
      let next = root
      if (!/xmlns:mc=/.test(next)) {
        next = next.replace(
          '<w:document',
          '<w:document xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"',
        )
      }
      next = next.replace('<w:document', `<w:document xmlns:${REDACT_PREFIX}="${REDACT_NS}"`)
      const ignorable = /mc:Ignorable="([^"]*)"/.exec(next)
      if (ignorable) {
        if (!new RegExp(`\\b${REDACT_PREFIX}\\b`).test(ignorable[1] ?? '')) {
          const existing = (ignorable[1] ?? '').trim()
          next = next.replace(
            /mc:Ignorable="[^"]*"/,
            `mc:Ignorable="${existing ? `${existing} ${REDACT_PREFIX}` : REDACT_PREFIX}"`,
          )
        }
      } else {
        next = next.replace('<w:document', `<w:document mc:Ignorable="${REDACT_PREFIX}"`)
      }
      // a Word re-save drops every element whose namespace it does not process
      // unless the root asks for it to be preserved verbatim — and a root that
      // already preserves other elements needs ours added to that list, the
      // same way the Ignorable list above is extended
      const preserve = /mc:PreserveElements="([^"]*)"/.exec(next)
      if (preserve) {
        if (!new RegExp(`\\b${REDACT_EL}\\b`).test(preserve[1] ?? '')) {
          const existing = (preserve[1] ?? '').trim()
          next = next.replace(
            /mc:PreserveElements="[^"]*"/,
            `mc:PreserveElements="${existing ? `${existing} ${REDACT_EL}` : REDACT_EL}"`,
          )
        }
      } else {
        next = next.replace('<w:document', `<w:document mc:PreserveElements="${REDACT_EL}"`)
      }
      newDocumentXml = newDocumentXml.replace(root, next)
    }
  }

  if (
    newDocumentXml.includes(' w16du:dateUtc=') &&
    !/<w:document[^>]*xmlns:w16du=/.test(newDocumentXml)
  ) {
    newDocumentXml = newDocumentXml.replace(
      /<w:document /,
      '<w:document xmlns:w16du="http://schemas.microsoft.com/office/word/2023/wordml/word16du" ',
    )
  }

  if (options.pageColor !== undefined) {
    newDocumentXml = applyPageColor(newDocumentXml, options.pageColor)
  }
  if (options.noteProps) newDocumentXml = applySectionNoteProps(newDocumentXml, options.noteProps)
  newDocumentXml = fillRevisionIds(newDocumentXml, genCtx.allocateRevisionId)
  newDocumentXml = pairRangeBookmarks(newDocumentXml)
  // Word 2010 and older do not know the element: they skip it only when told they may
  if (newDocumentXml.includes('<w15:footnoteColumns'))
    newDocumentXml = ignorePrefix(newDocumentXml, 'w15')
  newDocumentXml = bindUnboundPrefixes(newDocumentXml)

  const settingsPath = 'word/settings.xml'
  let settingsXml: string | null = null
  let settingsIsNew = false
  if (
    options.pageColor ||
    options.protection !== undefined ||
    options.writeProtection !== undefined ||
    options.removePersonalInfo !== undefined ||
    options.evenAndOddHeaders !== undefined ||
    options.mirrorMargins !== undefined ||
    options.hideGrammaticalErrors !== undefined ||
    options.trackRevisions !== undefined ||
    options.trackMoves !== undefined ||
    options.autoHyphenation !== undefined ||
    options.hyphenation !== undefined ||
    options.defaultTabStopTwips !== undefined ||
    options.gutterAtTop !== undefined ||
    options.mailMergeMainType !== undefined ||
    options.compressPunctuation !== undefined ||
    options.strictFirstAndLastChars !== undefined ||
    options.kinsokuCustom !== undefined ||
    options.drawingGrid !== undefined ||
    options.mathPr !== undefined ||
    options.noteProps !== undefined ||
    options.settingsNoteProps !== undefined
  ) {
    const file = zip.file(settingsPath)
    let xml: string
    let touched = false
    if (file) {
      xml = await file.async('string')
    } else {
      xml =
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
        '<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"></w:settings>'
      settingsIsNew = true
      touched = true
      newRels.push({
        rId: `rId${nextRelNum++}`,
        type: SETTINGS_REL_TYPE,
        target: 'settings.xml',
        external: false,
      })
    }
    // Word only renders w:background when settings.xml opts in.
    if (options.pageColor && !xml.includes('<w:displayBackgroundShape')) {
      xml = insertSettingsChild(xml, 'displayBackgroundShape', '<w:displayBackgroundShape/>')
      touched = true
    }
    // Each apply* places its element at its CT_Settings position, so the order
    // these run in does not matter: the part comes out in schema sequence
    // whatever combination of options the save carried.
    if (options.protection !== undefined) {
      xml = applyProtection(xml, options.protection)
      touched = true
    }
    if (options.removePersonalInfo !== undefined) {
      xml = applyRemovePersonalInfo(xml, options.removePersonalInfo)
      touched = true
    }
    if (options.writeProtection !== undefined) {
      xml = applyWriteProtection(xml, options.writeProtection)
      touched = true
    }
    if (options.evenAndOddHeaders !== undefined) {
      xml = applyEvenAndOddHeaders(xml, options.evenAndOddHeaders)
      touched = true
    }
    if (options.mirrorMargins !== undefined) {
      xml = applySettingsFlag(xml, 'w:mirrorMargins', options.mirrorMargins)
      touched = true
    }
    if (options.hideGrammaticalErrors !== undefined) {
      xml = applySettingsFlag(xml, 'w:hideGrammaticalErrors', options.hideGrammaticalErrors)
      touched = true
    }
    if (options.trackRevisions !== undefined) {
      xml = applySettingsFlag(xml, 'w:trackRevisions', options.trackRevisions)
      touched = true
    }
    if (options.trackMoves !== undefined) {
      xml = applySettingsFlag(xml, 'w:doNotTrackMoves', !options.trackMoves)
      touched = true
    }
    if (options.autoHyphenation !== undefined) {
      xml = applySettingsFlag(xml, 'w:autoHyphenation', options.autoHyphenation)
      touched = true
    }
    if (options.hyphenation) {
      const { caps, consecutiveLimit, zoneTwips } = options.hyphenation
      if (caps !== undefined) xml = applySettingsFlag(xml, 'w:doNotHyphenateCaps', !caps)
      if (consecutiveLimit !== undefined) {
        const limit = Math.max(0, Math.round(consecutiveLimit))
        xml = applySettingsVal(xml, 'consecutiveHyphenLimit', limit > 0 ? limit : null)
      }
      if (zoneTwips !== undefined) {
        xml = applySettingsVal(xml, 'hyphenationZone', Math.max(0, Math.round(zoneTwips)))
      }
      touched = true
    }
    if (options.gutterAtTop !== undefined) {
      xml = applySettingsFlag(xml, 'w:gutterAtTop', options.gutterAtTop)
      touched = true
    }
    if (options.mailMergeMainType !== undefined) {
      xml = applyMailMergeMainType(xml, options.mailMergeMainType)
      touched = true
    }
    if (options.defaultTabStopTwips !== undefined) {
      const stop = Math.max(0, Math.round(options.defaultTabStopTwips))
      xml = insertSettingsChild(
        xml.replace(/<w:defaultTabStop(?=[\s/>])[^>]*>(?:<\/w:defaultTabStop>)?/, ''),
        'defaultTabStop',
        `<w:defaultTabStop w:val="${stop}"/>`,
      )
      touched = true
    }
    if (options.strictFirstAndLastChars !== undefined) {
      xml = applySettingsFlag(xml, 'w:strictFirstAndLastChars', options.strictFirstAndLastChars)
      touched = true
    }
    if (options.kinsokuCustom !== undefined) {
      const custom = options.kinsokuCustom
      for (const [name, chars] of [
        ['noLineBreaksAfter', custom?.after],
        ['noLineBreaksBefore', custom?.before],
      ] as const) {
        xml = xml.replace(new RegExp(`<w:${name}(?=[\\s/>])[^>]*>(?:<\\/w:${name}>)?`), '')
        if (custom)
          xml = insertSettingsChild(
            xml,
            name,
            `<w:${name} w:lang="${escapeXmlAttr(custom.lang)}" w:val="${escapeXmlAttr(chars ?? '')}"/>`,
          )
      }
      touched = true
    }
    if (options.drawingGrid !== undefined) {
      const grid = options.drawingGrid
      for (const [name, val] of [
        ['drawingGridHorizontalSpacing', grid.horizontalSpacing],
        ['drawingGridVerticalSpacing', grid.verticalSpacing],
        ['displayHorizontalDrawingGridEvery', grid.displayHorizontalEvery],
        ['displayVerticalDrawingGridEvery', grid.displayVerticalEvery],
        ['drawingGridHorizontalOrigin', grid.horizontalOrigin],
        ['drawingGridVerticalOrigin', grid.verticalOrigin],
      ] as const)
        xml = applySettingsVal(xml, name, val === undefined ? null : Math.round(val))
      xml = applySettingsFlag(xml, 'w:doNotUseMarginsForDrawingGridOrigin', grid.ownOrigin === true)
      touched = true
    }
    if (options.compressPunctuation !== undefined) {
      const val = !options.compressPunctuation
        ? 'doNotCompress'
        : options.compressKana
          ? 'compressPunctuationAndJapaneseKana'
          : 'compressPunctuation'
      xml = insertSettingsChild(
        xml.replace(
          /<w:characterSpacingControl(?=[\s/>])[^>]*>(?:<\/w:characterSpacingControl>)?/,
          '',
        ),
        'characterSpacingControl',
        `<w:characterSpacingControl w:val="${val}"/>`,
      )
      touched = true
    }
    for (const [tag, own] of [
      ['footnotePr', { ...options.noteProps?.footnote, ...options.settingsNoteProps?.footnote }],
      ['endnotePr', { ...options.noteProps?.endnote, ...options.settingsNoteProps?.endnote }],
    ] as const) {
      // a kind the save sets nothing for must not gain an empty element
      if (Object.keys(own).length === 0) continue
      xml = applySettingsNoteProps(xml, `w:${tag}`, own, (x, child) =>
        insertSettingsChild(x, tag, child),
      )
      touched = true
    }
    if (options.mathPr !== undefined) {
      const next = saveMathPr(xml, options.mathPr, insertSettingsChild)
      if (next !== xml) {
        xml = next
        touched = true
      }
    }
    if (touched) settingsXml = xml
  }

  let relsChanged = false
  if (newRels.length > 0 && relsXml) {
    const inserts = newRels
      .map(
        (r) =>
          `<Relationship Id="${escapeXmlAttr(r.rId)}" Type="${r.type}" Target="${escapeXmlAttr(r.target)}"${r.external ? ' TargetMode="External"' : ''}/>`,
      )
      .join('')
    relsXml = relsXml.replace('</Relationships>', () => `${inserts}</Relationships>`)
    relsChanged = true
  }

  const contentTypesPath = '[Content_Types].xml'
  let contentTypesXml: string | null = null
  const hasNewParts =
    usedExtensions.size > 0 ||
    hfOverrides.length > 0 ||
    newChartParts.length > 0 ||
    newChartWorkbooks.length > 0 ||
    settingsIsNew ||
    commentsIsNew ||
    commentsExtIsNew ||
    numberingIsNew ||
    stylesIsNew ||
    notesParts.some((p) => p.isNew) ||
    sourcesPart?.isNew ||
    themePart?.isNew ||
    keysPart?.isNew ||
    customPropertiesIsNew
  if (hasNewParts) {
    const file = zip.file(contentTypesPath)
    if (file) {
      contentTypesXml = await file.async('string')
      const addOverride = (partName: string, contentType: string) => {
        if (!contentTypesXml!.includes(`PartName="${partName}"`)) {
          contentTypesXml = contentTypesXml!.replace(
            '</Types>',
            `<Override PartName="${partName}" ContentType="${contentType}"/></Types>`,
          )
        }
      }
      for (const ext of usedExtensions) {
        if (!new RegExp(`Extension="${ext}"`).test(contentTypesXml)) {
          const mime = MEDIA_CONTENT_TYPE[ext] ?? 'image/jpeg'
          contentTypesXml = contentTypesXml.replace(
            '</Types>',
            `<Default Extension="${ext}" ContentType="${mime}"/></Types>`,
          )
        }
      }
      for (const override of hfOverrides) {
        const partName = /PartName="([^"]+)"/.exec(override)?.[1] ?? ''
        if (!contentTypesXml.includes(`PartName="${partName}"`)) {
          contentTypesXml = contentTypesXml.replace('</Types>', `${override}</Types>`)
        }
      }
      if (commentsIsNew) {
        addOverride(
          '/word/comments.xml',
          'application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml',
        )
      }
      if (commentsExtIsNew) {
        addOverride(
          '/word/commentsExtended.xml',
          'application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml',
        )
      }
      if (settingsIsNew) {
        addOverride(
          '/word/settings.xml',
          'application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml',
        )
      }
      if (numberingIsNew) {
        addOverride(
          '/word/numbering.xml',
          'application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml',
        )
      }
      if (stylesIsNew) {
        addOverride(
          '/word/styles.xml',
          'application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml',
        )
      }
      for (const part of newChartParts) addOverride(`/${part.path}`, part.contentType)
      for (const wb of newChartWorkbooks) addOverride(`/${wb.xlsxPath}`, XLSX_CONTENT_TYPE)
      for (const part of notesParts) {
        if (part.isNew) addOverride(`/${part.path}`, NOTE_CONTENT_TYPE[part.kind])
      }
      if (sourcesPart?.isNew) {
        addOverride(
          `/${sourcesPart.propsPath}`,
          'application/vnd.openxmlformats-officedocument.customXmlProperties+xml',
        )
      }
      if (themePart?.isNew) addOverride(`/${THEME_PART_PATH}`, THEME_CONTENT_TYPE)
      if (keysPart?.isNew) addOverride(`/${keysPart.path}`, KEY_CUSTOMIZATIONS_CONTENT_TYPE)
      if (customPropertiesIsNew) {
        addOverride(`/${CUSTOM_PROPERTIES_PATH}`, CUSTOM_PROPERTIES_CONTENT_TYPE)
      }
    }
  }

  const coreEntry = zip.file(CORE_PROPS_PATH)
  const coreXmlOut = coreEntry
    ? patchCoreProps(await coreEntry.async('string'), options.savedAt)
    : null

  // a part made here starts from a short root of its own, and content that came
  // from the body relies on what the body's root declares
  const bodyNamespaces = rootNamespaces(documentXml)
  const bind = (xml: string) => bindUnboundPrefixes(xml, bodyNamespaces)
  for (const part of hfParts) part.xml = bind(part.xml)
  for (const part of notesParts) part.xml = bind(part.xml)
  if (commentsXml !== null) commentsXml = bind(commentsXml)
  if (numberingXmlOut !== null) numberingXmlOut = bind(numberingXmlOut)
  if (stylesXmlOut !== null) stylesXmlOut = bind(stylesXmlOut)

  const out = new JSZip()
  for (const [name, entry] of Object.entries(zip.files)) {
    // source folder entries are not copied over: Word does not write them and
    // they carry no content (genoffice#2554). JSZip still auto-creates folder
    // entries for every nested out.file() below — those are stripped right
    // before the generate at the end.
    if (entry.dir) continue
    const hfPart = hfParts.find((p) => p.path === name)
    if (name === docPath) {
      out.file(name, newDocumentXml, { date: entry.date })
    } else if (hfPart) {
      out.file(name, hfPart.xml, { date: entry.date })
    } else if (hfRelsOut.has(name)) {
      out.file(name, hfRelsOut.get(name)!, { date: entry.date })
    } else if (name === relsPath && relsChanged && relsXml) {
      out.file(name, relsXml, { date: entry.date })
    } else if (name === contentTypesPath && contentTypesXml !== null) {
      out.file(name, contentTypesXml, { date: entry.date })
    } else if (name === rootRelsPath && rootRelsXml !== null) {
      out.file(name, rootRelsXml, { date: entry.date })
    } else if (name === settingsPath && settingsXml !== null) {
      out.file(name, settingsXml, { date: entry.date })
    } else if (name === commentsPath && commentsXml !== null) {
      out.file(name, commentsXml, { date: entry.date })
    } else if (name === commentsExtPath && commentsExtXml !== null) {
      out.file(name, commentsExtXml, { date: entry.date })
    } else if (name === 'word/_rels/comments.xml.rels' && commentsRelsXml !== null) {
      out.file(name, commentsRelsXml, { date: entry.date })
    } else if (name === numberingPath && numberingXmlOut !== null) {
      out.file(name, numberingXmlOut, { date: entry.date })
    } else if (numberingRelsOut && name === numberingRelsOut.path) {
      out.file(name, numberingRelsOut.xml, { date: entry.date })
    } else if (name === stylesPath && stylesXmlOut !== null) {
      out.file(name, stylesXmlOut, { date: entry.date })
    } else if (notesParts.some((p) => p.path === name)) {
      out.file(name, notesParts.find((p) => p.path === name)!.xml, { date: entry.date })
    } else if (sourcesPart && name === sourcesPart.path) {
      out.file(name, sourcesPart.xml, { date: entry.date })
    } else if (themePart && name === THEME_PART_PATH) {
      out.file(name, themePart.xml, { date: entry.date })
    } else if (keysPart && name === keysPart.path) {
      out.file(name, keysPart.xml, { date: entry.date })
    } else if (name === CUSTOM_PROPERTIES_PATH && customPropertiesXml !== null) {
      out.file(name, customPropertiesXml, { date: entry.date })
    } else if (name === CORE_PROPS_PATH && coreXmlOut !== null) {
      out.file(name, coreXmlOut, { date: entry.date })
    } else if (options.partXml && options.partXml[name] !== undefined) {
      out.file(name, bind(options.partXml[name]), { date: entry.date })
    } else if (options.partBinary && options.partBinary[name] !== undefined) {
      out.file(name, options.partBinary[name], { base64: true, date: entry.date })
    } else {
      out.file(name, await entry.async('uint8array'), { date: entry.date })
    }
  }
  for (const media of newMedia) {
    out.file(media.path, media.base64, { base64: true })
  }
  for (const part of hfParts) {
    if (!zip.file(part.path)) out.file(part.path, part.xml)
  }
  for (const [path, xml] of hfRelsOut) {
    if (!zip.file(path)) out.file(path, xml)
  }
  if (relsChanged && relsXml && !zip.file(relsPath)) {
    out.file(relsPath, relsXml)
  }
  if (commentsIsNew && commentsXml !== null) {
    out.file(commentsPath, commentsXml)
  }
  if (commentsExtIsNew && commentsExtXml !== null) {
    out.file(commentsExtPath, commentsExtXml)
  }
  if (commentsRelsIsNew && commentsRelsXml !== null) {
    out.file('word/_rels/comments.xml.rels', commentsRelsXml)
  }
  if (numberingIsNew && numberingXmlOut !== null) {
    out.file(numberingPath, numberingXmlOut)
  }
  if (numberingRelsOut?.isNew) {
    out.file(numberingRelsOut.path, numberingRelsOut.xml)
  }
  if (stylesXmlOut !== null && stylesIsNew) {
    out.file(stylesPath, stylesXmlOut)
  }
  if (settingsIsNew && settingsXml !== null) {
    out.file(settingsPath, settingsXml)
  }
  for (const part of newChartParts) {
    out.file(part.path, part.xml)
  }
  for (const wb of newChartWorkbooks) {
    if (!zip.file(wb.relsPath)) {
      out.file(wb.relsPath, wb.relsXml)
    }
    out.file(wb.xlsxPath, wb.base64, { base64: true })
  }
  for (const part of notesParts) {
    if (part.isNew) out.file(part.path, part.xml)
  }
  if (sourcesPart?.isNew) {
    out.file(sourcesPart.path, sourcesPart.xml)
    out.file(sourcesPart.propsPath, buildSourcesItemPropsXml())
    const relsName = sourcesPart.path.replace(/^customXml\//, '').replace(/\.xml$/, '')
    out.file(
      `customXml/_rels/${relsName}.xml.rels`,
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXmlProps" Target="${sourcesPart.propsPath.replace(/^customXml\//, '')}"/>` +
        '</Relationships>',
    )
  }
  if (themePart?.isNew) {
    out.file(THEME_PART_PATH, themePart.xml)
  }
  if (keysPart?.isNew) out.file(keysPart.path, keysPart.xml)
  if (customPropertiesIsNew && customPropertiesXml !== null) {
    out.file(CUSTOM_PROPERTIES_PATH, customPropertiesXml)
  }
  // The resource sweep prunes only what this save broke: a relationship the
  // source document already did not reference is a pre-existing orphan, and
  // Word keeps those (so do the byte-identity round trips).
  const sourceDocumentFile = zip.file(docPath)
  await cleanupDocxOwnedResources(
    out,
    docPath,
    sourceDocumentFile
      ? referencedRelationshipIds(await sourceDocumentFile.async('string'))
      : undefined,
  )
  await cleanStoryMoveRanges(out, docPath)
  if (removedStyleIds.length > 0) {
    for (const [name, entry] of Object.entries(out.files)) {
      if (entry.dir || (name !== docPath && !STORY_PART_RE.test(name))) continue
      const xml = await entry.async('string')
      const next = dropStyleRefsXml(xml, removedStyleIds)
      if (next !== xml) out.file(name, next, { date: entry.date })
    }
  }
  if (scrubPersonalInfo) await scrubPersonalMetadata(out)
  if (scrubDates) await scrubCommentAndRevisionDates(out)
  // metadata scrubs come after every generated/copied part is in place, so a
  // customXml store the save itself created (bibliography sources) is covered too
  if (options.removeParts) await applyRemoveParts(out, options.removeParts)
  // the property write comes last: what the caller asked for wins over the scrub
  if (options.properties) await applyPropertyChanges(out, options.properties)
  // Word does not write folder entries and they carry no content: JSZip
  // auto-creates one per nested part, so drop them from the flat files map
  // before the single generate pass (genoffice#2554)
  for (const [name, entry] of Object.entries(out.files)) if (entry.dir) delete out.files[name]
  return out.generateAsync({
    type: 'uint8array',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
  })
}

function insertBeforeClosingTag(xml: string, content: string): string {
  const close = xml.lastIndexOf('</')
  return close === -1 ? xml + content : xml.slice(0, close) + content + xml.slice(close)
}

/**
 * A comment-list edit is authoritative. Remove body markers for ids no longer
 * present even when their paragraphs were copied through as original XML.
 */
function opaqueMarkupEnd(xml: string, start: number): number | null {
  if (xml.startsWith('<!--', start)) {
    const at = xml.indexOf('-->', start + 4)
    return at === -1 ? xml.length : at + 3
  }
  if (xml.startsWith('<![CDATA[', start)) {
    const at = xml.indexOf(']]>', start + 9)
    return at === -1 ? xml.length : at + 3
  }
  if (xml.startsWith('<?', start)) {
    const at = xml.indexOf('?>', start + 2)
    return at === -1 ? xml.length : at + 2
  }
  if (!xml.startsWith('<!', start)) return null
  let quote = ''
  let subsetDepth = 0
  for (let index = start + 2; index < xml.length; index += 1) {
    const character = xml[index]
    if (quote) {
      if (character === quote) quote = ''
    } else if (character === '"' || character === "'") {
      quote = character
    } else if (character === '[') {
      subsetDepth += 1
    } else if (character === ']') {
      subsetDepth = Math.max(0, subsetDepth - 1)
    } else if (character === '>' && subsetDepth === 0) {
      return index + 1
    }
  }
  return xml.length
}

function xmlTagEnd(xml: string, start: number): number {
  let quote = ''
  for (let index = start + 1; index < xml.length; index += 1) {
    const character = xml[index]
    if (quote) {
      if (character === quote) quote = ''
    } else if (character === '"' || character === "'") {
      quote = character
    } else if (character === '>') {
      return index + 1
    }
  }
  return xml.length
}

function removeDeletedCommentMarkers(xml: string, liveIds: Set<string>): string {
  let out = ''
  let cursor = 0
  while (cursor < xml.length) {
    const start = xml.indexOf('<', cursor)
    if (start === -1) return out + xml.slice(cursor)
    out += xml.slice(cursor, start)
    const opaqueEnd = opaqueMarkupEnd(xml, start)
    if (opaqueEnd !== null) {
      out += xml.slice(start, opaqueEnd)
      cursor = opaqueEnd
      continue
    }
    const end = xmlTagEnd(xml, start)
    const tag = xml.slice(start, end)
    const match = /^<w:(commentRangeStart|commentRangeEnd|commentReference)\b/.exec(tag)
    const id = /\bw:id\s*=\s*(?:"([^"]*)"|'([^']*)')/.exec(tag)
    if (match && id && !liveIds.has(id[1] ?? id[2])) {
      const name = match[1]!
      if (tag.endsWith('/>')) {
        cursor = end
        continue
      }
      const close = new RegExp(`^\\s*</w:${name}\\s*>`).exec(xml.slice(end))
      if (close) {
        cursor = end + close[0].length
        continue
      }
    }
    out += tag
    cursor = end
  }
  return out
}

/**
 * Standalone header/footer part: one centered paragraph, optional PAGE field.
 * PAGE_MARK in the text marks where the page number goes; a user-typed '#'
 * still counts when no PAGE_MARK exists (e.g. "- # -"). Headers additionally
 * carry the page watermark shape when one is set.
 */
/** Add the namespaces a VML watermark needs to the original part's root tag (existing ones untouched) */
function withWatermarkNs(openTag: string): string {
  let out = openTag
  for (const ns of [
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"',
    'xmlns:v="urn:schemas-microsoft-com:vml"',
    'xmlns:o="urn:schemas-microsoft-com:office:office"',
    'xmlns:w10="urn:schemas-microsoft-com:office:word"',
  ]) {
    if (!out.includes(ns.split('=')[0] + '=')) out = out.replace(/>$/, ` ${ns}>`)
  }
  return out
}

/**
 * In-place patch for a watermark-only change: drop the old watermark paragraph (<w:p>
 * containing v:textpath), insert the new watermark at the start of the part, and keep
 * everything else (paragraph formatting/tables/logos/fields) byte-identical. Returns
 * null when the root tag cannot be recognized so the caller falls back to a full rebuild.
 */
function patchWatermarkInPart(originalXml: string, watermarkXml: string): string | null {
  const open = /<w:hdr[^>]*>/.exec(originalXml)?.[0]
  if (!open) return null
  const openIdx = originalXml.indexOf(open)
  const closeIdx = originalXml.lastIndexOf('</w:hdr>')
  if (closeIdx < 0) return null
  const prefix = originalXml.slice(0, openIdx)
  const inner = originalXml.slice(openIdx + open.length, closeIdx)
  const kept = splitXmlChildren(inner).filter((c) => !isWatermarkChild(c))
  const rootOpen = watermarkXml ? withWatermarkNs(open) : open
  return `${prefix}${rootOpen}${watermarkXml}${kept.map((c) => c.xml).join('')}</w:hdr>`
}

// its own range: the placeholders of pictures put into cells and of ones held on a node start lower
const HF_LINK_BYTES_BASE = 2_000_000
const hfLinkBytesToken = (drawing: number): string =>
  `${NEW_PICTURE_TOKEN_PREFIX}${HF_LINK_BYTES_BASE + drawing}`

/** the bytes Update Now read for the part's linked pictures, by the placeholder their drawing takes */
function hfPictureLinkBytes(
  hf: HeaderFooter,
): Record<string, { base64: string; mime: NewImage['mime'] }> {
  const out: Record<string, { base64: string; mime: NewImage['mime'] }> = {}
  for (const [drawing, link] of Object.entries(hf.pictureLinks ?? {}))
    if (link.bytes) out[hfLinkBytesToken(Number(drawing))] = link.bytes
  return out
}

/**
 * What Edit > Links did to the linked pictures of a header/footer part, written into
 * the part: each <w:drawing> (by its ordinal) names the new file through a placeholder the
 * save turns into a relationship of the part, loses its link, or takes new bytes the same
 * way. Every other byte of the part is kept.
 */
export function patchHfPictureLinksXml(
  partXml: string,
  links: Record<number, HfPictureLink>,
): string {
  let ordinal = -1
  return partXml.replace(HF_DRAWING_RE, (frag) => {
    ordinal++
    const link = links[ordinal]
    if (!link || !hfSinglePictureFrag(frag)) return frag
    // new bytes drop the old link with the old relationship; the file named now is put back
    const out = link.bytes ? retargetImageBlip(frag, hfLinkBytesToken(ordinal)) : frag
    return withPictureLink(out, link.target === null ? null : pictureLinkToken(link.target))
  })
}

/**
 * Where pictures of a header/footer part lead from now on, written into the
 * part: each <w:drawing> (by its ordinal, HfImage.hlinkDrawing) takes the link
 * on its wp:docPr, as a placeholder the save turns into a relationship of the
 * part, or loses it; a <w:hyperlink> around a picture alone in its paragraph
 * follows. Every other byte of the part is kept.
 */
export function patchHfPictureHyperlinksXml(
  partXml: string,
  links: Record<number, PictureHyperlink | null>,
): string {
  const edits: Array<{ from: number; to: number; xml: string }> = []
  let ordinal = -1
  for (const m of partXml.matchAll(HF_DRAWING_RE)) {
    ordinal++
    const link = links[ordinal]
    if (link === undefined || !hfHyperlinkPictureFrag(m[0])) continue
    const { from, to } = pictureLinkScope(partXml, m.index, m[0])
    edits.push({ from, to, xml: setPictureHyperlink(partXml.slice(from, to), link) })
  }
  let out = partXml
  for (const edit of edits.reverse()) out = out.slice(0, edit.from) + edit.xml + out.slice(edit.to)
  return out
}

interface HfBasis {
  originalXml: string | null
  hf: HeaderFooter
  /** what the parser read at each place whose bytes the basis still has */
  read: Map<string, HfParagraph>
  /** places where a decision joined paragraphs: what one holds no longer tells where it stood in the text */
  joined?: Set<string>
  /** the places could not be followed: the content is dealt out in order */
  counted?: true
}

const hfInnerSpan = (xml: string): [number, number] | null => {
  const open = /<w:(hdr|ftr)\b[^>]*>/.exec(xml)
  const end = open ? xml.lastIndexOf(`</w:${open[1]}>`) : -1
  return open && end >= 0 ? [open.index + open[0].length, end] : null
}

/**
 * The part's bytes with the accept / reject decisions replayed, and the content
 * with its places as they are in those bytes: a decision that joins two
 * paragraphs leaves one, which the first of the model to name either keeps.
 */
function hfSaveBasis(
  hf: HeaderFooter,
  originalXml: string | null,
  parsed?: readonly HfParagraph[],
): HfBasis {
  const read = new Map<string, HfParagraph>()
  for (const para of parsed ?? []) {
    const at = para.source?.at
    if (at !== undefined && !para.cells && !para.source!.box && !read.has(at)) read.set(at, para)
  }
  if (!originalXml || !hf.revisionsResolved?.length) return { originalXml, hf, read }
  const resolved = applyRevisionResolutions(originalXml, hf.revisionsResolved)
  if (resolved === originalXml) return { originalXml, hf, read }
  if (!hf.paras?.some((para) => para.source)) return { originalXml: resolved, hf, read: new Map() }
  const span = hfInnerSpan(originalXml)
  const inner = span ? originalXml.slice(span[0], span[1]) : ''
  const followed = (() => {
    if (!span) return null
    const marked = `${originalXml.slice(0, span[0])}${hfMarkedPlaces(inner)}${originalXml.slice(span[1])}`
    const replayed = applyRevisionResolutions(marked, hf.revisionsResolved)
    const now = hfInnerSpan(replayed)
    if (!now) return null
    const back = hfReadMarks(replayed.slice(now[0], now[1]))
    const clean = `${replayed.slice(0, now[0])}${back.inner}${replayed.slice(now[1])}`
    return clean === resolved ? back.moved : null
  })()
  if (!followed) return { originalXml: resolved, hf, read: new Map(), counted: true }
  const bytes = hfPlaceBytes(inner)
  const order = [...bytes.keys()]
  const nowAt = (at: string): string | undefined => {
    for (let i = order.indexOf(at); i >= 0; i--) {
      const hit = followed.get(order[i])
      if (hit) return hit.at
    }
    return undefined
  }
  // of the paragraphs a decision joined, the one that held a drawing keeps the place
  const keeper = new Map<string, number>()
  const joined = new Set<string>()
  hf.paras.forEach((para, index) => {
    const source = para.source
    if (!source || para.cells || source.box || source.bound || source.half) return
    const at = nowAt(source.at)
    if (at === undefined) return
    const holds = isHfProtectedPara(bytes.get(source.at) ?? '')
    if (keeper.has(at)) joined.add(at)
    if (
      !keeper.has(at) ||
      (holds && !isHfProtectedPara(bytes.get(hf.paras![keeper.get(at)!].source!.at) ?? ''))
    )
      keeper.set(at, index)
  })
  const paras = hf.paras.map((para, index): HfParagraph => {
    const source = para.source
    if (!source || para.cells) return para
    const at = nowAt(source.at)
    const own = source.box || source.bound || source.half
    if (at === undefined ? own : at === source.at && (own || keeper.get(at) === index)) return para
    const { source: _gone, ...rest } = para
    return at === undefined || (!own && keeper.get(at) !== index)
      ? rest
      : { ...para, source: { ...source, at } }
  })
  const still = new Map<string, HfParagraph>()
  for (const [at, para] of read) {
    const hit = followed.get(at)
    if (hit && hit.xml === bytes.get(at)) still.set(hit.at, para)
  }
  return { originalXml: resolved, hf: { ...hf, paras }, read: still, joined }
}

/** a rebuilt pPr with the paragraph's style reference first (CT_PPr order) */
function withPStyle(pPr: string, styleId: string | undefined): string {
  if (!styleId) return pPr
  const ref = `<w:pStyle w:val="${escapeXmlAttr(styleId)}"/>`
  return pPr ? pPr.replace(/^<w:pPr>/, `<w:pPr>${ref}`) : `<w:pPr>${ref}</w:pPr>`
}

/** `watermarkXml`: undefined keeps the part's own watermark child, '' drops it, otherwise replaces it */
function headerFooterPartXml(
  kind: 'header' | 'footer',
  hf: HeaderFooter,
  watermarkXml: string | undefined = undefined,
  originalXml: string | null = null,
  pageCount = 1,
  basis?: Pick<HfBasis, 'read' | 'counted' | 'joined'>,
): string {
  const root = kind === 'header' ? 'w:hdr' : 'w:ftr'
  const readPlaces = originalXml && hf.paras ? hfPartPlaces(originalXml) : null
  // dealt out in order, a paragraph that shares its line with a drawing is still
  // written once, beside what it holds: by its index among the part's own paragraphs
  const held = originalXml ? hfHeldParagraphs(originalXml) : new Map<number, HfHeldContent>()
  const ownIndex = new Map<string, number>()
  for (const block of readPlaces?.shape.split(' ') ?? []) {
    const own = /^(\d+):w:p$/.exec(block)
    if (own) ownIndex.set(own[1], ownIndex.size)
  }
  const ownOf = (para: HfParagraph): number | undefined => {
    const source = para.source
    return source && !source.box && !source.bound && !source.half
      ? ownIndex.get(source.at)
      : undefined
  }
  const heldWritten = new Set<number>()
  const heldBy = (para: HfParagraph): HfHeldContent | undefined => {
    const at = para.lineOnly ? undefined : ownOf(para)
    if (at === undefined || heldWritten.has(at) || !held.has(at)) return undefined
    heldWritten.add(at)
    return held.get(at)
  }
  const besideDrawing = new Map<number, string>()
  const textRun = (t: string) =>
    t ? `<w:r><w:t xml:space="preserve">${escapeXmlText(t)}</w:t></w:r>` : ''
  /** a page field whose number looks like the run it stands in (`rPr`) */
  const fieldXml = (instr: string, result: string, rPr = ''): string =>
    `<w:r>${rPr}<w:fldChar w:fldCharType="begin"/></w:r>` +
    `<w:r>${rPr}<w:instrText xml:space="preserve"> ${instr} </w:instrText></w:r>` +
    `<w:r>${rPr}<w:fldChar w:fldCharType="separate"/></w:r>` +
    `<w:r>${rPr}<w:t>${result}</w:t></w:r>` +
    `<w:r>${rPr}<w:fldChar w:fldCharType="end"/></w:r>`
  const pageFieldOf = (rPr?: string) =>
    fieldXml('PAGE', escapeXmlText(hf.fieldResults?.page || '1'), rPr)
  const numPagesFieldOf = (rPr?: string) =>
    fieldXml('NUMPAGES', `${Math.max(1, Math.round(pageCount))}`, rPr)
  const sectionPagesFieldOf = (rPr?: string) =>
    fieldXml('SECTIONPAGES', `${Math.max(1, Math.round(hf.fieldResults?.sectionPages ?? 1))}`, rPr)
  const pageField = pageFieldOf()
  const numPagesField = numPagesFieldOf()
  const sectionPagesField = sectionPagesFieldOf()
  const totalMarksRe = new RegExp(`([${TOTAL_PAGES_MARK}${SECTION_PAGES_MARK}])`)
  let content: string
  /** the paragraphs of `content` place by place: each goes where a paragraph of the
   *  part's text stood, with the ones typed after it (HfParagraph.samePlace) */
  let written: string[]
  /** edited layout-table cells of the n-th top-level w:tbl (in part order), to patch into its bytes */
  let cellPatches: (tblIndex: number) => Array<Array<CellParaPatch[] | null> | null> | null = () =>
    null
  if (hf.paras) {
    // rich paragraphs; every PAGE_MARK becomes a PAGE field and every
    // TOTAL_PAGES_MARK a NUMPAGES field. Only when no PAGE_MARK exists does a
    // user-typed '#' stand in (first occurrence only — literal '#' text in a
    // part that has real marks must stay literal).
    const hasPageMark = hf.paras.some((p) =>
      [p.runs, ...(p.cells?.flatMap((c) => c.paras) ?? [])].some((rs) =>
        rs.some((r) => r.text.includes(PAGE_MARK)),
      ),
    )
    let pageEmitted = !hf.pageNumber || hasPageMark
    const hfRunsXml = (paraRuns: Run[]): string => {
      let runs = ''
      for (const run of paraRuns) {
        if (
          run.text.includes(TOTAL_PAGES_MARK) ||
          run.text.includes(SECTION_PAGES_MARK) ||
          run.text.includes(PAGE_MARK) ||
          (!pageEmitted && run.text.includes('#'))
        ) {
          const rPr = /<w:rPr>[\s\S]*?<\/w:rPr>/.exec(inlineRunsXml([{ ...run, text: '1' }]))?.[0]
          // SECTIONPAGES and NUMPAGES split alike: a mark between two segments is its field
          run.text.split(totalMarksRe).forEach((seg, k) => {
            if (k % 2 === 1) {
              runs += seg === SECTION_PAGES_MARK ? sectionPagesFieldOf(rPr) : numPagesFieldOf(rPr)
              return
            }
            if (seg.includes(PAGE_MARK)) {
              seg.split(PAGE_MARK).forEach((piece, j) => {
                if (j > 0) runs += pageFieldOf(rPr)
                if (piece) runs += inlineRunsXml([{ ...run, text: piece }])
              })
            } else if (!pageEmitted && seg.includes('#')) {
              const [before, ...rest] = seg.split('#')
              runs +=
                inlineRunsXml(before ? [{ ...run, text: before }] : []) +
                pageFieldOf(rPr) +
                inlineRunsXml(rest.join('#') ? [{ ...run, text: rest.join('#') }] : [])
              pageEmitted = true
            } else if (seg) {
              runs += inlineRunsXml([{ ...run, text: seg }])
            }
          })
        } else {
          runs += inlineRunsXml([run])
        }
      }
      return runs
    }
    // rows live in the original w:tbl bytes (edited cells are patched into them
    // below); a rebuild without the original part flattens them to paragraphs
    const rowParas = (para: HfParagraph): string =>
      (para.cells ?? [])
        .flatMap((cell) => (cell.paras.length > 0 ? cell.paras : [[]]))
        .map((runs) => `<w:p>${hfRunsXml(runs)}</w:p>`)
        .join('')
    // the parsed format, not just w:jc: hand-building it here dropped w:bidi and wrote
    // the visual align back as the logical one, flipping RTL headers to LTR
    const pPrXml = (para: HfParagraph): string =>
      withPStyle(mergePPrFormat('<w:pPr/>', para), para.styleId)
    const paraXml = (para: HfParagraph): string => {
      // still-empty drawing-only lines are display-only: the part's original
      // drawing paragraph bytes are kept below. Text typed into such a line, or
      // a rebuild without the original part, is written out like any paragraph.
      if (para.lineOnly && originalXml && para.runs.length === 0) return ''
      // a row writes nothing here: it lives in its table
      if (para.cells) return originalXml ? '' : rowParas(para)
      const kept = heldBy(para)
      const runs = hfRunsXml(para.runs)
      return `<w:p>${pPrXml(para)}${kept ? hfWithHeld(runs, kept) : runs}</w:p>`
    }
    const pageParagraph = () =>
      pageEmitted ? '' : `<w:p><w:pPr><w:jc w:val="center"/></w:pPr>${pageField}</w:p>`
    const paras = hf.paras
    cellPatches = (tblIndex) => {
      const grid: Array<Array<CellParaPatch[] | null> | null> = []
      for (const para of paras) {
        const tr = para.row?.source?.tbl === tblIndex ? para.row.source.tr : undefined
        if (tr === undefined || !para.cells?.some((c) => c.rewrite)) continue
        grid[tr] = para.cells.map((cell) =>
          cell.rewrite
            ? (cell.paras.length > 0 ? cell.paras : [[]]).map((runs, k) => ({
                runs,
                xml: hfRunsXml(runs),
                ...(cell.rewriteFormat?.includes(k)
                  ? { format: cell.paraProps?.[k] ?? {}, original: cell.priorParaProps?.[k] }
                  : {}),
              }))
            : null,
        )
      }
      return grid.length > 0 ? grid : null
    }
    const open = originalXml ? new RegExp(`<${root}[^>]*>`).exec(originalXml) : null
    const closeIdx = originalXml ? originalXml.lastIndexOf(`</${root}>`) : -1
    if (
      originalXml &&
      readPlaces &&
      open &&
      closeIdx >= 0 &&
      watermarkXml === undefined &&
      !basis?.counted &&
      (hf.sourcePlaces || paras.some((para) => para.source))
    ) {
      let tblIndex = 0
      const placed = hfPlacedContent({
        inner: originalXml.slice(open.index + open[0].length, closeIdx),
        paras,
        read: readPlaces,
        joined: basis?.joined,
        xmlOf: (para) => ({ pPr: pPrXml(para), runs: hfRunsXml(para.runs) }),
        sameFormat: (para, at) => {
          const was = basis?.read.get(at)
          return !!was && pPrXml(para) === pPrXml(was)
        },
        unchanged: (para, at) => {
          const was = basis?.read.get(at)
          if (!was) return false
          const emitted = pageEmitted
          const same = pPrXml(para) + hfRunsXml(para.runs) === pPrXml(was) + hfRunsXml(was.runs)
          // a '#' that would stand for the page number is rewritten as its field
          const plain = pageEmitted === emitted
          pageEmitted = emitted
          return same && plain
        },
        patchTable: (xml) => {
          const grid = cellPatches(tblIndex++)
          return grid ? patchTableCellTexts(xml, grid) : xml
        },
        tail: pageParagraph,
      })
      if (placed)
        return placed.bare
          ? hfNewPartXml(root, placed.xml)
          : `${originalXml.slice(0, open.index)}${open[0]}${placed.xml}</${root}>`
    }
    written = []
    let join: ((xml: string) => void) | undefined
    for (const para of paras) {
      const xml = paraXml(para)
      const drawing = para.lineOnly ? ownOf(para) : undefined
      if (para.samePlace && join) {
        join(xml)
      } else if (drawing !== undefined && !besideDrawing.has(drawing)) {
        join = (more) => besideDrawing.set(drawing, (besideDrawing.get(drawing) ?? '') + more)
        join(xml)
      } else if (xml) {
        const at = written.push(xml) - 1
        join = (more) => (written[at] += more)
      } else {
        join = undefined
      }
    }
    const page = pageParagraph()
    if (page) written.push(page)
    content = [...besideDrawing.values(), ...written].join('')
  } else {
    const textWithTotal = (t: string) =>
      t
        .split(SECTION_PAGES_MARK)
        .map((s) => s.split(TOTAL_PAGES_MARK).map(textRun).join(numPagesField))
        .join(sectionPagesField)
    const runs: string[] = []
    if (hf.text.includes(PAGE_MARK)) {
      runs.push(hf.text.split(PAGE_MARK).map(textWithTotal).join(pageField))
    } else if (hf.pageNumber && hf.text.includes('#')) {
      const [before, ...rest] = hf.text.split('#')
      runs.push(textWithTotal(before), pageField, textWithTotal(rest.join('#')))
    } else {
      if (hf.text) runs.push(textWithTotal(hf.text + (hf.pageNumber ? ' ' : '')))
      if (hf.pageNumber) runs.push(pageField)
    }
    content = `<w:p><w:pPr><w:jc w:val="center"/></w:pPr>${runs.join('')}</w:p>`
    written = [content]
  }
  const body = `${watermarkXml ?? ''}${content}`
  // Surgical merge: non-paragraph children of the original part (tables/sdt) and
  // paragraphs containing images/objects (logos etc., which are not in the text-paragraph
  // model) keep their original bytes and their place among the text: each paragraph of
  // the text is written where a paragraph of the part's text stood, in order, so a
  // picture between two lines stays between them; the last such place takes what the
  // text has more. The watermark child is kept verbatim unless watermarkXml replaces
  // or drops it.
  if (originalXml) {
    const open = new RegExp(`<${root}[^>]*>`).exec(originalXml)?.[0]
    const closeIdx = originalXml.lastIndexOf(`</${root}>`)
    if (open && closeIdx >= 0) {
      const openIdx = originalXml.indexOf(open)
      const children = splitXmlChildren(originalXml.slice(openIdx + open.length, closeIdx))
      const isTextPara = (c: { name: string; xml: string }) =>
        c.name === 'w:p' && !isWatermarkChild(c) && !isHfProtectedPara(c.xml)
      if (children.some((c) => !isTextPara(c))) {
        const parts: string[] = []
        let injected = false
        // tables are numbered the way the parser walks them (through w:sdt wrappers)
        let tblIndex = 0
        const patchTable = (xml: string): string => {
          const grid = cellPatches(tblIndex++)
          return grid ? patchTableCellTexts(xml, grid) : xml
        }
        const openOf = (xml: string) => /^<[^>]*>/.exec(xml)?.[0] ?? ''
        const closeOf = (xml: string) => /<\/[^>]*>$/.exec(xml)?.[0] ?? ''
        const rewrap = (xml: string, children: string[]) =>
          `${openOf(xml)}${children.join('')}${closeOf(xml)}`
        const innerXml = (xml: string) =>
          xml.slice(openOf(xml).length, xml.length - closeOf(xml).length)
        const patchSdt = (sdtXml: string): string =>
          rewrap(
            sdtXml,
            splitXmlChildren(innerXml(sdtXml)).map((inner) =>
              inner.name !== 'w:sdtContent'
                ? inner.xml
                : rewrap(
                    inner.xml,
                    splitXmlChildren(innerXml(inner.xml)).map((c) =>
                      c.name === 'w:tbl'
                        ? patchTable(c.xml)
                        : c.name === 'w:sdt'
                          ? patchSdt(c.xml)
                          : c.xml,
                    ),
                  ),
            ),
          )
        let ownPara = -1
        const keptOf = (c: { name: string; xml: string }, at: number) =>
          c.name === 'w:p' && !isWatermarkChild(c) ? held.get(at) : undefined
        // the places the part's text stood at: its text paragraphs and those that share
        // their line with a drawing
        let places = 0
        for (const c of children) {
          if (c.name === 'w:p') ownPara++
          if (isTextPara(c) || keptOf(c, ownPara)) places++
        }
        ownPara = -1
        let place = 0
        for (const c of children) {
          if (c.name === 'w:p') ownPara++
          const kept = keptOf(c, ownPara)
          if (isTextPara(c) || kept) {
            if (!injected) {
              parts.push(watermarkXml ?? '')
              injected = true
            }
            place++
            parts.push(
              place < places ? (written[place - 1] ?? '') : written.slice(place - 1).join(''),
            )
            if (kept && !heldWritten.has(ownPara)) parts.push(`<w:p>${kept.pPr}${kept.xml}</w:p>`)
          } else if (isWatermarkChild(c) && watermarkXml !== undefined) {
            // superseded by the watermark in body (or removed)
          } else if (c.name === 'w:tbl') {
            parts.push(patchTable(c.xml))
          } else if (c.name === 'w:sdt') {
            parts.push(patchSdt(c.xml))
          } else {
            parts.push(c.xml)
          }
          if (c.name === 'w:p') parts.push(besideDrawing.get(ownPara) ?? '')
        }
        if (!injected) parts.unshift(watermarkXml ?? '', ...written)
        const rootOpen = watermarkXml ? withWatermarkNs(open) : open
        return `${originalXml.slice(0, openIdx)}${rootOpen}${parts.join('')}</${root}>`
      }
    }
  }
  return hfNewPartXml(root, body)
}

/** the part written anew, with the watermark it carried: a gallery pick leaves that alone */
function replacedHfPartXml(
  kind: 'header' | 'footer',
  hf: HeaderFooter,
  originalXml: string,
  pageCount: number | undefined,
): string {
  const fresh = headerFooterPartXml(kind, hf, undefined, null, pageCount)
  const was = hfInnerSpan(originalXml)
  const now = hfInnerSpan(fresh)
  if (!was || !now) return fresh
  const marks = splitXmlChildren(originalXml.slice(was[0], was[1])).filter(isWatermarkChild)
  if (marks.length === 0) return fresh
  // the watermark's bytes need the namespaces of the root they were read under
  const kept = marks.map((child) => child.xml).join('')
  return `${originalXml.slice(0, was[0])}${kept}${fresh.slice(now[0], now[1])}${originalXml.slice(was[1])}`
}

function hfNewPartXml(root: string, body: string): string {
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    `<${root} xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"` +
    ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"' +
    `${WATERMARK_NS}>` +
    `${body}</${root}>`
  )
}

/** word/comments.xml regenerated from the comment list (plain-text bodies). */
/**
 * Surgical rebuild of comments.xml: existing comments whose text is unchanged keep
 * their original bytes (rich formatting/multiple paragraphs/inline hyperlinks are
 * preserved); only new or edited comments fall back to a plain-text rebuild.
 */
const COMMENTS_NS =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
  'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"'

function buildCommentsXml(
  comments: CommentInfo[],
  originalXml: string | null,
  /** a comment id -> the picture's run XML; its drawing rides the comment's last paragraph */
  imageRuns?: ReadonlyMap<string, string>,
  /** a comment id -> the run of the picture it already carries, for when the
   * text edit cannot be patched in place and the comment regenerates */
  keptImageRuns?: ReadonlyMap<string, string>,
): string {
  const originals = new Map<string, { text: string; xml: string }>()
  if (originalXml) {
    for (const m of originalXml.match(/<w:comment\s[^>]*>[\s\S]*?<\/w:comment>/g) ?? []) {
      const id = /w:id="([^"]+)"/.exec(m)?.[1]
      if (id) originals.set(id, { text: commentPlainText(m), xml: m })
    }
  }
  const body = comments
    .map((c) => {
      const orig = originals.get(c.id)
      // a picture-bearing comment always regenerates: the byte-preserved and
      // w:t-patch paths carry no drawing, so the picture would drop
      if (orig && orig.text === c.text && !imageRuns?.has(c.id)) return orig.xml
      if (orig && !imageRuns?.has(c.id)) {
        // In-paragraph w:t-level patch: text edits keep the comment's rich formatting,
        // multiple paragraphs, and inline links
        const patched = patchParagraphTexts(orig.xml, c.text)
        if (patched !== null) return patched
      }
      const attrs =
        `w:id="${escapeXmlAttr(c.id)}" w:author="${escapeXmlAttr(c.author)}"` +
        (c.initials ? ` w:initials="${escapeXmlAttr(c.initials)}"` : '') +
        (c.date ? ` w:date="${escapeXmlAttr(c.date)}"` : '')
      const lines = c.text.split('\n')
      const paras = lines.map((line, i) => {
        // The last paragraph carries w14:paraId (the commentsExtended link key)
        const pid =
          i === lines.length - 1 && c.paraId ? ` w14:paraId="${escapeXmlAttr(c.paraId)}"` : ''
        return `<w:p${pid}><w:r><w:t xml:space="preserve">${escapeXmlText(line)}</w:t></w:r></w:p>`
      })
      // the picture rides inline at the end of the last paragraph, keeping the
      // commentsExtended link key on the final w:p
      const run = imageRuns?.get(c.id) ?? keptImageRuns?.get(c.id)
      if (run && paras.length > 0) {
        paras[paras.length - 1] = paras[paras.length - 1]!.replace(/<\/w:p>$/, `${run}</w:p>`)
      }
      return `<w:comment ${attrs}>${paras.join('')}</w:comment>`
    })
    .join('')
  // Rebuilt comments always emit w14:paraId (ensured above), so w14 must be bound even
  // when the original root — e.g. from a non-Word producer — never declared it. A
  // picture-bearing rebuild draws with wp:/r: prefixed elements, so those bind too.
  const ns = rootAttributes(originalXml, 'w:comments', COMMENTS_NS, {
    w14: 'http://schemas.microsoft.com/office/word/2010/wordml',
    ...((imageRuns && imageRuns.size > 0) || (keptImageRuns && keptImageRuns.size > 0)
      ? {
          wp: 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
          r: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
        }
      : {}),
  })
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:comments ${ns}>${body}</w:comments>`
}

/** word/commentsExtended.xml: one commentEx per comment (reply parent-child + resolved flag) */
function buildCommentsExtendedXml(comments: CommentInfo[]): string {
  const paraIdOf = new Map(comments.map((c) => [c.id, c.paraId]))
  const body = comments
    .filter((c) => c.paraId)
    .map((c) => {
      const parentParaId = c.parentId ? paraIdOf.get(c.parentId) : undefined
      return (
        `<w15:commentEx w15:paraId="${escapeXmlAttr(c.paraId!)}"` +
        (parentParaId ? ` w15:paraIdParent="${escapeXmlAttr(parentParaId)}"` : '') +
        ` w15:done="${c.done ? '1' : '0'}"/>`
      )
    })
    .join('')
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    '<w15:commentsEx xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"' +
    ' xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" mc:Ignorable="w15">' +
    `${body}</w15:commentsEx>`
  )
}

/** Aligned with parseComments' textOf: each w:p's w:t text, '\n' between paragraphs */
function commentPlainText(commentXml: string): string {
  const paras: string[] = []
  // the self-closing form first: the open-to-close alternative would swallow it
  const pRe = /<w:p(?:\s[^>]*)?\/>|<w:p[\s>][\s\S]*?<\/w:p>/g
  let p: RegExpExecArray | null
  while ((p = pRe.exec(commentXml)) !== null) {
    const texts: string[] = []
    const tRe = /<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>/g
    let t: RegExpExecArray | null
    while ((t = tRe.exec(p[0])) !== null) texts.push(t[1])
    paras.push(
      texts
        .join('')
        .replace(/&lt;/g, '<')
        .replace(/&gt;/g, '>')
        .replace(/&quot;/g, '"')
        .replace(/&apos;/g, "'")
        .replace(/&amp;/g, '&'),
    )
  }
  return paras.join('\n')
}

/** set or remove <w:documentProtection> at its CT_Settings position */
function applyProtection(xml: string, protection: DocProtection | null): string {
  // CT_DocumentProtection is empty-content, so a producer may write either
  // spelling. Removing only the self-closing form left a paired element in
  // place: clearing protection did nothing, and setting it appended a second
  // zero-or-one element, which is schema-invalid. Same idiom as applySettingsFlag.
  let out = xml.replace(
    /<w:documentProtection(?=[\s/>])[^>]*?(?:\/\s*>|>\s*<\/w:documentProtection\s*>)/,
    '',
  )
  if (protection) {
    const crypt = protection.hash
      ? ' w:cryptProviderType="rsaAES" w:cryptAlgorithmClass="hash" w:cryptAlgorithmType="typeAny"' +
        ` w:cryptAlgorithmSid="${protection.algorithmSid ?? 14}"` +
        ` w:cryptSpinCount="${protection.spinCount ?? 100000}"` +
        ` w:hash="${escapeXmlAttr(protection.hash)}"` +
        (protection.salt ? ` w:salt="${escapeXmlAttr(protection.salt)}"` : '')
      : ''
    const tag =
      `<w:documentProtection w:edit="${escapeXmlAttr(protection.edit)}"` +
      (protection.enforced ? ' w:enforcement="1"' : '') +
      crypt +
      '/>'
    out = insertSettingsChild(out, 'documentProtection', tag)
  }
  return out
}

/** set or remove <w:writeProtection> (password to modify) at its CT_Settings position */
function applyWriteProtection(xml: string, wp: WriteProtection | null): string {
  // same both-forms removal as applyProtection: a paired <w:writeProtection>
  // is legal and used to survive, so clearing it did nothing and setting it
  // left two zero-or-one elements behind
  let out = xml.replace(
    /<w:writeProtection(?=[\s/>])[^>]*?(?:\/\s*>|>\s*<\/w:writeProtection\s*>)/,
    '',
  )
  if (wp && (wp.recommended || wp.hash)) {
    const crypt = wp.hash
      ? ' w:cryptProviderType="rsaAES" w:cryptAlgorithmClass="hash" w:cryptAlgorithmType="typeAny"' +
        ` w:cryptAlgorithmSid="${wp.algorithmSid ?? 14}"` +
        ` w:cryptSpinCount="${wp.spinCount ?? 100000}"` +
        ` w:hash="${escapeXmlAttr(wp.hash)}"` +
        (wp.salt ? ` w:salt="${escapeXmlAttr(wp.salt)}"` : '')
      : ''
    const tag = `<w:writeProtection${wp.recommended ? ' w:recommended="1"' : ''}${crypt}/>`
    out = insertSettingsChild(out, 'writeProtection', tag)
  }
  return out
}

/** Set or remove removePersonalInformation while retaining the settings part's prefix. */
function applyRemovePersonalInfo(xml: string, on: boolean): string {
  const prefixes = namespacePrefixes(xml, WORDPROCESSINGML_NAMESPACES)
  const prefix = prefixes.find(Boolean) ?? (prefixes.includes('') ? '' : 'w')
  const propertyName = prefix ? `${prefix}:removePersonalInformation` : 'removePersonalInformation'
  const escapedProperty = regexEscape(propertyName)
  const out = xml.replace(
    new RegExp(`<${escapedProperty}\\b[^>]*(?:\\/\\s*>|>\\s*<\\/${escapedProperty}\\s*>)`, 'g'),
    '',
  )
  if (!on) return out
  return insertSettingsChild(out, 'removePersonalInformation', `<${propertyName}/>`)
}

const WORDPROCESSINGML_NAMESPACES = [
  'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
  'http://purl.oclc.org/ooxml/wordprocessingml/main',
] as const
const CORE_PROPERTIES_NAMESPACE =
  'http://schemas.openxmlformats.org/package/2006/metadata/core-properties'
const DUBLIN_CORE_NAMESPACE = 'http://purl.org/dc/elements/1.1/'
const EXTENDED_PROPERTIES_NAMESPACES = [
  'http://schemas.openxmlformats.org/officeDocument/2006/extended-properties',
  'http://purl.oclc.org/ooxml/officeDocument/extendedProperties',
] as const
const PEOPLE_NAMESPACE = 'http://schemas.microsoft.com/office/word/2012/wordml'

const regexEscape = (value: string): string => value.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')

/** Rewrite start tags only; text, CDATA, comments and processing instructions stay byte-identical. */
function mapXmlStartTags(xml: string, rewrite: (tag: string) => string): string {
  let out = ''
  let cursor = 0
  while (cursor < xml.length) {
    const start = xml.indexOf('<', cursor)
    if (start < 0) return out + xml.slice(cursor)
    out += xml.slice(cursor, start)

    const opaqueEnd = opaqueMarkupEnd(xml, start)
    if (opaqueEnd !== null) {
      out += xml.slice(start, opaqueEnd)
      cursor = opaqueEnd
      continue
    }

    const end = xmlTagEnd(xml, start)
    const tag = xml.slice(start, end)
    out += tag.startsWith('</') || tag.startsWith('<!') ? tag : rewrite(tag)
    cursor = end
  }
  return out
}

/** Namespace prefixes declared anywhere in this standalone XML part. */
function namespacePrefixes(xml: string, namespaces: readonly string[]): string[] {
  const wanted = new Set(namespaces)
  const found = new Set<string>()
  const declaration = /\bxmlns(?::([A-Za-z_][\w.-]*))?\s*=\s*(["'])([^"']*)\2/g
  let match: RegExpExecArray | null
  while ((match = declaration.exec(xml)) !== null) {
    if (wanted.has(match[3])) found.add(match[1] ?? '')
  }
  return [...found]
}

function replaceQualifiedAttributes(
  xml: string,
  prefixes: readonly string[],
  replacements: Readonly<Record<string, string>>,
): string {
  const qualifiedPrefixes = prefixes.filter(Boolean)
  if (qualifiedPrefixes.length === 0) return xml
  const prefixPattern = qualifiedPrefixes.map(regexEscape).join('|')
  const localPattern = Object.keys(replacements).map(regexEscape).join('|')
  const attribute = new RegExp(
    `(\\b(?:${prefixPattern}):(${localPattern})\\s*=\\s*)(["'])([\\s\\S]*?)\\3`,
    'g',
  )
  return mapXmlStartTags(xml, (tag) =>
    tag.replace(
      attribute,
      (_whole, start: string, localName: string, quote: string) =>
        `${start}${quote}${replacements[localName]}${quote}`,
    ),
  )
}

function replaceUnqualifiedAttributes(
  xml: string,
  replacements: Readonly<Record<string, string>>,
): string {
  const localPattern = Object.keys(replacements).map(regexEscape).join('|')
  const attribute = new RegExp(`(\\s(${localPattern})\\s*=\\s*)(["'])([\\s\\S]*?)\\3`, 'g')
  return mapXmlStartTags(xml, (tag) =>
    tag.replace(
      attribute,
      (_whole, start: string, localName: string, quote: string) =>
        `${start}${quote}${replacements[localName]}${quote}`,
    ),
  )
}

function clearQualifiedElements(
  xml: string,
  namespaces: readonly string[],
  localNames: readonly string[],
): string {
  const qNames = namespacePrefixes(xml, namespaces).flatMap((prefix) =>
    localNames.map((localName) => (prefix ? `${prefix}:${localName}` : localName)),
  )
  let out = xml
  for (const qName of qNames) {
    const escaped = regexEscape(qName)
    out = out.replace(
      new RegExp(`(<${escaped}\\b[^>]*>)[\\s\\S]*?(<\\/${escaped}\\s*>)`, 'g'),
      '$1$2',
    )
  }
  return out
}

function scrubWordprocessingMetadata(xml: string): string {
  const prefixes = namespacePrefixes(xml, WORDPROCESSINGML_NAMESPACES)
  if (prefixes.length === 0) return xml
  const replacements = { author: 'Author', initials: 'A' }
  return replaceUnqualifiedAttributes(
    replaceQualifiedAttributes(xml, prefixes, replacements),
    replacements,
  )
}

function scrubPeopleMetadata(xml: string): string {
  const prefixes = namespacePrefixes(xml, [PEOPLE_NAMESPACE])
  if (prefixes.length === 0) return xml
  let out = xml
  for (const prefix of prefixes) {
    const qName = prefix ? `${prefix}:person` : 'person'
    const escaped = regexEscape(qName)
    out = out.replace(
      new RegExp(`<${escaped}\\b[^>]*(?:\\/\\s*>|>[\\s\\S]*?<\\/${escaped}\\s*>)`, 'g'),
      '',
    )
  }
  return out
}

/** Story parts whose XML can carry w:moveFromRangeStart/End / w:moveToRangeStart/End pairs. */
const MOVE_STORY_PART_RE = /^word\/(?:header|footer)[^/]*\.xml$/i

/**
 * Orphaned move-range markers are a package-level residue: the editor rebuilds
 * an edited paragraph from its model (which does not model the range markers),
 * while an untouched neighbouring paragraph keeps its original bytes including
 * the end marker of the same range. Drop the markers whose counterpart is gone
 * so Accept/Reject All never leaves a dangling range behind.
 */
async function cleanStoryMoveRanges(zip: JSZip, documentPath: string): Promise<void> {
  for (const [name, entry] of Object.entries(zip.files)) {
    if (entry.dir || !/\.xml$/i.test(name)) continue
    if (
      name !== documentPath &&
      !MOVE_STORY_PART_RE.test(name) &&
      !/^word\/(?:footnotes|endnotes)\.xml$/i.test(name) &&
      name !== 'word/glossary/document.xml'
    )
      continue
    const xml = await entry.async('string')
    const cleaned = cleanMoveRangeMarkers(xml)
    if (cleaned.removed > 0) zip.file(name, cleaned.xml, { date: entry.date })
  }
}

/**
 * Strict final-package scrub. It runs after generated and copy-through parts
 * have been assembled, so headers, footers, notes, glossary and people data all
 * receive the same namespace-aware treatment. Custom XML/properties and binary
 * parts are deliberately untouched.
 */
async function scrubPersonalMetadata(zip: JSZip): Promise<void> {
  for (const [name, entry] of Object.entries(zip.files)) {
    if (entry.dir || !/\.xml$/i.test(name)) continue
    const isCustomData = name.startsWith('customXml/') || name === 'docProps/custom.xml'
    const isCore = name === CORE_PROPS_PATH
    const isApp = name === 'docProps/app.xml'
    const isPeople = name === 'word/people.xml'
    if (isCustomData) continue

    const original = await entry.async('string')
    let scrubbed = scrubWordprocessingMetadata(original)
    if (isCore) {
      scrubbed = clearQualifiedElements(scrubbed, [DUBLIN_CORE_NAMESPACE], ['creator'])
      scrubbed = clearQualifiedElements(scrubbed, [CORE_PROPERTIES_NAMESPACE], ['lastModifiedBy'])
    }
    if (isApp) {
      scrubbed = clearQualifiedElements(scrubbed, EXTENDED_PROPERTIES_NAMESPACES, [
        'Manager',
        'Company',
      ])
    }
    if (isPeople) scrubbed = scrubPeopleMetadata(scrubbed)
    if (scrubbed !== original) zip.file(name, scrubbed, { date: entry.date })
  }
}

const COMMENTS_EXTENSIBLE_NAMESPACE = 'http://schemas.microsoft.com/office/word/2018/wordml/cex'

/** drop the qualified attributes of these namespaces' prefixes (elements stay) */
function removeQualifiedAttributes(
  xml: string,
  namespaces: readonly string[],
  localNames: readonly string[],
): string {
  const prefixes = namespacePrefixes(xml, namespaces).filter(Boolean)
  if (prefixes.length === 0) return xml
  const attribute = new RegExp(
    `\\s(?:${prefixes.map(regexEscape).join('|')}):(?:${localNames.map(regexEscape).join('|')})\\s*=\\s*(["'])[\\s\\S]*?\\1`,
    'g',
  )
  return mapXmlStartTags(xml, (tag) => tag.replace(attribute, ''))
}

/**
 * settings.xml removeDateAndTime: Word saves comments and tracked changes with no
 * w:date and no comment dateUtc while the flag is set. Only the attributes go;
 * a content control's <w:date> element stays.
 */
async function scrubCommentAndRevisionDates(zip: JSZip): Promise<void> {
  for (const [name, entry] of Object.entries(zip.files)) {
    if (entry.dir || !/^word\/.*\.xml$/i.test(name)) continue
    const original = await entry.async('string')
    let scrubbed = removeQualifiedAttributes(original, WORDPROCESSINGML_NAMESPACES, ['date'])
    scrubbed = removeQualifiedAttributes(scrubbed, [COMMENTS_EXTENSIBLE_NAMESPACE], ['dateUtc'])
    if (scrubbed !== original) zip.file(name, scrubbed, { date: entry.date })
  }
}

/** set or remove <w:titlePg/> ("different first page"), before w:docGrid per schema order */
/** drop a sectPr's header/footer reference of one variant (default also covers Word's odd and untyped) */
export function removeHfReference(
  sectXml: string,
  kind: 'header' | 'footer',
  variant: 'default' | 'first' | 'even',
): string {
  return sectXml.replace(new RegExp(`<w:${kind}Reference\\b[^>]*/>`, 'g'), (tag) => {
    // Quote-agnostic, like hfReferenceType / onOffTagIn: a single-quoted
    // w:type went unread here, so its undefined type matched isDefault and
    // unlinking the default took the first/even references with it.
    const m = /\bw:type=(?:"([^"]+)"|'([^']*)')/.exec(tag)
    const type = m?.[1] ?? m?.[2]
    const isDefault = type === undefined || type === 'default' || type === 'odd'
    return (variant === 'default' ? isDefault : type === variant) ? '' : tag
  })
}

/** set or remove an on/off settings flag at its CT_Settings position */
function applySettingsFlag(xml: string, tag: string, on: boolean): string {
  // Match the start tag and an optional paired end tag. Matching only the
  // self-closing form left a paired element in place, so switching the flag ON
  // then appended a second one and the output held both spellings of a
  // zero-or-one element, which is schema-invalid; switching it OFF did nothing
  // at all. A producer that writes <w:mirrorMargins></w:mirrorMargins> is legal.
  const out = xml.replace(new RegExp(`<${tag}(?=[\\s/>])[^>]*>(?:<\\/${tag}>)?`), '')
  if (!on) return out
  return insertSettingsChild(out, tag.slice(tag.indexOf(':') + 1), `<${tag}/>`)
}

/** set (or with null remove) a w:val settings element at its CT_Settings position */
function applySettingsVal(xml: string, localName: string, val: number | null): string {
  const tag = `w:${localName}`
  const out = xml.replace(new RegExp(`<${tag}(?=[\\s/>])[^>]*>(?:<\\/${tag}>)?`), '')
  return val === null ? out : insertSettingsChild(out, localName, `<${tag} w:val="${val}"/>`)
}

/**
 * Makes the document a mail-merge main document of that kind. A w:mailMerge
 * the part already has keeps its data source and only changes its kind; a new
 * one names no data source (the two children CT_MailMerge requires).
 */
function applyMailMergeMainType(xml: string, type: MailMergeMainType | null): string {
  if (type === null)
    return xml.replace(
      /<w:mailMerge(?=[\s/>])[^>]*\/>|<w:mailMerge(?=[\s>])[\s\S]*?<\/w:mailMerge>/,
      '',
    )
  const kind = `<w:mainDocumentType w:val="${type}"/>`
  const open = /<w:mailMerge(?=[\s>])[^>/]*>/.exec(xml)
  if (!open) {
    const bare = xml.replace(/<w:mailMerge(?=[\s/>])[^>]*\/>/, '')
    return insertSettingsChild(
      bare,
      'mailMerge',
      `<w:mailMerge>${kind}<w:dataType w:val="textFile"/></w:mailMerge>`,
    )
  }
  const at = open.index + open[0].length
  const close = xml.indexOf('</w:mailMerge>', at)
  const body = xml
    .slice(at, close)
    .replace(/<w:mainDocumentType(?=[\s/>])[^>]*>(?:<\/w:mainDocumentType>)?/, '')
  return xml.slice(0, at) + kind + body + xml.slice(close)
}

/** set or remove <w:evenAndOddHeaders/> at its CT_Settings position */
function applyEvenAndOddHeaders(xml: string, on: boolean): string {
  const out = xml.replace(/<w:evenAndOddHeaders(?=[\s/>])[^>]*>(?:<\/w:evenAndOddHeaders>)?/, '')
  return on ? insertSettingsChild(out, 'evenAndOddHeaders', '<w:evenAndOddHeaders/>') : out
}

/** Set, replace or remove <w:background> (must be the first child of w:document). */
function applyPageColor(documentXml: string, color: string | null): string {
  // Both spellings are valid OOXML: the background is written self-closing
  // (<w:background w:color="..."/>) or as an element pair carrying a VML fill
  // (<w:background ...><v:background .../></w:background>). Removing only the
  // self-closing form left the paired copy behind, so a save emitted two
  // w:background children; CT_Document admits one and Word then reports the
  // file as corrupt. Strip the pair whole, VML child included, and re-emit the
  // canonical self-closing form, for the same reason stripElement() does.
  let xml = documentXml.replace(
    /<w:background[^>]*\/>|<w:background[^>]*>[\s\S]*?<\/w:background>/g,
    '',
  )
  if (color) {
    xml = xml.replace(/(<w:document[^>]*>)/, `$1<w:background w:color="${escapeXmlAttr(color)}"/>`)
  }
  return xml
}

/**
 * Highest rIdN already present in a .rels part, or 1000 when the part is
 * absent (so a generated document starts well clear of Word's own ids).
 */
function maxRelId(relsXml: string | null): number {
  if (!relsXml) return 1000
  let max = 0
  for (const match of relsXml.matchAll(RELATIONSHIP_ID_NUMBER)) {
    const n = parseInt(match[2], 10)
    if (n > max) max = n
  }
  return max
}

function nextImageSeq(zip: JSZip): number {
  let max = 0
  for (const name of Object.keys(zip.files)) {
    const m = /^word\/media\/aidocs(\d+)\./.exec(name)
    if (m) max = Math.max(max, parseInt(m[1], 10))
  }
  return max + 1
}

/** Highest wp:docPr/@id already in the document, 0 when it holds no drawing. */
function maxDocPrId(documentXml: string): number {
  let max = 0
  // quote-agnostic: a writer that single-quotes its attributes still owns those ids
  for (const m of documentXml.matchAll(DRAWING_DOCPR_ID)) max = Math.max(max, parseInt(m[2], 10))
  return max
}

/**
 * Allocator handing out w:bookmarkStart/@w:id values for one save, seeded above
 * every id the part already holds. w:id is unique within the part, so a rebuilt
 * bookmark that reused an id already in use made Word pair the two bookmarks
 * wrongly and land a cross-reference on the wrong target.
 */
export function nextBookmarkIdAllocator(documentXml: string): (name: string) => number {
  let next = maxBookmarkId(documentXml) + 1
  return () => next++
}

/**
 * Marks the paragraph mark of a whole inserted/deleted paragraph: the record
 * rides `w:pPr/w:rPr` (`w:ins`/`w:del`, CT_ParaRPr's first elements), which
 * is the shape Word's own Compare writes and every reader resolves — accept
 * drops the paragraph, reject keeps it. An existing record of the same kind
 * is left alone.
 */
const RUN_TAG = /<(\/?)w:r(?=[\s>/])[^>]*?(\/?)>/g

/** one paragraph with no paragraph inside it */
export function isLoneParagraph(xml: string): boolean {
  return /^<w:p[\s/>]/.test(xml) && !/<w:p[\s/>]/.test(xml.slice(4))
}

/** each outermost run of a fragment between `open` and `close` */
export function wrapRuns(xml: string, open: string, close: string): string {
  let out = ''
  let kept = 0
  let depth = 0
  for (const tag of xml.matchAll(RUN_TAG)) {
    const closing = tag[1] === '/'
    if (tag[2] === '/' || (closing && depth === 0)) continue
    if (!closing && depth++ === 0) {
      out += xml.slice(kept, tag.index) + open
      kept = tag.index
    } else if (closing && --depth === 0) {
      const end = tag.index + tag[0].length
      out += xml.slice(kept, end) + close
      kept = end
    }
  }
  return out + xml.slice(kept)
}

export const revisionAttributes = (revision: RevisionInfo): string =>
  ` w:id="${escapeXmlAttr(revision.id ?? '0')}"` +
  ` w:author="${escapeXmlAttr(revision.author)}"` +
  (revision.date ? ` w:date="${escapeXmlAttr(revision.date)}"` : '') +
  (revision.dateUtc ? ` w16du:dateUtc="${escapeXmlAttr(revision.dateUtc)}"` : '')

export function markParagraphRevision(
  paragraphXml: string,
  kind: 'ins' | 'del',
  attrs: string,
): string {
  const record = `<w:${kind}${attrs}/>`
  const opened = paragraphXml.replace(/^<w:p((?:\s[^>]*)?)\/>/, '<w:p$1></w:p>')
  const open = opened.slice(0, opened.indexOf('>') + 1)
  const rest = opened.slice(open.length)
  const pPrAt = rest.search(/<w:pPr(?:\s|>|\/)/)
  const empty = pPrAt === -1 ? null : /^<w:pPr(?:\s[^>]*)?\/>/.exec(rest.slice(pPrAt))
  if (empty)
    return `${open}${rest.slice(0, pPrAt)}<w:pPr><w:rPr>${record}</w:rPr></w:pPr>${rest.slice(pPrAt + empty[0].length)}`
  if (pPrAt !== -1) {
    // already marked: a redline saved again must not grow a second record
    const marked = new RegExp(`<w:rPr[\\s>]((?:(?!</w:rPr>)[\\s\\S])*)<w:${kind}[\\s/]`).test(rest)
    if (marked) return paragraphXml
  }
  if (pPrAt === -1) {
    return `${open}<w:pPr><w:rPr>${record}</w:rPr></w:pPr>${rest}`
  }
  const rPrAt = rest.indexOf('<w:rPr', pPrAt)
  const pPrCloseAt = rest.indexOf('</w:pPr>', pPrAt)
  if (rPrAt !== -1 && (pPrCloseAt === -1 || rPrAt < pPrCloseAt)) {
    // CT_ParaRPr order: w:ins/w:del come first
    const rPrOpenEnd = rest.indexOf('>', rPrAt) + 1
    if (rest[rPrOpenEnd - 2] === '/')
      return `${open}${rest.slice(0, rPrOpenEnd - 2)}>${record}</w:rPr>${rest.slice(rPrOpenEnd)}`
    // and w:ins before w:del
    const ins = kind === 'del' ? /^<w:ins\b[^>]*>/.exec(rest.slice(rPrOpenEnd))?.[0] : undefined
    const at = rPrOpenEnd + (ins?.length ?? 0)
    return open + rest.slice(0, at) + record + rest.slice(at)
  }
  // no rPr yet: it goes before a pPrChange if one is there (CT_PPr order),
  // else right before the pPr closes
  const changeAt = rest.indexOf('<w:pPrChange', pPrAt)
  const at = changeAt !== -1 && (pPrCloseAt === -1 || changeAt < pPrCloseAt) ? changeAt : pPrCloseAt
  if (at === -1) return `${open}<w:pPr><w:rPr>${record}</w:rPr></w:pPr>${rest}`
  return open + rest.slice(0, at) + `<w:rPr>${record}</w:rPr>` + rest.slice(at)
}

/**
 * Revision w:id must be unique across every annotation; Word keeps one counter
 * for the whole package, so the seed sits above every id in every story part,
 * not only document.xml.
 */
function nextRevisionIdAllocator(partsXml: string[], floor = 0): () => string {
  let next = Math.max(9001, floor)
  for (const xml of partsXml)
    for (const m of xml.matchAll(/\bw:id\s*=\s*["'](\d+)["']/g))
      next = Math.max(next, parseInt(m[1], 10) + 1)
  return () => String(next++)
}

const STORY_PART_RE = /^word\/(?:header|footer|footnotes|endnotes|comments)\d*\.xml$/

function storyPartsXml(zip: JSZip): Promise<string[]> {
  return Promise.all(zip.file(STORY_PART_RE).map((f) => f.async('string')))
}

/** editor-recorded row/cell revisions leave w:id empty; the save mints one here */
function fillRevisionIds(xml: string, allocate: () => string): string {
  return xml.replace(
    /(<w:(?:ins|del|cellIns|cellDel)\b[^>]*?\sw:id=)""/g,
    (_, head) => `${head}"${allocate()}"`,
  )
}

const RANGE_BOOKMARK = /<w:bookmark(Start|End) w:id="" w:name="([^"]*)"\/>/g

/**
 * The ends of range bookmarks (Run.rangeMark) are written without an id: each
 * pair takes one above every id of the part. An end left without its other
 * end, or a second start of a name, is dropped.
 */
export function pairRangeBookmarks(documentXml: string): string {
  if (!documentXml.includes('w:id="" w:name="')) return documentXml
  const open = new Map<string, number>()
  const paired = new Map<string, number>()
  let next = maxBookmarkId(documentXml) + 1
  for (const m of documentXml.matchAll(RANGE_BOOKMARK)) {
    const name = m[2]!
    if (m[1] === 'Start') {
      if (!open.has(name) && !paired.has(name)) open.set(name, m.index)
    } else if (open.has(name) && !paired.has(name)) paired.set(name, next++)
  }
  const seen = new Set<string>()
  return documentXml.replace(RANGE_BOOKMARK, (_tag, kind: string, name: string) => {
    const id = paired.get(name)
    const key = `${kind}:${name}`
    if (id === undefined || seen.has(key)) return ''
    seen.add(key)
    return kind === 'Start'
      ? `<w:bookmarkStart w:id="${id}" w:name="${name}"/>`
      : `<w:bookmarkEnd w:id="${id}"/>`
  })
}

/** Highest w:bookmarkStart/@w:id in the document, 0 when it holds no bookmark. */
function maxBookmarkId(documentXml: string): number {
  let max = 0
  // quote-agnostic, and the end tag carries the same id as its start
  for (const m of documentXml.matchAll(BOOKMARK_ID)) max = Math.max(max, parseInt(m[2], 10))
  return max
}

/**
 * Seed for the docPr sequence counter, which new pictures pre-increment to mint
 * `DOCPR_ID_BASE + ++docPrSeq`. The media count says nothing about the ids the
 * original producer used: seeded from it alone, a document with no GenOffice
 * media always started at the base, so a save that inserted one picture next to
 * an existing <wp:docPr id="9002"> emitted a second id 9002, and Word flags the
 * duplicate drawing id for repair. Start above both floors instead.
 */
function nextDocPrSeq(zip: JSZip, documentXml: string): number {
  return Math.max(nextImageSeq(zip), maxDocPrId(documentXml) - DOCPR_ID_BASE)
}

/**
 * Re-point a drawing paragraph's first <a:blip> at a new image relationship
 * (external r:link becomes embedded) and drop a stale <a:srcRect> crop — the
 * editor shows the full image, so a Word-authored crop window applied to the
 * swapped bytes would show an arbitrary region.
 */
const SVG_BLIP_EMBED = /(<\w+:svgBlip\b[^>]*r:embed=")[^"]*(")/

export function retargetImageBlip(xml: string, rId: string, svgRId?: string): string {
  const blip = /<a:blip\b[^>]*\/?>/.exec(xml)
  if (!blip) return xml
  let tag = blip[0]
  // Word "insert and link" pictures carry both attributes: a surviving r:link
  // would let Word refresh from the old external file, discarding the swap
  if (/r:embed="/.test(tag))
    tag = tag.replace(/r:embed="[^"]*"/, `r:embed="${rId}"`).replace(/\s+r:link="[^"]*"/, '')
  else if (/r:link="/.test(tag)) tag = tag.replace(/r:link="[^"]*"/, `r:embed="${rId}"`)
  else tag = tag.replace(/<a:blip\b/, `<a:blip r:embed="${rId}"`)
  const out = (xml.slice(0, blip.index) + tag + xml.slice(blip.index + blip[0].length))
    .replace(/<a:srcRect\b[^>]*?(?:\/>|>\s*<\/a:srcRect>)/, '')
    // A non-default fill window would clip the swapped bytes the same way a
    // crop would — reset it (the editor clears its imageFillRect in step)
    .replace(/<a:fillRect\b[^>]+\/>/, '<a:fillRect/>')
  if (svgRId) {
    if (SVG_BLIP_EMBED.test(out)) return out.replace(SVG_BLIP_EMBED, `$1${svgRId}$2`)
    // a bitmap picture that now is drawn from a vector: the blip gains the extension
    const at = out.indexOf(tag, blip.index)
    const after = at + tag.length
    if (tag.endsWith('/>'))
      return `${out.slice(0, after - 2)}><a:extLst>${svgBlipExt(svgRId)}</a:extLst></a:blip>${out.slice(after)}`
    const close = out.indexOf('</a:blip>', after)
    if (close < 0) return out
    const inner = out.slice(after, close)
    const list = inner.lastIndexOf('</a:extLst>')
    return list >= 0
      ? out.slice(0, after + list) + svgBlipExt(svgRId) + out.slice(after + list)
      : `${out.slice(0, close)}<a:extLst>${svgBlipExt(svgRId)}</a:extLst>${out.slice(close)}`
  }
  return (
    out
      // A raster replacement: Word prefers a leftover Office-2016 <asvg:svgBlip>
      // extension over the retargeted r:embed — drop the extension
      .replace(/<a:ext\b[^>]*>\s*<\w+:svgBlip\b[\s\S]*?<\/a:ext>/, '')
      .replace(/<a:extLst>\s*<\/a:extLst>/, '')
  )
}
