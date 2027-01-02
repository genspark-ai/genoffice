// one definition, in the package both carriers and both apps can reach
export { REDACT_EL, REDACT_NS, REDACT_PREFIX } from '@genoffice/agent-core/redact-range'
export * from './types'
export {
  deobfuscateOdttf,
  isSfnt,
  parseFontTable,
  readEmbeddedFonts,
  sfntCodePoints,
  sfntLineMetrics,
} from './font-table'
export { decodeEntities } from './parse-xml-text'
export { sdtCheckboxGlyphs, sdtCheckboxIsChecked } from './checkbox-control'
export {
  buildContentControlXml,
  isContentControlLock,
  nextContentControlId,
  CONTENT_CONTROL_LOCKS,
  type ContentControlLock,
  type ContentControlShell,
  type ContentControlSpec,
} from './content-control'
export { reconcileGridColumns } from './table-widths'
export {
  effectiveCellBorders,
  effectiveCellFill,
  styledCell,
  type StyledCell,
  type StyledCellAt,
} from './table-style-cells'
export {
  parseDocx,
  paraCsFormat,
  styleRunFormat,
  type ParseExtras,
  type ParseOptions,
} from './parse'
export {
  compareOperands,
  conditionHolds,
  controlEffect,
  ifBranch,
  mergeBlockTree,
  mergeDataFromRows,
  mergeFieldInstruction,
  mergeFieldName,
  mergeFieldSwitches,
  mergeFieldText,
  mergeOutputFileName,
  mergeRecords,
  placeholderText,
  splitInstruction,
  valueOf,
  type ControlEffect,
  type MergeCursorState,
  type MergeData,
  type MergeFieldSwitches,
  type MergeRecord,
} from './mail-merge'
export { assertZipInflatesWithinLimits, assertZipWithinLimits, DOCX_ZIP_LIMITS } from './zip-load'
export { LAZY_MEDIA_SCHEME, isLazyMediaPart, lazyMediaUrl, parseLazyMediaUrl } from './lazy-media'
export {
  croppedPixelRect,
  planMediaReduction,
  rasterInfo,
  reducedPixelSize,
  replaceDocxParts,
  type MediaCrop,
  type MediaKeepReason,
  type MediaReductionPlan,
  type MediaReductionTarget,
  type RasterInfo,
  type RasterMime,
} from './media-reduce'
export { tiffToDataUrlAsync } from './tiff'
export { pictureCropOf, type PictureCrop } from './picture-crop'
export {
  KCM_ALT,
  KCM_COMMAND,
  KCM_CONTROL,
  KCM_SHIFT,
  readKeymaps,
  writeKeymaps,
  type KeymapEntry,
} from './key-customizations'
export { setAltChunkHtmlConverter, type AltChunkHtmlConverter } from './alt-chunk'
export { tocLevelOf } from './parse-fields'
export { readEquationNumberField } from './equation-number-fields'
export {
  bookmarkNamesOf,
  EMPTY_EA_THEME_FONT,
  mergeStyleBorders,
  rawPPrOf,
  shdPatternDisplay,
  themeLangEaSlotFont,
} from './parse-props'
export {
  APP_PROPERTIES_PATH,
  APP_PROPERTY_KEYS,
  CORE_PROPERTIES_PATH,
  CORE_PROPERTY_KEYS,
  NEW_DOCUMENT_APPLICATION,
  NEW_DOCUMENT_APP_VERSION,
  NEW_DOCUMENT_TEMPLATE,
  applyPropertyChanges,
  customPropertyKind,
  emptyDocumentProperties,
  newDocumentAppPropertiesXml,
  newDocumentCorePropertiesXml,
  parseAppPropertiesXml,
  parseCorePropertiesXml,
  parseCustomPropertiesXml,
  parseCustomPropertyTypesXml,
  parsePropertyChanges,
  patchAppPropertiesXml,
  patchCorePropertiesXml,
  patchCustomPropertiesXml,
  readDocumentProperties,
  w3cdtfStamp,
  type CustomPropertyKind,
  type DocumentProperties,
  type PropertyChanges,
  type PropertyValue,
} from './doc-properties'
export {
  pairRangeBookmarks,
  retargetImageBlip,
  saveDocx,
  findChartWorkbookPath,
  missingHeadingLevels,
  nextBookmarkIdAllocator,
  readDocxPartBase64,
  type SaveBlock,
  type SaveOptions,
  type StyleUpsert,
  type ParsedDocFull,
} from './patch'
export {
  REMOVE_PARTS_KINDS,
  applyRemoveParts,
  planRemoveParts,
  removePartsRefusalMessage,
  removePartsRefusalMessageFor,
  type RemovePartsKind,
  type RemovePartsOptions,
  type RemovePartsPlan,
  type RemovedPartBinding,
} from './remove-parts'
export {
  seqFieldsOfXml,
  parseSeqInstruction,
  rewriteSeqResultsXml,
  unreliableSeqLabels,
  SeqCounter,
  NUMBERING_FIELD,
  STYLEREF_NOT_FOUND,
  numberingEventsOfXml,
  parseStyleRefInstruction,
  styleRefResult,
  type NumberingEvent,
  type StyleRefInstruction,
  type StyleRefSurroundings,
  type StyledParagraph,
  type SeqInstruction,
  type XmlSeqField,
} from './seq-fields'
export {
  captionNumberingOfXml,
  setCaptionNumberingXml,
  type CaptionNumbering,
} from './caption-numbering'
export { anchorWrapOf, sideAtOffset } from './anchor-wrap'
export {
  TABLE_HEADER_FILL,
  applyImageWrap,
  applyImageZOrder,
  anchorFramesOf,
  setAnchorWrapDistances,
  swapAnchorWrap,
  applyShapeWrapAt,
  applyShapeZOrderAt,
  moveShapeAnchorAt,
  type ShapeAnchorMove,
  type ShapeDrawingLocation,
  buildAnchoredTextboxParagraphXml,
  buildShapeParagraphXml,
  NEW_SHAPE_OUTLINE_EMU,
  buildTextboxParagraphXml,
  buildWordArtParagraphXml,
  type AnchoredTextboxOptions,
  type TextboxContentParagraph,
  generateCaptionXml,
  formatSeqNumber,
  SEQ_NUMBER_FORMATS,
  type SeqNumberFormat,
  type CaptionOptions,
  generateIndexFieldXml,
  generateParagraphXml,
  mergeRPrModel,
  generateTableModelXml,
  generateTableXml,
  generateTocFieldXml,
  generateTableOfFiguresFieldXml,
  generateTableOfAuthoritiesFieldXml,
  generateRubyXml,
  setRubyReadingXml,
  setRubyBaseXml,
  setRubyAlignXml,
  rubyAlignOf,
  rubyReadingStyleOf,
  setRubyReadingStyleXml,
  type RubyReadingStyle,
  RUBY_ALIGNS,
  type RubyAlign,
  mergePPrFormat,
  setPPrChange,
  stripPPrChange,
  paraMarkRevisionXml,
  setParaMarkRevision,
  stripParaMarkRevision,
  resolveParaMarkRPrChange,
  paraMarkColor,
  stripParaMarkColor,
  patchFieldParagraphXml,
  patchFieldTablePageXml,
  generateFieldTableXml,
  type FieldTableLayout,
  type FieldTableLeader,
  type FieldTableLine,
  type FieldTablePageRun,
  patchImageParagraphXml,
  patchMathTokens,
  patchTableCellTexts,
  patchTextboxHeights,
  patchTextboxParas,
  textboxParaTexts,
  patchTextboxSizes,
  patchShapeStyles,
  type ShapeStylePatch,
  patchDrawingExtent,
  buildLineParagraphXml,
  LINE_KINDS,
  type TextboxSizePatch,
  type CellParaPatch,
  type CellTextsPatch,
  type FieldTextPatch,
  type GenerateContext,
  type ImagePatch,
  type TextboxParaPatch,
  type TextboxParasPatchSet,
  inlinePictureDrawingXml,
  resizeInlinePictureXml,
  setPictureCrop,
  NEW_PICTURE_SVG_SUFFIX,
  NEW_PICTURE_TOKEN_PREFIX,
  type InlinePictureXmlOptions,
  type TableGenOptions,
  type TocEntry,
} from './generate'
export { ENCLOSURES, eqLayoutOf } from './eq-field'
export {
  fieldInstructionOfXml,
  fieldSwitchArg,
  formatFieldInstruction,
  parseFieldInstruction,
  withFieldSwitch,
  type FieldInstruction,
  type FieldSwitch,
} from './field-switches'
export {
  groupAnchoredDrawings,
  maxDrawingId,
  regroupDrawings,
  splitGroupParagraph,
  ungroupAnchoredDrawing,
  type DrawingGroup,
  type GroupMember,
  type SplitGroupParagraph,
  type GroupCorner,
  type UngroupedMember,
} from './group-drawings'
export {
  buildChartPartXml,
  scatterXValues,
  buildChartWorkbookXlsxBase64,
  patchChartWorkbookXlsxBase64,
  parseChartPartXml,
  patchChartPartXml,
  lumHex,
  colLetter,
  CHART_WORKBOOK_REL_TYPE,
  type ChartPatch,
  type ChartSeriesPatch,
} from './chart'
export {
  latexToOmml,
  mathParagraphXml,
  mathTokensOf,
  ommlFragmentsOf,
  ommlToLatex,
  ommlToMathML,
} from './math'
export { extractEquationNativeStream, isMathTypeProgId, mtefToOmml, oleBytesToOmml } from './mtef'
export {
  DEFAULT_MATH_BREAKS,
  DEFAULT_MATH_PR,
  readMathPr,
  type MathJc,
  type MathLimLoc,
  type MathLimits,
  type MathPr,
  type MathPrEdit,
} from './math-pr'
export { turnedBoxOf } from './picture-turn'
export {
  patchHfPicturesXml,
  patchHfPictureAlignXml,
  patchRunPictureXml,
  runPictureAltOf,
  setRunPictureAlt,
  type RunPictureGeometry,
} from './run-picture'
export {
  pictureHyperlinkOf,
  pictureHyperlinkToken,
  samePictureHyperlink,
  setPictureHyperlink,
  type PictureHyperlink,
} from './picture-hyperlink'
export { scanBody, type BodyElement, type BodyScan } from './scan'
export {
  BLANK_BULLET_NUM_ID,
  BLANK_ORDERED_NUM_ID,
  BLANK_STYLES_BY_NAME,
  BLANK_STYLE_ON_TOGGLES_BY_ID,
  buildBlankDocx,
  customLevelFromNumberingLevel,
  customLevelXml,
  mergeLevelXml,
  numberingLevelFromCustom,
  paperSizeForLocale,
  paperSizeForRegion,
  type BlankDocxOptions,
  type BlankPaperSize,
  type BlankStyleToggles,
  type CustomNumberingLevel,
} from './blank'
export {
  BUILT_IN_TABLE_NORMAL_XML,
  BUILT_IN_TABLE_STYLES,
  builtInTableStyle,
  type BuiltInTableStyle,
  type BuiltInTableStyleGroup,
} from './builtin-table-styles'
export { builtInTableStyleInfos } from './builtin-table-style-infos'
export {
  DEFAULT_SECTION,
  applySectionSettings,
  defaultSectPrXml,
  DEFAULT_LINE_PITCH_TWIPS,
  applyPageNumType,
  applySectionStartType,
  applyTitlePg,
  sectionFromSectPr,
  readPageColor,
  readSections,
  readSectionSettings,
  sectionSettingsFromXml,
  gutterSide,
  pageBordersXml,
  LINE_BORDER_VALS,
  notePropsFromXml,
  xmlFlagOn,
} from './section'
export { nextNoteId, parseNoteSeparator, parseNotesXml, type NoteKind } from './notes'
export {
  isPictureWatermark,
  pictureWatermarkPreviewImage,
  textWatermarkPreviewImage,
  textWatermarkBoxPt,
  readPictureWatermark,
  readWatermarkText,
  type PictureWatermarkInfo,
  type PictureWatermarkSpec,
  type Watermark,
  type WatermarkSpec,
} from './watermark'
export {
  builtInHeadingStyleUpsert,
  builtInQuickStyleInfos,
  builtInQuickStyleUpsert,
} from './builtin-quick-styles'
export {
  BUILT_IN_HF_TAB_STOPS,
  mergeStyleXml,
  mergeDefaultFontsXml,
  type DefaultFonts,
  pendingHeadingLevel,
  type StyleHeadingInfo,
  type StyleParaProps,
  type StyleRunProps,
  upsertStyleXml,
} from './style-upsert'
export {
  customStyleSetUpserts,
  listStylesXml,
  readDocxStylesXml,
  STYLE_SET_IDS,
  styleCopyUpserts,
  styleRestoreUpserts,
  styleSetUpserts,
  styleSetXmlOf,
  writeDocxStyles,
  type OrganizerStyle,
  type StyleSetId,
} from './style-organizer'
export {
  INK_NAME_PREFIX,
  anchoredInkRunXml,
  findInkRuns,
  injectInkRunsIntoParagraph,
  stripInkRuns,
} from './ink'
export {
  bibliographyEntries,
  bibliographyFieldXml,
  citationFieldOf,
  citationInstruction,
  citationStyleOfXml,
  citationText,
  CITATION_STYLES,
  formatCitation,
  parseSourcesXml,
  sourceAuthors,
  type CitationSegment,
  type CitationStyleId,
} from './sources'
export { parseZoteroDocumentDataXml, patchZoteroDocumentDataXml } from './zotero-doc-props'
export {
  DEFAULT_THEME_COLORS,
  editedThemeXml,
  readThemeColors,
  readThemeFonts,
  resolveThemeColor,
  type ThemeFormat,
} from './theme'
export {
  boxFitsText,
  glowPresetColor,
  placeWrappedBox,
  textColumnEmu,
} from './parse-drawing-geometry'
export { OFFICE_THEMES, OFFICE_THEME_COLORS, OFFICE_THEME_FONTS } from './office-themes-data'
export {
  buildThmx,
  readDocxThemeXml,
  readThemeFileXml,
  themeOfXml,
  themeXmlOf,
  type ThemeFileTheme,
} from './theme-file'
export {
  DEFAULT_SPIN_COUNT,
  MAX_SPIN_COUNT,
  hashProtectionPassword,
  resolveSpinCount,
  verifyProtectionPassword,
} from './protection'
export {
  decodeSymbolChar,
  decodeSymbolText,
  isSymbolFont,
  symbolGlyph,
  symbolPuaChar,
  toSymbolPua,
} from './symbol-fonts'
export {
  type BulletSubstitute,
  substituteBullet,
  markerFallbackFace,
  SEGOE_UI_SYMBOL_RE,
  computeListMarkerInfos,
  computeListMarkers,
  computeListNumberSites,
  computeListValues,
  customEnumItems,
  formatNumber,
  markerTabAdvance,
  paragraphNumberText,
  type ListItemRef,
  type ListMarkerInfo,
  type ListNumberSite,
  type ParagraphNumberContext,
} from './list-markers'
export { fieldNumberText, isFieldNumberFormat } from './field-number-format'
export { docxWithBody, unlinkFieldsXml } from './unlink-fields'
export { injectIntoParagraph } from './perm-ranges'
export { elementXml } from './xml-utils'

export {
  previewFontSettings,
  previewTheme,
  readDocxThemeFormat,
  themedDocxBytes,
  type ThemeEdit,
} from './font-settings'
export {
  replaceFontsInDocx,
  replaceFontsXml,
  writeFontConversions,
  type WrittenFontConversion,
} from './font-replace'
export {
  applyRevisionResolutions,
  applyTrackedChangesXml,
  cleanMoveRangeMarkers,
  countTrackedChangesXml,
  isWhollyDeletedParagraph,
  dropStoryOwnedRecords,
  readPropChangeXml,
  readTrackedChangeRecords,
  resolvePropChangeXml,
  type PropChangeRecord,
  type RevisionResolution,
  type RevisionXmlFilter,
  type RevisionXmlMode,
  type CellParagraphPropertiesPatch,
  type RevisionXmlResult,
  type RevisionXmlType,
  type TrackedChangeRecord,
  liveTextOfDeletedBlock,
} from './revision-xml'
export { findReplaceStoryXml, type StoryFindReplaceResult } from './story-find-replace'
export {
  mapParagraphText,
  type ParagraphTextEdit,
  type ParagraphTextMap,
  type ParagraphTextPiece,
} from './paragraph-text-map'
export {
  resolveParagraphProps,
  resolveCtxOf,
  resolveParagraphPropsXml,
  resolveRunProps,
  unstatedParaSpacing,
  shadowCompare,
  type EffectivePPr,
  type EffectiveRPr,
  type PropSource,
  type ResolveCompat,
  type ResolveCtx,
  type ResolveDiff,
  type TableCond,
} from './resolve-props'
export {
  alignTexts,
  compareBlocks,
  compareDocuments,
  DEFAULT_COMPARE_AUTHOR,
  DEFAULT_COMPARE_SETTINGS,
  diffText,
  diffTrackedText,
  type TextAlignment,
  type TextChunk,
  type TrackedState,
  type CompareGranularity,
  type CompareIgnore,
  type CompareOptions,
  type CompareResult,
  type CompareSettings,
  type CompareSummary,
  type TextCompareIgnore,
} from './compare'
export {
  hasTrackedRevisions,
  labelUnattributedRevisions,
  labelUnattributedRevisionsXml,
} from './revision-label'
export { keepsHangulKanaSingle } from './parse-block-passes'
export {
  charClass,
  isCjkLetterChar,
  isDoubleByteChar,
  isEastAsianChar,
  isEastAsianLangTag,
  isHangulChar,
  isLatinAlnumChar,
  textHasEastAsian,
  textHasHangulChars,
  type CharClass,
} from './char-class'
export * from './table-width-thresholds'
export {
  docxAsTemplate,
  templateAsDocx,
  templateThumbnail,
  withTemplateThumbnail,
} from './template'
export { carriableBlockXml, carriableSectionBreakXml, docxRootNamespaces } from './carry-block'
export { docxBookmarkNames, docxBookmarkRange, type BookmarkRange } from './bookmark-range'
export { docxAutoTextBody, docxAutoTextEntries, type GlossaryAutoText } from './glossary-autotext'
export { buildChartexPartXml } from './chartex-build'
export { rebuildChartPart } from './chart-rebuild'
export {
  REL_SIZE_FROM_H,
  REL_SIZE_FROM_V,
  drawingRelSizeOf,
  relSizeBaseTwips,
  relSizeTwips,
  type DrawingRelSize,
  type RelSize,
  type RelSizeFrom,
} from './relative-size'
export {
  LINK_FIELD_RE,
  blockLinkFields,
  breakBlockLinkField,
  applyLinkFieldEdits,
  editBlockLinkField,
  editedBlockLinkFields,
  includeTextInstruction,
  isWordDocumentLink,
  LINK_SOURCE_PREFIX,
  linkResultIsPlain,
  parseLinkInstruction,
  wordLinkInstruction,
  pendingPictureLink,
  pictureLinkToken,
  withLinkAutomatic,
  withLinkSource,
  withPictureLink,
  type BlockLinkField,
  type LinkFieldEdit,
  type LinkFieldEdits,
  type LinkFieldInfo,
  type LinkFieldKind,
} from './link-fields'
export {
  dropPictureParagraphRevision,
  pictureParagraphRevision,
  type PictureParagraphRevision,
} from './picture-paragraph-revision'
export { hfLineSlots } from './hf-source'
