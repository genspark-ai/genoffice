/**
 * pptx-engine top-level API.
 *
 * Phase 1 scope: openPptx (parsing) + savePptx's "no changes = byte identical"
 * path (proving fidelity). Element-level patch regeneration is left for Phase 3.
 */
import { dropSlideFromCustomShows, parseCustomShows } from './custom-shows'
import { readShowSetup, setShowSetup } from './show-setup'
import { isLockedXml, patchAspectLockXml, patchLockXml } from './object-lock'
import { stripRedactExt, syncRedactExt } from './redaction-xml'
import JSZip from 'jszip'
import { PackageArchive, relsPathFor, resolveTarget, type Relationship } from './zip'
import { withThumbnailParts } from './thumbnail'
import { eaScriptOfLang, parseClrMap, parseTheme, themeWithOverride, type Theme } from './theme'
import {
  ownDiagramShapes,
  resolveDiagramColor,
  parseSlide,
  parseDecorations,
  parseBackground,
  sliceGroupChildXmls,
  unheldGroupBlocks,
  isMathChoiceBlock,
  isMemberBlock,
  isObjectBlock,
  CJK_RE,
  type ParseContext,
} from './parse'
import {
  parsePlaceholderMap,
  parseMasterTextStyles,
  parseDefaultTextStyle,
  type TextStyleLevels,
} from './placeholder'
import { isPresetShapeType } from './preset-shape-types'
import {
  hasImageEffects,
  keepsOtherImageEffects,
  patchPictureXml,
  type PictureBackFill,
  type PictureImageEffects,
  type PictureOutline,
  type PictureXmlPatch,
} from './picture-format'
import { custGeomXml, parseCustGeom, validCustGeomPath, type CustGeomPath } from './custgeom'
import { nextSlideId } from './slide-ids'
import {
  alternateContentBranches,
  wrapMathAnchor,
  generateParagraphXml,
  patchElementFill,
  patchElementPPr,
  patchElementStroke,
  patchElementXfrm,
  patchPictureSrcRect,
  copySlideTransitionXml,
  patchSlideAdvanceOnClickXml,
  patchSlideAdvanceTimeXml,
  patchSlideBackgroundXml,
  patchSlideHiddenXml,
  patchSlideShowMasterSpXml,
  patchSlideTransitionDurationXml,
  patchSlideTransitionVariantXml,
  patchSlideTransitionXml,
  patchTextElementXml,
  rebuildTxBody,
  keepFieldParagraphProps,
  readSlideAdvanceOnClickXml,
  readSlideAdvanceTimeXml,
  readSlideHiddenXml,
  readSlideTransitionDurationXml,
  readSlideTransitionVariantXml,
  readSlideTransitionXml,
  removeSlideBackgroundXml,
  topLevelChildren,
  type FillPatch,
  type GradientFillPatch,
  type SlideTransitionKind,
  type SlideTransitionVariant,
  type StrokePatch,
} from './generate'
import {
  LINKABLE_SCHEME_SLOTS,
  schemeClrNodeXml,
  themeShadeMods,
  type SchemeColorSpec,
} from './scheme-color'
import {
  GLOW_SAT_MOD,
  has3dPatch,
  patch3dXml,
  patchEffectLstInner,
  patchScene3dModel,
  type EffectLstPatch,
  type ReflectionPatch,
  type Rot3d,
  type ShadowPatch,
  type Shape3dPatch,
} from './effects-xml'
import {
  buildTableXml,
  nextCNvPrId,
  buildGrpSpXml,
  calcBoundingBox,
  addImageMediaAndRel,
  addSlideMediaRel,
  isSupportedImageExt,
  deleteElement,
  type NewTableOptions,
} from './insert'
import { BLANK_SLIDE_XML } from './blank'
import { escapeXmlAttr, hasContentTypeOverride, maxRelationshipIdNumber } from './xml-utils'
import { cNvPrIdsInXml, dropMediaEffects, elementSpid, pruneTimingForSpids } from './animation'
import { stripStaleEmbeddedFonts } from './embedded-fonts'
import { pruneDanglingContentTypeOverrides } from './resource-cleanup'
import { placeConnectorsGluedTo, unglueConnectorsFrom } from './connector-follow'
import { patchObjectBlock } from './member-block'
import { canGroupElement, ensureCreationId, matchesElementRef } from './identity'
import { isMasterPartPath, listMasterParts, parseMasterPart, partTheme } from './master-edit'
import type {
  EmuRect,
  Fill,
  Paragraph,
  TextRun,
  PPrDirty,
  SlideDeck,
  Slide,
  SlideElement,
  TableElement,
  TextElement,
  ChartElement,
  GroupElement,
  PictureElement,
  PictureSrcRect,
  Stroke,
  Scene3D,
  ShadowEffect,
  GlowEffect,
  ReflectionEffect,
} from './types'
import { patchTableStyleXml, ensureTableStyleXml, type TableStyleEdit } from './table-edit'
import { splitTableCellsXml } from './table-split'
import { clearTcText, tableStructureXml, type TableStructureOp } from './table-structure'
import type { ChartBarShape } from './chart'
import {
  CHART_REL_TYPE,
  buildChartSpaceXml,
  cloneChartPart,
  cloneSlideChartParts,
  isBar3DKind,
  isChartRelType,
  isChartexKind,
  retargetRelationshipTarget,
  writeChartWorkbook,
  type ChartLabelSpec,
  type ChartPlotSpec,
  type NewChartKind,
  type NewChartOptions,
} from './chart-insert'
export {
  chartLabelSpec,
  comboSubKind,
  isAreaColumnCombo,
  lineSubKind,
  scatterSubKind,
} from './chart-subkind'
import {
  chartHasLabels,
  chartLabelSpec,
  comboSubKind,
  isAreaColumnCombo,
  lineSubKind,
  scatterSubKind,
} from './chart-subkind'
import { bubbleSizeHeaderRefs, workbookCellTexts } from './chart-workbook-read'
import { buildChartexPartXml, CHARTEX_REL_TYPE } from './chartex-build'
import { parseLayoutPlaceholders, placeholderSpXml, prepareInsertSlideWithLayout } from './layout'
import {
  chooseLayout,
  collectPart,
  collectSlideBundle,
  importClipboardParts,
  importSlideParts,
  importSourceLayout,
  materializeSlideBundle,
  type SlideBundle,
  type SlideBundleRel,
} from './slide-transfer'
import { moveSlide } from './sections'
import { MODEL3D_REL_TYPE, syncModel3dFrame } from './model3d'
import { INK_REL_TYPE, syncInkFrame } from './ink'
import {
  cleanupDeletedElementResources,
  cleanupSupersededSlideResources,
  removePartWithOwnedResources,
} from './resource-cleanup'
import { foreignPictureSlots } from './dgm-foreign-pres'
import { cloneDiagramPart, cloneSlideDiagramParts, diagramPaths, relTarget } from './dgm-write'
import { appendRelationship } from './part-registry'
import {
  DGM_LAYOUT_VERSION,
  dgmDrawingRelId,
  ownDgmLayoutVersion,
  readDgmItems as readDiagramItems,
} from './dgm-model'
import { layDiagramOut } from './dgm-nodes'
import { DGM_PART_KINDS, DGM_REL_TYPES } from './dgm-parts'

export * from './types'
export { ommlToText } from './omml-text'
export {
  REDACT_EXT_URI,
  hasRedactExtIn,
  readRedactLabel,
  redactExtXml,
  setRedactExt,
  stripRedactExt,
  syncRedactExt,
} from './redaction-xml'
export { cleanupSupersededSlideResources }
export {
  addDiagram,
  convertTextToDiagram,
  diagramLook,
  realDiagramLayout,
  sameColor,
  setDiagramFormat,
  setDiagramItems,
  type DiagramFormatPatch,
  type DiagramLook,
  type NewDiagramOptions,
} from './dgm-write'
export { diagramPictureAt, setDiagramPicture } from './dgm-picture-edit'
export { readDgmPictures } from './dgm-picture-fill'
export {
  convertDiagramToShapes,
  convertDiagramToText,
  DGM_ACCENTS,
  diagramAccent,
  diagramNodeLook,
  editDiagramNode,
  resetDiagram,
  setDiagramAccent,
  setDiagramColors,
  setDiagramRecolorPictures,
  setDiagramQuickStyle,
  setDiagramLayout,
  setDiagramNodeBranch,
  setDiagramNodeFormat,
  setDiagramRightToLeft,
  type DgmAccent,
} from './dgm-edit'
export { DGM_BRANCH_CHOICES, type DgmBranchChoice } from './dgm-branch'
export { DGM_COLOR_CHOICES, dgmColorChoice, type DgmColorChoice } from './dgm-colors'
export { DGM_QUICK_STYLES, dgmQuickStyle, type DgmQuickStyle } from './dgm-quick-styles'
export {
  buildDiagramDrawingXml,
  canEditDgmNode,
  DGM_NODE_ACTIONS,
  layDiagramOut,
  editDgmDataNode,
  type DgmNodeAction,
  type DgmNodePath,
  type DiagramNodeBox,
} from './dgm-nodes'
export { buildDgmDrawingXml, buildDgmLayoutXml } from './dgm-layouts'
export {
  buildDgmColorsXml,
  buildDgmDataXml,
  buildDgmQuickStyleXml,
  dgmLayoutId,
  ownDgmLayout,
  ownDgmLayoutVersion,
  readDgmItems,
  type DgmLayoutKey,
} from './dgm-model'
export { DGM_CONTENT_TYPES, DGM_REL_TYPES } from './dgm-parts'
export type { ResourceCleanupStats } from './resource-cleanup'
export {
  animClassOf,
  animDefaultDuration,
  isMediaEffect,
  mediaCallSpids,
  buildTimingXml,
  DEFAULT_MOTION_PATH,
  elementSpid,
  getSlideAnimations,
  patchSlideTimingIncrementalXml,
  patchSlideTimingXml,
  readSlideTimingXml,
  setSlideAnimations,
  pruneTimingForSpids,
  cNvPrIdsInXml,
  ANIM_EFFECTS,
  ANIM_TRIGGERS,
  ANIM_DIRECTIONS,
  animDirectionFits,
  type AnimDirection,
  type AnimClass,
  type AnimEffectKind,
  type AnimTrigger,
  type SlideAnimation,
  lockedPathOrigins,
  holdLockedPaths,
  animTargets,
  animTargetCentre,
  animDiagramPart,
  animOnDiagramPart,
  animEffectSound,
  type AnimTarget,
} from './animation'
export { animOptionSections, animVariantOf } from './anim-presets'
export { PackageArchive, PPTX_ZIP_LIMITS, assertZipWithinLimits } from './zip'
export {
  connectionSiteForSide,
  connectionSitePoints,
  connectionSites,
  findConnectionTarget,
  type ConnectionSide,
  type ConnectionTarget,
} from './connection-sites'
export {
  listEmbeddedFonts,
  eotToSfnt,
  type EmbeddedFontFace,
  type EmbeddedFontStyle,
} from './embedded-fonts'
export { scanSlide, type SlideScan, type SpElement } from './scan'
export {
  parseSlide,
  parseDecorations,
  DEFAULT_BODY_INSETS,
  EMU_PER_PT,
  type ParseContext,
  type DecorationOptions,
} from './parse'
export { tableRowGridCols } from './table-grid'
export { parseTheme, parseClrMap, resolveSchemeColor, type Theme } from './theme'
export {
  patchTextElementXml,
  patchElementXfrm,
  patchElementFill,
  patchElementPPr,
  patchParagraphPPrXml,
  patchElementStroke,
  patchBodyPrAutofit,
  patchPictureSrcRect,
  SRC_RECT_LIMIT,
  patchSlideAdvanceTimeXml,
  patchSlideBackgroundXml,
  patchSlideHiddenXml,
  patchSlideShowMasterSpXml,
  patchSlideTransitionXml,
  readSlideAdvanceTimeXml,
  readSlideHiddenXml,
  readSlideTransitionXml,
  removeSlideBackgroundXml,
  generateParagraphXml,
  generateXfrmXml,
  isConnectorXml,
  TRANSITION_KINDS,
  transitionVariantsOf,
  type GradientFillPatch,
  type BackgroundImagePatch,
  type SlideTransitionKind,
  type SlideTransitionVariant,
  type StrokePatch,
} from './generate'
export {
  LINKABLE_SCHEME_SLOTS,
  schemeClrNodeXml,
  schemeFillXml,
  themeShadeMods,
  type SchemeColorSpec,
} from './scheme-color'
export {
  addElement,
  addPicture,
  addImageMediaAndRel,
  isSupportedImageExt,
  deleteElement,
  buildSpXml,
  buildTableXml,
  buildTableGridXml,
  MAX_INSERT_TABLE_DIM,
  buildGrpSpXml,
  calcBoundingBox,
  type NewElementOptions,
  type NewElementBodyPr,
  type NewPictureOptions,
  type NewShapeKind,
  type NewTableOptions,
  type NewTableCellSpec,
  type NewTableGridOptions,
} from './insert'
export {
  alignRects,
  distributeRects,
  type AlignKind,
  type DistributeKind,
  type AlignRect,
} from './align'
export { createBlankPptx } from './blank'
export {
  BUILTIN_TABLE_STYLES,
  builtinTableStyleName,
  resolveBuiltinTableStyleId,
  type BuiltinTableStyle,
} from './table-style'
export {
  canGroupElement,
  elementCNvPrId,
  elementDurableId,
  ensureCreationId,
  groupChildDurableId,
  matchesElementRef,
  slideDurableId,
} from './identity'
export { promoteSlideBackground, isBackgroundLikeElement } from './background-promote'
export { listReplaceableFonts, replaceFontInArchive, replaceFontInXml } from './font-replace'
import { contentTypesAs } from './package-kind'
export { packageKind, setPackageKind, type PackageKind } from './package-kind'
export {
  ARTISTIC_EFFECTS,
  hasImageEffects,
  patchPictureXml,
  originalPictureRid,
  readImageEffects,
  WASHOUT_LUM,
  type ArtisticEffect,
  type PictureBackFill,
  type PictureImageEffects,
  type PictureOutline,
  type PictureRecolor,
  type PictureXmlPatch,
} from './picture-format'
export { applyThemeToArchive, patchThemeXml, readThemeScheme, type ThemeSpec } from './theme-apply'
export { escapeXmlText, escapeXmlAttr } from './xml-utils'
export {
  custGeomXml,
  parseCustGeom,
  validCustGeomPath,
  CUST_GEOM_PT_COUNT,
  type CustGeomPath,
  type CustGeomPathCmd,
} from './custgeom'
export {
  extractFormat,
  applyFormat,
  type CopiedFormat,
  type ShapeFormat,
  type TextRunFormat,
  type ParagraphFormat,
  type FormatPatchResult,
} from './format-brush'
export { listSlideLayouts, type SlideLayoutInfo, type LayoutPlaceholder } from './layout'
export {
  BUILTIN_LAYOUTS,
  BUILTIN_LAYOUT_PREFIX,
  builtinLayoutInfos,
  ensureBuiltinLayout,
  shouldOfferBuiltinLayouts,
  type BuiltinLayoutDef,
} from './builtin-layouts'
export {
  parsePlaceholderMap,
  resolvePlaceholderTransform,
  parseMasterTextStyles,
  parseLstStyleLevels,
  placeholderStyleChain,
  mergeTextStyleChain,
  type PlaceholderMap,
  type PlaceholderGeom,
  type LevelTextStyle,
  type TextStyleLevels,
  type MasterTextStyles,
} from './placeholder'
export { resolveFontRef } from './theme'
import { applyColorMods, hexLuminance, resolveColorNode } from './color'
export { resolveColorNode, applyColorMods } from './color'
export {
  parseChartXml,
  type ChartModel,
  type ChartSeries,
  type ChartKind,
  type ChartAxisStyle,
  type ChartDataTable,
  type ChartBarShape,
  type ChartWall,
} from './chart'
export { parseChartExXml } from './chartex'
export {
  getSlideNotes,
  getSlideNotesEquations,
  setSlideNotes,
  notesPathForSlide,
  unescapeXml,
  type NotesEquation,
} from './notes'
import { getSlideNotes, setSlideNotes, unescapeXml } from './notes'
export { isPresetShapeType } from './preset-shape-types'
export {
  getSlideComments,
  addSlideComment,
  deleteSlideComment,
  type SlideComment,
} from './comments'
export {
  setElementLink,
  getElementLink,
  isFileLinkTarget,
  getSlideLinks,
  getRunLinks,
  ensureRunLinkRels,
  encodeRunLink,
  decodeRunLink,
  type LinkTarget,
} from './hyperlink'
export { NAMED_ACTIONS, namedActionOf, type NamedAction } from './named-action'
export {
  getElementActions,
  getSlideActions,
  readActionSoundBytes,
  setElementActions,
  type ActionEvent,
  type ActionTarget,
  type CustomShowTarget,
  type FileTarget,
  type PresentationTarget,
  type ElementAction,
  type ElementActions,
  type NewElementAction,
} from './element-action'
export {
  addChart,
  buildChartSpaceXml,
  isChartexKind,
  writeChartWorkbook,
  type ChartLabelSpec,
  type NewChartKind,
  type NewChartOptions,
} from './chart-insert'
export {
  CHART_WORKBOOK_REL_TYPE,
  chartWorkbookParts,
  chartWorkbookXlsx,
  type ChartWorkbookData,
} from './chart-workbook'
export {
  addSmartArt,
  buildSmartArtXml,
  convertTextToSmartArt,
  smartArtItemsFromParagraphs,
  type SmartArtItem,
  type SmartArtLayout,
  type SmartArtNode,
  type NewSmartArtOptions,
} from './smartart'
export {
  DIAGRAM_ONLY_LAYOUTS,
  isDiagramOnlyLayout,
  type DiagramOnlyLayout,
  type SmartArtChoice,
} from './smartart-layout'
export {
  AM3D_NS,
  MODEL3D_REL_TYPE,
  NO_ROTATION,
  readModel3dRotation,
  type Model3dRotation,
} from './model3d'
export {
  INK_REL_TYPE,
  INKML_CONTENT_TYPE,
  INK_BRUSHES,
  decodeInkTrace,
  parseInkml,
  inkGeometry,
  inkPartGeometry,
  type InkStrokeInput,
} from './ink'
export { glbBounds, type GlbBounds } from './glb-bounds'
export {
  addMedia,
  addModel3d,
  addInk,
  setModel3dView,
  model3dPartOf,
  solidPng,
  type NewMediaOptions,
  type NewModel3dOptions,
  type NewInkOptions,
} from './media-insert'
export {
  addOleObject,
  blankOlePackage,
  findOleObject,
  isOlePackageExt,
  oleShowsContent,
  readOlePackage,
  setOleObjectData,
  NEW_OLE_EXTS,
  OLE_PACKAGE_KINDS,
  type NewOleExt,
  type NewOleObjectOptions,
  type OleObjectExt,
  type OlePreview,
  type OlePackageExt,
} from './ole-insert'
export {
  addNarration,
  clearNarration,
  narrationAudio,
  narrationSpids,
  setShowNarration,
  NARRATION_NAME,
  type NarrationAudio,
} from './narration'
export {
  applyNarrationCues,
  buildSrt,
  estimateSpeechMs,
  getNarrationScript,
  pruneNarrationTargets,
  scriptText,
  scriptVoiced,
  narrationInEnglish,
  sentenceIn,
  sentenceStale,
  sentenceTargets,
  setNarrationScript,
  splitSentences,
  spokenText,
  voiceSpeed,
  NARRATION_OWN_VOICE,
  NARRATION_TONES,
  toneTag,
  NARRATION_SCRIPT_TAG,
  OWN_VOICE_SPEED,
  type NarrationCueAction,
  type NarrationCueTarget,
  type NarrationScript,
  type NarrationSentence,
} from './narration-script'
export {
  concatMp3,
  gainMp3,
  MP3_GAIN_STEP_DB,
  mp3DurationMs,
  padMp3,
  parseMp3,
  sliceMp3,
  type Mp3Frames,
} from './mp3'
export {
  voiceNarrationScript,
  type SpeechSynth,
  type VoicedNarration,
  type VoiceOptions,
  type VoiceSettings,
  liftSteps,
  SENTENCE_PAUSE_MS,
  SPEECH_PEAK_DB,
  type SpeechLevel,
  type SpeechMeasure,
  endAfter,
} from './narration-voice'
export { applyHeaderFooter, readHeaderFooter, type HeaderFooterOptions } from './headerfooter'
export {
  parseCustomShows,
  readCustomShows,
  setCustomShows,
  type CustomShowDef,
} from './custom-shows'
export {
  readSlideTransitionSoundBytes,
  readSlideSoundBytes,
  setSlideTransitionSound,
  setSlideTransitionSoundLoop,
  type NewTransitionSound,
} from './transition-sound'
export { readSlideTransitionSoundXml, type SlideTransitionSound } from './generate'
export {
  defaultTransitionVariant,
  resolveTransitionKind,
  TRANSITION_DEFAULT_MS,
  TRANSITION_GALLERY,
  type TransitionCategory,
} from './transition-kinds'
export {
  DEFAULT_GRID_SPACING,
  GUIDE_COLOURS,
  guideColour,
  guideColourXml,
  guidePartKind,
  parsePartGuides,
  parseViewSettings,
  readViewSettings,
  setViewSettings,
  samePartGuides,
  writeGuidesXml,
  writePartGuidesXml,
  writeViewPropsXml,
  type DeckGuide,
  type GuidePartKind,
  type ViewSettings,
} from './view-settings'
export { isAspectLockedXml, isLockedXml, patchAspectLockXml, patchLockXml } from './object-lock'
export {
  groupMemberRows,
  moveGroupMember,
  setGroupMemberNvProps,
  type GroupMemberRow,
} from './group-member'
export { addContentTypeOverride, appendRelationship } from './part-registry'
export { readPackageThumbnail } from './thumbnail'
export {
  parseReadOnlyRecommended,
  readReadOnlyRecommended,
  setReadOnlyRecommended,
  writeReadOnlyRecommendedXml,
} from './read-only-recommended'
export {
  DEFAULT_SHOW_SETUP,
  parseShowSetup,
  readShowSetup,
  readHandoutSetup,
  setHandoutSetup,
  setShowSetup,
  writeShowSetupXml,
  type HandoutSetup,
  type ShowSetup,
  type ShowType,
} from './show-setup'
export {
  getSections,
  setSections,
  addSection,
  renameSection,
  removeSection,
  moveSection,
  moveSlide,
  normalizeSections,
  type SectionInfo,
} from './sections'
export {
  collectSlideBundle,
  importSourceLayout,
  materializeSlideBundle,
  chooseLayout,
  listLayouts,
  type SlideBundle,
  type SlideBundleChain,
} from './slide-transfer'
export {
  patchTableStyleXml,
  findTableElementInSlide,
  ensureTableStyleXml,
  TABLE_STYLE_PRESETS,
  type TableStyleEdit,
  type TableStylePreset,
} from './table-edit'
export { listMasterParts, parseMasterPart, type MasterPartInfo } from './master-edit'
export {
  HANDOUT_SLIDES_PER_PAGE,
  PAGE_MASTER_PLACEHOLDERS,
  defaultNotesPageFrames,
  firstSlideNumber,
  handoutSlidesPerPage,
  notesPageOrientation,
  notesPageTexts,
  handoutPageTexts,
  readPageHeaderFooter,
  applyPageHeaderFooter,
  type PageHeaderFooter,
  setNotesPageOrientation,
  type HandoutSlidesPerPage,
  type NotesPageText,
  type DateFieldText,
  type PageOrientation,
  ensurePageMaster,
  notesPageFrames,
  notesPageSize,
  pageMasterPath,
  pageMasterPlaceholders,
  setPageMasterPlaceholder,
  type NotesPageFrames,
  type PageBox,
  type PageMasterKind,
  type PageMasterPlaceholder,
} from './page-master'

// The following functions are implemented in this file and exposed directly via
// export function (see below): editPictureSrcRect, setSlideBackground,
// setSlideHidden, etc. TypeScript sees export function directly, no need to relist.

export interface OpenedPptx {
  deck: SlideDeck
  archive: PackageArchive
}

/**
 * A slide's own themeOverride part (keep-source-formatting pastes) replaces the master
 * theme's clrScheme/fontScheme for that slide: PowerPoint resolves every schemeClr on it,
 * background included, against the override.
 */
function slideTheme(archive: PackageArchive, slidePath: string, theme: Theme): Theme {
  for (const rel of archive.readRels(slidePath).values()) {
    if (rel.type.endsWith('/themeOverride') && rel.targetMode !== 'External') {
      const xml = archive.readText(resolveTarget(slidePath, rel.target))
      if (xml) return themeWithOverride(theme, xml)
    }
  }
  return theme
}

/** A slide's theme with its colour map in place: what every colour of the slide resolves against */
export function slideThemeContext(
  archive: PackageArchive,
  slidePath: string,
  slideXml: string,
): ParseContext {
  const chain = archive.resolveSlideChain(slidePath)
  const ctx: ParseContext = {}
  const themeXml = chain.themePath ? archive.readText(chain.themePath) : null
  if (!chain.themePath || !themeXml) return ctx
  const read = (path: string | undefined) =>
    (path ? archive.readText(path) : undefined) ?? undefined
  ctx.theme = slideTheme(archive, slidePath, parseTheme(themeXml))
  // Dark masters remap schemeClr names (bg1→dk1 …); must be in place before any color resolution
  ctx.theme.clrMap = parseClrMap(read(chain.masterPath), read(chain.layoutPath), slideXml)
  ctx.themeMediaRels = partMediaRels(archive, chain.themePath)
  return ctx
}

/** The Latin face of a slide's minor theme font: what the text of a diagram is of */
export function slideMinorFace(archive: PackageArchive, slidePath: string): string | undefined {
  const face = (xml: string | null | undefined): string | undefined =>
    /<a:minorFont>\s*<a:latin\b[^>]*\btypeface="([^"]+)"/.exec(xml ?? '')?.[1]
  for (const rel of archive.readRels(slidePath).values()) {
    if (!rel.type.endsWith('/themeOverride') || rel.targetMode === 'External') continue
    const own = face(archive.readText(resolveTarget(slidePath, rel.target)))
    if (own) return own
    break
  }
  const { themePath } = archive.resolveSlideChain(slidePath)
  return face(themePath ? archive.readText(themePath) : null)
}

/**
 * A diagram in one of this app's layouts is a function of its parts (data,
 * colours, and which definition of the layout it has), the theme's face and its frame. This
 * brings both of its pictures up to that: the shapes in the model (what every
 * reader of the deck draws) and the cached drawing in the archive (what a copy,
 * a duplicate and the save carry).
 *
 * Whether either is current is asked of the thing itself: the archive's drawing
 * and the drawing the shapes were built from are each compared with what the
 * layout writes for the parts and the frame as they are now. Nothing recorded
 * when the slide was read stands in for that. Called at the end of every op
 * transaction, by the edits of a diagram's own parts, and before the deck is
 * drawn, copied or saved.
 */
export function syncDiagramFrames(opened: OpenedPptx): boolean {
  const { archive } = opened
  let changed = false
  for (const slide of opened.deck.slides) {
    let ctx: ParseContext | undefined
    let face: { name: string | undefined } | undefined
    for (const el of slide.elements) {
      if (el.type !== 'passthrough' || !el.diagram?.layout || el.diagram.cached) continue
      const paths = diagramPaths(archive, slide, el.anchor.originalXml)
      const data = paths ? archive.readText(paths.data) : null
      if (!paths || data == null) continue
      const { cx, cy } = el.transform.offset
      const version = el.diagram.foreign
        ? DGM_LAYOUT_VERSION
        : ownDgmLayoutVersion((paths.layout && archive.readText(paths.layout)) || '')
      const colorsXml = (paths.colors && archive.readText(paths.colors)) || undefined
      face ??= { name: slideMinorFace(archive, slide.path) }
      const themed = (): ParseContext =>
        (ctx ??= slideThemeContext(archive, slide.path, archive.readText(slide.path) ?? ''))
      const { drawing, ...said } = layDiagramOut(el.diagram.layout, data, cx, cy, {
        version,
        colorsXml,
        face: face.name,
        quickStyleXml: (paths.quickStyle && archive.readText(paths.quickStyle)) || undefined,
        // asked only for a colour between two of a list: the theme is read then
        resolveColor: (xml) => resolveDiagramColor(xml, themed()),
      })
      if (paths.drawing && archive.readText(paths.drawing) !== drawing) {
        archive.entries.set(paths.drawing, Buffer.from(drawing, 'utf8'))
        changed = true
      }
      if (
        el.diagram.drawn === drawing &&
        el.diagram.rtl === said.rtl &&
        el.diagram.accent === said.accent &&
        el.diagram.colors === said.colors &&
        el.diagram.style === said.style &&
        el.diagram.recolor === said.recolor
      )
        continue
      ctx ??= slideThemeContext(archive, slide.path, archive.readText(slide.path) ?? '')
      const pictures = partMediaRels(archive, paths.data)
      el.previewShapes = ownDiagramShapes(
        drawing,
        pictures.size ? { ...ctx, mediaRels: pictures } : ctx,
      )
      // what the drawing no longer says (a direction, assistants, picture places) goes with the old one
      const {
        rtl: _rtl,
        assts: _assts,
        slots: _slots,
        colors: _colors,
        style: _style,
        recolor: _recolor,
        ...kept
      } = el.diagram
      // under another application's definition a place is one its own presentation has a point for
      const { slots: laid, ...rest } = said
      const slots = laid && kept.foreign ? foreignPictureSlots(laid, data) : laid
      el.diagram = {
        ...kept,
        version,
        items: readDiagramItems(data),
        drawn: drawing,
        ...rest,
        ...(slots?.length ? { slots } : {}),
      }
      changed = true
    }
  }
  return changed
}

/** Parse one slide from the archive (assembling the inheritance-chain ctx); shared by openPptx and duplicateSlide. */
export function parseSlideFromArchive(archive: PackageArchive, slidePath: string): Slide | null {
  const slideXml = archive.readText(slidePath)
  if (slideXml == null) return null

  const chain = archive.resolveSlideChain(slidePath)
  // Placeholder geometry + text style inheritance + background inheritance: layout first, master fallback (read-only)
  const layoutXml = (chain.layoutPath ? archive.readText(chain.layoutPath) : undefined) ?? undefined
  const masterXml = (chain.masterPath ? archive.readText(chain.masterPath) : undefined) ?? undefined
  const ctx = slideThemeContext(archive, slidePath, slideXml)
  if (layoutXml) {
    if (chain.layoutPath) ctx.layoutMediaRels = partMediaRels(archive, chain.layoutPath)
    ctx.layoutPlaceholders = parsePlaceholderMap(layoutXml, ctx.theme, ctx.layoutMediaRels)
    ctx.layoutBg = layoutXml
  }
  if (masterXml) {
    if (chain.masterPath) ctx.masterMediaRels = partMediaRels(archive, chain.masterPath)
    ctx.masterPlaceholders = parsePlaceholderMap(masterXml, ctx.theme, ctx.masterMediaRels)
    ctx.masterTextStyles = parseMasterTextStyles(masterXml, ctx.theme, ctx.masterMediaRels)
    ctx.masterBg = masterXml
  }
  // presentation.xml <p:defaultTextStyle>: base text defaults for non-placeholder shapes
  const presXml = archive.readText('ppt/presentation.xml')
  if (presXml) ctx.defaultTextStyle = parseDefaultTextStyle(presXml, ctx.theme)
  // Media rId → zip path; chart rId → chart part content
  const rels = archive.readRels(slidePath)
  const mediaRels = new Map<string, string>()
  const chartXmls = new Map<string, string>()
  const chartMediaRels = new Map<string, Map<string, string>>()
  const chartUserShapes = new Map<string, string>()
  const chartStyleRels = new Set<string>()
  const chartThemeOverrides = new Map<string, string>()
  const avRels = new Map<string, { target: string; external?: boolean }>()
  const diagramDrawings = new Map<string, string>()
  const diagramDatas = new Map<string, string>()
  const diagramMediaRels = new Map<string, Map<string, string>>()
  const diagramDataMediaRels = new Map<string, Map<string, string>>()
  const diagramLayouts = new Map<string, string>()
  const diagramColors = new Map<string, string>()
  const diagramQuickStyles = new Map<string, string>()
  const vmlPreviews = new Map<string, string>()
  const hlinkRels = new Map<string, string>()
  const model3dRels = new Map<string, string>()
  const inkParts = new Map<string, string>()
  let slideOrder: string[] | undefined
  for (const rel of rels.values()) {
    if (rel.type.endsWith('/hyperlink')) {
      hlinkRels.set(rel.id, rel.target)
    } else if (rel.type.endsWith('/slide')) {
      // Run-level slide jump: resolve the target slide file to its deck index
      slideOrder ??= archive.readPresentation().slidePaths
      const idx = slideOrder.indexOf(resolveTarget(slidePath, rel.target))
      if (idx >= 0) hlinkRels.set(rel.id, `slide:${idx}`)
    } else if (rel.type.endsWith('/image') || rel.type.endsWith('/hdphoto')) {
      mediaRels.set(rel.id, resolveTarget(slidePath, rel.target))
    } else if (rel.type.endsWith('/chart') || rel.type.endsWith('/chartEx')) {
      const target = resolveTarget(slidePath, rel.target)
      const xml = archive.readText(target)
      if (xml) {
        chartXmls.set(rel.id, xml)
        chartMediaRels.set(rel.id, partMediaRels(archive, target))
        // User-drawn overlays live in a chartUserShapes drawing referenced from the chart part's own rels
        for (const sub of archive.readRels(target).values()) {
          if (sub.type.endsWith('/chartUserShapes')) {
            const usXml = archive.readText(resolveTarget(target, sub.target))
            if (usXml) chartUserShapes.set(rel.id, usXml)
          }
          if (sub.type.endsWith('/chartStyle')) chartStyleRels.add(rel.id)
          // Chart-local theme (accents remapped per chart): schemeClr must resolve against it
          if (sub.type.endsWith('/themeOverride')) {
            const ovXml = archive.readText(resolveTarget(target, sub.target))
            if (ovXml) chartThemeOverrides.set(rel.id, ovXml)
          }
        }
      }
    } else if (/\/(?:video|audio|media)$/.test(rel.type)) {
      // Audio/video (r:link of a:videoFile/a:audioFile; embedded or external)
      const external = rel.targetMode === 'External'
      avRels.set(rel.id, {
        target: external ? rel.target : resolveTarget(slidePath, rel.target),
        ...(external ? { external: true } : {}),
      })
    } else if (rel.type === MODEL3D_REL_TYPE) {
      model3dRels.set(rel.id, resolveTarget(slidePath, rel.target))
    } else if (rel.type === INK_REL_TYPE && rel.targetMode !== 'External') {
      const xml = archive.readText(resolveTarget(slidePath, rel.target))
      if (xml) inkParts.set(rel.id, xml)
    } else if (rel.type.endsWith('/vmlDrawing')) {
      // Legacy OLE previews: v:shape (matched by oleObj spid) → v:imagedata → the VML part's own image rel
      const vmlPath = resolveTarget(slidePath, rel.target)
      const vml = archive.readText(vmlPath)
      if (vml) {
        const vmlRels = archive.readRels(vmlPath)
        for (const m of vml.matchAll(/<v:shape\b([^>]*)>([\s\S]*?)<\/v:shape>/g)) {
          const relid = /<v:imagedata\b[^>]*\bo:relid="([^"]+)"/.exec(m[2]!)?.[1]
          const imgRel = relid ? vmlRels.get(relid) : undefined
          if (!imgRel) continue
          const target = resolveTarget(vmlPath, imgRel.target)
          for (const key of ['id', 'o:spid']) {
            const v = new RegExp(`\\b${key}="([^"]+)"`).exec(m[1]!)?.[1]
            if (v) vmlPreviews.set(v, target)
          }
        }
      }
    } else if (rel.type.endsWith('/diagramData')) {
      // SmartArt prerendered drawing part: the data part's <dsp:dataModelExt relId="…">
      // points at a diagramDrawing relationship in the container part's (slide's) rels; fall back to the data part's own rels
      const dataPath = resolveTarget(slidePath, rel.target)
      const dataXml = archive.readText(dataPath)
      if (dataXml) diagramDatas.set(rel.id, dataXml)
      const relId = dataXml
        ? /<dsp:dataModelExt\b[^>]*\brelId="([^"]+)"/.exec(dataXml)?.[1]
        : undefined
      const ownPictures = partMediaRels(archive, dataPath)
      if (ownPictures.size) diagramDataMediaRels.set(rel.id, ownPictures)
      if (relId) {
        const drawRel = rels.get(relId) ?? archive.readRels(dataPath).get(relId)
        const basePath = rels.get(relId) ? slidePath : dataPath
        const drawingPath = drawRel ? resolveTarget(basePath, drawRel.target) : undefined
        const drawingXml = drawingPath ? archive.readText(drawingPath) : undefined
        if (drawingXml && drawingPath) {
          diagramDrawings.set(rel.id, drawingXml)
          diagramMediaRels.set(rel.id, partMediaRels(archive, drawingPath))
        }
      }
    } else if (rel.type.endsWith('/diagramLayout')) {
      const xml = archive.readText(resolveTarget(slidePath, rel.target))
      if (xml) diagramLayouts.set(rel.id, xml)
    } else if (rel.type.endsWith('/diagramColors')) {
      const xml = archive.readText(resolveTarget(slidePath, rel.target))
      if (xml) diagramColors.set(rel.id, xml)
    } else if (rel.type.endsWith('/diagramQuickStyle')) {
      const xml = archive.readText(resolveTarget(slidePath, rel.target))
      if (xml) diagramQuickStyles.set(rel.id, xml)
    }
  }
  ctx.mediaRels = mediaRels
  ctx.chartXmls = chartXmls
  if (chartMediaRels.size) ctx.chartMediaRels = chartMediaRels
  if (chartUserShapes.size) ctx.chartUserShapes = chartUserShapes
  if (chartStyleRels.size) ctx.chartStyleRels = chartStyleRels
  ctx.chartThemeOverrides = chartThemeOverrides
  if (hlinkRels.size) ctx.hlinkRels = hlinkRels
  if (avRels.size) ctx.avRels = avRels
  if (model3dRels.size) ctx.model3dRels = model3dRels
  if (inkParts.size) ctx.inkParts = inkParts
  if (diagramDrawings.size) ctx.diagramDrawings = diagramDrawings
  if (diagramDatas.size) ctx.diagramDatas = diagramDatas
  if (diagramMediaRels.size) ctx.diagramMediaRels = diagramMediaRels
  if (diagramDataMediaRels.size) ctx.diagramDataMediaRels = diagramDataMediaRels
  if (diagramLayouts.size) ctx.diagramLayouts = diagramLayouts
  if (diagramColors.size) ctx.diagramColors = diagramColors
  if (diagramQuickStyles.size) ctx.diagramQuickStyles = diagramQuickStyles
  if (vmlPreviews.size) ctx.vmlPreviews = vmlPreviews
  // Table style definitions (embedded custom styles; built-in styles handled by table-style as fallback)
  ctx.tableStyles = archive.readText('ppt/tableStyles.xml') ?? undefined

  const slide = parseSlide({
    path: slidePath,
    slideXml,
    layoutPath: chain.layoutPath,
    masterPath: chain.masterPath,
    ctx,
  })

  // master/layout decoration layer (logos/color bars + enabled footer/slide number/date), read-only render
  const decorations = buildDecorations(archive, slidePath, slideXml, slide, layoutXml, masterXml, {
    layoutPath: chain.layoutPath,
    masterPath: chain.masterPath,
    theme: ctx.theme,
    masterPlaceholders: ctx.masterPlaceholders,
    masterTextStyles: ctx.masterTextStyles,
    defaultTextStyle: ctx.defaultTextStyle,
  })
  if (decorations.length) slide.decorations = decorations

  return slide
}

/** A part's (layout/master) own image rels (for decoration-layer picture parsing). */
export function partMediaRels(archive: PackageArchive, partPath: string): Map<string, string> {
  const media = new Map<string, string>()
  for (const rel of archive.readRels(partPath).values()) {
    if (rel.type.endsWith('/image') || rel.type.endsWith('/hdphoto'))
      media.set(rel.id, resolveTarget(partPath, rel.target))
  }
  return media
}

/**
 * <p:hf> footer-family toggle state.
 * Actual PowerPoint behavior: enabling footers writes ftr/sldNum/dt placeholders
 * into every slide (rendered as normal elements); same-type placeholders on
 * layout/master are just templates. So the decoration layer doesn't render them
 * by default (unset), and only draws them when hf explicitly enables them (a few
 * generators depend on this).
 */
function hfState(xml: string | undefined, attr: 'ftr' | 'sldNum' | 'dt'): 'on' | 'off' | 'unset' {
  if (!xml) return 'unset'
  const hf = /<p:hf\b[^>]*\/?>/.exec(xml)?.[0]
  if (!hf) return 'unset'
  if (new RegExp(`\\b${attr}="(?:1|true)"`).test(hf)) return 'on'
  if (new RegExp(`\\b${attr}="(?:0|false)"`).test(hf)) return 'off'
  return 'unset'
}

/**
 * Assemble a slide's decoration layer: master concrete shapes (bottom-most) →
 * layout concrete shapes.
 * - showMasterSp="0" on the slide/layout disables the master layer;
 * - Footer-family placeholders (ftr/sldNum/dt) follow the <p:hf> toggles + nearest
 *   override (present on the slide → skip the layout's; present on the layout →
 *   skip the master's);
 * - The slide-number field is replaced with the slide's actual index.
 */
function buildDecorations(
  archive: PackageArchive,
  slidePath: string,
  slideXml: string,
  slide: Slide,
  layoutXml: string | undefined,
  masterXml: string | undefined,
  parts: {
    layoutPath?: string
    masterPath?: string
    theme?: Theme
    masterPlaceholders?: ReturnType<typeof parsePlaceholderMap>
    masterTextStyles?: ReturnType<typeof parseMasterTextStyles>
    defaultTextStyle?: TextStyleLevels
  },
): SlideElement[] {
  const out: SlideElement[] = []
  // Slide number: this slide's index in presentation.xml's sldIdLst
  let slideNum: number | undefined
  try {
    const idx = archive.readPresentation().slidePaths.indexOf(slidePath)
    if (idx >= 0) slideNum = idx + 1
  } catch {
    /* missing slide-number substitution is acceptable */
  }

  const HF_ALL = ['ftr', 'sldNum', 'dt'] as const
  const enabled = new Set(
    HF_ALL.filter((k) => {
      const l = hfState(layoutXml, k)
      const m = hfState(masterXml, k)
      if (l === 'off' || m === 'off') return false
      return l === 'on' || m === 'on'
    }),
  )
  // Footer-family placeholders the slide already has (nearest override, no longer taken from layout/master)
  const slidePh = new Set(
    slide.elements.map((e) => (e as { placeholder?: string }).placeholder).filter(Boolean),
  )
  const hasPh = (xml: string | undefined, type: string) =>
    !!xml && new RegExp(`<p:ph\\b[^>]*type="${type}"`).test(xml)

  // Slide-level showMasterSp="0" ("hide background graphics") hides both master and layout
  // decoration shapes; layout-level only stops the master's from showing through. Footer
  // placeholders are not background graphics and keep following the <p:hf> toggles.
  const slideHidesInherited = /<p:sld\b[^>]*showMasterSp=(?:"(?:0|false)"|'(?:0|false)')/.test(
    slideXml,
  )
  const masterShown =
    !slideHidesInherited &&
    !(
      layoutXml && /<p:sldLayout\b[^>]*showMasterSp=(?:"(?:0|false)"|'(?:0|false)')/.test(layoutXml)
    )

  if (masterXml && parts.masterPath) {
    const hfTypes = new Set([...enabled].filter((k) => !slidePh.has(k) && !hasPh(layoutXml, k)))
    if (masterShown || hfTypes.size) {
      const ctx: ParseContext = {
        theme: parts.theme,
        mediaRels: partMediaRels(archive, parts.masterPath),
        defaultTextStyle: parts.defaultTextStyle,
      }
      out.push(
        ...parseDecorations(masterXml, ctx, {
          hfTypes,
          hideShapes: !masterShown,
          ...(slideNum != null ? { slideNum } : {}),
        }),
      )
    }
  }
  if (layoutXml && parts.layoutPath) {
    const hfTypes = new Set([...enabled].filter((k) => !slidePh.has(k)))
    if (!slideHidesInherited || hfTypes.size) {
      // Layout footer placeholders often omit xfrm/font size, inheriting from the master
      const ctx: ParseContext = {
        theme: parts.theme,
        mediaRels: partMediaRels(archive, parts.layoutPath),
        masterPlaceholders: parts.masterPlaceholders,
        masterTextStyles: parts.masterTextStyles,
        defaultTextStyle: parts.defaultTextStyle,
      }
      out.push(
        ...parseDecorations(layoutXml, ctx, {
          hfTypes,
          hideShapes: slideHidesInherited,
          ...(slideNum != null ? { slideNum } : {}),
        }),
      )
    }
  }
  return out
}

export async function openPptx(bytes: Uint8Array): Promise<OpenedPptx> {
  const archive = await PackageArchive.open(bytes)
  const { size, slidePaths } = archive.readPresentation()

  const slides: Slide[] = []
  for (const slidePath of slidePaths) {
    const slide = parseSlideFromArchive(archive, slidePath)
    if (slide) slides.push(slide)
  }

  const deck: SlideDeck = { slides, size, originalHash: archive.originalHash }
  return { deck, archive }
}

/**
 * Rebuild the deck model from the archive's current entries — same result as
 * openPptx(await savePptx(opened)) without materializing the zip, whose contiguous
 * output buffer fails outright on large decks. Pending edits must already be baked
 * into the entries (commitSaved).
 */
export function reparseDeck(opened: OpenedPptx): OpenedPptx {
  const { archive } = opened
  const { size, slidePaths } = archive.readPresentation()
  const slides: Slide[] = []
  for (const slidePath of slidePaths) {
    const slide = parseSlideFromArchive(archive, slidePath)
    if (slide) slides.push(slide)
  }
  return { deck: { slides, size, originalHash: archive.originalHash }, archive }
}

/**
 * Save (element-level patches, Phase 3.3).
 *
 * - With no dirty elements: write original entries back byte-for-byte, producing a
 *   slideN.xml 100% identical to the original.
 * - Slides with dirty elements: rebuild that slideN.xml = bodyPrefix + each element
 *   (dirty ? patch-regenerated : original byte slice) + bodySuffix; all other
 *   entries are copied byte-for-byte.
 * - Non-text elements (pictures/passthrough) don't support content editing yet;
 *   even flagged dirty they use original bytes.
 */
export async function savePptx(opened: OpenedPptx): Promise<Uint8Array> {
  try {
    return await buildZip(opened).generateAsync({
      type: 'uint8array',
      compression: 'DEFLATE',
      compressionOptions: { level: 6 },
    })
  } catch (err) {
    // A save that never landed cannot vouch for any edit: drop the snapshot so
    // a later commitSaved bakes the deck instead of clearing it.
    saveSnapshot.delete(opened)
    throw err
  }
}

/**
 * Same output as savePptx, written straight to `filePath`.
 *
 * Prefer this for anything that lands on disk: savePptx has to assemble the whole
 * package into one contiguous buffer, which on a large deck fails outright with
 * "Array buffer allocation failed". Streaming entry-by-entry avoids allocating
 * one contiguous buffer for the entire package. JSZip throws stream errors from
 * inside its own scheduled callbacks, so the stream's 'error' event — not just
 * the returned promise — has to be handled or the throw escapes as an uncaught
 * exception and takes the process down.
 *
 * The stream truncates `filePath` before its first chunk lands, so a caller that
 * replaces an existing deck hands this a sibling temp path and renames it over the
 * deck once the promise resolves (Slides does so through atomicWriteVia); given the
 * deck's own path, a save that dies mid-stream leaves it cut off.
 */
export async function savePptxToFile(opened: OpenedPptx, filePath: string): Promise<void> {
  const { createWriteStream } = await import('node:fs')
  const { pipeline } = await import('node:stream/promises')
  // streamFiles: false still streams entry-by-entry to disk without building a
  // single contiguous package buffer, while writing CRC32/sizes in every local
  // file header instead of bit 3 data descriptors. PowerPoint 2007/2010 reject
  // bit 3 data descriptors, and STORE + data descriptor is invalid for LibreOffice.
  const source = buildZip(opened).generateNodeStream({
    type: 'nodebuffer',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
    streamFiles: false,
  })
  try {
    await pipeline(source, createWriteStream(filePath))
  } catch (err) {
    saveSnapshot.delete(opened)
    throw err
  }
}

/**
 * Writes a .potx; the template content type exists in the written bytes only, never in `opened`.
 * `thumbnailJpeg` becomes the template's preview picture when the deck carries none.
 */
export async function saveTemplateToFile(
  opened: OpenedPptx,
  filePath: string,
  thumbnailJpeg?: Uint8Array,
): Promise<void> {
  // the copy below replaces the archive's content types, so it has to start from the pruned ones
  pruneDanglingContentTypeOverrides(opened.archive)
  const types = contentTypesAs(opened.archive.readText('[Content_Types].xml') ?? '', 'template')
  if (types === null) throw new Error('not a presentation')
  const { createWriteStream } = await import('node:fs')
  const { pipeline } = await import('node:stream/promises')
  const copy = new Map([['[Content_Types].xml', types]])
  const thumb = thumbnailJpeg?.length
    ? withThumbnailParts(types, opened.archive.readText('_rels/.rels') ?? '')
    : null
  if (thumb) {
    copy.set('[Content_Types].xml', thumb.contentTypes)
    copy.set('_rels/.rels', thumb.rootRels)
  }
  const zip = buildZip(opened, copy)
  if (thumb && thumbnailJpeg) zip.file(thumb.path, thumbnailJpeg, { compression: 'STORE' })
  // streamFiles: false avoids bit 3 data descriptors so PowerPoint 2007/2010 and LibreOffice accept the package.
  const source = zip.generateNodeStream({
    type: 'nodebuffer',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
    streamFiles: false,
  })
  await pipeline(source, createWriteStream(filePath))
}

/**
 * The slide XML each in-flight save pulled into its package, keyed by the
 * opened deck. buildZip records it before the stream starts, and commitSaved
 * clears dirty state only for the slides it matches — a slide that was clean
 * at snapshot time, or whose XML moved afterwards, holds edits the finished
 * write never contained.
 */
const saveSnapshot = new WeakMap<OpenedPptx, Map<string, string>>()

/**
 * Sync the in-memory model with what savePptx/savePptxToFile just wrote, without
 * the full reopen (readFile + sha256 + unzip + reparse) that used to double save
 * latency and peak memory on large decks.
 *
 * For every dirty slide this bakes the patched XML back into archive.entries and
 * anchor.originalXml, then clears the dirty flags — exactly the state a reopen
 * would produce, minus new element ids. Uses the same patchSlideXml /
 * patchedElementXml pair as buildZip, so memory and disk are byte-identical and
 * the next save's byte slices are safe to reuse.
 *
 * Only slides the finished save actually carried are cleared, so an edit
 * committed while the stream was running stays dirty and lands in the next save.
 * Call only after a successful save; on failure keep the dirty state so the next
 * save retries the patches.
 */
export function commitSaved(opened: OpenedPptx): void {
  const { deck, archive } = opened
  const snapshot = saveSnapshot.get(opened)
  for (const slide of deck.slides) {
    if (!slideIsDirty(slide)) continue
    const xml = patchSlideXml(slide)
    if (snapshot && snapshot.get(slide.path) !== xml) continue
    for (const el of slide.elements) {
      el.anchor.originalXml = patchedElementXml(el)
      delete el.dirty
      delete el.dirtyTransform
      delete el.dirtyFill
      delete el.dirtyStroke
      delete el.dirtySrcRect
      delete el.dirtyPPr
    }
    slide.originalXml = xml
    delete slide.structureDirty
    archive.entries.set(slide.path, Buffer.from(xml, 'utf8'))
  }
  saveSnapshot.delete(opened)
}

/**
 * Only XML text parts benefit from deflate. Everything else (media, fonts, OLE
 * blobs) is already compressed or opaque binary: deflating it burns seconds of
 * CPU on large decks for no size win, so it is stored verbatim.
 */
const COMPRESSED_EXTENSIONS = new Set(['xml', 'rels'])

function slideIsDirty(s: Slide): boolean {
  return (
    !!s.structureDirty ||
    s.elements.some(
      (e) =>
        e.dirty || e.dirtyTransform || e.dirtyFill || e.dirtyStroke || e.dirtySrcRect || e.dirtyPPr,
    )
  )
}

function buildZip(opened: OpenedPptx, copy?: ReadonlyMap<string, string>): JSZip {
  const { deck, archive } = opened
  syncDiagramFrames(opened)
  stripStaleEmbeddedFonts(deck, archive)
  pruneDanglingContentTypeOverrides(archive)
  const patched = new Map<string, string>(copy)
  for (const s of deck.slides) {
    if (slideIsDirty(s)) patched.set(s.path, patchSlideXml(s))
  }
  // a copy is not a save of the deck: commitSaved must not take it for one
  if (!copy) saveSnapshot.set(opened, patched)

  const zip = new JSZip()
  for (const [path, data] of archive.entries) {
    const xml = patched.get(path)
    if (xml !== undefined) {
      zip.file(path, xml)
      continue
    }
    const ext = path.slice(path.lastIndexOf('.') + 1).toLowerCase()
    zip.file(path, data, COMPRESSED_EXTENSIONS.has(ext) ? {} : { compression: 'STORE' })
  }
  return zip
}

/**
 * Rebuild one slideN.xml: dirty elements are patch-regenerated, the rest pass
 * through as original bytes. With no dirty elements the result == originalXml.
 */
export function patchSlideXml(slide: Slide): string {
  const parts: string[] = [slide.bodyPrefix]
  for (const el of slide.elements) {
    parts.push(patchedElementXml(el))
    if (el.anchor.gapAfter) parts.push(el.anchor.gapAfter)
  }
  parts.push(slide.bodySuffix)
  return parts.join('')
}

/**
 * Apply a byte patch to an element's own XML. An element anchored to a whole
 * <mc:AlternateContent> block was modelled from one branch, so the patch lands
 * inside that branch only; spPr-level patches (`mirror`) also go to sibling
 * branches of the same tag so PowerPoint, which renders the Choice, shows the
 * same box/fill/stroke as our Fallback-based renderer. Text patches never
 * mirror: a Choice body may be math or another vocabulary.
 */
function patchAnchorXml(
  el: SlideElement,
  xml: string,
  patch: (xml: string) => string,
  mirror = false,
): string {
  const branches = alternateContentBranches(xml)
  if (!branches) return patch(xml)
  const fromFallback = el.type === 'text' || el.type === 'shape' || el.type === 'picture'
  const own =
    (el.mathChoice
      ? branches.find((b) => !b.fallback && b.tag === 'p:sp')
      : fromFallback
        ? branches.find((b) => b.fallback)
        : branches.find((b) => !b.fallback && b.tag === 'p:graphicFrame')) ?? branches[0]!
  let out = ''
  let cursor = 0
  for (const b of branches) {
    if (b !== own && !(mirror && b.tag === own.tag)) continue
    out += xml.slice(cursor, b.start) + patch(xml.slice(b.start, b.end))
    cursor = b.end
  }
  return out + xml.slice(cursor)
}

/**
 * A shape or table whose last equation was edited away is a plain object again: the
 * a14 wrapper and its Fallback (still showing the equation) go, as PowerPoint writes it.
 */
function unwrapMathChoice(xml: string): string {
  if (!/^<mc:AlternateContent\b[^>]*>\s*<mc:Choice\b[^>]*\bRequires="a14"/.test(xml)) return xml
  const choice = alternateContentBranches(xml)?.find(
    (b) => !b.fallback && (b.tag === 'p:sp' || b.tag === 'p:graphicFrame'),
  )
  if (!choice) return xml
  const own = xml.slice(choice.start, choice.end)
  return /<a14:|\sa14:/.test(own) ? xml : own
}

/** The wrapper of an edited object as its Choice now needs it: gone with the last equation, else its Fallback brought up to date. */
function settleMathWrapper(xml: string): string {
  const plain = unwrapMathChoice(xml)
  return plain === xml ? refreshMathFallback(xml) : plain
}

/**
 * An edited object that still holds an equation, with a Fallback that says what the
 * Choice now says: the copy this app writes (text, each equation as its reading) in
 * place of whatever was there, a picture of the object before the edit included.
 */
function refreshMathFallback(xml: string): string {
  const choice = alternateContentBranches(xml)?.find(
    (b) => !b.fallback && (b.tag === 'p:sp' || b.tag === 'p:graphicFrame'),
  )
  if (!choice) return xml
  const wrapped = wrapMathAnchor(xml.slice(choice.start, choice.end))
  return wrapped.startsWith('<mc:') ? wrapped : xml
}

function patchMemberSlice(xml: string, patch: (xml: string) => string, el?: SlideElement): string {
  if (el && isObjectBlock(xml) && !isMathChoiceBlock(xml)) return patchObjectBlock(xml, el, patch)
  if (!isMathChoiceBlock(xml)) return wrapMathAnchor(patch(xml))
  const choice = alternateContentBranches(xml)?.find((b) => !b.fallback && b.tag === 'p:sp')
  if (!choice) return xml
  const patched =
    xml.slice(0, choice.start) + patch(xml.slice(choice.start, choice.end)) + xml.slice(choice.end)
  return settleMathWrapper(patched)
}

/** One element's current XML slice (dirty elements patch-regenerated, clean elements original bytes). */
export function patchedElementXml(el: SlideElement): string {
  // Progressive identity hardening: an element whose bytes are being rewritten
  // anyway gets a creationId minted into its anchor (idempotent — repeated calls
  // from commitSaved/buildZip see the same GUID). Clean elements pass through
  // untouched, so unedited decks stay byte-identical on save.
  if (
    el.dirty ||
    el.dirtyTransform ||
    el.dirtyFill ||
    el.dirtyStroke ||
    el.dirtySrcRect ||
    el.dirtyPPr
  ) {
    ensureCreationId(el)
  }
  let xml = el.anchor.originalXml
  if (el.dirty && (el.type === 'text' || el.type === 'shape')) {
    xml = patchAnchorXml(el, xml, (x) => patchTextElementXml(el as TextElement, x))
    if (el.mathChoice) xml = unwrapMathChoice(xml)
  }
  // an edit that brought the first equation into a shape or table gives it PowerPoint's wrapper
  if (el.dirty) {
    const wrapped = wrapMathAnchor(xml)
    if (wrapped !== xml) {
      xml = wrapped
      if (el.type === 'text' || el.type === 'shape') el.mathChoice = true
    }
  }
  // Surgical paragraph-property patch (run bytes untouched); paragraph count mismatch (rare) falls back to a full rebuild
  if (el.dirtyPPr && (el.type === 'text' || el.type === 'shape') && (el as TextElement).text) {
    const t = el as TextElement
    const dirty = el.dirtyPPr
    xml = patchAnchorXml(el, xml, (x) => patchElementPPr(t, x, dirty) ?? rebuildTxBody(t, x))
  }
  // graphicFrame (table/chart/passthrough) uses the p:xfrm patch, everything else a:xfrm
  if (el.dirtyTransform) {
    xml = patchAnchorXml(el, xml, (x) => patchElementXfrm(el, x), true)
    // PowerPoint shows a model's Choice, while the editor moves its Fallback picture
    if (el.type === 'picture' && el.model3d) xml = syncModel3dFrame(xml)
    if (el.type === 'picture' && el.ink) xml = syncInkFrame(xml, el.transform, el.ink.pad)
  }
  if (el.dirtyFill && (el.type === 'text' || el.type === 'shape')) {
    const fill = (el as TextElement).fill
    const patch: FillPatch | null =
      fill?.type === 'solid'
        ? fill.color
        : fill?.type === 'none'
          ? 'none'
          : fill?.type === 'gradient'
            ? {
                stops: fill.stops,
                ...(fill.angle != null ? { angle: fill.angle } : {}),
                ...(fill.path ? { path: fill.path } : {}),
                ...(fill.path && fill.fillTo ? { fillTo: fill.fillTo } : {}),
              }
            : null
    if (patch !== null) xml = patchAnchorXml(el, xml, (x) => patchElementFill(x, patch), true)
  }
  if (el.dirtyStroke && (el.type === 'text' || el.type === 'shape' || el.type === 'picture')) {
    const stroke = (el as TextElement).stroke
    const patch = stroke ? modelStrokeToPatch(stroke) : null
    xml = patchAnchorXml(el, xml, (x) => patchElementStroke(x, patch), true)
  }
  if (el.dirtySrcRect && el.type === 'picture') {
    const pic = el as import('./types').PictureElement
    xml = patchAnchorXml(el, xml, (x) => patchPictureSrcRect(x, pic.srcRect ?? null), true)
  }
  if (
    (el.mathChoice || el.type === 'table') &&
    (el.dirty || el.dirtyPPr || el.dirtyFill || el.dirtyStroke) &&
    xml.startsWith('<mc:')
  ) {
    xml = settleMathWrapper(xml)
  }
  return xml
}

/**
 * Set a solid or gradient slide background: patch the bodyPrefix and sync the model
 * (written back with the whole-slide rebuild on save).
 */
export function setSlideBackground(
  opened: OpenedPptx,
  slide: Slide,
  fill: string | GradientFillPatch,
): void {
  const previousXml = patchSlideXml(slide)
  slide.bodyPrefix = patchSlideBackgroundXml(slide.bodyPrefix, fill)
  slide.background =
    typeof fill === 'string'
      ? { type: 'solid', color: fill }
      : {
          type: 'gradient',
          stops: fill.stops.map((s) => ({ pos: s.pos, color: s.color })),
          ...(fill.radial ? { path: 'circle' as const } : { angle: Math.round(fill.angle ?? 0) }),
        }
  slide.bgOwn = true
  slide.structureDirty = true
  cleanupSupersededSlideResources(opened, slide, previousXml, patchSlideXml(slide))
}

/**
 * Set a picture slide background. Source is either fresh bytes (lands a new media
 * part) or an existing media path (e.g. applying one picked image to all slides —
 * only a rel is added). Returns the media path used, or null for unsupported formats.
 */
export function setSlideBackgroundImage(
  opened: OpenedPptx,
  slide: Slide,
  source: { bytes: Uint8Array; ext: string } | { mediaPath: string },
  tile?: boolean,
): string | null {
  let rid: string | undefined
  let mediaPath: string
  if ('bytes' in source) {
    const added = addImageMediaAndRel(opened, slide, source.bytes, source.ext)
    if (!added) return null
    rid = added.rid
    mediaPath = added.mediaPath
  } else {
    mediaPath = source.mediaPath
    if (!opened.archive.entries.has(mediaPath)) return null
    rid = imageRelFor(opened.archive, slide, mediaPath)
    if (!rid) return null
  }
  const previousXml = patchSlideXml(slide)
  slide.bodyPrefix = patchSlideBackgroundXml(slide.bodyPrefix, {
    imageRid: rid,
    ...(tile ? { tile: true } : {}),
  })
  slide.background = { type: 'image', mediaRef: mediaPath, mode: tile ? 'tile' : 'stretch' }
  slide.bgOwn = true
  slide.structureDirty = true
  cleanupSupersededSlideResources(opened, slide, previousXml, patchSlideXml(slide))
  return mediaPath
}

/** Find the slide's image rel for a media path, adding one when missing. */
function imageRelFor(archive: PackageArchive, slide: Slide, mediaPath: string): string | undefined {
  for (const rel of archive.readRels(slide.path).values()) {
    if (rel.type.endsWith('/image') && resolveTarget(slide.path, rel.target) === mediaPath)
      return rel.id
  }
  const relsPath = relsPathFor(slide.path)
  const rels =
    archive.readText(relsPath) ??
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'
  const maxRid = maxRelationshipIdNumber(rels)
  const rid = `rId${maxRid + 1}`
  // slide parts live in ppt/slides/, media in ppt/media/
  const target = mediaPath.replace(/^ppt\//, '../')
  const relXml = `<Relationship Id="${rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="${target}"/>`
  archive.entries.set(
    relsPath,
    Buffer.from(
      rels.replace('</Relationships>', () => `${relXml}</Relationships>`),
      'utf8',
    ),
  )
  return rid
}

/**
 * Remove the slide's own <p:bg> override; the background falls back to the
 * layout/master definition (recomputed here so rendering updates without a reopen).
 */
export function resetSlideBackground(opened: OpenedPptx, slide: Slide): void {
  const previousXml = patchSlideXml(slide)
  slide.bodyPrefix = removeSlideBackgroundXml(slide.bodyPrefix)
  delete slide.bgOwn
  slide.structureDirty = true
  const inherit = slideInheritanceCtx(opened.archive, slide.path)
  const inherited =
    (inherit.layoutXml
      ? parseBackground(inherit.layoutXml, {
          theme: inherit.theme,
          mediaRels: inherit.layoutMediaRels,
          themeMediaRels: inherit.themeMediaRels,
        })
      : undefined) ??
    (inherit.masterXml
      ? parseBackground(inherit.masterXml, {
          theme: inherit.theme,
          mediaRels: inherit.masterMediaRels,
          themeMediaRels: inherit.themeMediaRels,
        })
      : undefined)
  if (inherited) slide.background = inherited
  else delete slide.background
  cleanupSupersededSlideResources(opened, slide, previousXml, patchSlideXml(slide))
}

/**
 * Toggle "hide background graphics" (<p:sld showMasterSp="0">) and rebuild the
 * slide's decoration layer so rendering reflects the change immediately.
 */
export function setSlideBgGraphicsHidden(opened: OpenedPptx, slide: Slide, hidden: boolean): void {
  slide.bodyPrefix = patchSlideShowMasterSpXml(slide.bodyPrefix, hidden)
  if (hidden) slide.masterSpHidden = true
  else delete slide.masterSpHidden
  slide.structureDirty = true
  const inherit = slideInheritanceCtx(opened.archive, slide.path)
  const decorations = buildDecorations(
    opened.archive,
    slide.path,
    slide.bodyPrefix, // carries the fresh showMasterSp attribute
    slide,
    inherit.layoutXml,
    inherit.masterXml,
    {
      layoutPath: inherit.layoutPath,
      masterPath: inherit.masterPath,
      theme: inherit.theme,
      masterPlaceholders: inherit.masterPlaceholders,
      masterTextStyles: inherit.masterTextStyles,
      defaultTextStyle: inherit.defaultTextStyle,
    },
  )
  if (decorations.length) slide.decorations = decorations
  else delete slide.decorations
}

/** Layout/master inheritance bundle for one slide (theme + placeholder maps + part media rels). */
function slideInheritanceCtx(archive: PackageArchive, slidePath: string) {
  const chain = archive.resolveSlideChain(slidePath)
  const layoutXml = (chain.layoutPath ? archive.readText(chain.layoutPath) : undefined) ?? undefined
  const masterXml = (chain.masterPath ? archive.readText(chain.masterPath) : undefined) ?? undefined
  let theme: Theme | undefined
  if (chain.themePath) {
    const themeXml = archive.readText(chain.themePath)
    if (themeXml) {
      theme = slideTheme(archive, slidePath, parseTheme(themeXml))
      theme.clrMap = parseClrMap(masterXml, layoutXml, archive.readText(slidePath) ?? undefined)
    }
  }
  const presXml = archive.readText('ppt/presentation.xml')
  const masterMediaRels = chain.masterPath ? partMediaRels(archive, chain.masterPath) : undefined
  return {
    layoutPath: chain.layoutPath,
    masterPath: chain.masterPath,
    layoutXml,
    masterXml,
    theme,
    masterPlaceholders: masterXml
      ? parsePlaceholderMap(masterXml, theme, masterMediaRels)
      : undefined,
    masterTextStyles: masterXml
      ? parseMasterTextStyles(masterXml, theme, masterMediaRels)
      : undefined,
    defaultTextStyle: presXml ? parseDefaultTextStyle(presXml, theme) : undefined,
    layoutMediaRels: chain.layoutPath ? partMediaRels(archive, chain.layoutPath) : undefined,
    masterMediaRels,
    themeMediaRels: chain.themePath ? partMediaRels(archive, chain.themePath) : undefined,
  }
}

/**
 * Update a picture element's srcRect crop (0..1 fractions, null = full image).
 * Flags dirtySrcRect so save surgically patches <a:srcRect>; no other bytes are
 * touched. Returns whether the element was found and updated.
 */
export function editPictureSrcRect(
  slide: Slide,
  sourceId: string,
  srcRect: { l: number; t: number; r: number; b: number } | null,
  groupId?: string,
  frame?: PictureFrameChange,
): boolean {
  const none = !srcRect || (!srcRect.l && !srcRect.t && !srcRect.r && !srcRect.b)
  if (groupId) {
    // a member's crop is written into its slice of the group's bytes, at any depth
    const found = findGroupMember(slide, groupId, sourceId)
    const child = found?.chain.at(-1)
    if (!found || child?.type !== 'picture') return false
    const rect = none ? null : srcRect
    const prev = child.transform
    if (frame) child.transform = reframedTransform(prev, frame)
    const patch = (xml: string) => {
      const cropped = patchPictureSrcRect(xml, rect)
      return frame ? patchElementXfrm(child, cropped) : cropped
    }
    if (!patchGroupMemberXml(found.grp, found.chain, patch)) {
      child.transform = prev
      return false
    }
    child.srcRect = rect ?? undefined
    slide.structureDirty = true
    return true
  }
  const el = slide.elements.find((e) => e.id === sourceId && e.type === 'picture')
  if (!el) return false
  const pic = el as import('./types').PictureElement
  pic.srcRect = none ? undefined : srcRect
  pic.dirtySrcRect = true
  return true
}

/** A picture's new frame against the one it has, in its own axes: where the new left and top edges lie and the new size, as fractions of the present width and height. */
export interface PictureFrameChange {
  l: number
  t: number
  w: number
  h: number
}

/**
 * The transform after the frame changes: the picture turns and flips about its centre, so
 * the centre moves by the change seen through that turn and flip, whatever groups it is in.
 */
export function reframedTransform(
  t: SlideElement['transform'],
  frame: PictureFrameChange,
): SlideElement['transform'] {
  const { x, y, cx, cy } = t.offset
  const nx = Math.max(1, Math.round(cx * frame.w))
  const ny = Math.max(1, Math.round(cy * frame.h))
  const dx = (frame.l + frame.w / 2 - 0.5) * cx * (t.flipH ? -1 : 1)
  const dy = (frame.t + frame.h / 2 - 0.5) * cy * (t.flipV ? -1 : 1)
  const a = ((t.rot / 60000) * Math.PI) / 180
  const mx = x + cx / 2 + dx * Math.cos(a) - dy * Math.sin(a)
  const my = y + cy / 2 + dx * Math.sin(a) + dy * Math.cos(a)
  return {
    ...t,
    offset: { x: Math.round(mx - nx / 2), y: Math.round(my - ny / 2), cx: nx, cy: ny },
  }
}

/**
 * Change a shape's preset geometry ("Change Shape"): replace <a:prstGeom> (or
 * <a:custGeom>) with the new preset and a fresh <a:avLst/>, keeping transform,
 * fill, outline, and text. Byte surgery baked directly into originalXml.
 */
export function setShapePresetGeometry(slide: Slide, elementId: string, prst: string): boolean {
  if (!isPresetShapeType(prst)) return false
  const el = slide.elements.find((e) => e.id === elementId)
  if (!el || (el.type !== 'text' && el.type !== 'shape')) return false
  const xml = swapGeometryXml(patchedElementXml(el), presetGeomXml(prst))
  if (xml == null) return false
  el.dirty = el.dirtyTransform = el.dirtyFill = el.dirtyStroke = false
  el.dirtyPPr = undefined
  el.anchor.originalXml = xml
  const shape = el as TextElement
  shape.presetGeometry = prst
  delete shape.adjust
  delete shape.customGeometry
  slide.structureDirty = true
  unglueConnectorsFrom(slide, elementSpid(el))
  return true
}

/**
 * Replace a shape's geometry with a freeform path ("Edit Points"): <a:prstGeom>
 * or the previous <a:custGeom> becomes a single-path <a:custGeom> whose w/h are
 * the path space (callers pass the element extents so points are EMU). The
 * model's customGeometry is re-parsed from the written XML so the render matches
 * a reopen byte for byte. Byte surgery baked directly into originalXml.
 * A picture takes the path as the outline it is clipped to, with `srcRect` as
 * its crop when given.
 */
export function setShapeCustomGeometry(
  slide: Slide,
  elementId: string,
  geom: CustGeomPath,
  srcRect?: PictureSrcRect | null,
): boolean {
  if (!validCustGeomPath(geom)) return false
  const el = slide.elements.find((e) => e.id === elementId)
  if (!el || (el.type !== 'text' && el.type !== 'shape' && el.type !== 'picture')) return false
  if (el.type === 'picture' && srcRect !== undefined) {
    el.srcRect = cropOrNone(srcRect)
    el.dirtySrcRect = true
  }
  const xml = swapGeometryXml(patchedElementXml(el), custGeomXml(geom))
  if (xml == null) return false
  el.dirty = el.dirtyTransform = el.dirtyFill = el.dirtyStroke = el.dirtySrcRect = false
  el.dirtyPPr = undefined
  el.anchor.originalXml = xml
  applyCustomGeometryModel(el, xml)
  slide.structureDirty = true
  return true
}

/** The crop as the model holds it: a crop of nothing is no crop, as a reopened file has it. */
function cropOrNone(rect: PictureSrcRect | null): PictureSrcRect | undefined {
  return rect && (rect.l || rect.t || rect.r || rect.b) ? rect : undefined
}

/** A shape's or picture's bytes as a copy of it: its own id, no text and no placeholder link. */
function copyShapeXml(xml: string, nvId: number): string {
  return xml
    .replace(
      /(<p:cNvPr\s[^>]*\bid=["'])\d+(["'])/,
      (_m, pre: string, post: string) => `${pre}${nvId}${post}`,
    )
    .replace(
      /(<a16:creationId[^>]*\bid=")\{?[0-9A-Fa-f-]{36}\}?(")/,
      (_m, pre: string, post: string) =>
        `${pre}{${globalThis.crypto.randomUUID().toUpperCase()}}${post}`,
    )
    .replace(/<p:ph\b[^>]*(?:\/>|>[\s\S]*?<\/p:ph>)/, '')
    .replace(/<a:p>[\s\S]*<\/a:p>/, '<a:p/>')
}

/**
 * Copy of a shape or picture with the same formatting but no text and no placeholder
 * link, inserted directly above the source in z-order (Merge Shapes > Fragment pieces).
 */
export function duplicateShapeAbove(
  slide: Slide,
  elementId: string,
): TextElement | PictureElement | null {
  const idx = slide.elements.findIndex((e) => e.id === elementId)
  const el = slide.elements[idx]
  if (!el || (el.type !== 'text' && el.type !== 'shape' && el.type !== 'picture')) return null
  const nvId = nextCNvPrId(slide)
  const copy = structuredClone(el)
  copy.id = `spdup_${nvId}_${Date.now().toString(36)}`
  copy.anchor = {
    spIndex: idx + 1,
    originalXml: copyShapeXml(patchedElementXml(el), nvId),
    range: [0, 0],
  }
  copy.dirty = copy.dirtyTransform = copy.dirtyFill = copy.dirtyStroke = false
  copy.dirtySrcRect = false
  copy.dirtyPPr = undefined
  delete copy.placeholder
  delete copy.connection
  if (copy.nvId !== undefined) copy.nvId = String(nvId)
  if (copy.type !== 'picture' && copy.text) {
    copy.text = { ...copy.text, paragraphs: [{ runs: [{ text: '' }] }] }
  }
  ensureCreationId(copy)
  slide.elements.splice(idx + 1, 0, copy)
  slide.structureDirty = true
  return copy
}

function applyCustomGeometryModel(shape: TextElement | PictureElement, xml: string): void {
  const { cx, cy } = shape.transform.offset
  delete shape.presetGeometry
  delete shape.adjust
  if (shape.type !== 'picture') delete shape.noGeometry
  shape.customGeometry = parseCustGeom(xml, cx, cy)
}

/** Serialize adjust values as an <a:avLst> ("val" formulas only). */
function avLstXml(adjust: Record<string, number>): string {
  const gds = Object.entries(adjust)
    .map(([n, v]) => `<a:gd name="${n}" fmla="val ${Math.round(v)}"/>`)
    .join('')
  return `<a:avLst>${gds}</a:avLst>`
}

/** Adjust maps must be non-empty, with safe names and finite values (they go straight into XML). */
function validAdjust(adjust: Record<string, number>): boolean {
  const entries = Object.entries(adjust)
  return (
    entries.length > 0 && entries.every(([n, v]) => /^[A-Za-z0-9]+$/.test(n) && Number.isFinite(v))
  )
}

/** Replace the <a:avLst> inside <a:prstGeom> with the given adjust values; null without a prstGeom. */
function swapAvLstXml(xml: string, adjust: Record<string, number>): string | null {
  const open = /<a:prstGeom\b[^>]*?(\/?)>/.exec(xml)
  if (!open) return null
  const av = avLstXml(adjust)
  if (open[1] === '/') {
    const tag = open[0].slice(0, -2) + '>'
    return (
      xml.slice(0, open.index) + tag + av + '</a:prstGeom>' + xml.slice(open.index + open[0].length)
    )
  }
  const end = xml.indexOf('</a:prstGeom>', open.index)
  if (end < 0) return null
  const innerStart = open.index + open[0].length
  const inner = xml.slice(innerStart, end)
  const avRe = /<a:avLst\b[^>]*\/>|<a:avLst\b[\s\S]*?<\/a:avLst>/
  const newInner = avRe.test(inner) ? inner.replace(avRe, av) : av + inner
  return xml.slice(0, innerStart) + newInner + xml.slice(end)
}

/**
 * Set a shape's preset-geometry adjust values (the "yellow handle" edit):
 * rewrite <a:avLst> inside <a:prstGeom>, keeping everything else. Byte surgery
 * baked directly into originalXml (same contract as setShapePresetGeometry).
 */
export function setShapeAdjustValues(
  slide: Slide,
  elementId: string,
  adjust: Record<string, number>,
): boolean {
  if (!validAdjust(adjust)) return false
  const el = slide.elements.find((e) => e.id === elementId)
  if (!el || (el.type !== 'text' && el.type !== 'shape')) return false
  const xml = swapAvLstXml(patchedElementXml(el), adjust)
  if (xml == null) return false
  el.dirty = el.dirtyTransform = el.dirtyFill = el.dirtyStroke = false
  el.dirtyPPr = undefined
  el.anchor.originalXml = xml
  ;(el as TextElement).adjust = { ...adjust }
  slide.structureDirty = true
  return true
}

const presetGeomXml = (prst: string) => `<a:prstGeom prst="${prst}"><a:avLst/></a:prstGeom>`

/** Replace <a:prstGeom>/<a:custGeom> in a shape's XML with the given geometry; null if no anchor point exists. */
function swapGeometryXml(xml: string, geomXml: string): string | null {
  const existing =
    /<a:prstGeom\b[^>]*\/>|<a:prstGeom\b[\s\S]*?<\/a:prstGeom>|<a:custGeom\b[\s\S]*?<\/a:custGeom>/.exec(
      xml,
    )
  if (existing)
    return xml.slice(0, existing.index) + geomXml + xml.slice(existing.index + existing[0].length)
  // No explicit geometry (bare text boxes): insert after </a:xfrm> inside spPr
  const xfrmClose = /<\/a:xfrm>/.exec(xml)
  if (!xfrmClose) return null
  const at = xfrmClose.index + xfrmClose[0].length
  return xml.slice(0, at) + geomXml + xml.slice(at)
}

/**
 * Text-box vertical alignment (bodyPr anchor: t/ctr/b). Byte surgery baked directly into originalXml.
 */
export function setElementTextAnchor(
  slide: Slide,
  elementId: string,
  anchor: 'top' | 'middle' | 'bottom',
): boolean {
  const el = slide.elements.find((e) => e.id === elementId)
  if (!el || (el.type !== 'text' && el.type !== 'shape')) return false
  const t = el as TextElement
  if (!t.text) return false
  const xml = patchTextAnchorXml(patchedElementXml(el), anchor)
  if (xml == null) return false
  el.dirty = el.dirtyTransform = el.dirtyFill = el.dirtyStroke = false
  el.dirtyPPr = undefined
  el.anchor.originalXml = xml
  t.text.anchor = anchor
  slide.structureDirty = true
  return true
}

function patchTextAnchorXml(xml: string, anchor: 'top' | 'middle' | 'bottom'): string | null {
  const val = anchor === 'middle' ? 'ctr' : anchor === 'bottom' ? 'b' : 't'
  const m = /<a:bodyPr\b[^>]*?\/?>/.exec(xml)
  if (!m) return null
  const tag = m[0]
    .replace(/\s+anchor="[^"]*"/, '')
    .replace(/^<a:bodyPr/, `<a:bodyPr anchor="${val}"`)
  return xml.slice(0, m.index) + tag + xml.slice(m.index + m[0].length)
}

/** The same anchor on a member of a group at any depth, patched inside the group's bytes. */
export function setGroupChildTextAnchor(
  slide: Slide,
  groupId: string,
  childId: string,
  anchor: 'top' | 'middle' | 'bottom',
): boolean {
  const found = findGroupMember(slide, groupId, childId)
  const child = found?.chain.at(-1)
  if (!child || (child.type !== 'text' && child.type !== 'shape')) return false
  const t = child as TextElement
  if (!t.text) return false
  let done = false
  const ok = patchGroupMemberXml(found!.grp, found!.chain, (xml) => {
    const next = patchTextAnchorXml(xml, anchor)
    done = next != null
    return next ?? xml
  })
  if (!ok || !done) return false
  t.text.anchor = anchor
  slide.structureDirty = true
  return true
}

/**
 * Landing-time normalization for generated pages: the cloud html→pptx converter writes text
 * boxes without any autofit child, which PowerPoint reads as "do not autofit" — typing past
 * the frame overflows a box that never grows. Bare txBox bodies get spAutoFit, the default of
 * a PowerPoint-inserted text box; explicit noAutofit/normAutofit and autoshapes are kept.
 * Top-level elements only (mirrors the editor's autofit resize).
 */
export function autofitGeneratedTextBoxes(slide: Slide): number {
  let count = 0
  for (const el of slide.elements) {
    if ((el.type !== 'text' && el.type !== 'shape') || !el.txBox || !el.text) continue
    const body = /<a:bodyPr\b[^>]*?\/>|<a:bodyPr\b[^>]*>[\s\S]*?<\/a:bodyPr>/.exec(
      patchedElementXml(el),
    )
    if (!body || /<a:(?:noAutofit|normAutofit|spAutoFit)\b/.test(body[0])) continue
    if (setElementTextBodyProps(slide, el.id, { autofit: 'resize' })) count++
  }
  return count
}

/** Patch for setElementTextBodyProps; only the provided fields are written. */
export interface TextBodyPropsPatch {
  /** Text direction ('horz' clears the vert attribute) */
  vert?: 'horz' | 'eaVert' | 'vert' | 'vert270' | 'wordArtVert'
  /** Autofit mode (noAutofit / normAutofit / spAutoFit) */
  autofit?: 'none' | 'shrink' | 'resize'
  /** Internal margins (EMU); only the provided sides are written */
  insets?: Partial<{ l: number; t: number; r: number; b: number }>
  wrap?: boolean
  /** Column count (1 clears numCol and spcCol; at most 16, as the schema allows) */
  numCol?: number
  /** Gap between columns (EMU); written only while there is more than one column */
  spcCol?: number
  /** WordArt transform <a:prstTxWarp> (ST_TextShapeType); null is no transform */
  warp?: { prst: string; adj?: Record<string, number> } | null
  /** 3-D rotation and bevel of the text: <a:scene3d> / <a:sp3d> inside the bodyPr */
  text3d?: Shape3dPatch
}

/**
 * Text-box body properties (direction/autofit/insets/wrap/columns): <a:bodyPr> byte
 * surgery baked into originalXml, mirroring setElementTextAnchor.
 */
export function setElementTextBodyProps(
  slide: Slide,
  elementId: string,
  patch: TextBodyPropsPatch,
): boolean {
  const el = slide.elements.find((e) => e.id === elementId)
  if (!el || (el.type !== 'text' && el.type !== 'shape')) return false
  const xml = patchTextBodyPropsXml(el as TextElement, patchedElementXml(el), patch)
  if (xml == null) return false
  el.dirty = el.dirtyTransform = el.dirtyFill = el.dirtyStroke = false
  el.dirtyPPr = undefined
  el.anchor.originalXml = xml
  slide.structureDirty = true
  return true
}

/** Text-body properties of a group member at any depth (same semantics as setElementTextBodyProps). */
export function setGroupChildTextBodyProps(
  slide: Slide,
  groupId: string,
  childId: string,
  patch: TextBodyPropsPatch,
): boolean {
  const found = findGroupMember(slide, groupId, childId)
  const child = found?.chain.at(-1)
  if (!child || (child.type !== 'text' && child.type !== 'shape')) return false
  let done = false
  const ok = patchGroupMemberXml(found!.grp, found!.chain, (xml) => {
    const next = patchTextBodyPropsXml(child as TextElement, xml, patch)
    done = next != null
    return next ?? xml
  })
  if (!ok || !done) return false
  slide.structureDirty = true
  return true
}

/** The element XML with its <a:bodyPr> patched, and the model updated to match; null without a text body. */
function patchTextBodyPropsXml(
  t: TextElement,
  xml: string,
  patch: TextBodyPropsPatch,
): string | null {
  if (!t.text) return null
  const whole = /<a:bodyPr\b[^>]*?\/>|<a:bodyPr\b[^>]*>[\s\S]*?<\/a:bodyPr>/.exec(xml)
  if (!whole) return null
  const bodyXml = whole[0]
  const selfClosing = !bodyXml.includes('</a:bodyPr>')
  let openTag = selfClosing
    ? bodyXml.slice(0, -2).trimEnd() + '>'
    : bodyXml.slice(0, bodyXml.indexOf('>') + 1)
  let inner = selfClosing
    ? ''
    : bodyXml.slice(bodyXml.indexOf('>') + 1, bodyXml.lastIndexOf('</a:bodyPr>'))

  const setAttr = (name: string, value: string | null) => {
    openTag = openTag.replace(new RegExp(`\\s+${name}="[^"]*"`), '')
    if (value != null) openTag = openTag.replace(/^<a:bodyPr/, `<a:bodyPr ${name}="${value}"`)
  }

  if (patch.vert !== undefined) setAttr('vert', patch.vert === 'horz' ? null : patch.vert)
  if (patch.wrap !== undefined) setAttr('wrap', patch.wrap ? 'square' : 'none')
  if (patch.insets) {
    for (const side of ['l', 't', 'r', 'b'] as const) {
      const v = patch.insets[side]
      if (v != null) setAttr(`${side}Ins`, String(Math.max(0, Math.round(v))))
    }
  }
  const numCol =
    patch.numCol !== undefined
      ? Math.min(16, Math.max(1, Math.round(patch.numCol)))
      : (t.text.numCol ?? 1)
  if (patch.numCol !== undefined) setAttr('numCol', numCol > 1 ? String(numCol) : null)
  if (patch.numCol !== undefined || patch.spcCol !== undefined) {
    const gap = Math.max(0, Math.round(patch.spcCol ?? t.text.spcCol ?? 0))
    setAttr('spcCol', numCol > 1 && gap > 0 ? String(gap) : null)
  }
  if (patch.autofit) {
    inner = inner.replace(
      /<a:(?:noAutofit|normAutofit|spAutoFit)\b[^>]*?\/>|<a:(?:noAutofit|normAutofit|spAutoFit)\b[^>]*>[\s\S]*?<\/a:(?:noAutofit|normAutofit|spAutoFit)>/,
      '',
    )
    const child =
      patch.autofit === 'none'
        ? '<a:noAutofit/>'
        : patch.autofit === 'shrink'
          ? '<a:normAutofit/>'
          : '<a:spAutoFit/>'
    // schema order: the autofit choice sits after <a:prstTxWarp> when present, else first
    const warp = /<a:prstTxWarp\b(?:[^>]*?\/>|[\s\S]*?<\/a:prstTxWarp>)/.exec(inner)
    const at = warp ? warp.index + warp[0].length : 0
    inner = inner.slice(0, at) + child + inner.slice(at)
  }

  if (patch.warp !== undefined) {
    inner = inner.replace(/<a:prstTxWarp\b(?:[^>]*?\/>|[\s\S]*?<\/a:prstTxWarp>)/, '')
    const w = patch.warp
    if (w && /^text[A-Za-z0-9]+$/.test(w.prst) && w.prst !== 'textNoShape') {
      // first child of the bodyPr; PowerPoint writes the avLst even when it is empty
      inner = `<a:prstTxWarp prst="${w.prst}">${w.adj && Object.keys(w.adj).length ? avLstXml(w.adj) : '<a:avLst/>'}</a:prstTxWarp>${inner}`
    }
  }
  if (patch.text3d && has3dPatch(patch.text3d)) {
    const kids = topLevelChildren(inner, 0, inner.length)
    const scene = kids.find((c) => c.name === 'a:scene3d')
    const sp3d = kids.find((c) => c.name === 'a:sp3d')
    const next = patch3dXml(
      scene && inner.slice(scene.start, scene.end),
      sp3d && inner.slice(sp3d.start, sp3d.end),
      patch.text3d,
    )
    // schema order: after the warp and autofit, ahead of flatTx / extLst
    const at =
      scene?.start ??
      sp3d?.start ??
      kids.find((c) => c.name === 'a:flatTx' || c.name === 'a:extLst')?.start ??
      inner.length
    let out = inner
    for (const c of [scene, sp3d].filter((c) => !!c).sort((x, y) => y.start - x.start))
      out = out.slice(0, c.start) + out.slice(c.end)
    inner = out.slice(0, at) + next.scene3d + next.sp3d + out.slice(at)
  }

  const rebuilt = inner ? `${openTag}${inner}</a:bodyPr>` : `${openTag.slice(0, -1).trimEnd()}/>`
  xml = xml.slice(0, whole.index) + rebuilt + xml.slice(whole.index + bodyXml.length)
  if (patch.warp !== undefined) {
    const w = patch.warp
    if (w && /^text[A-Za-z0-9]+$/.test(w.prst) && w.prst !== 'textNoShape')
      t.text.txWarp = {
        prst: w.prst,
        ...(w.adj && Object.keys(w.adj).length ? { adj: w.adj } : {}),
      }
    else delete t.text.txWarp
  }
  if (patch.text3d && has3dPatch(patch.text3d)) {
    const scene = patchScene3dModel(t.text.scene3d, patch.text3d)
    if (scene) t.text.scene3d = scene
    else delete t.text.scene3d
  }
  // Mirror into the parsed model so re-renders see the new values without a reparse
  if (patch.vert !== undefined) {
    if (patch.vert === 'horz') delete t.text.vert
    else t.text.vert = patch.vert
  }
  if (patch.wrap !== undefined) t.text.wrap = patch.wrap
  if (patch.insets) {
    const base = { l: 91440, t: 45720, r: 91440, b: 45720, ...(t.text.insets ?? {}) }
    if (patch.insets.l != null) base.l = Math.max(0, Math.round(patch.insets.l))
    if (patch.insets.t != null) base.t = Math.max(0, Math.round(patch.insets.t))
    if (patch.insets.r != null) base.r = Math.max(0, Math.round(patch.insets.r))
    if (patch.insets.b != null) base.b = Math.max(0, Math.round(patch.insets.b))
    t.text.insets = base
  }
  if (patch.numCol !== undefined || patch.spcCol !== undefined) {
    if (numCol > 1) {
      t.text.numCol = numCol
      t.text.spcCol = Math.max(0, Math.round(patch.spcCol ?? t.text.spcCol ?? 0))
    } else {
      delete t.text.numCol
      delete t.text.spcCol
    }
  }
  if (patch.autofit) {
    t.text.autofit = patch.autofit
    if (patch.autofit !== 'shrink') {
      delete t.text.fontScale
      delete t.text.lnSpcReduction
    }
  }
  return xml
}

export { has3dPatch }
export type { EffectLstPatch, ReflectionPatch, Rot3d, ShadowPatch, Shape3dPatch }

/** Patch for setElementEffects; null clears an effect, undefined leaves it untouched. */
export interface EffectsPatch extends EffectLstPatch, Shape3dPatch {}

/**
 * Shape/picture effects (shadow / glow / soft edge): <a:effectLst> byte surgery inside
 * the element's <p:spPr>, mirroring setElementTextBodyProps. Untouched effectLst children
 * (fillOverlay, reflection, ...) are preserved and the list is re-emitted in schema order;
 * an emptied effectLst is removed entirely.
 */
export function setElementEffects(slide: Slide, elementId: string, patch: EffectsPatch): boolean {
  const el = slide.elements.find((e) => e.id === elementId)
  if (!el || (el.type !== 'text' && el.type !== 'shape' && el.type !== 'picture')) return false
  const xml = patchEffectsXml(patchedElementXml(el), patch)
  if (xml == null) return false
  el.dirty = el.dirtyTransform = el.dirtyFill = el.dirtyStroke = false
  el.dirtyPPr = undefined
  el.anchor.originalXml = xml
  mirrorEffects(el, patch)
  slide.structureDirty = true
  return true
}

/** The same effects on a member of a group at any depth, patched inside the group's bytes. */
export function setGroupChildEffects(
  slide: Slide,
  groupId: string,
  childId: string,
  patch: EffectsPatch,
): boolean {
  const found = findGroupMember(slide, groupId, childId)
  const child = found?.chain.at(-1)
  if (!child || (child.type !== 'text' && child.type !== 'shape' && child.type !== 'picture'))
    return false
  let patched = false
  const ok = patchGroupMemberXml(found!.grp, found!.chain, (xml) => {
    const next = patchEffectsXml(xml, patch)
    patched = next != null
    return next ?? xml
  })
  if (!ok || !patched) return false
  mirrorEffects(child, patch)
  slide.structureDirty = true
  return true
}

/** The element's bytes with the effectLst of its spPr patched; null when it has no spPr. */
function patchEffectsXml(xml: string, patch: EffectsPatch): string | null {
  const spPrM = /<p:spPr\b[^>]*>[\s\S]*?<\/p:spPr>/.exec(xml)
  if (!spPrM) return null
  let spPr = spPrM[0]

  // spPr's OWN children: a:ln / a:blip may carry an effectLst/extLst of their own
  const spPrInnerStart = spPr.indexOf('>') + 1
  let spPrInnerEnd = spPr.lastIndexOf('</p:spPr>')
  let direct = topLevelChildren(spPr, spPrInnerStart, spPrInnerEnd)
  if (has3dPatch(patch)) {
    const scene = direct.find((c) => c.name === 'a:scene3d')
    const sp3d = direct.find((c) => c.name === 'a:sp3d')
    const next = patch3dXml(
      scene && spPr.slice(scene.start, scene.end),
      sp3d && spPr.slice(sp3d.start, sp3d.end),
      patch,
    )
    // schema order: scene3d then sp3d, after effectLst and before extLst
    const at = scene?.start ?? sp3d?.start ?? direct.find((c) => c.name === 'a:extLst')?.start
    const cut = [scene, sp3d].filter((c) => !!c).sort((x, y) => y.start - x.start)
    let out = spPr
    for (const c of cut) out = out.slice(0, c.start) + out.slice(c.end)
    const pos = at ?? spPrInnerEnd
    spPr = out.slice(0, pos) + next.scene3d + next.sp3d + out.slice(pos)
    spPrInnerEnd = spPr.lastIndexOf('</p:spPr>')
    direct = topLevelChildren(spPr, spPrInnerStart, spPrInnerEnd)
  }
  const lst = direct.find((c) => c.name === 'a:effectLst')
  const lstInner = lst
    ? /^<a:effectLst\b[^>]*>([\s\S]*)<\/a:effectLst>$/.exec(spPr.slice(lst.start, lst.end))?.[1]
    : undefined
  // PowerPoint states an empty list next to a 3-D scene: a shape with scene3d or sp3d has
  // an <a:effectLst/> even when no effect is left in it
  const has3d = direct.some((c) => c.name === 'a:scene3d' || c.name === 'a:sp3d')
  const touchesList =
    patch.shadow !== undefined ||
    patch.glow !== undefined ||
    patch.reflection !== undefined ||
    patch.softEdge !== undefined
  // a 3-D pick alone leaves the list it finds as it is
  if (!touchesList && (lst || !has3d)) {
    return xml.slice(0, spPrM.index) + spPr + xml.slice(spPrM.index + spPrM[0].length)
  }
  const inner = patchEffectLstInner(lstInner, patch)
  const rebuilt = inner ? `<a:effectLst>${inner}</a:effectLst>` : has3d ? '<a:effectLst/>' : ''
  if (lst) {
    spPr = spPr.slice(0, lst.start) + rebuilt + spPr.slice(lst.end)
  } else if (rebuilt) {
    // schema order: effectLst sits after ln, before scene3d/sp3d/extLst
    const anchor = direct.find(
      (c) => c.name === 'a:scene3d' || c.name === 'a:sp3d' || c.name === 'a:extLst',
    )
    const at = anchor ? anchor.start : spPrInnerEnd
    spPr = spPr.slice(0, at) + rebuilt + spPr.slice(at)
  }
  return xml.slice(0, spPrM.index) + spPr + xml.slice(spPrM.index + spPrM[0].length)
}

/** Mirror into the parsed model so re-renders see the new values without a reparse */
function mirrorEffects(el: SlideElement, patch: EffectsPatch): void {
  const eff = el as {
    shadow?: ShadowEffect
    glow?: GlowEffect
    reflection?: ReflectionEffect
    softEdge?: number
    scene3d?: Scene3D
  }
  if (patch.shadow !== undefined) {
    if (patch.shadow === null) delete eff.shadow
    else {
      const s = patch.shadow
      eff.shadow = {
        color: s.color,
        blurRad: Math.max(0, Math.round(s.blurRad)),
        dist: Math.max(0, Math.round(s.dist)),
        dirDeg: ((s.dirDeg % 360) + 360) % 360,
        ...(s.inner ? { inner: true } : {}),
        ...(s.sx != null && s.sx !== 1 && !s.inner ? { sx: s.sx } : {}),
        ...(s.sy != null && s.sy !== 1 && !s.inner ? { sy: s.sy } : {}),
        ...(s.kxDeg && !s.inner ? { kxDeg: s.kxDeg } : {}),
        ...(s.kyDeg && !s.inner ? { kyDeg: s.kyDeg } : {}),
        ...(s.algn && !s.inner ? { algn: s.algn } : {}),
      }
    }
  }
  if (patch.glow !== undefined) {
    if (patch.glow === null) delete eff.glow
    else {
      const g = patch.glow
      // a theme colour is drawn as a reopen will read it: with the saturation the file states
      const m = /^#?([0-9a-fA-F]{6})([0-9a-fA-F]{2})?$/.exec(g.color.trim())
      const color =
        g.scheme && m
          ? applyColorMods(`#${m[1]}`, { 'a:satMod': { '@_val': String(GLOW_SAT_MOD) } }).slice(
              0,
              7,
            ) + (m[2] ?? '')
          : g.color
      eff.glow = { color, radius: Math.max(0, Math.round(g.radius)) }
    }
  }
  if (patch.reflection !== undefined) {
    if (patch.reflection === null) delete eff.reflection
    else {
      eff.reflection = {
        blurRad: Math.max(0, Math.round(patch.reflection.blurRad)),
        startA: Math.max(0, Math.min(1, patch.reflection.startA)),
        endPos: Math.max(0, Math.min(1, patch.reflection.endPos)),
        dist: Math.max(0, Math.round(patch.reflection.dist)),
        endA: Math.max(0, Math.min(1, patch.reflection.endA ?? 0.003)),
      }
    }
  }
  if (patch.softEdge !== undefined) {
    if (patch.softEdge === null) delete eff.softEdge
    else eff.softEdge = Math.max(0, Math.round(patch.softEdge))
  }
  if (has3dPatch(patch)) {
    const scene = patchScene3dModel(eff.scene3d, patch)
    if (scene) eff.scene3d = scene
    else delete eff.scene3d
  }
}

/** A theme-linked solid fill: written as a schemeClr node, shown as the slide's theme resolves it. */
export type SchemeFillPatch = SchemeColorSpec

/** The #RRGGBB a theme pick shows on this slide: its slot through the colour map, then the shade. */
export function resolveSchemePick(
  archive: PackageArchive,
  slide: Slide,
  spec: SchemeColorSpec,
): string {
  schemeClrNodeXml(spec)
  const theme = isMasterPartPath(slide.path)
    ? partTheme(archive, slide.path)
    : slideThemeContext(archive, slide.path, archive.readText(slide.path) ?? '').theme
  const mod = (v: number | undefined) => (v === undefined ? undefined : { '@_val': String(v) })
  const hex = resolveColorNode(
    {
      'a:schemeClr': {
        '@_val': spec.scheme,
        'a:lumMod': mod(spec.lumMod),
        'a:lumOff': mod(spec.lumOff),
      },
    },
    theme,
  )
  if (!hex) throw new Error(`the theme of this slide has no colour for "${spec.scheme}"`)
  return hex.slice(0, 7).toUpperCase()
}

export interface ThemePaletteCell extends SchemeColorSpec {
  /** #RRGGBB the cell shows on this slide */
  hex: string
}

/** PowerPoint's theme colour grid for this slide: the ten slots, then five shade rows. */
export function themePalette(archive: PackageArchive, slide: Slide): ThemePaletteCell[][] {
  const base = LINKABLE_SCHEME_SLOTS.map((scheme) => ({
    scheme,
    hex: resolveSchemePick(archive, slide, { scheme }),
  }))
  const shades = base.map((b) => themeShadeMods(hexLuminance(b.hex)))
  return [
    base,
    ...[0, 1, 2, 3, 4].map((row) =>
      base.map((b, col) => {
        const spec = { scheme: b.scheme, ...shades[col]![row] }
        return { ...spec, hex: resolveSchemePick(archive, slide, spec) }
      }),
    ),
  ]
}

export function isSchemeFillPatch(fill: unknown): fill is SchemeFillPatch {
  return typeof fill === 'object' && fill !== null && 'scheme' in fill
}

/**
 * Shape fill (top-level or one-level group child). The XML patch is baked into
 * the owning fragment so a dropped picture fill can immediately release its
 * obsolete relationship and unshared media.
 */
export function setElementFill(
  opened: OpenedPptx,
  slide: Slide,
  elementId: string,
  fill: string | GradientFillPatch | SchemeFillPatch,
  opts: { groupId?: string } = {},
): boolean {
  let grp: GroupElement | undefined
  let child: SlideElement | undefined
  let el: SlideElement | undefined
  if (opts.groupId) {
    const found = findGroupChild(slide, opts.groupId, elementId)
    if (
      !found ||
      (found.child.type !== 'text' && found.child.type !== 'shape') ||
      !found.child.nvId
    )
      return false
    ;({ grp, child } = found)
  } else {
    el = slide.elements.find((candidate) => candidate.id === elementId)
    if (!el || (el.type !== 'text' && el.type !== 'shape')) return false
  }

  // A theme-linked pick writes a schemeClr (refused up front when the slot or a
  // modifier is out of range); every other pick writes what it always did.
  const patch: FillPatch = isSchemeFillPatch(fill) ? { schemeClrXml: schemeClrNodeXml(fill) } : fill
  const prev = ((child ?? el) as TextElement | undefined)?.fill
  // the written node keeps the alpha of a solid fill it replaces, so the model does too
  const keptAlpha =
    prev?.type === 'solid' && /^#[0-9a-f]{8}$/i.test(prev.color) ? prev.color.slice(7) : ''
  const model = isSchemeFillPatch(fill)
    ? { type: 'solid' as const, color: resolveSchemePick(opened.archive, slide, fill) + keptAlpha }
    : typeof fill === 'string'
      ? fill === 'none'
        ? { type: 'none' as const }
        : { type: 'solid' as const, color: fill }
      : (() => {
          const path = fill.path ?? (fill.radial ? ('circle' as const) : undefined)
          return {
            type: 'gradient' as const,
            stops: fill.stops,
            ...(fill.angle != null ? { angle: fill.angle } : {}),
            ...(path ? { path } : {}),
            ...(path && fill.fillTo ? { fillTo: fill.fillTo } : {}),
          }
        })()
  const previousXml = patchSlideXml(slide)
  if (grp && child) {
    if (!patchGroupChildXml(grp, child, (xml) => patchElementFill(xml, patch))) return false
    ;(child as TextElement).fill = model
  } else if (el) {
    el.anchor.originalXml = patchAnchorXml(
      el,
      patchedElementXml(el),
      (x) => patchElementFill(x, patch),
      true,
    )
    ;(el as TextElement).fill = model
    el.dirty = el.dirtyTransform = el.dirtyFill = el.dirtyStroke = false
    el.dirtyPPr = undefined
  }
  slide.structureDirty = true
  cleanupSupersededSlideResources(opened, slide, previousXml, patchSlideXml(slide))
  return true
}

/**
 * Shape picture/texture fill (top-level or one-level group child): lands the
 * image in the package (media + rels), or reuses an already-landed media path
 * (applying one pick to many shapes only adds rels), then replaces the spPr
 * fill node with a blipFill, byte surgery baked directly into originalXml.
 * tile repeats the image at natural size (texture), stretch maps it onto the
 * bounds. Returns the mediaPath (render-layer decoding / reuse), null on failure.
 */
export function setElementImageFill(
  opened: OpenedPptx,
  slide: Slide,
  elementId: string,
  source: { bytes: Uint8Array; ext: string } | { mediaPath: string },
  opts: { tile?: boolean; groupId?: string } = {},
): string | null {
  // Resolve the target before touching the package: a failed lookup must not
  // leave an orphaned media part behind (multi-target fills would grow the
  // archive on every failed attempt).
  let grp: GroupElement | undefined
  let child: SlideElement | undefined
  let el: SlideElement | undefined
  if (opts.groupId) {
    const found = findGroupChild(slide, opts.groupId, elementId)
    if (
      !found ||
      (found.child.type !== 'text' && found.child.type !== 'shape') ||
      !found.child.nvId
    )
      return null
    ;({ grp, child } = found)
  } else {
    el = slide.elements.find((e) => e.id === elementId)
    if (!el || (el.type !== 'text' && el.type !== 'shape')) return null
  }
  const previousXml = patchSlideXml(slide)
  let rid: string
  let mediaPath: string
  if ('bytes' in source) {
    const added = addImageMediaAndRel(opened, slide, source.bytes, source.ext)
    if (!added) return null
    ;({ rid, mediaPath } = added)
  } else {
    mediaPath = source.mediaPath
    if (!opened.archive.entries.has(mediaPath)) return null
    const existing = imageRelFor(opened.archive, slide, mediaPath)
    if (!existing) return null
    rid = existing
  }
  const rawFillXml =
    `<a:blipFill rotWithShape="1"><a:blip r:embed="${rid}"/>` +
    (opts.tile
      ? '<a:tile tx="0" ty="0" sx="100000" sy="100000" flip="none" algn="tl"/>'
      : '<a:stretch><a:fillRect/></a:stretch>') +
    '</a:blipFill>'
  const model = {
    type: 'image' as const,
    mediaRef: mediaPath,
    mode: opts.tile ? ('tile' as const) : ('stretch' as const),
    // mirror what parse restores from the <a:tile> node, so the pre-save
    // render already tiles at the natural (zoom-scaled) size
    ...(opts.tile ? { tile: { tx: 0, ty: 0, sx: 1, sy: 1, algn: 'tl' } } : {}),
  }
  if (grp && child) {
    if (!patchGroupChildXml(grp, child, (xml) => patchElementFill(xml, { rawFillXml }))) return null
    ;(child as TextElement).fill = model
  } else if (el) {
    const xml = patchAnchorXml(
      el,
      patchedElementXml(el),
      (x) => patchElementFill(x, { rawFillXml }),
      true,
    )
    el.dirty = el.dirtyTransform = el.dirtyFill = el.dirtyStroke = false
    el.dirtyPPr = undefined
    el.anchor.originalXml = xml
    ;(el as TextElement).fill = model
  }
  slide.structureDirty = true
  cleanupSupersededSlideResources(opened, slide, previousXml, patchSlideXml(slide))
  return mediaPath
}

/**
 * Withhold a picture, video or audio shape from the model, or stop withholding it
 * (`label` null/empty clears). A `label` puts `go:redact` in the element's
 * `<a:spPr><a:extLst>` — the one extension slot a picture has, since `p:nvPicPr`
 * admits only `cNvPr` + `cNvPicPr` and `cNvPr` takes attributes alone, which the
 * reader's own alt text already uses.
 *
 * The words of a *text* element are withheld through `TextRun.redact` on the edit
 * path instead, because a run is a finer unit than an element and the text-edit
 * pipeline already carries run attributes.
 *
 * Byte surgery on `originalXml` with no separate dirty flag, exactly as
 * `setPictureOpacity` does for `a:alphaModFix`: a picture's shape properties are
 * never regenerated from the model, so this is the only place the mark can live.
 */
export function setElementRedaction(slide: Slide, sourceId: string, label: string | null): boolean {
  const el = slide.elements.find((e) => e.id === sourceId && e.type === 'picture')
  if (!el) return false
  const pic = el as import('./types').PictureElement
  const clean = (label ?? '').trim()
  const next = clean
    ? syncRedactExt(patchedElementXml(el), 'p:spPr', clean)
    : stripRedactExt(patchedElementXml(el))
  if (next === patchedElementXml(el)) return false
  if (clean) pic.redact = clean
  else delete pic.redact
  el.dirty = el.dirtyTransform = el.dirtyFill = el.dirtyStroke = false
  el.dirtySrcRect = false
  el.dirtyPPr = undefined
  el.anchor.originalXml = next
  slide.structureDirty = true
  return true
}

/**
 * Whole-picture opacity (0..1; ≥1 clears alphaModFix). Byte surgery on the
 * <a:blip> child, baked directly into originalXml (no separate dirty flag).
 */
export function setPictureOpacity(slide: Slide, sourceId: string, opacity: number): boolean {
  const el = slide.elements.find((e) => e.id === sourceId && e.type === 'picture')
  if (!el) return false
  const pic = el as import('./types').PictureElement
  let xml = patchedElementXml(el)
  xml = xml.replace(/<a:alphaModFix\b[^>]*\/>|<a:alphaModFix\b[^>]*>[\s\S]*?<\/a:alphaModFix>/, '')
  const v = Math.max(0, Math.min(1, opacity))
  if (v < 0.999) {
    const amt = `<a:alphaModFix amt="${Math.round(v * 100000)}"/>`
    if (/<a:blip\b[^>]*\/>/.test(xml)) {
      xml = xml.replace(/<a:blip\b([^>]*)\/>/, `<a:blip$1>${amt}</a:blip>`)
    } else if (/<a:blip\b[^>]*>/.test(xml)) {
      xml = xml.replace(/(<a:blip\b[^>]*>)/, `$1${amt}`)
    } else {
      return false
    }
    pic.opacity = v
  } else {
    delete pic.opacity
  }
  el.dirty = el.dirtyTransform = el.dirtyFill = el.dirtyStroke = false
  el.dirtySrcRect = false
  el.dirtyPPr = undefined
  el.anchor.originalXml = xml
  slide.structureDirty = true
  return true
}

/** A picture style: the frame's shape, its outline and its effects, set together */
export interface PictureStyle {
  prst: string
  adjust?: Record<string, number>
  outline?: PictureOutline
  shadow?: NonNullable<EffectsPatch['shadow']>
  reflection?: NonNullable<EffectsPatch['reflection']>
  softEdge?: number
  /** the frames with a raised edge: its bevel, the light on it and the contour colour */
  bevel?: NonNullable<EffectsPatch['bevel']>
  lightRig?: EffectsPatch['lightRig']
  contour?: NonNullable<EffectsPatch['contour']>
  /** the styles that turn the picture or give it depth: camera, material, depth and the colour of its walls */
  camera?: NonNullable<EffectsPatch['camera']>
  material?: string
  extrusion?: number
  extrusionColor?: string
  /** the colour behind the picture, darkened: `shade` is what is left of it (0..1) */
  fill?: PictureBackFill
}

export interface PictureFormatPatch extends Omit<PictureXmlPatch, 'outline' | 'imgEffects'> {
  style?: PictureStyle
  /** Crop to Shape: the frame's preset geometry alone */
  geometry?: string
  /** Saturation, colour temperature, artistic effect; null takes them all back */
  imageEffects?: PictureImageEffects | null
  /** The picture with `imageEffects` applied, which becomes the main blip */
  baked?: { base64: string; ext: string }
}

/** A picture on the slide, or one inside a top-level group at any depth */
export interface PictureTarget {
  elementId: string
  groupId?: string
  /** this picture's own `baked` image and effects, over the patch's */
  baked?: { base64: string; ext: string }
  imageEffects?: PictureImageEffects | null
}

const mediaExt = (path: string) => /\.([a-z0-9]+)$/i.exec(path)?.[1]?.toLowerCase() ?? ''

/**
 * The part image effects are worked out from: the imgProps layer when this app
 * can decode it, else the main blip (a PowerPoint layer is JPEG XR), which then
 * becomes the layer with the effects it shows burnt in.
 */
export function pictureEffectBase(pic: import('./types').PictureElement): {
  path: string
  burnIn: boolean
} {
  if (pic.layerRef && isSupportedImageExt(mediaExt(pic.layerRef)))
    return { path: pic.layerRef, burnIn: false }
  return { path: pic.mediaRef, burnIn: !!pic.layerRef || !!pic.layerBurnt }
}

/**
 * Recolor, corrections, image effects, a picture style, or Reset Picture, on
 * each target. The scheme colors of a recolor resolve against the slide's theme,
 * so the slide is reparsed: element ids change, and the pictures are found back
 * by their position. A picture inside <mc:AlternateContent> is patched in the
 * branch it is modelled from, and a sibling p:pic branch takes the same patch.
 */
export function formatPictures(
  opened: OpenedPptx,
  slideIndex: number,
  targets: PictureTarget[],
  patch: PictureFormatPatch,
): { slide: Slide; targets: Array<{ elementId: string; groupId?: string }> } | null {
  const slide = opened.deck.slides[slideIndex]
  if (!slide) return null
  const { style, geometry, imageEffects, baked: sharedBaked, ...rest } = patch
  const restyle = !!style || !!patch.reset
  const prst = style?.prst ?? geometry
  if (prst && !isPresetShapeType(prst)) return null
  const previousXml = patchSlideXml(slide)
  const paths: number[][] = []
  let changed = false
  for (const target of targets) {
    const top = target.groupId ?? target.elementId
    const topIndex = slide.elements.findIndex((e) => e.id === top)
    const member = target.groupId ? findGroupMember(slide, target.groupId, target.elementId) : null
    const el = target.groupId ? member?.chain.at(-1) : slide.elements[topIndex]
    if (!el || el.type !== 'picture' || el.model3d) continue
    const pic = el as import('./types').PictureElement
    // the indexes from the slide down to the picture, to find it back after the reparse
    const path = [topIndex]
    let level = member ? member.grp.children : []
    for (const link of member?.chain ?? []) {
      path.push(level.indexOf(link))
      level = link.type === 'group' ? (link as GroupElement).children : []
    }
    let imgEffects: PictureXmlPatch['imgEffects']
    const ownEffects = target.imageEffects !== undefined ? target.imageEffects : imageEffects
    if (ownEffects !== undefined || patch.reset) {
      const base = pictureEffectBase(pic)
      const wanted = patch.reset ? null : (ownEffects ?? null)
      const image = target.baked ?? sharedBaked
      const xmlNow = target.groupId ? '' : patchedElementXml(el)
      const others = !patch.reset && keepsOtherImageEffects(xmlNow, base.burnIn)
      if (hasImageEffects(wanted) || others) {
        const added = image
          ? addImageMediaAndRel(opened, slide, Buffer.from(image.base64, 'base64'), image.ext)
          : null
        if (!added) continue
        imgEffects = {
          effects: wanted,
          blipRid: added.rid,
          burnIn: base.burnIn,
          // an ordinary image relationship: PowerPoint takes a layer relationship to mean JPEG XR
          layerRid: addSlideMediaRel(opened, slide, base.path),
        }
      } else if (pic.layerRef && !base.burnIn) {
        imgEffects = { effects: null, blipRid: addSlideMediaRel(opened, slide, base.path) }
      } else if (ownEffects !== undefined) {
        // a layer this app cannot read: the picture as it shows is all there is to go back to
        imgEffects = { effects: null, burnIn: base.burnIn }
      }
    }
    // One p:pic at a time: the picture's own, or a branch of its AlternateContent
    const restyled = (picXml: string): string => {
      let xml = patchPictureXml(picXml, {
        ...rest,
        ...(imgEffects ? { imgEffects } : {}),
        // a style with no frame states that it has none
        ...(style ? { outline: style.outline ?? 'none' } : {}),
        ...(restyle ? { backFill: style?.fill ?? null } : {}),
      })
      if (xml == null) return picXml
      if (geometry && !style) xml = swapGeometryXml(xml, presetGeomXml(geometry)) ?? xml
      if (!restyle) return xml
      const geom = style
        ? `<a:prstGeom prst="${style.prst}">${style.adjust ? avLstXml(style.adjust) : '<a:avLst/>'}</a:prstGeom>`
        : presetGeomXml('rect')
      xml = swapGeometryXml(xml, geom)
      if (xml == null) return picXml
      // worked out on a copy: a pick that changes nothing must leave the picture as it was
      const probe = {
        ...el,
        anchor: { ...el.anchor, originalXml: xml },
        dirty: false,
        dirtyTransform: false,
        dirtyFill: false,
        dirtyStroke: false,
        dirtySrcRect: false,
        dirtyPPr: undefined,
      } as typeof el
      setElementEffects({ ...slide, elements: [probe] }, probe.id, {
        shadow: style?.shadow ?? null,
        glow: null,
        reflection: style?.reflection ?? null,
        softEdge: style?.softEdge ?? null,
        // a style states its whole 3-D part, so the one before leaves nothing behind
        camera: style?.camera ?? null,
        material: style?.material ?? null,
        extrusion: style?.extrusion ?? null,
        extrusionColor: style?.extrusionColor ?? null,
        bevelBottom: null,
        bevel: style?.bevel ?? null,
        contour: style?.contour ?? null,
        lightRig: style?.lightRig ?? null,
      })
      return probe.anchor.originalXml
    }
    if (member) {
      let touched = false
      patchGroupMemberXml(member.grp, member.chain, (xml) => {
        const next = patchAnchorXml(el, xml, restyled, true)
        touched = next !== xml
        return next
      })
      if (!touched) continue
    } else {
      const bakedXml = patchedElementXml(el)
      const xml = patchAnchorXml(el, bakedXml, restyled, true)
      if (xml === bakedXml) continue
      el.dirty = el.dirtyTransform = el.dirtyFill = el.dirtyStroke = el.dirtySrcRect = false
      el.dirtyPPr = undefined
      el.anchor.originalXml = xml
    }
    changed = true
    paths.push(path)
  }
  if (!changed) return null
  slide.structureDirty = true
  cleanupSupersededSlideResources(opened, slide, previousXml, patchSlideXml(slide))
  const fresh = materializeSlide(opened, slideIndex)
  if (!fresh) return null
  const found = paths.flatMap((path) => {
    const group = fresh.elements[path[0]!]
    let el: SlideElement | undefined = group
    for (const i of path.slice(1))
      el = el?.type === 'group' ? (el as GroupElement).children[i] : undefined
    if (!el || !group) return []
    return [{ elementId: el.id, ...(path.length > 1 ? { groupId: group.id } : {}) }]
  })
  return found.length ? { slide: fresh, targets: found } : null
}

export function formatPicture(
  opened: OpenedPptx,
  slideIndex: number,
  elementId: string,
  patch: PictureFormatPatch,
): { slide: Slide; elementId: string } | null {
  const r = formatPictures(opened, slideIndex, [{ elementId }], patch)
  return r ? { slide: r.slide, elementId: r.targets[0]!.elementId } : null
}

/**
 * Swap a picture's backing image for new bytes, keeping frame, z-order, border
 * and effects. New media part + rel; the <a:blip> reference is re-pointed via
 * byte surgery baked into originalXml (same pattern as setPictureOpacity).
 * srcRect is kept only when the caller knows the new image shares the old one's
 * pixel geometry (e.g. background-removal output) — otherwise the stale crop
 * would show an arbitrary window of the new image.
 */
export function replacePictureBytes(
  opened: OpenedPptx,
  slide: Slide,
  sourceId: string,
  bytes: Uint8Array,
  ext: string,
  opts?: {
    keepSrcRect?: boolean
    groupId?: string
    /**
     * The new image is the old one resampled: its image effects stay, with the picture
     * they are worked out from left as it is ('keep') or swapped for these bytes.
     */
    layer?: 'keep' | { bytes: Uint8Array; ext: string }
  },
): boolean {
  const member = opts?.groupId ? findGroupMember(slide, opts.groupId, sourceId) : null
  const el = opts?.groupId
    ? member?.chain.at(-1)
    : slide.elements.find((e) => e.id === sourceId && e.type === 'picture')
  if (!el || el.type !== 'picture') return false
  const pic = el
  // a member's bytes are its slice of the group's
  const memberXml = member
    ? member.chain.reduce<string | undefined>(
        (xml, c) =>
          xml === undefined
            ? undefined
            : groupChildSlices(xml).find((sl) => sl.nvId != null && sl.nvId === c.nvId)?.xml,
        member.grp.anchor.originalXml,
      )
    : undefined
  if (member && memberXml === undefined) return false
  const current = member ? memberXml! : patchedElementXml(el)
  if (!/<a:blip\b[^>]*\/?>/.test(current)) return false
  const previousXml = patchSlideXml(slide)
  const added = addImageMediaAndRel(opened, slide, bytes, ext)
  if (!added) return false
  const layer =
    opts?.layer && opts.layer !== 'keep'
      ? addImageMediaAndRel(opened, slide, opts.layer.bytes, opts.layer.ext)
      : null
  if (opts?.layer && opts.layer !== 'keep' && !layer) return false
  const retarget = (xml: string): string =>
    retargetPictureBlip(xml, added.rid, !!pic.model3d, {
      ...(opts?.keepSrcRect ? { keepSrcRect: true } : {}),
      ...(opts?.layer ? { layer: layer?.rid ?? 'keep' } : {}),
    })
  if (member) {
    if (!patchGroupMemberXml(member.grp, member.chain, retarget)) return false
  } else {
    el.dirty = el.dirtyTransform = el.dirtyFill = el.dirtyStroke = false
    el.dirtySrcRect = false
    el.dirtyPPr = undefined
    el.anchor.originalXml = retarget(current)
  }
  if (layer) pic.layerRef = layer.mediaPath
  else if (!opts?.layer) {
    delete pic.layerRef
    delete pic.layerBurnt
    delete pic.imgEffects
  }
  if (pic.lum && !/<a:lum\b/.test(retarget(current))) delete pic.lum
  if (!opts?.keepSrcRect) delete pic.srcRect
  pic.mediaRef = added.mediaPath
  delete pic.dataUrl // the media resolver re-derives it from the new mediaRef
  slide.structureDirty = true
  cleanupSupersededSlideResources(opened, slide, previousXml, patchSlideXml(slide))
  return true
}

const OWN_FILL_BLIP =
  /(<p:spPr\b[^>]*>(?:(?!<\/p:spPr>)[\s\S])*?<a:blipFill\b[^>]*>\s*<a:blip\b[^>]*?\br:embed=")([^"]*)"/

function fillPictureXml(
  slide: Pick<Slide, 'elements'>,
  elementId: string,
  groupId?: string,
): { el: SlideElement; member: ReturnType<typeof findGroupMember>; xml: string } | null {
  const member = groupId ? findGroupMember(slide as Slide, groupId, elementId) : null
  const el = groupId ? member?.chain.at(-1) : slide.elements.find((e) => e.id === elementId)
  if (!el || (el.type !== 'shape' && el.type !== 'text') || el.fill?.type !== 'image') return null
  const xml = member
    ? member.chain.reduce<string | undefined>(
        (x, c) =>
          x === undefined
            ? undefined
            : groupChildSlices(x).find((sl) => sl.nvId != null && sl.nvId === c.nvId)?.xml,
        member.grp.anchor.originalXml,
      )
    : patchedElementXml(el)
  return xml !== undefined && OWN_FILL_BLIP.test(xml) ? { el, member, xml } : null
}

/**
 * The picture fill a shape carries in its own bytes (one it inherits is its owner's),
 * with the crop written on it. Null for any other fill.
 */
export function ownPictureFill(
  slide: Pick<Slide, 'elements'>,
  elementId: string,
  groupId?: string,
): { srcRect?: PictureSrcRect } | null {
  const found = fillPictureXml(slide, elementId, groupId)
  if (!found) return null
  return fillCrop(/<a:blipFill\b[\s\S]*?<\/a:blipFill>/.exec(found.xml)?.[0] ?? '')
}

function fillCrop(fill: string): { srcRect?: PictureSrcRect } {
  const tag = /<a:srcRect\b[^>]*>/.exec(fill)?.[0]
  if (!tag) return {}
  const side = (k: string): number =>
    (parseInt(new RegExp(`\\b${k}="(-?\\d+)"`).exec(tag)?.[1] ?? '0', 10) || 0) / 100000
  const srcRect = { l: side('l'), t: side('t'), r: side('r'), b: side('b') }
  return srcRect.l || srcRect.t || srcRect.r || srcRect.b ? { srcRect } : {}
}

/** A tile is laid at the image's pixel size times sx/sy: fewer pixels take a larger scale to tile as before. */
function scaleTileXml(fill: string, by: { x: number; y: number }): string {
  return fill.replace(/<a:tile\b[^>]*>/, (tag) => {
    const set = (t: string, name: string, k: number): string => {
      const m = new RegExp(`\\b${name}="(-?\\d+)"`).exec(t)
      const v = Math.round((m ? parseInt(m[1]!, 10) : 100000) * k)
      return m
        ? t.replace(m[0], `${name}="${v}"`)
        : t.replace(/^<a:tile\b/, `<a:tile ${name}="${v}"`)
    }
    return set(set(tag, 'sx', by.x), 'sy', by.y)
  })
}

function scaleTileFill<F extends Fill | undefined>(fill: F, by: { x: number; y: number }): F {
  if (fill?.type !== 'image' || fill.mode !== 'tile') return fill
  const t = fill.tile ?? { tx: 0, ty: 0, sx: 1, sy: 1, algn: 'tl' }
  const k = (v: number, f: number): number => Math.round(v * 100000 * f) / 100000
  return { ...fill, tile: { ...t, sx: k(t.sx, by.x), sy: k(t.sy, by.y) } }
}

/** `xml` with the blip at `blipEnd` pointed at `rid`, its link dropped, and its tile rescaled */
function retargetFillBlip(
  xml: string,
  blipEnd: number,
  rid: string,
  tileScale?: { x: number; y: number },
): string {
  const start = xml.lastIndexOf('<a:blip', blipEnd)
  const end = xml.indexOf('>', start) + 1
  // a link left beside the embed would have PowerPoint read the old file again
  const tag = xml
    .slice(start, end)
    .replace(/\br:embed="[^"]*"/, `r:embed="${rid}"`)
    .replace(/\s+r:link="[^"]*"/, '')
  const close = xml.indexOf('</a:blipFill>', end)
  const rest =
    tileScale && close >= 0
      ? scaleTileXml(xml.slice(end, close), tileScale) + xml.slice(close)
      : xml.slice(end)
  return xml.slice(0, start) + tag + rest
}

/**
 * Swap the image of a shape's picture fill for new bytes of the same picture (a
 * resample): only the part it points at changes, so the way the fill is laid in the
 * shape, its crop and its recolouring stay as written.
 */
export function replaceFillPictureBytes(
  opened: OpenedPptx,
  slide: Slide,
  elementId: string,
  bytes: Uint8Array,
  ext: string,
  opts?: { groupId?: string; tileScale?: { x: number; y: number } },
): boolean {
  const found = fillPictureXml(slide, elementId, opts?.groupId)
  if (!found) return false
  const { el, member } = found
  const previousXml = patchSlideXml(slide)
  const added = addImageMediaAndRel(opened, slide, bytes, ext)
  if (!added) return false
  const retarget = (xml: string): string => {
    const at = OWN_FILL_BLIP.exec(xml)
    return at ? retargetFillBlip(xml, at.index + at[0].length, added.rid, opts?.tileScale) : xml
  }
  if (member) {
    if (!patchGroupMemberXml(member.grp, member.chain, retarget)) return false
  } else {
    const xml = patchAnchorXml(el, found.xml, retarget, true)
    el.dirty = el.dirtyTransform = el.dirtyFill = el.dirtyStroke = false
    el.dirtyPPr = undefined
    el.anchor.originalXml = xml
  }
  const shape = el as TextElement
  if (shape.fill?.type === 'image') {
    const fill = { ...shape.fill, mediaRef: added.mediaPath }
    shape.fill = opts?.tileScale ? scaleTileFill(fill, opts.tileScale) : fill
  }
  slide.structureDirty = true
  cleanupSupersededSlideResources(opened, slide, previousXml, patchSlideXml(slide))
  return true
}

const OWN_BG_BLIP =
  /<p:bg\b[^>]*>\s*<p:bgPr\b[^>]*>\s*<a:blipFill\b[^>]*>\s*<a:blip\b[^>]*?\br:embed="[^"]*"/

/**
 * The picture a slide, layout or master carries as its own background (one it inherits
 * is its owner's), with the crop written on it. Null for any other background.
 */
export function ownBackgroundPicture(
  slide: Pick<Slide, 'bodyPrefix' | 'background'>,
): { srcRect?: PictureSrcRect } | null {
  if (slide.background?.type !== 'image') return null
  const at = OWN_BG_BLIP.exec(slide.bodyPrefix)
  if (!at) return null
  const end = slide.bodyPrefix.indexOf('</a:blipFill>', at.index)
  return fillCrop(slide.bodyPrefix.slice(at.index, end < 0 ? undefined : end))
}

/** `replaceFillPictureBytes` for the picture of the page's own background. */
export function replaceBackgroundPictureBytes(
  opened: OpenedPptx,
  slide: Slide,
  bytes: Uint8Array,
  ext: string,
  opts?: { tileScale?: { x: number; y: number } },
): boolean {
  if (!ownBackgroundPicture(slide)) return false
  const previousXml = patchSlideXml(slide)
  const added = addImageMediaAndRel(opened, slide, bytes, ext)
  if (!added) return false
  const at = OWN_BG_BLIP.exec(slide.bodyPrefix)!
  slide.bodyPrefix = retargetFillBlip(
    slide.bodyPrefix,
    at.index + at[0].length,
    added.rid,
    opts?.tileScale,
  )
  const fill = { ...(slide.background as Fill & { type: 'image' }), mediaRef: added.mediaPath }
  slide.background = opts?.tileScale ? scaleTileFill(fill, opts.tileScale) : fill
  slide.structureDirty = true
  cleanupSupersededSlideResources(opened, slide, previousXml, patchSlideXml(slide))
  return true
}

/** A picture's bytes with its blip pointed at a new image part and what belonged to the old image dropped. */
function retargetPictureBlip(
  source: string,
  rid: string,
  model3d: boolean,
  opts?: { keepSrcRect?: boolean; layer?: string },
): string {
  let xml = source
  const blip = /<a:blip\b[^>]*\/?>/.exec(xml)
  if (!blip) return xml
  let tag = blip[0]
  const previousRId = /r:embed="([^"]*)"/.exec(tag)?.[1]
  // A coexisting r:link ("insert and link" pictures) would keep refreshing from
  // the old external file, so it is dropped once the embed points at new bytes
  if (/r:embed="/.test(tag))
    tag = tag.replace(/r:embed="[^"]*"/, `r:embed="${rid}"`).replace(/\s+r:link="[^"]*"/, '')
  else if (/r:link="/.test(tag)) tag = tag.replace(/r:link="[^"]*"/, `r:embed="${rid}"`)
  else tag = tag.replace(/<a:blip\b/, `<a:blip r:embed="${rid}"`)
  xml = xml.slice(0, blip.index) + tag + xml.slice(blip.index + blip[0].length)
  // A 3D model's Choice caches the same rendering (am3d:raster), which PowerPoint shows
  if (model3d && previousRId) {
    xml = xml.replace(new RegExp(`(<am3d:blip\\b[^>]*\\br:embed=")${previousRId}"`), `$1${rid}"`)
  }
  // The replacement is always raster (IMAGE_MIME gate), and PowerPoint prefers a
  // leftover Office-2016 <asvg:svgBlip> extension over the retargeted r:embed —
  // drop that extension entry (and its wrapper when nothing else remains)
  xml = xml
    .replace(/<a:ext\b[^>]*>\s*<\w+:svgBlip\b[\s\S]*?<\/a:ext>/, '')
    .replace(/<a:extLst>\s*<\/a:extLst>/, '')
  if (opts?.layer) {
    // the part the model reads the layer from: this app's extension, else the imgProps layer
    const own = /<go:original\b[^>]*\br:embed="/.test(xml)
    if (opts.layer !== 'keep')
      xml = xml.replace(
        own ? /(<go:original\b[^>]*\br:embed=")[^"]*"/ : /(<a14:imgLayer\b[^>]*\br:embed=")[^"]*"/,
        `$1${opts.layer}"`,
      )
  } else {
    // the layer and its effects belong to the image that is leaving
    xml = xml
      .replace(
        /<a:ext\b[^>]*\buri="\{(?:BEBA8EAE-BF5A-486C-A8C5-ECC9F3942E4B|6F8B7C1E-52D4-4B0A-9C3E-1D2F3A4B5C6D)\}"[^>]*>[\s\S]*?<\/a:ext>/g,
        '',
      )
      .replace(/<a:extLst>\s*<\/a:extLst>/, '')
  }
  if (!opts?.keepSrcRect)
    xml = xml.replace(/<a:srcRect\b[^>]*\/>|<a:srcRect\b[^>]*>[\s\S]*?<\/a:srcRect>/, '')
  return xml
}

// ── New slides (duplicate an existing slide / blank slide) ────────────

const SLIDE_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.presentationml.slide+xml'
const SLIDE_REL_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide'

/** New slide part path: number = existing max + 1. */
function nextSlidePath(archive: PackageArchive): string {
  let maxNum = 0
  for (const path of archive.entries.keys()) {
    const m = /^ppt\/slides\/slide(\d+)\.xml$/.exec(path)
    if (m) maxNum = Math.max(maxNum, Number(m[1]))
  }
  return `ppt/slides/slide${maxNum + 1}.xml`
}

/**
 * Register a new slide part (already written into the archive) with the package
 * and insert it into the deck: add an Override to [Content_Types].xml, register a
 * new sldId/rId in presentation.xml(.rels) (inserted after the sourceIndex slide's
 * sldId), and splice the parsed new slide model into deck.slides.
 */
function registerNewSlide(opened: OpenedPptx, sourceIndex: number, newPath: string): Slide | null {
  const { deck, archive } = opened
  const src = deck.slides[sourceIndex]
  if (!src) return null

  const ctPath = '[Content_Types].xml'
  const ct = archive.readText(ctPath)
  if (ct) {
    const override = `<Override PartName="/${newPath}" ContentType="${SLIDE_CONTENT_TYPE}"/>`
    archive.entries.set(
      ctPath,
      Buffer.from(
        ct.replace('</Types>', () => `${override}</Types>`),
        'utf8',
      ),
    )
  }

  const presRelsPath = 'ppt/_rels/presentation.xml.rels'
  const presRels = archive.readText(presRelsPath)
  const presPath = 'ppt/presentation.xml'
  const pres = archive.readText(presPath)
  if (!presRels || !pres) return null
  const maxRid = maxRelationshipIdNumber(presRels)
  const newRid = `rId${maxRid + 1}`
  const relXml = `<Relationship Id="${newRid}" Type="${SLIDE_REL_TYPE}" Target="${newPath.slice('ppt/'.length)}"/>`
  archive.entries.set(
    presRelsPath,
    Buffer.from(
      presRels.replace('</Relationships>', () => `${relXml}</Relationships>`),
      'utf8',
    ),
  )

  const newSldId = `<p:sldId id="${nextSlideId(pres)}" r:id="${newRid}"/>`
  // Insert after the source slide's sldId; append to the end of the list when not found
  const srcRid = [...archive.readRels(presPath).values()].find(
    (r) => resolveTarget(presPath, r.target) === src.path,
  )?.id
  const srcTag = srcRid
    ? new RegExp(`<p:sldId\\s[^>]*r:id="${srcRid}"[^>]*/>`).exec(pres)?.[0]
    : undefined
  const nextPres = srcTag
    ? pres.replace(srcTag, () => `${srcTag}${newSldId}`)
    : pres.replace('</p:sldIdLst>', () => `${newSldId}</p:sldIdLst>`)
  archive.entries.set(presPath, Buffer.from(nextPres, 'utf8'))

  const slide = parseSlideFromArchive(archive, newPath)
  if (!slide) return null
  deck.slides.splice(sourceIndex + 1, 0, slide)
  return slide
}

/**
 * Duplicate the sourceIndex slide as a new slide inserted after it; returns the
 * new slide model.
 *
 * The new slideK.xml includes the source slide's unsaved patches; rels are copied
 * verbatim but with notesSlide removed, so two slides don't share the same notes.
 */
export function duplicateSlide(
  opened: OpenedPptx,
  sourceIndex: number,
  opts?: { clearText?: boolean },
): Slide | null {
  const { deck, archive } = opened
  const src = deck.slides[sourceIndex]
  if (!src) return null
  syncDiagramFrames(opened)

  const newPath = nextSlidePath(archive)
  archive.entries.set(newPath, Buffer.from(patchSlideXml(src), 'utf8'))

  const srcRels = archive.readText(relsPathFor(src.path))
  if (srcRels) {
    const cleaned = srcRels.replace(/<Relationship\s[^>]*\/notesSlide"[^>]*\/>/g, '')
    archive.entries.set(relsPathFor(newPath), Buffer.from(cleaned, 'utf8'))
  }
  // a diagram's parts are edited in place: the copy gets parts of its own
  cloneSlideDiagramParts(archive, newPath)
  // charts and their embedded workbooks are edited in place too
  cloneSlideChartParts(archive, newPath)

  const slide = registerNewSlide(opened, sourceIndex, newPath)
  if (!slide) return null
  if (opts?.clearText) {
    for (const el of slide.elements) {
      if ((el.type === 'text' || el.type === 'shape') && (el as TextElement).text) {
        ;(el as TextElement).text!.paragraphs = [{ runs: [{ text: '' }] }]
        el.dirty = true
      }
    }
  }
  return slide
}

/**
 * Snapshot a slide for pasting into another deck (or back into this one),
 * including its unsaved edits and every part it references.
 */
export function copySlide(opened: OpenedPptx, sourceIndex: number): SlideBundle | null {
  const slide = opened.deck.slides[sourceIndex]
  if (!slide) return null
  syncDiagramFrames(opened)
  return collectSlideBundle(opened.archive, slide.path, patchSlideXml(slide))
}

/**
 * Paste a bundle after `afterIndex` (-1 pastes at the front). By default the
 * slide adopts a layout from this deck — matched by the source layout's name,
 * else the neighbour's — so it takes on the destination theme ("use destination
 * theme"). With `keepSourceFormatting` the bundled layout→master→theme chain is
 * imported instead, so the slide keeps its source look; falls back to the
 * destination theme when the bundle carries no chain.
 */
export function pasteSlide(
  opened: OpenedPptx,
  afterIndex: number,
  bundle: SlideBundle,
  opts?: { keepSourceFormatting?: boolean },
): Slide | null {
  const { deck, archive } = opened
  if (deck.slides.length === 0) return null
  const anchorIndex = Math.min(Math.max(afterIndex, -1), deck.slides.length - 1)
  const neighbour = deck.slides[anchorIndex] ?? deck.slides[0]
  const layoutPath =
    (opts?.keepSourceFormatting ? importSourceLayout(archive, bundle) : null) ??
    chooseLayout(archive, bundle, neighbour?.path)
  if (!layoutPath) return null

  const newPath = nextSlidePath(archive)
  const relsXml = materializeSlideBundle(archive, bundle, newPath, layoutPath)
  archive.entries.set(newPath, Buffer.from(bundle.slideXml, 'utf8'))
  archive.entries.set(relsPathFor(newPath), Buffer.from(relsXml, 'utf8'))

  if (anchorIndex < 0) {
    // registerNewSlide can only insert after a slide, so land at 1 and move up
    const slide = registerNewSlide(opened, 0, newPath)
    if (slide) moveSlide(opened, deck.slides.indexOf(slide), 0)
    return slide
  }
  return registerNewSlide(opened, anchorIndex, newPath)
}

/**
 * Insert a truly blank slide after the sourceIndex slide: content is an empty
 * spTree, rels only point at the source slide's slideLayout — layout/master
 * background and decorations carry over, slide elements are empty.
 */
export function insertBlankSlide(opened: OpenedPptx, sourceIndex: number): Slide | null {
  const { deck, archive } = opened
  const src = deck.slides[sourceIndex]
  if (!src) return null

  const newPath = nextSlidePath(archive)
  archive.entries.set(newPath, Buffer.from(BLANK_SLIDE_XML, 'utf8'))

  // Both slides live under ppt/slides/, so the source layout relationship's relative Target can be reused directly
  const layout = [...archive.readRels(src.path).values()].find((r) =>
    r.type.endsWith('/slideLayout'),
  )
  const rels =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    (layout
      ? `<Relationship Id="rId1" Type="${layout.type}" Target="${escapeXmlAttr(layout.target)}"/>`
      : '') +
    '</Relationships>'
  archive.entries.set(relsPathFor(newPath), Buffer.from(rels, 'utf8'))

  return registerNewSlide(opened, sourceIndex, newPath)
}

const IMAGE_REL_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image'
const LAYOUT_REL_TYPE =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout'
const MEDIA_REL_SUFFIXES = ['/image', '/video', '/audio', '/media']

/** Next non-conflicting media path in the target archive (keeping the extension). */
function nextMediaPath(archive: PackageArchive, ext: string): string {
  let maxNum = 0
  for (const path of archive.entries.keys()) {
    const m = /^ppt\/media\/merged(\d+)\./.exec(path)
    if (m) maxNum = Math.max(maxNum, Number(m[1]))
  }
  return `ppt/media/merged${maxNum + 1}.${ext}`
}

/** Ensure [Content_Types].xml has a Default for this extension (required for images/media). */
function ensureDefaultContentType(archive: PackageArchive, ext: string, contentType: string): void {
  const ctPath = '[Content_Types].xml'
  const ct = archive.readText(ctPath)
  if (!ct) return
  if (new RegExp(`<Default\\s[^>]*Extension="${ext}"`, 'i').test(ct)) return
  // Insert before </Types>. indexOf('>') finds the XML declaration's closing
  // angle bracket first, so splicing there would put the Default between the
  // declaration and <Types> — outside the root element — and every OPC reader
  // would then reject the package (genoffice#1518).
  const def = `<Default Extension="${ext}" ContentType="${contentType}"/>`
  archive.entries.set(
    ctPath,
    Buffer.from(
      ct.replace('</Types>', () => `${def}</Types>`),
      'utf8',
    ),
  )
}

const MIME_BY_EXT: Record<string, string> = {
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  gif: 'image/gif',
  bmp: 'image/bmp',
  svg: 'image/svg+xml',
  webp: 'image/webp',
  tif: 'image/tiff',
  tiff: 'image/tiff',
  emf: 'image/x-emf',
  wmf: 'image/x-wmf',
}

/**
 * Merge the single slide of a one-slide pptx into the target deck (appended at
 * the end).
 *
 * Used by the html→pptx pipeline's per-slide independent conversion: each slide's
 * HTML converts into its own single-slide pptx, and on landing that slide is moved
 * into the existing deck **without reconverting earlier slides**.
 *
 * Precondition (pipeline homogeneity): all single-slide pptx files share the same
 * layout/master/theme structure, so the appended slide reuses the target's
 * existing slideLayout (the source's layout/master/theme is not imported); only
 * the slide XML + the media it references are moved (rIds reassigned to avoid
 * cross-slide name clashes); speaker notes come along as text.
 */
export async function mergeSlideFromPptx(
  target: OpenedPptx,
  sourceBytes: Uint8Array,
  opts: MergeSlideOptions = {},
): Promise<Slide | null> {
  const source = await extractMergeSlideSource(sourceBytes)
  return source ? mergeSlideFromSource(target, source, opts) : null
}

export interface MergeSlideOptions {
  /** Target slide whose layout the merged slide takes (default: the last slide) */
  layoutFrom?: Slide
}

/**
 * A single-slide pptx reduced to the plain data the merge needs: slide XML, its
 * relationships, referenced media bytes, and the source layout chain for the
 * empty-deck fallback. Fully serializable, so ops and journals can carry it.
 */
export interface MergeSlideSource {
  srcSlidePath: string
  slideXml: string
  rels: Relationship[]
  /** Referenced media bytes keyed by their resolved source path */
  media: Array<{ path: string; bytes: Uint8Array }>
  /** Source layout→master→theme chain parts (used only when the target has no layout) */
  layoutChain: Array<{ path: string; bytes: Uint8Array; rels?: Uint8Array }>
  /** Speaker notes of the source slide, written onto the target's own notes page */
  notes?: string
  /** What the slide references besides media and its layout (charts with their workbooks, links), parts base64 */
  linked?: {
    rels: SlideBundleRel[]
    parts: Record<string, string>
    contentTypes: Record<string, string>
  }
}

/** Async half of the merge: unzip the source and extract everything the sync half needs. Pure read. */
export async function extractMergeSlideSource(
  sourceBytes: Uint8Array,
): Promise<MergeSlideSource | null> {
  const src = await PackageArchive.open(sourceBytes)
  const { slidePaths } = src.readPresentation()
  const srcSlidePath = slidePaths[0]
  if (!srcSlidePath) return null
  const slideXml = src.readText(srcSlidePath)
  if (slideXml == null) return null
  const rels = [...src.readRels(srcSlidePath).values()]
  const media: MergeSlideSource['media'] = []
  for (const rel of rels) {
    if (!MEDIA_REL_SUFFIXES.some((s) => rel.type.endsWith(s))) continue
    const path = resolveTarget(srcSlidePath, rel.target)
    const bytes = src.readBytes(path)
    if (bytes) media.push({ path, bytes })
  }
  const layoutChain: MergeSlideSource['layoutChain'] = []
  const chain = src.resolveSlideChain(srcSlidePath)
  for (const p of [chain.layoutPath, chain.masterPath, chain.themePath]) {
    if (!p) continue
    const bytes = src.readBytes(p)
    if (!bytes) continue
    const relsBytes = src.readBytes(relsPathFor(p))
    layoutChain.push({ path: p, bytes, ...(relsBytes ? { rels: relsBytes } : {}) })
  }
  const notes = getSlideNotes(src, srcSlidePath)
  const linked: NonNullable<MergeSlideSource['linked']> = { rels: [], parts: {}, contentTypes: {} }
  for (const rel of rels) {
    if (MEDIA_REL_SUFFIXES.some((s) => rel.type.endsWith(s))) continue
    // a jump to another slide of the source has nothing to point at in the target
    if (['/slideLayout', '/notesSlide', '/slide'].some((t) => rel.type.endsWith(t))) continue
    if (rel.targetMode === 'External') {
      linked.rels.push({ id: rel.id, type: rel.type, target: rel.target, external: true })
      continue
    }
    const path = resolveTarget(srcSlidePath, rel.target)
    collectPart(src, path, linked.parts, linked.contentTypes)
    linked.rels.push({ id: rel.id, type: rel.type, target: path })
  }
  return {
    srcSlidePath,
    slideXml,
    rels,
    media,
    layoutChain,
    ...(notes ? { notes } : {}),
    ...(linked.rels.length ? { linked } : {}),
  }
}

/** Sync half of the merge: land an extracted source into the target deck (appended at the end). */
export function mergeSlideFromSource(
  target: OpenedPptx,
  source: MergeSlideSource,
  opts: MergeSlideOptions = {},
): Slide | null {
  const { deck, archive } = target
  let slideXml = source.slideXml
  const mediaByPath = new Map(source.media.map((m) => [m.path, m.bytes]))

  // Relative Target of an existing target slide's slideLayout (the appended slide reuses the same layout)
  const anchorSlide = opts.layoutFrom ?? deck.slides[deck.slides.length - 1]
  const layoutTarget = anchorSlide
    ? [...archive.readRels(anchorSlide.path).values()].find((r) => r.type.endsWith('/slideLayout'))
        ?.target
    : undefined

  const newPath = nextSlidePath(archive)
  const newRelsLines: string[] = []
  let ridSeq = 0
  const nextRid = () => `rId${++ridSeq}`
  const ridMap = new Map<string, string>()

  for (const rel of source.rels) {
    if (MEDIA_REL_SUFFIXES.some((s) => rel.type.endsWith(s))) {
      // Media: move source bytes into the target, assign a non-conflicting path, remap the rId
      const srcMediaPath = resolveTarget(source.srcSlidePath, rel.target)
      const bytes = mediaByPath.get(srcMediaPath)
      if (!bytes) continue
      const ext = (srcMediaPath.split('.').pop() || 'png').toLowerCase()
      const destPath = nextMediaPath(archive, ext)
      archive.entries.set(destPath, bytes)
      ensureDefaultContentType(archive, ext, MIME_BY_EXT[ext] ?? 'application/octet-stream')
      const newRid = nextRid()
      ridMap.set(rel.id, newRid)
      const relTarget = '../media/' + destPath.slice('ppt/media/'.length)
      newRelsLines.push(
        `<Relationship Id="${newRid}" Type="${IMAGE_REL_TYPE}" Target="${escapeXmlAttr(relTarget)}"/>`,
      )
    } else if (rel.type.endsWith('/slideLayout')) {
      // Reuse the target's existing layout; the source slide XML doesn't reference the layout's rId (layout lives only in rels),
      // but the slide part must have one slideLayout relationship. Use the target's layoutTarget (or the source's when absent).
      const t = layoutTarget ?? rel.target
      newRelsLines.push(
        `<Relationship Id="${nextRid()}" Type="${LAYOUT_REL_TYPE}" Target="${escapeXmlAttr(t)}"/>`,
      )
      // With no target layout (rare: empty deck), move the source's whole layout→master→theme chain over
      if (!layoutTarget) importLayoutChain(archive, source)
    }
    // the notesSlide part is not moved; the rest travels in `linked`
  }

  if (source.linked) {
    const pathMap = importSlideParts(archive, source.linked.parts, source.linked.contentTypes)
    for (const rel of source.linked.rels) {
      const written = rel.external ? rel.target : pathMap.get(rel.target)
      if (!written) continue
      const rid = nextRid()
      ridMap.set(rel.id, rid)
      const target = rel.external ? written : `../${written.slice('ppt/'.length)}`
      newRelsLines.push(
        `<Relationship Id="${rid}" Type="${rel.type}" Target="${escapeXmlAttr(target)}"${rel.external ? ' TargetMode="External"' : ''}/>`,
      )
    }
  }
  // one pass, so an id handed out here is never mistaken for a source id still to be mapped
  slideXml = slideXml.replace(
    /(\sr:(?:embed|link|id|pict|dm|lo|qs|cs)=")([^"]+)(")/g,
    (all, head: string, id: string, tail: string) =>
      ridMap.has(id) ? `${head}${ridMap.get(id)}${tail}` : all,
  )

  // Write the new slide XML + rels
  archive.entries.set(newPath, Buffer.from(slideXml, 'utf8'))
  const relsXml =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    newRelsLines.join('') +
    '</Relationships>'
  archive.entries.set(relsPathFor(newPath), Buffer.from(relsXml, 'utf8'))

  // Register with the package: Content_Types Override + new sldId/rId in presentation.xml(.rels), inserted at the end
  const slide = registerNewSlide(target, deck.slides.length - 1, newPath)
  if (slide && typeof source.notes === 'string' && source.notes) {
    setSlideNotes(target, deck.slides.indexOf(slide), source.notes)
  }
  return slide
}

/** Starting from an empty deck: move the source single slide's layout→master→theme chain into the target verbatim (rare branch). */
function importLayoutChain(archive: PackageArchive, source: MergeSlideSource): void {
  for (const part of source.layoutChain) {
    if (!archive.has(part.path)) archive.entries.set(part.path, part.bytes)
    const rp = relsPathFor(part.path)
    if (part.rels && !archive.has(rp)) archive.entries.set(rp, part.rels)
  }
}

/**
 * Insert a blank slide after the sourceIndex slide, with rels pointing at the
 * given layoutPath (from listSlideLayouts). The layout itself is read-only, never
 * written back. Returns the new Slide, or null on failure.
 */
export function insertSlideWithLayout(
  opened: OpenedPptx,
  sourceIndex: number,
  layoutPath: string,
): Slide | null {
  const newPath = prepareInsertSlideWithLayout(opened.archive, opened.deck, sourceIndex, layoutPath)
  if (!newPath) return null
  const slide = parseSlideFromArchive(opened.archive, newPath)
  if (!slide) return null
  // prepareInsertSlideWithLayout already registered presentation.xml
  // Here we only splice into deck.slides (no further archive changes needed)
  opened.deck.slides.splice(sourceIndex + 1, 0, slide)
  return slide
}

/**
 * Delete a slide: the sldId in presentation.xml, the presentation rels, the
 * [Content_Types] Override, the slide part and its rels are all removed;
 * deck.slides synced. Refused when only one slide remains.
 */
export function deleteSlide(opened: OpenedPptx, index: number): boolean {
  const { deck, archive } = opened
  const slide = deck.slides[index]
  if (!slide || deck.slides.length <= 1) return false

  const presPath = 'ppt/presentation.xml'
  const presRelsPath = 'ppt/_rels/presentation.xml.rels'
  const pres = archive.readText(presPath)
  const presRels = archive.readText(presRelsPath)
  if (!pres || !presRels) return false
  const rid = [...archive.readRels(presPath).values()].find(
    (r) => resolveTarget(presPath, r.target) === slide.path,
  )?.id
  if (!rid) return false

  const sldTag = new RegExp(`<p:sldId\\s[^>]*r:id=["']${rid}["'][^>]*/>`).exec(pres)?.[0]
  if (!sldTag) return false
  const nextPres = dropSlideFromCustomShows(pres.replace(sldTag, ''), rid)
  archive.entries.set(presPath, Buffer.from(nextPres, 'utf8'))
  // the show Set Up Show names went with its last slide: the show plays all slides again
  const setup = readShowSetup(opened)
  if (
    setup.customShow !== null &&
    !parseCustomShows(nextPres, () => undefined).some((s) => s.id === setup.customShow)
  ) {
    setShowSetup(opened, { ...setup, customShow: null })
  }
  const relTag = new RegExp(`<Relationship\\s[^>]*Id=["']${rid}["'][^>]*/>`).exec(presRels)?.[0]
  if (relTag) {
    archive.entries.set(presRelsPath, Buffer.from(presRels.replace(relTag, ''), 'utf8'))
  }

  removePartWithOwnedResources(archive, slide.path)
  deck.slides.splice(index, 1)
  return true
}

export type ReorderDirection = 'front' | 'back' | 'forward' | 'backward'

/** Adjust an element's z-order (the elements array order is the spTree order); returns whether anything changed. */
export function reorderElement(slide: Slide, elementId: string, dir: ReorderDirection): boolean {
  const idx = slide.elements.findIndex((e) => e.id === elementId)
  if (idx < 0) return false
  const to =
    dir === 'front'
      ? slide.elements.length - 1
      : dir === 'back'
        ? 0
        : dir === 'forward'
          ? idx + 1
          : idx - 1
  if (to === idx || to < 0 || to >= slide.elements.length) return false
  const [el] = slide.elements.splice(idx, 1)
  slide.elements.splice(to, 0, el!)
  slide.structureDirty = true
  return true
}

// ── Object name / visibility (<p:cNvPr name hidden>) ────────────────────

const C_NV_PR_OPEN_RE = /<p:cNvPr\b(?:"[^"]*"|'[^']*'|[^"'>])*>/

export interface NvPropsPatch {
  name?: string
  hidden?: boolean
  descr?: string
  locked?: boolean
  aspectLocked?: boolean
}

function nvPrAttr(tag: string, attr: string): string | undefined {
  return new RegExp(`\\s${attr}="([^"]*)"`).exec(tag)?.[1]
}

/** The name and visibility PowerPoint's Selection Pane lists an object by. */
export function elementNvProps(el: SlideElement): {
  name: string
  hidden: boolean
  locked: boolean
} {
  const tag = C_NV_PR_OPEN_RE.exec(el.anchor.originalXml)?.[0] ?? ''
  const hidden = nvPrAttr(tag, 'hidden')
  return {
    name: unescapeXml(nvPrAttr(tag, 'name') ?? ''),
    hidden: hidden === '1' || hidden === 'true',
    locked: isLockedXml(el.anchor.originalXml),
  }
}

/** Alt text of an object (<p:cNvPr descr>) */
export function elementAltText(el: SlideElement): string {
  return unescapeXml(
    nvPrAttr(C_NV_PR_OPEN_RE.exec(el.anchor.originalXml)?.[0] ?? '', 'descr') ?? '',
  )
}

/** The object these bytes start with, renamed, hidden or locked as `patch` says. */
export function patchNvPrTag(xml: string, patch: NvPropsPatch): string {
  const lockedXml = patch.locked === undefined ? xml : patchLockXml(xml, patch.locked)
  const base =
    patch.aspectLocked === undefined ? lockedXml : patchAspectLockXml(lockedXml, patch.aspectLocked)
  return base.replace(C_NV_PR_OPEN_RE, (tag) => {
    let out = tag
    if (patch.descr !== undefined) {
      out = out.replace(/\sdescr="[^"]*"/, '')
      if (patch.descr) {
        const value = ` descr="${escapeXmlAttr(patch.descr)}"`
        out = out.replace(/\s*(\/?)>$/, (_all, slash: string) => `${value}${slash}>`)
      }
    }
    if (patch.name !== undefined) {
      const value = ` name="${escapeXmlAttr(patch.name)}"`
      out = /\sname="[^"]*"/.test(out)
        ? out.replace(/\sname="[^"]*"/, () => value)
        : out.replace(/^<p:cNvPr/, () => `<p:cNvPr${value}`)
    }
    if (patch.hidden !== undefined) {
      out = out.replace(/\shidden="[^"]*"/, '')
      if (patch.hidden) out = out.replace(/\s*(\/?)>$/, ' hidden="1"$1>')
    }
    return out
  })
}

/**
 * Rename, hide/show or lock/unlock a top-level object. A hidden object parses as a silent
 * passthrough and a shown one as a full element, so the slide is reparsed:
 * element ids change, and the object is found back by its position.
 */
export function setElementNvProps(
  opened: OpenedPptx,
  slideIndex: number,
  elementId: string,
  patch: NvPropsPatch,
): { slide: Slide; elementId: string } | null {
  const slide = opened.deck.slides[slideIndex]
  if (!slide) return null
  const elIndex = slide.elements.findIndex((e) => e.id === elementId)
  const el = slide.elements[elIndex]
  if (!el) return null
  const baked = patchedElementXml(el)
  const branches = alternateContentBranches(baked)
  let xml = ''
  if (branches) {
    let cursor = 0
    for (const b of branches) {
      xml += baked.slice(cursor, b.start) + patchNvPrTag(baked.slice(b.start, b.end), patch)
      cursor = b.end
    }
    xml += baked.slice(cursor)
  } else {
    xml = patchNvPrTag(baked, patch)
  }
  if (xml === baked) return null
  el.dirty = el.dirtyTransform = el.dirtyFill = el.dirtyStroke = el.dirtySrcRect = false
  el.dirtyPPr = undefined
  el.anchor.originalXml = xml
  slide.structureDirty = true
  const fresh = materializeSlide(opened, slideIndex)
  const newEl = fresh?.elements[elIndex]
  return fresh && newEl ? { slide: fresh, elementId: newEl.id } : null
}

// ── Raw slice append + whole-slide reparse (shared by paste/table insert) ──

/**
 * Write the slide's current state (incl. unsaved patches) back to the archive and
 * reparse, replacing the model in the deck. New elements appended as raw XML
 * slices go through here, gaining a full semantic model for any element type.
 * Note: after reparse all element ids on the slide change; the caller must rebuild
 * the render tree for the whole slide.
 */
export function materializeSlide(opened: OpenedPptx, slideIndex: number): Slide | null {
  const { deck, archive } = opened
  const slide = deck.slides[slideIndex]
  if (!slide) return null
  archive.entries.set(slide.path, Buffer.from(patchSlideXml(slide), 'utf8'))
  const fresh = parseSlideFromArchive(archive, slide.path)
  if (!fresh) return null
  // a reparse is not a save: the edits it baked into the XML are still unsaved
  if (slideIsDirty(slide)) fresh.structureDirty = true
  deck.slides[slideIndex] = fresh
  return fresh
}

// ── Connector move-following ────────────────────────────────────────────

/**
 * Re-lay connectors after connected shapes move: the geometry box = the bounding
 * box of the two endpoints, direction expressed via flip (exact for straight
 * connectors; elbow connectors approximated by the same bounding box). An
 * unattached end keeps its current endpoint. Returns the number of connectors
 * updated (>0 means each is flagged dirtyTransform).
 */
export function updateConnectorsForMoved(slide: Slide, movedIds: string[]): number {
  return placeConnectorsGluedTo(slide, movedIds)
}

export {
  connectorGlue,
  followConnectors,
  rerouteConnector,
  type ConnectorGlue,
  type ReroutedConnector,
} from './connector-follow'

type ConnectionPatch = {
  start?: { id: number; idx: number } | null
  end?: { id: number; idx: number } | null
}

/** A connector's bytes with its attachments written or cleared; null when they hold no p:cNvCxnSpPr. */
export function patchConnectionXml(source: string, patch: ConnectionPatch): string | null {
  // Normalize self-closing <p:cNvCxnSpPr/> so children can be inserted
  const xml = source.replace(/<p:cNvCxnSpPr([^>]*)\/>/, '<p:cNvCxnSpPr$1></p:cNvCxnSpPr>')
  const m = /<p:cNvCxnSpPr([^>]*)>([\s\S]*?)<\/p:cNvCxnSpPr>/.exec(xml)
  if (!m) return null
  const curSt = /<a:stCxn\b[^>]*\/>/.exec(m[2]!)?.[0] ?? ''
  const curEnd = /<a:endCxn\b[^>]*\/>/.exec(m[2]!)?.[0] ?? ''
  let rest = m[2]!.replace(/<a:stCxn\b[^>]*\/>|<a:endCxn\b[^>]*\/>/g, '')
  // Schema order: cxnSpLocks? stCxn? endCxn? extLst?
  let locks = ''
  const lockM = /<a:cxnSpLocks\b[^>]*(?:\/>|>[\s\S]*?<\/a:cxnSpLocks>)/.exec(rest)
  if (lockM) {
    locks = lockM[0]
    rest = rest.replace(lockM[0], '')
  }
  const tag = (which: 'st' | 'end', v: { id: number; idx: number }) =>
    `<a:${which}Cxn id="${v.id}" idx="${v.idx}"/>`
  const stTag = patch.start === undefined ? curSt : patch.start ? tag('st', patch.start) : ''
  const endTag = patch.end === undefined ? curEnd : patch.end ? tag('end', patch.end) : ''
  return (
    xml.slice(0, m.index) +
    `<p:cNvCxnSpPr${m[1]}>${locks}${stTag}${endTag}${rest}</p:cNvCxnSpPr>` +
    xml.slice(m.index + m[0].length)
  )
}

/**
 * Write/clear a connector's shape attachments (<a:stCxn>/<a:endCxn> in
 * p:cNvCxnSpPr; id = target shape's cNvPr id, idx = connection point index).
 * undefined leaves that end unchanged, null detaches it. Byte surgery baked
 * directly into originalXml (pending patches are materialized first).
 */
export function setElementConnection(
  slide: Slide,
  elementId: string,
  patch: ConnectionPatch,
): boolean {
  const el = slide.elements.find((e) => e.id === elementId)
  if (!el) return false
  const xml = patchConnectionXml(patchedElementXml(el), patch)
  if (xml == null) return false
  el.dirty = el.dirtyTransform = el.dirtyFill = el.dirtyStroke = false
  el.dirtyPPr = undefined
  el.anchor.originalXml = xml
  const start = patch.start === undefined ? el.connection?.start : (patch.start ?? undefined)
  const end = patch.end === undefined ? el.connection?.end : (patch.end ?? undefined)
  el.connection =
    start || end ? { ...(start ? { start } : {}), ...(end ? { end } : {}) } : undefined
  slide.structureDirty = true
  return true
}

// title/ctrTitle share one slot; content placeholders (body/obj/subTitle/untyped) match by idx
function phSlotKey(type: string, idx: string): string {
  return type === 'title' || type === 'ctrTitle' ? 'title' : `body:${idx}`
}

/**
 * Switch an existing slide's layout: point the slide rels' slideLayout
 * relationship at the new layout, then reparse (inheritance chain/decoration
 * layer/placeholder default styles all refreshed). Placeholder positions are kept
 * (existing shapes stay put; use resetSlideLayout to snap
 * them back). Layout placeholders with no counterpart on the slide are added as
 * empty prompt boxes (PowerPoint semantics).
 */
export function setSlideLayout(
  opened: OpenedPptx,
  slideIndex: number,
  layoutPath: string,
): Slide | null {
  const slide = opened.deck.slides[slideIndex]
  if (!slide) return null
  if (!opened.archive.readText(layoutPath)) return null
  const relsPath = relsPathFor(slide.path)
  const rels = opened.archive.readText(relsPath)
  if (!rels) return null
  const relTarget = `../${layoutPath.slice('ppt/'.length)}`
  const existing = new RegExp(
    `<Relationship\\b[^>]*Type="${LAYOUT_REL_TYPE}"[^>]*/>|<Relationship\\b[^>]*/>`,
    'g',
  )
  let next: string | null = null
  for (const m of rels.matchAll(existing)) {
    if (!m[0].includes('slideLayout')) continue
    next =
      rels.slice(0, m.index) +
      m[0].replace(/\bTarget="[^"]*"/, `Target="${escapeXmlAttr(relTarget)}"`) +
      rels.slice(m.index! + m[0].length)
    break
  }
  if (!next) {
    const maxRid = maxRelationshipIdNumber(rels)
    next = rels.replace(
      '</Relationships>',
      `<Relationship Id="rId${maxRid + 1}" Type="${LAYOUT_REL_TYPE}" Target="${escapeXmlAttr(relTarget)}"/></Relationships>`,
    )
  }
  opened.archive.entries.set(relsPath, Buffer.from(next, 'utf8'))

  const layoutPhs = parseLayoutPlaceholders(opened.archive.readText(layoutPath) ?? '')
  const taken = new Set<string>()
  let maxId = 1
  for (const el of slide.elements) {
    const xml = patchedElementXml(el)
    const m = /<p:ph\b([^>]*?)\/?>/.exec(xml)
    const type = m ? (/\btype="([^"]*)"/.exec(m[1]!)?.[1] ?? '') : ''
    // ftr/sldNum/dt live outside the content-slot namespace (their idx 2/3/4 must not block body slots)
    if (m && !['ftr', 'sldNum', 'dt'].includes(type))
      taken.add(phSlotKey(type, /\bidx="([^"]*)"/.exec(m[1]!)?.[1] ?? ''))
    for (const idm of xml.matchAll(/<p:cNvPr\s[^>]*\bid=["'](\d+)["']/g))
      maxId = Math.max(maxId, Number(idm[1]))
  }
  const missing = layoutPhs.filter((ph) => !taken.has(phSlotKey(ph.type, ph.idx)))
  if (missing.length) {
    const r = appendRawElements(
      opened,
      slideIndex,
      missing.map((ph, i) => placeholderSpXml(ph, maxId + 1 + i)),
    )
    if (r) return r.slide
  }
  return materializeSlide(opened, slideIndex)
}

/**
 * Reset layout: placeholder elements drop their explicit <a:xfrm>, geometry falls
 * back to layout/master inheritance (restoring the inherited
 * position/size).
 */
export function resetSlideLayout(opened: OpenedPptx, slideIndex: number): Slide | null {
  const slide = opened.deck.slides[slideIndex]
  if (!slide) return null
  let changed = false
  for (const el of slide.elements) {
    if (!el.placeholder || (el.type !== 'text' && el.type !== 'shape')) continue
    const xml = patchedElementXml(el)
    // spPr's xfrm is the first <a:xfrm> in the <p:sp> (txBody has no xfrm)
    const stripped = xml.replace(/<a:xfrm\b[^>]*>[\s\S]*?<\/a:xfrm>/, '')
    if (stripped === xml) continue
    el.dirty = el.dirtyTransform = el.dirtyFill = el.dirtyStroke = false
    el.dirtyPPr = undefined
    el.anchor.originalXml = stripped
    changed = true
  }
  if (!changed) return slide
  slide.structureDirty = true
  return materializeSlide(opened, slideIndex)
}

/**
 * Slide size (16:9 ↔ 4:3 etc.): edits <p:sldSz> in presentation.xml.
 * Content reflows with the canvas: each axis scales independently
 * (sx = cx/oldCx, sy = cy/oldCy), like PowerPoint's stretch on size change.
 * Anisotropic on purpose — it fills the new canvas with no letterbox bands
 * and makes A→B→A a true round-trip (within 1 EMU of rounding), which a
 * uniform fit-and-center scale cannot be. Font sizes are left alone.
 */
export function setSlideSize(opened: OpenedPptx, cx: number, cy: number): boolean {
  const { deck, archive } = opened
  const old = deck.size
  if (old.cx === cx && old.cy === cy) return false
  const presPath = 'ppt/presentation.xml'
  const pres = archive.readText(presPath)
  if (!pres) return false
  const sldSz = /<p:sldSz\b[^>]*?\/?>/.exec(pres)?.[0]
  if (!sldSz) return false
  // re-emit the tag from its parsed attributes: cx=/cy= are rewritten whatever
  // quote style they were written in, and a tag carrying neither cannot be
  // resized — reporting success would rescale the model while the saved file
  // kept the old size
  const hasCx = /\bcx=["']\d+["']/.test(sldSz)
  const hasCy = /\bcy=["']\d+["']/.test(sldSz)
  if (!hasCx && !hasCy) return false
  const next = pres.replace(sldSz, () =>
    sldSz.replace(/\bcx=["']\d+["']/, `cx="${cx}"`).replace(/\bcy=["']\d+["']/, `cy="${cy}"`),
  )
  archive.entries.set(presPath, Buffer.from(next, 'utf8'))
  deck.size = { cx, cy }

  const sx = cx / old.cx
  const sy = cy / old.cy
  const scaleOffset = (o: { x: number; y: number; cx: number; cy: number }) => {
    o.x = Math.round(o.x * sx)
    o.y = Math.round(o.y * sy)
    o.cx = Math.round(o.cx * sx)
    o.cy = Math.round(o.cy * sy)
  }
  for (const slide of deck.slides) {
    for (const el of slide.elements) {
      const o = el.transform.offset
      if (!o.cx && !o.cy) continue
      scaleOffset(o)
      el.dirtyTransform = true
    }
  }

  // layout/master scaled in sync (PowerPoint also rewrites masters on resize;
  // otherwise decorations/inherited placeholders still lay out at the old size).
  // A deliberate user action that is the exception to the never-write-masters rule.
  for (const part of listMasterParts(archive)) {
    const partSlide = parseMasterPart(archive, part.partPath)
    if (!partSlide) continue
    let touched = false
    for (const el of partSlide.elements) {
      const o = el.transform.offset
      if (!o.cx && !o.cy) continue
      scaleOffset(o)
      el.dirtyTransform = true
      touched = true
    }
    if (touched) archive.entries.set(part.partPath, Buffer.from(patchSlideXml(partSlide), 'utf8'))
  }
  deck.slides.forEach((_, i) => materializeSlide(opened, i))
  return true
}

/** Append a batch of raw shape slices at the slide end and materialize; returns the new slide and new element ids (in append order). */
export function appendRawElements(
  opened: OpenedPptx,
  slideIndex: number,
  xmls: string[],
): { slide: Slide; elementIds: string[] } | null {
  const slide = opened.deck.slides[slideIndex]
  if (!slide || !xmls.length) return null
  const before = slide.elements.length
  for (const xml of xmls) {
    slide.elements.push({
      id: `rawnew_${slide.elements.length}`,
      type: 'passthrough',
      kind: 'unknown',
      anchor: { spIndex: slide.elements.length, originalXml: xml, range: [0, 0] },
      transform: { offset: { x: 0, y: 0, cx: 0, cy: 0 }, rot: 0, flipH: false, flipV: false },
    })
  }
  slide.structureDirty = true
  const fresh = materializeSlide(opened, slideIndex)
  if (!fresh) return null
  return { slide: fresh, elementIds: fresh.elements.slice(before).map((e) => e.id) }
}

/** Insert a table: build a graphicFrame slice, append, and reparse. */
export function addTable(
  opened: OpenedPptx,
  slideIndex: number,
  opts: NewTableOptions,
): { slide: Slide; elementId: string } | null {
  const slide = opened.deck.slides[slideIndex]
  if (!slide) return null
  const r = appendRawElements(opened, slideIndex, [buildTableXml(slide, opts)])
  return r ? { slide: r.slide, elementId: r.elementIds[r.elementIds.length - 1]! } : null
}

// ── Table cell text editing ─────────────────────────────────────────────

/**
 * All <a:gridCol> spans in document order. gridCol comes in both forms —
 * self-closing, and paired when it carries children (Google Slides exports
 * attach an <a:extLst> a16:colId to every column) — so a self-closing-only
 * regex undercounts columns or, worse, indexes the wrong one on mixed tables.
 */
function gridColSpans(xml: string): Array<{ start: number; end: number; open: string }> {
  const spans: Array<{ start: number; end: number; open: string }> = []
  const re = /<a:gridCol\b[^>]*?(\/)?>/g
  let m: RegExpExecArray | null
  while ((m = re.exec(xml)) !== null) {
    if (m[1]) {
      spans.push({ start: m.index, end: m.index + m[0].length, open: m[0] })
    } else {
      const close = xml.indexOf('</a:gridCol>', re.lastIndex)
      if (close < 0) break
      const end = close + '</a:gridCol>'.length
      spans.push({ start: m.index, end, open: m[0] })
      re.lastIndex = end
    }
  }
  return spans
}

/** Locate the nth <tag>…</tag> span in the xml (a:tr/a:tc never self-nest, so a sequential scan suffices). */
function nthTagSpan(xml: string, tag: string, n: number): { start: number; end: number } | null {
  const openRe = new RegExp(`<${tag}(?:\\s[^>]*)?>`, 'g')
  let m: RegExpExecArray | null
  let i = 0
  while ((m = openRe.exec(xml)) !== null) {
    const close = xml.indexOf(`</${tag}>`, openRe.lastIndex)
    if (close < 0) return null
    const end = close + `</${tag}>`.length
    if (i === n) return { start: m.index, end }
    i++
    openRe.lastIndex = end
  }
  return null
}

/**
 * Rewrite table cell text: XML surgery (replacing the txBody paragraphs of the
 * col-th a:tc inside the row-th a:tr, keeping bodyPr/lstStyle/tcPr) with the model
 * synced. col is the tc index (not the logical column).
 */
export function editTableCellText(
  slide: Slide,
  elementId: string,
  row: number,
  col: number,
  paragraphs: Paragraph[],
): boolean {
  const el = slide.elements.find((e) => e.id === elementId)
  if (!el || el.type !== 'table') return false
  const table = el as TableElement
  const cell = table.rows[row]?.[col]
  if (!cell || cell.merged) return false

  const xml = el.anchor.originalXml
  const tr = nthTagSpan(xml, 'a:tr', row)
  if (!tr) return false
  const trXml = xml.slice(tr.start, tr.end)
  const tc = nthTagSpan(trXml, 'a:tc', col)
  if (!tc) return false
  const tcXml = trXml.slice(tc.start, tc.end)

  const txOpen = /<a:txBody(\s[^>]*)?>/.exec(tcXml)
  const txEnd = tcXml.lastIndexOf('</a:txBody>')
  if (!txOpen || txEnd < 0) return false
  const inner = tcXml.slice(txOpen.index + txOpen[0].length, txEnd)
  const bodyPr =
    /<a:bodyPr\b(?:[^>]*?)(?:\/>|>[\s\S]*?<\/a:bodyPr>)/.exec(inner)?.[0] ?? '<a:bodyPr/>'
  const lstStyle = /<a:lstStyle\b(?:[^>]*?)(?:\/>|>[\s\S]*?<\/a:lstStyle>)/.exec(inner)?.[0] ?? ''
  const paras = (paragraphs.length ? paragraphs : [{ runs: [{ text: '' }] }])
    .map((p) => generateParagraphXml(p))
    .join('')

  const newTc =
    tcXml.slice(0, txOpen.index + txOpen[0].length) +
    bodyPr +
    lstStyle +
    keepFieldParagraphProps(paras, inner) +
    tcXml.slice(txEnd)
  const newTr = trXml.slice(0, tc.start) + newTc + trXml.slice(tc.end)
  const next = xml.slice(0, tr.start) + newTr + xml.slice(tr.end)
  // a table that holds an equation is wrapped as PowerPoint wraps one; one already wrapped
  // loses the wrapper with its last equation, else its Fallback says what its cells now say
  el.anchor.originalXml = next.startsWith('<mc:') ? settleMathWrapper(next) : wrapMathAnchor(next)

  // Model sync: keep anchor/insets (for render layout), replace paragraphs
  cell.text = {
    ...(cell.text ?? { insets: { l: 91440, r: 91440, t: 45720, b: 45720 } }),
    paragraphs,
  }
  slide.structureDirty = true
  return true
}

/**
 * Table style editing (surgical patch of a:tblPr + a:tcPr):
 * apply a preset style or change firstRow/bandRow/shading/borders without touching
 * cell text. anchor.originalXml is patched directly; structureDirty=true triggers
 * the save rebuild.
 */
export function editTableStyle(slide: Slide, elementId: string, edit: TableStyleEdit): boolean {
  const el = slide.elements.find((e) => e.id === elementId)
  if (!el || el.type !== 'table') return false
  el.anchor.originalXml = patchTableStyleXml(el.anchor.originalXml, edit)
  slide.structureDirty = true
  return true
}

/**
 * Ensure ppt/tableStyles.xml contains the given custom style (injected the first
 * time a preset is applied). Creates the part when missing, adding the
 * [Content_Types].xml Override and presentation rels.
 */
export function ensureTableStylePart(
  opened: OpenedPptx,
  styleId: string,
  styleDefXml: string,
): void {
  const { archive } = opened
  const path = 'ppt/tableStyles.xml'
  const existing = archive.readText(path)
  const next = ensureTableStyleXml(existing, styleId, styleDefXml)
  if (existing === next) return
  archive.entries.set(path, Buffer.from(next, 'utf8'))
  if (existing) return
  const ctPath = '[Content_Types].xml'
  const ct = archive.readText(ctPath)
  if (ct && !hasContentTypeOverride(ct, path)) {
    archive.entries.set(
      ctPath,
      Buffer.from(
        ct.replace(
          '</Types>',
          `<Override PartName="/${path}" ContentType="application/vnd.openxmlformats-officedocument.presentationml.tableStyles+xml"/></Types>`,
        ),
        'utf8',
      ),
    )
  }
  const presRelsPath = 'ppt/_rels/presentation.xml.rels'
  const presRels = archive.readText(presRelsPath)
  if (presRels && !presRels.includes('/relationships/tableStyles"')) {
    const maxRid = maxRelationshipIdNumber(presRels)
    const rel = `<Relationship Id="rId${maxRid + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/tableStyles" Target="tableStyles.xml"/>`
    archive.entries.set(
      presRelsPath,
      Buffer.from(presRels.replace('</Relationships>', rel + '</Relationships>'), 'utf8'),
    )
  }
}

/**
 * Chart editing (charts created by this app, rebuilding the chart part):
 * find the element's chart part path (via slide rels), rebuild the XML with the
 * new data/type/colors, and write it back to the archive. structureDirty=true
 * triggers a reparse.
 */
export function editChartElement(
  opened: OpenedPptx,
  slideIndex: number,
  elementId: string,
  patch: {
    kind?: NewChartKind
    /** Bar direction for an explicit type change ('bar' = horizontal) */
    barDir?: 'col' | 'bar'
    categories?: string[]
    series?: Array<{ name: string; values: number[] }>
    title?: string
    colorScheme?: string[]
    legendPos?: 'b' | 't' | 'r' | 'l' | 'none'
    /** true without a spec: the values of every series; false: no labels */
    dataLabels?: boolean
    /** Which marks are labelled, with what, and where (implies dataLabels) */
    dataLabelSpec?: ChartLabelSpec
    valAxisTickOut?: boolean
    catAxisTickOut?: boolean
    catAxisHidden?: boolean
    catAxisLineHidden?: boolean
    dropLines?: boolean
    hiLowLines?: boolean
    gridlines?: boolean
    minorGridlines?: boolean
    catGridlines?: boolean
    catMinorGridlines?: boolean
    dataTable?: boolean
    /** '' = clear */
    catAxisTitle?: string
    valAxisTitle?: string
    gapWidthPct?: number
    overlapPct?: number
    valAxisHidden?: boolean
    /** Doughnut hole size percent (kept from the existing chart when unspecified) */
    holeSizePct?: number
    /** Swap rows/columns: categories ↔ series (mutually exclusive with categories/series patches, triggered separately in the UI) */
    switchRowCol?: boolean
    /** Per-point fill overrides, data row → pointIdx → color; null clears back to the series
     *  color. A data row is an entry of getChartElementData's series (a bubble series is two) */
    pointColors?: Record<number, Record<number, string | null>>
    /** One series' color, by data row; the other series keep theirs */
    seriesColors?: Record<number, string>
    /** 3-D columns and bars: the solid one series is drawn as, by data row */
    seriesShapes?: Record<number, ChartBarShape>
  },
  groupId?: string,
): boolean {
  const slide = opened.deck.slides[slideIndex]
  if (!slide) return false
  const found = findChart(slide, elementId, groupId)
  if (!found) return false
  const chartEl = found.el
  if (chartEl.descr !== 'aislides-chart') return false // only charts created by this app are editable

  const { archive } = opened
  const chartPath = ensureOwnedChartPart(opened, slide, found)
  if (!chartPath) return false

  // Read existing chart data (used to fill unspecified fields)
  const existing = chartEl.chart
  // Combo charts (bar+line) parse with main kind 'bar' and line series carrying plotKind='line':
  // when the type isn't explicitly changed, rebuild as comboBarLine so data/color-only edits
  // don't degrade combos into plain bar charts; likewise stacked bar → barStacked and pie with
  // a hole → doughnut, so style-only edits don't lose the type subvariant
  const isCombo = existing.kind === 'bar' && existing.series.some((s) => s.plotKind === 'line')
  const derivedKind: NewChartKind =
    existing.kind === 'unknown'
      ? 'bar'
      : isCombo
        ? comboSubKind(existing)
        : isAreaColumnCombo(existing)
          ? 'comboAreaColumn'
          : existing.kind === 'bar'
            ? existing.bar3D
              ? bar3DSubKind(existing)
              : existing.grouping === 'percentStacked'
                ? 'barPercentStacked'
                : existing.grouping === 'stacked'
                  ? 'barStacked'
                  : existing.pseudo3D
                    ? 'bar3D'
                    : 'bar'
            : existing.kind === 'pie'
              ? (existing.holePct ?? 0) > 0
                ? 'doughnut'
                : existing.pseudo3D
                  ? 'pie3D'
                  : 'pie'
              : derivedFamilyKind(existing)
  let kind: NewChartKind = patch.kind ?? derivedKind
  // chart types sharing the plot area stay as the file had them unless the type is changed
  // or one of PowerPoint's own Combo entries already says the same
  const plainLineCombo =
    isCombo &&
    !existing.bar3D &&
    existing.barDir !== 'bar' &&
    (existing.grouping ?? 'clustered') === 'clustered' &&
    existing.series.every((s) => !s.plotKind || s.plotKind === 'bar' || s.plotKind === 'line')
  const filePlots =
    patch.kind == null && !plainLineCombo && !(isAreaColumnCombo(existing) && !existing.bar3D)
      ? chartPlotSpecs(existing)
      : undefined
  // Horizontal bar direction is preserved through rebuilds; an explicit type change resets it unless the patch asks for barDir 'bar' (the gallery's horizontal-bar entry)
  const barDir =
    patch.barDir ??
    (patch.kind == null &&
    existing.kind === 'bar' &&
    existing.barDir === 'bar' &&
    (!isCombo || filePlots)
      ? ('bar' as const)
      : undefined)
  const current = chartDataRows(existing, bubbleSizeNames(opened, chartPath))
  let categories = patch.categories ?? current.categories
  let series = patch.series ?? current.series
  // Per-point colors survive every rebuild (parsed <c:dPt> back-fill), with patch overrides on top
  let pointColors = dataRowPointColors(existing)
  if (patch.pointColors) {
    for (const [si, pts] of Object.entries(patch.pointColors)) {
      const row = (pointColors[Number(si)] ??= [])
      for (const [pi, c] of Object.entries(pts)) row[Number(pi)] = c ?? undefined
    }
  }
  if (patch.switchRowCol) {
    const cats = categories
    categories = series.map((s) => s.name)
    const transposed: typeof pointColors = cats.map((_, ci) =>
      pointColors.some((row) => row?.[ci] != null)
        ? pointColors.map((row) => row?.[ci])
        : undefined,
    )
    series = cats.map((cat, ci) => ({ name: cat, values: series.map((s) => s.values[ci] ?? 0) }))
    pointColors = transposed
  }
  const title = patch.title ?? existing.title
  // with the series of all but one type gone, the chart is that type alone
  const plots = filePlots ? fitPlotCounts(filePlots, series.length) : undefined
  if (plots?.length === 1) kind = plotSpecKind(plots[0]!)

  // Style: fields not in the patch keep the values parsed from the existing part (rebuild loses no style)
  const legendPos =
    patch.legendPos ??
    (existing.legendPos == null ? 'none' : existing.legendPos === 'tr' ? 'r' : existing.legendPos)
  const dataLabels = patch.dataLabels ?? (patch.dataLabelSpec ? true : chartHasLabels(existing))
  // labels switched on by themselves are the plain values; otherwise the chart keeps what it shows
  const dataLabelSpec =
    patch.dataLabelSpec ?? (patch.dataLabels === undefined ? chartLabelSpec(existing) : undefined)
  const valAxisTickOut = patch.valAxisTickOut ?? !!existing.valAxis?.majorTickOut
  const catAxisTickOut = patch.catAxisTickOut ?? !!existing.catAxis?.majorTickOut
  const catAxisHidden = patch.catAxisHidden ?? !!existing.catAxis?.hidden
  const catAxisLineHidden = patch.catAxisLineHidden ?? !!existing.catAxis?.lineHidden
  const dropLines = patch.dropLines ?? !!existing.dropLines
  const hiLowLines = patch.hiLowLines ?? !!existing.hiLowLines
  const gridlines = patch.gridlines ?? !!existing.valAxis?.gridColor
  const minorGridlines =
    patch.minorGridlines ?? !!(existing.valAxis?.minorGridColor || existing.valAxis?.minorGridAuto)
  const dataTable = patch.dataTable ?? !!existing.dataTable
  const catGridlines = patch.catGridlines ?? !!existing.catAxis?.gridColor
  const catMinorGridlines =
    patch.catMinorGridlines ??
    !!(existing.catAxis?.minorGridColor || existing.catAxis?.minorGridAuto)
  const catAxisTitle = patch.catAxisTitle ?? existing.catAxis?.title
  const valAxisTitle = patch.valAxisTitle ?? existing.valAxis?.title
  const gapWidthPct = patch.gapWidthPct ?? existing.gapWidthPct
  // An overlap belongs to clustered bars: a stacked chart writes its own 100, which must not
  // follow the chart into a clustered kind, nor a clustered one's into another grouping
  const wasClustered =
    existing.kind === 'bar' && (existing.grouping ?? 'clustered') === 'clustered' && !isCombo
  // a combo's columns are clustered too, and keep theirs while the chart stays a combo
  const wasCombo = isCombo || isAreaColumnCombo(existing)
  const overlapPct =
    kind === 'bar'
      ? (patch.overlapPct ?? (wasClustered ? existing.overlapPct : undefined))
      : kind.startsWith('combo') || (plots && plots.length > 1)
        ? (patch.overlapPct ?? (wasCombo ? existing.overlapPct : undefined))
        : undefined
  const valAxisHidden = patch.valAxisHidden ?? !!existing.valAxis?.hidden
  // Colors: when unspecified, the series that have an explicit color keep it (type/data changes keep the palette)
  const existingColors = existing.series.map((s) => s.color)
  let colorScheme: Array<string | undefined> | undefined =
    patch.colorScheme ?? (existingColors.some((c) => !!c) ? existingColors : undefined)
  if (patch.seriesColors && !patch.switchRowCol) {
    const rowSeries = dataRowSeries(existing)
    const scheme = colorScheme
    const next = existing.series.map((s, i) => scheme?.[i % scheme.length] ?? s.color)
    for (const [row, color] of Object.entries(patch.seriesColors)) {
      const si = rowSeries[Number(row)]
      if (si != null) next[si] = color
    }
    colorScheme = next
  }
  // a partly coloured chart gives a new series no colour instead of cycling a gap-filled list
  if (!patch.colorScheme && colorScheme?.some((c) => !c) && series.length > colorScheme.length)
    colorScheme = [...colorScheme, ...Array<undefined>(series.length - colorScheme.length)]
  // a series keeps its solid; rows that changed places take the one they all share
  let seriesShapes: Array<ChartBarShape | undefined> | undefined
  if (isBar3DKind(kind) || plots?.some((p) => p.kind === 'bar' && p.threeD)) {
    const shapes = existing.series.map((s) => s.shape ?? existing.barShape ?? 'box')
    const shared = shapes.every((sh) => sh === shapes[0]) ? shapes[0] : undefined
    seriesShapes = patch.switchRowCol ? series.map(() => shared) : shapes
    if (patch.seriesShapes && !patch.switchRowCol)
      for (const [row, shape] of Object.entries(patch.seriesShapes))
        seriesShapes[Number(row)] = shape
    // a series added past the last takes the shape the others share
    for (let i = shapes.length; i < series.length; i++) seriesShapes[i] ??= shared
  }
  // A custom doughnut hole used to reset to the build default on every rebuild.
  // A plain pie parses as holePct 0 — forwarding that would clamp a pie→doughnut
  // switch to a 1% hole, so only a real (nonzero) hole is preserved.
  const holeSizePct = patch.holeSizePct ?? (existing.holePct || undefined)

  // A chart of the 2014 extension is rebuilt as one: its data, title and layout
  // can change; a change to or from a classic kind would need another part type
  const chartex = /\/chartEx\d+\.xml$/.test(chartPath)
  if (chartex !== isChartexKind(kind)) return false
  if (isChartexKind(kind)) {
    const source = { ...(title !== undefined ? { title } : {}), categories, series }
    const workbookRId = writeChartWorkbook(opened, chartPath, { kind, categories, series })
    archive.entries.set(
      chartPath,
      Buffer.from(buildChartexPartXml(source, kind, workbookRId), 'utf8'),
    )
    slide.structureDirty = true
    return true
  }

  // a line chart whose strokes were all set to one width other than the default keeps it
  const strokes = new Set(existing.series.map((sr) => sr.lineWidthPt))
  const stroke = strokes.size === 1 ? [...strokes][0] : undefined
  const keptLineWidthPt =
    existing.kind === 'line' && kind.startsWith('line') && stroke && stroke !== 2.25
      ? stroke
      : undefined
  const opts: NewChartOptions = {
    kind,
    ...(title !== undefined ? { title } : {}),
    categories,
    series,
    offset: { x: 0, y: 0, cx: 0, cy: 0 },
    legendPos,
    dataLabels,
    gridlines,
    ...(minorGridlines ? { minorGridlines } : {}),
    ...(catGridlines ? { catGridlines } : {}),
    ...(catMinorGridlines ? { catMinorGridlines } : {}),
    ...(dataLabels && dataLabelSpec ? { dataLabelSpec } : {}),
    ...(valAxisTickOut ? { valAxisTickOut } : {}),
    ...(catAxisTickOut ? { catAxisTickOut } : {}),
    ...(catAxisHidden ? { catAxisHidden } : {}),
    ...(catAxisLineHidden ? { catAxisLineHidden } : {}),
    ...(dropLines ? { dropLines } : {}),
    ...(hiLowLines ? { hiLowLines } : {}),
    ...(dataTable ? { dataTable } : {}),
    ...(catAxisTitle ? { catAxisTitle } : {}),
    ...(valAxisTitle ? { valAxisTitle } : {}),
    ...(gapWidthPct != null ? { gapWidthPct } : {}),
    ...(overlapPct ? { overlapPct } : {}),
    ...(valAxisHidden ? { valAxisHidden } : {}),
    ...(existing.valAxis?.numFmt ? { numberFormat: existing.valAxis.numFmt } : {}),
    ...(existing.defaultTextPt ? { textSizePt: existing.defaultTextPt } : {}),
    ...(keptLineWidthPt ? { lineWidthPt: keptLineWidthPt } : {}),
    ...(barDir ? { barDir } : {}),
    ...(pointColors.some((row) => row?.some((c) => c != null)) ? { pointColors } : {}),
    ...(colorScheme ? { colorScheme } : {}),
    ...(holeSizePct != null ? { holeSizePct } : {}),
    ...(seriesShapes?.some((sh) => sh && sh !== 'box') ? { seriesShapes } : {}),
    ...(plots && plots.length > 1 ? { plots } : {}),
  }
  const workbookRId = writeChartWorkbook(opened, chartPath, opts)
  archive.entries.set(chartPath, Buffer.from(buildChartSpaceXml(opts, workbookRId), 'utf8'))
  slide.structureDirty = true
  return true
}

/**
 * Mark a chart not created by this app as editable (cNvPr descr="aislides-chart"):
 * only tags it without rewriting the chart part (the conversion itself is
 * lossless); subsequent edits go through editChartElement's rebuild template, and
 * fine-grained formatting beyond the parsed model (number formats/per-point
 * styles etc.) is dropped at that point.
 */
export function markChartEditable(slide: Slide, elementId: string, groupId?: string): boolean {
  const found = findChart(slide, elementId, groupId)
  if (!found) return false
  const chartEl = found.el
  if (chartEl.descr === 'aislides-chart') return true
  const mark = (xml: string): string => {
    const m = /<p:cNvPr\b[^>]*\/?>/.exec(xml)
    if (!m) return xml
    const tag = m[0].includes('descr="')
      ? m[0].replace(/descr="[^"]*"/, 'descr="aislides-chart"')
      : m[0].replace(/(\/?>)$/, ' descr="aislides-chart"$1')
    return xml.slice(0, m.index) + tag + xml.slice(m.index + m[0].length)
  }
  if (mark(found.xml) === found.xml) return false
  if (!found.member) chartEl.anchor.originalXml = mark(found.xml)
  else if (!patchGroupMemberXml(found.member.grp, found.member.chain, mark)) return false
  chartEl.descr = 'aislides-chart'
  slide.structureDirty = true
  return true
}

/** Escape RegExp special characters. */
function escapeRegex(s: string): string {
  return s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
}

const bubbleSubKind = (model: ChartElement['chart']): 'bubble' | 'bubble3D' =>
  model.series.some((s) => s.bubble3D) ? 'bubble3D' : 'bubble'

/** The 3-D column kind a c:bar3DChart model is rebuilt as: its grouping decides */
function bar3DSubKind(model: ChartElement['chart']): NewChartKind {
  if (model.grouping === 'percentStacked') return 'bar3DPercentStacked'
  if (model.grouping === 'stacked') return 'bar3DStacked'
  return model.grouping === 'standard' ? 'bar3DStandard' : 'bar3D'
}

/** The chart types a plot area holds, each with its run of series; none for a single type */
function chartPlotSpecs(model: ChartElement['chart']): ChartPlotSpec[] | undefined {
  if ((model.kind !== 'bar' && model.kind !== 'area' && model.kind !== 'line') || model.stock)
    return undefined
  const groupingOf = (kind: ChartPlotSpec['kind']): ChartPlotSpec['grouping'] => {
    const g =
      kind === 'bar'
        ? (model.grouping ?? 'clustered')
        : kind === 'area'
          ? ((model.kind === 'area' ? model.grouping : model.areaGrouping) ?? 'standard')
          : ((model.kind === 'line' ? model.grouping : undefined) ?? 'standard')
    return g === 'stacked' || g === 'percentStacked' || g === 'clustered' ? g : 'standard'
  }
  const plots: ChartPlotSpec[] = []
  for (const s of model.series) {
    const kind = (s.plotKind ?? model.kind) as ChartPlotSpec['kind']
    const threeD = !!(kind === 'bar' ? model.bar3D : kind === 'area' ? model.area3D : model.line3D)
    const secondary = !!s.secondaryAxis && !threeD
    const last = plots[plots.length - 1]
    if (last && last.kind === kind && !!last.secondary === secondary) {
      last.count++
      if (s.marker) last.markers = true
    } else
      plots.push({
        kind,
        grouping: groupingOf(kind),
        count: 1,
        ...(secondary ? { secondary } : {}),
        ...(threeD ? { threeD } : {}),
        ...(s.marker ? { markers: true } : {}),
      })
  }
  return plots.length > 1 ? plots : undefined
}

/** The kind one chart type is written as on its own */
function plotSpecKind(p: ChartPlotSpec): NewChartKind {
  const suffix =
    p.grouping === 'percentStacked' ? 'PercentStacked' : p.grouping === 'stacked' ? 'Stacked' : ''
  if (p.kind === 'bar') {
    if (!p.threeD) return `bar${suffix}` as NewChartKind
    return p.grouping === 'standard' ? 'bar3DStandard' : (`bar3D${suffix}` as NewChartKind)
  }
  if (p.kind === 'area') return `area${p.threeD ? '3D' : ''}${suffix}` as NewChartKind
  return p.threeD
    ? 'line3D'
    : (`line${suffix}${p.markers ? 'Markers' : 'NoMarkers'}` as NewChartKind)
}

/** The same chart types over `total` series: a series added goes to the last type, one
 *  taken away leaves it */
function fitPlotCounts(plots: ChartPlotSpec[], total: number): ChartPlotSpec[] {
  const out = plots.map((p) => ({ ...p }))
  let extra = total - out.reduce((a, p) => a + p.count, 0)
  if (extra > 0) out[out.length - 1]!.count += extra
  for (let i = out.length - 1; i >= 0 && extra < 0; i--) {
    const cut = Math.min(out[i]!.count, -extra)
    out[i]!.count -= cut
    extra += cut
  }
  return out.filter((p) => p.count > 0)
}

/** The kind a line, area, scatter or stock model is rebuilt as, so an edit keeps its sub-type */
function derivedFamilyKind(model: ChartElement['chart']): NewChartKind {
  const suffix =
    model.grouping === 'percentStacked'
      ? 'PercentStacked'
      : model.grouping === 'stacked'
        ? 'Stacked'
        : ''
  if (model.stock) return model.stock.upDownBars ? 'stockOHLC' : 'stockHLC'
  if (model.surface) {
    if (model.surface.threeD) return model.surface.wireframe ? 'surfaceWireframe3D' : 'surface3D'
    return model.surface.wireframe ? 'contourWireframe' : 'contour'
  }
  if (model.kind === 'line' && model.line3D) return 'line3D'
  if (model.kind === 'line') return `line${suffix}${lineSubKind(model)}` as NewChartKind
  if (model.kind === 'area') return `area${model.area3D ? '3D' : ''}${suffix}` as NewChartKind
  if (model.kind === 'scatter')
    return model.series.some((s) => s.bubbleSizes) ? bubbleSubKind(model) : scatterSubKind(model)
  return model.kind as NewChartKind
}

/**
 * A chart's data as the rows the data sheet edits. An X-Y chart has its X values as the
 * categories; a bubble series is two columns, its Y values and its sizes.
 */
function chartDataRows(
  model: ChartElement['chart'],
  sizeNames: Array<string | undefined> = [],
): {
  categories: string[]
  series: Array<{ name: string; values: number[] }>
} {
  const plain = (s: ChartElement['chart']['series'][number]) => ({
    name: s.name ?? '',
    values: s.values.map((v) => v ?? 0),
  })
  if (model.kind !== 'scatter')
    return { categories: model.categories, series: model.series.map(plain) }
  const xs = model.series.find((s) => s.xValues)?.xValues
  const categories =
    xs && model.categories.every((c) => c === '') ? xs.map((x) => String(x ?? 0)) : model.categories
  let bubble = 0
  const series = model.series.flatMap((s) =>
    s.bubbleSizes
      ? [plain(s), { name: sizeNames[bubble++] ?? '', values: s.bubbleSizes.map((v) => v ?? 0) }]
      : [plain(s)],
  )
  return { categories, series }
}

/** The model series each data row belongs to; a bubble series' size row has none */
function dataRowSeries(model: ChartElement['chart']): Array<number | undefined> {
  return model.series.flatMap((s, i) => (s.bubbleSizes ? [i, undefined] : [i]))
}

/** Point colours per data row: a bubble series' colours sit on its Y row, its size row has none */
function dataRowPointColors(
  model: ChartElement['chart'],
): Array<Array<string | undefined> | undefined> {
  return model.series.flatMap((s) => {
    const colors = s.pointColors ? [...s.pointColors] : undefined
    return s.bubbleSizes ? [colors, undefined] : [colors]
  })
}

/** A chart with its own bytes: top-level, or the member `elementId` of the top-level group `groupId`. */
function findChart(
  slide: Slide,
  elementId: string,
  groupId?: string,
): {
  el: ChartElement
  xml: string
  member?: { grp: GroupElement; chain: SlideElement[] }
} | null {
  if (!groupId) {
    const el = slide.elements.find((e) => e.id === elementId)
    return el?.type === 'chart' ? { el, xml: el.anchor.originalXml } : null
  }
  const member = findGroupMember(slide, groupId, elementId)
  const el = member?.chain.at(-1)
  const xml = member && groupMemberXml(member.grp, member.chain)
  return member && el?.type === 'chart' && xml != null ? { el, xml, member } : null
}

/** The chart part a chart frame on `slide` points at */
function chartPartPath(opened: OpenedPptx, slide: Slide, frameXml: string): string | undefined {
  const rels = opened.archive.readText(relsPathFor(slide.path))
  const rId = /r:id=["']([^"']+)["']/.exec(frameXml)?.[1]
  if (!rels || !rId) return undefined
  const target = new RegExp(`Id=["']${escapeRegex(rId)}["'][^>]*Target=["']([^"']+)["']`).exec(rels)
  return target ? resolveTarget(slide.path, target[1]!) : undefined
}

/**
 * Copy-on-write for legacy decks whose chart part is still referenced by another slide
 * or frame: clones the chart part (plus its embedded workbook/style parts) before mutating.
 */
function ensureOwnedChartPart(
  opened: OpenedPptx,
  slide: Slide,
  found: NonNullable<ReturnType<typeof findChart>>,
): string | undefined {
  const { archive } = opened
  const oldRid = /r:id=["']([^"']+)["']/.exec(found.xml)?.[1]
  const chartPath = chartPartPath(opened, slide, found.xml)
  if (!oldRid || !chartPath) return chartPath

  let sharedElsewhere = false
  for (const s of opened.deck.slides) {
    for (const rel of archive.readRels(s.path).values()) {
      if (s.path === slide.path && rel.id === oldRid) continue
      if (rel.targetMode !== 'External' && resolveTarget(s.path, rel.target) === chartPath) {
        sharedElsewhere = true
        break
      }
    }
    if (sharedElsewhere) break
  }

  const chartRidRe = new RegExp(
    `<(?:c|cx):chart\\b[^>]*\\br:id=["']${escapeRegex(oldRid)}["']`,
    'g',
  )
  let sameSlideRefs = 0
  for (const el of slide.elements) {
    const matches = el.anchor.originalXml.match(chartRidRe)
    if (matches) sameSlideRefs += matches.length
  }
  if (!sharedElsewhere && sameSlideRefs <= 1) return chartPath

  const cloned = cloneChartPart(archive, chartPath)
  if (!cloned) return chartPath

  if (sameSlideRefs <= 1) {
    return retargetRelationshipTarget(archive, slide.path, oldRid, cloned) ? cloned : chartPath
  }

  const relType =
    archive.readRels(slide.path).get(oldRid)?.type ??
    (/\/chartEx\d+\.xml$/.test(cloned) ? CHARTEX_REL_TYPE : CHART_REL_TYPE)
  const newRid = appendRelationship(archive, slide.path, relType, relTarget(slide.path, cloned))
  const rebind = (xml: string): string =>
    xml.replace(
      new RegExp(`(<(?:c|cx):chart\\b[^>]*\\br:id=)(["'])${escapeRegex(oldRid)}\\2`),
      (_, prefix: string, q: string) => `${prefix}${q}${newRid}${q}`,
    )
  if (!found.member) found.el.anchor.originalXml = rebind(found.xml)
  else if (!patchGroupMemberXml(found.member.grp, found.member.chain, rebind)) return chartPath
  return cloned
}

/** The header of each bubble series' size column, kept only in the chart's embedded workbook */
function bubbleSizeNames(opened: OpenedPptx, chartPath: string): Array<string | undefined> {
  const { archive } = opened
  const xml = archive.readText(chartPath) ?? ''
  const refs = bubbleSizeHeaderRefs(xml)
  if (!refs.length) return []
  const linkedId = /<c:externalData\b[^>]*\br:id="([^"]+)"/.exec(xml)?.[1]
  const linked = linkedId ? archive.readRels(chartPath).get(linkedId) : undefined
  const bytes =
    linked && linked.targetMode !== 'External'
      ? archive.entries.get(resolveTarget(chartPath, linked.target))
      : undefined
  if (!bytes) return []
  const present = refs.filter((r): r is string => r != null)
  const texts = workbookCellTexts(bytes, present)
  return refs.map((r) => (r == null ? undefined : texts[present.indexOf(r)]))
}

function sizeNamesOf(
  opened: OpenedPptx | undefined,
  slide: Slide,
  frameXml: string,
): Array<string | undefined> {
  const path = opened ? chartPartPath(opened, slide, frameXml) : undefined
  return opened && path ? bubbleSizeNames(opened, path) : []
}

export function getChartElementData(
  slide: Slide,
  elementId: string,
  /** The open package: a bubble chart's size column takes its header from the embedded workbook */
  opened?: OpenedPptx,
  groupId?: string,
): {
  kind: string
  title: string
  categories: string[]
  series: Array<{ name: string; values: number[] }>
  /** Both by data row, like `series` */
  seriesColors: Array<string | undefined>
  pointColors: Array<Array<string | undefined> | undefined>
  /** The data rows that hold a bubble series' sizes: they have no color of their own */
  sizeRows: number[]
  /** 3-D columns and bars: the solid each series is drawn as, null for a series of another
   *  chart type in the same plot area; absent on any other chart */
  seriesShapes?: Array<ChartBarShape | null>
} | null {
  const found = findChart(slide, elementId, groupId)
  if (!found) return null
  const chartEl = found.el
  const rowSeries = dataRowSeries(chartEl.chart)
  return {
    kind: chartEl.chart.kind,
    title: chartEl.chart.title ?? '',
    ...chartDataRows(chartEl.chart, sizeNamesOf(opened, slide, found.xml)),
    seriesColors: rowSeries.map((si) => (si == null ? undefined : chartEl.chart.series[si]!.color)),
    pointColors: dataRowPointColors(chartEl.chart),
    sizeRows: rowSeries.flatMap((si, row) => (si == null ? [row] : [])),
    ...(chartEl.chart.kind === 'bar' && chartEl.chart.bar3D
      ? {
          seriesShapes: chartEl.chart.series.map((s) =>
            s.plotKind && s.plotKind !== 'bar'
              ? null
              : (s.shape ?? chartEl.chart.barShape ?? 'box'),
          ),
        }
      : {}),
  }
}

/**
 * Elements without text (pictures/charts etc.) return false.
 */
export interface ElementFontPatch {
  fontFamily?: string
  fontSizePt?: number
  strike?: boolean
  bold?: boolean
  italic?: boolean
  underline?: boolean
  /** #RRGGBB (explicit color: clears theme-link/inheritance flags) */
  color?: string
  /** A theme-linked pick, written as a schemeClr node; `color` must be its `resolveSchemePick` value. */
  colorScheme?: SchemeColorSpec
  /** a:rPr cap; 'none' is written explicitly so it overrides an inherited casing */
  cap?: 'none' | 'small' | 'all'
  /** a:rPr spc in points (0 = normal, negative = condensed) */
  letterSpacingPt?: number
  /** a:rPr kern in points: pairs are kerned from this size up; 0 turns kerning off */
  kernPt?: number
  /** a:rPr u value (sng, dbl, heavy, dotted, dash, wavy…); turns the underline on */
  underlineStyle?: string
  /** #RRGGBB for a:uFill, or null for an underline that follows the text colour */
  underlineColor?: string | null
  /** a:rPr strike value; turns the strikethrough on */
  strikeStyle?: 'sngStrike' | 'dblStrike'
  /** a:rPr baseline in percent (30 = superscript, -25 = subscript, 0 = none) */
  baselinePct?: number
  /** a:ea typeface, leaving the Latin and complex-script faces as they are */
  eaFontFamily?: string
  /** a:rPr lang: the language the text is proofed as (a BCP 47 tag) */
  lang?: string
  /** a:rPr noProof: true keeps the spelling check off the text */
  noProof?: boolean
  /** Text outline <a:rPr><a:ln>; null removes it. A part left out keeps the run's own; a new outline states no width (drawn at 0.75 pt), as PowerPoint writes a colour picked on plain text */
  outline?: { color?: string; widthEmu?: number } | null
  /** Text effects <a:rPr><a:effectLst>; null removes one, a key left out keeps the run's own */
  shadow?: ShadowPatch | null
  glow?: { color: string; radius: number } | null
  reflection?: ReflectionPatch | null
}

/** Give a run an East Asian face of its own (a:ea), leaving its Latin face as it is. */
export function setRunEaFont(r: TextRun, family: string, latinChanged = false): void {
  const latin = r.latinFamily ?? r.fontFamily
  // a rebuilt run writes the slots it holds, so the Latin face has to be one of them
  if (!r.latinFont && !r.fontImplicit && latin) {
    r.latinFont = latin
    if (latinChanged) r.latinFontDirty = true
  }
  r.eaFont = family
  r.eaFontDirty = true
  // what parse does on reopening: East Asian text draws with a:ea, its Latin characters with a:latin
  if (CJK_RE.test(r.text)) {
    if (latin && latin !== family) r.latinFamily = latin
    else delete r.latinFamily
    r.fontFamily = family
  }
}

/** Mark a run as text of `lang`; its East Asian line breaking follows, as a reparse would read it. */
export function setRunLang(r: TextRun, lang: string): void {
  r.lang = lang
  r.eaLang = eaScriptOfLang(r.altLang) ?? eaScriptOfLang(lang) ?? 'none'
}

/** Per-run size rewrite (relative grow/shrink); undefined = the run inherits its size. */
export type FontSizeMap = (pt: number | undefined) => number

function checkFontColorScheme(patch: ElementFontPatch): void {
  if (!patch.colorScheme) return
  if (typeof patch.color !== 'string' || !/^#?[0-9a-f]{6}$/i.test(patch.color)) {
    throw new Error('colorScheme needs color, its resolveSchemePick value')
  }
  schemeClrNodeXml(patch.colorScheme)
}

function applyFontPatch(
  paragraphs: Paragraph[],
  patch: ElementFontPatch,
  sizeMap?: FontSizeMap,
): void {
  const colorNodeXml = patch.colorScheme ? schemeClrNodeXml(patch.colorScheme) : undefined
  for (const p of paragraphs) {
    // Empty paragraph (e.g. a blank table cell): leave an empty marker run so the
    // format persists and text typed later inherits it
    if (!p.runs.length) p.runs.push({ text: '' })
    for (const r of p.runs) {
      if (patch.fontFamily !== undefined) {
        r.fontFamily = patch.fontFamily
        // User explicitly changed the font: the original latin/ea/cs keep-flags no longer
        // apply, write the new font back. csFont has to go with them or a rebuilt run
        // re-emits the old complex-script typeface and Arabic text never changes.
        delete r.latinFont
        delete r.eaFont
        delete r.csFont
        delete r.fontImplicit
        delete r.latinFamily
      }
      if (patch.fontSizePt !== undefined || sizeMap) {
        r.fontSize = sizeMap ? sizeMap(r.fontSize) : patch.fontSizePt
        delete r.fontSizeImplicit
      }
      if (patch.strike !== undefined) {
        r.strike = patch.strike
        // Explicit off must survive a rebuild as strike="noStrike" (see buildRPrAttrs)
        if (!patch.strike) {
          delete r.strikeStyle
          r.strikeExplicitNone = true
        } else {
          delete r.strikeExplicitNone
        }
      }
      if (patch.bold !== undefined) {
        r.bold = patch.bold
        delete r.boldImplicit
      }
      if (patch.italic !== undefined) {
        r.italic = patch.italic
        delete r.italicImplicit
      }
      if (patch.underline !== undefined) {
        r.underline = patch.underline
        if (!patch.underline) {
          delete r.underlineStyle
          r.underlineExplicitNone = true
        } else {
          delete r.underlineExplicitNone
        }
      }
      if (patch.color !== undefined) {
        r.color = patch.color
        delete r.colorFollowsTheme
        delete r.colorInherited
        delete r.colorNodeXml
        if (colorNodeXml) r.colorNodeXml = colorNodeXml
      }
      if (patch.cap !== undefined) {
        r.capExplicit = patch.cap
        if (patch.cap === 'none') delete r.cap
        else r.cap = patch.cap
      }
      if (patch.letterSpacingPt !== undefined) r.letterSpacing = patch.letterSpacingPt
      if (patch.kernPt !== undefined) r.kern = patch.kernPt
      if (patch.lang !== undefined) setRunLang(r, patch.lang)
      if (patch.noProof !== undefined) r.noProof = patch.noProof
      if (patch.underlineStyle !== undefined) {
        r.underline = true
        r.underlineStyle = patch.underlineStyle
        delete r.underlineExplicitNone
        delete r.underlineImplicit
      }
      if (patch.underlineColor !== undefined || (patch.underline === false && r.underlineColor)) {
        if (patch.underlineColor && r.underline) r.underlineColor = patch.underlineColor
        else delete r.underlineColor
        r.underlineColorDirty = true
      }
      if (patch.strikeStyle !== undefined) {
        r.strike = true
        r.strikeStyle = patch.strikeStyle
        delete r.strikeExplicitNone
      }
      if (patch.baselinePct !== undefined) {
        if (patch.baselinePct) r.baseline = patch.baselinePct
        else if (r.baseline != null) r.baseline = 0
      }
      if (patch.eaFontFamily !== undefined)
        setRunEaFont(r, patch.eaFontFamily, patch.fontFamily !== undefined)
      if (patch.outline !== undefined) {
        if (patch.outline)
          r.outline = {
            color: patch.outline.color ?? r.outline?.color ?? r.color ?? '#000000',
            widthEmu: patch.outline.widthEmu ?? r.outline?.widthEmu ?? 9525,
            ...(patch.outline.widthEmu === undefined && (!r.outline || r.outline.noWidth)
              ? { noWidth: true }
              : {}),
          }
        else delete r.outline
        delete r.outlineInherited
        r.outlineDirty = true
      }
      if (
        patch.shadow !== undefined ||
        patch.glow !== undefined ||
        patch.reflection !== undefined
      ) {
        const fx: EffectLstPatch = {
          ...(patch.shadow !== undefined ? { shadow: patch.shadow } : {}),
          ...(patch.glow !== undefined ? { glow: patch.glow } : {}),
          ...(patch.reflection !== undefined ? { reflection: patch.reflection } : {}),
        }
        r.effectsPatch = { ...r.effectsPatch, ...fx }
        const model: { shadow?: ShadowEffect; glow?: GlowEffect } = {}
        mirrorEffects(model as SlideElement, fx)
        if (fx.shadow !== undefined) {
          if (model.shadow) r.shadow = model.shadow
          else delete r.shadow
        }
        if (fx.glow !== undefined) {
          if (model.glow) r.glow = model.glow
          else delete r.glow
        }
        if (fx.reflection !== undefined) r.reflection = fx.reflection !== null
      }
    }
  }
}

export function setElementFont(
  slide: Slide,
  elementId: string,
  patch: ElementFontPatch,
  sizeMap?: FontSizeMap,
  /** a table: only these cells (default every cell) */
  cells?: ReadonlyArray<{ row: number; col: number }>,
): boolean {
  checkFontColorScheme(patch)
  const el = slide.elements.find((e) => e.id === elementId)
  if (!el) return false
  const apply = (paragraphs: Paragraph[]) => applyFontPatch(paragraphs, patch, sizeMap)
  if (el.type === 'text' || el.type === 'shape') {
    const t = el as TextElement
    if (!t.text?.paragraphs.length) return false
    apply(t.text.paragraphs)
    el.dirty = true
    return true
  }
  if (el.type === 'table') {
    const table = el as TableElement
    let changed = false
    for (let r = 0; r < table.rows.length; r++) {
      const row = table.rows[r]!
      for (let c = 0; c < row.length; c++) {
        const cell = row[c]!
        if (cell.merged || !cell.text?.paragraphs.length) continue
        if (cells && !cells.some((x) => x.row === r && x.col === c)) continue
        apply(cell.text.paragraphs)
        if (editTableCellText(slide, elementId, r, c, cell.text.paragraphs)) changed = true
      }
    }
    return changed
  }
  return false
}

// ── Find/replace ────────────────────────────────────────────────────────

export interface ReplaceOptions {
  matchCase?: boolean
  /** Replace only the first match (the "Replace" button; default replaces all) */
  firstOnly?: boolean
  /** Restrict to one slide/element (the "Replace" button acts on the currently hit element) */
  slideIndex?: number
  elementId?: string
}

const escapeRegExp = (s: string) => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')

/**
 * Deck-wide replace (a match may span consecutive runs of a paragraph: the
 * replacement lands in the run holding its first character and the matched text
 * is cut from the runs it covers, so untouched text keeps its own rPr). Covers
 * text/shape, table cells, and direct group children; dynamic field runs and
 * equations are skipped and no match spans one.
 * Returns the replacement count; elements on changed slides are flagged dirty.
 */
export function replaceAllInDeck(
  deck: SlideDeck,
  find: string,
  replace: string,
  opts: ReplaceOptions = {},
): { count: number; changedSlides: number[] } {
  if (!find) return { count: 0, changedSlides: [] }
  const re = new RegExp(escapeRegExp(find), opts.matchCase ? 'g' : 'gi')
  let budget = opts.firstOnly ? 1 : Infinity
  let count = 0
  const changed = new Set<number>()

  // A field run, an equation or an <a:br/> soft-break sentinel is a hard barrier: matches
  // may only span the consecutive plain runs between them. An equation's text is a reading
  // of its math, not text of the slide: replacing in it would leave plain text behind.
  const isBarrier = (r: TextRun): boolean => !!r.field || !!r.rawXml || r.text === '\n'
  const segmentsOf = (p: Paragraph): TextRun[][] => {
    const segments: TextRun[][] = []
    let current: TextRun[] = []
    for (const r of p.runs) {
      if (isBarrier(r)) {
        if (current.length) segments.push(current)
        current = []
      } else if (r.text) current.push(r)
    }
    if (current.length) segments.push(current)
    return segments
  }

  const replaceInParagraphs = (paragraphs: Paragraph[]): boolean => {
    let hit = false
    for (const p of paragraphs) {
      if (budget <= 0) return hit
      for (const runs of segmentsOf(p)) {
        if (budget <= 0) return hit
        hit = replaceInRuns(runs) || hit
      }
    }
    return hit
  }

  const replaceInRuns = (runs: TextRun[]): boolean => {
    let hit = false
    let full = ''
    const ends: number[] = []
    for (const r of runs) {
      full += r.text
      ends.push(full.length)
    }
    const out = runs.map(() => '')
    const runAt = (offset: number): number => {
      for (let k = 0; k < ends.length; k++) if (offset < ends[k]!) return k
      return ends.length - 1
    }
    const keep = (from: number, to: number): void => {
      let off = from
      for (let k = 0; k < ends.length && off < to; k++) {
        const end = ends[k]!
        if (end <= off) continue
        const take = Math.min(end, to) - off
        out[k] += full.slice(off, off + take)
        off += take
      }
    }
    re.lastIndex = 0
    let cursor = 0
    let n = 0
    let m: RegExpExecArray | null
    while (budget > 0 && (m = re.exec(full)) !== null) {
      n++
      budget--
      keep(cursor, m.index)
      out[runAt(m.index)] += replace
      cursor = m.index + m[0].length
    }
    if (n > 0) {
      keep(cursor, full.length)
      for (let i = 0; i < runs.length; i++) {
        if (runs[i]!.text !== out[i]) runs[i]!.text = out[i]!
      }
      count += n
      hit = true
    }
    return hit
  }

  deck.slides.forEach((slide, si) => {
    if (budget <= 0) return
    if (opts.slideIndex != null && si !== opts.slideIndex) return
    for (const el of slide.elements) {
      if (budget <= 0) break
      if (opts.elementId != null && el.id !== opts.elementId) continue
      if ((el.type === 'text' || el.type === 'shape') && (el as TextElement).text) {
        if (replaceInParagraphs((el as TextElement).text!.paragraphs)) {
          el.dirty = true
          changed.add(si)
        }
      } else if (el.type === 'table') {
        const table = el as TableElement
        for (let ri = 0; ri < table.rows.length; ri++) {
          const row = table.rows[ri]!
          for (let ci = 0; ci < row.length; ci++) {
            const cell = row[ci]!
            if (cell.merged || !cell.text?.paragraphs.length) continue
            if (replaceInParagraphs(cell.text.paragraphs)) {
              editTableCellText(slide, el.id, ri, ci, cell.text.paragraphs)
              changed.add(si)
            }
            if (budget <= 0) break
          }
          if (budget <= 0) break
        }
      } else if (el.type === 'group') {
        for (const child of (el as GroupElement).children) {
          if (budget <= 0) break
          if ((child.type === 'text' || child.type === 'shape') && (child as TextElement).text) {
            if (replaceInParagraphs((child as TextElement).text!.paragraphs)) {
              patchGroupChildText(slide, el.id, child as TextElement)
              changed.add(si)
            }
          }
        }
      }
    }
  })
  return { count, changedSlides: [...changed].sort((a, b) => a - b) }
}

// ── Paragraph formatting (bullet/line spacing/paragraph spacing/alignment) ──

export interface ParagraphFormatPatch {
  /** 'char' round bullet / 'number' numbering / 'blip' picture / 'none' explicitly none */
  bullet?: 'char' | 'number' | 'blip' | 'none'
  /** buAutoNum scheme (ST_TextAutonumberScheme) with bullet: 'number'; alone it re-schemes numbered paragraphs */
  numType?: string
  /** First number of the sequence; alone it only touches numbered paragraphs */
  startAt?: number
  /** Picture bullet already landed in the package (media path + slide rId), with bullet: 'blip' */
  bulletBlip?: { mediaRef: string; blipEmbedId: string }
  /** Custom bullet character (with bullet: 'char'; defaults to '•') */
  bulletChar?: string
  /** <a:buFont> for the character (PowerPoint's gallery pairs Wingdings/Courier codes with their font) */
  bulletFont?: string
  /** Bullet hanging indent (EMU); alone it adjusts existing bullets' indent */
  bulletHangEmu?: number
  /** Bullet size (% of text size, 100 = same); alone it only touches bulleted paragraphs */
  bulletSizePct?: number
  /** Bullet color (#RRGGBB); alone it only touches bulleted paragraphs */
  bulletColor?: string
  /** Line spacing (%, 100 = single) */
  lineSpacingPct?: number
  /** Exact line spacing (pt); replaces a percentage */
  lineSpacingPt?: number
  /** Space before / after (pt) */
  spaceBeforePt?: number
  spaceAfterPt?: number
  /** a:pPr marL / indent (EMU; a negative indent hangs the first line) */
  marLEmu?: number
  indentEmu?: number
  align?: Paragraph['align']
  /** Paragraph base direction (a:pPr rtl); false writes an explicit rtl="0" */
  rtl?: boolean
  /** Indent level delta (multi-level list Tab/⇧Tab; clamp 0..8) */
  indentDelta?: 1 | -1
}

/** Hanging indent PowerPoint writes when bulleting a plain text box (0.3125in) */
const BULLET_HANG_EMU = 285750

/**
 * Apply a paragraph-format patch to model paragraphs in place. Exported for
 * callers that rebuild a text body themselves (table cell edits) and need the
 * same bullet/spacing/direction semantics as setElementParagraphFormat without
 * its element-wide scope.
 */
export function applyParagraphFormat(
  paragraphs: Paragraph[],
  patch: ParagraphFormatPatch,
): PPrDirty {
  const dirty: PPrDirty = {}
  for (const p of paragraphs) {
    // Missing pPrExplicit = newly created element (all-explicit semantics); change values only, don't build the flag table
    const mark = (k: keyof NonNullable<Paragraph['pPrExplicit']>) => {
      if (p.pPrExplicit) p.pPrExplicit[k] = true
    }
    if (patch.bullet) {
      if (patch.bullet === 'none') {
        p.bullet = { type: 'none' }
        // Removing the bullet also retracts the hanging indent
        p.marL = 0
        p.indent = 0
        mark('marL')
        mark('indent')
        dirty.indents = true
      } else {
        // Keep the existing bullet's color/size when only the kind or glyph changes; the
        // font follows the glyph (a Wingdings code picked from the gallery brings its font,
        // a plain character drops a stale symbol font)
        const prev = p.bullet && p.bullet.type !== 'none' ? p.bullet : undefined
        const kept = {
          ...(prev?.color ? { color: prev.color } : {}),
          ...(prev?.colorNodeXml ? { colorNodeXml: prev.colorNodeXml } : {}),
          ...(prev?.sizePct != null ? { sizePct: prev.sizePct } : {}),
          ...(prev?.sizePt != null ? { sizePt: prev.sizePt } : {}),
        }
        const font = patch.bulletChar ? patch.bulletFont : (patch.bulletFont ?? prev?.font)
        if (patch.bullet === 'number') {
          const prevNum = prev?.type === 'number' ? prev : undefined
          const startAt = patch.startAt ?? prevNum?.startAt
          p.bullet = {
            type: 'number',
            numType: patch.numType ?? prevNum?.numType ?? 'arabicPeriod',
            ...(startAt != null ? { startAt } : {}),
            ...kept,
          }
        } else if (patch.bullet === 'blip' && patch.bulletBlip) {
          p.bullet = { type: 'blip', ...patch.bulletBlip, ...kept }
        } else {
          p.bullet = {
            type: 'char',
            char: patch.bulletChar ?? '•',
            ...kept,
            ...(font ? { font } : {}),
          }
        }
        // Add the default hanging indent when absent (stepped by level);
        // an explicit bulletHangEmu always re-applies
        const hang = patch.bulletHangEmu ?? BULLET_HANG_EMU
        if (patch.bulletHangEmu != null || !(p.indent != null && p.indent < 0)) {
          p.marL = hang * ((p.level ?? 0) + 1)
          p.indent = -hang
          mark('marL')
          mark('indent')
          dirty.indents = true
        }
      }
      mark('bullet')
      dirty.bullet = true
    } else if (patch.bulletHangEmu != null) {
      // Standalone hang adjustment: only touches paragraphs that render a bullet
      const hasBullet = p.bullet && p.bullet.type !== 'none'
      if (hasBullet || (p.indent != null && p.indent < 0)) {
        p.marL = patch.bulletHangEmu * ((p.level ?? 0) + 1)
        p.indent = -patch.bulletHangEmu
        mark('marL')
        mark('indent')
        dirty.indents = true
      }
    }
    if (!patch.bullet && (patch.numType != null || patch.startAt != null)) {
      // Standalone scheme / start number: only touches numbered paragraphs
      if (p.bullet?.type === 'number') {
        if (patch.numType != null) p.bullet.numType = patch.numType
        if (patch.startAt != null) p.bullet.startAt = patch.startAt
        mark('bullet')
        dirty.bullet = true
      }
    }
    if (patch.bulletSizePct != null || patch.bulletColor) {
      // Standalone size/color adjustment: only touches paragraphs that render a bullet
      if (p.bullet && p.bullet.type !== 'none') {
        if (patch.bulletSizePct != null) {
          p.bullet.sizePct = patch.bulletSizePct
          delete p.bullet.sizePt
        }
        if (patch.bulletColor) {
          p.bullet.color = patch.bulletColor
          // a user color replaces the captured theme node, else generate re-emits the old schemeClr
          delete p.bullet.colorNodeXml
        }
        mark('bullet')
        dirty.bullet = true
      }
    }
    if (patch.lineSpacingPct != null) {
      p.lineHeight = patch.lineSpacingPct
      delete p.lineExact
      mark('lnSpc')
      dirty.lnSpc = true
    }
    if (patch.lineSpacingPt != null) {
      p.lineExact = patch.lineSpacingPt
      delete p.lineHeight
      mark('lnSpc')
      dirty.lnSpc = true
    }
    if (patch.marLEmu != null) {
      p.marL = patch.marLEmu
      mark('marL')
      dirty.indents = true
    }
    if (patch.indentEmu != null) {
      p.indent = patch.indentEmu
      mark('indent')
      dirty.indents = true
    }
    if (patch.spaceBeforePt != null) {
      p.spaceBefore = patch.spaceBeforePt
      delete p.spaceBeforePct
      mark('spcBef')
      dirty.spcBef = true
    }
    if (patch.spaceAfterPt != null) {
      p.spaceAfter = patch.spaceAfterPt
      delete p.spaceAfterPct
      mark('spcAft')
      dirty.spcAft = true
    }
    if (patch.align) {
      p.align = patch.align
      mark('align')
      dirty.align = true
    }
    if (patch.rtl != null) {
      p.rtl = patch.rtl
      dirty.rtl = true
    }
    if (patch.indentDelta) {
      const lvl = Math.max(0, Math.min(8, (p.level ?? 0) + patch.indentDelta))
      if (lvl !== (p.level ?? 0)) {
        p.level = lvl || undefined
        dirty.level = true
        // Own-bullet hanging indent steps with the level; inherited indents are left to the materialize reparse
        if (p.pPrExplicit?.marL && p.indent != null && p.indent < 0) {
          p.marL = -p.indent * (lvl + 1)
          dirty.indents = true
        }
      }
    }
  }
  return dirty
}

/** Merge PPrDirty (multiple operations accumulate on the element). */
function mergePPrDirty(el: SlideElement, d: PPrDirty): void {
  if (!Object.keys(d).length) return
  // paraIndices: only stays restricted while every accumulated op was restricted
  const indices =
    el.dirtyPPr == null
      ? d.paraIndices
      : el.dirtyPPr.paraIndices && d.paraIndices
        ? [...new Set([...el.dirtyPPr.paraIndices, ...d.paraIndices])]
        : undefined
  el.dirtyPPr = { ...el.dirtyPPr, ...d }
  if (indices) el.dirtyPPr.paraIndices = indices
  else delete el.dirtyPPr.paraIndices
}

/**
 * Change paragraph formatting directly on a selected element (bullet/line
 * spacing/paragraph spacing/alignment), applied to all of its paragraphs
 * (text/shape/table; same as clicking bullets with a shape selected in PowerPoint).
 * paraIndices restricts the patch to those paragraphs (editing-mode selection).
 */
export function setElementParagraphFormat(
  slide: Slide,
  elementId: string,
  patch: ParagraphFormatPatch,
  paraIndices?: number[],
  /** a table: only these cells (default every cell) */
  cells?: ReadonlyArray<{ row: number; col: number }>,
): boolean {
  const el = slide.elements.find((e) => e.id === elementId)
  if (!el) return false
  if (el.type === 'text' || el.type === 'shape') {
    const t = el as TextElement
    if (!t.text?.paragraphs.length) return false
    const target = paraIndices
      ? paraIndices.map((i) => t.text!.paragraphs[i]).filter((p): p is Paragraph => !!p)
      : t.text.paragraphs
    if (!target.length) return false
    const dirty = applyParagraphFormat(target, patch)
    if (paraIndices && Object.keys(dirty).length) dirty.paraIndices = paraIndices
    mergePPrDirty(el, dirty)
    return !!el.dirtyPPr
  }
  if (el.type === 'table') {
    const table = el as TableElement
    let changed = false
    for (let r = 0; r < table.rows.length; r++) {
      const row = table.rows[r]!
      for (let c = 0; c < row.length; c++) {
        const cell = row[c]!
        if (cell.merged || !cell.text?.paragraphs.length) continue
        if (cells && !cells.some((x) => x.row === r && x.col === c)) continue
        applyParagraphFormat(cell.text.paragraphs, patch)
        if (editTableCellText(slide, elementId, r, c, cell.text.paragraphs)) changed = true
      }
    }
    return changed
  }
  return false
}

/** Paragraph formatting for a group member at any depth (same semantics as setGroupChildFont; the pPr patch is baked straight into the group bytes). */
export function setGroupChildParagraphFormat(
  slide: Slide,
  groupId: string,
  childId: string,
  patch: ParagraphFormatPatch,
  paraIndices?: number[],
): boolean {
  const found = findGroupMember(slide, groupId, childId)
  const child = found?.chain.at(-1)
  if (!child || (child.type !== 'text' && child.type !== 'shape')) return false
  const t = child as TextElement
  if (!t.text?.paragraphs.length) return false
  const target = paraIndices
    ? paraIndices.map((i) => t.text!.paragraphs[i]).filter((p): p is Paragraph => !!p)
    : t.text.paragraphs
  if (!target.length) return false
  const dirty = applyParagraphFormat(target, patch)
  if (!Object.keys(dirty).length) return false
  if (paraIndices) dirty.paraIndices = paraIndices
  if (
    !patchGroupMemberXml(
      found!.grp,
      found!.chain,
      (xml) => patchElementPPr(t, xml, dirty) ?? rebuildTxBody(t, xml),
    )
  ) {
    return false
  }
  slide.structureDirty = true
  return true
}

// ── Table row/column structure editing ──────────────────────────────────

export type { TableStructureOp } from './table-structure'

/** Adjust one dimension of the graphicFrame <p:xfrm><a:ext> (cx/cy delta, EMU). */
function bumpFrameExt(xml: string, attr: 'cx' | 'cy', delta: number): string {
  const m = /<p:xfrm[^>]*>[\s\S]*?<a:ext\s[^>]*\/>/.exec(xml)
  if (!m) return xml
  const patched = m[0].replace(
    new RegExp(`\\b${attr}="(-?\\d+)"`),
    (_a, v: string) => `${attr}="${Math.max(1, Number(v) + delta)}"`,
  )
  return xml.slice(0, m.index) + patched + xml.slice(m.index + m[0].length)
}

/**
 * Table row/column insert/delete (XML surgery + materialize/reparse):
 * - Inserted rows/columns clone the reference row/column's formatting with text
 *   cleared; the table frame grows/shrinks with the total row height/column width.
 * - Merged cells follow PowerPoint (see table-structure.ts).
 * - Deleting is refused when only 1 row/column remains.
 * After reparse element ids change; the new table id is found back by element position.
 */
export function editTableStructure(
  opened: OpenedPptx,
  slideIndex: number,
  elementId: string,
  op: TableStructureOp,
): { slide: Slide; elementId: string } | null {
  const slide = opened.deck.slides[slideIndex]
  if (!slide) return null
  const elIndex = slide.elements.findIndex((e) => e.id === elementId)
  const el = slide.elements[elIndex]
  if (!el || el.type !== 'table') return null

  // Bake the element's unsaved patches into the slice first; the surgery works on the latest bytes
  const edited = tableStructureXml(patchedElementXml(el), op)
  if (!edited) return null
  const byRow = op.kind === 'insert-row' || op.kind === 'delete-row'
  const xml = bumpFrameExt(edited.xml, byRow ? 'cy' : 'cx', edited.delta)
  return reparseTable(opened, slideIndex, elIndex, xml)
}

// ── Table merge/split cells ─────────────────────────────────────────────

export type TableMergeOp =
  | { kind: 'merge-right'; row: number; col: number }
  | { kind: 'merge-down'; row: number; col: number }
  /** the rectangle from (row, col) to (row2, col2), both inclusive */
  | { kind: 'merge-range'; row: number; col: number; row2: number; col2: number }
  /** no cols/rows: a merged cell goes back to its grid cells; with them, each cell given is divided into cols × rows */
  | {
      kind: 'split'
      row: number
      col: number
      cols?: number
      rows?: number
      cells?: Array<{ row: number; col: number }>
    }

const tcAttr = (tcOpen: string, name: string): number => {
  const m = new RegExp(`\\b${name}="(\\d+)"`).exec(tcOpen)
  return m ? Number(m[1]) : 0
}

/** Change an <a:tc> open-tag attribute: val=null removes it, otherwise sets it. Returns the whole tc XML. */
function setTcAttrXml(tcXml: string, name: string, val: number | null): string {
  return tcXml.replace(/<a:tc(\s[^>]*)?>/, (open) => {
    const cleaned = open.replace(new RegExp(`\\s${name}="[^"]*"`), '')
    if (val == null) return cleaned
    return cleaned.replace(/^<a:tc/, `<a:tc ${name}="${val}"`)
  })
}

/** Extract non-empty paragraphs from a tc (merging folds the absorbed cell's content into the anchor cell). */
function tcParagraphsXml(tcXml: string): string {
  const body = /<a:txBody(?:\s[^>]*)?>([\s\S]*?)<\/a:txBody>/.exec(tcXml)?.[1] ?? ''
  const paras = body.match(/<a:p>[\s\S]*?<\/a:p>|<a:p\/>/g) ?? []
  return paras.filter((p) => /<a:t>(?=[^<]*\S)[^<]*<\/a:t>/.test(p)).join('')
}

/**
 * Merge/split cells (XML surgery + materialize/reparse). v1 constraints:
 * merge-right requires anchor rowSpan=1 and a plain right neighbor; merge-down
 * requires anchor gridSpan=1 and a plain neighbor below (an already-merged anchor
 * can keep extending). The absorbed cell's text folds into the anchor.
 */
export function mergeTableCells(
  opened: OpenedPptx,
  slideIndex: number,
  elementId: string,
  op: TableMergeOp,
): { slide: Slide; elementId: string } | null {
  const slide = opened.deck.slides[slideIndex]
  if (!slide) return null
  const elIndex = slide.elements.findIndex((e) => e.id === elementId)
  const el = slide.elements[elIndex]
  if (!el || el.type !== 'table') return null

  let xml = patchedElementXml(el)
  if (op.kind === 'merge-range') {
    const merged = mergeTableRangeXml(xml, op)
    if (!merged) return null
    return reparseTable(opened, slideIndex, elIndex, merged)
  }
  if (op.kind === 'split' && (op.cols !== undefined || op.rows !== undefined)) {
    const split = splitTableCellsXml(
      xml,
      op.cells ?? [{ row: op.row, col: op.col }],
      op.cols ?? 1,
      op.rows ?? 1,
    )
    return split ? reparseTable(opened, slideIndex, elIndex, split) : null
  }
  const tr = nthTagSpan(xml, 'a:tr', op.row)
  if (!tr) return null
  let trXml = xml.slice(tr.start, tr.end)
  const anchorSpan = nthTagSpan(trXml, 'a:tc', op.col)
  if (!anchorSpan) return null
  let anchorXml = trXml.slice(anchorSpan.start, anchorSpan.end)
  const anchorOpen = /<a:tc(\s[^>]*)?>/.exec(anchorXml)![0]
  if (/\b[hv]Merge="/.test(anchorOpen)) return null
  const g = tcAttr(anchorOpen, 'gridSpan') || 1
  const v = tcAttr(anchorOpen, 'rowSpan') || 1

  const isPlainTc = (tcXml: string) =>
    !/\b(?:gridSpan|rowSpan|hMerge|vMerge)="/.test(/<a:tc(\s[^>]*)?>/.exec(tcXml)![0])
  /** Clear text + set the merge continuation flag. */
  const toCovered = (tcXml: string, mark: 'hMerge' | 'vMerge') =>
    setTcAttrXml(clearTcText(tcXml), mark, 1)
  const appendToAnchor = (parasXml: string) => {
    if (parasXml) anchorXml = anchorXml.replace(/<\/a:txBody>/, `${parasXml}</a:txBody>`)
  }

  if (op.kind === 'merge-right') {
    if (v !== 1) return null
    const target = nthTagSpan(trXml, 'a:tc', op.col + g)
    if (!target) return null
    const targetXml = trXml.slice(target.start, target.end)
    if (!isPlainTc(targetXml)) return null
    appendToAnchor(tcParagraphsXml(targetXml))
    anchorXml = setTcAttrXml(anchorXml, 'gridSpan', g + 1)
    trXml =
      trXml.slice(0, anchorSpan.start) +
      anchorXml +
      trXml.slice(anchorSpan.end, target.start) +
      toCovered(targetXml, 'hMerge') +
      trXml.slice(target.end)
    xml = xml.slice(0, tr.start) + trXml + xml.slice(tr.end)
  } else if (op.kind === 'merge-down') {
    if (g !== 1) return null
    const tr2 = nthTagSpan(xml, 'a:tr', op.row + v)
    if (!tr2) return null
    let tr2Xml = xml.slice(tr2.start, tr2.end)
    const target = nthTagSpan(tr2Xml, 'a:tc', op.col)
    if (!target) return null
    const targetXml = tr2Xml.slice(target.start, target.end)
    if (!isPlainTc(targetXml)) return null
    appendToAnchor(tcParagraphsXml(targetXml))
    anchorXml = setTcAttrXml(anchorXml, 'rowSpan', v + 1)
    trXml = trXml.slice(0, anchorSpan.start) + anchorXml + trXml.slice(anchorSpan.end)
    tr2Xml =
      tr2Xml.slice(0, target.start) + toCovered(targetXml, 'vMerge') + tr2Xml.slice(target.end)
    // The later row goes first so the earlier offsets stay valid
    xml = xml.slice(0, tr2.start) + tr2Xml + xml.slice(tr2.end)
    xml = xml.slice(0, tr.start) + trXml + xml.slice(tr.end)
  } else {
    if (g <= 1 && v <= 1) return null
    // Process rows back-to-front so offsets stay valid
    for (let r = op.row + v - 1; r >= op.row; r--) {
      const rowSpanRef = nthTagSpan(xml, 'a:tr', r)
      if (!rowSpanRef) return null
      let rowXml = xml.slice(rowSpanRef.start, rowSpanRef.end)
      for (let c = op.col + g - 1; c >= op.col; c--) {
        const span = nthTagSpan(rowXml, 'a:tc', c)
        if (!span) return null
        let tcXml = rowXml.slice(span.start, span.end)
        if (r === op.row && c === op.col) {
          tcXml = setTcAttrXml(setTcAttrXml(tcXml, 'gridSpan', null), 'rowSpan', null)
        } else {
          for (const name of ['hMerge', 'vMerge', 'gridSpan', 'rowSpan']) {
            tcXml = setTcAttrXml(tcXml, name, null)
          }
        }
        rowXml = rowXml.slice(0, span.start) + tcXml + rowXml.slice(span.end)
      }
      xml = xml.slice(0, rowSpanRef.start) + rowXml + xml.slice(rowSpanRef.end)
    }
  }

  return reparseTable(opened, slideIndex, elIndex, xml)
}

function reparseTable(
  opened: OpenedPptx,
  slideIndex: number,
  elIndex: number,
  xml: string,
): { slide: Slide; elementId: string } | null {
  const slide = opened.deck.slides[slideIndex]!
  const el = slide.elements[elIndex]!
  el.dirty = el.dirtyTransform = el.dirtyFill = el.dirtyStroke = false
  el.dirtyPPr = undefined
  el.anchor.originalXml = xml
  slide.structureDirty = true
  const fresh = materializeSlide(opened, slideIndex)
  if (!fresh) return null
  const newEl = fresh.elements[elIndex]
  if (!newEl) return null
  return { slide: fresh, elementId: newEl.id }
}

/**
 * Merge a rectangle of cells into its top-left one, the way PowerPoint writes it:
 * the anchor carries gridSpan and rowSpan, the rest of its row hMerge (and the
 * rowSpan), the rest of its column vMerge (and the gridSpan), everything else both.
 * A merge already inside the rectangle is absorbed; one that crosses its edge refuses.
 */
function mergeTableRangeXml(
  xml: string,
  op: { row: number; col: number; row2: number; col2: number },
): string | null {
  const r1 = Math.min(op.row, op.row2)
  const r2 = Math.max(op.row, op.row2)
  const c1 = Math.min(op.col, op.col2)
  const c2 = Math.max(op.col, op.col2)
  if (r1 === r2 && c1 === c2) return null
  const rows: string[][] = []
  const rowSpans: Array<{
    start: number
    end: number
    tcs: Array<{ start: number; end: number }>
  }> = []
  for (let r = 0; ; r++) {
    const tr = nthTagSpan(xml, 'a:tr', r)
    if (!tr) break
    const trXml = xml.slice(tr.start, tr.end)
    const tcs: Array<{ start: number; end: number }> = []
    for (let c = 0; ; c++) {
      const tc = nthTagSpan(trXml, 'a:tc', c)
      if (!tc) break
      tcs.push(tc)
    }
    rowSpans.push({ ...tr, tcs })
    rows.push(tcs.map((tc) => trXml.slice(tc.start, tc.end)))
  }
  if (r1 < 0 || c1 < 0 || r2 >= rows.length || rows.some((row) => c2 >= row.length)) return null
  const open = (tcXml: string) => /<a:tc(\s[^>]*)?>/.exec(tcXml)![0]
  // every merge touching the rectangle must lie inside it
  for (let r = 0; r < rows.length; r++) {
    for (let c = 0; c < rows[r]!.length; c++) {
      const o = open(rows[r]![c]!)
      if (/\b[hv]Merge="/.test(o)) continue
      const g = tcAttr(o, 'gridSpan') || 1
      const v = tcAttr(o, 'rowSpan') || 1
      if (g === 1 && v === 1) continue
      const overlaps = r <= r2 && r + v - 1 >= r1 && c <= c2 && c + g - 1 >= c1
      const inside = r >= r1 && r + v - 1 <= r2 && c >= c1 && c + g - 1 <= c2
      if (overlaps && !inside) return null
    }
  }
  let folded = ''
  for (let r = r1; r <= r2; r++) {
    for (let c = c1; c <= c2; c++) {
      if (r === r1 && c === c1) continue
      folded += tcParagraphsXml(rows[r]![c]!)
      let tcXml = clearTcText(rows[r]![c]!)
      for (const name of ['gridSpan', 'rowSpan', 'hMerge', 'vMerge']) {
        tcXml = setTcAttrXml(tcXml, name, null)
      }
      if (r > r1) tcXml = setTcAttrXml(tcXml, 'vMerge', 1)
      if (c > c1) tcXml = setTcAttrXml(tcXml, 'hMerge', 1)
      if (r === r1 && r2 > r1) tcXml = setTcAttrXml(tcXml, 'rowSpan', r2 - r1 + 1)
      if (c === c1 && c2 > c1) tcXml = setTcAttrXml(tcXml, 'gridSpan', c2 - c1 + 1)
      rows[r]![c] = tcXml
    }
  }
  let anchor = rows[r1]![c1]!
  anchor = setTcAttrXml(anchor, 'rowSpan', r2 > r1 ? r2 - r1 + 1 : null)
  anchor = setTcAttrXml(anchor, 'gridSpan', c2 > c1 ? c2 - c1 + 1 : null)
  if (folded) anchor = anchor.replace(/<\/a:txBody>/, `${folded}</a:txBody>`)
  rows[r1]![c1] = anchor
  // back to front so the earlier offsets stay valid
  for (let r = r2; r >= r1; r--) {
    const tr = rowSpans[r]!
    let trXml = xml.slice(tr.start, tr.end)
    for (let c = c2; c >= c1; c--) {
      const tc = tr.tcs[c]!
      trXml = trXml.slice(0, tc.start) + rows[r]![c]! + trXml.slice(tc.end)
    }
    xml = xml.slice(0, tr.start) + trXml + xml.slice(tr.end)
  }
  return xml
}

/**
 * Set a column's width (EMU): gridCol w + frame ext.cx synced, model updated in
 * place (no reparse, element ids stable — good for drag resizing).
 */
export function setTableColWidth(
  slide: Slide,
  elementId: string,
  col: number,
  wEmu: number,
): boolean {
  const el = slide.elements.find((e) => e.id === elementId)
  if (!el || el.type !== 'table') return false
  const table = el as TableElement
  if (col < 0 || col >= table.colWidths.length) return false
  // a non-finite EMU (NaN, 1e308 overflow) would serialize verbatim into w=
  if (!Number.isFinite(wEmu)) return false

  let xml = patchedElementXml(el)
  const gc = gridColSpans(xml)[col]
  if (!gc) return false
  el.dirty = el.dirtyTransform = el.dirtyFill = el.dirtyStroke = false
  el.dirtyPPr = undefined
  const w = Math.max(1, Math.round(wEmu))
  const patched = gc.open.replace(/\bw="-?\d+"/, `w="${w}"`)
  xml = xml.slice(0, gc.start) + patched + xml.slice(gc.start + gc.open.length)

  const dxRtl = table.rtl ? w - table.colWidths[col]! : 0
  table.colWidths[col] = w
  const sum = table.colWidths.reduce((a, b) => a + b, 0)
  xml = xml.replace(
    /(<p:xfrm[^>]*>[\s\S]*?<a:ext\s[^>]*\bcx=")-?\d+(")/,
    (_a, pre: string, post: string) => `${pre}${sum}${post}`,
  )
  // rtl mirroring anchors the table's visual-right edge: growing a column extends the
  // frame leftward, so the origin shifts by the width delta (LTR keeps the origin and
  // extends rightward)
  if (dxRtl) {
    const newX = el.transform.offset.x - dxRtl
    xml = xml.replace(
      /(<p:xfrm[^>]*>[\s\S]*?<a:off\s[^>]*\bx=")-?\d+(")/,
      (_a, pre: string, post: string) => `${pre}${newX}${post}`,
    )
    el.transform.offset.x = newX
  }
  el.anchor.originalXml = xml
  el.transform.offset.cx = sum
  slide.structureDirty = true
  return true
}

/** Set a row's height (EMU): <a:tr h> + frame ext.cy synced (matching setTableColWidth semantics). */
export function setTableRowHeight(
  slide: Slide,
  elementId: string,
  row: number,
  hEmu: number,
): boolean {
  const el = slide.elements.find((e) => e.id === elementId)
  if (!el || el.type !== 'table') return false
  const table = el as TableElement
  if (row < 0 || row >= table.rowHeights.length) return false
  if (!Number.isFinite(hEmu)) return false

  let xml = patchedElementXml(el)
  const tr = nthTagSpan(xml, 'a:tr', row)
  if (!tr) return false
  el.dirty = el.dirtyTransform = el.dirtyFill = el.dirtyStroke = false
  el.dirtyPPr = undefined
  const h = Math.max(1, Math.round(hEmu))
  const trOpen = /<a:tr(\s[^>]*)?>/.exec(xml.slice(tr.start, tr.end))![0]
  const patchedOpen = /\bh="-?\d+"/.test(trOpen)
    ? trOpen.replace(/\bh="-?\d+"/, `h="${h}"`)
    : trOpen.replace(/^<a:tr/, `<a:tr h="${h}"`)
  xml = xml.slice(0, tr.start) + patchedOpen + xml.slice(tr.start + trOpen.length)

  table.rowHeights[row] = h
  const sum = table.rowHeights.reduce((a, b) => a + b, 0)
  xml = xml.replace(
    /(<p:xfrm[^>]*>[\s\S]*?<a:ext\s[^>]*\bcy=")-?\d+(")/,
    (_a, pre: string, post: string) => `${pre}${sum}${post}`,
  )
  el.anchor.originalXml = xml
  el.transform.offset.cy = sum
  slide.structureDirty = true
  return true
}

/** Scale values so they sum exactly to target (>=1 each; the last entry absorbs rounding drift). */
function scaleToSum(values: number[], target: number): number[] {
  const sum = values.reduce((a, b) => a + b, 0)
  if (sum <= 0) return values
  const out = values.map((v) => Math.max(1, Math.round((v * target) / sum)))
  const drift = target - out.reduce((a, b) => a + b, 0)
  out[out.length - 1] = Math.max(1, out[out.length - 1]! + drift)
  return out
}

/**
 * Resize a table by proportionally redistributing <a:gridCol w> and <a:tr h>
 * (PowerPoint's behavior). Without this, setting the frame's a:ext leaves the
 * internal grid at its old size, so other software renders the old dimensions
 *. The frame ext is synced to the redistributed sums.
 */
export function resizeTable(slide: Slide, elementId: string, cx: number, cy: number): boolean {
  const el = slide.elements.find((e) => e.id === elementId)
  if (!el || el.type !== 'table') return false
  const table = el as TableElement
  if (!table.colWidths.length || !table.rowHeights.length) return false
  const targetCx = Math.max(table.colWidths.length, Math.round(cx))
  const targetCy = Math.max(table.rowHeights.length, Math.round(cy))

  let xml = patchedElementXml(el)
  el.dirty = el.dirtyTransform = el.dirtyFill = el.dirtyStroke = false
  el.dirtyPPr = undefined

  const widths = scaleToSum(table.colWidths, targetCx)
  let ci = 0
  // Opening tags only — paired-form gridCols (extLst children) must scale too
  xml = xml.replace(/<a:gridCol\b[^>]*>/g, (m) =>
    ci < widths.length ? m.replace(/\bw="-?\d+"/, `w="${widths[ci++]}"`) : m,
  )

  const heights = scaleToSum(table.rowHeights, targetCy)
  let ri = 0
  xml = xml.replace(/<a:tr(\s[^>]*)?>/g, (m) => {
    if (ri >= heights.length) return m
    const h = heights[ri++]!
    return /\bh="-?\d+"/.test(m)
      ? m.replace(/\bh="-?\d+"/, `h="${h}"`)
      : m.replace(/^<a:tr/, `<a:tr h="${h}"`)
  })

  const sumW = widths.reduce((a, b) => a + b, 0)
  const sumH = heights.reduce((a, b) => a + b, 0)
  xml = xml.replace(
    /(<p:xfrm[^>]*>[\s\S]*?<a:ext\s[^>]*\bcx=")-?\d+(")/,
    (_a, pre: string, post: string) => `${pre}${sumW}${post}`,
  )
  xml = xml.replace(
    /(<p:xfrm[^>]*>[\s\S]*?<a:ext\s[^>]*\bcy=")-?\d+(")/,
    (_a, pre: string, post: string) => `${pre}${sumH}${post}`,
  )

  table.colWidths = widths
  table.rowHeights = heights
  el.anchor.originalXml = xml
  el.transform.offset.cx = sumW
  el.transform.offset.cy = sumH
  slide.structureDirty = true
  return true
}

/** Cell text vertical alignment (tcPr anchor: t/ctr/b). Byte surgery + model sync. */
export function setTableCellAnchor(
  slide: Slide,
  elementId: string,
  row: number,
  col: number,
  anchor: 'top' | 'middle' | 'bottom',
  /** true = the text block centred in the cell too (anchorCtr="1"), false takes that away; undefined leaves it */
  centered?: boolean,
): boolean {
  const el = slide.elements.find((e) => e.id === elementId)
  if (!el || el.type !== 'table') return false
  const table = el as TableElement
  const cell = table.rows[row]?.[col]
  if (!cell || cell.merged) return false

  let xml = patchedElementXml(el)
  const tr = nthTagSpan(xml, 'a:tr', row)
  if (!tr) return false
  let trXml = xml.slice(tr.start, tr.end)
  const tc = nthTagSpan(trXml, 'a:tc', col)
  if (!tc) return false
  let tcXml = trXml.slice(tc.start, tc.end)
  const val = anchor === 'middle' ? 'ctr' : anchor === 'bottom' ? 'b' : 't'
  const tcPr = /<a:tcPr(\s[^>]*)?\/?>/.exec(tcXml)
  if (tcPr) {
    let tag = tcPr[0].replace(/\s+anchor="[^"]*"/, '')
    if (centered !== undefined) tag = tag.replace(/\s+anchorCtr="[^"]*"/, '')
    tag = tag.replace(/^<a:tcPr/, `<a:tcPr anchor="${val}"${centered ? ' anchorCtr="1"' : ''}`)
    tcXml = tcXml.slice(0, tcPr.index) + tag + tcXml.slice(tcPr.index + tcPr[0].length)
  } else {
    tcXml = tcXml.replace(
      /<\/a:tc>$/,
      `<a:tcPr anchor="${val}"${centered ? ' anchorCtr="1"' : ''}/></a:tc>`,
    )
  }
  trXml = trXml.slice(0, tc.start) + tcXml + trXml.slice(tc.end)
  xml = xml.slice(0, tr.start) + trXml + xml.slice(tr.end)

  el.dirty = el.dirtyTransform = el.dirtyFill = el.dirtyStroke = false
  el.dirtyPPr = undefined
  el.anchor.originalXml = xml
  if (cell.text) {
    cell.text.anchor = anchor
    if (centered) cell.text.anchorCtr = true
    else if (centered === false) delete cell.text.anchorCtr
  }
  slide.structureDirty = true
  return true
}

/** PowerPoint's own cell margins: what a tcPr with no marL/marR/marT/marB means */
export const DEFAULT_CELL_MARGINS_EMU = { l: 91440, r: 91440, t: 45720, b: 45720 }

/**
 * Cell margins (tcPr marL / marR / marT / marB, EMU) on each cell given. A side left out
 * keeps what each cell has; null takes the four attributes away, which is PowerPoint's
 * Normal. Byte surgery + model sync.
 */
export function setTableCellMargins(
  slide: Slide,
  elementId: string,
  cells: ReadonlyArray<{ row: number; col: number }>,
  margins: Partial<Record<'l' | 'r' | 't' | 'b', number>> | null,
): boolean {
  const el = slide.elements.find((e) => e.id === elementId)
  if (!el || el.type !== 'table' || !cells.length) return false
  const table = el as TableElement
  if (cells.some((c) => !table.rows[c.row]?.[c.col])) return false
  const emu = (v: number) => Math.max(0, Math.round(v))

  let xml = patchedElementXml(el)
  const written: Array<typeof DEFAULT_CELL_MARGINS_EMU> = []
  for (const { row, col } of cells) {
    const tr = nthTagSpan(xml, 'a:tr', row)
    if (!tr) return false
    let trXml = xml.slice(tr.start, tr.end)
    const tc = nthTagSpan(trXml, 'a:tc', col)
    if (!tc) return false
    let tcXml = trXml.slice(tc.start, tc.end)
    const own = table.rows[row]![col]!.text?.insets ?? DEFAULT_CELL_MARGINS_EMU
    const m = margins
      ? {
          l: emu(margins.l ?? own.l),
          r: emu(margins.r ?? own.r),
          t: emu(margins.t ?? own.t),
          b: emu(margins.b ?? own.b),
        }
      : DEFAULT_CELL_MARGINS_EMU
    written.push(m)
    const attrs = margins ? ` marL="${m.l}" marR="${m.r}" marT="${m.t}" marB="${m.b}"` : ''
    const tcPr = /<a:tcPr(\s[^>]*)?\/?>/.exec(tcXml)
    if (tcPr) {
      const tag = tcPr[0]
        .replace(/\s+mar[LRTB]="[^"]*"/g, '')
        .replace(/^<a:tcPr/, `<a:tcPr${attrs}`)
      tcXml = tcXml.slice(0, tcPr.index) + tag + tcXml.slice(tcPr.index + tcPr[0].length)
    } else if (attrs) {
      tcXml = tcXml.replace(/<\/a:tc>$/, `<a:tcPr${attrs}/></a:tc>`)
    }
    trXml = trXml.slice(0, tc.start) + tcXml + trXml.slice(tc.end)
    xml = xml.slice(0, tr.start) + trXml + xml.slice(tr.end)
  }

  el.dirty = el.dirtyTransform = el.dirtyFill = el.dirtyStroke = false
  el.dirtyPPr = undefined
  el.anchor.originalXml = xml
  cells.forEach(({ row, col }, i) => {
    const text = table.rows[row]![col]!.text
    if (text) text.insets = { ...written[i]! }
  })
  slide.structureDirty = true
  return true
}

export type TableCellVert = 'horz' | 'vert' | 'vert270' | 'wordArtVert' | 'eaVert'

/** Cell text direction (tcPr vert) on each cell given; 'horz' takes the attribute away. Byte surgery + model sync. */
export function setTableCellVert(
  slide: Slide,
  elementId: string,
  cells: ReadonlyArray<{ row: number; col: number }>,
  vert: TableCellVert,
): boolean {
  const el = slide.elements.find((e) => e.id === elementId)
  if (!el || el.type !== 'table' || !cells.length) return false
  const table = el as TableElement
  if (cells.some((c) => !table.rows[c.row]?.[c.col])) return false
  const attr = vert === 'horz' ? '' : ` vert="${vert}"`

  let xml = patchedElementXml(el)
  for (const { row, col } of cells) {
    const tr = nthTagSpan(xml, 'a:tr', row)
    if (!tr) return false
    let trXml = xml.slice(tr.start, tr.end)
    const tc = nthTagSpan(trXml, 'a:tc', col)
    if (!tc) return false
    let tcXml = trXml.slice(tc.start, tc.end)
    const tcPr = /<a:tcPr(\s[^>]*)?\/?>/.exec(tcXml)
    if (tcPr) {
      const tag = tcPr[0].replace(/\s+vert="[^"]*"/, '').replace(/^<a:tcPr/, `<a:tcPr${attr}`)
      tcXml = tcXml.slice(0, tcPr.index) + tag + tcXml.slice(tcPr.index + tcPr[0].length)
    } else if (attr) {
      tcXml = tcXml.replace(/<\/a:tc>$/, `<a:tcPr${attr}/></a:tc>`)
    }
    trXml = trXml.slice(0, tc.start) + tcXml + trXml.slice(tc.end)
    xml = xml.slice(0, tr.start) + trXml + xml.slice(tr.end)
  }

  el.dirty = el.dirtyTransform = el.dirtyFill = el.dirtyStroke = false
  el.dirtyPPr = undefined
  el.anchor.originalXml = xml
  for (const { row, col } of cells) {
    const text = table.rows[row]![col]!.text
    if (!text) continue
    if (vert === 'horz') delete text.vert
    else text.vert = vert
  }
  slide.structureDirty = true
  return true
}

// ── Element clipboard ───────────────────────────────────────────────────

export interface ElementClipboardItem {
  /** The element's current XML slice (incl. unsaved patches) */
  xml: string
  /** rId referenced by the xml → absolute part path (External relationships keep the target verbatim) */
  rels: Array<{ rid: string; type: string; target: string; external?: boolean }>
  /** Dependency part bytes (base64, keyed by absolute path), so the paste target can be a different deck */
  parts?: Readonly<Record<string, string>>
  /** ContentType per dependency: keyed by lower-case extension or by part path */
  contentTypes?: Readonly<Record<string, string>>
  /**
   * A copy of a group member: `xml` above is the member as it stands on the slide; this is
   * the member as written in its group, and the cNvPr id of the group it sits in.
   */
  member?: { xml: string; parent: string; slidePath: string }
}

// Quote-agnostic like the other relationship scanners: a slide written by a
// producer that prefers single quotes still names its rIds.
// dm / lo / qs / cs are the four parts a diagram frame names
const RID_ATTR_RE = /\br:(?:embed|link|id|dm|lo|qs|cs)\s*=\s*(["'])(rId\d+)\1/g

/** Copy: grab the element's current XML and the relationships it references (part paths that pictures/charts etc. point at). */
export function copyElementData(
  opened: OpenedPptx,
  slide: Slide,
  el: SlideElement,
): ElementClipboardItem {
  syncDiagramFrames(opened)
  return clipboardItemFor(opened, slide, patchedElementXml(el))
}

function clipboardItemFor(opened: OpenedPptx, slide: Slide, xml: string): ElementClipboardItem {
  const slideRels = opened.archive.readRels(slide.path)
  const rels: ElementClipboardItem['rels'] = []
  const parts: Record<string, string> = {}
  const contentTypes: Record<string, string> = {}
  const seen = new Set<string>()
  for (const m of xml.matchAll(RID_ATTR_RE)) {
    const rid = m[2]!
    if (seen.has(rid)) continue
    seen.add(rid)
    const rel = slideRels.get(rid)
    if (!rel) continue
    const external = rel.targetMode === 'External'
    const target = external ? rel.target : resolveTarget(slide.path, rel.target)
    // Slide-jump hyperlinks reference a whole slide; bundling it would drag in its
    // layout/master/theme graph, so keep those as path-only references
    if (!external && !rel.type.endsWith('/slide')) {
      collectPart(opened.archive, target, parts, contentTypes)
    }
    rels.push({
      rid,
      type: rel.type,
      target,
      ...(external ? { external: true } : {}),
    })
    // the cached drawing is related to the slide and named by the data part, not by the frame
    const drawingRid =
      rel.type === DGM_REL_TYPES.data && !external
        ? dgmDrawingRelId(opened.archive.readText(target) ?? '')
        : undefined
    const drawingRel = drawingRid && !seen.has(drawingRid) ? slideRels.get(drawingRid) : undefined
    if (drawingRid && drawingRel && drawingRel.targetMode !== 'External') {
      seen.add(drawingRid)
      const drawing = resolveTarget(slide.path, drawingRel.target)
      collectPart(opened.archive, drawing, parts, contentTypes)
      rels.push({ rid: drawingRid, type: drawingRel.type, target: drawing })
    }
  }
  return { xml, rels, ...(Object.keys(parts).length ? { parts, contentTypes } : {}) }
}

/** 'ppt/media/image1.png' → the relative Target '../media/image1.png' in the slide rels */
function relTargetFromSlide(absTarget: string): string {
  return absTarget.startsWith('ppt/') ? `../${absTarget.slice(4)}` : `/${absTarget}`
}

/**
 * Paste: land bundled dependency parts (byte-identical ones already in the
 * target are shared, so a same-deck paste copies no media), rels surgery
 * (reuse the rId when the target slide already has a relationship with the
 * same type+target), renumber cNvPr ids, offset the whole thing, append, and
 * reparse.
 */
export function pasteElements(
  opened: OpenedPptx,
  slideIndex: number,
  items: ElementClipboardItem[],
  shiftEmu: { dx: number; dy: number },
): { slide: Slide; elementIds: string[] } | null {
  const { archive, deck } = opened
  const slide = deck.slides[slideIndex]
  if (!slide || !items.length) return null

  const relsPath = relsPathFor(slide.path)
  let relsXml =
    archive.readText(relsPath) ??
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'
  let relsDirty = false
  let maxRid = maxRelationshipIdNumber(relsXml)
  // The target slide's existing relationships (type+resolved target → rId); ones created during the paste count too
  const byKey = new Map<string, string>()
  for (const rel of archive.readRels(slide.path).values()) {
    const abs = rel.targetMode === 'External' ? rel.target : resolveTarget(slide.path, rel.target)
    byKey.set(`${rel.type} ${abs}`, rel.id)
  }

  // Land dependency parts the target deck is missing (all items at once, so shared media imports once)
  const bundledParts: Record<string, string> = {}
  const bundledCT: Record<string, string> = {}
  for (const item of items) {
    Object.assign(bundledParts, item.parts ?? {})
    Object.assign(bundledCT, item.contentTypes ?? {})
  }
  const existing = new Set(archive.entries.keys())
  const pathMap = Object.keys(bundledParts).length
    ? importClipboardParts(archive, bundledParts, bundledCT)
    : null
  // A pasted diagram never shares a part with the diagram it was copied from: a part the
  // deck already had is copied, and the paste is related to the copy
  const diagramCopies = new Map<string, string>()
  const ownDiagramPart = (type: string, landed: string): string => {
    const kind = DGM_PART_KINDS.find((k) => DGM_REL_TYPES[k] === type)
    if (!kind || !existing.has(landed)) return landed
    const copy = diagramCopies.get(landed) ?? cloneDiagramPart(archive, landed, kind, 1) ?? landed
    diagramCopies.set(landed, copy)
    return copy
  }
  // A pasted chart (and its embedded workbook/style parts) never shares a part with
  // an existing chart or another pasted item: editChartElement mutates it in place.
  const claimedCharts = new Set<string>()
  const ownChartPart = (type: string, landed: string): string => {
    if (!isChartRelType(type)) return landed
    const target =
      existing.has(landed) || claimedCharts.has(landed)
        ? (cloneChartPart(archive, landed) ?? landed)
        : landed
    claimedCharts.add(target)
    return target
  }

  let nextId = nextCNvPrId(slide)
  const renumbered = new Map<string, number>()
  const ownIds: Array<Map<string, number>> = []
  const xmls = items.map((item) => {
    let xml = item.xml
    const own = new Map<string, number>()
    // one item's diagram parts are its own: a second item copied from the same frame gets others
    diagramCopies.clear()
    const dataParts: string[] = []
    const renamed = new Map<string, string>()
    for (const rel of item.rels) {
      const imported = rel.external ? rel.target : (pathMap?.get(rel.target) ?? rel.target)
      const landed = rel.external
        ? imported
        : ownChartPart(rel.type, ownDiagramPart(rel.type, imported))
      if (rel.type === DGM_REL_TYPES.data) dataParts.push(landed)
      const key = `${rel.type} ${landed}`
      let rid = byKey.get(key)
      if (!rid) {
        rid = `rId${++maxRid}`
        const target = rel.external ? rel.target : relTargetFromSlide(landed)
        const mode = rel.external ? ' TargetMode="External"' : ''
        // Replacement must be a function: a string replacement expands $&, $`,
        // $' and $$, and an external target is a user-supplied URL, so a $& in
        // it substituted the matched </Relationships> into the middle of the
        // Target attribute and left the part malformed. Several other
        // relationship writers here already pass a function.
        relsXml = relsXml.replace(
          '</Relationships>',
          () =>
            `<Relationship Id="${rid}" Type="${rel.type}" Target="${escapeXmlAttr(target)}"${mode}/></Relationships>`,
        )
        relsDirty = true
        byKey.set(key, rid)
      }
      if (rid !== rel.rid) renamed.set(rel.rid, rid)
    }
    // every id at once: one pass cannot turn a renamed id into another rel's old id
    if (renamed.size) {
      xml = xml.replace(
        /\br:(embed|link|id|dm|lo|qs|cs)="(rId\d+)"/g,
        (all, attr: string, old: string) =>
          renamed.has(old) ? `r:${attr}="${renamed.get(old)}"` : all,
      )
      // the data part names its drawing by the slide's relationship id
      for (const path of dataParts) {
        const data = archive.readText(path)
        const old = data ? dgmDrawingRelId(data) : undefined
        const next = old ? renamed.get(old) : undefined
        if (data && old && next) {
          archive.entries.set(
            path,
            Buffer.from(
              data.replace(
                /(<dsp:dataModelExt\b[^>]*\brelId=")[^"]+(")/,
                (_m, pre: string, post: string) => `${pre}${next}${post}`,
              ),
              'utf8',
            ),
          )
        }
      }
    }
    xml = xml.replace(
      /(<p:cNvPr\s[^>]*\bid=["'])(\d+)(["'])/g,
      (_a, pre: string, old: string, post: string) => {
        if (!own.has(old)) own.set(old, nextId)
        if (!renumbered.has(old)) renumbered.set(old, nextId)
        return `${pre}${nextId++}${post}`
      },
    )
    ownIds.push(own)
    // Pasted elements are new identities: mint fresh creationIds so durable ids
    // never collide with their source elements on the same slide
    xml = xml.replace(
      /(<a16:creationId[^>]*\bid=")\{?[0-9A-Fa-f-]{36}\}?(")/g,
      (_a, pre: string, post: string) =>
        `${pre}{${globalThis.crypto.randomUUID().toUpperCase()}}${post}`,
    )
    // Offset only the outermost xfrm's off (group child coordinate systems stay put)
    const shift = (tag: string) =>
      tag
        .replace(/\bx="(-?\d+)"/, (_m, v: string) => `x="${Number(v) + shiftEmu.dx}"`)
        .replace(/\by="(-?\d+)"/, (_m, v: string) => `y="${Number(v) + shiftEmu.dy}"`)
    xml = xml.replace(/<a:off\b[^>]*\/>/, shift)
    // a 3D model is placed by its Fallback picture
    if (xml.startsWith('<mc:AlternateContent') && xml.includes('<am3d:model3d')) {
      xml = xml.replace(
        /(<mc:Fallback\b[^>]*>[\s\S]*?)(<a:off\b[^>]*\/>)/,
        (_m, head: string, tag: string) => head + shift(tag),
      )
    }
    return xml
  })

  if (relsDirty) archive.entries.set(relsPath, Buffer.from(relsXml, 'utf8'))
  // a copied connector is glued to the copy of its shape; with the shape left behind it is not glued
  // an id copied twice: the copy in the connector's own item is the one it is glued to
  const reglued = xmls.map((xml, i) =>
    xml.replace(/<a:(?:st|end)Cxn\b[^>]*\/>/g, (tag) => {
      const old = /\bid=["'](\d+)["']/.exec(tag)?.[1] ?? ''
      const to = ownIds[i]!.get(old) ?? renumbered.get(old)
      return to == null ? '' : tag.replace(/\bid=["']\d+["']/, `id="${to}"`)
    }),
  )
  return appendRawElements(opened, slideIndex, reglued)
}

// ── Slide transitions ───────────────────────────────────────────────────

/** Set/clear the transition (writes bodySuffix, persisted with the whole-slide rebuild on save). */
export function setSlideTransition(
  slide: Slide,
  kind: SlideTransitionKind,
  variant?: SlideTransitionVariant,
): void {
  slide.bodySuffix = patchSlideTransitionXml(slide.bodySuffix, kind, variant)
  slide.structureDirty = true
}

/** Give `to` the transition of `from` as the file has it, a direction the model does not list included. */
export function copySlideTransition(from: Slide, to: Slide): void {
  const body = copySlideTransitionXml(from.bodySuffix, to.bodySuffix)
  if (body === to.bodySuffix) return
  to.bodySuffix = body
  to.structureDirty = true
}

export interface SlideTransitionOptions {
  /** null when the transition has none of PowerPoint's choices, or one the model does not list */
  variant: SlideTransitionVariant | null
  /** ms; null when the file leaves it to the effect's own default */
  durationMs: number | null
  advanceOnClick: boolean
}

export function getSlideTransitionOptions(slide: Slide): SlideTransitionOptions {
  return {
    variant: readSlideTransitionVariantXml(slide.bodySuffix),
    durationMs: readSlideTransitionDurationXml(slide.bodySuffix),
    advanceOnClick: readSlideAdvanceOnClickXml(slide.bodySuffix),
  }
}

/** Change the direction, duration or click advance of the slide's transition; absent keys stay as they are. */
export function setSlideTransitionOptions(
  slide: Slide,
  patch: { variant?: SlideTransitionVariant; durationMs?: number; advanceOnClick?: boolean },
): void {
  let body = slide.bodySuffix
  if (patch.variant) body = patchSlideTransitionVariantXml(body, patch.variant)
  if (patch.durationMs != null) body = patchSlideTransitionDurationXml(body, patch.durationMs)
  if (patch.advanceOnClick != null) body = patchSlideAdvanceOnClickXml(body, patch.advanceOnClick)
  if (body === slide.bodySuffix) return
  slide.bodySuffix = body
  slide.structureDirty = true
}

/** Read the current transition. */
export function getSlideTransition(slide: Slide): SlideTransitionKind {
  return readSlideTransitionXml(slide.bodySuffix)
}

/** Set/clear the auto-advance time (advTm, ms; saved by rehearsal timing, auto-advances in PowerPoint slideshows). */
export function setSlideAdvanceTime(slide: Slide, ms: number | null): void {
  slide.bodySuffix = patchSlideAdvanceTimeXml(slide.bodySuffix, ms)
  slide.structureDirty = true
}

/** Read the auto-advance time (ms; null when unset). */
export function getSlideAdvanceTime(slide: Slide): number | null {
  return readSlideAdvanceTimeXml(slide.bodySuffix)
}

// ── Hidden slides ───────────────────────────────────────────────────────

/** Hide/unhide a slide (<p:sld show="0">, skipped in PowerPoint slideshows). */
export function setSlideHidden(slide: Slide, hidden: boolean): void {
  slide.bodyPrefix = patchSlideHiddenXml(slide.bodyPrefix, hidden)
  slide.structureDirty = true
}

/** Read whether the slide is hidden. */
export function getSlideHidden(slide: Slide): boolean {
  return readSlideHiddenXml(slide.bodyPrefix)
}

/**
 * Fetch a slide's patch-rebuilt result directly (Phase 1: with no dirty elements
 * it should equal originalXml). Lets tests verify the scan's
 * prefix/elements/suffix concatenation is lossless.
 */
export function reassembleSlideXml(slide: Slide): string {
  const parts: string[] = [slide.bodyPrefix]
  for (const el of slide.elements) {
    parts.push(el.anchor.originalXml)
    if (el.anchor.gapAfter) parts.push(el.anchor.gapAfter)
  }
  parts.push(slide.bodySuffix)
  return parts.join('')
}

// ── Element group / ungroup ───────────────────────────────────────────────

/**
 * Group multiple elements into one p:grpSp.
 *
 * - Removes the selected elements from slide.elements, builds the p:grpSp XML and appends at the slide end
 * - Goes through the appendRawElements → materialize path (structureDirty=true, rebuilt on save)
 * - Accepts what canGroupElement does; tables, diagrams and groups are refused outright
 * - Requires at least 2 elements
 *
 * Returns: { slide: fresh Slide, groupId: new group element id } or null (failure)
 */
export function groupElements(
  opened: OpenedPptx,
  slideIndex: number,
  sourceIds: string[],
): { slide: Slide; groupId: string } | null {
  const slide = opened.deck.slides[slideIndex]
  if (!slide || sourceIds.length < 2) return null

  // Refs resolve like every other op (parse-time id, durable e_<guid8>,
  // e_<cNvPr id>), deduplicated in case two forms name the same element.
  const targets = [
    ...new Set(
      sourceIds
        .map((id) => slide.elements.find((e) => matchesElementRef(e, id)))
        .filter(Boolean) as SlideElement[],
    ),
  ]
  if (targets.length < 2) return null
  if (targets.some((e) => !canGroupElement(e))) return null

  // Compute the bounding box
  const bbox = calcBoundingBox(targets.map((e) => ({ ...e, transform: framed(e) })))

  // Child XML: keep original bytes (patchedElementXml equals originalXml when clean)
  const childrenXml = targets.map((e) => patchedElementXml(e)).join('')

  // Build the grpSp XML
  const grpXml = buildGrpSpXml(slide, bbox, childrenXml)

  // Remove the selected elements from the current slide
  const grouped = new Set(targets)
  slide.elements = slide.elements.filter((e) => !grouped.has(e))

  // Append the grpSp and reparse
  const result = appendRawElements(opened, slideIndex, [grpXml])
  if (!result) return null

  const media = targets.filter((e) => e.type === 'picture' && e.media).map((e) => elementSpid(e))
  dropMediaEffects(result.slide, new Set(media.filter((spid) => spid != null)))

  return { slide: result.slide, groupId: result.elementIds[result.elementIds.length - 1]! }
}

/**
 * Ungroup: lift the group's children to the slide top level.
 *
 * Coordinate conversion rules:
 * - If childOffset defines a child coordinate system (chOff/chExt), child
 *   coordinates are based on it.
 * - This implementation sets chOff=off, chExt=ext (1:1 mapping) in buildGrpSpXml,
 *   so child coordinates are directly slide coordinates; groups from old files
 *   get the generic conversion too.
 * - Conversion: slideX = childX - chOff.x + group.off.x (plus * ext/chExt when scaled)
 * - Group rot: quarter turns (90/180/270) rotate each child box about the group
 *   centre and add to the child's own rot; off/ext describe the unrotated box,
 *   so the extents stay as they are
 *
 * Old-file groups pass their bytes through wholesale; after ungrouping they take
 * the rebuild path (structureDirty=true). Passthrough children (charts etc.)
 * keep their originalXml slices.
 *
 * Returns a fresh Slide or null.
 */
export function ungroupElement(
  opened: OpenedPptx,
  slideIndex: number,
  sourceId: string,
): Slide | null {
  const slide = opened.deck.slides[slideIndex]
  if (!slide) return null

  const groupEl = slide.elements.find((e) => e.id === sourceId)
  if (!groupEl || groupEl.type !== 'group') return null

  const grp = groupEl as import('./types').GroupElement

  // Coordinate conversion parameters
  const gOff = grp.transform.offset // group's position on the slide
  const chOff = grp.childOffset ?? { x: 0, y: 0, cx: gOff.cx, cy: gOff.cy }

  // Scale factors (ext/chExt; groups built by this app are 1:1)
  const scaleX = chOff.cx > 0 ? gOff.cx / chOff.cx : 1
  const scaleY = chOff.cy > 0 ? gOff.cy / chOff.cy : 1

  // The group's rot turns the scaled result about the group centre (rot applies
  // after the chOff/chExt scale). Only quarter turns keep boxes axis-aligned, so
  // only they are representable as a plain off/ext/rot: the box centre turns, the
  // extents stay (off/ext describe the unrotated box) and each child inherits the
  // group's rotation on top of its own. Other angles
  // are not expressible and keep the unrotated mapping.
  const gRot = ((grp.transform.rot % 21600000) + 21600000) % 21600000
  const quarter = gRot % 5400000 === 0 ? Math.round(gRot / 5400000) % 4 : 0

  // Direct child fragments in document order — same order as grp.children (parseGroup
  // sorts by source offset), so index i on both sides refers to the same child
  const groupFill = ownGroupFill(grp.anchor.originalXml)
  const childXmls = sliceGroupChildXmls(grp.anchor.originalXml).map((xml) =>
    withGroupFill(xml, groupFill),
  )

  // Convert each child's coordinates into the slide coordinate system
  const liftedXmls: string[] = []
  for (let i = 0; i < childXmls.length; i++) {
    const childXml = childXmls[i]!
    const child = grp.children[i]
    if (!child) {
      // No corresponding model (e.g. an unparsed child), keep as-is
      liftedXmls.push(childXml)
      continue
    }
    const co = child.transform.offset
    // Child box mapped into the group's slide-space extent (pre-rotation)
    const gx = (co.x - chOff.x) * scaleX
    const gy = (co.y - chOff.y) * scaleY
    const gcx = co.cx * scaleX
    const gcy = co.cy * scaleY
    let slideX = gx + gOff.x
    let slideY = gy + gOff.y
    const slideCx = gcx
    const slideCy = gcy
    if (quarter !== 0) {
      // Turn the box centre about the group centre
      const dx = gx + gcx / 2 - gOff.cx / 2
      const dy = gy + gcy / 2 - gOff.cy / 2
      const ndx = quarter === 1 ? -dy : quarter === 2 ? -dx : dy
      const ndy = quarter === 1 ? dx : quarter === 2 ? -dy : -dx
      slideX = gOff.x + gOff.cx / 2 + ndx - slideCx / 2
      slideY = gOff.y + gOff.cy / 2 + ndy - slideCy / 2
    }
    const rot = quarter
      ? (((child.transform.rot + gRot) % 21600000) + 21600000) % 21600000
      : child.transform.rot
    const lift = (xml: string) =>
      patchElementXfrmDirect(
        xml,
        Math.round(slideX),
        Math.round(slideY),
        Math.round(slideCx),
        Math.round(slideCy),
        rot,
      )
    const lifted = {
      ...child.transform,
      offset: {
        x: Math.round(slideX),
        y: Math.round(slideY),
        cx: Math.round(slideCx),
        cy: Math.round(slideCy),
      },
      rot,
    }
    liftedXmls.push(memberPlacedAt(childXml, child, lifted, lift))
  }
  // a block that is no member this model reads leaves the group as it is, not with it
  liftedXmls.push(...unheldGroupBlocks(grp.anchor.originalXml))

  // Remove the group from the slide
  slide.elements = slide.elements.filter((e) => e.id !== sourceId)
  // the group's own effects have nothing left to play on; its members keep theirs
  const own = elementSpid(groupEl)
  if (own != null) pruneTimingForSpids(slide, new Set([own]))

  if (liftedXmls.length === 0) {
    // Empty group or extraction failed; just materialize
    slide.structureDirty = true
    return materializeSlide(opened, slideIndex)
  }

  const result = appendRawElements(opened, slideIndex, liftedXmls)
  return result?.slide ?? null
}

/**
 * Replace the xfrm coordinates in an XML slice with new values directly (a:xfrm
 * or p:xfrm). Only changes <a:off>/<a:ext>, leaving rot/flip alone.
 * Conservative strategy: find the first xfrm block and replace off/ext inside it;
 * do nothing if none is found.
 */
function patchElementXfrmDirect(
  xml: string,
  x: number,
  y: number,
  cx: number,
  cy: number,
  rot: number,
): string {
  // Match an a:xfrm or p:xfrm block (non-greedy)
  const xfrmRe = /(<(?:a|p):xfrm\b[^>]*>)([\s\S]*?)(<\/(?:a|p):xfrm>)/
  const m = xfrmRe.exec(xml)
  if (!m) return xml

  const openTag = m[1]!
  const closeTag = m[3]!
  // A nested group's child coordinate system is kept verbatim (losing it scrambles all child coordinates)
  const chOff = /<a:chOff\b[^>]*\/>/.exec(m[2]!)?.[0] ?? ''
  const chExt = /<a:chExt\b[^>]*\/>/.exec(m[2]!)?.[0] ?? ''
  const inner = `<a:off x="${x}" y="${y}"/>` + `<a:ext cx="${cx}" cy="${cy}"/>` + chOff + chExt
  const rotAttr = rot ? ` rot="${rot}"` : ''
  // Keep the flipH/flipV attributes (extracted from openTag)
  const flipH = /flipH="1"/.test(openTag) ? ' flipH="1"' : ''
  const flipV = /flipV="1"/.test(openTag) ? ' flipV="1"' : ''
  const tag = openTag.startsWith('<a:') ? 'a:xfrm' : 'p:xfrm'
  const newOpen = `<${tag}${rotAttr}${flipH}${flipV}>`
  return xml.slice(0, m.index) + newOpen + inner + closeTag + xml.slice(m.index + m[0].length)
}

// ── In-group editing (patching group children; no ungrouping) ────────────
//
// Groups save via whole-originalXml passthrough; children have no independent
// byte anchors. In-group editing applies surgical patches to child slices inside
// originalXml, with structureDirty=true triggering the save rebuild.
// Slices match model children by <p:cNvPr id> (nvId) (document order ≠ children array order).

/** End position of the <tag …> element at start (incl. closing tag; correct for self-closing and same-name nesting). */
function elementEnd(xml: string, start: number, tag: string): number {
  const re = new RegExp(`<${tag}(?=[\\s/>])[^>]*>|</${tag}>`, 'g')
  re.lastIndex = start
  let depth = 0
  for (let m = re.exec(xml); m; m = re.exec(xml)) {
    if (m[0].startsWith('</')) {
      if (--depth === 0) return m.index + m[0].length
    } else if (m[0].endsWith('/>')) {
      if (depth === 0) return m.index + m[0].length
    } else {
      depth++
    }
  }
  return -1
}

export interface GroupChildSlice {
  start: number
  end: number
  xml: string
  nvId?: string
}

/** Direct child slices of the group XML (document order; a nested group's inner elements are not double-counted). */
export function groupChildSlices(grpXml: string): GroupChildSlice[] {
  // The content region starts after the group's own </p:grpSpPr> (preceded by the group's nv/grpSpPr)
  const prM = /<p:grpSpPr\b[^>]*\/>|<\/p:grpSpPr>/.exec(grpXml)
  let pos = prM ? prM.index + prM[0].length : 0
  const openRe = /<(p:(?:sp|pic|grpSp|graphicFrame|cxnSp)|mc:AlternateContent)(?=[\s/>])/g
  const slices: GroupChildSlice[] = []
  for (;;) {
    openRe.lastIndex = pos
    const m = openRe.exec(grpXml)
    if (!m) break
    const end = elementEnd(grpXml, m.index, m[1]!)
    if (end < 0) break
    // a markup-compatibility block is one child modelled from one branch; never edit its
    // branches as if they were two shapes: it is patched through patchMemberSlice. A block
    // that is no object this model reads stays as bytes.
    const xml = grpXml.slice(m.index, end)
    if (m[1] === 'mc:AlternateContent' && !isMemberBlock(xml)) {
      pos = end
      continue
    }
    const nvId = /<p:cNvPr\b[^>]*\bid="([^"]+)"/.exec(xml)?.[1]
    slices.push({ start: m.index, end, xml, ...(nvId != null ? { nvId } : {}) })
    pos = end
  }
  return slices
}

/** Patch the bytes of a member inside its top-level group, at any depth; returns true on success. */
export function patchGroupChildXml(
  grp: GroupElement,
  child: SlideElement,
  patch: (xml: string) => string,
): boolean {
  const chain = chainTo(grp, child)
  return !!chain && patchGroupMemberXml(grp, chain, patch)
}

function chainTo(grp: GroupElement, member: SlideElement): SlideElement[] | null {
  for (const c of grp.children) {
    if (c === member) return [c]
    const below = c.type === 'group' ? chainTo(c as GroupElement, member) : null
    if (below) return [c, ...below]
  }
  return null
}

/**
 * A top-level group and the chain of elements from its direct child down to the member
 * with this id, through each subgroup on the way.
 */
export function findGroupMember(
  slide: Slide,
  groupId: string,
  memberId: string,
): { grp: GroupElement; chain: SlideElement[] } | null {
  const grp = slide.elements.find((e) => e.id === groupId && e.type === 'group') as
    GroupElement | undefined
  if (!grp) return null
  const walk = (children: SlideElement[]): SlideElement[] | null => {
    for (const c of children) {
      if (c.id === memberId) return [c]
      const below = c.type === 'group' ? walk((c as GroupElement).children) : null
      if (below) return [c, ...below]
    }
    return null
  }
  const chain = walk(grp.children)
  return chain ? { grp, chain } : null
}

/** Patch the member's slice inside the group's bytes, slice within slice down the chain. */
export function patchGroupMemberXml(
  grp: GroupElement,
  chain: ReadonlyArray<SlideElement>,
  patch: (xml: string) => string,
): boolean {
  let found = true
  const within = (xml: string, depth: number): string => {
    const nvId = chain[depth]?.nvId
    const slice = nvId ? groupChildSlices(xml).find((s) => s.nvId === nvId) : undefined
    if (!slice) {
      found = false
      return xml
    }
    const inner =
      depth === chain.length - 1
        ? patchMemberSlice(slice.xml, patch, chain[depth])
        : within(slice.xml, depth + 1)
    return xml.slice(0, slice.start) + inner + xml.slice(slice.end)
  }
  const next = within(grp.anchor.originalXml, 0)
  if (found) grp.anchor.originalXml = next
  return found
}

/** A top-level group, a member of it at any depth, and the group that member sits directly in. */
export function findGroupChild(
  slide: Slide,
  groupId: string,
  childId: string,
): { grp: GroupElement; child: SlideElement; parent: GroupElement; chain: SlideElement[] } | null {
  const found = findGroupMember(slide, groupId, childId)
  if (!found) return null
  const { grp, chain } = found
  return { grp, child: chain.at(-1)!, parent: (chain.at(-2) ?? grp) as GroupElement, chain }
}

const childRect = (g: GroupElement): EmuRect => {
  const o = g.transform.offset
  const ch = g.childOffset
  return { x: ch?.x ?? o.x, y: ch?.y ?? o.y, cx: ch?.cx || o.cx, cy: ch?.cy || o.cy }
}

/**
 * A box on the slide as the same box in the coordinates a member is written in: through
 * the top-level group and each subgroup above the member. Turns and flips are not followed.
 */
export function toGroupMemberSpace(
  grp: GroupElement,
  chain: ReadonlyArray<SlideElement>,
  box: EmuRect,
): EmuRect {
  let out = box
  for (const g of [grp, ...chain.slice(0, -1)] as GroupElement[]) {
    const o = g.transform.offset
    const ch = childRect(g)
    const sx = ch.cx ? o.cx / ch.cx : 1
    const sy = ch.cy ? o.cy / ch.cy : 1
    out = {
      x: Math.round((out.x - o.x) / sx) + ch.x,
      y: Math.round((out.y - o.y) / sy) + ch.y,
      cx: Math.round(out.cx / sx),
      cy: Math.round(out.cy / sy),
    }
  }
  return out
}

/**
 * What a member's box in its group's own px (the render tree's) is in the EMU it is
 * written in: the scale of every group above it, and the origin of the one it sits in.
 */
export function groupMemberScale(
  grp: GroupElement,
  chain: ReadonlyArray<SlideElement>,
): { sx: number; sy: number; originX: number; originY: number } {
  let sx = 1
  let sy = 1
  const groups = [grp, ...chain.slice(0, -1)] as GroupElement[]
  for (const g of groups) {
    const ch = childRect(g)
    if (ch.cx) sx *= g.transform.offset.cx / ch.cx
    if (ch.cy) sy *= g.transform.offset.cy / ch.cy
  }
  const origin = childRect(groups.at(-1)!)
  return { sx, sy, originX: origin.x, originY: origin.y }
}

/** What a group's frame is drawn around: ink counts by its strokes, as PowerPoint frames it, not by the brush's padding. */
function framed(el: SlideElement): SlideElement['transform'] {
  const pad = el.type === 'picture' ? el.ink?.pad : undefined
  if (!pad) return el.transform
  const { x, y, cx, cy } = el.transform.offset
  return {
    ...el.transform,
    offset: { x: x + pad.x, y: y + pad.y, cx: cx - pad.x * 2, cy: cy - pad.y * 2 },
  }
}

/** The upright box around an element as it is turned */
function turnedBounds(t: SlideElement['transform']): EmuRect {
  const { x, y, cx, cy } = t.offset
  const a = ((t.rot / 60000) * Math.PI) / 180
  const w = Math.abs(cx * Math.cos(a)) + Math.abs(cy * Math.sin(a))
  const h = Math.abs(cx * Math.sin(a)) + Math.abs(cy * Math.cos(a))
  return { x: x + cx / 2 - w / 2, y: y + cy / 2 - h / 2, cx: w, cy: h }
}

const OWN_XFRM_RE = /^([\s\S]*?<a:xfrm\b[^>]*>)[\s\S]*?(<\/a:xfrm>)/

/**
 * After a member moved, was resized or removed: the frame of each group above it is drawn
 * around its members again, as PowerPoint does, innermost first. Members keep their place
 * on the slide. A group with a member this model does not hold is left as it is.
 */
export function refitGroupFrames(grp: GroupElement, chain: ReadonlyArray<SlideElement>): void {
  const groups = [grp, ...chain.filter((c) => c.type === 'group')] as GroupElement[]
  for (let i = groups.length - 1; i >= 0; i--) {
    const g = groups[i]!
    const path = chain.slice(0, chain.indexOf(g) + 1)
    const xml = i === 0 ? grp.anchor.originalXml : groupMemberXml(grp, path)
    if (!xml || !g.children.length) return
    const slices = groupChildSlices(xml)
    const modelled =
      slices.length === g.children.length &&
      slices.every((s) => /<[ap]:xfrm\b/.test(s.xml)) &&
      /<a:xfrm\b[^>]*>[\s\S]*?<\/a:xfrm>/.test(xml.slice(0, slices[0]!.start))
    if (!modelled) return
    let x0 = Infinity
    let y0 = Infinity
    let x1 = -Infinity
    let y1 = -Infinity
    for (const c of g.children) {
      const b = turnedBounds(framed(c))
      x0 = Math.min(x0, b.x)
      y0 = Math.min(y0, b.y)
      x1 = Math.max(x1, b.x + b.cx)
      y1 = Math.max(y1, b.y + b.cy)
    }
    const next = {
      x: Math.round(x0),
      y: Math.round(y0),
      cx: Math.round(x1) - Math.round(x0),
      cy: Math.round(y1) - Math.round(y0),
    }
    const o = g.transform.offset
    const ch = childRect(g)
    if (next.x === ch.x && next.y === ch.y && next.cx === ch.cx && next.cy === ch.cy) return
    const sx = ch.cx ? o.cx / ch.cx : 1
    const sy = ch.cy ? o.cy / ch.cy : 1
    const dx = ((next.x + next.cx / 2 - ch.x) * sx - o.cx / 2) * (g.transform.flipH ? -1 : 1)
    const dy = ((next.y + next.cy / 2 - ch.y) * sy - o.cy / 2) * (g.transform.flipV ? -1 : 1)
    const a = ((g.transform.rot / 60000) * Math.PI) / 180
    const cx = Math.round(next.cx * sx)
    const cy = Math.round(next.cy * sy)
    const offset = {
      x: Math.round(o.x + o.cx / 2 + dx * Math.cos(a) - dy * Math.sin(a) - cx / 2),
      y: Math.round(o.y + o.cy / 2 + dx * Math.sin(a) + dy * Math.cos(a) - cy / 2),
      cx,
      cy,
    }
    const rewrite = (own: string): string =>
      own.replace(
        OWN_XFRM_RE,
        `$1<a:off x="${offset.x}" y="${offset.y}"/><a:ext cx="${cx}" cy="${cy}"/>` +
          `<a:chOff x="${next.x}" y="${next.y}"/><a:chExt cx="${next.cx}" cy="${next.cy}"/>$2`,
      )
    if (i === 0) grp.anchor.originalXml = rewrite(xml)
    else if (!patchGroupMemberXml(grp, path, rewrite)) return
    g.transform = { ...g.transform, offset }
    g.childOffset = next
  }
}

/** The bytes of the member a chain ends at, inside its top-level group */
export function groupMemberXml(
  grp: GroupElement,
  chain: ReadonlyArray<SlideElement>,
): string | null {
  let xml: string | undefined = grp.anchor.originalXml
  for (const link of chain) {
    xml = link.nvId ? groupChildSlices(xml).find((s) => s.nvId === link.nvId)?.xml : undefined
    if (xml == null) return null
  }
  return xml
}

/**
 * Remove a member of a top-level group, at any depth. A group left with no member goes
 * with it, and a subgroup left with one is dissolved; the top-level group is the caller's
 * to dissolve (dissolveLoneMemberGroup), since that reparses the slide.
 */
export function deleteGroupMember(
  opened: OpenedPptx,
  slide: Slide,
  groupId: string,
  memberId: string,
): boolean {
  const found = findGroupChild(slide, groupId, memberId)
  if (!found) return false
  const { grp } = found
  let chain = found.chain
  while (chain.length > 1 && (chain.at(-2) as GroupElement).children.length === 1) {
    chain = chain.slice(0, -1)
  }
  if (chain.length === 1 && grp.children.length === 1) return deleteElement(opened, slide, grp.id)
  const gone = chain.at(-1)!
  const parent = (chain.at(-2) ?? grp) as GroupElement
  const removedXml = groupMemberXml(grp, chain)
  if (removedXml == null) return false
  const above = chain.slice(0, -1)
  const cut = (xml: string): string => {
    const s = groupChildSlices(xml).find((x) => x.nvId === gone.nvId)
    return s ? xml.slice(0, s.start) + xml.slice(s.end) : xml
  }
  if (above.length === 0) grp.anchor.originalXml = cut(grp.anchor.originalXml)
  else if (!patchGroupMemberXml(grp, above, cut)) return false
  parent.children = parent.children.filter((c) => c !== gone)
  slide.structureDirty = true
  cleanupDeletedElementResources(opened, slide, removedXml)
  pruneTimingForSpids(slide, cNvPrIdsInXml(removedXml))
  refitGroupFrames(grp, above)
  if (above.length) dissolveLoneSubgroup(slide, grp, above)
  return true
}

/** The one member a group's bytes hold; null when they hold more, or one this model leaves out. */
function loneMemberSlice(g: GroupElement, xml: string): GroupChildSlice | null {
  const slices = groupChildSlices(xml)
  const only = slices[0]
  if (slices.length !== 1 || g.children.length !== 1 || only!.nvId !== g.children[0]!.nvId)
    return null
  // a markup-compatibility block beside it is a member too, one the model does not hold
  return unheldGroupBlocks(xml).length ? null : only!
}

/** A member's bytes as it stands outside the group `g` it is the last member of. */
function loneMemberLifted(
  g: GroupElement,
  xml: string,
): { xml: string; transform: SlideElement['transform'] } | null {
  const only = loneMemberSlice(g, xml)
  if (!only) return null
  const transform = throughGroups(g.children[0]!.transform, [g])
  return {
    transform,
    xml: memberPlacedAt(
      withGroupFill(only.xml, ownGroupFill(xml)),
      g.children[0]!,
      transform,
      (x) => writeOwnXfrm(x, transform),
    ),
  }
}

/**
 * A subgroup left with one member is no group, as in PowerPoint: the member takes its
 * place in the group above. `path` leads from the top-level group's child to the subgroup.
 */
function dissolveLoneSubgroup(
  slide: Slide,
  grp: GroupElement,
  path: ReadonlyArray<SlideElement>,
): void {
  const sub = path.at(-1) as GroupElement
  const subXml = groupMemberXml(grp, path)
  const lifted = subXml && sub.nvId ? loneMemberLifted(sub, subXml) : null
  if (!lifted) return
  const swap = (xml: string): string => {
    const s = groupChildSlices(xml).find((x) => x.nvId === sub.nvId)
    return s ? xml.slice(0, s.start) + lifted.xml + xml.slice(s.end) : xml
  }
  const above = path.slice(0, -1)
  if (above.length === 0) grp.anchor.originalXml = swap(grp.anchor.originalXml)
  else if (!patchGroupMemberXml(grp, above, swap)) return
  const only = sub.children[0]!
  only.transform = lifted.transform
  const holder = (above.at(-1) ?? grp) as GroupElement
  holder.children = holder.children.map((c) => (c === sub ? only : c))
  // the group's own effects have nothing left to play on; its member keeps its own
  pruneTimingForSpids(slide, new Set([Number(sub.nvId)]))
  refitGroupFrames(grp, above)
}

/**
 * A top-level group left with one member is dissolved, as in PowerPoint: the member takes
 * the group's place on the slide. Null when the group has another member. The slide is
 * reparsed.
 */
export function dissolveLoneMemberGroup(
  opened: OpenedPptx,
  slideIndex: number,
  groupId: string,
): Slide | null {
  const slide = opened.deck.slides[slideIndex]
  const at = slide ? slide.elements.findIndex((e) => e.id === groupId && e.type === 'group') : -1
  if (!slide || at < 0) return null
  const grp = slide.elements[at] as GroupElement
  const lifted = loneMemberLifted(grp, grp.anchor.originalXml)
  if (!lifted) return null
  slide.elements[at] = {
    id: `rawnew_${at}`,
    type: 'passthrough',
    kind: 'unknown',
    anchor: { ...grp.anchor, originalXml: lifted.xml },
    transform: lifted.transform,
  }
  const own = elementSpid(grp)
  if (own != null) pruneTimingForSpids(slide, new Set([own]))
  slide.structureDirty = true
  return materializeSlide(opened, slideIndex)
}

// ── Copy, paste and duplicate of a group member ─────────────────────────

const ownCNvPrId = (xml: string): string | undefined =>
  /<p:cNvPr\s[^>]*\bid=["'](\d+)["']/.exec(xml)?.[1]

/** Rewrite a member's frame: an equation block in both branches, an object block (`el`, as it stands after) in the one it was read from. */
function inEachBranch(xml: string, rewrite: (xml: string) => string, el?: SlideElement): string {
  if (el && isObjectBlock(xml) && !isMathChoiceBlock(xml)) return patchObjectBlock(xml, el, rewrite)
  const branches = (isMathChoiceBlock(xml) && alternateContentBranches(xml)) || []
  if (!branches.length) return rewrite(xml)
  let out = ''
  let cursor = 0
  for (const b of branches) {
    out += xml.slice(cursor, b.start) + rewrite(xml.slice(b.start, b.end))
    cursor = b.end
  }
  return out + xml.slice(cursor)
}

/**
 * A member's bytes with its frame at `to`. Ink, an extended chart or a 3D model that
 * already stands there keeps its bytes: its two branches need not hold the same box.
 */
function memberPlacedAt(
  xml: string,
  el: SlideElement,
  to: SlideElement['transform'],
  write: (xml: string) => string,
): string {
  const t = el.transform
  const there =
    t.rot === to.rot &&
    t.flipH === to.flipH &&
    t.flipV === to.flipV &&
    (['x', 'y', 'cx', 'cy'] as const).every((k) => t.offset[k] === to.offset[k])
  if (there && isObjectBlock(xml) && !isMathChoiceBlock(xml)) return xml
  return inEachBranch(xml, write, { ...el, transform: to })
}

const OWN_XFRM_BLOCK_RE = /<([ap]):xfrm(?:\s[^>]*[^/>])?>([\s\S]*?)<\/\1:xfrm>/

function writeOwnXfrm(xml: string, t: SlideElement['transform']): string {
  return xml.replace(OWN_XFRM_BLOCK_RE, (_m, ns: string, inner: string) => {
    // a group's child coordinate system stays as it is
    const child = (inner.match(/<a:ch(?:Off|Ext)\b[^>]*\/>/g) ?? []).join('')
    const attrs =
      (t.rot ? ` rot="${t.rot}"` : '') +
      (t.flipH ? ' flipH="1"' : '') +
      (t.flipV ? ' flipV="1"' : '')
    const { x, y, cx, cy } = t.offset
    return `<${ns}:xfrm${attrs}><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/>${child}</${ns}:xfrm>`
  })
}

const shiftOwnOff = (xml: string, dx: number, dy: number): string =>
  xml.replace(/<a:off\b[^>]*\/>/, (tag) =>
    tag
      .replace(/\bx="(-?\d+)"/, (_m, v: string) => `x="${Number(v) + dx}"`)
      .replace(/\by="(-?\d+)"/, (_m, v: string) => `y="${Number(v) + dy}"`),
  )

const groupScale = (g: GroupElement): { sx: number; sy: number } => {
  const ch = childRect(g)
  return {
    sx: ch.cx ? g.transform.offset.cx / ch.cx : 1,
    sy: ch.cy ? g.transform.offset.cy / ch.cy : 1,
  }
}

const FULL_TURN = 21600000

/**
 * Where a member stands on the slide: its centre carried through every group above it,
 * its size by their scale, its turn and flips composed with theirs. A box turned in a
 * group scaled unevenly has no exact box on the slide; like PowerPoint's Ungroup, a
 * member lying nearer a quarter turn takes the scale of the other axis.
 */
export function groupMemberSlideTransform(
  grp: GroupElement,
  chain: ReadonlyArray<SlideElement>,
): SlideElement['transform'] {
  return throughGroups(chain.at(-1)!.transform, [grp, ...chain.slice(0, -1)] as GroupElement[])
}

/** A member's placement carried out of the groups above it, outermost first. */
function throughGroups(
  own: SlideElement['transform'],
  groups: ReadonlyArray<GroupElement>,
): SlideElement['transform'] {
  let { cx, cy } = own.offset
  let px = own.offset.x + cx / 2
  let py = own.offset.y + cy / 2
  let { rot, flipH, flipV } = own
  for (let i = groups.length - 1; i >= 0; i--) {
    const g = groups[i]!
    const o = g.transform.offset
    const ch = childRect(g)
    const { sx, sy } = groupScale(g)
    const lying = Math.abs(((((rot / 60000) % 180) + 180) % 180) - 90) < 45
    cx *= lying ? sy : sx
    cy *= lying ? sx : sy
    const dx = ((px - ch.x) * sx - o.cx / 2) * (g.transform.flipH ? -1 : 1)
    const dy = ((py - ch.y) * sy - o.cy / 2) * (g.transform.flipV ? -1 : 1)
    const a = ((g.transform.rot / 60000) * Math.PI) / 180
    px = o.x + o.cx / 2 + dx * Math.cos(a) - dy * Math.sin(a)
    py = o.y + o.cy / 2 + dx * Math.sin(a) + dy * Math.cos(a)
    // a mirror turns the member's own angle the other way
    if (g.transform.flipH !== g.transform.flipV) rot = -rot
    rot += g.transform.rot
    flipH = flipH !== g.transform.flipH
    flipV = flipV !== g.transform.flipV
  }
  return {
    offset: {
      x: Math.round(px - cx / 2),
      y: Math.round(py - cy / 2),
      cx: Math.round(cx),
      cy: Math.round(cy),
    },
    rot: ((Math.round(rot) % FULL_TURN) + FULL_TURN) % FULL_TURN,
    flipH,
    flipV,
  }
}

/** A step on the slide as the step that moves a member of `groups` (outermost first) the same way. */
function toMemberStep(
  groups: ReadonlyArray<GroupElement>,
  step: { dx: number; dy: number },
): { dx: number; dy: number } {
  let { dx, dy } = step
  for (const g of groups) {
    const a = (-(g.transform.rot / 60000) * Math.PI) / 180
    const [rx, ry] = [dx * Math.cos(a) - dy * Math.sin(a), dx * Math.sin(a) + dy * Math.cos(a)]
    dx = g.transform.flipH ? -rx : rx
    dy = g.transform.flipV ? -ry : ry
    const { sx, sy } = groupScale(g)
    dx /= sx || 1
    dy /= sy || 1
  }
  return { dx: Math.round(dx), dy: Math.round(dy) }
}

const GROUP_FILL_RE =
  /<a:(noFill|solidFill|gradFill|blipFill|pattFill|grpFill)\b(?:[^>]*\/>|[\s\S]*?<\/a:\1>)/
const GRP_FILL_REF_RE = /(<a:ln(?:\s[^>]*[^/>])?>\s*)?<a:grpFill\s*(?:\/>|>\s*<\/a:grpFill>)/g

/** The fill a group's grpSpPr gives its members; undefined when it passes on the one from above. */
function ownGroupFill(grpXml: string): string | undefined {
  const end = /<p:grpSpPr\b[^>]*\/>|<\/p:grpSpPr>/.exec(grpXml)
  const pr = end ? grpXml.slice(grpXml.indexOf('<p:grpSpPr'), end.index) : ''
  // an effect can hold a fill of its own (fillOverlay): the group's comes before any effect
  const fill = GROUP_FILL_RE.exec(pr.split(/<a:(?:effectLst|effectDag|scene3d|extLst)\b/)[0]!)
  return fill && fill[1] !== 'grpFill' ? fill[0] : undefined
}

/**
 * A member leaving its group: every `a:grpFill` that named the group's fill (shape, line,
 * text, and the members of a group that has no fill of its own) becomes that fill. Outside
 * the group the reference names nothing.
 */
function withGroupFill(xml: string, fill: string | undefined): string {
  if (!fill || !xml.includes('<a:grpFill')) return xml
  // a line takes no picture fill
  const lineFill = fill.startsWith('<a:blipFill') ? null : fill
  const put = (part: string): string =>
    part.replace(GRP_FILL_REF_RE, (ref, ln?: string) =>
      ln ? (lineFill ? ln + lineFill : ref) : fill,
    )
  if (!/^<p:grpSp[\s>]/.test(xml)) return put(xml)
  if (ownGroupFill(xml)) return xml
  let out = ''
  let at = 0
  for (const m of groupChildSlices(xml)) {
    out += put(xml.slice(at, m.start)) + withGroupFill(m.xml, fill)
    at = m.end
  }
  return out + put(xml.slice(at))
}

/** The fill a member's `a:grpFill` stands for: that of the nearest group above with one. */
function inheritedGroupFill(
  grp: GroupElement,
  chain: ReadonlyArray<SlideElement>,
): string | undefined {
  for (let depth = chain.length - 1; depth >= 0; depth--) {
    const xml = depth ? groupMemberXml(grp, chain.slice(0, depth)) : grp.anchor.originalXml
    const fill = xml ? ownGroupFill(xml) : undefined
    if (fill) return fill
  }
  return undefined
}

/**
 * Copy of a group member, at any depth: the same data a top-level copy carries, with the
 * member written as it stands on the slide, so a paste anywhere else lands it there.
 */
export function copyGroupMemberData(
  opened: OpenedPptx,
  slide: Slide,
  groupId: string,
  memberId: string,
): ElementClipboardItem | null {
  syncDiagramFrames(opened)
  const found = findGroupChild(slide, groupId, memberId)
  const xml = found && groupMemberXml(found.grp, found.chain)
  if (!found || xml == null) return null
  const { grp, chain, parent } = found
  const parentId = parent === grp ? ownCNvPrId(grp.anchor.originalXml) : parent.nvId
  const onSlide = groupMemberSlideTransform(grp, chain)
  const item = clipboardItemFor(
    opened,
    slide,
    memberPlacedAt(
      withGroupFill(xml, inheritedGroupFill(grp, chain)),
      chain.at(-1)!,
      onSlide,
      (x) => writeOwnXfrm(x, onSlide),
    ),
  )
  return parentId == null
    ? item
    : { ...item, member: { xml, parent: parentId, slidePath: slide.path } }
}

/** The groups from the top-level one down to the group with this cNvPr id; null when it is not there. */
function groupsDownTo(grp: GroupElement, parentId: string): GroupElement[] | null {
  if (ownCNvPrId(grp.anchor.originalXml) === parentId) return [grp]
  const walk = (g: GroupElement): GroupElement[] | null => {
    for (const c of g.children) {
      if (c.type !== 'group') continue
      if (c.nvId === parentId) return [c as GroupElement]
      const below = walk(c as GroupElement)
      if (below) return [c as GroupElement, ...below]
    }
    return null
  }
  const below = walk(grp)
  return below ? [grp, ...below] : null
}

/** Whether every item is a copy of a member whose group is still inside this top-level group. */
export function canPasteGroupMembers(
  slide: Slide,
  groupId: string,
  items: ReadonlyArray<ElementClipboardItem>,
): boolean {
  const grp = slide.elements.find((e) => e.id === groupId && e.type === 'group')
  return (
    !!grp &&
    items.length > 0 &&
    items.every(
      (it) =>
        it.member?.slidePath === slide.path &&
        !!groupsDownTo(grp as GroupElement, it.member.parent),
    )
  )
}

/**
 * Paste copies of group members into the groups they were copied from, in front of the
 * other members, moved by `shift` (EMU, a step on the slide). The copies go through the top-level paste first, so ids, creation
 * ids, relationships and parts are made by the one path, then move into their groups.
 * The slide is reparsed: the top-level group comes back with a new id.
 */
export function pasteGroupMembers(
  opened: OpenedPptx,
  slideIndex: number,
  groupId: string,
  items: ReadonlyArray<ElementClipboardItem>,
  shift: { dx: number; dy: number },
): { slide: Slide; groupId: string; elementIds: string[] } | null {
  const slide = opened.deck.slides[slideIndex]
  if (!slide || !canPasteGroupMembers(slide, groupId, items)) return null
  const before = slide.elements.find((e) => e.id === groupId) as GroupElement
  const topId = ownCNvPrId(before.anchor.originalXml)
  if (topId == null) return null
  const steps = items.map((it) => toMemberStep(groupsDownTo(before, it.member!.parent)!, shift))

  const landed = pasteElements(
    opened,
    slideIndex,
    items.map(({ member, ...it }) => ({ ...it, xml: member!.xml })),
    { dx: 0, dy: 0 },
  )
  if (!landed) return null
  const added = landed.elementIds.map((id) => landed.slide.elements.find((e) => e.id === id)!)
  const grp = landed.slide.elements.find(
    (e) => e.type === 'group' && ownCNvPrId(e.anchor.originalXml) === topId,
  ) as GroupElement | undefined
  if (!grp || added.length !== items.length || added.some((e) => !e)) return null
  landed.slide.elements = landed.slide.elements.filter((e) => !added.includes(e))

  const newIds: string[] = []
  const parents = new Set<string>()
  added.forEach((el, i) => {
    const { dx, dy } = steps[i]!
    const o = el.transform.offset
    const moved = {
      ...el,
      transform: { ...el.transform, offset: { ...o, x: o.x + dx, y: o.y + dy } },
    }
    const xml = inEachBranch(el.anchor.originalXml, (x) => shiftOwnOff(x, dx, dy), moved)
    const append = (g: string): string => {
      const at = g.lastIndexOf('</p:grpSp>')
      return at < 0 ? g : g.slice(0, at) + xml + g.slice(at)
    }
    const parent = items[i]!.member!.parent
    const below = groupsDownTo(grp, parent)!.slice(1)
    if (!below.length) grp.anchor.originalXml = append(grp.anchor.originalXml)
    else patchGroupMemberXml(grp, below, append)
    parents.add(parent)
    newIds.push(ownCNvPrId(xml) ?? '')
  })
  landed.slide.structureDirty = true
  const fresh = materializeSlide(opened, slideIndex)
  const top = fresh?.elements.find(
    (e) => e.type === 'group' && ownCNvPrId(e.anchor.originalXml) === topId,
  ) as GroupElement | undefined
  if (!fresh || !top) return null
  for (const parent of parents) {
    const groups = groupsDownTo(top, parent)
    if (groups) refitGroupFrames(top, groups.slice(1))
  }
  const byNvId = (g: GroupElement, nvId: string): SlideElement | undefined => {
    for (const c of g.children) {
      if (c.nvId === nvId) return c
      const below = c.type === 'group' ? byNvId(c as GroupElement, nvId) : undefined
      if (below) return below
    }
    return undefined
  }
  const elementIds = newIds.flatMap((nvId) => byNvId(top, nvId)?.id ?? [])
  return { slide: fresh, groupId: top.id, elementIds }
}

/** Group-child geometry editing (offset is in the EMU coordinates of the group the member sits in, incl. chOff). */
export function editGroupChildTransform(
  slide: Slide,
  groupId: string,
  childId: string,
  offset: { x: number; y: number; cx: number; cy: number },
  rotationDeg: number,
  flips?: { flipH?: boolean; flipV?: boolean },
): boolean {
  const found = findGroupChild(slide, groupId, childId)
  if (!found) return false
  const { grp, child, chain } = found
  const prev = child.transform
  child.transform = {
    ...child.transform,
    ...(flips?.flipH !== undefined ? { flipH: flips.flipH } : {}),
    ...(flips?.flipV !== undefined ? { flipV: flips.flipV } : {}),
    offset,
    rot: Math.round(rotationDeg * 60000),
  }
  // patchElementXfrm reads the model transform; injects spPr when a placeholder child has no xfrm
  if (!patchGroupMemberXml(grp, chain, (xml) => patchElementXfrm(child, xml))) {
    child.transform = prev
    return false
  }
  refitGroupFrames(grp, chain.slice(0, -1))
  slide.structureDirty = true
  return true
}

/** Group-child text editing: called after model paragraphs are updated; regenerates the slice's txBody. */
export function patchGroupChildText(slide: Slide, groupId: string, child: TextElement): boolean {
  const grp = slide.elements.find((e) => e.id === groupId && e.type === 'group') as
    GroupElement | undefined
  if (!grp) return false
  if (!patchGroupChildXml(grp, child, (xml) => patchTextElementXml(child, xml))) return false
  slide.structureDirty = true
  return true
}

/** Change font/size on a whole group member, at any depth (same run-level semantics as setElementFont). */
export function setGroupChildFont(
  slide: Slide,
  groupId: string,
  childId: string,
  patch: ElementFontPatch,
  sizeMap?: FontSizeMap,
): boolean {
  checkFontColorScheme(patch)
  const found = findGroupMember(slide, groupId, childId)
  const child = found?.chain.at(-1)
  if (!child || (child.type !== 'text' && child.type !== 'shape')) return false
  const t = child as TextElement
  if (!t.text?.paragraphs.length) return false
  applyFontPatch(t.text.paragraphs, patch, sizeMap)
  if (!patchGroupMemberXml(found!.grp, found!.chain, (xml) => patchTextElementXml(t, xml)))
    return false
  slide.structureDirty = true
  return true
}

/** Group-child fill ('none' | #RRGGBB(AA) | gradient). */
export function editGroupChildFill(
  slide: Slide,
  groupId: string,
  childId: string,
  fill: string | GradientFillPatch,
): boolean {
  const found = findGroupChild(slide, groupId, childId)
  const child = found?.child
  if (!child || (child.type !== 'text' && child.type !== 'shape')) return false
  ;(child as TextElement).fill =
    typeof fill === 'string'
      ? fill === 'none'
        ? { type: 'none' }
        : { type: 'solid', color: fill }
      : (() => {
          // Mirror the XML patch onto the model (radial is the legacy alias for path: circle),
          // so the canvas re-render shows the right shading without a reload
          const path = fill.path ?? (fill.radial ? ('circle' as const) : undefined)
          return {
            type: 'gradient' as const,
            stops: fill.stops,
            ...(fill.angle != null ? { angle: fill.angle } : {}),
            ...(path ? { path } : {}),
            ...(path && fill.fillTo ? { fillTo: fill.fillTo } : {}),
          }
        })()
  if (!patchGroupChildXml(found!.grp, child, (xml) => patchElementFill(xml, fill))) return false
  slide.structureDirty = true
  return true
}

/** Group-child stroke (null = remove the stroke). */
/** In-memory Stroke → StrokePatch for the save-time XML rewrite (inverse of strokePatchToModel).
 * null for fills a StrokePatch cannot express (image/pattern), which writes <a:noFill/>. */
function modelStrokeToPatch(stroke: Stroke): StrokePatch | null {
  const capMap = { flat: 'flat', round: 'rnd', square: 'sq' } as const
  const base = {
    widthEmu: stroke.width,
    // 'solid' actively clears a stale prstDash left in the original bytes
    dash: stroke.dash ?? 'solid',
    ...(stroke.cap ? { cap: capMap[stroke.cap] } : {}),
    ...(stroke.join ? { join: stroke.join } : {}),
    ...(stroke.compound ? { compound: stroke.compound } : {}),
  }
  if (stroke.fill.type === 'solid') return { color: stroke.fill.color, ...base }
  if (stroke.fill.type === 'gradient')
    return {
      color: stroke.fill.stops[0]?.color ?? '#000000',
      ...base,
      gradient: { stops: stroke.fill.stops, angle: stroke.fill.angle ?? 0 },
    }
  return null
}

/** StrokePatch → in-memory Stroke model (mirrors what patchLnXml writes into the XML). */
export function strokePatchToModel(stroke: StrokePatch): Stroke {
  const capMap = { flat: 'flat', rnd: 'round', sq: 'square' } as const
  return {
    fill: stroke.gradient
      ? {
          type: 'gradient',
          stops: stroke.gradient.stops,
          angle: Math.round(stroke.gradient.angle),
        }
      : { type: 'solid', color: stroke.color },
    width: stroke.widthEmu,
    ...(stroke.dash && stroke.dash !== 'solid' ? { dash: stroke.dash } : {}),
    ...(stroke.cap ? { cap: capMap[stroke.cap] } : {}),
    ...(stroke.join ? { join: stroke.join } : {}),
    ...(stroke.compound && stroke.compound !== 'sng' ? { compound: stroke.compound } : {}),
  }
}

export function editGroupChildStroke(
  slide: Slide,
  groupId: string,
  childId: string,
  stroke: StrokePatch | null,
): boolean {
  const found = findGroupChild(slide, groupId, childId)
  const child = found?.child
  if (!child || (child.type !== 'text' && child.type !== 'shape' && child.type !== 'picture'))
    return false
  const t = child as TextElement
  t.stroke = stroke ? strokePatchToModel(stroke) : undefined
  if (!patchGroupChildXml(found!.grp, child, (xml) => patchElementStroke(xml, stroke))) return false
  slide.structureDirty = true
  return true
}

/** Group-child adjust values (same avLst-swap semantics as setShapeAdjustValues). */
export function setGroupChildShapeAdjustValues(
  slide: Slide,
  groupId: string,
  childId: string,
  adjust: Record<string, number>,
): boolean {
  if (!validAdjust(adjust)) return false
  const found = findGroupChild(slide, groupId, childId)
  const child = found?.child
  if (!child || (child.type !== 'text' && child.type !== 'shape')) return false
  let swapped = false
  const ok = patchGroupChildXml(found!.grp, child, (xml) => {
    const next = swapAvLstXml(xml, adjust)
    swapped = next != null
    return next ?? xml
  })
  if (!ok || !swapped) return false
  ;(child as TextElement).adjust = { ...adjust }
  slide.structureDirty = true
  return true
}

/** Group-child "Change Shape" (same geometry-swap semantics as setShapePresetGeometry). */
export function setGroupChildShapePresetGeometry(
  slide: Slide,
  groupId: string,
  childId: string,
  prst: string,
): boolean {
  if (!/^[A-Za-z0-9]+$/.test(prst)) return false
  const found = findGroupChild(slide, groupId, childId)
  const child = found?.child
  if (!child || (child.type !== 'text' && child.type !== 'shape')) return false
  let swapped = false
  const ok = patchGroupChildXml(found!.grp, child, (xml) => {
    const next = swapGeometryXml(xml, presetGeomXml(prst))
    swapped = next != null
    return next ?? xml
  })
  if (!ok || !swapped) return false
  const shape = child as TextElement
  shape.presetGeometry = prst
  delete shape.adjust
  delete shape.customGeometry
  slide.structureDirty = true
  unglueConnectorsFrom(slide, Number(child.nvId ?? NaN))
  return true
}

/** Group-child freeform geometry (same semantics as setShapeCustomGeometry). */
export function setGroupChildShapeCustomGeometry(
  slide: Slide,
  groupId: string,
  childId: string,
  geom: CustGeomPath,
): boolean {
  if (!validCustGeomPath(geom)) return false
  const found = findGroupChild(slide, groupId, childId)
  const child = found?.child
  if (!child || (child.type !== 'text' && child.type !== 'shape')) return false
  let written: string | null = null
  const ok = patchGroupChildXml(found!.grp, child, (xml) => {
    written = swapGeometryXml(xml, custGeomXml(geom))
    return written ?? xml
  })
  if (!ok || written == null) return false
  applyCustomGeometryModel(child as TextElement, written)
  slide.structureDirty = true
  return true
}

/** What one piece of a Merge Shapes result is: where it sits, its outline, and for a picture its crop. */
export interface MergedPieceEdit {
  transform: SlideElement['transform']
  geom: CustGeomPath
  srcRect?: PictureSrcRect | null
}
