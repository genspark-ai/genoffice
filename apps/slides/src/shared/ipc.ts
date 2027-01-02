import type { CreateDocumentRequest, CreateDocumentResult } from './create-document'
import type { AiPanelPrefs, ThemeColorPick, ThemePaletteCell } from '@genoffice/ui'
/**
 * slides main-process <-> renderer IPC contract (Phase 3: open/save/edit, AI not included yet).
 *
 * Architecture: pptx parsing/saving needs node:crypto/Buffer and can only run in the main
 * process (Node). The main process holds the parsed deck (with originalXml/archive) and sends
 * the renderer only plain-data RenderSlide (built by pptx-render, no Node dependency); the
 * renderer sends edit intents (text/geometry changes) back to the main process, which applies
 * them to the model and rebuilds the RenderSlide.
 */
import type { RenderSlide, TextLine } from '@genoffice/pptx-render'
import type { PictureAlternates } from './picture-alternates'
import type { NotesMath } from './notes-math'
import type { CommandId, CommandMenuState } from './commands'
import type {
  CustGeomPathCmd,
  NotesEquation,
  PictureFormatPatch,
  SlideComment,
  SectionInfo,
  SpeechMeasure,
} from '@genoffice/pptx-engine'
import type {
  SlideTransitionKind,
  SlideTransitionVariant,
} from '@genoffice/pptx-engine/transition-kinds'
import type { AnimPresetKind } from '@genoffice/pptx-engine/anim-presets'
import type { FontSizeStep } from '@genoffice/pptx-ops/font-size'
// the font catalog's shape is the store's to declare, not a copy kept in step by hand
import type { CatalogEntry as FontCatalogEntry } from '@genoffice/electron-utils/font-store'
import type { PrintDuplex, PrintJobOptions, PrinterInfo } from '@genoffice/electron-utils/print-job'
import type { PrinterOption } from '@genoffice/electron-utils/printer-options'

export type { PrintDuplex, PrintJobOptions, PrinterInfo }
export type { PrinterOption }
import type { LayoutSkeleton } from '../renderer/ai/layout-skeleton'
import type {
  AiSettings,
  AiStreamChunk,
  AiStreamRequest,
  GenSparkAccountStatus,
} from '@genoffice/ai-provider'

import type {
  EditRun,
  EditParagraph,
  ScriptBoxOp,
  ScriptStylePatch,
  ScriptEditOp,
  ApplyEditScriptOp,
  LinkTargetOp,
  ActionTargetOp,
} from '@genoffice/pptx-ops'

// edit payload types moved to the op package; re-exported so IPC consumers keep one import site
export type {
  EditRun,
  EditParagraph,
  ScriptBoxOp,
  ScriptStylePatch,
  ScriptEditOp,
  ApplyEditScriptOp,
  LinkTargetOp,
  ActionTargetOp,
}

export type {
  SlideComment,
  SectionInfo,
  HandoutSetup,
  NotesPageFrames,
  NotesPageText,
  PageHeaderFooter,
  PageMasterPlaceholder,
} from '@genoffice/pptx-engine'
import type {
  HandoutSetup,
  NotesPageFrames,
  NotesPageText,
  PageHeaderFooter,
  PageMasterKind,
  PageMasterPlaceholder,
} from '@genoffice/pptx-engine'

// Canonical definitions of AI-related types live in @genoffice/ai-provider / @genoffice/agent-core (shared with docs)
export type {
  AiProviderConfig,
  AiProviderId,
  AiProviderMeta,
  AiSettings,
  AiStreamChunk,
  AiStreamRequest,
  GenSparkAccountStatus,
} from '@genoffice/ai-provider'
export { AI_PROVIDERS } from '@genoffice/ai-provider/browser'
export type { AgentToolCall, AgentToolDef } from '@genoffice/agent-core'

export type UiTheme = 'light' | 'dark' | 'system'

/** shell-wide AutoSave default; updatedAt is 0 until the user has ever set it */
export interface AutoSaveDefault {
  on: boolean
  updatedAt: number
}

/** One object an edit reaches: top-level, or a member, at any depth, of the top-level group named */
export interface ElementTarget {
  sourceId: string
  groupId?: string
}

export interface SetEffectsOp {
  slideIndex: number
  sourceId: string
  effects: SetEffectsPatch
  /** every object to change, as one undo step; without it, `sourceId` alone */
  targets?: ElementTarget[]
}

/** Effects patch for setEffects (mirrors pptx-engine's EffectsPatch): null clears an
 * effect, undefined leaves it untouched. Distances/radii in EMU (12700 per pt),
 * colors #RRGGBB or #RRGGBBAA. */
export interface SetEffectsPatch {
  /** inner = <a:innerShdw>; sx/sy/kxDeg/kyDeg/algn are the outerShdw perspective attributes */
  shadow?: {
    color: string
    blurRad: number
    dist: number
    dirDeg: number
    inner?: boolean
    sx?: number
    sy?: number
    kxDeg?: number
    kyDeg?: number
    algn?: string
    /** black written by name, as PowerPoint's shadow gallery does */
    blackAsPreset?: boolean
    /** outer shadow that turns with the shape (PowerPoint's presets); left out, it does not */
    rotWithShape?: boolean
  } | null
  /** `scheme` names the theme colour (accent1…) `color` is, written with PowerPoint's saturation */
  glow?: { color: string; radius: number; scheme?: string } | null
  /** startA/endPos/endA as 0..1 fractions, blurRad/dist in EMU; endA is 0.003 when left out */
  reflection?: {
    blurRad: number
    startA: number
    endPos: number
    dist: number
    endA?: number
  } | null
  softEdge?: number | null
  /** 3-D rotation: <a:camera prst>, rot in 60,000ths of a degree; null is the flat camera */
  camera?: {
    prst: string
    rot?: { lat: number; lon: number; rev: number }
    /** field of view, 60,000ths of a degree */
    fov?: number
  } | null
  /** null puts back the three-point rig a scene starts with */
  lightRig?: { rig: string; dir?: string; rot?: { lat: number; lon: number; rev: number } } | null
  /** Top bevel <a:bevelT>: preset name, width and height in EMU */
  bevel?: { prst: string; w?: number; h?: number } | null
  /** Bottom bevel <a:bevelB> */
  bevelBottom?: { prst: string; w?: number; h?: number } | null
  material?: string | null
  /** Depth <a:sp3d extrusionH> (EMU) */
  extrusion?: number | null
  /** a width of 0 writes the contour colour alone */
  contour?: { w: number; color: string } | null
}

/** Text Effects on the text of whole objects: run effects plus the body's transform and 3-D */
export interface TextEffectsPatch {
  shadow?: SetEffectsPatch['shadow']
  glow?: SetEffectsPatch['glow']
  reflection?: SetEffectsPatch['reflection']
  /** WordArt transform (prstTxWarp name); null removes it */
  warp?: { prst: string } | null
  camera?: SetEffectsPatch['camera']
  bevel?: SetEffectsPatch['bevel']
  /** depth of the text's 3-D body, which PowerPoint sets with a text bevel */
  extrusion?: SetEffectsPatch['extrusion']
}

export type MergeShapesMode = 'union' | 'combine' | 'fragment' | 'intersect' | 'subtract'

export interface SetTextEffectsOp {
  slideIndex: number
  targets: ElementTarget[]
  effects: TextEffectsPatch
}

export interface OpenResult {
  path: string
  slides: RenderSlide[]
  /** Slide page size in EMU */
  size: { cx: number; cy: number }
  /** Theme body default font (fallback shown in the font box when the selection has no text element) */
  defaultFont?: string
}

/** a file of the templates folder, as the New from Template gallery shows it */
export interface TemplateEntry {
  name: string
  /** the preview picture the template carries, as a data URL */
  thumbnail?: string
}

export interface DeckFileInfo {
  path: string
  sizeBytes: number
  createdMs: number
  modifiedMs: number
}

export type CustomPropertyKind = 'text' | 'number' | 'bool' | 'date'

/** File > Properties: the docProps parts by friendly key, and the file itself when it is on disk */
export interface DeckPropertiesInfo {
  core: Record<string, string>
  app: Record<string, string>
  /** `kind` is null for a stored type the dialog has no type for */
  custom: Array<{ name: string; value: string; kind: CustomPropertyKind | null }>
  /** the Content tab: fonts used, themes and a title per slide, as the deck is now */
  contents: { fonts: string[]; themes: string[]; titles: string[] }
  file: DeckFileInfo | null
}

/** a value per key; null removes the property */
export interface DeckPropertyChanges {
  core?: Record<string, string | null>
  app?: Record<string, string | null>
  custom?: Record<string, string | number | boolean | null>
  customKinds?: Record<string, CustomPropertyKind>
}

export interface ReadOnlyState {
  /** the file asks to be opened read-only (File > Always Open Read-Only) */
  recommended: boolean
  /** this session is read-only: no edit is applied */
  readOnly: boolean
  /** the recommendation has been answered in this session */
  asked: boolean
}

export type FileMoveResult =
  { ok: true; path: string } | { ok: false; error: 'missing' | 'badName' | 'exists' | 'failed' }

// ---- Chat attachments (local files fed to the agent via tools; structure copied from apps/docs) ----

/** Image attachment extensions: no text extraction; read as base64 on send and passed to the model as multimodal images with the user message */
export const ATTACHMENT_IMAGE_EXTS = new Set(['png', 'jpg', 'jpeg', 'gif', 'webp'])

export interface AttachmentMeta {
  /** Absolute local path; files never leave this machine */
  path: string
  name: string
  /** Lowercase extension, without the dot */
  ext: string
  sizeBytes: number
}

export interface AttachmentAddResult {
  accepted: AttachmentMeta[]
  /** Per-file rejection reason (too large / unsupported type / unreadable) */
  rejected: string[]
}

export interface AttachmentReadResult {
  ok: boolean
  error?: string
  name?: string
  /** Total character count of the extracted text */
  totalChars?: number
  /** The requested slice */
  text?: string
  offset?: number
}

/** Image attachment raw-byte read (multimodal input, slides:files-read-image) */
export interface AttachmentImageResult {
  ok: boolean
  /** raw base64 (without the data: prefix) */
  base64?: string
  mime?: string
  error?: string
}

/** Attachment bridge (window.desktop): same names/signatures as docs' DesktopApi attachment subset, so files-skill can be copied wholesale */
export interface DesktopFilesApi {
  /** Multi-select attachment file dialog */
  pickAttachments(): Promise<AttachmentAddResult | null>
  /** Validate dragged-in paths and return attachment metadata */
  addAttachmentPaths(paths: string[]): Promise<AttachmentAddResult>
  /** Save a clipboard-pasted image (no local path) to a temp file and add it as an attachment */
  addPastedImage(data: ArrayBuffer, ext: string): Promise<AttachmentAddResult>
  /** Read one slice of an attachment's extracted text */
  readAttachment(path: string, offset: number, maxChars: number): Promise<AttachmentReadResult>
  /** Read an image attachment as base64 for multimodal (≤5MB) */
  readAttachmentImage(path: string): Promise<AttachmentImageResult>
  /** Absolute path of a File dropped on the window (Electron webUtils) */
  getPathForFile(file: File): string
}

/** A raw op transaction from the AI batch surface (ops are validated by the registry; coordinates are document-space EMU). */
export interface ApplyTxnOp {
  ops: unknown[]
  /** atomic (default): all-or-nothing. per_op: independent, failures skip. */
  isolation?: 'atomic' | 'per_op'
  /** Validate and return the plan without touching the deck. */
  dryRun?: boolean
}

export interface ApplyTxnResult {
  applied: boolean
  dryRun?: boolean
  /** dry-run: one line per validated op */
  plan?: string[]
  failures?: Array<{ index: number; error: string }>
  /** compact journal echo: op name, target, ids minted by additive ops */
  records?: Array<{ op: string; target?: string; created?: string[]; note?: string }>
  /** full deck after a mutation (a transaction may touch any slide) */
  slides?: RenderSlide[]
}

/** The whole edit script as one atomic transaction (surface px; the main-process shim converts). */
/**
 * A run that ended without a usable reply. These never reach the chat history —
 * agent-core rolls a failed turn out of the model context, so storing it there
 * would feed it back on the next reopen. This lands in a separate log instead,
 * which is the only trace left of a model that loops or a stream that dies.
 */
export interface AiRunFailure {
  kind: 'error' | 'stopped'
  /** What was sent to the model, so the log alone explains what triggered it */
  instruction: string
  /** Whatever the model had streamed before it ended (truncated by the main process) */
  streamed: string
  error?: string
  tools?: string[]
  durationMs?: number
}

/**
 * Text edit intent (run-level rich text): replace the element's text by paragraph/run structure.
 * The editor preserves each run's independent formatting (no longer flattens the whole box to one format).
 */
export interface EditTextOp {
  slideIndex: number
  sourceId: string
  paragraphs: EditParagraph[]
  /** In-group editing: sourceId is a direct child of that group */
  groupId?: string
}

export interface UndoneTextOp extends Omit<EditTextOp, 'paragraphs'> {
  states: EditParagraph[][]
}

/**
 * Change font/size directly on a selected element (not in text-editing mode): applies to all of
 * the element's text runs (text/shape/table; like changing font on a selected shape in PowerPoint).
 */
export interface SetElementFontOp {
  slideIndex: number
  sourceIds: string[]
  fontFamily?: string
  fontSizePt?: number
  /** Grow/shrink every run relative to its own size (keyboard ⇧⌘>/⇧⌘< and ⌘]/⌘[); exclusive with fontSizePt */
  fontSizeStep?: FontSizeStep
  /** Bold/italic/underline/strike toggles (apply to all runs; selected shapes change directly without entering edit mode) */
  bold?: boolean
  italic?: boolean
  underline?: boolean
  strike?: boolean
  /** Font color #RRGGBB */
  color?: string
  /** A theme colour pick, written as a theme link; sent without `color` */
  colorScheme?: ThemeColorPick
  /** Character casing; 'none' overrides an inherited one */
  cap?: 'none' | 'small' | 'all'
  /** Character spacing in points (0 = normal, negative = condensed) */
  letterSpacingPt?: number
  /** kerning threshold in points; 0 turns kerning off */
  kernPt?: number
  /** Underline style (a:rPr u value) and colour (null = the text's own) */
  underlineStyle?: string
  underlineColor?: string | null
  strikeStyle?: 'sngStrike' | 'dblStrike'
  /** Superscript / subscript offset in percent (0 = neither) */
  baselinePct?: number
  /** East Asian face, leaving the Latin one as it is */
  eaFontFamily?: string
  /** Proofing language (a BCP 47 tag) and whether the spelling check skips the text */
  lang?: string
  noProof?: boolean
  /** children of selected groups, changed in the same undo step as `sourceIds` */
  members?: Array<Required<ElementTarget>>
  /** the one item of the real diagram in `sourceIds` the pick is for; every item when left out */
  smartArtNode?: number[]
  /** Text outline (EMU width); null removes it */
  outline?: { color?: string; widthEmu?: number } | null
  /** Text effects on every run; null removes one */
  shadow?: SetEffectsPatch['shadow']
  glow?: SetEffectsPatch['glow']
  reflection?: SetEffectsPatch['reflection']
  /** In-group editing: all sourceIds are direct children of that group */
  groupId?: string
  /** a single table in sourceIds: only these cells */
  cells?: Array<{ row: number; col: number }>
}

/**
 * Change paragraph format on a selected element (bullet/line spacing/paragraph spacing/align):
 * applies to all of the element's paragraphs (text/shape/table; like clicking bullets on a
 * selected shape in PowerPoint).
 */
export interface SetElementParagraphFormatOp {
  slideIndex: number
  sourceIds: string[]
  /** children of selected groups, changed in the same undo step as `sourceIds` */
  members?: Array<Required<ElementTarget>>
  /** a single table in sourceIds: only these cells */
  cells?: Array<{ row: number; col: number }>
  /** 'char' bullet dot / 'number' numbered / 'blip' picture / 'none' explicitly none */
  bullet?: 'char' | 'number' | 'blip' | 'none'
  /** Custom bullet character (with bullet: 'char'; defaults to '•') */
  bulletChar?: string
  /** <a:buFont> paired with the character (gallery presets carry Wingdings/Courier codes) */
  bulletFont?: string
  /** buAutoNum scheme (ST_TextAutonumberScheme) with bullet: 'number'; alone it re-schemes numbered paragraphs */
  numType?: string
  /** First number of the sequence; alone it only touches numbered paragraphs */
  startAt?: number
  /** Picture bullet source (with bullet: 'blip'); landed as a media part + slide rel */
  bulletImage?: { base64: string; ext: string }
  /** Bullet hanging indent (EMU); alone it adjusts existing bullets' indent */
  bulletHangEmu?: number
  /** Bullet size (% of text size, 100 = same); alone it only touches bulleted paragraphs */
  bulletSizePct?: number
  /** Bullet color (#RRGGBB); alone it only touches bulleted paragraphs */
  bulletColor?: string
  /** Line spacing (%, 100 = single) */
  lineSpacingPct?: number
  /** Exact line spacing (pt) */
  lineSpacingPt?: number
  /** Left indent and first-line indent (EMU; a negative first-line indent hangs) */
  marLEmu?: number
  indentEmu?: number
  /** Space before / after (pt) */
  spaceBeforePt?: number
  spaceAfterPt?: number
  align?: 'left' | 'center' | 'right' | 'justify'
  /** Paragraph base direction (false = explicit LTR) */
  rtl?: boolean
  /** Indent level increment/decrement (multi-level lists; applies to all paragraphs) */
  indentDelta?: 1 | -1
  /** In-group editing: all sourceIds are direct children of that group */
  groupId?: string
}

/** Whole-picture opacity (0..1; 1 = opaque, clears the marker). */
export interface EditPictureOpacityOp {
  slideIndex: number
  sourceId: string
  opacity: number
}

/** Slide size (EMU; 16:9=12192000×6858000, 4:3=9144000×6858000). */
export interface SetSlideSizeOp {
  cx: number
  cy: number
}

/** Switch the layout of an existing page; omitted layoutPath = reset layout (placeholder geometry restored). */
export interface SetSlideLayoutOp {
  slideIndex: number
  layoutPath?: string
}

// ── Master edit view (exception to the fidelity rule: only user-modified layout/master parts are written back) ──

export interface MasterPartItem {
  /** Path inside the zip, e.g. ppt/slideMasters/slideMaster1.xml */
  partPath: string
  kind: 'master' | 'layout'
  /** <p:cSld name> (layouts commonly "Title Slide" etc.) */
  name: string
  slide: RenderSlide
}

/** Which master the editing view is on: the slide master with its layouts, or one of the page masters */
export type MasterViewKind = 'slide' | PageMasterKind

export interface MasterEnterResult {
  view: MasterViewKind
  /** master first, its layouts after; on entry the main process has already set items[0] as the edit target */
  items: MasterPartItem[]
}

export interface NotesFramesInfo {
  frames: NotesPageFrames
  /** false when the deck has no notes master and the frames are the default master's */
  fromMaster: boolean
}

/** Show or hide one placeholder of the notes or handout master being edited */
export interface MasterSetPlaceholderOp {
  placeholder: PageMasterPlaceholder
  visible: boolean
}

export interface MasterEditTextOp {
  sourceId: string
  paragraphs: EditParagraph[]
}

export interface MasterEditTransformOp {
  sourceId: string
  xPx: number
  yPx: number
  wPx: number
  hPx: number
  rotationDeg: number
  fitWidthPx: number
  preview?: boolean
}

export interface MasterEditFillOp {
  sourceId: string
  fill: string | GradientFillSpec
}

export interface MasterEditStrokeOp {
  sourceId: string
  stroke: { color: string; widthPt: number } | null
}

export interface MasterDeleteElementOp {
  sourceId: string
}

/** Insert onto the current master/layout part; pixel coordinates like AddElementOp, the part is the session's edit target */
export interface MasterAddElementOp {
  kind: InsertKind
  xPx: number
  yPx: number
  wPx: number
  hPx: number
  fitWidthPx: number
  /** Rich-text paragraphs (a text box starts empty; shape defaults apply otherwise) */
  paragraphs?: EditParagraph[]
  /** Shape solid fill #RRGGBB */
  fillColor?: string
  /** Shape stroke (solid color + point width) */
  stroke?: { color: string; widthPt: number }
  /** Text body wrap / autofit (click-to-type text boxes) / anchor; absent = wrap="square", no autofit, top */
  bodyPr?: { wrap?: 'square' | 'none'; autoFit?: 'shrink' | 'resize'; anchor?: 'ctr' }
}

/** Find/replace: matches within runs across pages; firstOnly+elementId used by "Replace" for the current hit. */
export interface FindReplaceOp {
  find: string
  replace: string
  matchCase?: boolean
  firstOnly?: boolean
  slideIndex?: number
  elementId?: string
}

/**
 * Special value 'textbox' = plain text box; anything else is any OOXML preset geometry name
 * (rect/roundRect/ellipse/triangle/star5/rightArrow/chevron…).
 */
export type InsertKind = 'textbox' | (string & {})

/** Add-element intent: pixel coordinates (relative to the fitWidth viewport); the main process converts back to EMU. */
/** Where the text holding an equation is, when it is not a shape of the slide itself */
export interface EquationPlace {
  /** sourceId is a member of this group */
  groupId?: string
  /** sourceId is a table, the text is this cell's */
  cell?: { row: number; col: number }
}

export interface InsertEquationOp {
  slideIndex: number
  latex: string
  xPx: number
  yPx: number
  wPx: number
  hPx: number
  fitWidthPx: number
}

export interface AddElementOp {
  slideIndex: number
  kind: InsertKind
  xPx: number
  yPx: number
  wPx: number
  hPx: number
  fitWidthPx: number
  /** Initial text (split into paragraphs by \n; mutually exclusive with paragraphs) */
  text?: string
  /** Rich-text paragraphs (takes precedence over text) */
  paragraphs?: EditParagraph[]
  /** Shape solid fill #RRGGBB */
  fillColor?: string
  /** Shape stroke (solid color + point width) */
  stroke?: { color: string; widthPt: number }
  /** Text body wrap / autofit (click-to-type text boxes) / anchor; absent = wrap="square", no autofit, top */
  bodyPr?: { wrap?: 'square' | 'none'; autoFit?: 'shrink' | 'resize'; anchor?: 'ctr' }
}

export interface DeleteElementOp {
  slideIndex: number
  sourceId: string
}

/** Delete a whole selection as one undo step; ids missing from the slide are skipped. */
export interface DeleteElementsOp {
  slideIndex: number
  sourceIds: string[]
  /** the ids are members of this top-level group, at any depth */
  groupId?: string
}

/** Mirror an element across its own axis (a:xfrm flipH/flipV); toggles the current value. */
export interface FlipElementOp {
  slideIndex: number
  sourceIds: string[]
  axis: 'h' | 'v'
  /** In-group editing: sourceIds are direct children of that group */
  groupId?: string
}

/** Fill edit: solid color value #RRGGBB or 'none'. */
/** Gradient fill (UI two colors + direction; radial=radial) */
export interface GradientFillSpec {
  gradient: {
    from: string
    to: string
    /** Full stop list (overrides from/to when present); colors may carry #RRGGBBAA alpha */
    stops?: Array<{ pos: number; color: string }>
    angleDeg?: number
    /** Legacy alias for path: 'circle' */
    radial?: boolean
    /** Path gradient kind (PPT: radial/rectangular/path); linear when absent */
    path?: 'circle' | 'rect' | 'shape'
    /** Path gradient focus point (0..1 fractions; default center 0.5/0.5) */
    center?: { x: number; y: number }
  }
}

/** A theme colour fill; `hex` is the shade it shows, for what cannot hold a link */
export type SchemeFillSpec = ThemeColorPick & { hex: string }

export interface EditFillOp {
  slideIndex: number
  sourceId: string
  /** 'none' | #RRGGBB(AA, optional alpha) | gradient | theme colour */
  fill: string | GradientFillSpec | SchemeFillSpec
  /** In-group editing: sourceId is a direct child of that group */
  groupId?: string
  /** the one item of a real diagram the pick is for; every item when left out */
  smartArtNode?: number[]
  /** One pick with the edit before it: undo takes back both */
  sameStep?: boolean
}

/**
 * Picture/texture fill: the main process shows the system image picker once and
 * applies the pick to every target (one media part, one rel per slide).
 * mode 'tile' = texture-style repeat at natural size, 'stretch' = fit bounds.
 */
export interface EditFillImageOp {
  slideIndex: number
  targets: Array<{ sourceId: string; groupId?: string }>
  mode: 'stretch' | 'tile'
  /** Inline image bytes (bundled texture presets); when set, no picker dialog is shown */
  source?: { base64: string; ext: string }
}

/** Stroke edit: null = no stroke; widthPt is the line width (points); dash is an OOXML prstDash
 * preset ('solid' clears it, undefined keeps the file's value); cap/join/compound likewise keep
 * the file's bytes when undefined. color may carry alpha (#RRGGBBAA) for line transparency;
 * gradient turns the line into a gradient line (color then only feeds fallbacks). */
export interface EditStrokeOp {
  slideIndex: number
  sourceId: string
  stroke: {
    color: string
    widthPt: number
    dash?: string
    cap?: 'flat' | 'rnd' | 'sq'
    join?: 'round' | 'bevel' | 'miter'
    compound?: 'sng' | 'dbl' | 'thickThin' | 'thinThick' | 'tri'
    gradient?: { stops: Array<{ pos: number; color: string }>; angleDeg: number }
  } | null
  /** In-group editing: sourceId is a direct child of that group */
  groupId?: string
  /** the one item of a real diagram the pick is for; every item when left out */
  smartArtNode?: number[]
  /** One pick with the edit before it: undo takes back both */
  sameStep?: boolean
}

/**
 * Page background edit; slideIndex=-1 applies to all pages.
 * - solid/gradient: explicit fill
 * - image: pick=true opens the system picker; pick=false reuses the current
 *   image background of sourceSlideIndex (e.g. "apply to all" after picking)
 * - reset: drop the slide's own <p:bg> (falls back to layout/master)
 * - hideGraphics: toggle <p:sld showMasterSp> (hide master/layout decorations)
 */
export type EditBackgroundOp = {
  slideIndex: number
  fitWidthPx: number
} & (
  | { kind: 'solid'; color: string }
  | { kind: 'gradient'; from: string; to: string; angleDeg?: number; radial?: boolean }
  | { kind: 'image'; mode: 'stretch' | 'tile'; pick?: boolean; sourceSlideIndex?: number }
  | { kind: 'reset' }
  | { kind: 'hideGraphics'; hidden: boolean }
)

/** Copy the selected elements to the in-app clipboard (any type, including tables/charts/groups). */
export interface CopyElementsOp {
  slideIndex: number
  sourceIds: string[]
  /** the ids are members of this top-level group, at any depth */
  groupId?: string
  /** Renderer-generated token tying a delayed PNG export to this copy. */
  clipboardToken?: string
  /** The copy backs a cut: the originals are being removed, so pasting back onto the source page lands in place. */
  cut?: boolean
}

/** Paste clipboard elements onto the given page (pastes land at the source position; occupied spots cascade the offset). */
export interface PasteElementsOp {
  slideIndex: number
  fitWidthPx: number
}

/** `groupId`: the duplicated elements are members of this top-level group (its id after the reparse) */
export interface PastedElements {
  slide: RenderSlide
  sourceIds: string[]
  groupId?: string
}

/** Duplicate elements in place (⌘D / Option+drag copy): bypasses the app clipboard; the caller supplies the offset. */
export interface DuplicateElementsOp {
  slideIndex: number
  sourceIds: string[]
  dxPx: number
  dyPx: number
  fitWidthPx: number
  /** the ids are members of this top-level group, at any depth; the copies join their groups */
  groupId?: string
}

/**
 * Freehand ink stroke commit: one transparent PNG picture element per stroke. The pixel box is
 * the stroke's bounding box relative to the fitWidth viewport; payload is the editor's vector
 * points as JSON (written into cNvPr descr, erasable after reopening).
 */
export interface AddInkOp {
  slideIndex: number
  /** base64 of the transparent PNG (without the data: prefix) */
  base64: string
  xPx: number
  yPx: number
  wPx: number
  hPx: number
  fitWidthPx: number
  payload: string
}

/** Insert a table: pixel box + row/column counts; the main process converts back to EMU. */
export interface AddTableOp {
  slideIndex: number
  rows: number
  cols: number
  xPx: number
  yPx: number
  wPx: number
  hPx: number
  /** Fixed per-row height (EMU); when set the frame is rows x this tall and hPx is ignored */
  rowHeightEmu?: number
  fitWidthPx: number
}

/**
 * Apply a theme (Design tab theme gallery): rewrite the color/font scheme in the package's
 * theme*.xml (scheme-referenced colors follow, explicit ones stay); the main process reparses and sends back the full RenderSlide set.
 */
export interface ApplyThemeOp {
  /** Theme name (written into clrScheme name) */
  name: string
  /** dk1/lt1/dk2/lt2/accent1..6/hlink/folHlink -> #RRGGBB */
  colors: Record<string, string>
  majorFont?: string
  minorFont?: string
  fitWidthPx: number
}

/** Design > Variants: the theme's colour scheme alone, fonts and layouts as they are */
export interface SetThemeColorsOp {
  name: string
  /** dk1/lt1/dk2/lt2/accent1..6/hlink/folHlink -> RRGGBB */
  colors: Record<string, string>
  fitWidthPx: number
}

export interface ReplaceFontOp {
  from: string
  to: string
  fitWidthPx: number
}

/** Slide Show > Set Up Show, as the deck's show properties store it */
export interface ShowSetup {
  loop: boolean
  showNarration: boolean
  showAnimation: boolean
  useTimings: boolean
  /** 1-based first and last slide to play; null plays all, or the custom show */
  range: { start: number; end: number } | null
  /** id of the custom show to play */
  customShow: number | null
  type: 'speaker' | 'window' | 'kiosk'
}

/** A custom show as the deck's presentation part lists it */
export interface StoredCustomShow {
  id: number
  name: string
  /** slide indexes in play order */
  slideIndexes: number[]
}

export type TransitionKind = SlideTransitionKind

/** The choice a transition is set to (Transitions > Effect Options). */
export type TransitionVariant = SlideTransitionVariant

/** Everything the Transitions tab and the show read about one slide's transition. */
export interface TransitionInfo {
  kind: TransitionKind
  /** null when the kind has no choices, or the file has one the app does not list */
  variant: TransitionVariant | null
  /** ms; null when the file leaves it to the effect */
  durationMs: number | null
  advanceOnClick: boolean
  advanceMs: number | null
  /** the sound the slide change starts; left out, none */
  sound?: TransitionSound
}

/** Transitions > Sound: a WAV kept in the deck, or PowerPoint's Stop Previous Sound. */
export type TransitionSound =
  { kind: 'none' } | { kind: 'stop' } | { kind: 'file'; name: string; loop: boolean }

export interface SetTransitionSoundOp {
  slideIndex: number
  /** left out when only `loop` changes */
  sound?: 'none' | 'stop' | { name: string; wavBase64: string }
  /** Loop Until Next Sound, on the sound the slide has */
  loop?: boolean
}

// ── Shape animations (the "Animations" tab) ──────────────────────────

/** Reveal direction for the directional effects. 'bottom' reveals upward (default); the corners are fly only. */
export type AnimDirection =
  'top' | 'bottom' | 'left' | 'right' | 'topLeft' | 'topRight' | 'bottomLeft' | 'bottomRight'

export type AnimEffectKind =
  | 'appear'
  | 'fade'
  | 'flyIn'
  | 'wipe'
  /** Write-compatible alias for wipe with direction 'top' (the same preset subtype). */
  | 'wipeDown'
  | 'splitIn'
  | 'bounce'
  | 'flipIn'
  | 'zoom' // entrance
  | 'pulse'
  | 'spin'
  | 'grow'
  | 'teeter' // emphasis
  | 'disappear'
  | 'fadeOut'
  | 'flyOut'
  | 'wipeOut'
  | 'shrink'
  | 'zoomOut' // exit
  | 'motionPath' // motion path (move along a path)
  | 'mediaPlay'
  | 'mediaPause'
  | 'mediaStop' // media commands on a video/audio shape
  // the rest of PowerPoint's galleries, each written and played from its own behaviours
  | AnimPresetKind

export type AnimTrigger = 'onClick' | 'withPrev' | 'afterPrev'

/** One animation (list order = play order); sourceId locates the target element. */
export interface AnimationItem {
  sourceId: string
  /** the target is a member of this top-level group, at any depth (`sourceId` is the member's id) */
  groupId?: string
  /**
   * The effect plays on these shapes of the diagram `sourceId` is, not on the whole of it
   * (filled by the main process from the kept effect; none for a part with no shape)
   */
  partIds?: string[]
  /** The sound the effect plays as it starts: its relationship id on the slide (filled by the main process) */
  sound?: string
  /** Target element display name (shown in the animation pane, filled by the main process) */
  targetName: string
  effect: AnimEffectKind
  trigger: AnimTrigger
  durationMs: number
  delayMs: number
  /** Path when effect='motionPath' (SVG subset M/L/C/Z, coordinates 0..1 relative to slide width/height) */
  motionPath?: string
  /** PowerPoint's preset path the effect is (its presetID), while motionPath is still that preset's */
  pathPreset?: number
  /** Effect Options > Origin > Locked: the path stays where it is on the slide when its object moves */
  pathLocked?: boolean
  /** Wipe/fly direction (enters only when the engine models one); the player reads it
   *  so a top wipe does not play bottom-up. Defaults per effect when absent. */
  direction?: AnimDirection
  /** Effect Options off their default, as the engine names them ('vertical', 'out+box') */
  variant?: string
  /** Per-paragraph animation: 0-based paragraph number; default = the whole shape */
  paragraph?: number
  /** Trigger > On Click of: the object whose click plays the effect, outside the slide's own order */
  triggerId?: string
  /** the top-level group that object is a member of */
  triggerGroupId?: string
  /** that object's name (filled by the main process) */
  triggerName?: string
  /**
   * The effect's own XML, for one the file wrote differently from what `effect` writes:
   * it is saved back as it came and played from its behaviours. Whatever changes the
   * effect itself (another target, length, direction, paragraph) drops it.
   */
  presetXml?: string
  /** The theme colours an effect that names one plays with (slot -> RRGGBB) */
  schemeColors?: Record<string, string>
  /** Letters or words of the target's text, for an effect built by letter or by word (filled by the main process) */
  buildUnits?: number
  /** Intervals from the first piece's start to the last one's, when not one per piece (filled by the main process) */
  buildSteps?: number
  /** The target of a built effect draws a fill or a line of its own (filled by the main process) */
  buildBody?: boolean
  /** The target's text laid out in the font styles the effect passes through (filled by the main process) */
  textVariants?: AnimTextVariant[]
}

/** A text laid out again with a font style an effect gives it: the lines as they then break. */
export interface AnimTextVariant {
  bold?: boolean
  italic?: boolean
  font?: string
  /** The font size as a multiple of the text's own */
  size: number
  lines: TextLine[]
}

/** Element pairing key for Morph transitions: cNvPr id / name are stable across pages; sourceId is per-page temporary. */
export interface ShapeKey {
  sourceId: string
  spid: number | null
  name: string
}

export type NativeClipboardOp = 'cut' | 'copy' | 'paste' | 'pasteAndMatchStyle'

export interface ClipboardContents {
  /** 'slide' and 'elements' mean the last copy was made in this app */
  source: 'slide' | 'elements' | 'external'
  image: boolean
  text: boolean
}

/** Overwrite-set the whole page's animation list (add/remove/reorder/param changes all use this). */
export interface SetAnimationsOp {
  slideIndex: number
  items: Array<Omit<AnimationItem, 'targetName' | 'triggerName'>>
}

/** Set the transition effect; slideIndex=-1 applies to all pages. */
export interface SetTransitionOp {
  slideIndex: number
  kind: TransitionKind
  variant?: TransitionVariant
}

/** Change parts of the transition a slide already has; keys left out stay. advanceMs null clears the timed advance. */
export interface SetTransitionOptionsOp {
  slideIndex: number
  variant?: TransitionVariant
  durationMs?: number
  advanceOnClick?: boolean
  advanceMs?: number | null
}

/** Batch-write each page's auto-advance time (<p:transition advTm>, ms; ms=null clears). Used by rehearsal timing save. */
export interface SetAdvanceTimesOp {
  times: Array<{ slideIndex: number; ms: number | null }>
}

/** What the show needs to play a slide by itself: its saved advance time and its narration. */
export interface ShowTiming {
  advanceMs: number | null
  /** Element ids of the slide's recorded narration pictures, hidden during the show */
  narrationIds: string[]
  /** Ids of the objects, group members included, a Play, Pause or Stop in the slide's timing names */
  mediaCallIds?: string[]
  /** false when the slide's "On Mouse Click" is off; left out, a click moves on */
  advanceOnClick?: boolean
  /** direction and duration the slide's transition is set to; left out, the kind's own */
  transition?: Pick<TransitionInfo, 'variant' | 'durationMs'>
  /** the sound the slide change starts or stops; left out, none */
  sound?: TransitionSound
}

/** One sentence of a slide's narration script, its object named by element id. */
export interface NarrationSentenceView {
  text: string
  /** How it is pronounced, when the written form would be read wrong */
  say?: string
  /** Where it plays in the slide's narration */
  startMs?: number
  endMs?: number
  /** The narration does not say this sentence as it stands */
  stale: boolean
  sourceId?: string
  targetName?: string
  paragraph?: number
  action?: 'appear' | 'highlight'
  /** The other objects of a sentence about several at once */
  also?: Array<{ sourceId: string; targetName?: string; paragraph?: number }>
}

export interface NarrationView {
  sentences: NarrationSentenceView[]
  voice?: string
  language?: string
  speed?: number
  /** false: the sentences are the speaker notes, no script is stored yet */
  stored: boolean
  /** Length of the slide's narration; null without one */
  audioMs: number | null
  /** The narration says the whole script */
  voiced: boolean
}

export interface NarrationOverview {
  sentences: number
  stale: number
  audioMs: number | null
}

export interface NarrationEdit {
  slideIndex: number
  /** How the talk is spoken, when it was written with one; left out, the slide keeps its own */
  tone?: string
  /** The language the sentences are written in (a code such as en); left out, the script keeps its own */
  language?: string
  /** null removes the script */
  sentences: Array<
    Pick<NarrationSentenceView, 'text' | 'say' | 'sourceId' | 'paragraph' | 'action' | 'also'>
  > | null
}

export interface FilmSpeechOp {
  /** The texts to speak: each scene's lines as one */
  lines: string[]
  /** A voice id of the narration voices; left out for the service's own */
  voice?: string
  language?: string
  speed?: number
}

export interface FilmSpeechResult {
  /** One MP3 for each of `lines`; null where one could not be spoken */
  clips: (Uint8Array | null)[]
}

export interface FilmPictureOp {
  prompt: string
  aspectRatio?: string
  /** The subject alone on a transparent ground */
  cutout?: boolean
  /** The picture it has to match: an http(s) URL of a made picture, or a deck picture as a data: URL */
  reference?: string
}

export interface FilmPictureResult {
  bytes?: Uint8Array
  mime?: string
  /** Where the picture can be fetched again, to make another that matches it */
  url?: string
  error?: string
}

export interface NarrationVoiceOp {
  slideIndexes: number[]
  /** '' is the service's default voice; left out, each script keeps its own */
  voice?: string
  language?: string
  speed?: number
  /** Voice every sentence again, changed or not */
  all?: boolean
  /** Sentences (by place in the script) voiced again whether changed or not; one slide only */
  only?: number[]
  /** The voice of a script that names none */
  fallbackVoice?: string
}

export interface NarrationVoiceResult {
  /** The whole deck after the narration was written; null when nothing was */
  slides: RenderSlide[] | null
  /** Sentences sent to the voice service */
  voiced: number
  /** 'signin', 'busy', 'cancelled', 'ownvoice' (the user has no voice of their own), or the service's message */
  error?: string
}

export interface NarrationProgress {
  slideIndex: number
  done: number
  total: number
  /** The slide's place among those being voiced, from 1 */
  slide: number
  slides: number
}

/**
 * Whether the user has a voice of their own to narrate in. `lost`: it has to be recorded
 * again; `unavailable`: there is none and nowhere to record one (the app runs on its own).
 */
export type NarrationOwnVoice = 'none' | 'ready' | 'lost' | 'unavailable'

export interface NarrationVoice {
  id: string
  name: string
  gender: string
  language: string
}

/** Slide Show > Record: each recorded slide's narration (16-bit WAV) and time on screen. */
export interface SaveRecordingOp {
  slides: Array<{ slideIndex: number; wavBase64: string; durationMs: number; advanceMs: number }>
}

// ── Section management ────────────────────────────────────────────────

/** Add a section before slide atSlideIndex (the section covers this page to the end of its containing section). */
export interface AddSectionOp {
  atSlideIndex: number
  name: string
}

export interface RenameSectionOp {
  id: string
  name: string
}

/** Delete a section but keep its slides (pages merge into the adjacent section). */
export interface RemoveSectionOp {
  id: string
}

/** Remove a section together with its slides; id null = the unsectioned lead group. */
export interface RemoveSectionSlidesOp {
  id: string | null
}

/** Move a whole section up/down (swapping together with its slides). */
export interface MoveSectionOp {
  id: string
  dir: 'up' | 'down'
}

/** Drag to reorder slides: move slide fromIndex to toIndex (the landing index after remove-then-insert). */
export interface MoveSlideOp {
  fromIndex: number
  toIndex: number
}

/** Hide/unhide a slide (writes <p:sld show="0">, skipped during the show). */
export interface SetSlideHiddenOp {
  slideIndex: number
  hidden: boolean
}

/** Hide/unhide a whole thumbnail selection as one undo step. */
export interface SetSlidesHiddenOp {
  slideIndexes: number[]
  hidden: boolean
}

/** Delete a thumbnail selection as one undo step (refused when nothing would remain). */
export interface DeleteSlidesOp {
  slideIndexes: number[]
}

/** Duplicate a thumbnail selection; the copies land in order after the last selected slide (PowerPoint). */
export interface DuplicateSlidesOp {
  slideIndexes: number[]
  fitWidthPx: number
}

/** Drag-reorder a thumbnail selection: the slides land as a block at gap insertAt (0..slides.length in the pre-move order). */
export interface MoveSlidesOp {
  slideIndexes: number[]
  insertAt: number
}

/** Copy slides onto the app-wide slide clipboard; pngs (one per slide) feed 'picture'-mode pastes. */
export interface CopySlidesOp {
  slideIndexes: number[]
  pngs?: string[]
}

/** Duplicate a page: copy slide sourceIndex and insert after it; clearText empties text yielding a layout-preserving blank page. */
export interface AddSlideOp {
  sourceIndex: number
  clearText?: boolean
  fitWidthPx: number
}

/**
 * Slide paste modes, mirroring PowerPoint's paste options:
 * 'theme' (default) re-binds the slide to a destination layout, 'source' imports
 * the source layout→master→theme chain, 'picture' drops a rendering of the page
 * onto the anchor slide as a picture element.
 */
export type PasteSlideMode = 'theme' | 'source' | 'picture'

/** Paste the copied slide after slideIndex (-1 = at the front). */
export interface PasteSlideOp {
  afterIndex: number
  fitWidthPx: number
  mode?: PasteSlideMode
}

/** Redo the immediately preceding slide paste with another mode (paste-options floater). */
export interface RepasteSlideOp {
  mode: PasteSlideMode
  fitWidthPx: number
}

/** Partial render update; order includes every part path, slides only changed pages. */
export interface SlideUpdate {
  order: string[]
  slides: RenderSlide[]
}

export interface DeckChange {
  slides: RenderSlide[]
  size: { cx: number; cy: number }
  /** Present for a partial update; omitted for a full resync. */
  order?: string[]
}

/** A deck opened beside the session to take slides from (no slides: it could not be read) */
export interface ReuseSource {
  path: string
  slides: RenderSlide[]
}

export interface ReuseInsertOp {
  /** indexes into the source deck, in the order they are inserted */
  slideIndexes: number[]
  afterIndex: number
  fitWidthPx: number
  /** bring the source layout, master and theme along instead of taking this deck's */
  keepSource: boolean
}

export interface ImportOutlineOp {
  afterIndex: number
  fitWidthPx: number
}

export type ImportOutlineResult = PasteSlideResult | { error: 'unreadable' | 'empty' }

export interface PasteSlideResult extends SlideUpdate {
  /** First pasted slide ('picture': the anchor slide the bitmaps landed on) */
  index: number
  /** Slides inserted ('picture': 0) */
  count: number
  /** 'picture' mode: the placed picture elements */
  sourceIds?: string[]
}

/** New blank page: inserted after slide sourceIndex, reusing its layout (background/decoration), content empty. */
export interface AddBlankSlideOp {
  sourceIndex: number
  fitWidthPx: number
  /** Land the new slide before sourceIndex instead of after (insert at position 0) */
  before?: boolean
}

/** New blank page (with a specific layout): inserted after slide sourceIndex, rels pointing at layoutPath. */
export interface AddSlideWithLayoutOp {
  sourceIndex: number
  /** Layout path inside the zip, e.g. 'ppt/slideLayouts/slideLayout3.xml' */
  layoutPath: string
  fitWidthPx: number
}

/** Query the pptx's slideLayout list (for the new-slide dropdown panel). */
export interface GetLayoutsResult {
  layouts: Array<{
    /** Zip path; 'builtin:<key>' = built-in standard layout, injected into the package on first use */
    path: string
    name: string
    layoutType: string
    /** Placeholder summary (type/idx/geometry) */
    placeholders: Array<{
      type: string
      idx: string
      x: number
      y: number
      cx: number
      cy: number
      hint: string
    }>
  }>
  /** Slide size (EMU), for normalizing the placeholder previews */
  size: { cx: number; cy: number }
}

/** Element z-order adjustment (elements order = spTree order). */
export type ReorderDirection = 'front' | 'back' | 'forward' | 'backward'
export interface ReorderElementOp {
  slideIndex: number
  sourceId: string
  dir: ReorderDirection
}

/** One row of the Selection Pane: a top-level object of a slide, frontmost first. */
export interface SlideObjectRow {
  /** the render node's sourceId; a hidden object has no node */
  sourceId: string
  name: string
  hidden: boolean
  kind: string
  locked: boolean
  /** what the object keeps when an edit re-reads the slide and renews `sourceId` */
  key?: string
  /** a group's members, frontmost first */
  children?: SlideObjectChildRow[]
}
/** A member of a group in the Selection Pane, frontmost first among the members of its group */
export interface SlideObjectChildRow {
  /** the render node's sourceId; a hidden member has no node and takes `nv:<nvId>` */
  sourceId: string
  /** the `id` of the member's `<p:cNvPr>`: what names it to `editGroupMember` */
  nvId: string
  name: string
  kind: string
  hidden: boolean
  locked: boolean
  children?: SlideObjectChildRow[]
}
/**
 * Members of a top-level group renamed, hidden, locked or moved among the members of
 * their own group (`to`: the place there, 0 = back), as one undo step. Each of `members`
 * is a sourceId or an nvId.
 */
export interface EditGroupMemberOp {
  slideIndex: number
  groupId: string
  members: string[]
  edit: { name: string } | { hidden: boolean } | { locked: boolean } | { to: number }
}
export interface SetObjectsLockedOp {
  slideIndex: number
  sourceIds: string[]
  locked: boolean
  /** Size > Lock aspect ratio rather than Lock */
  aspect?: boolean
}
/** Moves one top-level object to a place in the stacking order (0 = back) */
export interface MoveObjectOp {
  slideIndex: number
  sourceId: string
  toIndex: number
}
/** A whole new stacking order for the slide, back to front; every top-level object once */
export interface SetObjectOrderOp {
  slideIndex: number
  sourceIds: string[]
}
/** A drawing guide: `v` runs top to bottom; `pos` is the fraction of the slide's width or height */
export interface ViewGuide {
  axis: 'v' | 'h'
  pos: number
  /** the guide's own XML in the file (its colour), carried back unchanged */
  inner?: string
  /** `#RRGGBB` when the file names a plain colour; sent back changed, it becomes the guide's colour */
  color?: string
  /** false for a guide the file does not mark as drawn by hand; carried back unchanged */
  userDrawn?: boolean
}
/** Grid and Guides as the file keeps them */
export interface DeckViewSettings {
  /** what a file written with the flag says; null when it has none and the app's own choice holds */
  showGuides: boolean | null
  snapToGrid: boolean
  /** the grid spacing as a fraction of the slide's width */
  gridSpacing: number
  /** the same spacing in EMU, for the Grid Options dialog */
  gridSpacingEmu: number
  guides: ViewGuide[] | null
}
export interface SetViewSettingsOp {
  snapToGrid?: boolean
  gridSpacingEmu?: number
  guides?: ViewGuide[]
}
/** the guides a slide shows from its layout and its master, or a layout from its master; not editable there */
export interface InheritedGuides {
  layout: ViewGuide[]
  master: ViewGuide[]
}
export interface SetObjectsHiddenOp {
  slideIndex: number
  sourceIds: string[]
  hidden: boolean
}
export interface RenameObjectOp {
  slideIndex: number
  sourceId: string
  name: string
}
export type { PictureFormatPatch }
/** Corrections, Color, Picture Styles and Reset Picture on the Picture Format tab */
export interface FormatPictureOp {
  slideIndex: number
  sourceId: string
  patch: PictureFormatPatch
  /** the renderer could not measure the image: `patch.size` takes its height from the image part */
  sizeFromImage?: boolean
  /** every picture the pick reaches (default: `sourceId` alone), each with its own baked image */
  targets?: Array<
    ElementTarget & {
      baked?: { base64: string; ext: string }
      imageEffects?: PictureFormatPatch['imageEffects']
    }
  >
}
export interface PictureTargetRef {
  slideIndex: number
  sourceId: string
  groupId?: string
}
export type PictureImageEffects = NonNullable<PictureFormatPatch['imageEffects']>
/** Compress Pictures: `sourceIds` limits it to those pictures of `slideIndex`; `ppi` null keeps the resolution */
export interface CompressPicturesOp {
  slideIndex: number
  sourceIds?: string[]
  ppi: number | null
  deleteCropped: boolean
  /** Use Original Quality: a rewritten JPEG is stored at the highest quality */
  original?: boolean
}
export interface SetAltTextOp {
  slideIndex: number
  sourceId: string
  text: string
}

/** Table cell text edit: row/col are the model coordinates carried by the render node's cells. */
export interface EditTableCellOp {
  slideIndex: number
  sourceId: string
  row: number
  col: number
  /** every cell given the paragraphs in one step; `row`/`col` are ignored when set */
  cells?: Array<{ row: number; col: number }>
  paragraphs: EditParagraph[]
}

/** Table row/column insert/delete; index is the row/column number (tc index), before=true inserts before it. */
export interface TableStructureIpcOp {
  slideIndex: number
  sourceId: string
  kind: 'insert-row' | 'delete-row' | 'insert-col' | 'delete-col'
  index: number
  before?: boolean
  /** how many rows or columns: deleted from `index` on, or inserted beside it (default 1) */
  count?: number
}

/** Merge/split cells (row/col are model coordinates; col is the tc index). */
export interface TableMergeIpcOp {
  slideIndex: number
  sourceId: string
  kind: 'merge-right' | 'merge-down' | 'merge-range' | 'split'
  row: number
  col: number
  /** merge-range: the opposite corner of the rectangle */
  row2?: number
  col2?: number
  /** split: how many columns and rows each cell becomes; left out, a merged cell goes back to its grid cells */
  cols?: number
  rows?: number
  /** split with counts: every cell given; `row`/`col` are ignored when set */
  cells?: Array<{ row: number; col: number }>
}

/** Drag-resize column width (pixel value; the main process converts back to EMU). */
export interface SetTableColWidthOp {
  slideIndex: number
  sourceId: string
  col: number
  /** every column given the same width in one step; `col` is ignored when set */
  cols?: number[]
  wPx: number
  fitWidthPx: number
}

/** Drag-resize row height (pixel value; the main process converts back to EMU). */
export interface SetTableRowHeightOp {
  slideIndex: number
  sourceId: string
  row: number
  /** every row given the same height in one step; `row` is ignored when set */
  rows?: number[]
  hPx: number
  fitWidthPx: number
}

/** Rows or columns `from`..`to` (inclusive) share their total size equally. */
export interface DistributeTableOp {
  slideIndex: number
  sourceId: string
  axis: 'rows' | 'cols'
  from: number
  to: number
}

/** Cell margins in EMU on the cells given; null = PowerPoint's default margins. */
export interface SetTableCellMarginsOp {
  slideIndex: number
  sourceId: string
  cells: Array<{ row: number; col: number }>
  /** a side left out keeps what each cell has */
  margins: Partial<Record<'l' | 'r' | 't' | 'b', number>> | null
}

export type TextVert = 'horz' | 'eaVert' | 'vert' | 'vert270' | 'wordArtVert'

/** Text direction of the cells given. */
export interface SetTableCellVertOp {
  slideIndex: number
  sourceId: string
  cells: Array<{ row: number; col: number }>
  vert: TextVert
}

/** Vertical alignment of cell text. */
export interface SetTableCellAnchorOp {
  slideIndex: number
  sourceId: string
  row: number
  col: number
  /** every cell given the anchor in one step; `row`/`col` are ignored when set */
  cells?: Array<{ row: number; col: number }>
  anchor: 'top' | 'middle' | 'bottom'
  /** the text block centred across the cell as well; left out, that is not touched */
  centered?: boolean
}

/** Picture crop edit: a null srcRect resets to the full image. */
export interface EditPictureSrcRectOp {
  slideIndex: number
  sourceId: string
  /** the group the picture is a member of: its frame then changes by `frame`, not `boxPx` */
  groupId?: string
  /** a member's new frame in its own axes: left and top edges and size, as fractions of the present frame */
  frame?: { l: number; t: number; w: number; h: number }
  /** Crop ratio per edge 0..1; null = remove the crop (full image) */
  srcRect: { l: number; t: number; r: number; b: number } | null
  /** Crop confirm also shrinks the element frame to the on-screen crop frame; applied
   * in the same undo step so one undo restores both frame and crop. Px relative to
   * the fitWidthPx viewport (rotation is left unchanged). Requires fitWidthPx. */
  boxPx?: { x: number; y: number; w: number; h: number }
  fitWidthPx?: number
}

/** The crop of several pictures of one slide, as one undo step. */
export interface EditPictureSrcRectsOp {
  slideIndex: number
  fitWidthPx: number
  items: Array<Pick<EditPictureSrcRectOp, 'sourceId' | 'groupId' | 'frame' | 'srcRect' | 'boxPx'>>
}

/** Group elements: merge ≥2 editable elements into one group. */
export interface GroupElementsOp {
  slideIndex: number
  /** Ids of the elements to group (≥2, all must be text/shape/picture) */
  sourceIds: string[]
}

/** Ungroup: promote the group's children to top-level slide elements. */
export interface UngroupElementOp {
  slideIndex: number
  /** Group element id */
  sourceId: string
}

/**
 * Batch geometry transform (multi-element position ops like align/distribute).
 * Each item is equivalent to an independent editTransform; only positions update, size/rotation unchanged.
 */
export interface BatchEditTransformOp {
  slideIndex: number
  fitWidthPx: number
  items: Array<{
    sourceId: string
    xPx: number
    yPx: number
    wPx: number
    hPx: number
    rotationDeg: number
  }>
}

/** Geometry transform intent: move/resize/rotate. */
export interface EditTransformOp {
  slideIndex: number
  sourceId: string
  /** In-group editing: sourceId is a direct child of that group; the pixel box is in group-local coordinates */
  groupId?: string
  /** Target pixel box (relative to the current fitWidth viewport) + viewport width; the main process converts back to EMU. */
  xPx: number
  yPx: number
  wPx: number
  hPx: number
  rotationDeg: number
  /** Mirror state committed by dragging a resize handle through the opposite edge */
  flipH?: boolean
  flipV?: boolean
  fitWidthPx: number
  /**
   * Live preview during drag (text reflows to the new box width in real
   * time): the first preview of a gesture pushes one undo snapshot; later previews
   * and the final commit (preview omitted/false) push nothing — a whole drag takes one undo step.
   */
  preview?: boolean
}

/**
 * Several editTransform commits as one undo step (arrow-key nudge, multi-rotate, multi-resize).
 * Each item follows EditTransformOp exactly (group-local boxes, table grid resize).
 */
export interface EditTransformMultiOp {
  slideIndex: number
  fitWidthPx: number
  /** A frame of a selection being sized by its handles; same undo contract as EditTransformOp.preview */
  preview?: boolean
  items: Array<{
    sourceId: string
    groupId?: string
    xPx: number
    yPx: number
    wPx: number
    hPx: number
    rotationDeg: number
  }>
}

/**
 * Connector endpoint edit: new endpoint positions in viewport px,
 * plus optional attachment changes for either end (undefined = keep the current
 * attachment, null = detach, object = attach to targetId's connection point idx
 * — 0 top, 1 left, 2 bottom, 3 right).
 */
/** Edit Points commit: freeform path in box-local px (w/h = the element box), converted to EMU in main. */
export interface SetShapeGeometryOp {
  slideIndex: number
  sourceId: string
  pathPx: { w: number; h: number; cmds: CustGeomPathCmd[] }
  fitWidthPx: number
  groupId?: string
  preview?: boolean
}

export interface EditConnectorEndpointsOp {
  slideIndex: number
  sourceId: string
  x1Px: number
  y1Px: number
  x2Px: number
  y2Px: number
  fitWidthPx: number
  start?: { targetId: string; idx: number } | null
  end?: { targetId: string; idx: number } | null
}

/** Overwrite-write speaker notes (\n splits paragraphs). */
export interface SetNotesOp {
  slideIndex: number
  text: string
}

/** Add a comment (the author is the system username fetched by the main process). */
export interface AddCommentOp {
  slideIndex: number
  text: string
}

/** Delete a comment: uniquely located by (authorId, idx). */
export interface DeleteCommentOp {
  slideIndex: number
  authorId: number
  idx: number
}

// ── New insert capabilities (charts / SmartArt / icons / audio-video / 3D / links / header-footer) ──

/** Insert a chart: built-in sample or custom data; the main process writes the chart part. */
export interface AddChartOp {
  slideIndex: number
  /** 'barH' = horizontal bar (mapped to kind 'bar' + barDir 'bar' in the main process) */
  kind:
    | 'bar'
    | 'bar3D'
    | 'bar3DStacked'
    | 'bar3DPercentStacked'
    | 'bar3DStandard'
    | 'barH3D'
    | 'barH3DStacked'
    | 'barH3DPercentStacked'
    | 'line3D'
    | 'area3D'
    | 'area3DStacked'
    | 'area3DPercentStacked'
    | 'barStacked'
    | 'barPercentStacked'
    | 'barH'
    | 'barHStacked'
    | 'barHPercentStacked'
    | 'line'
    | 'lineStacked'
    | 'linePercentStacked'
    | 'area'
    | 'areaStacked'
    | 'areaPercentStacked'
    | 'pie'
    | 'pie3D'
    | 'doughnut'
    | 'scatter'
    | 'bubble'
    | 'bubble3D'
    | 'stockHLC'
    | 'stockOHLC'
    | 'surface3D'
    | 'surfaceWireframe3D'
    | 'contour'
    | 'contourWireframe'
    | 'radar'
    | 'comboBarLine'
    | 'lineNoMarkers'
    | 'lineStackedNoMarkers'
    | 'linePercentStackedNoMarkers'
    | 'lineMarkers'
    | 'lineStackedMarkers'
    | 'linePercentStackedMarkers'
    | 'scatterMarkers'
    | 'scatterSmoothMarkers'
    | 'scatterSmooth'
    | 'scatterStraightMarkers'
    | 'scatterStraight'
    | 'comboBarLinePrimary'
    | 'comboBarLineSecondary'
    | 'comboAreaColumn'
    | 'treemap'
    | 'sunburst'
    | 'histogram'
    | 'pareto'
    | 'boxWhisker'
    | 'waterfall'
    | 'funnel'
  title?: string
  /** Major value gridlines and bar spacing, as PowerPoint gives a new chart of the kind */
  gridlines?: boolean
  gapWidthPct?: number
  overlapPct?: number
  catAxisTickOut?: boolean
  categories: string[]
  series: Array<{ name: string; values: number[] }>
  xPx: number
  yPx: number
  wPx: number
  hPx: number
  fitWidthPx: number
}

/** Insert SmartArt: a real diagram where the layout has one, else a shape group. */
export interface AddSmartArtOp {
  slideIndex: number
  layout:
    | 'list'
    | 'process'
    | 'cycle'
    | 'hierarchy'
    | 'pyramid'
    | 'matrix'
    | 'venn'
    | 'verticalBlockList'
    | 'horizontalBulletList'
    | 'verticalChevronList'
    | 'chevronList'
    | 'continuousBlockProcess'
    | 'pyramidList'
    | 'basicTimeline'
    | 'targetList'
    | 'basicTarget'
    | 'hierarchyList'
    | 'radialList'
    | 'verticalPictureAccentList'
    | 'continuousPictureList'
    | 'bendingPictureAccentList'
  items: string[]
  xPx: number
  yPx: number
  wPx: number
  hPx: number
  fitWidthPx: number
}

export type SmartArtNodeAction =
  | 'addAfter'
  | 'addBefore'
  | 'addAbove'
  | 'addBelow'
  | 'addBullet'
  | 'addAssistant'
  | 'promote'
  | 'demote'
  | 'moveBefore'
  | 'moveAfter'
  | 'delete'
  | 'setText'

export const SMARTART_BRANCHES = ['standard', 'both', 'leftHanging', 'rightHanging'] as const
export type SmartArtBranch = (typeof SMARTART_BRANCHES)[number]

/** One of the SmartArt Design tab's edits of a real diagram */
export type SmartArtEdit =
  | {
      kind: 'node'
      action: SmartArtNodeAction
      /** the item's place: its index among the top-level items, then under each parent */
      node: number[]
      /** the item's model id: when given it names the item, wherever it has moved to */
      id?: string
      text?: string
      keepChildren?: boolean
    }
  | { kind: 'layout'; layout: AddSmartArtOp['layout'] }
  /** a choice of Change Colors, and of SmartArt Styles, by its key */
  | { kind: 'colors'; colors: string }
  /** Recolor Pictures in SmartArt Graphic, on or off */
  | { kind: 'recolorPictures'; on: boolean }
  | { kind: 'style'; style: string }
  | { kind: 'direction'; rtl: boolean }
  /** Layout of an Organization Chart: how the items under the item at `node` are set */
  | { kind: 'branch'; node: number[]; branch: SmartArtBranch }
  | { kind: 'reset' }
  | { kind: 'convert'; to: 'shapes' | 'text' }
  /** a picture into a place of the diagram, or out of it; no `node` for the diagram's one place */
  | { kind: 'picture'; node?: number[]; base64?: string; ext?: string; remove?: true }
export interface SmartArtEditOp {
  slideIndex: number
  sourceId: string
  edit: SmartArtEdit
}

/**
 * Insert a bitmap, either at a renderer-chosen frame (rasterized icons etc.) or,
 * given only its pixel size, at the PowerPoint size main derives from the bytes' dpi.
 */
export type AddImageBytesOp = {
  slideIndex: number
  /** base64 without the data: prefix */
  base64: string
  ext: string
  fitWidthPx: number
  name?: string
} & (
  | { xPx: number; yPx: number; wPx: number; hPx: number }
  | { naturalPx: { width: number; height: number }; centerPx?: { x: number; y: number } }
)

/** A picture another tab hands over: placed on the slide being shown, answered by request id. */
export interface ExternalPictureRequest {
  requestId: string
  /** base64 PNG without the data: prefix */
  base64: string
  width: number
  height: number
}

/** Swap a picture's backing image in place: frame, z-order, border and effects survive. */
/** A 3D model the renderer read and rendered: inserted centred, half the slide high. */
export interface AddModel3dOp {
  slideIndex: number
  /** glTF binary */
  bytes: Uint8Array
  name: string
  /** The model's first rendering, base64 PNG without the data: prefix */
  posterBase64?: string
  /** Frame width / height */
  aspect: number
  fitWidthPx: number
}

/** Turn a 3D model (am3d:rot, 60,000ths of a degree) and store the rendering the renderer drew. */
export interface SetModel3dViewOp {
  slideIndex: number
  sourceId: string
  rot: { ax: number; ay: number; az: number }
  /** base64 PNG without the data: prefix */
  posterBase64?: string
}

export interface ReplacePictureBytesOp {
  slideIndex: number
  sourceId: string
  /** base64 without the data: prefix */
  base64: string
  ext: string
  /** Keep the crop window — only valid when the new image shares the old one's pixel geometry (e.g. background removal) */
  keepSrcRect?: boolean
}

/**
 * Insert media the renderer holds (screen-recording webm) or a media file it was
 * handed a path for (drop). A path lets main derive the video poster from the
 * system thumbnail; bytes get a solid placeholder.
 */
export type AddMediaBytesOp = {
  slideIndex: number
  kind: 'video' | 'audio'
  ext: string
  fitWidthPx: number
  name?: string
  /** Frame size when the producer knows it (screen-recording track settings) */
  natural?: { width: number; height: number }
  /** Drop point to center on (fitWidthPx-scaled slide px); defaults to the slide center */
  centerPx?: { x: number; y: number }
} & ({ base64: string } | { path: string })

export interface AddMediaResult {
  slide: RenderSlide
  sourceId: string
  /** Localized note when in-app playback will be broken (AVI, unsupported audio codec) */
  warning?: string
}

export interface SetLinkOp {
  slideIndex: number
  sourceId: string
  /** null = clear the link */
  target: LinkTargetOp | null
}

/** One side of Action Settings as the dialog shows it. */
export interface ActionInfo {
  /** null: None, or an action that is kept but not followed (see `other`) */
  link: ActionTargetOp | null
  /** the ppaction:// of an action the app keeps but does not follow (a program, a macro…) */
  other?: string
  /** the sound's name; `rId` finds its WAV for the show */
  sound?: { name: string; rId: string }
  highlight?: boolean
}

/** A file picked for Hyperlink to: Other File… / Other PowerPoint Presentation… */
export interface ActionFilePick {
  /** the file: URL the link is written with */
  target: string
  name: string
  /** a presentation's slide titles, in order; absent when the app could not read it */
  slides?: string[]
  /** each slide's id in that presentation, beside `slides` */
  slideIds?: number[]
  /** the slides to draw, beside `slides`; absent when they could not be laid out */
  previews?: RenderSlide[]
}

/** Where a link to another presentation leads: its file and the slide named in it */
export interface LinkedDeckRef {
  target: string
  /** 1-based slide number */
  slide?: number
  slideId?: number
}

/** A presentation a show linked to, ready to play in that show */
export interface LinkedDeck {
  slides: RenderSlide[]
  /** index of the slide the link named */
  startAt: number
  customShows: StoredCustomShow[]
  /** ink drawn in its show can go into it: a window has it open, or its file can be written */
  canKeepInk?: boolean
  /** each slide's speaker notes, for Presenter View */
  notes?: Array<{ text: string; equations: NotesEquation[] }>
}

/** What became of the ink of a linked presentation's show; `cancel` leaves the show up */
export type LinkedInkKept = 'kept' | 'discarded' | 'cancel'

/** The words of the prompts the main process puts up before it opens a linked file */
export interface ActionFileLabels {
  /** `{name}` is the file's name */
  ask: string
  warn: string
  open: string
  cancel: string
  missing: string
  blocked: string
}

export interface ObjectActions {
  click?: ActionInfo
  hover?: ActionInfo
}

export interface ActionOp {
  link: ActionTargetOp | null
  /** a WAV picked for this action, or `keep` for the sound it has */
  sound?: { name: string; wavBase64: string } | 'keep'
  highlight?: boolean
}

/** A side left out is not touched; null removes it. */
export interface SetActionsOp {
  slideIndex: number
  sourceId: string
  /** the top-level group `sourceId` is a member of */
  groupId?: string
  click?: ActionOp | null
  hover?: ActionOp | null
}

/** One stroke written as PowerPoint stores ink: an InkML part, with `base64` as its fallback picture. */
export interface InkStrokeOp {
  /** base64 of the transparent PNG (without the data: prefix) */
  base64: string
  /** fitWidth viewport px, alternating x, y */
  points: number[]
  /** hex without '#' */
  color: string
  tool: 'pen' | 'highlighter'
  /** EMU; the tool's own brush when omitted */
  brush?: { width: number; height: number }
  /** ms after the first stroke of its ink object began */
  timeOffset?: number
}

/** Strokes written as one ink object: one InkML part with a trace each, `base64` the picture of them all. */
export interface InkPartOp {
  base64: string
  strokes: Array<Omit<InkStrokeOp, 'base64'>>
}

/** Ink kept from a slide show, written in one undo step; ink objects of one slide go on in the order listed. */
export interface AddInkToSlidesOp {
  fitWidthPx: number
  slides: Array<{ slideIndex: number; ink: InkPartOp }>
}

/** Ink strokes swapped for what an eraser left of them, as one undo step. */
export interface ReplaceInkOp {
  slideIndex: number
  remove: string[]
  add: Array<Omit<AddInkOp, 'slideIndex' | 'fitWidthPx'>>
  /** what is left of InkML ink */
  strokes?: InkStrokeOp[]
  fitWidthPx: number
}

export interface ScreenSourceInfo {
  id: string
  name: string
  kind: 'screen' | 'window'
  thumbnail: string
}

export interface InsertObjectOp {
  slideIndex: number
  /** what pickObjectFile handed out for the chosen file; absent for a new object */
  token?: string
  /** a new, empty object of this kind instead of a file */
  create?: 'docx' | 'xlsx' | 'pptx'
  /** false: the object shows its content (its first page) when the file can be drawn */
  displayAsIcon?: boolean
  /** the icon picture, PNG base64 */
  iconBase64: string
  wPx: number
  hPx: number
  fitWidthPx: number
}

/** Header/footer (applied to all pages). */
export interface HeaderFooterOp {
  footer?: string | null
  slideNum?: boolean
  date?: string | null
  /** Write the date as a dynamic datetime field (auto-updates when opened in PowerPoint) */
  dateAuto?: boolean
  fitWidthPx: number
}

/** Table style edit: apply a preset style (whole table) or change header/banding toggles/shading/borders. */
export interface EditTableStyleOp {
  slideIndex: number
  sourceId: string
  /** Preset style name (see TABLE_STYLE_PRESETS); takes precedence over the other fields */
  styleName?: string
  /** Header row toggle (first-row emphasis) */
  firstRow?: boolean
  /** Banded rows toggle */
  bandRow?: boolean
  /** Right-to-left table toggle (tblPr rtl: mirrored grid) */
  rtl?: boolean
  /** Shading color #RRGGBB or 'none' (null = unchanged) */
  shadingColor?: string | null
  /** Border color #RRGGBB (null = unchanged) */
  borderColor?: string | null
  /** Border width (pt, null = unchanged) */
  borderWidthPt?: number | null
  /** 'all' = all border lines; 'none' = clear border lines; null = unchanged */
  borderPreset?: 'all' | 'none' | null
  /** Cells the shading/border edit applies to, as (row, tc index); undefined = whole table */
  cells?: Array<{ row: number; col: number }>
}

/** Chart edit (charts created by this app): change type / data / colors. */
export interface EditChartOp {
  slideIndex: number
  sourceId: string
  groupId?: string
  /** Change chart type (rebuilds the chart part); undefined = unchanged; 'barH' = horizontal bar */
  kind?:
    | 'bar'
    | 'bar3D'
    | 'bar3DStacked'
    | 'bar3DPercentStacked'
    | 'bar3DStandard'
    | 'barH3D'
    | 'barH3DStacked'
    | 'barH3DPercentStacked'
    | 'line3D'
    | 'area3D'
    | 'area3DStacked'
    | 'area3DPercentStacked'
    | 'barStacked'
    | 'barPercentStacked'
    | 'barH'
    | 'barHStacked'
    | 'barHPercentStacked'
    | 'line'
    | 'lineStacked'
    | 'linePercentStacked'
    | 'area'
    | 'areaStacked'
    | 'areaPercentStacked'
    | 'pie'
    | 'pie3D'
    | 'doughnut'
    | 'scatter'
    | 'bubble'
    | 'bubble3D'
    | 'stockHLC'
    | 'stockOHLC'
    | 'surface3D'
    | 'surfaceWireframe3D'
    | 'contour'
    | 'contourWireframe'
    | 'radar'
    | 'comboBarLine'
    | 'lineNoMarkers'
    | 'lineStackedNoMarkers'
    | 'linePercentStackedNoMarkers'
    | 'lineMarkers'
    | 'lineStackedMarkers'
    | 'linePercentStackedMarkers'
    | 'scatterMarkers'
    | 'scatterSmoothMarkers'
    | 'scatterSmooth'
    | 'scatterStraightMarkers'
    | 'scatterStraight'
    | 'comboBarLinePrimary'
    | 'comboBarLineSecondary'
    | 'comboAreaColumn'
    | 'treemap'
    | 'sunburst'
    | 'histogram'
    | 'pareto'
    | 'boxWhisker'
    | 'waterfall'
    | 'funnel'
  /** Replace data (rebuilds the chart part); undefined = unchanged */
  categories?: string[]
  series?: Array<{ name: string; values: number[] }>
  /** Color scheme name (see CHART_COLOR_SCHEMES); undefined = unchanged */
  colorScheme?: string
  title?: string
  /** Chart element toggles (undefined = unchanged; styles not specified during a rebuild keep the current state) */
  legendPos?: 'b' | 't' | 'r' | 'l' | 'none'
  dataLabels?: boolean
  /** Which marks are labelled, with what and where; without it `dataLabels` are the values
   *  of every series */
  dataLabelSpec?: {
    on: 'all' | 'lastSeries' | 'lastPoint'
    value?: boolean
    seriesName?: boolean
    categoryName?: boolean
    percent?: boolean
    pos?: 'inEnd' | 'ctr' | 'r'
  }
  /** Major tick marks standing out from the value / category axis */
  valAxisTickOut?: boolean
  catAxisTickOut?: boolean
  /** Delete the category axis, or draw it without its line */
  catAxisHidden?: boolean
  catAxisLineHidden?: boolean
  /** Line charts: drop lines to the axis, lines from the highest to the lowest point */
  dropLines?: boolean
  hiLowLines?: boolean
  gridlines?: boolean
  minorGridlines?: boolean
  /** Gridlines standing on the category axis: the X axis of an X Y chart */
  catGridlines?: boolean
  catMinorGridlines?: boolean
  /** A doughnut's hole, percent of its diameter */
  holeSizePct?: number
  /** The data table under the category axis */
  dataTable?: boolean
  /** Axis title: '' = clear */
  catAxisTitle?: string
  valAxisTitle?: string
  /** Bar gap % (c:gapWidth) */
  gapWidthPct?: number
  /** Overlap of the bars in a clustered category, % (c:overlap; 0 = none) */
  overlapPct?: number
  /** Hide the value axis (c:delete) */
  valAxisHidden?: boolean
  /** Switch rows/columns: categories <-> series */
  switchRowCol?: boolean
  /** Per-point fill overrides, data row → pointIdx → color (null clears back to the series color) */
  pointColors?: Record<number, Record<number, string | null>>
  /** One series' color, by data row */
  seriesColors?: Record<number, string>
  /** 3-D columns and bars: the solid one series is drawn as, by data row (c:ser/c:shape) */
  seriesShapes?: Record<
    number,
    'box' | 'cylinder' | 'cone' | 'coneToMax' | 'pyramid' | 'pyramidToMax'
  >
}

// ── Export (PDF / images) ─────────────────────────────────────────────

/** Export as images: the renderer has already rendered hi-res pages; the main process only writes them to disk. */
export interface ExportImagesOp {
  /** Target directory (absolute path chosen via pickExportDir) */
  dir: string
  /** File base name (without extension), written as <baseName>-01.png / -02.png … (or .jpg) */
  baseName: string
  /** Image format of the rendered pages; anything but 'jpg' is written as .png */
  format?: 'png' | 'jpg'
  /** base64 per page image (without the data: prefix), in page order */
  pngsBase64: string[]
}

export interface ExportImagesResult {
  ok: boolean
  /** Absolute paths of the written files (in page order) */
  paths?: string[]
  error?: string
}

/**
 * Export as video: the renderer encodes the MP4 itself (WebCodecs + muxer) and streams the
 * bytes to a file the main process holds open; the muxer rewrites earlier positions when it
 * finalizes, so writes carry an absolute offset.
 */
export interface VideoFileWrite {
  id: number
  data: Uint8Array
  position: number
}

/** Save as Picture: one PNG of the selected elements, written where the save dialog points */
export interface SavePictureOp {
  /** base64 PNG (without the data: prefix) */
  pngBase64: string
  /** Suggested file name without extension */
  defaultName: string
}

export interface SavePictureResult {
  /** Cancel = ok:false without an error */
  ok: boolean
  path?: string
  error?: string
}

/**
 * Clickable link overlay on one exported PDF page: rect as fractions of the
 * page box (0..1), href = URL or in-document page anchor ("#pgN"). The print
 * window lays them over the page image as transparent <a> boxes, which
 * printToPDF turns into PDF link annotations.
 */
export interface ExportPdfLink {
  x: number
  y: number
  w: number
  h: number
  href: string
}

/** One exported page: vector SVG markup (text stays text) or a base64 PNG fallback. */
export type ExportPdfPage = { svg: string } | { png: string }

/** Export as PDF: the main process lays the pages out in a hidden window then printToPDF. */
export interface ExportPdfOp {
  /** Target pdf absolute path (chosen via pickExportPdfPath) */
  filePath: string
  /** Pages in order */
  pages: ExportPdfPage[]
  /** Rendered pixel width/height of the slide page (used to compute the PDF page aspect ratio) */
  widthPx: number
  heightPx: number
  /** Per-page clickable link overlays (element + text-run hyperlinks), same order as pages */
  links?: ExportPdfLink[][]
  /** @font-face rules (data: URLs) for faces the SVG text uses that the print window lacks */
  fontCss?: string
}

export interface ExportPdfResult {
  ok: boolean
  path?: string
  error?: string
}

/** Print: same page assembly as ExportPdfOp, using the system print dialog. */
/** The handout master's page (EMU) and what each printed handout page shows in its corners */
export interface HandoutPageTexts {
  page: { cx: number; cy: number }
  pages: NotesPageText[][]
}

export interface PrintSlidesOp {
  pngsBase64: string[]
  widthPx: number
  heightPx: number
  /** Layout: full slides / handouts (N per page) / notes pages (slide + notes text) */
  layout?:
    'full' | 'handout2' | 'handout3' | 'handout4' | 'handout6' | 'handout9' | 'notes' | 'outline'
  /** Per-page notes text for the notes layout (same order as pngsBase64) */
  notes?: string[]
  /** Per-page equations of the notes: each is printed in place of its reading */
  notesMaths?: NotesMath[][]
  /** The notes master's boxes for the notes layout; null without a notes master */
  notesFrames?: NotesPageFrames | null
  /** Per-page header, date, footer and page number for the notes layout */
  notesTexts?: NotesPageText[][]
  /** The handout master's header, date, footer and page number, per handout page */
  handoutTexts?: HandoutPageTexts | null
  /** Paper orientation; full-page slides across the page print on a page of the slide's own shape */
  orientation?: 'portrait' | 'landscape'
  /** Frame slides: a border around full-page slides and handout thumbnails */
  frame?: boolean
  /** Print slide numbers on handouts: each slide's number, in the order of pngsBase64 */
  numbers?: number[]
  /** The Outline layout's text, a slide each */
  outline?: Array<{ number: number; title: string; lines: string[] }>
  /** A printer the dialog picked: present = print silently with these job
   *  options (macOS routes through lp); absent = the system print dialog. */
  job?: PrintJobOptions
}

/** Show sync state from presenter view -> audience window (absolute state mirror; audience seek is idempotent) */
export interface ShowSyncState {
  /** Original index of the current page */
  idx: number
  /** Number of in-page animation steps already played */
  played: number
  /** Whether the current step is playing (audience plays that step from the start) */
  playing: boolean
  /** Whether this page change is forward (audience plays the transition effect) */
  fresh: boolean
  /** Reached the "end of show" black screen */
  ended: boolean
  /** Presenter toggled black screen (B key/toolbar button) */
  black: boolean
  /** Presenter toggled white screen (W key); absent from older presenters */
  white?: boolean
  /** Trigger sequences fired on this page, by trigger object: steps done, one running or not */
  triggers?: Record<string, { played: number; playing: boolean }>
  /** What the audience window's right-click menu shows; absent from older presenters */
  menu?: ShowMenuSync
  /** Which deck `idx` counts in: 0 the presenter's own, else one per linked presentation played */
  deck?: number
}

/** The presenter's state behind the rows of the audience window's right-click menu */
export interface ShowMenuSync {
  /** the slides of the show in play order (original indexes) */
  order: number[]
  /** the current slide still has an animation step to play */
  pending: boolean
  hasLastViewed: boolean
  /**
   * The presenter's tool, or with none in hand how the audience window shows its own
   * arrow: 'arrow' (Automatic), 'hidden' or 'visible'
   */
  pointer: ShowMenuPointer
  /** ink on the slide on screen */
  hasInk: boolean
  /** the colour of the drawing tool in hand (the pen's while neither is) */
  penColor: string
  /** absent from older presenters: red */
  laserColor?: string
  /** the presenter can hand the show to the full-screen slide show */
  useSlideShow?: boolean
  customShows: Array<{ id: string; name: string }>
}

export type ShowMenuPointer =
  'arrow' | 'hidden' | 'visible' | 'pen' | 'laser' | 'highlighter' | 'eraser'

/** A row picked in the audience window's right-click menu, for the presenter to carry out */
export type ShowMenuPick =
  | { type: 'lastViewed' }
  /** By Title: a play-order position */
  | { type: 'goTo'; pos: number }
  | { type: 'customShow'; id: string }
  | { type: 'screen'; screen: 'black' | 'white' }
  | { type: 'pointer'; pointer: ShowMenuPointer }
  /** null = Reset */
  | { type: 'penColor'; color: string | null }
  | { type: 'laserColor'; color: string | null }
  | { type: 'eraseInk' }
  | { type: 'swapDisplays' }
  | { type: 'useSlideShow' }

/** Presenter ink/laser event; coordinates are 0..1 normalized relative to the slide area (laser x<0 = off) */
export type ShowInkEvent =
  | { type: 'laser'; x: number; y: number }
  | { type: 'stroke-start'; x: number; y: number; color: string; tool?: 'pen' | 'highlighter' }
  | { type: 'stroke-move'; x: number; y: number }
  /** the strokes of the slide now on screen, after an erase or a slide change */
  | {
      type: 'set'
      strokes: Array<{ tool: 'pen' | 'highlighter'; color: string; points: number[] }>
    }
  | { type: 'clear' }

/** Navigation actions sent back from the audience window (click/keypress) */
export type AudienceNavAction =
  | 'next'
  | 'prev'
  | 'exit'
  /** a click on the slide, at 0..1 of its width and height: the presenter decides what it sets off */
  | { click: { x: number; y: number } }
  | { menu: ShowMenuPick }

export type MenuCommand = CommandId

/** One generated page: the marker that lands it, and what a corrected spec could still fix. */
export interface LocalPageResult {
  ok: boolean
  marker?: string
  error?: string
  imageFailures?: string[]
  /** Dropped elements and layout findings, in the spec author's element numbers */
  issues?: string[]
  /** Text heights measured with the real fonts, sent along with `issues` */
  notes?: string[]
  /** `issues` are few and all measured ones: fields of the spec to change come before a corrected spec */
  patchFirst?: boolean
}

export interface SlidesApi {
  /** current UI language (persisted by the shell in app-settings.json) */
  getLanguage: () => Promise<
    'zh' | 'en' | 'ja' | 'ko' | 'fr' | 'de' | 'es' | 'th' | 'id' | 'ru' | 'ar'
  >
  /** language switched from the shell home page */
  onLanguageChanged: (
    handler: (
      lang: 'zh' | 'en' | 'ja' | 'ko' | 'fr' | 'de' | 'es' | 'th' | 'id' | 'ru' | 'ar',
    ) => void,
  ) => () => void
  /** current UI theme preference (persisted by the shell in app-settings.json) */
  getTheme: () => Promise<UiTheme>
  /** theme switched from the shell home page */
  onThemeChanged: (handler: (theme: UiTheme) => void) => () => void
  /** app-wide measurement unit (Settings ▸ General), a MeasurementUnitState from the shell */
  getMeasurementUnit?: () => Promise<unknown>
  onMeasurementUnitChanged?: (handler: (state: unknown) => void) => () => void
  /** shell-wide AutoSave default (see useAutoSavePref) */
  getAutoSaveDefault: () => Promise<AutoSaveDefault>
  onAutoSaveDefaultChanged: (handler: (value: AutoSaveDefault) => void) => () => void
  /** AI panel text size + chat-input spellcheck (Settings → General in the shell) */
  getAiPanelPrefs: () => Promise<AiPanelPrefs>
  setAiPanelPrefs(patch: Partial<AiPanelPrefs>): Promise<AiPanelPrefs>
  onAiPanelPrefsChanged: (handler: (prefs: AiPanelPrefs) => void) => () => void
  /** press on the shell chrome (tab strip is a sibling WebContentsView whose
   *  clicks produce no DOM event here) — dismiss open popovers */
  onChromePressed: (handler: () => void) => () => void
  /** snap the host window in/out of instant fullscreen for the slideshow
   *  (macOS simpleFullScreen — skips the animated Space transition) */
  setShowFullScreen: (on: boolean) => Promise<void>
  openPptx: (fitWidthPx: number) => Promise<OpenResult | null>
  openPptxPath: (path: string, fitWidthPx: number) => Promise<OpenResult | null>
  /** Office-private faces referenced by layouts so far; the renderer registers them as FontFaces
   *  (files invisible to Chromium — DFonts/cloud fonts), so drawing uses the measuring font. */
  privateFontFaces: () => Promise<
    Array<{ id: string; family: string; bold: boolean; italic: boolean }>
  >
  /** Single-face sfnt bytes for one private face (null = gone/unreadable) */
  privateFontData: (id: string) => Promise<ArrayBuffer | null>
  /**
   * Curated downloadable (OFL) font catalog with per-family install state and
   * what each family would cost. Typed from the store that produces it rather
   * than restated here: `ipcMain.handle` is untyped, so a drifted copy of this
   * shape passes typecheck and fails at the point of use.
   */
  fontCatalog: () => Promise<FontCatalogEntry[]>
  /** Download a catalog family into the user font store; layouts refresh via deck-changed */
  fontDownload: (family: string) => Promise<{ ok: boolean; error?: string }>
  /** File picker → install local font files into the user font store */
  fontInstallLocal: () => Promise<{ families: string[] }>
  /** Families this deck references that are missing locally but downloadable */
  fontMissing: () => Promise<string[]>
  /** The user font store changed (download/local install): re-sync private FontFaces */
  onFontsChanged: (handler: () => void) => () => void
  consumePendingOpen: (fitWidthPx: number) => Promise<OpenResult | null>
  /** Headless export mode: the PDF path this hidden renderer must export to, null in normal use */
  consumeHeadlessExport: () => Promise<string | null>
  /** Headless export mode: report the export outcome so the main process can quit */
  headlessExportDone: (result: { ok: boolean; error?: string }) => void
  /** New blank presentation (single blank 16:9 page, untitled) */
  /** `size` (EMU): the "Use for New Presentations" slide size; omitted keeps the 16:9 template */
  newBlank: (
    fitWidthPx: number,
    size?: { cx: number; cy: number },
    /** the saved Grid and Guides default: snap and spacing a new deck starts with */
    grid?: { snapToGrid: boolean; gridSpacingEmu: number },
  ) => Promise<OpenResult>
  /** Land generated pages: each pageMarkers entry is a marker (genpptx:<path>) redeemable for a one-slide pptx.
   *  mode="append" merges the new pages onto the existing deck (appendedFrom = existing page count);
   *  mode="replace_at" redoes page atIndex in place from a single marker (other pages untouched, undoable, replacedIndex = that page's index);
   *  mode="insert_at" inserts a new page at atIndex from a single marker (later pages shift back, undoable, insertedIndex = that page's index);
   *  when the pipeline fails it falls back to element-level mode, fallbackReason explains why;
   *  deckName = the deck name AI derived from user input, used as the filename when saving a new draft (falls back to timestamp naming) */
  landGeneratedPages: (
    pageMarkers: string[],
    fitWidthPx: number,
    mode?: 'replace' | 'append' | 'replace_at' | 'insert_at',
    atIndex?: number,
    deckName?: string,
  ) => Promise<
    | (OpenResult & {
        appendedFrom?: number
        replacedIndex?: number
        insertedIndex?: number
        fallbackReason?: string
        imageFailures?: { page: number; url: string }[]
      })
    | { error: string }
  >
  /** Search results fetched and scaled down for a model to look at; null for one that did not load or is not a picture */
  imageThumbs: (urls: string[]) => Promise<({ base64: string; mime: string } | null)[]>
  /** Single-page generation: a JSON slide spec (LLM output) built directly into a one-slide pptx; the marker goes into a landGeneratedPages pageMarkers slot */
  localGeneratePage: (op: {
    specJson: string
    /** Slide size the page is built at (EMU); absent = 16:9 */
    size?: { cx: number; cy: number }
    /** The deck's Style Skill; when it is a style object, the page may refer to its styles and colors by name */
    style?: string
    /** Other search results to try, in order, for a picture of the spec that does not download */
    imageAlternates?: PictureAlternates
  }) => Promise<LocalPageResult>
  /** What a page spec still being written already draws, pictures as plain boxes; null while it draws no more than `have` elements */
  localPageDraft: (op: {
    partial: string
    have: number
    fitWidthPx: number
    size?: { cx: number; cy: number }
    style?: string
  }) => Promise<{ slide: RenderSlide; elements: number } | null>
  editText: (op: EditTextOp) => Promise<RenderSlide | null>
  keepUndoneText: (op: UndoneTextOp) => Promise<boolean>
  /** Change font/size on selected elements wholesale (elements without text ignored; returns null if all ignored) */
  setElementFont: (op: SetElementFontOp) => Promise<RenderSlide | null>
  /** Change paragraph format on selected elements (bullet/line spacing/paragraph spacing/align; elements without text ignored) */
  setElementParagraphFormat: (op: SetElementParagraphFormatOp) => Promise<RenderSlide | null>
  /** Replace (when count=0, update is null and no history step is created) */
  findReplace: (op: FindReplaceOp) => Promise<{ count: number; update: SlideUpdate | null } | null>
  /** Switch/reset the layout of an existing page */
  setSlideLayout: (op: SetSlideLayoutOp) => Promise<RenderSlide | null>
  /** Slide size (returns the fully rebuilt RenderSlide set + current size marker) */
  setSlideSize: (op: SetSlideSizeOp) => Promise<RenderSlide[] | null>
  /** Current slide size (EMU) */
  getSlideSize: () => Promise<{ cx: number; cy: number } | null>
  editTransform: (op: EditTransformOp) => Promise<RenderSlide | null>
  /** Multi-selection nudge/rotate: every item commits like editTransform, all in one undo step */
  editTransformMulti: (op: EditTransformMultiOp) => Promise<RenderSlide | null>
  /** Escape during a previewed resize: drop the gesture's preview frames and its undo snapshot */
  cancelTransformPreview: (op: { slideIndex: number }) => Promise<RenderSlide | null>
  /** Connector endpoint drag: reposition ends and attach/detach shape anchors (stCxn/endCxn) */
  editConnectorEndpoints: (op: EditConnectorEndpointsOp) => Promise<RenderSlide | null>
  /** Batch position update (align/distribute); all items share one undo step */
  batchEditTransform: (op: BatchEditTransformOp) => Promise<RenderSlide | null>
  /** Read-only: RenderSlide for every page of the current session (E2E driver/debug use) */
  getRenderSlides: () => Promise<RenderSlide[] | null>
  /** Update the picture crop srcRect (0..1 ratios; null = full image); returns the updated page */
  editPictureSrcRect: (op: EditPictureSrcRectOp) => Promise<RenderSlide | null>
  editPictureSrcRects: (op: EditPictureSrcRectsOp) => Promise<RenderSlide | null>
  /** Whole-picture opacity */
  editPictureOpacity: (op: EditPictureOpacityOp) => Promise<RenderSlide | null>
  /** Shape picture fill (the main process shows the image picker dialog; cancel returns null) */
  editImageFill: (op: EditFillImageOp) => Promise<RenderSlide | null>
  /** Change a shape's preset geometry (keeps transform/fill/outline/text); returns the updated page.
   * groupId targets a child inside a group (in-group editing). */
  changeShape: (op: {
    slideIndex: number
    sourceId: string
    prst: string
    groupId?: string
  }) => Promise<RenderSlide | null>
  /** Preset-geometry adjust values ("yellow handle" drag). preview follows the
   * edit-transform gesture semantics: one whole drag = one undo step. */
  setShapeAdjust: (op: {
    slideIndex: number
    sourceId: string
    adjust: Record<string, number>
    groupId?: string
    preview?: boolean
  }) => Promise<RenderSlide | null>
  /** Edit Points: replace the shape geometry with a freeform path. preview as setShapeAdjust. */
  setShapeGeometry: (op: SetShapeGeometryOp) => Promise<RenderSlide | null>
  /** Text box vertical alignment */
  setTextAnchor: (op: {
    slideIndex: number
    sourceId: string
    /** every shape given, in one undo step; `sourceId` is ignored when set */
    sourceIds?: string[]
    /** group members, named with their top-level group, in the same undo step */
    members?: Array<Required<ElementTarget>>
    anchor: 'top' | 'middle' | 'bottom'
  }) => Promise<RenderSlide | null>
  /** Shape/picture effects (shadow / glow / soft edge); null clears an effect */
  setEffects: (op: SetEffectsOp) => Promise<RenderSlide | null>
  /** Text Effects on every target, as one undo step */
  setTextEffects: (op: SetTextEffectsOp) => Promise<RenderSlide | null>
  /** Merge Shapes: the first id keeps its formatting and becomes the result; null when nothing is left */
  mergeShapes: (op: {
    slideIndex: number
    ids: string[]
    mode: MergeShapesMode
  }) => Promise<RenderSlide | null>
  /** Convert to SmartArt: the text shape becomes a shape group of that layout, in its place */
  convertToSmartArt: (op: {
    slideIndex: number
    sourceId: string
    layout: AddSmartArtOp['layout']
  }) => Promise<{ slide: RenderSlide; sourceId: string } | null>
  /** Reroute Connectors: each connector moves to the nearest connection sites of the shapes it joins */
  rerouteConnectors: (op: {
    slideIndex: number
    targets: ElementTarget[]
  }) => Promise<RenderSlide | null>
  /** Text box body properties (direction / autofit / internal margins / wrap) */
  setTextBodyProps: (op: {
    slideIndex: number
    sourceId: string
    /** set for a direct child of a group */
    groupId?: string
    /** every shape given, in one undo step; `sourceId`/`groupId` are ignored when set */
    targets?: Array<{ sourceId: string; groupId?: string }>
    props: {
      vert?: 'horz' | 'eaVert' | 'vert' | 'vert270' | 'wordArtVert'
      autofit?: 'none' | 'shrink' | 'resize'
      /** Internal margins (EMU); only the provided sides are written */
      insets?: Partial<{ l: number; t: number; r: number; b: number }>
      wrap?: boolean
      numCol?: number
      /** Gap between columns (EMU) */
      spcCol?: number
    }
  }) => Promise<RenderSlide | null>
  /** What a paste could take from the clipboard right now, for Paste Special */
  clipboardContents: () => Promise<ClipboardContents>
  /**
   * External clipboard content probe (internal/slide = last copy came from this app).
   * `only` reads that one kind whatever else is there, markers of this app included.
   */
  clipboardExternal: (
    only?: 'image' | 'text',
  ) => Promise<
    | { kind: 'internal' }
    | { kind: 'slide' }
    | { kind: 'image'; base64: string; ext: string }
    | { kind: 'text'; text: string }
    | { kind: 'none' }
  >
  /** Group ≥2 editable elements; returns the updated page + new group id */
  groupElements: (op: GroupElementsOp) => Promise<{ slide: RenderSlide; groupId: string } | null>
  /** Ungroup; children promoted to top level (coordinates converted), returns the updated page */
  ungroupElement: (op: UngroupElementOp) => Promise<RenderSlide | null>
  addElement: (op: AddElementOp) => Promise<{ slide: RenderSlide; sourceId: string } | null>
  /** A new equation, typed as LaTeX, in a text box of its own */
  insertEquation: (op: InsertEquationOp) => Promise<{ slide: RenderSlide; sourceId: string } | null>
  /** The LaTeX of an equation in a shape's text; null when it has none this app can write back */
  equationLatex: (
    slideIndex: number,
    sourceId: string,
    para: number,
    run: number,
    where?: EquationPlace,
  ) => Promise<string | null>
  deleteElement: (op: DeleteElementOp) => Promise<RenderSlide | null>
  /** Multi-selection delete in one undo step */
  deleteElements: (op: DeleteElementsOp) => Promise<RenderSlide | null>
  addSlide: (op: AddSlideOp) => Promise<(SlideUpdate & { index: number }) | null>
  /** New blank page (reuses slide sourceIndex's layout, content empty) */
  addBlankSlide: (op: AddBlankSlideOp) => Promise<(SlideUpdate & { index: number }) | null>
  /** Copy slides onto the app-wide slide clipboard, so another open deck can paste them */
  copySlides: (op: CopySlidesOp) => Promise<boolean>
  /** Paste the clipboard slides after afterIndex (mode: destination theme / source formatting / picture); index = first pasted slide, count = slides inserted */
  pasteSlide: (op: PasteSlideOp) => Promise<PasteSlideResult | null>
  /** Redo the just-completed paste with another mode; null when anything else touched the deck since */
  repasteSlide: (op: RepasteSlideOp) => Promise<PasteSlideResult | null>
  /** Reuse Slides: pick a deck and get its pages; null = the picker was cancelled */
  reusePick: (fitWidthPx: number) => Promise<ReuseSource | null>
  reuseInsert: (op: ReuseInsertOp) => Promise<PasteSlideResult | null>
  reuseClose: () => Promise<void>
  /** Slides From > Outline: pick a text, Markdown or Word file; null = cancelled */
  importOutline: (op: ImportOutlineOp) => Promise<ImportOutlineResult | null>
  /** Is there a slide on the clipboard? (drives the Paste Slide menu item) */
  hasSlideClipboard: () => Promise<boolean>
  /** Is there anything a paste would act on (internal elements/slide, or external image/text)? Drives the Paste menu item */
  clipboardProbe: () => Promise<boolean>
  /** Delete a slide (refused when only one page remains); returns a partial update */
  deleteSlide: (slideIndex: number) => Promise<SlideUpdate | null>
  /** Delete a thumbnail selection in one undo step; returns a partial update */
  deleteSlides: (op: DeleteSlidesOp) => Promise<SlideUpdate | null>
  /** Duplicate a thumbnail selection in one undo step; index = first copy */
  duplicateSlides: (op: DuplicateSlidesOp) => Promise<(SlideUpdate & { index: number }) | null>
  /** Bring element to front/back or move one layer forward/backward */
  reorderElement: (op: ReorderElementOp) => Promise<RenderSlide | null>
  listObjects: (slideIndex: number) => Promise<SlideObjectRow[]>
  setObjectsHidden: (op: SetObjectsHiddenOp) => Promise<RenderSlide | null>
  renameObject: (op: RenameObjectOp) => Promise<{ slide: RenderSlide; sourceId: string } | null>
  setObjectsLocked: (op: SetObjectsLockedOp) => Promise<RenderSlide | null>
  moveObject: (op: MoveObjectOp) => Promise<RenderSlide | null>
  /** the answer names the group's id after the re-read */
  editGroupMember: (
    op: EditGroupMemberOp,
  ) => Promise<{ slide: RenderSlide; groupId: string } | null>
  setObjectOrder: (op: SetObjectOrderOp) => Promise<RenderSlide | null>
  getViewSettings: () => Promise<DeckViewSettings | null>
  /** not an undo step: the view follows the user, not the edit history */
  setViewSettings: (op: SetViewSettingsOp) => Promise<boolean>
  /** the guides of the slide master or layout open in Slide Master view */
  masterGuides: () => Promise<ViewGuide[]>
  masterSetGuides: (guides: ViewGuide[]) => Promise<boolean>
  /** by slide index; or, for a layout open in Slide Master view, by its part path */
  inheritedGuides: (of: number | string) => Promise<InheritedGuides>
  /** the slide is reparsed: `sourceId` is the picture's new id */
  formatPicture: (
    op: FormatPictureOp,
  ) => Promise<{ slide: RenderSlide; sourceId: string; targets: ElementTarget[] } | null>
  /** The image a picture's saturation, tone and artistic effect are applied to, and those it has now */
  pictureEffectSource: (
    op: PictureTargetRef,
  ) => Promise<{ base64: string; ext: string; effects: PictureImageEffects | null } | null>
  compressPictures: (op: CompressPicturesOp) => Promise<{
    changed: number
    savedBytes: number
    slides: RenderSlide[] | null
    /** a layout or master changed, so every slide was read again and its element ids are new */
    reparsed?: boolean
    /** run from Slide Master view: every layout and master as it shows now */
    master?: Array<{ partPath: string; slide: RenderSlide }>
  } | null>
  getAltText: (op: { slideIndex: number; sourceId: string }) => Promise<string>
  setAltText: (op: SetAltTextOp) => Promise<{ slide: RenderSlide; sourceId: string } | null>
  /** Table cell text edit */
  editTableCell: (op: EditTableCellOp) => Promise<RenderSlide | null>
  /** Row/column insert/delete (null when refused); ids change after reparse, requiring a whole-page replace and reselect */
  tableStructure: (
    op: TableStructureIpcOp,
  ) => Promise<{ slide: RenderSlide; sourceId: string } | null>
  /** Merge/split cells */
  tableMerge: (op: TableMergeIpcOp) => Promise<{ slide: RenderSlide; sourceId: string } | null>
  /** Drag-resize column width (element id stable) */
  setTableColWidth: (op: SetTableColWidthOp) => Promise<RenderSlide | null>
  setTableRowHeight: (op: SetTableRowHeightOp) => Promise<RenderSlide | null>
  distributeTable: (op: DistributeTableOp) => Promise<RenderSlide | null>
  setTableCellAnchor: (op: SetTableCellAnchorOp) => Promise<RenderSlide | null>
  setTableCellMargins: (op: SetTableCellMarginsOp) => Promise<RenderSlide | null>
  setTableCellVert: (op: SetTableCellVertOp) => Promise<RenderSlide | null>
  editFill: (op: EditFillOp) => Promise<RenderSlide | null>
  editStroke: (op: EditStrokeOp) => Promise<RenderSlide | null>
  /** Mirror selected elements horizontally/vertically */
  flipElements: (op: FlipElementOp) => Promise<RenderSlide | null>
  /** Returns the affected slides and their order */
  editBackground: (op: EditBackgroundOp) => Promise<SlideUpdate | null>
  /** Show the system image picker and return the file's bytes (for Replace Picture); cancel returns null */
  pickPictureFile: () => Promise<{ base64: string; ext: string } | null>
  /** Show the system image picker and insert into the current page; returns the updated page + new element id, cancel returns null, undecodable format returns the error */
  insertImage: (
    slideIndex: number,
    fitWidthPx: number,
  ) => Promise<
    { slide: RenderSlide; sourceId: string } | { error: 'unsupported'; ext: string } | null
  >
  /** Copy elements to the in-app clipboard; returns the number actually copied */
  copyElements: (op: CopyElementsOp) => Promise<number>
  /** Add the renderer's PNG to the matching current element copy for external applications. */
  copyElementsImage: (clipboardToken: string, pngBase64: string) => Promise<boolean>
  /** Paste; empty clipboard or failure returns null. Note the whole page's element ids update, requiring a whole-page replace */
  pasteElements: (op: PasteElementsOp) => Promise<PastedElements | null>
  duplicateElements: (op: DuplicateElementsOp) => Promise<PastedElements | null>
  addTable: (op: AddTableOp) => Promise<{ slide: RenderSlide; sourceId: string } | null>
  /** Freehand ink stroke commit (one picture element per stroke); returns the updated page + new element id */
  addInk: (op: AddInkOp) => Promise<{ slide: RenderSlide; sourceId: string } | null>
  /** Insert a chart (writes the chart part + graphicFrame); returns the updated page + new element id */
  addChart: (op: AddChartOp) => Promise<{ slide: RenderSlide; sourceId: string } | null>
  /** Insert SmartArt (simplified shape-group version) */
  addSmartArt: (op: AddSmartArtOp) => Promise<{ slide: RenderSlide; sourceId: string } | null>
  /** the slide is reparsed: `sourceId` is the id of the diagram, or of what it was converted to; `node` is where the item acted on is */
  smartArtEdit: (
    op: SmartArtEditOp,
  ) => Promise<{ slide: RenderSlide; sourceId: string; node?: number[] } | null>
  /** Insert a renderer-generated bitmap (rasterized icon library etc.) */
  addImageBytes: (
    op: AddImageBytesOp,
  ) => Promise<
    { slide: RenderSlide; sourceId: string } | { error: 'unsupported'; ext: string } | null
  >
  /** Swap a picture's backing image in place (frame/z-order/effects survive) */
  replacePictureBytes: (
    op: ReplacePictureBytesOp,
  ) => Promise<RenderSlide | { error: 'unsupported'; ext: string } | null>
  /** Show the system dialog to pick a video/audio file and embed it into the current page */
  insertMedia: (
    slideIndex: number,
    kind: 'video' | 'audio',
    fitWidthPx: number,
  ) => Promise<{ slide: RenderSlide; sourceId: string } | null>
  /** Insert renderer-recorded or dropped media; placed centered on the slide or the drop point */
  addMediaBytes: (op: AddMediaBytesOp) => Promise<AddMediaResult | null>
  /** Read an audio/video element's media data (double-click playback); embedded media converts to dataUrl, external links return as-is */
  getMediaData: (
    slideIndex: number,
    sourceId: string,
  ) => Promise<{ kind: 'video' | 'audio'; dataUrl: string } | null>
  /** Show a dialog to pick a 3D model (.glb) and read it */
  pickModel3d: () => Promise<{ name: string; bytes: Uint8Array } | null>
  addModel3d: (op: AddModel3dOp) => Promise<{ slide: RenderSlide; sourceId: string } | null>
  /** A 3D model element's glTF binary */
  getModel3dData: (slideIndex: number, sourceId: string) => Promise<Uint8Array | null>
  setModel3dView: (op: SetModel3dViewOp) => Promise<RenderSlide | null>
  /** Set/clear an element hyperlink; the whole page's element ids update, requiring a whole-page replace and clearing the selection */
  setLink: (op: SetLinkOp) => Promise<RenderSlide | null>
  /** Read the element's current hyperlink (dialog echo) */
  getLink: (slideIndex: number, sourceId: string) => Promise<LinkTargetOp | null>
  /** All element hyperlinks on a slide (groups included) — slideshow click hit-testing */
  getSlideLinks: (slideIndex: number) => Promise<Array<{ sourceId: string; target: LinkTargetOp }>>
  /** Action Settings of one top-level object */
  getActions: (slideIndex: number, sourceId: string, groupId?: string) => Promise<ObjectActions>
  /** the slide is re-read: `sourceId` is the object's new id, `groupId` that of a member's group */
  setActions: (
    op: SetActionsOp,
  ) => Promise<{ slide: RenderSlide; sourceId: string; groupId?: string } | null>
  /** Every object of the slide with a click or mouse-over action, for the show */
  getSlideActions: (slideIndex: number) => Promise<Array<{ sourceId: string } & ObjectActions>>
  /** The WAV of an action's sound as a data URL */
  getActionSoundUrl: (slideIndex: number, rId: string) => Promise<string | null>
  /** Insert > Object: pick an Office file to embed; the token names it to insertObject */
  pickObjectFile: () => Promise<
    { token: string; name: string; ext: string; blocked?: undefined } | { blocked: true } | null
  >
  /**
   * `asContent`: the object went in showing its content, not the icon. `slideIndex` is
   * where the slide is now (drawing the content takes a moment, and slides may have moved).
   */
  insertObject: (op: InsertObjectOp) => Promise<{
    slide: RenderSlide
    slideIndex: number
    sourceId: string
    asContent: boolean
  } | null>
  /**
   * Opens a copy of the file embedded in an object with the system's app for it; what that
   * app saves to the copy goes back into the object. false when there is none.
   */
  openObject: (slideIndex: number, sourceId: string, labels: ActionFileLabels) => Promise<boolean>
  replaceInk: (op: ReplaceInkOp) => Promise<RenderSlide | null>
  /** Adds ink to several slides in one undo step; the slides come back re-rendered */
  addInkToSlides: (op: AddInkToSlidesOp) => Promise<RenderSlide[] | null>
  /** Deletes the given ink of several slides in one undo step; the slides come back re-rendered */
  deleteInk: (
    targets: Array<{ slideIndex: number; sourceIds: string[] }>,
  ) => Promise<RenderSlide[] | null>
  /** Insert > Screenshot: what the OS lets us capture (this window left out) */
  screenSources: () => Promise<{ status: 'ok' | 'denied'; sources: ScreenSourceInfo[] }>
  /** Grabs one source; `hideWindow` takes this window out of the picture first (Screen Clipping) */
  captureScreenSource: (op: {
    id: string
    hideWindow?: boolean
  }) => Promise<{ base64: string; width: number; height: number } | null>
  /** Run-level hyperlinks on a slide (resolved live); keyed by element + paragraph + run indexes */
  getRunLinks: (
    slideIndex: number,
  ) => Promise<
    Array<{ sourceId: string; paraIndex: number; runIndex: number; target: LinkTargetOp }>
  >
  /** Apply header/footer to all pages; returns the full RenderSlide set */
  applyHeaderFooter: (op: HeaderFooterOp) => Promise<RenderSlide[] | null>
  /** Current page footer state (dialog echo) */
  getHeaderFooter: (
    slideIndex: number,
  ) => Promise<{ footer: string | null; slideNum: boolean; date: string | null }>
  /** Header and Footer > Notes and Handouts as the deck has it */
  getPageHeaderFooter: () => Promise<PageHeaderFooter | null>
  /** Apply to All on that tab; false when nothing changed */
  applyPageHeaderFooter: (settings: PageHeaderFooter) => Promise<boolean>
  /** Apply a theme (color/font scheme); returns the reparsed full RenderSlide set, null = no-op, { error } = failed (state rolled back) */
  applyTheme: (op: ApplyThemeOp) => Promise<RenderSlide[] | { error: string } | null>
  /** the fonts Replace Fonts can act on: explicit ones on the slides and the theme's own */
  listReplaceableFonts: () => Promise<string[]>
  replaceFont: (op: ReplaceFontOp) => Promise<RenderSlide[] | { error: string } | null>
  /** the deck's theme colour scheme, or null when it has none */
  getThemeColors: () => Promise<{ name: string; colors: Record<string, string> } | null>
  /** the theme colour grid of the colour pickers, as this slide's theme draws it */
  getThemePalette: (slideIndex: number) => Promise<ThemePaletteCell[][] | null>
  /** One undo step; null when nothing changed */
  setThemeColors: (op: SetThemeColorsOp) => Promise<RenderSlide[] | null>
  /** Writes a copy of the deck as a .potx; the deck keeps its own file */
  saveAsTemplate: (
    defaultName: string,
    previewPng?: string,
  ) => Promise<{ ok: boolean; path?: string; error?: string }>
  /** Opens a .potx as a new untitled deck in this window: one of the templates folder by name, else one the reader picks */
  newFromTemplate: (fitWidthPx: number, fromGallery?: string) => Promise<OpenResult | null>
  listTemplates: () => Promise<TemplateEntry[]>
  getProperties: () => Promise<DeckPropertiesInfo | null>
  /** One undo step; false when nothing changed */
  setProperties: (changes: DeckPropertyChanges) => Promise<boolean>
  getReadOnly: () => Promise<ReadOnlyState>
  /** One undo step; false when nothing changed */
  setReadOnlyRecommended: (on: boolean) => Promise<boolean>
  /** The reader's answer to the recommendation, or Edit Anyway */
  setReadOnly: (on: boolean) => Promise<void>
  renameFile: (name: string) => Promise<FileMoveResult>
  /** null when the folder dialog was cancelled */
  moveFile: () => Promise<FileMoveResult | null>
  /** The languages of the text being edited, for the spelling check; null puts back what was set before */
  setSpellLanguages: (langs: string[] | null) => Promise<void>
  getShowSetup: () => Promise<ShowSetup | null>
  /** One undo step; false when nothing changed */
  setShowSetup: (setup: ShowSetup) => Promise<boolean>
  getCustomShows: () => Promise<StoredCustomShow[]>
  /** One undo step; false when nothing changed */
  setCustomShows: (shows: StoredCustomShow[]) => Promise<boolean>
  /** Set the transition effect (takes effect in PowerPoint shows of the saved pptx); returns success */
  setTransition: (op: SetTransitionOp) => Promise<boolean>
  /** The current page's transition effect (echoed on page switch) */
  getTransition: (slideIndex: number) => Promise<TransitionKind>
  /** `show`: asked by a running show, which may be playing a linked presentation */
  getTransitionInfo: (slideIndex: number, show?: true) => Promise<TransitionInfo>
  setTransitionOptions: (op: SetTransitionOptionsOp) => Promise<boolean>
  setTransitionSound: (op: SetTransitionSoundOp) => Promise<boolean>
  /** Other Sound…: a WAV file the user picks; null when the dialog is cancelled */
  pickSoundFile: (title: string) => Promise<{ name: string; wavBase64: string } | null>
  pickActionFile: (
    kind: 'file' | 'presentation',
    labels: { title: string; filter: string },
  ) => Promise<ActionFilePick | null>
  /** Asks, then opens the file a link names in the system's app for it; false when it did not open */
  openActionFile: (target: string, labels: ActionFileLabels) => Promise<boolean>
  /**
   * A show's link to another presentation: asks as openActionFile does, then hands
   * back the presentation to play in the show. null when it is not played here:
   * refused, missing, or a file only the system's app opens (which is then asked to).
   */
  openLinkedDeck: (link: LinkedDeckRef, labels: ActionFileLabels) => Promise<LinkedDeck | null>
  /**
   * The presentation openLinkedDeck handed back is about to play: from here until
   * closeLinkedDeck the show's reads (transitions, animations, links, media) answer for it.
   */
  activateLinkedDeck: () => Promise<boolean>
  /** The show left the presentation it linked to; `pendingOnly` drops one that never played */
  closeLinkedDeck: (pendingOnly?: boolean) => Promise<void>
  /** Keep on the ink question of the linked presentation playing: into the open deck, or into its file after asking to save it */
  keepLinkedDeckInk: (op: AddInkToSlidesOp) => Promise<LinkedInkKept>
  /** The linked presentation playing as it is now, with ink Keep put into it; null when none plays */
  getLinkedDeckSlides: () => Promise<RenderSlide[] | null>
  /** the slide's transition sound as a data URL for the show; null when it has none */
  getTransitionSoundUrl: (slideIndex: number) => Promise<string | null>
  /** The sound an effect of the slide plays, by its relationship id, as a data URL */
  getEffectSoundUrl: (slideIndex: number, rId: string) => Promise<string | null>
  /** Give every other slide the transition, direction, duration and advance settings of one slide, in one undo step; false when no slide was changed */
  applyTransitionToAll: (slideIndex: number) => Promise<boolean>
  getShowTiming: (slideIndex: number) => Promise<ShowTiming>
  /** Batch-write each page's auto-advance time (rehearsal timing save; the saved pptx auto-advances in PowerPoint shows); returns success */
  setAdvanceTimes: (op: SetAdvanceTimesOp) => Promise<boolean>
  /** Replaces the recorded slides' narration and advance time in one undo step; the whole deck back. */
  saveRecording: (op: SaveRecordingOp) => Promise<RenderSlide[] | null>
  clearNarration: (slideIndexes: number[]) => Promise<RenderSlide[] | null>
  /** The slide's narration script (its speaker notes when none is stored); null with neither */
  getNarration: (slideIndex: number) => Promise<NarrationView | null>
  getNarrationOverview: () => Promise<NarrationOverview[]>
  /** Writes scripts in one undo step; the whole deck back, null when nothing changed */
  setNarration: (edits: NarrationEdit[]) => Promise<RenderSlide[] | null>
  /** Whether the voice service can be used (signed in to Genspark) */
  narrationAvailable: () => Promise<boolean>
  narrationVoices: () => Promise<NarrationVoice[]>
  /** A sentence in a voice the app carries no clip of, as a data: URL; null when it cannot be spoken */
  narrationVoiceSample: (voice: string) => Promise<string | null>
  /** Generate was clicked for one of the two videos: counted in anonymous usage statistics */
  reportVideoGenerate: (kind: 'narrated' | 'film') => void
  /** The lines of a short film spoken, in order */
  filmSpeech: (op: FilmSpeechOp) => Promise<FilmSpeechResult>
  /** A picture a short film asks for, made */
  filmPicture: (op: FilmPictureOp) => Promise<FilmPictureResult>
  /** Whether pictures can be made here at all */
  filmCanPicture: () => Promise<boolean>
  /** Stops the speech and pictures being made for this window's film */
  filmCancel: () => Promise<void>
  narrationOwnVoice: () => Promise<NarrationOwnVoice>
  onNarrationOwnVoice: (handler: (state: NarrationOwnVoice) => void) => () => void
  /** Opens Settings where the user's own voice is recorded */
  openOwnVoiceSettings: () => Promise<boolean>
  /** The slide's narration as a data: URL, to listen to it in the pane */
  narrationAudio: (slideIndex: number) => Promise<string | null>
  /** Voices the sentences the narration does not say yet, one undo step for all slides */
  voiceNarration: (op: NarrationVoiceOp) => Promise<NarrationVoiceResult>
  cancelNarrationVoice: () => Promise<void>
  onNarrationProgress: (handler: (p: NarrationProgress) => void) => () => void
  /** Answers the voicing's question of how loud a clip is and how long it trails off */
  onNarrationLevel: (measure: (mp3: Uint8Array) => Promise<SpeechMeasure | null>) => () => void
  /** Asks the OS for the microphone where it gates it (macOS); false when refused. */
  microphoneAccess: () => Promise<boolean>
  /** The current page's animation list (read by the Animations tab / during shows) */
  getAnimations: (slideIndex: number, show?: true) => Promise<AnimationItem[]>
  /** Morph pairing keys of the current page's elements (matched against same-name/same-id elements on the previous page during morph tweening) */
  getShapeKeys: (slideIndex: number, show?: true) => Promise<ShapeKey[]>
  /** Overwrite-set the whole page's animation list (takes effect in PowerPoint shows of the saved pptx); returns success */
  setAnimations: (op: SetAnimationsOp) => Promise<boolean>
  /** Hide/unhide a slide; returns the updated page's RenderSlide (hidden flag), null on failure */
  setSlideHidden: (op: SetSlideHiddenOp) => Promise<RenderSlide | null>
  /** Hide/unhide a thumbnail selection in one undo step; returns a partial update */
  setSlidesHidden: (op: SetSlidesHiddenOp) => Promise<SlideUpdate | null>
  /** The current document's section list ([] when there are no sections) */
  getSections: () => Promise<SectionInfo[]>
  /** Overwrite-write the section structure; returns the updated section list */
  setSections: (sections: SectionInfo[]) => Promise<SectionInfo[] | null>
  /** Add a section before the given page; returns the updated section list, null on failure */
  addSection: (op: AddSectionOp) => Promise<SectionInfo[] | null>
  renameSection: (op: RenameSectionOp) => Promise<SectionInfo[] | null>
  /** Delete a section (keeping slides; pages merge into the adjacent section) */
  removeSection: (op: RemoveSectionOp) => Promise<SectionInfo[] | null>
  /** Delete the section header and every slide in it (one undo step); null when it would empty the deck */
  removeSectionSlides: (
    op: RemoveSectionSlidesOp,
  ) => Promise<(SlideUpdate & { sections: SectionInfo[] }) | null>
  /** Move a whole section up/down; slide order changes, returns a partial update and section list */
  moveSection: (op: MoveSectionOp) => Promise<(SlideUpdate & { sections: SectionInfo[] }) | null>
  /** Drag to reorder slides; returns a partial update and section list, null on failure */
  moveSlide: (op: MoveSlideOp) => Promise<(SlideUpdate & { sections: SectionInfo[] }) | null>
  /** Drag-reorder a thumbnail selection as one undo step */
  moveSlides: (op: MoveSlidesOp) => Promise<(SlideUpdate & { sections: SectionInfo[] }) | null>
  /** Plain text of the current page's speaker notes ('' when there are none) */
  getNotes: (slideIndex: number) => Promise<string>
  /** The equations in a page's notes: the line of getNotes each is on, its reading there, and its OMML */
  getNotesEquations: (slideIndex: number) => Promise<NotesEquation[]>
  /** Overwrite-write notes (into the pptx's notesSlide part); returns success */
  setNotes: (op: SetNotesOp) => Promise<boolean>
  /** All comments on a page (in add order) */
  getComments: (slideIndex: number) => Promise<SlideComment[]>
  /** Add a comment; returns the page's updated comment list, null on failure */
  addComment: (op: AddCommentOp) => Promise<SlideComment[] | null>
  /** Delete a comment; returns the page's updated comment list, null on failure */
  deleteComment: (op: DeleteCommentOp) => Promise<SlideComment[] | null>
  /** System clipboard while text-editing (webContents.cut/copy/paste, for menu command echo) */
  nativeClipboard: (op: NativeClipboardOp) => Promise<void>
  /** macOS: the system Character Viewer, which types into the focused text; false where there is none */
  showCharacterViewer: () => Promise<boolean>
  /** Nestable history transaction; all edits between begin/end become one undo step.
      The outermost end registers an AI rollback point and returns its id (null when nothing changed). */
  beginHistoryBatch: () => Promise<boolean>
  endHistoryBatch: () => Promise<number | null>
  /** Apply an edit script's collected primitives as ONE atomic op transaction (the executor rolls back on any failure); returns the rebuilt slide or a guided error */
  applyEditScript: (
    op: ApplyEditScriptOp,
  ) => Promise<{ slide: RenderSlide; notes?: string[] } | { error: string } | null>
  /** AI batch surface: apply raw ops as one transaction (atomic/per_op, dry-run supported) */
  applyTxn: (op: ApplyTxnOp) => Promise<ApplyTxnResult | null>
  /** Roll the deck back to an AI rollback point; returns the restored full RenderSlide array, null when the id is unknown */
  aiSnapshotRestore: (id: number) => Promise<RenderSlide[] | null>
  /** Undo/redo (main-process snapshot history): returns the restored full RenderSlide array, null when nothing to undo */
  undo: () => Promise<RenderSlide[] | null>
  redo: () => Promise<RenderSlide[] | null>
  // slides: after saving, the main process reopens the file (clears dirty + refreshes byte
  // anchors) and all element ids update; the renderer must replace its RenderSlide with this,
  // or old sourceIds dangle and later edits silently fail
  /** Table style edit (works for tables created by this app or already modeled); returns the updated page */
  /** sourceId: the table's new element id after reparse (the renderer uses it to keep the selection), null on error */
  editTableStyle: (
    op: EditTableStyleOp,
  ) => Promise<{ slide: RenderSlide; sourceId: string | null } | null>
  /** Chart edit (charts created by this app, rebuilds the chart part); returns the updated page */
  /** sourceId: the chart's new element id after reparse (the renderer uses it to keep the selection), null on error; groupId: its group's new id when it is a member */
  editChart: (
    op: EditChartOp,
  ) => Promise<{ slide: RenderSlide; sourceId: string | null; groupId?: string } | null>
  /** Theme-derived chart color schemes (colorful + mono gradients; pass key to EditChartOp.colorScheme) */
  getChartColorSchemes: () => Promise<Array<{
    key: string
    label: string
    colors: string[]
  }> | null>
  /** Read the chart's current data (dialog echo) */
  getChartData: (
    slideIndex: number,
    sourceId: string,
    groupId?: string,
  ) => Promise<{
    kind: string
    title: string
    categories: string[]
    series: Array<{ name: string; values: number[] }>
    seriesColors: Array<string | undefined>
    pointColors: Array<Array<string | undefined> | undefined>
    /** Rows of `series` that hold a bubble series' sizes */
    sizeRows: number[]
    /** 3-D columns and bars: the solid each series is drawn as */
    seriesShapes?: Array<
      'box' | 'cylinder' | 'cone' | 'coneToMax' | 'pyramid' | 'pyramidToMax' | null
    >
  } | null>
  /** Export as images: shows the directory picker dialog, cancel returns null */
  pickExportDir: () => Promise<string | null>
  /** Write each page PNG to disk as <baseName>-01.png …; returns the written paths */
  exportImages: (op: ExportImagesOp) => Promise<ExportImagesResult>
  /** Export as PDF: shows the save dialog for the target path, cancel returns null */
  pickExportPdfPath: (defaultName: string) => Promise<string | null>
  /** Export as video: shows the save dialog for the .mp4 path, cancel returns null */
  pickExportVideoPath: (defaultName: string) => Promise<string | null>
  /** Open the video file for streamed writes; returns a handle id */
  videoFileOpen: (path: string) => Promise<number>
  videoFileWrite: (op: VideoFileWrite) => Promise<void>
  /** Close the handle; discard=true also deletes the (cancelled/failed) file */
  videoFileClose: (id: number, discard: boolean) => Promise<void>
  /** Save as Picture: save dialog + write of the selection PNG */
  savePicture: (op: SavePictureOp) => Promise<SavePictureResult>
  /** Main process printToPDF via a hidden window, written to disk */
  exportPdf: (op: ExportPdfOp) => Promise<ExportPdfResult>
  /** Print: with job = silent (macOS named printers spool through lp); without = system dialog */
  printSlides: (op: PrintSlidesOp) => Promise<{ ok: boolean; error?: string }>
  /** installed printers for the in-app print dialog */
  listPrinters: () => Promise<PrinterInfo[]>
  /** the driver option groups a queue advertises (quality, color, media type); empty when none */
  printerOptions: (queue: string) => Promise<PrinterOption[]>
  save: () => Promise<{ ok: boolean; path?: string; error?: string; slides?: RenderSlide[] }>
  saveAs: (
    defaultName: string,
  ) => Promise<{ ok: boolean; path?: string; error?: string; slides?: RenderSlide[] }>
  /** The close guard chose "Save": the main process asks the renderer to run the full save flow */
  onCloseSaveRequest: (handler: () => void) => () => void
  /** Undo/redo stack occupancy pushed by the main process (drives the QAT button gray states) */
  onHistoryChanged: (handler: (state: { canUndo: boolean; canRedo: boolean }) => void) => () => void
  /** Another window attached to the same file changed the deck (shared session): fresh render state to apply */
  onDeckChanged: (handler: (state: DeckChange) => void) => () => void
  reportCloseSaveResult: (ok: boolean) => void
  /** Mirror the autosave toggle state to the main process: files with it on save silently on close, no dialog */
  setAutoSavePref: (on: boolean) => void
  isDirty: () => Promise<boolean>
  getRecentFiles: () => Promise<string[]>
  /** viaKey: true for the item's chord, false for a click on it, absent when the source is unknown */
  onMenuCommand: (
    handler: (command: MenuCommand, payload?: string, viaKey?: boolean) => void,
  ) => () => void
  /** tells the menu bar which toggle commands are on */
  reportCommandState: (state: CommandMenuState) => void
  onExternalPicture: (handler: (request: ExternalPictureRequest) => void) => () => void
  reportExternalPicture: (requestId: string, ok: boolean) => void
  onOpened: (handler: (result: OpenResult) => void) => () => void
  /** The file was renamed externally (shell Home list rename) — pushes the new path, the renderer updates the title bar */
  onRenamed: (handler: (newPath: string) => void) => () => void
  /** another window of this deck switched it between read-only and editable */
  onReadOnly: (handler: (readOnly: boolean) => void) => () => void
  /** an edit was refused because the deck is open read-only */
  onReadOnlyBlocked: (handler: () => void) => () => void
  getAiSettings: () => Promise<AiSettings>
  setAiSettings: (settings: AiSettings) => Promise<void>
  /** ai-settings.json was rewritten by any renderer; re-read it */
  onAiSettingsChanged: (handler: () => void) => () => void
  /** shell only: switch to Home and open Settings › AI Model (rejects in standalone) */
  openAiModelSettings: () => Promise<void>
  /** shell only: switch to Home and open Settings › Integrations (the skills list) */
  openSkillsSettings: () => Promise<void>
  /** the skills installed into GenOffice's own folder */
  skillsList: () => Promise<UserSkillEntry[]>
  /** one installed skill's body, by name; the main process resolves the path */
  skillText: (name: string) => Promise<string>
  aiStream: (request: AiStreamRequest) => Promise<void>
  aiStreamCancel: (requestId: string) => Promise<void>
  /** Genspark account status (gsk login state); with withEmail also fetches the email (needs a network request, slower) */
  aiGskStatus: (withEmail?: boolean) => Promise<GenSparkAccountStatus>
  /** Open the browser to log into Genspark (fire-and-forget; aiGskStatus turns logged-in once done) */
  aiGskLogin: () => Promise<void>
  /** A browser-approved Genspark login landed (whichever surface started it) */
  onGskLoginLanded: (handler: () => void) => () => void
  /** Record a run that ended without a usable reply, for post-mortem (fire-and-forget, never throws) */
  aiLogRunFailure: (entry: AiRunFailure) => Promise<void>
  webSearch: (
    query: string,
    maxResults?: number,
  ) => Promise<{
    results: Array<{ title: string; url: string; snippet: string }>
    answer?: string
    method: string
    /** failure reason when method === 'error' */
    error?: string
  }>
  imageSearch: (
    query: string,
    maxResults?: number,
  ) => Promise<{
    images: Array<{
      title: string
      imageUrl: string
      sourceUrl: string
      source: string
      width?: number
      height?: number
    }>
    method: string
    /** failure reason when method === 'error' */
    error?: string
  }>
  insertImageUrl: (op: {
    slideIndex: number
    url?: string
    /** raw base64 of a user attachment (attachment:// reference) — no network fetch */
    base64?: string
    ext?: string
    xPx: number
    yPx: number
    wPx: number
    hPx: number
    fitWidthPx: number
  }) => Promise<{ slide: RenderSlide; sourceId: string } | null>
  /** Download a URL and swap it into an existing picture in place (frame/z-order/effects survive) */
  replacePictureUrl: (op: {
    slideIndex: number
    sourceId: string
    url?: string
    /** raw base64 of a user attachment (attachment:// reference) — no network fetch */
    base64?: string
    ext?: string
    keepSrcRect?: boolean
  }) => Promise<RenderSlide | null>
  /** gsk (Genspark) AI image generation/editing, returns the image URL (error prompts login when logged out) */
  generateImage: (op: {
    prompt: string
    model?: string
    referenceImageUrls?: string[]
    aspectRatio?: string
    imageSize?: string
    transparentBackground?: boolean
  }) => Promise<{ url?: string; error?: string }>
  /** gsk (Genspark) media analysis: image/audio/video content understanding, returns analysis text */
  analyzeMedia: (op: {
    mediaUrls: string[]
    requirements: string
  }) => Promise<{ text?: string; error?: string }>
  /** gsk availability: installed and logged in (for UI/tools to prompt login) */
  gskStatus: () => Promise<{ available: boolean; email?: string }>
  onAiStream: (handler: (chunk: AiStreamChunk) => void) => () => void
  /** Style Skill sidecar: write styleSkill to a same-named .styleskill.json next to the draft */
  saveStyleSidecar: (data: {
    topic: string
    styleSkill: string
    createdAt: string
    coreHook?: string
  }) => Promise<{ ok: boolean }>
  /** The style the open deck was generated with, read back from its sidecar; null without one */
  loadStyleSidecar: () => Promise<{ topic?: string; styleSkill: string; coreHook?: string } | null>
  /** Store styleSkill in userData/style-templates/<name>.json */
  saveStyleTemplate: (
    name: string,
    data: {
      topic: string
      styleSkill: string
      createdAt: string
      /** Deck chrome skeleton extracted at save time (layout-skeleton.ts); absent in older templates */
      layout?: LayoutSkeleton
    },
  ) => Promise<{ ok: boolean; error?: string }>
  /** AI create_document: a new standalone file in the default save folder, opened in a new tab */
  createDocument: (request: CreateDocumentRequest) => Promise<CreateDocumentResult>
  /** List saved Style templates */
  listStyleTemplates: () => Promise<Array<{ name: string; topic: string; createdAt: string }>>
  /** Load a given Style template's content */
  loadStyleTemplate: (name: string) => Promise<{
    ok: boolean
    styleSkill?: string
    topic?: string
    layout?: LayoutSkeleton
    error?: string
  }>
  /** New blank page (with a specific layout): inserted after slide sourceIndex, rels pointing at the chosen layout */
  addSlideWithLayout: (
    op: AddSlideWithLayoutOp,
  ) => Promise<(SlideUpdate & { index: number }) | null>
  /** Query the current pptx's slideLayout list (for the new-slide dropdown panel) */
  getLayouts: () => Promise<GetLayoutsResult | null>
  // ── Master edit view ──────────────────────────────────────────────
  /** Enter master view: returns render trees of [master, ...layouts]; items[0] is the current edit target */
  masterEnter: (fitWidthPx: number, view?: MasterViewKind) => Promise<MasterEnterResult | null>
  masterSetPlaceholder: (op: MasterSetPlaceholderOp) => Promise<RenderSlide | null>
  /** Handout Master's Slides Per Page and Handout Orientation, as the file has them */
  handoutSetup: () => Promise<HandoutSetup | null>
  /** Change them from the open handout master; the master comes back laid out on the page as it now is */
  masterSetHandoutSetup: (op: Pick<HandoutSetup, 'orientation'>) => Promise<RenderSlide | null>
  /** Header, date, footer and page number of each given slide's notes page */
  notesPageTexts: (slideIndexes: number[]) => Promise<NotesPageText[][]>
  /** the header, date, footer and page number of each printed handout page, first page first */
  handoutPageTexts: (pages: number) => Promise<HandoutPageTexts | null>
  /** Where the notes master puts the slide image and the notes: the deck's own, else PowerPoint's default one */
  notesPageFrames: () => Promise<NotesFramesInfo | null>
  /** Switch the edit target part (re-parses that part) */
  masterOpen: (partPath: string) => Promise<RenderSlide | null>
  /** Exit master view: returns the full RenderSlide set rebuilt along the new inheritance chain */
  masterClose: () => Promise<RenderSlide[] | null>
  masterEditText: (op: MasterEditTextOp) => Promise<RenderSlide | null>
  masterEditTransform: (op: MasterEditTransformOp) => Promise<RenderSlide | null>
  masterEditFill: (op: MasterEditFillOp) => Promise<RenderSlide | null>
  masterEditStroke: (op: MasterEditStrokeOp) => Promise<RenderSlide | null>
  masterDeleteElement: (op: MasterDeleteElementOp) => Promise<RenderSlide | null>
  /** Insert a text box / preset shape / line onto the current master/layout part */
  masterAddElement: (
    op: MasterAddElementOp,
  ) => Promise<{ slide: RenderSlide; sourceId: string } | null>
  // ── Presenter-view multi-screen show ────────────────────────────────
  /** Enter presenter view: detects multiple displays and opens a fullscreen audience show window on the external screen (sharing this session's document) */
  presenterStart: () => Promise<{ audience: boolean }>
  /** Broadcast show state to the audience window (fire-and-forget) */
  presenterSync: (state: ShowSyncState) => void
  /** Broadcast ink/laser events to the audience window */
  presenterInk: (ev: ShowInkEvent) => void
  /** Swap the displays of the presenter/audience windows; returns false with no audience window or same screen */
  presenterSwap: () => Promise<boolean>
  /** Exit presenter view: close the audience window */
  presenterEnd: () => Promise<void>
  /** Audience window: fetch the presenter's most recent sync state (re-sent when mounting after the broadcast) */
  audienceReady: () => Promise<ShowSyncState | null>
  /** Audience window: send navigation actions back to the presenter */
  audienceNav: (action: AudienceNavAction) => void
  /** Audience window: subscribe to presenter sync state */
  onShowSync: (handler: (state: ShowSyncState) => void) => () => void
  /** Audience window: subscribe to ink/laser events */
  onShowInk: (handler: (ev: ShowInkEvent) => void) => () => void
  /** Presenter: subscribe to navigation actions sent back by the audience window */
  onAudienceNav: (handler: (action: AudienceNavAction) => void) => () => void
  /** Presenter: notified when the external audience window connects or disconnects (display hot-plug) */
  onPresenterAudienceChanged: (handler: (hasAudience: boolean) => void) => () => void
}

declare global {
  interface Window {
    slidesApi: SlidesApi
    desktop: DesktopFilesApi
  }
}

export interface UserSkillEntry {
  name: string
  description: string
  relevant: boolean
}
