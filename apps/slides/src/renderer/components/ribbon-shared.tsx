/**
 * Shared pieces of the slides ribbon: the Props contract, common constants,
 * small layout components, and the RibbonTabCtx bundle handed to the
 * extracted tab components.
 */
import type { NarrationState } from '../narration/use-narration'
import { RibbonGroup } from '@genoffice/ui/ribbon-group'
import type { Dispatch, MouseEvent as ReactMouseEvent, ReactNode, SetStateAction } from 'react'
import type {
  AnimEffectKind,
  AnimTrigger,
  AnimationItem,
  EditChartOp,
  EditTableStyleOp,
  GetLayoutsResult,
  GradientFillSpec,
  SchemeFillSpec,
  InsertKind,
  TransitionInfo,
  PictureFormatPatch,
  SetEffectsPatch,
  MergeShapesMode,
  TextEffectsPatch,
  TransitionKind,
  TransitionVariant,
  TextVert,
} from '../../shared/ipc'
import type { InkTool } from '../ink'
import type { EraserKind } from '../ink-erase'
import type { InkPreset } from '../ink-presets'
import type { ThemeColorPick, WordArtPreset } from '@genoffice/ui'
import type { StylePreview } from '../style-preview'
import type { EffectPaneSection } from '../effect-presets'
import type { ChartPresetDef, IconDef, SmartArtDef } from '../insert-presets'
import type { ZoomMode } from '../zoom-actions'
import type { SlideThemePreset } from '../themes'
import type { ThemeScheme } from '../theme-variants'
import type { ChartStyleInfo } from '@genoffice/pptx-render'
import { BUILTIN_FONT_FAMILIES } from '@genoffice/ui'
import type { Model3dRotation } from '@genoffice/pptx-engine/model3d'
import type { ContextElementType, ContextTabRequest } from './context-tabs'
import type { DiagramNode, SmartArtPick } from '../smartart-design'
import type { CommandId } from '../../shared/commands'
import type { ArrangeState } from '../commands/arrange-menu'
import type { AnimSequence } from '../animation-actions'
import type { AnimSelectionText } from '../anim-gallery'
import type { AnimOptionPatch } from '../anim-effect-options'
import type { PathDrawKind } from '../motion-path-edit'
import type { CropCommand } from '../picture-format-actions'
import type { PictureEffectHost } from './RibbonPictureMenus'
import { FL_BIG, FL_STACK } from '@genoffice/ui/ribbon-metrics'
import { useI18n } from '../i18n/locale'
import type { TextFmtState } from '../text-fmt-state'
import { layoutLabel } from '../layout-names'
import { TEXT_DIRECTIONS } from '../text-direction'
import { MenuPreview, Mg } from './menu-glyphs'

export type InsertDropKey =
  | 'shapes'
  | 'icons'
  | 'chart'
  | 'smartart'
  | 'wordart'
  | 'zoom'
  | 'addanim'
  | 'section'
  | 'tableDelete'
  | 'audio'
  | 'equation'
  | 'hideInk'
  | 'tableSelect'
  | 'clearRecording'
  | 'paste'
  | 'copy'
  | 'columns'
  | 'saAddShape'
  | 'saBranch'
  | 'saLayouts'
  | 'saColors'
  | 'saStyles'
  | 'saConvert'
  | 'narrSettings'
  | 'transEffect'
  | 'transMore'
  | 'animMore-entr'
  | 'animMore-emph'
  | 'animMore-exit'
  | 'animMore-path'
  | 'animPreview'
  | 'animEffect'
  | 'animTrigger'
  | 'picCorrections'
  | 'picColor'
  | 'picArtistic'
  | 'picChange'
  | 'picQuality'
  | 'picCrop'
  | 'picReset'
  | 'picStyles'
  | 'picEffects'
  | 'shapeEffects'
  | 'textEffects'
  | 'mergeShapes'
  | 'textFill'
  | 'textOutline'
  | 'shpEdit'
  | 'shpForward'
  | 'shpBackward'
  | 'shpReorder'
  | 'shpAlign'
  | 'shpGroup'
  | 'shpRotate'
  | 'cellMargins'
  | 'textDirection'
  | 'alignText'
  | 'convertSmartArt'
  | 'aiActions'
  | 'variants'
  | 'bulletLib'
  | 'numberLib'
  | 'themesMore'

/** big buttons: Office's 32px glyph (@genoffice/ui ribbon-metrics FL_BIG) */
export const BIG = FL_BIG
/** glyph size of a stacked small row and of a menu row: 16px (FL_STACK) */
export const STACK_ICON = FL_STACK

export type FormatCmd =
  | 'bold'
  | 'italic'
  | 'underline'
  | 'strikeThrough'
  | 'superscript'
  | 'subscript'
  | 'removeFormat'
  | 'fontSizeUp'
  | 'fontSizeDown'

/** View modes: normal editing / outline / slide sorter / reading view. */
export type SlidesViewMode = 'normal' | 'outline' | 'sorter' | 'notes' | 'reading'

/** Font dropdown candidates: the suite-wide list shared with docs and sheets
 * (Windows + macOS + Noto names; the current font is inserted first when not in the list) */
export const FONT_FAMILIES = BUILTIN_FONT_FAMILIES

/** Font size dropdown candidates (pt): the same ladder grow/shrink font walks */
export { FONT_SIZES } from '@genoffice/pptx-ops/font-size'

/** Font color palette (applied with onMouseDown while editing, so the native picker doesn't steal focus and commit the edit) */
export const TEXT_COLORS = [
  '#000000',
  '#5A5A5A',
  '#FFFFFF',
  '#C43E1C',
  '#E97132',
  '#FFC000',
  '#4EA72E',
  '#0F9ED5',
  '#0A50A1',
  '#7030A0',
]

/** Accent colors for the shape style presets (chromatic TEXT_COLORS subset + neutral) */
const STYLE_ACCENTS = [
  '#5A5A5A',
  '#C43E1C',
  '#E97132',
  '#FFC000',
  '#4EA72E',
  '#0F9ED5',
  '#0A50A1',
  '#7030A0',
]

/** Blend a hex color toward white (f > 0) or black (f < 0) */
function shade(hex: string, f: number): string {
  const n = parseInt(hex.slice(1), 16)
  const ch = (v: number) => Math.round(f >= 0 ? v + (255 - v) * f : v * (1 + f))
  const rgb = (ch((n >> 16) & 255) << 16) | (ch((n >> 8) & 255) << 8) | ch(n & 255) | (1 << 24)
  return `#${rgb.toString(16).slice(1).toUpperCase()}`
}

export interface ShapeStylePreset {
  fill: string
  stroke: string
  /** OOXML prstDash preset; absent = solid */
  dash?: string
}

/** WPS/PowerPoint-like shape style presets: outlined / soft fill / solid rows */
export const SHAPE_STYLE_PRESETS: ShapeStylePreset[] = [
  ...STYLE_ACCENTS.map((c) => ({ fill: '#FFFFFF', stroke: c })),
  ...STYLE_ACCENTS.map((c) => ({ fill: shade(c, 0.8), stroke: c })),
  ...STYLE_ACCENTS.map((c) => ({ fill: c, stroke: shade(c, -0.35) })),
]

/** Ribbon shape-style gallery: the base presets plus a dashed-outline row */
export const RIBBON_SHAPE_STYLES: ShapeStylePreset[] = [
  ...SHAPE_STYLE_PRESETS,
  ...STYLE_ACCENTS.map((c) => ({ fill: '#FFFFFF', stroke: c, dash: 'dash' })),
]

/**
 * The ribbon's ⌄, as on the Docs band: Word for Mac's 6 x 4px
 * chevron on a ~1.5px line (CARET_WIDTH / CARET_HEIGHT in
 * @genoffice/ui/ribbon-metrics) — a 10.1 x 6 unit chevron on a 3.2 unit line
 * in an 11px box. Its darker caret ink is the stylesheet's.
 */
export function RbCaret() {
  return (
    <svg
      className="rb-caret"
      width="11"
      height="11"
      viewBox="0 0 24 24"
      fill="none"
      aria-hidden="true"
    >
      <path
        d="M6.94 8.98 12 15.02 17.06 8.98"
        stroke="currentColor"
        strokeWidth="3.2"
        strokeLinecap="round"
        strokeLinejoin="round"
      />
    </svg>
  )
}

/** What PowerPoint's New Slide menu lists under the layouts */
export function NewSlideMore({ onRun }: { onRun: (cmd: CommandId) => void }) {
  const { t } = useI18n()
  return (
    <div className="rb-menu rb-layout-more">
      <div className="rb-menu-sep" />
      {(
        [
          ['duplicate-slide', 'appCtxDuplicateSlide', 'duplicateSlide'],
          ['import-outline', 'ribbonOutlineMenu', 'outline'],
          ['reuse-slides', 'ribbonReuseSlidesMenu', 'reuseSlides'],
        ] as const
      ).map(([cmd, labelKey, glyph]) => (
        <button key={cmd} onClick={() => onRun(cmd)}>
          <Mg name={glyph} />
          {t(labelKey)}
        </button>
      ))}
    </div>
  )
}

/** Layout candidates with placeholder-sketch previews (new-slide dropdown + layout picker) */
export function LayoutList({
  layouts,
  size,
  onPick,
}: {
  layouts: GetLayoutsResult['layouts'] | null
  size: GetLayoutsResult['size'] | null
  onPick: (path: string) => void
}) {
  const { t } = useI18n()
  const W = 120
  const H = 68 // preview box (px)
  const cx = size?.cx || 9144000
  const cy = size?.cy || 5143500
  const list = layouts ?? []
  return (
    <div className="rb-layout-list">
      {list.map((lay) => {
        const name = layoutLabel(lay.name, t)
        return (
          <button
            key={lay.path}
            className="rb-layout-item"
            onClick={() => onPick(lay.path)}
            data-tip={name}
          >
            <div className="rb-layout-preview">
              {lay.placeholders.map((ph, i) => (
                <div
                  key={i}
                  className="rb-layout-ph"
                  style={{
                    left: Math.round((ph.x / cx) * W),
                    top: Math.round((ph.y / cy) * H),
                    width: Math.max(8, Math.round((ph.cx / cx) * W)),
                    height: Math.max(6, Math.round((ph.cy / cy) * H)),
                  }}
                >
                  <span>
                    {ph.type === 'title' || ph.type === 'ctrTitle'
                      ? 'T'
                      : ph.type === 'body' || ph.type === 'obj'
                        ? '≡'
                        : ''}
                  </span>
                </div>
              ))}
            </div>
            <div className="rb-layout-name">{name}</div>
          </button>
        )
      })}
      {list.length === 0 && <div className="rb-layout-empty">{t('ribbonNoLayouts')}</div>}
    </div>
  )
}

/** Every ribbon popup that participates in "one popup at a time". */
export type RibbonPanelKey =
  | 'file'
  | 'color'
  | 'font'
  | 'size'
  | 'lineSpacing'
  | 'para'
  | 'layoutPick'
  | 'slideSize'
  | 'transparency'
  | 'pictureBorder'
  | 'changeShape'
  | 'shapeStyle'
  | 'shapeFill'
  | 'table'
  | 'layout'
  | 'translate'
  | 'arrange'
  | 'insert'
  | 'chart'
  | 'pen'
  | 'slideShow'
  | 'record'

/** Ribbon popups are mutually exclusive: a trigger closes every sibling popup
 *  on mousedown, before its own click-toggle runs. A trigger rendered inside
 *  another popup (the paragraph panel) keeps its anchor open: closing it would
 *  unmount the popup being opened. */
export function closeSiblingPanels(
  e: ReactMouseEvent<HTMLElement>,
  closePanels: (keep: RibbonPanelKey[]) => void,
  own: RibbonPanelKey,
): void {
  const nested = e.currentTarget.closest('.rb-drop') != null
  closePanels(nested ? [own, 'para'] : [own])
}

export function Group({
  label,
  children,
  groupId,
  icon,
}: {
  /** what the group is called once it folds into one button */
  label: string
  children: ReactNode
  /** identity for the tab's fit order (ribbon-fit.ts) */
  groupId?: string
  /** the folded button's glyph; by default the group's first one */
  icon?: ReactNode
}) {
  return (
    <RibbonGroup id={groupId ?? label} label={label} icon={icon}>
      {children}
    </RibbonGroup>
  )
}

export interface Props {
  hasDoc: boolean
  /** the file carries File > Always Open Read-Only */
  readOnlyRecommended?: boolean
  /** the deck is open read-only: the controls take no input, the tabs and the File menu still do */
  locked?: boolean
  /** True when no slide has real content — the one-click AI actions grey out then */
  deckEmpty: boolean
  /** Undo/redo stack occupancy (pushed from the main process): the QAT buttons grey out when empty */
  canUndo: boolean
  canRedo: boolean
  /** Open file name (shown on the right of the tab row; the title bar row was removed) */
  dirty: boolean
  editing: boolean
  autoSave: boolean
  onAutoSaveChange: (on: boolean) => void
  onOpen: () => void
  onSave: () => void
  onUndo: () => void
  onRedo: () => void
  onSaveAs: () => void
  /** Ask the model for a name, then open Save As with it prefilled */
  onNameWithAi: () => void
  /** Export as PDF (hidden slides skipped) */
  onExportPdf: () => void
  onPrint: () => void
  /** Export as images (one PNG per page, hidden slides skipped) */
  onExportImages: () => void
  /** Export as images (one JPG per page, hidden slides skipped) */
  onExportImagesJpg: () => void
  /** Export as video (MP4 of the show, hidden slides skipped) */
  onExportVideo: () => void
  onFormat: (cmd: FormatCmd) => void
  zoom: number
  onZoom: (z: number | ((current: number) => number)) => void
  showThumbs: boolean
  onToggleThumbs: () => void
  aiOpen: boolean
  onToggleAi: () => void
  /** Push a preset instruction to the AI panel and expand it (autoRun executes immediately) */
  /** slideShot: attach the current slide's rendering so the model sees the page (AI Beautify) */
  onAiPreset: (text: string, opts?: { slideShot?: boolean }) => void
  /** Shape gallery / Text Box pick: enter canvas draw mode (crosshair; click = default size, drag = custom, Esc cancels) */
  onPickShape: (kind: InsertKind) => void
  /** Open the image picker dialog and insert into the current page */
  onInsertImage: () => void
  /** Open the format-background pane (solid/gradient/picture background, hide background graphics, apply to all, reset) */
  onFormatBackground: () => void
  /** Apply a built-in theme (colors + font scheme, applied to all pages) */
  onApplyTheme: (preset: SlideThemePreset) => void
  /** The deck's theme colour scheme, null until read or when the deck has none */
  themeScheme: ThemeScheme | null
  /** Apply a variant: the theme's colour scheme alone */
  onApplyVariant: (scheme: ThemeScheme) => void
  /** New blank slide (inherits the current page's layout background, empty content) */
  onAddSlide: () => void
  /** New slide with a given layout */
  onAddSlideWithLayout: (layoutPath: string) => void
  /** Add a section (before the current page, modeled on PowerPoint Home tab "Section") */
  onAddSection: () => void
  /** The current pptx's layout list (null = not loaded) */
  layouts: GetLayoutsResult['layouts'] | null
  /** Slide size (EMU) for normalizing layout previews */
  layoutSize: GetLayoutsResult['size'] | null
  formatOpen: boolean
  onToggleFormat: () => void
  hasSelection: boolean
  /** Whether the selection contains text-capable elements (text boxes/shapes/tables): font group availability outside editing (pictures/charts etc. grayed) */
  hasTextSelection: boolean
  canPaste: boolean
  onCopy: () => void
  onCut: () => void
  onPaste: () => void
  /** Format painter: whether a format has been copied */
  hasBrushFormat: boolean
  /** Format painter current mode (null=inactive; 'once'=single; 'continuous'=continuous) */
  brushMode: 'once' | 'continuous' | null
  /** Format painter button single click */
  onFormatBrushClick: () => void
  /** Format painter button double click (enters continuous mode) */
  onFormatBrushDoubleClick: () => void
  /** Editing: selection font color (execCommand) */
  onTextColor: (hex: string, theme?: ThemeColorPick) => void
  /** Font group display: font/size of the current selection (editing) or aggregated from selected elements' text (null with no document) */
  curFontFamily: string | null
  curFontSizePt: number | null
  /** Mixed selection font sizes (shown as "min+") */
  curFontSizeMixed?: boolean
  /** Current bullet char of the selection for the bullet gallery ('' = no bullet; null = mixed/unknown, nothing highlighted) */
  curBulletChar: string | null
  /** Current paragraph alignment of the selection ('left' when unset; null = mixed/no text, nothing highlighted) */
  curAlign: 'left' | 'center' | 'right' | 'justify' | null
  /** Effective base direction of the selection's paragraphs (null = mixed/no text, nothing highlighted) */
  curRtl: boolean | null
  /** Bold / Italic / Underline / Strikethrough / Super- / Subscript in force (pressed plates); null = nothing pressed */
  curTextFmt?: TextFmtState | null
  /** a Font-row toggle ran while editing: re-read the pressed states */
  onTextFmtChanged?: () => void
  /** Editing: change the selection's font / set size (pt) */
  onFontFamily: (family: string) => void
  onFontSize: (pt: number) => void
  /** Paragraph alignment: execCommand while editing, element-level op when elements are selected */
  onAlign: (align: 'left' | 'center' | 'right' | 'justify') => void
  /** Paragraph base direction toggle (selection while editing, element-level otherwise) */
  onDirection: (rtl: boolean) => void
  /** Strikethrough: element-level toggle when selected but not editing (editing goes through onFormat) */
  onStrike: () => void
  /** B/I/U element-level toggle (when selected but not editing) */
  onTextToggle: (kind: 'bold' | 'italic' | 'underline') => void
  /** Element-level font color (selected but not editing; editing goes through onTextColor) */
  onElementTextColor: (hex: string, theme?: ThemeColorPick) => void
  /** Open the find/replace panel (⌘F) */
  onFindReplace: () => void
  /** Animation "by paragraph" toggle (entrance effects split into one per paragraph) */
  /** Effect Options > Sequence of the effect shown, or what the next one applied will use */
  animSequence: AnimSequence
  onAnimSequence: (mode: AnimSequence) => void
  /** the object the Effect Options are for holds text: Sequence applies */
  animHasText: boolean
  autoPreview: boolean
  onToggleAutoPreview: () => void
  /** Switch the current page's layout / reset layout (placeholders back in position) */
  onSetLayout: (layoutPath: string) => void
  /** Slide size (EMU); the menu reads the current size when it opens, to mark the preset and orientation */
  onSlideSize: (cx: number, cy: number) => void
  getSlideSize: () => Promise<{ cx: number; cy: number } | null>
  /** Slide Size › Custom Size… */
  onCustomSlideSize: () => void
  /** Element-level paragraph format (bullets/numbering/line spacing) */
  onParagraphFormat: (patch: {
    bullet?: 'char' | 'number' | 'blip' | 'none'
    bulletChar?: string
    bulletFont?: string
    numType?: string
    startAt?: number
    bulletImage?: { base64: string; ext: string }
    bulletHangEmu?: number
    bulletSizePct?: number
    bulletColor?: string
    lineSpacingPct?: number
    spaceBeforePt?: number
    spaceAfterPt?: number
    indentDelta?: 1 | -1
  }) => void
  onInsertTable: (rows: number, cols: number) => void
  /** Current page's transition effect (for display) */
  transition: TransitionKind
  /** Set the transition effect; allSlides=true applies to all pages */
  onTransition: (kind: TransitionKind, allSlides: boolean) => void
  /** Direction, duration and advance settings of the current page's transition */
  transitionInfo: TransitionInfo
  /** Sound: no sound, Stop Previous Sound, or a WAV file picked through Other Sound… */
  onTransitionSound: (choice: 'none' | 'stop' | 'other' | { loop: boolean }) => void
  onTransitionOptions: (patch: {
    variant?: TransitionVariant
    durationMs?: number
    advanceOnClick?: boolean
    advanceMs?: number | null
  }) => void
  /** Give every slide this slide's transition and its settings */
  onTransitionApplyAll: () => void
  // ── Animations tab ─────────────────────────────────────────────────────
  /** Selected shape's current animation effect (gallery highlight; null when no selection/no animation) */
  selectedAnimEffect: AnimEffectKind | null
  /** Effects are selected in the Animation Pane: a gallery pick replaces them, with or without a shape selected */
  animRowsSelected?: boolean
  /** Selection is a single video/audio shape (enables the Media effects, PowerPoint shows them only then) */
  selectionIsMedia: boolean
  /** The selection's text as the effect galleries see it: text-only effects are listed by it */
  selectionAnimText: AnimSelectionText
  /** Animation bound to the timing controls (animation pane selection first, else the selected shape's last one) */
  timingAnim: AnimationItem | null
  /** Several pane rows are selected and differ in these: the control is shown empty */
  timingMixed?: { trigger: boolean; durationMs: boolean; delayMs: boolean; triggerId?: boolean }
  /** A gallery effect for the selected shape: added to its own, or replacing them when an effect is selected in the pane */
  onApplyAnimation: (effect: AnimEffectKind) => void
  /** Hover preview: play the effect on the selection without applying it; null path = plain effect */
  /** Append one animation to the selected shape (stacking on existing ones, PowerPoint "Add Animation") */
  onAddAnimation: (effect: AnimEffectKind) => void
  /** Append one motion-path animation to the selected shape (moves along a preset path) */
  onApplyMotionPath: (path: string) => void
  /** Effect Options: timingAnim, a path effect, takes another path */
  onAnimMotionPath: (path: string) => void
  onAnimReversePath: () => void
  /** Effect Options > Origin: timingAnim's path stays on the slide (Locked) or goes with its object */
  onAnimPathLocked: (locked: boolean) => void
  /** Path Animation > Custom: draw a path on the slide for the one selected object */
  onDrawMotionPath?: (kind: PathDrawKind) => void
  /** the custom path being drawn */
  pathDrawing: PathDrawKind | null
  /** Effect Options > Path > Edit Points: timingAnim's path shows its points on the slide */
  animPathEditing: boolean
  onAnimEditPath: () => void
  /** Told which tab is showing, each time it changes */
  onActiveTab?: (tab: string) => void
  /** Change timingAnim's trigger/duration/delay, or one of its Effect Options */
  onAnimTiming: (
    patch: {
      trigger?: AnimTrigger
      durationMs?: number
      delayMs?: number
    } & AnimOptionPatch,
  ) => void
  /** Trigger > On Click of: the object whose click plays timingAnim; null puts it back in the slide's order */
  onAnimTrigger: (triggerId: string | null) => void
  /** The slide's objects by their Selection Pane names */
  onListObjects: () => Promise<Array<{ sourceId: string; name: string }>>
  /** Animation pane (right side) toggle */
  animPaneOpen: boolean
  onToggleAnimPane: () => void
  /** Current page's animation count (preview button availability) */
  animCount: number
  /** Animation Painter is waiting for the object to paint */
  animPainterOn: boolean
  canPaintAnimation: boolean
  /** Preview the current page's animations on the edit canvas */
  onAnimPreview: () => void
  /** Start the show (fromStart=true from the beginning, false from the current page) */
  onSlideShow: (fromStart: boolean) => void
  /** Start presenter view (single-window version: current page + next-page preview + notes + timer) */
  onPresenterView: (fromStart: boolean) => void
  /** Open the custom show management dialog (create/edit/play page subsets) */
  onCustomShow: () => void
  /** Start rehearsal timing (plays the show recording each page's dwell time; can be saved as auto-advance times afterwards) */
  onRehearse: () => void
  /** Slide Show > Record from the start (true) or from the current slide */
  onRecord: (fromStart: boolean) => void
  /** Clear the recorded narration of all slides (true) or of the current one */
  onClearNarration: (all: boolean) => void
  /** Narrate tab: the choices, the voices and what is running */
  narration: NarrationState
  narrPaneOpen: boolean
  onToggleNarrPane: () => void
  /** Open the Generate dialog; `video` goes on to the export once the narration is voiced */
  onNarrGenerate: () => void
  /** Open the short film dialog */
  onFilm: () => void
  /** Whether the current page is hidden (hide-slide button display) */
  currentHidden: boolean
  /** Hide/unhide the current page */
  onToggleHidden: () => void
  /** Drawing tool (select = exit drawing) */
  inkTool: InkTool
  onInkTool: (tool: InkTool) => void
  inkPresets: InkPreset[]
  inkActiveId: string
  onInkPresets: (presets: InkPreset[]) => void
  onInkActivate: (id: string) => void
  /** Ink strokes on the current page, and in the whole deck (Delete All Ink availability) */
  inkCount: number
  inkTotal: number
  /** the kind the Draw tab's eraser is */
  inkEraser: EraserKind
  /** Review > Hide Ink is on */
  inkHidden: boolean
  /** View mode (normal/outline/slide sorter/reading) */
  viewMode: SlidesViewMode
  onViewMode: (mode: SlidesViewMode) => void
  /** Enter the slide master editing view */
  onSlideMaster: () => void
  onPageMaster: (kind: 'notes' | 'handout') => void
  /** Zoom to fit the window */
  onZoomFit: () => void
  showRuler: boolean
  onToggleRuler: () => void
  showGrid: boolean
  onToggleGrid: () => void
  showGuides: boolean
  onToggleGuides: () => void
  /** Notes pane (below the canvas, reads/writes pptx speaker notes) */
  showNotes: boolean
  onToggleNotes: () => void
  /** Comments pane (right side) */
  commentsOpen: boolean
  onToggleComments: () => void
  /** New comment: open the comments pane and focus the input */
  onNewComment: () => void
  /** Current page's comment count (button badge) */
  commentCount: number
  // ── Insert tab extensions ────────────────────────────────────────────────
  /** Insert an icon (rasterized to a PNG image) */
  onInsertIcon: (def: IconDef, color: string) => void
  /** Insert a chart (sample data, writes a chart part) */
  onInsertChart: (kind: ChartPresetDef['kind']) => void
  /** Insert SmartArt (simplified shape combination) */
  onInsertSmartArt: (def: SmartArtDef) => void
  /** Insert WordArt (preset-styled text box) */
  onInsertWordArt: (preset: WordArtPreset) => void
  /** Insert date-time / slide number text boxes (dynamic fields) */
  onInsertField: (type: 'datetime' | 'slidenum') => void
  /** Open the hyperlink dialog (requires a selected element) */
  onOpenLink: () => void
  /** Open the Summary / Section / Slide Zoom picker */
  onOpenZoom: (mode: ZoomMode) => void
  /** Section Zoom is only offered when the deck has sections */
  hasSections: boolean
  /** the current slide sits in a named section */
  currentInSection: boolean
  /** Document page count / current page */
  slideCount: number
  currentSlide: number
  /** Open the header & footer dialog */
  onOpenHeaderFooter: () => void
  /** Open the equation dialog */
  onOpenEquation: () => void
  /** Insert one of the built-in equations (LaTeX) */
  onInsertEquation: (latex: string) => void
  /** A press on the Equation control, before it can take focus from text being edited */
  onEquationPress: () => void
  /** Open a dialog to insert video/audio */
  onInsertMedia: (kind: 'video' | 'audio') => void
  /** Open a dialog to insert a 3D model (embedded glb + poster placeholder) */
  onInsertModel3d: () => void
  /** Screen recording state (true = recording, button shows stop) */
  recording: boolean
  onToggleScreenRecord: () => void
  // ── Contextual tabs: table design / chart design / picture format ────────────────
  /** Current selection category used to expose and activate contextual tabs */
  contextElementType?: ContextElementType
  /** the real diagram that is the one selected object: offers SmartArt Design */
  smartArt?: DiagramNode | null
  smartArtPick?: SmartArtPick | null
  smartArtPaneOpen?: boolean
  /** A series or data point is picked inside the selected chart: Shape Fill colours it */
  chartPickActive?: boolean
  /** Turn the selected 3D model to one of the 3D Model Views */
  onModel3dView?: (rot: Model3dRotation) => void
  /** Double-click on the canvas asks for the object's tools tab */
  tabRequest?: ContextTabRequest | null
  /** Counts up when a narration has been generated: the Video tab holds what comes next */
  videoTabRequest?: number
  /** Currently selected element sourceId (for contextual tab operation callbacks) */
  contextElementId?: string
  /** Current page index (for contextual tab operations) */
  contextSlideIndex?: number
  /** Chart created by this app (false = passthrough, chart design tab hidden) */
  /** Selected chart's current style (type highlight + chart element toggles display) */
  contextChartStyle?: ChartStyleInfo | null
  /** Theme-derived chart color schemes (falls back to the fixed palette when missing) */
  chartColorSchemes?: Array<{ key: string; label: string; colors: string[] }> | null
  /** Key of the colour scheme the selected chart is in, null for none of them */
  chartScheme?: string | null
  /** Whether the selected picture supports background removal (audio/video poster frames etc. don't) */
  contextPictureCanCutout?: boolean
  /** Crop ▾: crop mode, Auto Crop, Crop to Shape, Aspect Ratio, Fill, Fit, Reset */
  onPictureCropCommand?: (cmd: CropCommand) => void
  /** Color > Set Transparent Color: the next click on the picture names the colour */
  onPictureTransparentColor?: () => void
  /** the Format pane on the picture's colour, transparency and artistic effect */
  onPictureOptions?: (section: 'picture' | 'artistic') => void
  /** Picture Quality ▾ > Compress Pictures…: the dialog */
  onPictureCompress?: () => void
  /** a selected shape is filled with a picture: Picture Format is offered beside Shape Format */
  pictureFillSelected?: boolean
  /** Color Saturation, Color Tone and Artistic Effects on the selected pictures */
  pictureEffectHost?: PictureEffectHost
  /** Crop mode is live — the Crop button shows its selected state */
  cropActive?: boolean
  /** Picture opacity (1 = opaque) */
  onPictureOpacity?: (opacity: number) => void
  /** Corrections, Color, Picture Styles, Reset Picture */
  onPictureFormat?: (patch: PictureFormatPatch) => void
  /** Reset Picture & Size */
  onPictureResetSize?: () => void
  onPictureEffects?: (effects: SetEffectsPatch) => void
  onPictureAltText?: () => void
  /** Height / Width fields, view px */
  onPictureSize?: (size: { w: number; h: number }) => void
  /** The first selected picture: what the galleries preview and the size fields show */
  contextPicture?: {
    url?: string
    lum?: { bright: number; contrast: number }
    duotone?: [string, string]
    biLevel?: number
    /** key of the picture style it has, null for none of them */
    styleKey: string | null
    /** 1 = opaque */
    opacity?: number
    cropped?: boolean
    /** the selection is this one picture, on the slide itself: size, crop and alt text apply */
    single: boolean
    /** one picture the crop handles can go up on: on the slide or in the entered group */
    cropSingle?: boolean
    /** some picture on the slide itself is selected and free: Aspect Ratio, Fill, Fit reach each */
    croppable?: boolean
    box: { w: number; h: number }
    scale: number
    sourceId: string
    aspectLocked: boolean
  } | null
  /** Shape Effects on the selected shapes */
  /** the selection holds something Shape Effects / Picture Effects can act on */
  hasEffectTargets?: boolean
  onShapeEffects?: (effects: SetEffectsPatch) => void
  /** Text Outline of the selected shapes' text; null removes it */
  onTextOutline?: (outline: { color?: string; widthPt?: number } | null) => void
  /** Edit Points of the one selected shape; absent when it has no editable outline */
  onEditPoints?: () => void
  /** Reroute Connectors; absent when no selected connector is joined to a shape */
  onRerouteConnectors?: () => void
  /** Merge Shapes; absent unless two or more shapes or pictures with an outline are selected */
  onMergeShapes?: (mode: MergeShapesMode) => void
  /** Text Effects on the text of the selected shapes */
  onTextEffects?: (effects: TextEffectsPatch) => void
  /** the "… Options…" row of an effects gallery: the format pane, on that section */
  onEffectOptions?: (pane: EffectPaneSection, text: boolean) => void
  /** Alt Text of the one selected top-level object */
  onObjectAltText?: () => void
  /** Height / Width fields of the one selected top-level object, view px */
  onObjectSize?: (size: { w: number; h: number }) => void
  contextObject?: {
    box: { w: number; h: number }
    scale: number
    sourceId: string
    aspectLocked: boolean
  } | null
  /** Lock aspect ratio beside the size fields: written to that object */
  onAspectLock?: (sourceId: string, locked: boolean) => void
  /** Picture: enter cutout (background removal) mode */
  onPictureCutout?: () => void
  /** Change Picture ▾: swap the image in place for a file or the Clipboard's picture */
  onPictureReplace?: (from: 'file' | 'clipboard') => void
  /** Picture: quarter turn (±90°) around its centre */
  onPictureRotate?: (deltaDeg: -90 | 90) => void
  /** Selected picture's current border (null = none) */
  contextPictureStroke?: { color: string; widthPt: number; dashPreset?: string } | null
  /** Picture border (null clears it) */
  onPictureStroke?: (stroke: { color: string; widthPt: number; dash?: string } | null) => void
  /** Replace the selected shape's preset geometry while preserving its formatting and text */
  onChangeShape?: (prst: string) => void
  /** Shape style preset: fill + outline applied together (dash absent = solid) */
  onShapeStyle?: (style: ShapeStylePreset) => void
  /** Hover preview of a style/colour pick; null clears it (genoffice#3520 item 4) */
  onPreviewStyle?: (preview: StylePreview | null) => void
  /** Shape fill: color ('none' clears the fill) or gradient */
  onShapeFill?: (fill: string | GradientFillSpec | SchemeFillSpec) => void
  /** Shape picture/texture fill: stretch or tile onto the selection; source = bundled
      texture preset bytes (base64), absent = system picker */
  onShapeFillImage?: (mode: 'stretch' | 'tile', source?: { base64: string; ext: string }) => void
  /** Selected shape's current fill (#RRGGBB, 'none' = no fill, null = non-solid): picker highlight + gradient preset base */
  contextShapeFill?: string | null
  /** Execute a table style operation */
  onEditTableStyle?: (op: Omit<EditTableStyleOp, 'slideIndex' | 'sourceId'>) => void
  /** Selected table's header-row/banded-rows current state (toggle display) */
  tableStyleFlags?: { firstRow: boolean; bandRow: boolean; rtl?: boolean } | null
  /** A cell is being edited or cells are picked in the selected table */
  tableActiveCell?: { row: number; col: number } | null
  /** What the table tabs act on: the picked cells (null = the whole table) and what applies to them */
  tableInfo?: {
    cells: Array<{ row: number; col: number }> | null
    canMerge: boolean
    rowHeightPx: number | null
    colWidthPx: number | null
    /** the Cell Margins preset all of them are on */
    cellMargins: 'normal' | 'none' | 'narrow' | 'wide' | null
    /** each side's margin in EMU, null where the cells differ */
    cellMarginsEmu: Record<'l' | 'r' | 't' | 'b', number | null>
  } | null
  /** View Gridlines is on */
  tableGridlines?: boolean
  /** What Text Direction and Align Text act on (picked cells, else text shapes) and the value they agree on */
  textBody?: {
    has: boolean
    vert: TextVert | null
    anchor: 'top' | 'middle' | 'bottom' | null
  }
  /** Line Spacing and Columns of the selected text, null where it differs */
  textMarks?: { lineSpacingPct: number | null; columns: number | null }
  /** Convert to SmartArt has one text shape to take */
  canConvertSmartArt?: boolean
  /** slide px per 96-dpi px, for lengths shown in the app-wide unit */
  viewScale?: number
  /** Table Layout's Height / Width fields: the picked rows (columns) take the size, in slide px */
  onTableSize?: (axis: 'rows' | 'cols', px: number) => void
  /** Execute a chart edit operation */
  onEditChart?: (op: Omit<EditChartOp, 'slideIndex' | 'sourceId'>) => void
  /** Open the chart data edit dialog */
  onOpenChartDataDialog?: () => void
  /** Align/distribute selected elements (pure geometry, computed in the renderer then batchEditTransform) */
  onArrange?: (
    op:
      | 'left'
      | 'center-h'
      | 'right'
      | 'top'
      | 'center-v'
      | 'bottom'
      | 'distribute-h'
      | 'distribute-v',
  ) => void
  /** Mirror the selection horizontally/vertically (a:xfrm flipH/flipV) */
  onFlip?: (axis: 'h' | 'v') => void
  /** runs a command of the shared table, as the menu bar does */
  onCommand: (id: CommandId, payload?: string) => void
  /** what the Arrange rows look at to decide whether they are enabled or checked */
  arrange: ArrangeState
}

/** Ribbon locals + props handed to the extracted tab components; rebuilt every render. */
export interface RibbonTabCtx extends Pick<
  Props,
  | 'aiOpen'
  | 'brushMode'
  | 'arrange'
  | 'canPaste'
  | 'curBulletChar'
  | 'curAlign'
  | 'curRtl'
  | 'curTextFmt'
  | 'onTextFmtChanged'
  | 'textBody'
  | 'textMarks'
  | 'canConvertSmartArt'
  | 'curFontFamily'
  | 'curFontSizeMixed'
  | 'curFontSizePt'
  | 'currentSlide'
  | 'deckEmpty'
  | 'editing'
  | 'formatOpen'
  | 'hasBrushFormat'
  | 'hasDoc'
  | 'hasSelection'
  | 'hasTextSelection'
  | 'layouts'
  | 'layoutSize'
  | 'onAddSection'
  | 'onAddSlide'
  | 'onAddSlideWithLayout'
  | 'onAiPreset'
  | 'onNarrGenerate'
  | 'onFilm'
  | 'onAlign'
  | 'onDirection'
  | 'onArrange'
  | 'onFlip'
  | 'onCommand'
  | 'contextElementType'
  | 'chartPickActive'
  | 'onCopy'
  | 'onCut'
  | 'onElementTextColor'
  | 'onFindReplace'
  | 'onFontFamily'
  | 'onFontSize'
  | 'onFormat'
  | 'onFormatBrushClick'
  | 'onFormatBrushDoubleClick'
  | 'onPickShape'
  | 'onInsertChart'
  | 'onInsertField'
  | 'onInsertIcon'
  | 'onInsertImage'
  | 'onInsertMedia'
  | 'onInsertModel3d'
  | 'onInsertSmartArt'
  | 'onInsertTable'
  | 'onInsertWordArt'
  | 'onOpenZoom'
  | 'hasSections'
  | 'currentInSection'
  | 'onNewComment'
  | 'onOpenEquation'
  | 'onInsertEquation'
  | 'onEquationPress'
  | 'onOpenHeaderFooter'
  | 'onOpenLink'
  | 'onParagraphFormat'
  | 'onPreviewStyle'
  | 'onPaste'
  | 'onSetLayout'
  | 'onSlideShow'
  | 'onStrike'
  | 'onTextColor'
  | 'onTextToggle'
  | 'onToggleAi'
  | 'onToggleFormat'
  | 'onToggleScreenRecord'
  | 'recording'
  | 'slideCount'
  | 'zoom'
> {
  arrangeOpen: boolean
  /** Quick Styles / Shape Fill / Shape Outline in their stacked Home form */
  homeShapeControls: ReactNode
  closePanels: (keep: RibbonPanelKey[]) => void
  colorOpen: boolean
  commitFontDraft: () => void
  commitSizeDraft: () => void
  fontDraft: string | null
  setFontDraft: Dispatch<SetStateAction<string | null>>
  dropBig: (
    key: InsertDropKey,
    icon: ReactNode,
    label: string,
    title: string,
    content: ReactNode,
    disabled?: boolean,
    /** lays out as a small row at the ribbon's `rows` step (ribbon-fit.ts) */
    fitRow?: boolean,
  ) => ReactNode
  fmtBtn: (
    cmd: FormatCmd,
    label: ReactNode,
    title: string,
    className?: string,
    pressed?: boolean,
  ) => ReactNode
  fontOpen: boolean
  iconColor: string
  insertDrop: InsertDropKey | null
  lastBulletColor: string
  lastColor: string
  layoutOpen: boolean
  layoutPickOpen: boolean
  lineSpacingOpen: boolean
  onCustomBulletColor: (value: string) => void
  onCustomTextColor: (value: string) => void
  paraOpen: boolean
  setArrangeOpen: Dispatch<SetStateAction<boolean>>
  setColorOpen: Dispatch<SetStateAction<boolean>>
  setFontOpen: Dispatch<SetStateAction<boolean>>
  setIconColor: Dispatch<SetStateAction<string>>
  setInsertDrop: Dispatch<SetStateAction<InsertDropKey | null>>
  setLastColor: Dispatch<SetStateAction<string>>
  setLayoutOpen: Dispatch<SetStateAction<boolean>>
  setLayoutPickOpen: Dispatch<SetStateAction<boolean>>
  setLineSpacingOpen: Dispatch<SetStateAction<boolean>>
  setParaOpen: Dispatch<SetStateAction<boolean>>
  setSizeDraft: Dispatch<SetStateAction<string | null>>
  setSizeOpen: Dispatch<SetStateAction<boolean>>
  setSlideShowFromStart: Dispatch<SetStateAction<boolean>>
  setSlideShowOpen: Dispatch<SetStateAction<boolean>>
  setTableDialogOpen: Dispatch<SetStateAction<boolean>>
  setTableHover: Dispatch<SetStateAction<{ r: number; c: number }>>
  setTableOpen: Dispatch<SetStateAction<boolean>>
  sizeDraft: string | null
  sizeOpen: boolean
  /** Home-tab split button memory: the last chosen start mode (true = from beginning) */
  slideShowFromStart: boolean
  slideShowOpen: boolean
  t: ReturnType<typeof useI18n>['t']
  tableDialogOpen: boolean
  tableHover: { r: number; c: number }
  tableOpen: boolean
}

const TEXT_DIRECTION_LABELS = {
  horz: 'paneTextDirH',
  vert: 'paneTextDirRot90',
  vert270: 'paneTextDirRot270',
  wordArtVert: 'paneTextDirStacked',
} as const

/** Text Direction ▾ (Home and Table Layout): PowerPoint's four directions and More Options… */
export function TextDirectionMenu({
  vert,
  onPick,
}: {
  vert: TextVert | null
  onPick: (payload: string) => void
}) {
  const { t } = useI18n()
  return (
    <div className="rb-menu" role="menu">
      {TEXT_DIRECTIONS.map((v) => (
        <button
          key={v}
          role="menuitemradio"
          aria-checked={vert === v}
          className={`rb-preview-row${vert === v ? ' active' : ''}`}
          onMouseDown={(e) => e.preventDefault()}
          onClick={() => onPick(v)}
        >
          <MenuPreview name={v} />
          {t(TEXT_DIRECTION_LABELS[v])}
        </button>
      ))}
      <div className="rb-menu-sep" />
      <button
        role="menuitem"
        onMouseDown={(e) => e.preventDefault()}
        onClick={() => onPick('options')}
      >
        <Mg name="moreDirection" />
        {t('ribbonTextDirMore')}
      </button>
    </div>
  )
}

const TEXT_ANCHOR_LABELS = [
  ['top', 'paneVAlignTop'],
  ['middle', 'paneVAlignMiddle'],
  ['bottom', 'paneVAlignBottom'],
] as const

/** Align Text ▾ (Home): Top, Middle, Bottom and Align Text Options… */
export function AlignTextMenu({
  anchor,
  onPick,
}: {
  anchor: 'top' | 'middle' | 'bottom' | null
  onPick: (payload: string) => void
}) {
  const { t } = useI18n()
  return (
    <div className="rb-menu" role="menu">
      {TEXT_ANCHOR_LABELS.map(([v, label]) => (
        <button
          key={v}
          role="menuitemradio"
          aria-checked={anchor === v}
          className={`rb-preview-row${anchor === v ? ' active' : ''}`}
          onMouseDown={(e) => e.preventDefault()}
          onClick={() => onPick(v)}
        >
          <MenuPreview name={v} />
          {t(label)}
        </button>
      ))}
      <div className="rb-menu-sep" />
      <button
        role="menuitem"
        onMouseDown={(e) => e.preventDefault()}
        onClick={() => onPick('options')}
      >
        <Mg name="moreAlign" />
        {t('ribbonAlignTextOptions')}
      </button>
    </div>
  )
}
