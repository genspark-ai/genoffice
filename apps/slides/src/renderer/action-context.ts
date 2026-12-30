/**
 * Shared context for action modules extracted from App.tsx.
 *
 * App builds this bundle fresh on every render (`ctxRef.current = {...}`), and
 * exposes each extracted action as a stable `useCallback(() => impl(ctxRef.current, ...))`
 * wrapper, so module functions always see the latest state without stale closures.
 */
import type { PageHeaderFooter } from '../shared/ipc'
import type { SmartArtPick } from './smartart-design'
import type { EffectPaneSection } from './effect-presets'
import type { NarrationTake } from './narration/use-recording'
import type { PathCmd } from './edit-points'
import type React from 'react'
import type { GroupRenderNode, RenderNode, RenderSlide } from '@genoffice/pptx-render'
import type {
  AnimationItem,
  GetLayoutsResult,
  LinkTargetOp,
  ObjectActions,
  MasterPartItem,
  MasterViewKind,
  PasteSlideMode,
  SectionInfo,
  ShowSetup,
  TransitionKind,
} from '../shared/ipc'
import type { AnimSequence } from './animation-actions'
import type { PathPointMenuRow } from './motion-path-edit'
import type { BrushFormat } from './format-brush'
import type { AlignTarget } from './commands/arrange-menu'
import type { TableRange } from './table-range'
import type { ChartSelection } from './chart-pick'
import type { InkTool } from './ink'
import type { SlidesViewMode } from './components/ribbon-shared'
import type { CustomShow, ShowSeqState } from './slideshow-utils'
import type { LinkedShow } from './linked-show'

type Set<T> = React.Dispatch<React.SetStateAction<T>>

// ── State payload types shared between App useState declarations and the ctx ──

/** Viewport point the caret lands on when editing starts; select: 'word' picks the word there (double-click). */
export interface EditCaret {
  x: number
  y: number
  select?: 'word'
}

/** A place in an open text: its paragraph, and the characters before it there */
export interface TextPos {
  para: number
  at: number
}

export interface EditSelection {
  anchor: TextPos
  focus: TextPos
}

export interface EditingState {
  sourceId: string
  caret?: EditCaret
  /** What to select, for an edit gone back into (editSelection) */
  selection?: EditSelection
  groupId?: string
  replaceWith?: string
  /** Open with the whole text selected (F2, WordArt placeholder) */
  selectAll?: boolean
  /** Fresh click-to-type text box: leaving it without typing deletes it (PowerPoint) */
  discardIfEmpty?: boolean
}

export interface EditingCellState {
  sourceId: string
  row: number
  col: number
  /** the key that opened the cell: it replaces the cell's text, as on a selected shape */
  replaceWith?: string
}

/** Presenter View: the slides it plays and the Set Up Show it began with */
export type PresenterState = Pick<SlideShowState, 'startAt' | 'customOrder' | 'setup'> & {
  /** the presentation the show linked to and was playing when it was handed to Presenter View */
  linked?: LinkedShow
  /** the custom show a link led to there, with the sequences it comes back to */
  sequence?: ShowSeqState
}

export interface SlideShowState {
  startAt: number
  customOrder?: number[]
  rehearse?: boolean
  /** Slide Show > Record: the show records the narration of each slide */
  record?: boolean
  /** Set Up Show as the deck stored it when the show began */
  setup?: ShowSetup
  /** handed over by Presenter View: the custom show a link led to, with the sequences it comes back to */
  sequence?: ShowSeqState
}

export type CtxMenuState =
  | { kind: 'element'; x: number; y: number; targetId: string; cell?: { row: number; col: number } }
  /** `guide` is the drawing guide the menu was opened on */
  | { kind: 'canvas'; x: number; y: number; guide?: number }
  /** Inside the text edit overlay; collapsed = caret only (nothing to cut/copy) */
  | { kind: 'text'; x: number; y: number; collapsed: boolean }
  | { kind: 'thumb'; x: number; y: number; index: number }
  /** Blank space of the thumbnail rail / sorter: pos = insertion point, 0..slides.length */
  | { kind: 'gap'; x: number; y: number; pos: number }
  /** Section header; sectionId null = the unsectioned lead group */
  | { kind: 'section'; x: number; y: number; sectionId: string | null }
  /** A point or the line of a motion path in Edit Points */
  | { kind: 'pathPoint'; x: number; y: number; rows: PathPointMenuRow[]; exit: () => void }
  | null

export interface CropTargetState {
  sourceId: string
  /** the entered group the picture is a member of */
  groupId?: string
  /** the picture's own turn and flip: `box` and `fullBox` are upright, in the space its box lies in */
  turn?: { rotationDeg: number; flipH: boolean; flipV: boolean }
  /** takes that upright space to the slide (CSS matrix); absent when it is the slide's */
  matrix?: [number, number, number, number, number, number]
  /** Current (possibly cropped) on-screen box */
  box: { x: number; y: number; w: number; h: number }
  srcRect?: { l: number; t: number; r: number; b: number }
  /** Full original-image extent derived from box + srcRect: the crop frame may
   * expand back out to this box, restoring toward the uncropped original */
  fullBox: { x: number; y: number; w: number; h: number }
  /** Source bitmap for the ghost preview of the original beyond the crop */
  dataUrl?: string
}

/** Edit Points mode on one top-level shape; vertex = index into vertices(shapeToEditablePath(node)) */
export interface EditPointsState {
  sourceId: string
  vertex: number | null
  /** A vertex/control drag is in progress: its release commit would resurrect a deleted vertex */
  dragging?: boolean
}

export interface CutoutTargetState {
  sourceId: string
  dataUrl: string
  /** of the picture as the slide already shows it */
  size?: { width: number; height: number }
}

export interface ActionDialogState {
  sourceId: string
  /** the group being edited, when the object is one of its members */
  groupId?: string
  initial: ObjectActions
}

export interface LinkDialogState {
  /** Element to link (element mode); null in run mode */
  sourceId: string | null
  initial: LinkTargetOp | null
  /** Apply to the text-edit selection instead of an element (run-level link) */
  run?: boolean
}

/**
 * Withholding a span from the model. Opened by the context-menu item in its two
 * gestures: a picture/video/audio shape (`sourceId` set, applied through the
 * `setRedaction` op) or a text selection (`run`, applied by marking the editor DOM
 * so the overlay's own commit carries it).
 */
export interface RedactDialogState {
  /** Element to mark (element mode); null in run mode */
  sourceId: string | null
  /** Run-level mark on the saved text-edit selection */
  run: boolean
  /** The shape's name, or the text the selection covers: for the dialog to show, never a label */
  selection: string
  /** Every label already used in the deck, so the default one is new */
  usedLabels: string[]
}

/**
 * Former members of an ungrouped group; Regroup re-creates it from whichever still exist.
 * Keyed by the slide part path, not the index: element ids are only unique within a slide.
 */
export interface UngroupedSet {
  slidePath: string
  sourceIds: string[]
}

export interface HfDialogState {
  footer: string | null
  slideNum: boolean
  date: string | null
  /** the Notes and Handouts tab; absent when the deck could not be read */
  pages?: PageHeaderFooter
}

export interface ChartDataDialogInit {
  kind: string
  title: string
  categories: string[]
  series: Array<{ name: string; values: number[] }>
}

/** App state bundle passed to every extracted action; refreshed each render. */
/** Where the format pane opens: Size & Properties, Picture, Artistic Effects, Text Box, or a section of the shape's or the text's Effects */
export type FormatSection =
  'size' | 'picture' | 'artistic' | 'textbox' | EffectPaneSection | `text-${EffectPaneSection}`

export interface ActionCtx {
  /** the context as it is now: what an action reads after it has waited for something */
  latest: () => ActionCtx
  // Document
  slides: RenderSlide[]
  setSlides: Set<RenderSlide[]>
  current: number
  setCurrent: Set<number>
  /** Thumbnail rail multi-selection: ascending, always contains current (the anchor shown on the canvas) */
  selectedSlides: number[]
  setSelectedSlides: Set<number[]>
  /** slides[current] */
  slide: RenderSlide | undefined
  path: string | null
  setPath: Set<string | null>
  setDirty: Set<boolean>
  setStatus: Set<string>
  images: Map<string, HTMLImageElement>

  // Selection / editing
  selectedIds: string[]
  setSelectedIds: Set<string[]>
  editing: EditingState | null
  setEditing: Set<EditingState | null>
  editingCell: EditingCellState | null
  setEditingCell: Set<EditingCellState | null>
  /** the cells selected in the selected table, when no cell is being edited */
  tableRange: TableRange | null
  setTableRange: Set<TableRange | null>
  /** the series or point picked inside the selected chart */
  chartPick: ChartSelection | null
  setChartPick: Set<ChartSelection | null>
  /** the item picked inside the selected real diagram */
  smartArtPick: SmartArtPick | null
  setSmartArtPick: Set<SmartArtPick | null>
  /** the Text Pane of the SmartArt Design tab is shown beside a selected diagram */
  smartArtPaneOpen: boolean
  setSmartArtPaneOpen: Set<boolean>
  enteredGroupId: string | null
  setEnteredGroupId: Set<string | null>
  enteredGroupNode: GroupRenderNode | null
  selectedNode: RenderNode | null
  ungroupedSets: UngroupedSet[]
  setUngroupedSets: Set<UngroupedSet[]>

  // Clipboard / format painter
  setHasClipboard: Set<boolean>
  hasClipboard: boolean
  canPasteSlide: boolean
  setCanPasteSlide: Set<boolean>
  /** Paste-options floater on the just-pasted slide's thumbnail (PowerPoint-style) */
  pasteFloater: { index: number; mode: PasteSlideMode } | null
  setPasteFloater: Set<{ index: number; mode: PasteSlideMode } | null>
  brushFormat: BrushFormat | null
  setBrushFormat: Set<BrushFormat | null>
  brushMode: 'once' | 'continuous' | null
  setBrushMode: Set<'once' | 'continuous' | null>
  /** Freehand ink tool ('select' = not drawing); Esc drops back to select */
  inkTool: InkTool
  setInkTool: Set<InkTool>
  viewMode: SlidesViewMode

  // Animations / transition
  animations: AnimationItem[]
  setAnimations: Set<AnimationItem[]>
  /** The pane's selected rows, the one the timing controls show last */
  selAnims: number[]
  setSelAnims: Set<number[]>
  /** The Animations tab or the Animation Pane is open: the selected rows are on screen */
  animSelectionShown: boolean
  /** The last of selAnims, -1 for none; setting it selects that row alone */
  selAnim: number
  setSelAnim: Set<number>
  /** `applied` marks the preview of an effect just applied: leaving the gallery button does not stop it */
  setHoverAnim: Set<{ nonce: number; items: AnimationItem[]; applied?: boolean } | null>
  setTransition: Set<TransitionKind>
  /** Animation Painter: the animations picked up, waiting for the object to give them to */
  animPainter: AnimationItem[] | null
  setAnimPainter: Set<AnimationItem[] | null>
  animSequence: AnimSequence
  setAnimSequence: Set<AnimSequence>
  autoPreview: boolean
  /** The deck's colour scheme (dk1, lt1, accent1 … -> RRGGBB); null before it is read */
  themeColors: Record<string, string> | null
  timingIdx: number

  // Show / presenter / rehearse
  slideShow: SlideShowState | null
  setSlideShow: Set<SlideShowState | null>
  presenter: PresenterState | null
  setPresenter: Set<PresenterState | null>
  customShows: CustomShow[]
  setCustomShows: Set<CustomShow[]>
  /** Set Up Show as the deck stores it, read when the deck opens or changes; null until that read lands */
  showSetup: ShowSetup | null
  /** The read now under way, for a show started before it lands */
  showSetupLoadRef: { current: Promise<ShowSetup | null> | null }
  setShowSetup: Set<ShowSetup | null>
  setCustomShowDlgOpen: Set<boolean>
  pendingRehearse: number[] | null
  setPendingRehearse: Set<number[] | null>
  /** A recorded show awaiting "keep the recording?" */
  pendingRecording: NarrationTake | null
  setPendingRecording: Set<NarrationTake | null>

  // Sections
  sections: SectionInfo[]
  setSections: Set<SectionInfo[]>
  renamingSec: { id: string; value: string } | null
  setRenamingSec: Set<{ id: string; value: string } | null>
  setCollapsedSecs: Set<globalThis.Set<string>>

  // Menus / dialogs / overlays
  ctxMenu: CtxMenuState
  setCtxMenu: Set<CtxMenuState>
  cropTarget: CropTargetState | null
  setCropTarget: Set<CropTargetState | null>
  /** Some overlay (menu, dialog, popover, crop, media, draw mode) owns Escape */
  overlayOpen: boolean
  /** opened read-only: nothing of the deck can be changed until the reader chooses Edit Anyway */
  readOnly: boolean
  /** the file carries File > Always Open Read-Only */
  readOnlyRecommended: boolean
  cutoutTarget: CutoutTargetState | null
  setCutoutTarget: Set<CutoutTargetState | null>
  editPointsTarget: EditPointsState | null
  setEditPointsTarget: Set<EditPointsState | null>
  /** Edit Points commit (box-local px path); preview follows the adjust-handle gesture semantics */
  commitEditPoints: (
    sourceId: string,
    path: { w: number; h: number; cmds: PathCmd[] },
    preview: boolean,
  ) => void
  /** Action Settings is open for this object, showing what it has */
  setActionDialog: Set<ActionDialogState | null>
  linkDialog: LinkDialogState | null
  setLinkDialog: Set<LinkDialogState | null>
  redactDialog: RedactDialogState | null
  setRedactDialog: Set<RedactDialogState | null>
  setHfDialog: Set<HfDialogState | null>
  setEqDialogOpen: Set<boolean>
  setChartDataDialogInit: Set<ChartDataDialogInit | null>
  setChartDataDialogOpen: Set<boolean>
  setFindOpen: Set<boolean>
  setPrintDlgOpen: Set<boolean>
  /** Open the AI annotation popover on the current selection (no-op when nothing is selected) */
  openAskPopover: () => void
  zoom: number
  setZoom: Set<number>
  masterItems: MasterPartItem[] | null
  /** which master the open master view is on */
  masterView: MasterViewKind
  /** slideLayout list of the open deck (null until fetched) */
  layouts: GetLayoutsResult['layouts'] | null
  showRuler: boolean
  showGrid: boolean
  showGuides: boolean
  toggleRuler: () => void
  toggleGrid: () => void
  toggleGuides: () => void
  smartGuides: boolean
  snapToGrid: boolean
  /** the grid's spacing in slide px while Snap to Grid is on; null while it is off */
  gridStepPx: number | null
  toggleSmartGuides: () => void
  toggleSnapToGrid: () => void
  addGuide: (axis: 'v' | 'h') => void
  deleteGuide: (index: number) => void
  setGuideColor: (index: number, color: string) => void
  /** what the align commands align to right now */
  alignTo: AlignTarget
  setAlignPref: Set<AlignTarget | null>

  // Screen recording
  recorderRef: { current: { rec: MediaRecorder; stream: MediaStream } | null }
  setRecording: Set<boolean>

  // Text-edit flush support
  editingActiveRef: { current: boolean }

  // App-retained helpers (stable or latest-bound in App)
  applySlide: (slideIndex: number, updated: RenderSlide) => void
  /** Replace the whole deck from a rebuilt result (an op transaction may touch any slide) */
  applyDeck: (all: RenderSlide[], goTo?: number) => void
  flushNotes: () => Promise<void>
  /** a member of the entered group comes with that group's id and the groups above the member */
  findNodeCtx: (
    id: string,
  ) => { node: RenderNode; groupId?: string; groups?: GroupRenderNode[] } | null
  groupIdOf: (id: string) => string | undefined
  startEdit: (sourceId: string, caret?: { x: number; y: number }, selection?: EditSelection) => void
  undo: () => Promise<void>
  redo: () => Promise<void>
  onTransform: (
    sourceId: string,
    box: { x: number; y: number; w: number; h: number; rotationDeg: number },
    preview?: boolean,
    groupId?: string,
  ) => Promise<void>
  /** Open the format-background pane (canvas context menu entry) */
  openBgFormat: () => void
  /** Open the format pane for the selection; 'size' lands on its Size & Properties tab */
  openFormat: (section?: FormatSection) => void
  /** Open the comments pane with the composer focused */
  newComment: () => void
  /** Open the "Change Shape" gallery popover for a shape (context menu entry) */
  openChangeShape: (targetId: string, x: number, y: number) => void
  /** Open the Alt Text dialog for a top-level object */
  openAltText: (sourceId: string) => void
  /** Open a picture's image data in the zoomable viewer (context menu entry) */
  openPictureViewer: (sourceId: string, dataUrl: string) => void
  /** the Text Pane of a real diagram, on the item at `path` when given */
  openSmartArtText: (sourceId: string, path?: number[], point?: { x: number; y: number }) => void
}
