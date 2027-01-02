import { flushSync } from 'react-dom'
import { WHITEBOARD_NAME } from '../shared/name'
import { darkPageColor } from '@genoffice/ui/dark-page-color'
import {
  useCallback,
  useEffect,
  useLayoutEffect,
  useId,
  useMemo,
  useRef,
  useState,
  type CSSProperties,
  type MouseEvent as ReactMouseEvent,
  type PointerEvent as ReactPointerEvent,
  type ReactNode,
} from 'react'
import {
  Dropdown,
  IS_MAC_PLATFORM,
  GensparkMark,
  NumberSpin,
  aiPanelInitiallyOpen,
  rememberAiPanelOpen,
  useAiPanelPrefs,
  useAiSidebarEnabled,
  useAutoSavePref,
  useDismissablePopover,
} from '@genoffice/ui'
import {
  textOf,
  turnOf,
  withText,
  withoutEmptyText,
  MAX_PAGES,
  MAX_PAGE_OBJECTS,
  MAX_TOPIC_PICTURE,
  topicPictureSize,
  type TopicPicture,
  linkedPage,
  pageOf,
  withPage,
  type ArrowShape,
  type Board,
  type Page,
  type Point,
  type MindStructure,
  type Shape,
  withColor,
  type JumpStyle,
  type LineJumps,
} from '../shared/board'
import { revisionCounter } from '../shared/revision'
import type { InsertTarget, Snapshot, WhiteboardApi } from '../shared/api'
import {
  bounds,
  boxBetween,
  fitShows,
  fitTo,
  gridAt,
  reveal,
  stepAside,
  viewBox,
  worldPoint,
  zoomAt,
  pinched,
  type Box,
  type Camera,
  clearSpan,
  panToShow,
} from './geometry'
import { barPlace, panelPlace } from './bar-place'
import { colorName } from './color-names'
import { StartTemplates, TemplatePicture, TEMPLATES, type TemplateKind } from './StartTemplates'
import { wheeled } from './wheel'
import { FL_STACK, Icon, type IconName } from './icons'
import { PageTabs } from './PageTabs'
import { MarkersPanel } from './MarkersPanel'
import { ShapeView, arrowLabelLines, editorBox, fitSections, fontOf } from './ShapeView'
import { applyOps } from '../ops/board-ops'
import { lineJumps, type Hops } from './line-jumps'
import { AiPanel } from './ai/AiPanel'
import { replyStateOf } from './ai/reply-state'
import { linePicture } from './line-pictures'
import { JUMP_GLYPHS, QuickText, StylePanel, styleable } from './StylePanel'
import { ContextMenu, type MenuItem } from './ContextMenu'
import { pagePicture } from './page-picture'
import { pictureOf, pictureScope } from './picture'
import { drawnBounds } from './shape-layout'
import { resolveDarkBoard, useBoardThemeIsDark, writeDarkBoardPref } from './dark-board-pref'
import { changeFits } from './change-fits'
import { arrivalOffset, copiedText, pastesObjects } from './clipboard'
import { menuSelection, pasteOffset, pressHeld } from './context-menu'
import {
  DIAGRAM_ACCEPT,
  DIAGRAM_FILE_RE,
  MAX_DIAGRAM_BYTES,
  importDiagramPages,
  withDiagramPages,
  pastedDiagram,
  type DiagramFile,
} from './import/import-diagram'
import { xmindFile } from './export/xmind'
import { MIND_MAP_FILE_RE } from './import/mind-map-file'
import { TableDataDialog } from './table-data/TableDataDialog'
import { detectMapping } from './table-data/columns'
import { diagramTable, tableText } from './table-data/export'
import {
  MAX_TABLE_BYTES,
  TABLE_ACCEPT,
  TABLE_FILE_RE,
  pastedTable,
  tableOf,
  type Table,
} from './table-data/rows'
import { readPicture } from './import/read-picture'
import {
  dragTurn,
  pivot,
  rotatable,
  rotateShapes,
  settled,
  stretched,
  turnable,
  turners,
  turnStep,
  withTurn,
} from './rotate'
import { LinkPanel } from './LinkPanel'
import { withLink } from './link'
import { lookOf, restyle, withLook, type Look, type StylePatch } from './style'
import { useI18n, type StringKey } from './i18n/locale'
import type { VisioNote } from '../shared/visio'
import { applyReply } from './ai/apply-reply'
import { isExpired, runExternalOps } from './external-ops'
import type { ExternalOpsRequest } from '../shared/external-ops'
import type { BoardReply } from './ai/board-assistant'
import {
  arrowThrough,
  attachedArrow,
  connectTarget,
  followConnectors,
  midpoint,
  removeShapes,
  MAX_LINE_POINTS,
  bendPath,
  routePoints,
  withBend,
  withoutLoosePorts,
  SIDE_PORTS,
  elbowRun,
  sidePort,
  sidePortPoint,
  withPort,
  withRunAt,
  type Port,
} from './connectors'
import {
  asMindMap,
  canBeMindMap,
  hasLevel,
  kept,
  mindMapOf,
  revealed,
  subtopics,
  topicsOf,
  withBoundary,
  withLabels,
  withPicture,
  takesPicture,
  withMark,
  withFold,
  branchWith,
  copyOf,
  dropUnder,
  neighbour,
  withDrop,
  withStructure,
  withTheme,
  wearsTheme,
  themeFrom,
  sameTheme,
  withTopicUnder,
  withTopicBeside,
  isTopic,
  themeOf,
  structureOf,
  withoutBranches,
  withLevel,
  withParent,
  withRelationship,
  withTopic,
} from './mind-map'
import { OutlinePanel } from './OutlinePanel'
import { outlineOf } from './outline'
import {
  MAP_THEMES,
  MAP_THEME_NAMES,
  MAX_KEPT_THEMES,
  keepThemes,
  keptThemes,
  type MapTheme,
  type ThemeColours,
} from '../shared/mind-themes'
import { placeLabels } from './ai/diagram-labels'
import { diagramShapes, relayout, type DiagramSpec, type Direction } from './ai/diagram-layout'
import {
  LIBRARY,
  SHAPE_SECTIONS,
  libraryEntry,
  placedShape,
  shapeDef,
  type ShapeDef,
  type ShapeName,
} from './shape-library'
import {
  frameAt,
  addLane,
  copyOffset,
  laneEditorBox,
  poolGroup,
  poolLanes,
  removeLane,
  removeWithPools,
  resizeLane,
  withPoolLinks,
  withPools,
  swept,
} from './swimlanes'
import { snapCorner, snapMove, snapTargets, type Guide, type SnapTargets } from './guides'
import {
  align,
  copyShapes,
  distribute,
  group,
  reorder,
  setLocked,
  ungroup,
  withGroups,
  type Align,
  type Layer,
} from './arrange'

const tools = [
  ['select', 'V', 'toolSelect'],
  ['hand', 'H', 'toolPan'],
  ['note', 'N', 'toolNote'],
  ['text', 'T', 'toolText'],
  ['rectangle', 'R', 'toolRectangle'],
  ['ellipse', 'O', 'toolEllipse'],
  ['arrow', 'A', 'toolArrow'],
  ['pen', 'P', 'toolDraw'],
  ['eraser', 'E', 'toolEraser'],
  ['frame', 'F', 'toolFrame'],
  ['comment', 'C', 'toolComment'],
] as const
// the tools with a button of their own on the rail, between its other buttons; the rectangle and
// the ellipse are in the panel of the Shapes button
const RAIL = [
  ['select', 'hand'],
  ['note', 'text'],
  ['arrow', 'pen', 'eraser'],
  ['frame', 'comment'],
]
type Tool = (typeof tools)[number][0] | ShapeName
/** a drawing tool's glyph: the pen and eraser wear Docs' Draw-tab drawings, the comment Docs' New Comment */
const TOOL_ICON: Record<(typeof tools)[number][0], IconName> = {
  select: 'select',
  hand: 'handTool',
  note: 'note',
  text: 'textBox',
  rectangle: 'rectangle',
  ellipse: 'ellipse',
  arrow: 'arrow',
  pen: 'drawPen',
  eraser: 'drawEraser',
  frame: 'frame',
  comment: 'comment',
}
type Panel =
  | 'comments'
  | 'find'
  | 'pages'
  | 'map'
  | 'timer'
  | 'templates'
  | 'shapes'
  | 'color'
  | 'preferences'
  | 'export'
  | 'arrange'
  | 'structure'
  | 'outline'
  | 'markers'
  | 'style'
  | 'link'
  | 'more'
  | 'help'
const STRUCTURES = [
  ['map', 'structMap', 'structMap'],
  ['right', 'structRight', 'structRight'],
  ['left', 'structLeft', 'structLeft'],
  ['org', 'structOrg', 'structOrg'],
  ['tree', 'structTree', 'structTree'],
  ['timeline', 'structTimeline', 'structTimeline'],
  ['fishbone', 'structFishbone', 'structFishbone'],
] as const
type FindScope = 'all' | 'frames' | 'comments'
const findScopes = [
  ['all', 'findAll'],
  ['frames', 'toolFrame'],
  ['comments', 'toolComment'],
] as const
// Panels that stay open while the board is worked on: the map is looked at while panning, and
// style, arrange and link follow the selection from one object to the next. They keep a close
// button. Every other panel is a menu: a press anywhere outside it closes it.
const STAYS: ReadonlySet<Panel> = new Set(['map', 'style', 'arrange', 'link', 'outline'])
// Panels of the selection: they open beside its bar
const BY_BAR: ReadonlySet<Panel> = new Set([
  'color',
  'style',
  'arrange',
  'link',
  'structure',
  'markers',
])
type Grid = 'dots' | 'lines' | 'none'

const palette = [
  '#fef08a',
  '#fecdd3',
  '#bfdbfe',
  '#bbf7d0',
  '#e9d5ff',
  '#ffffff',
  '#253247',
  '#0869d6',
  '#ef4444',
]
// what is put beside the objects of a page keeps this far from them
const BESIDE_GAP = 72
const resetCamera: Camera = { x: 0, y: 0, zoom: 1 }

/** What the pen and the sticky note put down next, picked beside the tool rail. */
type Ink = { penColor: string; penWidth: number; noteColor: string }
const DEFAULT_INK: Ink = { penColor: '#253247', penWidth: 3, noteColor: palette[0] }
const PEN_COLORS = [
  '#253247',
  '#0869d6',
  '#ef4444',
  '#16a34a',
  '#f59e0b',
  '#7c3aed',
  '#db2777',
  '#0891b2',
  '#64748b',
]
const PEN_WIDTHS = [1.5, 3, 5, 8]
const NOTE_COLORS = palette.slice(0, 5)

// the zoom slider runs evenly over the zoom's 0.1 to 4 range: each step the same factor
const zoomStep = (zoom: number) => Math.round((100 * Math.log(zoom / 0.1)) / Math.log(40))
const stepZoom = (step: number) => 0.1 * 40 ** (step / 100)
const chord = (keys: string) =>
  IS_MAC_PLATFORM
    ? keys
        .replace('Alt+', '\u2325')
        .replace('Shift+', '\u21e7')
        .replace('Cmd+', '\u2318')
        .replace('Left', '\u2190')
        .replace('Right', '\u2192')
    : keys.replace('Cmd+', 'Ctrl+').replace('Left', '\u2190').replace('Right', '\u2192')

interface Gesture {
  pointer: number
  start: Point
  screen: Point
  camera: Camera
  before: Page
  // what was selected as the pointer came down, before the press changed it
  picked: Set<string>
  selected: Set<string>
  // what a move carries: the selection, whole pools and what sits in their lanes
  moving: ReadonlySet<string>
  kind:
    | 'pan'
    | 'move'
    | 'resize'
    | 'rotate'
    | 'marquee'
    | 'erase'
    | 'draw'
    | 'endpoint'
    | 'bend'
    | 'segment'
  tool: Tool
  // the arrow end being dragged, and the object an arrow being drawn starts on
  end?: 'start' | 'end'
  // the point of a line's path being dragged as a bend, or the place a new one goes in
  bend?: { at: number; insert: boolean }
  from?: string
  fromAt?: Port
  lane?: string
  id: string
  points: Point[]
  next?: Shape[]
  hit?: Shape
  targets?: SnapTargets
  // the one topic of a mind map being dragged, which takes its branch along
  topic?: string
}

const NO_GUIDES: Guide[] = []

/**
 * A number of the selected object that can be typed. What is typed is taken when the field is
 * left or Enter is pressed, so a number is whole before it moves anything, and is one step to
 * undo. A step of its arrows is whole as it is, and taken at once.
 */
function MeasureField({
  label,
  value,
  set,
  min,
}: {
  label: string
  value: number
  set(value: number): void
  min?: number
}) {
  const shown = String(Math.round(value * 100) / 100)
  const [draft, setDraft] = useState<string>()
  const take = (text = draft) => {
    const typed = Number(text)
    setDraft(undefined)
    if (text === undefined || text.trim() === '' || !Number.isFinite(typed)) return
    if (Math.abs(typed) > 1e7 || (min !== undefined && typed < min) || typed === value) return
    set(typed)
  }
  return (
    <label>
      {label}
      <NumberSpin onStep={take}>
        <input
          // the platform's number field reads a number as the user's locale writes it
          type="number"
          step="any"
          min={min}
          aria-label={label}
          value={draft ?? shown}
          onChange={(event) => setDraft(event.target.value)}
          onBlur={() => take()}
          onKeyDown={(event) => {
            if (event.key === 'Enter') take()
            // Escape drops what is typed, however long it is held; with nothing typed it is
            // the panel's to close on
            else if (event.key === 'Escape' && (draft !== undefined || event.repeat))
              setDraft(undefined)
            else return
            event.stopPropagation()
          }}
        />
      </NumberSpin>
    </label>
  )
}

const VISIO_NOTE: Record<VisioNote['kind'], StringKey> = {
  rotated: 'visioNoteRotated',
  pictures: 'visioNotePictures',
  boxes: 'visioNoteBoxes',
  truncated: 'visioNoteTruncated',
  pages: 'visioNotePages',
  mindMap: 'mindMapLeftOut',
}
const OFF_BOARD = '.whiteboard-ai,.popup,.error-banner,.context-menu,.modal-backdrop'
const TEXT_FIELD = 'input,textarea,select,[contenteditable]'

// a board as it was, and the page that was on screen then
interface Past {
  board: Board
  page: string
}

interface Edit {
  target: string
  before: Board
  // set when this edit follows the object's creation: the state to go back to if it stays empty
  created?: { board: Board; undo: Past[]; redo: Past[] }
  // the object was just drawn: its bar is there while its first words are typed
  drawn?: boolean
  // the text there is a stand-in name, selected so that typing replaces it
  all?: boolean
}

function newShape(
  tool: Tool,
  id: string,
  start: Point,
  end: Point,
  points: Point[],
  ink: Ink = DEFAULT_INK,
): Shape {
  if (tool === 'arrow' || tool === 'pen') {
    const path = tool === 'arrow' ? [start, end] : points
    const rectangle = bounds(path.map((p) => ({ ...p, width: 1, height: 1 })))
    return {
      ...rectangle,
      id,
      type: tool,
      color: tool === 'pen' ? ink.penColor : '#253247',
      ...(tool === 'pen' && ink.penWidth !== DEFAULT_INK.penWidth
        ? { strokeWidth: ink.penWidth }
        : {}),
      points: path.map((p) => ({ x: p.x - rectangle.x, y: p.y - rectangle.y })),
    }
  }
  const isClick = Math.hypot(start.x - end.x, start.y - end.y) < 5
  const def = libraryEntry(tool)
  if (def)
    return placedShape(
      tool as ShapeName,
      id,
      isClick ? { ...start, width: def.width, height: def.height } : boxBetween(start, end),
    )
  const type =
    tool === 'note' || tool === 'text' || tool === 'frame' || tool === 'comment'
      ? tool
      : 'rectangle'
  const width = type === 'frame' ? 500 : type === 'note' ? 180 : type === 'text' ? 270 : 150
  const height = type === 'frame' ? 300 : type === 'note' ? 150 : type === 'text' ? 55 : 100
  return {
    ...(isClick ? { ...start, width, height } : boxBetween(start, end)),
    id,
    type,
    color: type === 'note' ? ink.noteColor : type === 'comment' ? palette[2] : '#ffffff',
    text: '',
  }
}

/**
 * A shape gallery cell, as Docs' Shapes gallery: the shape's solid silhouette in the
 * glyph ink, its inner lines (a document's fold, a database's lid) cut out of the fill
 * with a mask so they read on any band, never painted over in white.
 */
function ShapeIcon({ name }: { name: ShapeName }) {
  const cut = `wbs${useId().replace(/:/g, '')}`
  const def: ShapeDef = LIBRARY[name]
  const lines = {
    fill: 'none',
    stroke: 'black',
    strokeLinecap: 'round',
    strokeLinejoin: 'round',
  } as const
  if (def.icon)
    return (
      <svg className="wb-shape" viewBox="0 0 48 48" aria-hidden="true">
        <path d={def.icon} fill="currentColor" />
      </svg>
    )
  if ('glyph' in def)
    return (
      <svg className="wb-shape" viewBox="0 0 48 48" aria-hidden="true">
        {def.glyph.lines && (
          <mask id={cut} maskUnits="userSpaceOnUse" x="0" y="0" width="48" height="48">
            <rect width="48" height="48" fill="white" />
            <path d={def.glyph.lines} strokeWidth={2.8} {...lines} />
          </mask>
        )}
        <path
          d={def.glyph.fill}
          fill="currentColor"
          mask={def.glyph.lines ? `url(#${cut})` : undefined}
        />
      </svg>
    )
  const height = Math.min(22, (22 * def.height) / def.width)
  return (
    <svg className="wb-shape" viewBox="0 0 24 24" aria-hidden="true">
      <g transform={`translate(1 ${(24 - height) / 2})`}>
        {def.detail && (
          <mask id={cut} maskUnits="userSpaceOnUse" x="-1" y="-12" width="24" height="48">
            <rect x="-1" y="-12" width="24" height="48" fill="white" />
            <path d={def.detail(22, height)} strokeWidth={1.4} {...lines} />
          </mask>
        )}
        <path
          d={def.path(22, height)}
          fill="currentColor"
          mask={def.detail ? `url(#${cut})` : undefined}
        />
      </g>
    </svg>
  )
}

/** the connector routes' glyphs */
const ROUTE_ICONS = {
  straight: 'routeStraight',
  elbow: 'routeElbow',
  curved: 'routeCurved',
} as const

/** the four layer moves: each its own glyph (to front and forward are not one move) */
const LAYER_ICONS = {
  front: 'arrangeToFront',
  forward: 'arrangeForward',
  backward: 'arrangeBackward',
  back: 'arrangeToBack',
} as const satisfies Record<Layer, IconName>

const ROUTE_LABELS = {
  straight: 'routeStraight',
  elbow: 'routeElbow',
  curved: 'routeCurved',
} as const

function worldEnds(arrow: ArrowShape, shapes: readonly Shape[]): [Point, Point] {
  const points = routePoints(arrow, new Map(shapes.map((shape) => [shape.id, shape])))
  return [points[0], points[points.length - 1]]
}

function download(blob: Blob, name: string) {
  const url = URL.createObjectURL(blob)
  const anchor = document.createElement('a')
  anchor.href = url
  anchor.download = name
  anchor.click()
  window.setTimeout(() => URL.revokeObjectURL(url), 30000)
}

function imageFromUrl(url: string): Promise<HTMLImageElement> {
  return new Promise((resolve, reject) => {
    const image = new Image()
    image.onload = () => resolve(image)
    image.onerror = reject
    image.src = url
  })
}

async function svgCanvas(markup: string): Promise<HTMLCanvasElement> {
  const url = URL.createObjectURL(new Blob([markup], { type: 'image/svg+xml' }))
  try {
    const image = await imageFromUrl(url)
    const canvas = document.createElement('canvas')
    canvas.width = image.width
    canvas.height = image.height
    const ctx = canvas.getContext('2d')
    if (!ctx) throw new Error('Canvas is unavailable.')
    ctx.drawImage(image, 0, 0)
    return canvas
  } finally {
    URL.revokeObjectURL(url)
  }
}

function readDataUrl(file: Blob): Promise<string> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader()
    reader.onload = () => resolve(String(reader.result))
    reader.onerror = () => reject(reader.error)
    reader.readAsDataURL(file)
  })
}

function Button({
  icon,
  label,
  action,
  pressed,
  disabled,
  keys,
  tip,
  kbd,
  place,
  opens,
  size,
  text,
  glyph,
}: {
  icon: IconName
  /** drawn in place of the icon: the shape in hand on the Shapes button */
  glyph?: ReactNode
  label: string
  action(): void
  pressed?: boolean
  disabled?: boolean
  keys?: string
  /** the ScreenTip's name line when it is not the label (a label that already carries its key) */
  tip?: string
  /** the key shown after the name, when it is not a chord from `keys` */
  kbd?: string
  /** 'right' for a button in the vertical rail: the tip sits beside it */
  place?: 'right'
  /** the panel this button opens and closes */
  opens?: Panel
  /** the glyph slot: FL_SMALL on the palettes, FL_STACK on the small rows */
  size?: number
  /** the label is written beside the glyph */
  text?: boolean
}) {
  return (
    <button
      className={text ? 'icon-button labeled' : 'icon-button'}
      type="button"
      data-tip={tip ?? label}
      data-tip-kbd={kbd ?? (keys ? chord(keys) : undefined)}
      data-tip-place={place}
      data-opens={opens}
      data-glyph={place || text ? icon : undefined}
      aria-label={label}
      onClick={action}
      aria-pressed={pressed}
      disabled={disabled}
    >
      {glyph ?? <Icon name={icon} size={size} />}
      {text && <span className="button-text">{label}</span>}
    </button>
  )
}

const AUTO_SAVE_MS = 30_000
const PORT_REACH = 10

export function App({ initial, api }: { initial: Snapshot; api: WhiteboardApi }) {
  const { lang, t } = useI18n()
  const [board, setBoard] = useState(initial.board)
  const current = useRef(initial.board)
  // the page on screen: the one every tool, list and reader works on
  const [pageId, setPageId] = useState(initial.board.pages[0].id)
  const shown = useRef(pageId)
  const page = pageOf(board, pageId)
  const live = () => pageOf(current.current, shown.current)
  // where each page was left, to come back to
  const cameras = useRef(new Map<string, Camera>())
  const [revisionOf] = useState(() => revisionCounter(initial.board))
  const checked = useRef<Board | undefined>(undefined)
  const refusedSaid = useRef<string | undefined>(undefined)
  const [savedRevision, setSavedRevision] = useState(initial.dirty ? -1 : 0)
  const [hasSaved, setHasSaved] = useState(Boolean(initial.path))
  // the board's file, when it has one: what an export is named after
  const [filePath, setFilePath] = useState(initial.path)
  const dirty = revisionOf(board) !== savedRevision
  const [autoSave, setAutoSave] = useAutoSavePref('whiteboard.autoSave', api)
  const [autoSaveFailed, setAutoSaveFailed] = useState(false)
  const [onlySelected, setOnlySelected] = useState(false)
  const [look, setLook] = useState<Look>()
  const undo = useRef<Past[]>([])
  const redo = useRef<Past[]>([])
  // the boards Undo stepped back from: a reply that made one of them is off the board
  const undone = useRef(new WeakSet<Board>())
  const [tool, setTool] = useState<Tool>('select')
  const [ink, setInk] = useState(DEFAULT_INK)
  const [camera, setCamera] = useState(resetCamera)
  const [selection, setSelection] = useState(new Set<string>())
  const [preview, setPreview] = useState<Shape[] | null>(null)
  const [marquee, setMarquee] = useState<Box>()
  const [editing, setEditing] = useState<Edit>()
  const [panel, setPanel] = useState<Panel>()
  const popup = useRef<HTMLElement>(null)
  const outlineOn = useRef<string | undefined>(undefined)
  const [themes, setThemes] = useState(keptThemes)
  const keep = (next: ThemeColours[]) => {
    keepThemes(next)
    setThemes(keptThemes())
  }
  const [outlineFocus, setOutlineFocus] = useState<{ id: string }>()
  // a press outside a menu panel closes it (as does leaving the window); a press on the
  // button that opened it is left to that button, which closes it itself. Other lit buttons
  // (the tool in hand, an arrow's route) are outside it like the rest of the board
  useDismissablePopover(panel !== undefined && !STAYS.has(panel), () => setPanel(undefined), {
    inside: () => [popup.current, ...document.querySelectorAll(`[data-opens="${panel}"]`)],
  })
  // the selection bar as laid out: where it may sit depends on how wide it turns out
  const [barSize, setBarSize] = useState({ width: 375, height: 39 })
  const barWatch = useRef<ResizeObserver | undefined>(undefined)
  const selectionBar = useCallback((bar: HTMLDivElement | null) => {
    barWatch.current?.disconnect()
    barWatch.current = undefined
    if (!bar) return
    const read = () =>
      setBarSize((last) =>
        last.width === bar.offsetWidth && last.height === bar.offsetHeight
          ? last
          : { width: bar.offsetWidth, height: bar.offsetHeight },
      )
    read()
    barWatch.current = new ResizeObserver(read)
    barWatch.current.observe(bar)
  }, [])
  // the open panel as laid out, for the ones that stand beside the selection bar
  const [popupSize, setPopupSize] = useState({ width: 250, height: 320 })
  const popupWatch = useRef<ResizeObserver | undefined>(undefined)
  const popupBox = useCallback((box: HTMLElement | null) => {
    popup.current = box
    popupWatch.current?.disconnect()
    popupWatch.current = undefined
    if (!box) return
    const read = () =>
      setPopupSize((last) =>
        last.width === box.offsetWidth && last.height === box.offsetHeight
          ? last
          : { width: box.offsetWidth, height: box.offsetHeight },
      )
    read()
    popupWatch.current = new ResizeObserver(read)
    popupWatch.current.observe(box)
  }, [])
  const popupLast = useRef<{ left: number; top: number } | undefined>(undefined)
  const [linkSource, setLinkSource] = useState<string>()
  // the times the link panel was asked for from the menu: each starts it over, field focused,
  // also when it is already open
  const [linkAsked, setLinkAsked] = useState(0)
  const [menu, setMenu] = useState<{ at: Point; world: Point; hit?: string }>()
  const [aiOpen, setAiOpen] = useState(() => aiPanelInitiallyOpen('whiteboard.showAi'))
  const aiSidebarEnabled = useAiSidebarEnabled(setAiOpen)
  const { side: aiSide } = useAiPanelPrefs()
  useEffect(() => rememberAiPanelOpen('whiteboard.showAi', aiOpen), [aiOpen])
  const [aiAsked, setAiAsked] = useState<{ text: string; nonce: number }>()
  // experimental voice control hands a request to the panel from the main process
  useEffect(() => {
    const ask = (event: Event): void => {
      const text = (event as CustomEvent<unknown>).detail
      if (typeof text !== 'string' || !text.trim()) return
      setAiOpen(true)
      setAiAsked((last) => ({ text, nonce: (last?.nonce ?? 0) + 1 }))
    }
    window.addEventListener('genoffice:ask-assistant', ask)
    return () => window.removeEventListener('genoffice:ask-assistant', ask)
  }, [])
  const [query, setQuery] = useState('')
  // which objects the Find list shows; the Comments button opens it on comments
  const [scope, setScope] = useState<FindScope>('all')
  const [grid, setGrid] = useState<Grid>('dots')
  const [snap, setSnap] = useState(false)
  const themeDark = useBoardThemeIsDark()
  const [darkBoard, setDarkBoard] = useState(() => resolveDarkBoard(themeDark))
  useEffect(() => setDarkBoard(resolveDarkBoard(themeDark)), [themeDark])
  const toggleDarkBoard = () => {
    if (themeDark) writeDarkBoardPref(!darkBoard)
    setDarkBoard(!darkBoard)
  }
  const [space, setSpace] = useState(false)
  const [present, setPresent] = useState(false)
  const [timerEnd, setTimerEnd] = useState<number>()
  const [remaining, setRemaining] = useState(0)
  const [timerDone, setTimerDone] = useState(false)
  const [error, setError] = useState('')
  const [importNotes, setImportNotes] = useState(initial.importNotes ?? [])
  const [leftOut, setLeftOut] = useState(0)
  // the start cards of an empty page, put away until the board is opened again
  const [startClosed, setStartClosed] = useState(false)
  const [dragging, setDragging] = useState(false)
  // `drop` marks the topic a dragged one would hang from, which shows no ports
  const [connectHover, setConnectHover] = useState<{ id: string; at?: Port; drop?: boolean }>()
  const [guides, setGuides] = useState(NO_GUIDES)
  useEffect(() => setConnectHover(undefined), [tool])
  const inserting = useRef(false)
  const [, refreshStatus] = useState(0)
  const surface = useRef<SVGSVGElement>(null)
  const scene = useRef<SVGGElement>(null)
  const importInput = useRef<HTMLInputElement>(null)
  const diagramInput = useRef<HTMLInputElement>(null)
  const tableInput = useRef<HTMLInputElement>(null)
  // a table waiting for its columns to be chosen; `pasted` is its text off the clipboard
  const [tableQueue, setTableQueue] = useState<{ id: string; table: Table; pasted?: string }[]>([])
  const tableData = tableQueue.at(0)
  const tableDone = () => setTableQueue((queue) => queue.slice(1))
  const gesture = useRef<Gesture | undefined>(undefined)
  const touches = useRef(new Map<number, Point>())
  const pinch = useRef<{ camera: Camera; from: [Point, Point] } | undefined>(undefined)
  const clipboard = useRef<Shape[]>([])
  const copied = useRef<ReadonlySet<string>>(new Set())
  // the objects to paste were copied on another board, and are with the app
  const [elsewhere, setElsewhere] = useState(Boolean(initial.copied))
  const activeLane = useRef<string | undefined>(undefined)
  const lastClick = useRef<{ id: string; time: number; point: Point } | undefined>(undefined)
  // the popup, dialog or assistant the keys were last given to; they are its while it is there
  const keysOffBoard = useRef<Element | null>(null)
  const endedEdit = useRef<Edit | undefined>(undefined)
  const activeSave = useRef<Promise<void> | undefined>(undefined)
  const shapes = preview ?? page.shapes
  // the crossings each line hops; a line whose hops stay the same keeps the same list, so it
  // is not drawn again
  const jumpLists = useRef(new Map<string, Hops>())
  const jumps = useMemo(() => {
    const found = lineJumps(shapes, page.lineJumps)
    const kept = new Map<string, Hops>()
    for (const [id, hops] of found) {
      const before = jumpLists.current.get(id)
      const same =
        before &&
        before.style === hops.style &&
        before.at.length === hops.at.length &&
        before.at.every((d, i) => d === hops.at[i])
      kept.set(id, same ? before : hops)
    }
    jumpLists.current = kept
    return kept
  }, [shapes, page.lineJumps])
  const selected = shapes.filter((shape) => selection.has(shape.id))
  const only = selected.length === 1 ? selected[0] : undefined
  // the path of the one straight line selected: its bends are dragged, and new ones pulled out
  const bendable =
    only?.type === 'arrow' && !only.locked && !editing && !present
      ? bendPath(only, new Map(shapes.map((shape) => [shape.id, shape])))
      : undefined
  // the mind map the one selected object is a topic of
  const topicOf = only && !editing && !present ? mindMapOf(shapes, only.id) : undefined
  // the colours the map of the selected topic is in: what can be kept as a theme
  const mapTheme = panel === 'structure' && only ? themeFrom(shapes, only.id) : undefined
  // the outline stays on the mind map it was opened on, by its central topic, while its lines
  // are typed in and steps are taken back
  if (topicOf) outlineOn.current = topicOf.root
  const outline =
    panel === 'outline' && outlineOn.current ? outlineOf(shapes, outlineOn.current) : undefined
  // the mind map every selected object is a topic of: what a boundary goes around
  const topicsPicked =
    !editing && !present
      ? topicsOf(
          shapes,
          selected.map((shape) => shape.id),
        )
      : undefined
  // topics of a mind map, or objects that were and still carry markers or labels: what the
  // markers panel is for
  const marking =
    !editing &&
    !present &&
    selected.length > 0 &&
    (topicsPicked ||
      selected.every(
        (shape) => !shape.locked && (shape.marks?.length || shape.labels?.length || shape.picture),
      ))
  // the board's line jumps are on and showing
  const segment =
    only?.type === 'arrow' && !only.locked && !editing && !present
      ? elbowRun(only, new Map(shapes.map((shape) => [shape.id, shape])))
      : undefined
  const jumpsShown = Boolean(page.lineJumps && !page.lineJumps.hidden)
  const editor =
    editing && shapes.find((shape) => shape.id === editing.target && textOf(shape) !== undefined)
  const selectedBox = selected.length ? bounds(selected) : undefined
  const pool = selected.some((item) => item.locked) ? undefined : poolGroup(selected)
  const turned = (item: Shape) =>
    turnOf(item)
      ? `rotate(${turnOf(item)} ${item.x + item.width / 2} ${item.y + item.height / 2})`
      : undefined
  const angled = selected.find((item) => !item.locked && rotatable(item))
  // the one object selected, whose place and size are typed as well as dragged
  const placed = selected.length === 1 && !selected[0].locked ? selected[0] : undefined
  const movable = placed && !(placed.type === 'arrow' && (placed.from || placed.to))
  const sizable = placed && !['arrow', 'pen', 'lane', 'pool'].includes(placed.type)
  const place = (op: Record<string, unknown>) =>
    arrange(
      (items) =>
        applyOps({ shapes: items }, [{ ...op, id: placed!.id }], { id: () => crypto.randomUUID() })
          .board.shapes,
    )
  const measure = (label: string, value: number, set: (value: number) => void, min?: number) => (
    <MeasureField key={`${placed!.id}${label}`} label={label} value={value} set={set} min={min} />
  )
  // above the top edge of one object as it stands, or of the box around several
  const turnHandle =
    selectedBox && turnable(selected)
      ? selected.length === 1
        ? {
            transform: turned(selected[0]),
            x: selected[0].x + selected[0].width / 2,
            y: selected[0].y - 3 / camera.zoom,
          }
        : {
            transform: undefined,
            x: selectedBox.x + selectedBox.width / 2,
            y: selectedBox.y - 3 / camera.zoom,
          }
      : undefined
  const screenPoint = (x: number, y: number) => {
    const rect = surface.current?.getBoundingClientRect()
    return { x: x - (rect?.left ?? 0), y: y - (rect?.top ?? 0) }
  }
  const center = () => ({
    x: (surface.current?.clientWidth ?? 0) / 2,
    y: (surface.current?.clientHeight ?? 0) / 2,
  })

  // a change the main process would not keep is not made here either
  function holds(next: Board) {
    if (next === checked.current) return true
    const sound = changeFits(current.current, next)
    if (sound) checked.current = next
    else setError(t('errNotKept'))
    return sound
  }

  function update(next: Board) {
    if (next === current.current || !holds(next)) return
    current.current = next
    setBoard(next)
    // the app says so again if it refuses this board as well
    const said = refusedSaid.current
    if (said) {
      refusedSaid.current = undefined
      // only that notice: another message shown since stays
      setError((now) => (now === said ? '' : now))
    }
    api.update(next, revisionOf(next))
  }

  function history(before: Board, page = shown.current) {
    undo.current = [...undo.current.slice(-79), { board: before, page }]
    redo.current = []
  }

  function commitPage(next: Page) {
    return commit(withPage(current.current, next))
  }

  function showPage(id: string) {
    const next = pageOf(current.current, id)
    if (next.id === shown.current) return
    stopEdit()
    // a drag still held would be released onto the page shown next
    const held = gesture.current
    if (held) {
      gesture.current = undefined
      if (surface.current?.hasPointerCapture(held.pointer))
        surface.current.releasePointerCapture(held.pointer)
      endGesture()
    }
    // a presentation fills the window with each page: that is not the view to come back to
    if (!present) cameras.current.set(shown.current, camera)
    shown.current = next.id
    // a click after the turn is not the second of a double click begun before it
    lastClick.current = undefined
    setPageId(next.id)
    setSelection(new Set())
    api.showPage(next.id)
    const kept = cameras.current.get(next.id)
    // however the page came to be shown, a presentation fills the window with it
    if (present) fit(staged(next.shapes))
    else if (kept) setCamera(kept)
    else fit(next.shapes)
  }

  // work that finishes later holds a `showPage` from the render it began in
  const showNow = useRef(showPage)
  showNow.current = showPage

  // what a presentation fills the window with: the frames of a page, or all of it
  function staged(items: Shape[]) {
    const frames = items.filter((item) => item.type === 'frame')
    return frames.length ? frames : items
  }

  // while presenting, to the page before or after
  function presentPage(by: number) {
    const { pages } = current.current
    const next = pages[pages.indexOf(live()) + by]
    if (next) showPage(next.id)
  }

  // a presentation changes no view: the page on screen goes back to the one it had
  function endPresent() {
    if (!present) return
    setPresent(false)
    const kept = cameras.current.get(shown.current)
    if (kept) setCamera(kept)
    else framing.current = 'page'
  }

  // the board is a different size once the panels have come or gone: what is fitted to it
  // waits for that, and is in place before the board is painted at the new size
  const framing = useRef<'stage' | 'page'>(undefined)
  useLayoutEffect(() => {
    const what = framing.current
    framing.current = undefined
    if (what) fit(what === 'stage' ? staged(live().shapes) : live().shapes)
    // eslint-disable-next-line react-hooks/exhaustive-deps -- runs when presenting starts or ends
  }, [present])

  function addPage() {
    const { pages } = current.current
    if (pages.length >= MAX_PAGES) return setError(t('errTooManyPages'))
    stopEdit()
    const added: Page = { id: crypto.randomUUID(), shapes: [] }
    const at = pages.indexOf(live()) + 1
    commit({ ...current.current, pages: [...pages.slice(0, at), added, ...pages.slice(at)] })
    showPage(added.id)
  }

  function duplicatePage(id: string) {
    const { pages } = current.current
    const source = pageOf(current.current, id)
    if (pages.length >= MAX_PAGES) return setError(t('errTooManyPages'))
    stopEdit()
    const copy: Page = {
      ...source,
      id: crypto.randomUUID(),
      ...(source.name ? { name: `${source.name.slice(0, 96)} (2)` } : {}),
      shapes: copyShapes(source.shapes, { x: 0, y: 0 }, () => crypto.randomUUID()),
    }
    const at = pages.indexOf(source) + 1
    commit({ ...current.current, pages: [...pages.slice(0, at), copy, ...pages.slice(at)] })
    cameras.current.set(
      copy.id,
      source.id === shown.current ? camera : (cameras.current.get(source.id) ?? camera),
    )
    showPage(copy.id)
  }

  function removePage(id: string) {
    const { pages } = current.current
    const gone = pages.find((item) => item.id === id)
    if (!gone || pages.length < 2) return
    stopEdit()
    const at = pages.indexOf(gone)
    const beside = pages[at + 1] ?? pages[at - 1]
    const onScreen = gone.id === live().id
    commit({ ...current.current, pages: pages.filter((item) => item !== gone) })
    if (onScreen) showPage(beside.id)
  }

  function renamePage(id: string, typed: string) {
    const renamed = current.current.pages.find((item) => item.id === id)
    if (!renamed) return
    const { name: was, ...rest } = renamed
    const name = typed.trim().slice(0, 100)
    if (name === (was ?? '')) return
    commitPage(name ? { ...rest, name } : rest)
  }

  // to the place `onto` holds, which moves over towards where the page came from
  function movePage(id: string, onto: string) {
    const { pages } = current.current
    const moved = pages.find((item) => item.id === id)
    const to = pages.findIndex((item) => item.id === onto)
    if (!moved || to < 0) return
    const rest = pages.filter((item) => item !== moved)
    const next = [...rest.slice(0, to), moved, ...rest.slice(to)]
    if (next.every((item, index) => item === pages[index])) return
    commit({ ...current.current, pages: next })
  }

  // `on` is the page the change is seen on, when that is not the one on screen
  function commit(next: Board, on?: string) {
    if (!holds(next)) return false
    history(current.current, on)
    update(next)
    return true
  }

  // work begun on a page lands on that page: false when the page is gone
  function backOn(id: string) {
    if (!current.current.pages.some((item) => item.id === id)) return false
    showNow.current(id)
    return true
  }

  // typing or presenting, which a reply arriving meanwhile waits out, as it does a drag
  const occupied = useRef(false)
  occupied.current = Boolean(editing) || present
  async function whenFree(signal: AbortSignal) {
    while (!signal.aborted && (occupied.current || gesture.current))
      await new Promise((resolve) => setTimeout(resolve, 150))
  }

  // where the board a reply made stands: only the latest step can be undone from the chat,
  // or the work done since would go with it
  function replyState(made: Board) {
    return replyStateOf(made, current.current, undone.current, redo.current)
  }

  function undoReply(made: Board) {
    if (current.current !== made || !undo.current.length) return false
    // an empty text box dropped earlier excuses the Undo button's click, not this
    droppedByBlur.current = false
    undoRedo(false)
    return current.current !== made
  }

  function redoReply(made: Board) {
    if (redo.current.at(-1)?.board !== made) return false
    undoRedo(true)
    return true
  }

  // `on` is the page the reply was written for
  function insertAiReply(reply: BoardReply, ids?: ReadonlyMap<string, string>, on?: string) {
    // an edit left open would end after the reply landed, and an empty new text takes the board back to before it
    stopEdit()
    const { pages } = current.current
    const asked = on ? pages.find((item) => item.id === on) : live()
    if (!asked) {
      setError(t('errGeneratedNoFit'))
      return false
    }
    if (reply.newPage && pages.length >= MAX_PAGES) {
      setError(t('errTooManyPages'))
      return false
    }
    const fresh: Page | undefined = reply.newPage && {
      id: crypto.randomUUID(),
      ...(reply.newPage.name ? { name: reply.newPage.name } : {}),
      shapes: [],
    }
    const base = fresh ?? asked
    const outcome = applyReply(
      base,
      reply,
      (shapes) => {
        const boardBounds = bounds(shapes)
        return shapes.length
          ? { x: boardBounds.x + boardBounds.width + BESIDE_GAP, y: boardBounds.y }
          : worldPoint(center(), camera)
      },
      () => crypto.randomUUID(),
      ids,
      current.current.pages.map((item) => item.id),
    )
    if (!outcome) {
      setError(t('errGeneratedNoFit'))
      return false
    }
    if (outcome.board === base) return { applied: false, rejected: outcome.rejected }
    if (fresh) {
      const at = pages.indexOf(asked) + 1
      const made = commit({
        ...current.current,
        pages: [...pages.slice(0, at), outcome.board, ...pages.slice(at)],
      })
      if (!made) return false
      // the page comes up fitted to what was put on it
      showPage(fresh.id)
      setSelection(new Set(outcome.touched))
      return { applied: true, rejected: outcome.rejected, made: current.current }
    }
    // undone on the page it was made on, which comes up only now: a reply that was refused
    // leaves the page on screen as it is
    if (!commit(withPage(current.current, outcome.board), asked.id)) return false
    showNow.current(asked.id)
    setSelection(new Set(outcome.touched))
    // a move can take an object off screen, and the board then looks as if nothing happened
    const area = boardArea(true)
    if (area && outcome.changed.length) {
      const box = bounds(outcome.changed)
      // new objects come first where they and the changed ones are too far apart to show together
      if (outcome.generated.length)
        fitBeside(
          fitShows(box, area.width, area.height) ? outcome.changed : outcome.generated,
          true,
        )
      else {
        const next = reveal({ ...camera, x: camera.x - area.left }, box, area.width, area.height)
        setCamera({ ...next, x: next.x + area.left })
      }
    }
    return { applied: true, rejected: outcome.rejected, made: current.current }
  }

  // the board's part of the window, clear of the AI panel where it lies over the board (a narrow
  // window; in a wide one it is docked beside the board)
  function boardArea(panel = aiSidebarEnabled && aiOpen && !present) {
    const svg = surface.current
    if (!svg) return
    const over = panel && window.innerWidth <= 760
    const reserved = over ? Math.min(aiSide === 'left' ? 413 : 362, svg.clientWidth / 2) : 0
    return {
      left: aiSide === 'left' ? reserved : 0,
      width: svg.clientWidth - reserved,
      height: svg.clientHeight,
    }
  }

  function fitBeside(items: Shape[], panel?: boolean) {
    const area = boardArea(panel)
    if (!area) return
    const next = fitTo(drawnBounds(items), area.width, area.height)
    setCamera({ ...next, x: next.x + area.left })
  }

  function aiView() {
    const area = boardArea(true)
    return area && viewBox({ ...camera, x: camera.x - area.left }, area.width, area.height)
  }

  function commitShapes(next: Shape[]) {
    if (next.length > MAX_PAGE_OBJECTS) {
      setError(t('errTooManyObjects'))
      return
    }
    commitPage({ ...live(), shapes: followConnectors(next) })
  }

  function arrange(change: (shapes: Shape[], ids: ReadonlySet<string>) => Shape[]) {
    if (!selection.size) return
    const next = change(live().shapes, selection)
    if (next !== live().shapes) commitShapes(next)
  }

  function pasteLook() {
    // a drag under way ends on the board it started from, and would undo the paste
    if (look && !gesture.current) arrange((items, ids) => withLook(items, ids, look))
  }

  function turn(degrees: number) {
    arrange((items, ids) =>
      followConnectors(
        rotateShapes(items, ids, degrees, pivot(items.filter((item) => ids.has(item.id)))),
      ),
    )
  }

  function tidy(direction?: Direction) {
    const next = relayout(live().shapes, selection, direction)
    if (next !== live().shapes) commitShapes(next)
  }

  function setRoute(route: NonNullable<ArrowShape['route']>) {
    arrange((shapes, ids) => {
      const byId = new Map(shapes.map((shape) => [shape.id, shape]))
      const turned = new Set<string>()
      const next = shapes.map((shape) => {
        if (!ids.has(shape.id) || shape.type !== 'arrow' || (shape.route ?? 'straight') === route)
          return shape
        turned.add(shape.id)
        const points = routePoints(shape, byId)
        const ends = [points[0], points[points.length - 1]]
        // the shift belongs to the old path; `avoid` waits in a straight line for the next
        // route that bends
        const { shift: _, ...rest } = shape
        const next = { ...rest, route }
        return arrowThrough(
          next,
          route === 'straight' ? ends : routePoints(arrowThrough(next, ends), byId),
        )
      })
      // and so does the place of the label
      return placeLabels(followConnectors(next), turned)
    })
  }

  function changeLanes(add: boolean) {
    if (!pool) return
    const shapes = live().shapes
    const lanes = poolLanes(shapes, pool)
    const active = lanes.find((lane) => lane.id === activeLane.current) ?? lanes[lanes.length - 1]
    const id = crypto.randomUUID()
    const next = add
      ? addLane(shapes, pool, active.id, id, t('objLane'))
      : removeLane(shapes, active.id)
    if (next === shapes) return
    commitShapes(next)
    // the next Add lane goes after the one just added, the next Remove lane takes it
    activeLane.current = add ? id : undefined
    const left = new Set(next.map((shape) => shape.id))
    setSelection(new Set([...selection, ...(add ? [id] : [])].filter((item) => left.has(item))))
  }

  function toggleLock() {
    const lock = selected.some((shape) => !shape.locked)
    arrange((shapes, ids) => setLocked(shapes, ids, lock))
  }

  // the Undo click that blurred a new empty text box already had its effect
  const droppedByBlur = useRef(false)
  useEffect(() => {
    const clear = () => (droppedByBlur.current = false)
    window.addEventListener('pointerdown', clear, true)
    window.addEventListener('keydown', clear, true)
    return () => {
      window.removeEventListener('pointerdown', clear, true)
      window.removeEventListener('keydown', clear, true)
    }
  }, [])

  function undoRedo(forward: boolean) {
    if (!forward && droppedByBlur.current) {
      droppedByBlur.current = false
      return
    }
    const source = forward ? redo.current : undo.current
    const target = forward ? undo.current : redo.current
    const next = source.pop()
    if (!next) return
    const has = (board: Board, id: string) => board.pages.some((item) => item.id === id)
    // a page this step adds or takes away is not one to come back to
    const back =
      has(next.board, shown.current) && has(current.current, next.page) ? next.page : shown.current
    target.push({ board: current.current, page: back })
    if (forward) undone.current.delete(next.board)
    else undone.current.add(current.current)
    setSelection(new Set())
    update(next.board)
    // the page the change was made on
    showPage(next.page)
  }

  // a new empty topic under the selected topic of a mind map, or beside it, ready to be typed
  function addTopic(sibling: boolean): boolean {
    const [on] = selected
    return typed(on && withTopic(live().shapes, on.id, sibling, () => crypto.randomUUID()))
  }

  // a new empty topic between the selected topic and the one it hangs from
  function addParent(): boolean {
    const [on] = selected
    return typed(on && withParent(live().shapes, on.id, () => crypto.randomUUID()))
  }

  // a frame around the selected topics and all under them; with a name it is their summary,
  // a brace beside them, and is named at once
  function addBoundary(title?: string) {
    const made = withBoundary(
      live().shapes,
      selected.map((shape) => shape.id),
      () => crypto.randomUUID(),
      title,
      title !== undefined,
    )
    const frame = made?.shapes.find((shape) => shape.id === made.frame)
    if (!made || !frame || made.shapes.length > MAX_PAGE_OBJECTS) return
    commitShapes(made.shapes)
    // a boundary leaves its topics selected to go on with; a summary is named first
    if (title === undefined) return
    setSelection(new Set([frame.id]))
    startEdit(frame, undefined, { all: true })
  }

  function outlineTo(id: string | undefined, shapes?: Shape[]) {
    if (shapes) commitShapes(shapes)
    if (!id) return
    setSelection(new Set([id]))
    setOutlineFocus({ id })
    const topic = (shapes ?? live().shapes).find((shape) => shape.id === id)
    if (topic) showTopic(topic)
  }

  function setStructure(structure: MindStructure) {
    const [on] = selected
    const next = on && withStructure(live().shapes, on.id, structure)
    if (next && next.length <= MAX_PAGE_OBJECTS) commitShapes(next)
  }

  function setTheme(theme: MapTheme | ThemeColours) {
    const [on] = selected
    const next = on && withTheme(live().shapes, on.id, theme)
    if (next) commitShapes(next)
  }

  function setMark(name: string) {
    const next = withMark(
      live().shapes,
      selected.map((shape) => shape.id),
      name,
    )
    if (next) commitShapes(next)
  }

  // the topic the next picture picked goes into, instead of onto the board
  const pictureFor = useRef<string | undefined>(undefined)
  async function setTopicPicture(id: string, file?: File) {
    const on = shown.current
    try {
      let picture: TopicPicture | undefined
      if (file) {
        if (!/^image\/(png|jpeg|gif|webp)$/.test(file.type) || file.size > 8 * 1024 * 1024) {
          throw new Error(t('errImageType'))
        }
        const src = await readDataUrl(file)
        const image = await imageFromUrl(src)
        const size = topicPictureSize(image.naturalWidth, image.naturalHeight)
        // one far larger than it is shown is kept at twice that, which is as sharp as it gets
        const large = src.length > MAX_TOPIC_PICTURE / 4 || image.naturalWidth > size.width * 2
        if (large) {
          const canvas = document.createElement('canvas')
          canvas.width = Math.min(image.naturalWidth, size.width * 2)
          canvas.height = Math.min(image.naturalHeight, size.height * 2)
          canvas.getContext('2d')!.drawImage(image, 0, 0, canvas.width, canvas.height)
          picture = { src: canvas.toDataURL('image/png'), ...size }
        } else picture = { src, ...size }
      }
      if (!backOn(on)) return
      const next = withPicture(live().shapes, id, picture)
      if (next) commitShapes(next)
    } catch (reason) {
      setError(String(reason))
    }
  }

  function setLabels(labels: string[]) {
    const next = withLabels(
      live().shapes,
      selected.map((shape) => shape.id),
      labels,
    )
    if (next) commitShapes(next)
  }

  function makeMindMap() {
    const made = asMindMap(live().shapes, selection)
    if (made) commitShapes(made)
  }

  // the board with a topic just added to a mind map, shown and ready to be typed
  function typed(added: { shapes: Shape[]; topic: string } | undefined | ''): boolean {
    const topic = added && added.shapes.find((shape) => shape.id === added.topic)
    if (!added || !topic || added.shapes.length > MAX_PAGE_OBJECTS) return false
    commitShapes(added.shapes)
    setSelection(new Set([topic.id]))
    startEdit(topic)
    showTopic(topic)
    return true
  }

  // the board moves just far enough to show the topic that was added or gone to
  function showTopic(topic: Shape) {
    const svg = surface.current
    if (svg) {
      // what the assistant's panel lies over is not in view, however much of the board that is
      const box = svg.getBoundingClientRect()
      const panel = document.querySelector('.whiteboard-ai')?.getBoundingClientRect()
      const clear = clearSpan(box.left, box.right, aiSide, panel?.left, panel?.right)
      // nor is what the outline lies over, at the far side of the board
      const outline = document.querySelector('.popup-outline')?.getBoundingClientRect()
      const size = outline ? Math.min(clear.size, outline.left - box.left - clear.from) : clear.size
      const left = topic.x * camera.zoom + camera.x
      const top = topic.y * camera.zoom + camera.y
      const x = panToShow(left, left + topic.width * camera.zoom, clear.from, size, 48)
      const y = panToShow(top, top + topic.height * camera.zoom, 0, box.height, 48)
      if (x || y) setCamera({ ...camera, x: camera.x + x, y: camera.y + y })
    }
  }

  // where the topic being dragged over its mind map is
  function draggedTopic(state: Gesture): { id: string; at: Point } | undefined {
    const topic = state.topic && state.next?.find((item) => item.id === state.topic)
    return topic
      ? { id: topic.id, at: { x: topic.x + topic.width / 2, y: topic.y + topic.height / 2 } }
      : undefined
  }

  // the topic a relationship is being drawn from: the next object picked is where it goes
  const [tying, setTying] = useState<{ from: string; board: Board }>()
  useEffect(() => {
    if (!tying) return
    const [to] = selection
    if (board === tying.board && selection.size === 1 && to === tying.from) return
    setTying(undefined)
    // anything else done to the board in between calls it off
    const made =
      board === tying.board && selection.size === 1
        ? withRelationship(live().shapes, tying.from, to, () => crypto.randomUUID())
        : undefined
    if (!made || made.shapes.length > MAX_PAGE_OBJECTS) return
    commitShapes(made.shapes)
    setSelection(new Set([made.line]))
    // the selection decides, whatever else has changed since
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [selection, tying, board])

  function toggleFold(id: string) {
    const topic = live().shapes.find((shape) => shape.id === id)
    const next = topic && withFold(live().shapes, id, !topic.folded)
    if (!next) return
    commitShapes(next)
    setSelection(new Set([id]))
  }

  function moveLevel(up: boolean): boolean {
    const [on] = selected
    const moved = on && withLevel(live().shapes, on.id, up)
    if (moved) commitShapes(moved)
    return Boolean(moved)
  }

  function startEdit(
    shape: Shape,
    created?: Edit['created'],
    how: Pick<Edit, 'drawn' | 'all'> = {},
  ) {
    if (textOf(shape) !== undefined && !shape.locked)
      setEditing({ target: shape.id, before: current.current, created, ...how })
  }

  function stopEdit(cancel = false) {
    if (!editing || endedEdit.current === editing) return
    endedEdit.current = editing
    setEditing(undefined)
    const kept = cancel ? editing.before : current.current
    const on = pageOf(kept, shown.current)
    const emptied = withoutEmptyText(on, editing.target)
    if (emptied) {
      if (editing.created) {
        undo.current = editing.created.undo
        redo.current = editing.created.redo
        droppedByBlur.current = !cancel
        update(editing.created.board)
      } else {
        history(editing.before)
        update(
          withPage(kept, {
            ...emptied,
            shapes: followConnectors(removeShapes(on.shapes, new Set([editing.target]))),
          }),
        )
      }
      setSelection(new Set())
    } else if (cancel) update(editing.before)
    else if (editing.before !== current.current) {
      history(editing.before)
      // a class or table whose rows were typed past its box takes them in
      const typed = on.shapes.find((item) => item.id === editing.target)
      const fitted = typed && fitSections(typed)
      if (fitted && fitted !== typed)
        update(
          withPage(kept, {
            ...on,
            shapes: followConnectors(on.shapes.map((item) => (item === typed ? fitted : item))),
          }),
        )
    }
    refreshStatus((v) => v + 1)
  }

  const save = useCallback(
    (copy = false) => {
      if (activeSave.current) return activeSave.current
      activeSave.current = api
        .save(copy)
        .then(() => undefined)
        .catch((reason: unknown) => setError(String(reason)))
        .finally(() => {
          activeSave.current = undefined
        })
      return activeSave.current
    },
    [api],
  )

  useEffect(() => {
    const unregisterSave = api.onSaveRequested((copy) => void save(copy))
    const unregisterSaved = api.onSaved((revision) => {
      setSavedRevision(revision)
      setHasSaved(true)
      setAutoSaveFailed(false)
    })
    const unregisterPath = api.onPath(setFilePath)
    return () => {
      unregisterSave()
      unregisterSaved()
      unregisterPath()
    }
  }, [api, save])

  // auto save: every 30s and when the window loses focus, once the board has a file
  const unsaved = useRef(dirty)
  unsaved.current = dirty
  useEffect(() => {
    if (!autoSave || !hasSaved) {
      setAutoSaveFailed(false)
      return
    }
    const tick = () => {
      // a save dialog takes the focus too: nothing is queued behind a save the user started
      if (!unsaved.current || activeSave.current) return
      // an attempt that was skipped says nothing: only a save that lands clears a failure
      void api.autoSave().then(
        (written) => written || setAutoSaveFailed(true),
        () => setAutoSaveFailed(true),
      )
    }
    const timer = window.setInterval(tick, AUTO_SAVE_MS)
    window.addEventListener('blur', tick)
    return () => {
      window.clearInterval(timer)
      window.removeEventListener('blur', tick)
    }
  }, [api, autoSave, hasSaved])

  const externalOps = useRef((_request: ExternalOpsRequest) => {})
  externalOps.current = (request) => {
    if (isExpired(request, Date.now())) return
    const { id, ops, atomic } = request
    stopEdit()
    const before = current.current
    const start = request.page ?? shown.current
    // the page it names was deleted since the request was made
    if (!before.pages.some((item) => item.id === start)) {
      const rejected = ops.map((_, index) => ({ index, reason: 'missing' as const }))
      api.opsApplied(id, { applied: [], rejected: rejected.slice(0, 400) })
      return
    }
    const {
      board: next,
      page: on,
      touched,
      ...result
    } = runExternalOps(before, start, ops, atomic, () => crypto.randomUUID())
    // undo comes back to the page the list ended on, or the one it began on when that page is new
    if (next) commit(next, before.pages.some((item) => item.id === on) ? on : start)
    // a list that lands nothing leaves the page on screen where it is
    if (result.applied.length) showNow.current(on)
    if (next) setSelection(new Set(touched))
    api.opsApplied(id, result)
  }
  useEffect(() => api.onApplyOps((request) => externalOps.current(request)), [api])

  useEffect(() => {
    if (!timerEnd) return
    const tick = () => {
      const left = Math.max(0, Math.ceil((timerEnd - Date.now()) / 1000))
      setRemaining(left)
      if (left) return
      setTimerEnd(undefined)
      setTimerDone(true)
    }
    tick()
    const interval = window.setInterval(tick, 250)
    return () => window.clearInterval(interval)
  }, [timerEnd])

  function zoom(factor: number) {
    const point = center()
    setCamera((last) => zoomAt(last, point, last.zoom * factor))
  }

  function fit(items = live().shapes) {
    const svg = surface.current
    if (!svg) return
    setCamera(
      items.length ? fitTo(drawnBounds(items), svg.clientWidth, svg.clientHeight) : resetCamera,
    )
  }

  useEffect(() => {
    if (initial.board.pages[0].shapes.length) fit(initial.board.pages[0].shapes)
    const svg = surface.current
    if (!svg) return
    const wheel = (event: WheelEvent) => {
      event.preventDefault()
      const point = screenPoint(event.clientX, event.clientY)
      setCamera((last) => wheeled(last, event, point, IS_MAC_PLATFORM))
    }
    const release = () => setSpace(false)
    svg.addEventListener('wheel', wheel, { passive: false })
    window.addEventListener('blur', release)
    return () => {
      svg.removeEventListener('wheel', wheel)
      window.removeEventListener('blur', release)
    }
  }, [initial.board])

  function chooseTool(next: Tool) {
    setPanel(undefined)
    setTool(next)
  }

  // the board's line jumps, set as one change that undo takes back
  function setLineJumps(next: LineJumps | undefined) {
    const { lineJumps: _was, ...rest } = live()
    if (!next) return commitPage(rest)
    const { hidden, ...style } = next
    commitPage({ ...rest, lineJumps: hidden ? { ...style, hidden } : style })
  }

  // Show line jumps: hides and shows the board's hops, keeping the style picked; a board with
  // none set starts hopping in arcs
  function toggleJumps() {
    const now = live().lineJumps
    if (!now) setLineJumps({ style: 'arc' })
    else setLineJumps({ ...now, hidden: !now.hidden })
  }

  function togglePanel(next: Panel) {
    setQuery('')
    if (next === 'find') setScope('all')
    else if (next === 'comments') setScope('comments')
    setPanel((last) => (last === next ? undefined : next))
  }

  function removeSelection(cut = false) {
    if (!selection.size) return
    const gone = new Set(selected.filter((shape) => !shape.locked).map((shape) => shape.id))
    const maps = withoutBranches(live().shapes, gone, cut)
    const kept = removeWithPools(maps?.shapes ?? live().shapes, maps?.rest ?? gone)
    if (kept !== live().shapes) commitShapes(kept)
    const left = kept.filter((shape) => selection.has(shape.id)).map((s) => s.id)
    setSelection(new Set(left.length || !maps?.next ? left : [maps.next]))
  }

  function copySelection(cut = false) {
    if (!selected.length) return
    clipboard.current = copyScope()
    copied.current = selection
    setElsewhere(false)
    api.copyObjects(clipboard.current, [...selection])
    void navigator.clipboard.writeText(copiedText(clipboard.current)).catch(() => {})
    if (cut) removeSelection(true)
  }

  function endGesture() {
    setPreview(null)
    setMarquee(undefined)
    setConnectHover(undefined)
    setGuides(NO_GUIDES)
  }

  function closeMenu() {
    setMenu(undefined)
    // focus left on the closed menu would keep the board's keys from working
    surface.current?.focus()
  }

  function openMenu(event: ReactMouseEvent<SVGSVGElement>) {
    event.preventDefault()
    const at = screenPoint(event.clientX, event.clientY)
    const held = gesture.current
    if (present || (held && !pressHeld(held.screen, at))) return
    // a touch or pen long-press: the press began a gesture that the menu now replaces
    if (held) {
      gesture.current = undefined
      if (surface.current?.hasPointerCapture(held.pointer))
        surface.current.releasePointerCapture(held.pointer)
      endGesture()
    }
    const target = event.target as Element
    // a link mark stands for the object it belongs to
    const hit =
      target.closest('[data-shape]')?.getAttribute('data-shape') ??
      target.closest('[data-link]')?.getAttribute('data-link') ??
      target.closest('[data-fold]')?.getAttribute('data-fold') ??
      undefined
    const onHandle = [
      'data-resize',
      'data-rotate',
      'data-endpoint',
      'data-bend',
      'data-segment',
    ].some((name) => target.hasAttribute(name))
    setSelection(new Set(menuSelection(live().shapes, selection, hit, onHandle)))
    setPanel(undefined)
    setMenu({ at, world: worldPoint(at, camera), ...(hit && !onHandle ? { hit } : {}) })
  }

  useEffect(() => {
    if (!menu) return
    const outside = (event: Event) =>
      !(event.target instanceof Element && event.target.closest('.context-menu'))
    // a press takes focus where it lands; the other ways out hand it back to the board
    const press = (event: Event) => {
      if (outside(event)) setMenu(undefined)
    }
    const scroll = (event: Event) => {
      if (outside(event)) closeMenu()
    }
    window.addEventListener('pointerdown', press, true)
    window.addEventListener('wheel', scroll, true)
    window.addEventListener('blur', closeMenu)
    window.addEventListener('resize', closeMenu)
    return () => {
      window.removeEventListener('pointerdown', press, true)
      window.removeEventListener('wheel', scroll, true)
      window.removeEventListener('blur', closeMenu)
      window.removeEventListener('resize', closeMenu)
    }
  }, [menu])

  // the selection as it is copied: a pool takes what sits in its lanes along
  function copyScope(): Shape[] {
    const shapes = live().shapes
    // a topic of a mind map is copied with all under it, as it is deleted
    return copyOf(shapes, withPoolLinks(shapes, selection))
  }

  function duplicate(
    items: Shape[],
    picked: ReadonlySet<string> = selection,
    at?: Point,
    arriving = false,
  ) {
    if (!items.length) return
    const shapes = live().shapes
    const offset = at && (arriving ? arrivalOffset(shapes, items, at) : pasteOffset(items, at))
    const copies = copyShapes(items, offset ?? copyOffset(shapes, items), () => crypto.randomUUID())
    commitShapes([...live().shapes, ...copies])
    const chosen = copies.filter((_, index) => picked.has(items[index].id))
    setSelection(new Set((chosen.length ? chosen : copies).map((shape) => shape.id)))
    // a pool from another board lands where it lay there, which may be out of sight
    if (arriving && !offset) fit(copies)
  }

  function pasteText(text: string, plain = false) {
    if (!plain && pastedDiagram(text)) {
      void insertDiagram(text)
      return
    }
    // cells copied from a spreadsheet whose rows point at each other: asked what diagram they
    // make; any other cells are pasted as their words
    const table = plain ? undefined : pastedTable(text)
    if (table && detectMapping(table.rows).to !== undefined) {
      setTableQueue((queue) => [...queue, { id: crypto.randomUUID(), table, pasted: text }])
      return
    }
    const at = worldPoint(center(), camera)
    const shape = {
      ...newShape('text', crypto.randomUUID(), at, at, []),
      text: text.slice(0, 20000),
    } as Shape
    commitShapes([...live().shapes, shape])
    setSelection(new Set([shape.id]))
  }

  // `text` is what the system clipboard holds: words copied since the objects were take their place
  function pasteCopied(at?: Point, text?: string) {
    if (!elsewhere) {
      if (pastesObjects(text, clipboard.current)) duplicate(clipboard.current, copied.current, at)
      else if (text) pasteText(text)
      return
    }
    const on = shown.current
    void api
      .copiedObjects()
      .then((held) => {
        if (!backOn(on)) return
        if (!held || !pastesObjects(text, held.shapes)) {
          if (text) pasteText(text)
          return
        }
        const picked = new Set(held.picked)
        // back on the board they came from, they land beside the originals
        if (held.own) duplicate(held.shapes, picked, at)
        else duplicate(held.shapes, picked, at ?? worldPoint(center(), camera), true)
      })
      .catch((reason: unknown) => setError(String(reason)))
  }

  useEffect(() => api.onCopied(() => setElsewhere(true)), [api])
  // said in the language of the render it comes on: `t` is another function on every one
  const sayRefused = useRef(() => {})
  sayRefused.current = () => {
    refusedSaid.current = t('errNotSaved')
    setError(refusedSaid.current)
  }
  useEffect(() => api.onRefused(() => sayRefused.current()), [api])

  async function insertImage(file: File, location = worldPoint(center(), camera)) {
    const on = shown.current
    try {
      if (!/^image\/(png|jpeg|gif|webp)$/.test(file.type) || file.size > 8 * 1024 * 1024) {
        throw new Error(t('errImageType'))
      }
      const src = await readDataUrl(file)
      const image = await imageFromUrl(src)
      const scale = Math.min(1, 400 / Math.max(image.naturalWidth, image.naturalHeight))
      const shape: Shape = {
        id: crypto.randomUUID(),
        type: 'image',
        color: '#ffffff',
        ...location,
        src,
        width: image.naturalWidth * scale,
        height: image.naturalHeight * scale,
      }
      if (!backOn(on)) return
      commitShapes([...live().shapes, shape])
      setSelection(new Set([shape.id]))
      chooseTool('select')
    } catch (reason) {
      setError(String(reason))
    }
  }

  // a diagram or mind map from another app, added at `location` as objects to edit
  async function insertDiagram(source: string | DiagramFile, location?: Point) {
    const on = shown.current
    const file = typeof source === 'string' ? undefined : source
    try {
      const read =
        (file ? file.bytes.length : (source as string).length) > MAX_DIAGRAM_BYTES
          ? undefined
          : await importDiagramPages(
              source,
              location ?? worldPoint(center(), camera),
              () => crypto.randomUUID(),
              readPicture,
            )
      if (!read)
        throw new Error(
          t(file && MIND_MAP_FILE_RE.test(file.name) ? 'errMindMapFile' : 'errDiagramFile'),
        )
      if (!backOn(on)) return
      const next = withDiagramPages(current.current, live(), read.pages, () => crypto.randomUUID())
      const full = () =>
        setError(
          t(current.current.pages.length >= MAX_PAGES ? 'errTooManyPages' : 'errTooManyObjects'),
        )
      if (!next) return full()
      if (!commit(next.board)) return
      if (next.left || read.more) full()
      else if (read.left) setImportNotes([{ kind: 'mindMap', count: read.left }])
      // as the board is now: the view may have moved while the file was read
      showNow.current(next.page)
      setSelection(new Set(next.shapes.map((shape) => shape.id)))
      chooseTool('select')
      fitBeside(next.shapes)
    } catch (reason) {
      setError(reason instanceof Error ? reason.message : String(reason))
    } finally {
      // started from a menu, which is gone: the keys are the board's again
      keysOffBoard.current = null
    }
  }

  function insertTable(file: File) {
    if (file.size > MAX_TABLE_BYTES) {
      setError(t('errTableFile'))
      return
    }
    return file.text().then(
      (source) => {
        const table = tableOf(source)
        // behind a table that is still being asked about, as dropped together with it
        if (table) setTableQueue((queue) => [...queue, { id: crypto.randomUUID(), table }])
        else setError(t('errTableFile'))
      },
      (reason: unknown) => setError(String(reason)),
    )
  }

  // the diagram a table makes, added in the middle of the view
  function insertTableShapes(make: (origin: Point, id: () => string) => Shape[]) {
    const shapes = make(worldPoint(center(), camera), () => crypto.randomUUID())
    tableDone()
    const before = current.current
    commitShapes([...live().shapes, ...shapes])
    if (current.current === before) return
    setSelection(new Set(shapes.map((shape) => shape.id)))
    chooseTool('select')
    fitBeside(shapes)
  }

  function insertFile(file: File, location?: Point) {
    if (TABLE_FILE_RE.test(file.name)) return insertTable(file)
    if (!DIAGRAM_FILE_RE.test(file.name)) return insertImage(file, location)
    if (file.size > MAX_DIAGRAM_BYTES) {
      setError(t(MIND_MAP_FILE_RE.test(file.name) ? 'errMindMapFile' : 'errDiagramFile'))
      return
    }
    return file.arrayBuffer().then(
      (buffer) => insertDiagram({ name: file.name, bytes: new Uint8Array(buffer) }, location),
      (reason: unknown) => setError(String(reason)),
    )
  }

  useEffect(() => {
    // focus in a field, the AI panel or a popup keeps its keys; so does a click
    // on their text, which leaves focus on the body
    const offBoard = (target: EventTarget | null) => {
      const element = target instanceof Element ? target : null
      if (element?.closest(`${TEXT_FIELD},${OFF_BOARD}`)) return true
      return !!keysOffBoard.current?.isConnected && !surface.current?.contains(element)
    }
    const track = (event: Event) => {
      keysOffBoard.current =
        event.target instanceof Element ? event.target.closest(OFF_BOARD) : null
    }
    const paste = (event: ClipboardEvent) => {
      if (offBoard(event.target)) return
      const file = Array.from(event.clipboardData?.files ?? []).find((item) =>
        item.type.startsWith('image/'),
      )
      if (file) {
        event.preventDefault()
        void insertImage(file)
        return
      }
      const text = event.clipboardData?.getData('text/plain')
      if (!text && !elsewhere && !clipboard.current.length) return
      event.preventDefault()
      pasteCopied(undefined, text)
    }
    const keyDown = (event: KeyboardEvent) => {
      const key = event.key.toLowerCase()
      // AltGr reads as Ctrl+Alt on Windows and Linux, where it types a character
      const primary = (event.ctrlKey || event.metaKey) && !event.getModifierState('AltGraph')
      if (primary && key === 's') {
        event.preventDefault()
        void save(event.shiftKey)
        return
      }
      if (event.key === 'Escape') {
        if (event.defaultPrevented) return
        if (menu) {
          closeMenu()
          return
        }
        setPanel(undefined)
        endPresent()
        if (event.target instanceof Element && event.target.closest('.whiteboard-ai')) {
          setAiOpen(false)
        }
        return
      }
      // Space and Enter press the button in focus: they are that button's, not the board's
      // Shift+Space while presenting is the page back, wherever the focus is
      const presses =
        event.target instanceof HTMLElement &&
        event.target.closest('button') &&
        (key === ' ' || key === 'enter') &&
        !(present && key === ' ' && event.shiftKey)
      // a chord is the system's or another command's, not a page turn
      const plain = !event.ctrlKey && !event.metaKey && !event.altKey
      if (present && plain && !presses && !offBoard(event.target)) {
        const forward = ['arrowright', 'arrowdown', 'pagedown', ' ', 'enter'].includes(key)
        const back = ['arrowleft', 'arrowup', 'pageup', 'backspace'].includes(key)
        // Shift+Space goes back, as it does in a slide show
        const by = back || (forward && key === ' ' && event.shiftKey) ? -1 : forward ? 1 : 0
        if (by) {
          event.preventDefault()
          presentPage(by)
        }
      }
      if (offBoard(event.target) || present || presses) return
      if (key === ' ') {
        event.preventDefault()
        setSpace(true)
        return
      }
      // by position: with Alt held the Mac names another letter
      if (primary && event.altKey && (event.code === 'KeyC' || event.code === 'KeyV')) {
        event.preventDefault()
        if (event.code === 'KeyV') pasteLook()
        else if (selected.length) setLook(lookOf(selected[0]))
        return
      }
      if (primary) {
        if (key === 'z' || key === 'y') undoRedo(event.shiftKey || key === 'y')
        else if (key === 'f') togglePanel('find')
        else if (key === 'a') setSelection(new Set(live().shapes.map((item) => item.id)))
        else if (key === 'd') duplicate(copyScope())
        else if (key === 'g')
          arrange((items, ids) =>
            event.shiftKey ? ungroup(items, ids) : group(items, ids, crypto.randomUUID()),
          )
        else if (event.code === 'BracketRight' || event.code === 'BracketLeft') {
          const up = event.code === 'BracketRight'
          const layer: Layer = event.shiftKey
            ? up
              ? 'front'
              : 'back'
            : up
              ? 'forward'
              : 'backward'
          arrange((items, ids) => reorder(items, ids, layer))
        } else if (key === 'l' && event.shiftKey) toggleLock()
        else if (key === '/' && selected.length === 1) toggleFold(selected[0].id)
        else if (key === 'c' && event.shiftKey) void copyPicture()
        else if (key === 'c' || key === 'x') {
          if (!selected.length) return
          copySelection(key === 'x')
        } else return
        event.preventDefault()
        return
      }
      // a letter typed on a topic of a mind map goes into it, in place of its words: the editor
      // is there before the key is done, so the key, or what an input method makes of it, lands in it
      const typed =
        event.key.length === 1 ? key !== ' ' : event.key === 'Process' || event.key === 'Dead'
      if (
        typed &&
        (event.getModifierState('AltGraph') || !(event.altKey || event.ctrlKey || event.metaKey)) &&
        !present &&
        selected.length === 1 &&
        !selected[0].locked &&
        textOf(selected[0]) !== undefined &&
        isTopic(live().shapes, selected[0].id)
      ) {
        flushSync(() => startEdit(selected[0], undefined, { all: true }))
        return
      }
      if (event.altKey) {
        // Alt with a side arrow turns the selection, as in PowerPoint
        if ((key !== 'arrowleft' && key !== 'arrowright') || event.getModifierState('AltGraph'))
          return
        event.preventDefault()
        // a drag under way ends on the board it started from, and would undo the turn
        if (gesture.current) return
        turn(turnStep(key === 'arrowright', event.shiftKey))
        return
      }
      if (key === 'delete' || key === 'backspace') {
        event.preventDefault()
        removeSelection()
        return
      }
      // on a topic of a mind map: Tab adds a subtopic, Enter a topic beside it, and under the
      // central topic, which has none beside it, a main topic
      const plainKey = !event.altKey && !event.ctrlKey && !event.metaKey
      const grows = key === 'enter' || (key === 'tab' && !event.shiftKey)
      // a key held down is one press: it does not go on into the topic it just started
      if (
        grows &&
        plainKey &&
        event.repeat &&
        selected.length === 1 &&
        mindMapOf(live().shapes, selected[0].id)
      ) {
        event.preventDefault()
        return
      }
      if (
        grows &&
        plainKey &&
        selected.length === 1 &&
        addTopic(
          key === 'enter' && mindMapOf(live().shapes, selected[0].id)?.root !== selected[0].id,
        )
      ) {
        event.preventDefault()
        return
      }
      // Shift+Tab takes the topic one level up
      if (key === 'tab' && event.shiftKey && plainKey && selected.length === 1 && moveLevel(true)) {
        event.preventDefault()
        return
      }
      if ((key === 'enter' || key === 'f2') && selected.length === 1) {
        startEdit(selected[0])
        return
      }
      // an arrow goes from a topic of a mind map to the one that way; Shift still nudges
      if (key.startsWith('arrow') && selected.length === 1 && !event.shiftKey) {
        const way = key.slice(5) as 'left' | 'right' | 'up' | 'down'
        if (mindMapOf(live().shapes, selected[0].id)) {
          event.preventDefault()
          const to = neighbour(live().shapes, selected[0].id, way)
          const topic = to && live().shapes.find((item) => item.id === to)
          if (topic) {
            setSelection(new Set([topic.id]))
            showTopic(topic)
          }
          return
        }
      }
      if (key.startsWith('arrow') && selected.length) {
        event.preventDefault()
        const amount = event.shiftKey ? 10 : 1
        const x = key === 'arrowleft' ? -amount : key === 'arrowright' ? amount : 0
        const y = key === 'arrowup' ? -amount : key === 'arrowdown' ? amount : 0
        const moving = withPools(live().shapes, selection)
        commitShapes(
          live().shapes.map((item) =>
            moving.has(item.id) && !item.locked ? { ...item, x: item.x + x, y: item.y + y } : item,
          ),
        )
        return
      }
      if (key === 'm') {
        togglePanel('map')
        return
      }
      if (key === '+' || key === '=') {
        zoom(1.2)
        return
      }
      if (key === '-') {
        zoom(1 / 1.2)
        return
      }
      if (key === '0') {
        fit()
        return
      }
      const shortcut = tools.find((entry) => entry[1].toLowerCase() === key)
      if (shortcut) chooseTool(shortcut[0])
    }
    const keyUp = (event: KeyboardEvent) => {
      if (event.key === ' ') setSpace(false)
    }
    window.addEventListener('pointerdown', track, true)
    window.addEventListener('focusin', track)
    window.addEventListener('paste', paste)
    window.addEventListener('keydown', keyDown)
    window.addEventListener('keyup', keyUp)
    return () => {
      window.removeEventListener('pointerdown', track, true)
      window.removeEventListener('focusin', track)
      window.removeEventListener('paste', paste)
      window.removeEventListener('keydown', keyDown)
      window.removeEventListener('keyup', keyUp)
    }
  })

  function pointerStart(event: ReactPointerEvent<SVGSVGElement>) {
    if (event.pointerType === 'touch') {
      // the first finger down: any still listed left the board unseen
      if (event.isPrimary) touches.current.clear()
      touches.current.set(event.pointerId, screenPoint(event.clientX, event.clientY))
      if (touches.current.size > 1) {
        // a second finger turns what the first began into a pinch of the view
        if (touches.current.size === 2) {
          // the first finger was not picking anything: the selection is as it found it
          if (gesture.current) setSelection(gesture.current.picked)
          gesture.current = undefined
          endGesture()
          // what the finger landed on may go with the dropped gesture: the board holds it
          event.currentTarget.setPointerCapture(event.pointerId)
          pinch.current = { camera, from: [...touches.current.values()] as [Point, Point] }
        }
        return
      }
      pinch.current = undefined
    }
    // Ctrl+click on a Mac is a right-click: it opens the menu and starts nothing
    if (event.button > 1 || gesture.current || (IS_MAC_PLATFORM && event.ctrlKey && !event.button))
      return
    const screen = screenPoint(event.clientX, event.clientY)
    const point = worldPoint(screen, camera)
    const target = event.target as Element
    // a link mark is clicked, and starts nothing on the board
    if (target.closest('[data-link], [data-fold]')) return
    const hit = live().shapes.find(
      (item) => item.id === target.closest('[data-shape]')?.getAttribute('data-shape'),
    )
    const pan = tool === 'hand' || space || event.button === 1 || present
    const end = target.getAttribute('data-endpoint') as 'start' | 'end' | null
    const bend = target.getAttribute('data-bend')
    const kind = pan
      ? 'pan'
      : tool === 'eraser'
        ? 'erase'
        : tool !== 'select'
          ? 'draw'
          : end
            ? 'endpoint'
            : bend
              ? 'bend'
              : target.hasAttribute('data-segment')
                ? 'segment'
                : target.hasAttribute('data-resize')
                  ? 'resize'
                  : target.hasAttribute('data-rotate')
                    ? 'rotate'
                    : hit
                      ? 'move'
                      : 'marquee'
    const additive = event.shiftKey || event.metaKey || event.ctrlKey
    const items = new Set(
      additive ||
        kind === 'resize' ||
        kind === 'rotate' ||
        kind === 'endpoint' ||
        kind === 'bend' ||
        kind === 'segment' ||
        (hit && selection.has(hit.id))
        ? selection
        : [],
    )
    if (kind === 'move' && hit) {
      const members = withGroups(live().shapes, [hit.id])
      if (additive && selected.some((item) => item.id === hit.id))
        members.forEach((id) => items.delete(id))
      else members.forEach((id) => items.add(id))
      setSelection(items)
    }
    if (kind === 'marquee') setSelection(items)
    if (hit?.type === 'lane') activeLane.current = hit.id
    event.currentTarget.focus()
    window.getSelection()?.removeAllRanges()
    event.currentTarget.setPointerCapture(event.pointerId)
    const branch =
      kind === 'move' && hit && items.size === 1 && items.has(hit.id) && !hit.group && !hit.locked
        ? branchWith(live().shapes, hit.id)
        : undefined
    gesture.current = {
      pointer: event.pointerId,
      start: point,
      screen,
      camera,
      before: live(),
      picked: selection,
      selected: items,
      ...(branch && hit ? { topic: hit.id } : {}),
      moving: branch ?? (kind === 'move' ? withPools(live().shapes, items) : items),
      kind,
      tool,
      id: crypto.randomUUID(),
      points: [point],
      hit,
      end: end ?? undefined,
      bend: bend ? { at: Number(bend), insert: target.hasAttribute('data-bend-new') } : undefined,
      lane: target.getAttribute('data-lane') ?? undefined,
    }
    if (kind === 'draw' && tool === 'arrow') {
      const reach = PORT_REACH / camera.zoom
      const from = connectTarget(live().shapes, point, undefined, reach)
      gesture.current.from = from?.id
      gesture.current.fromAt = from && sidePort(from, point, reach)
    }
    if (kind === 'erase' && hit && !hit.locked) {
      gesture.current.next = live().shapes.filter((item) => item.id !== hit.id)
      setPreview(gesture.current.next)
    }
  }

  function pointerMove(event: ReactPointerEvent<SVGSVGElement>) {
    if (event.pointerType === 'touch' && touches.current.has(event.pointerId)) {
      touches.current.set(event.pointerId, screenPoint(event.clientX, event.clientY))
      const held = pinch.current
      if (held && touches.current.size === 2) {
        setCamera(pinched(held.camera, held.from, [...touches.current.values()] as [Point, Point]))
        return
      }
    }
    const state = gesture.current
    if (!state && tool === 'arrow' && !present) {
      const at = worldPoint(screenPoint(event.clientX, event.clientY), camera)
      const over = connectTarget(live().shapes, at, undefined, PORT_REACH / camera.zoom)
      const port = over && sidePort(over, at, PORT_REACH / camera.zoom)
      if (over?.id !== connectHover?.id || port !== connectHover?.at)
        setConnectHover(over && { id: over.id, at: port })
    }
    if (!state || event.pointerId !== state.pointer) return
    const screen = screenPoint(event.clientX, event.clientY)
    const point = worldPoint(screen, state.camera)
    // Alt held frees this drag from all snapping: the grid here, the alignment guides below
    const snapToGrid = (value: number) =>
      snap && !event.altKey ? Math.round(value / 24) * 24 : value
    let dx = point.x - state.start.x
    let dy = point.y - state.start.y
    let lines = NO_GUIDES
    const reach = 6 / state.camera.zoom
    const portReach = PORT_REACH / state.camera.zoom
    const targets = (skip: ReadonlySet<string>) => {
      if (snap || event.altKey) return
      const svg = surface.current
      return (state.targets ??= snapTargets(state.before.shapes, skip, {
        x: -state.camera.x / state.camera.zoom,
        y: -state.camera.y / state.camera.zoom,
        width: (svg?.clientWidth ?? 0) / state.camera.zoom,
        height: (svg?.clientHeight ?? 0) / state.camera.zoom,
      }))
    }
    const moved = Math.hypot(dx, dy) * state.camera.zoom > 2
    if (state.kind === 'pan') {
      setCamera({
        ...state.camera,
        x: state.camera.x + screen.x - state.screen.x,
        y: state.camera.y + screen.y - state.screen.y,
      })
    } else if (state.kind === 'marquee') {
      if (moved) setMarquee(boxBetween(state.start, point))
    } else if (state.kind === 'erase') {
      const id = document
        .elementFromPoint(event.clientX, event.clientY)
        ?.closest('[data-shape]')
        ?.getAttribute('data-shape')
      const locked = state.before.shapes.find((item) => item.id === id)?.locked
      if (id && !locked)
        state.next = (state.next ?? state.before.shapes).filter((item) => item.id !== id)
    } else if (state.kind === 'endpoint') {
      const arrow = state.before.shapes.find(
        (item): item is ArrowShape => item.type === 'arrow' && state.selected.has(item.id),
      )
      if (!arrow || !moved || arrow.locked) return
      const target = connectTarget(state.before.shapes, point, arrow.id, portReach)
      const port = target && sidePort(target, point, portReach)
      setConnectHover(target && { id: target.id, at: port })
      const [start, end] = worldEnds(arrow, state.before.shapes)
      const dragged = target ? undefined : { x: snapToGrid(point.x), y: snapToGrid(point.y) }
      const next = withPort(
        state.end === 'start'
          ? attachedArrow(arrow.id, dragged ?? start, end, target?.id, arrow.to, arrow)
          : attachedArrow(arrow.id, start, dragged ?? end, arrow.from, target?.id, arrow),
        state.end ?? 'end',
        port,
      )
      state.next = followConnectors(
        state.before.shapes.map((item) => (item.id === arrow.id ? next : item)),
      )
    } else if (state.kind === 'bend') {
      const arrow = state.before.shapes.find(
        (item): item is ArrowShape => item.type === 'arrow' && state.selected.has(item.id),
      )
      if (!arrow || !state.bend || !moved || arrow.locked) return
      const bent = (at: Point) =>
        withBend(arrow, state.before.shapes, state.bend!.at, at, state.bend!.insert, reach)
      // held over the straight run it is no bend, wherever the grid would set it
      const loose = bent(point)
      const set = bent({ x: snapToGrid(point.x), y: snapToGrid(point.y) })
      const next = loose.points.length < set.points.length ? loose : set
      state.next = followConnectors(
        state.before.shapes.map((item) => (item.id === arrow.id ? next : item)),
      )
    } else if (state.kind === 'segment') {
      const arrow = state.before.shapes.find(
        (item): item is ArrowShape => item.type === 'arrow' && state.selected.has(item.id),
      )
      if (!arrow || !moved || arrow.locked) return
      const run = (at: Point) => withRunAt(arrow, state.before.shapes, at, reach)
      // held where the run lies by itself it has no offset, wherever the grid would set it
      const loose = run(point)
      const set =
        loose.shift === undefined ? loose : run({ x: snapToGrid(point.x), y: snapToGrid(point.y) })
      const byId = new Map(state.before.shapes.map((item) => [item.id, item]))
      const next = arrowThrough(set, routePoints(set, byId))
      state.next = followConnectors(
        state.before.shapes.map((item) => (item.id === arrow.id ? next : item)),
      )
    } else if (state.kind === 'draw') {
      if (!moved) return
      if (state.tool === 'pen' && state.points.length < 12000) state.points.push(point)
      const start = { x: snapToGrid(state.start.x), y: snapToGrid(state.start.y) }
      let end = { x: snapToGrid(point.x), y: snapToGrid(point.y) }
      const near = state.tool !== 'arrow' && state.tool !== 'pen' && targets(new Set())
      const far = (to: Point) => Math.hypot(start.x - to.x, start.y - to.y) >= 5
      // a click stays a click and a drag stays a drag, whatever lies within reach
      if (near && far(end)) {
        const corner = snapCorner(start, end, near, reach)
        if (far(corner.point)) ({ point: end, guides: lines } = corner)
      }
      if (state.tool === 'arrow') {
        const target = connectTarget(state.before.shapes, point, state.from, portReach)
        const port = target && sidePort(target, point, portReach)
        setConnectHover(
          target ? { id: target.id, at: port } : state.from ? { id: state.from } : undefined,
        )
        state.next = followConnectors([
          ...state.before.shapes,
          withPort(
            withPort(
              attachedArrow(state.id, start, end, state.from, target?.id),
              'start',
              state.fromAt,
            ),
            'end',
            port,
          ),
        ])
      } else
        state.next = [
          ...state.before.shapes,
          newShape(state.tool, state.id, start, end, state.points, ink),
        ]
    } else if (state.kind === 'resize' && state.lane) {
      if (moved || state.next)
        state.next = followConnectors(
          resizeLane(state.before.shapes, state.lane, snapToGrid(dx), snapToGrid(dy)),
        )
    } else if (state.kind === 'rotate') {
      if (!moved && !state.next) return
      const turning = turners(state.before.shapes.filter((item) => state.moving.has(item.id)))
      const about = pivot(turning)
      const dragged = dragTurn(about, state.start, point)
      const [one] = turning.length === 1 ? turning : []
      // one object settles on its own angle, several on how far they turn together
      const from = one ? turnOf(one) : 0
      state.next = followConnectors(
        rotateShapes(
          state.before.shapes,
          state.moving,
          settled(from + dragged, event.shiftKey) - from,
          about,
        ),
      )
    } else if (moved || state.next) {
      const movers = state.before.shapes.filter((item) => state.moving.has(item.id) && !item.locked)
      // the edges of an object at an angle are not the lines others line up with
      const level = state.kind === 'move' || !movers.some((item) => turnOf(item))
      // a topic dragged over its mind map is dropped on a topic, not lined up with others
      const near = movers.length && level && !state.topic ? targets(state.moving) : undefined
      if (near && state.kind === 'move') {
        const solid = movers.filter((item) => item.type !== 'arrow')
        const box = bounds(solid.length ? solid : movers)
        const nudge = snapMove({ ...box, x: box.x + dx, y: box.y + dy }, near, reach)
        dx += nudge.x
        dy += nudge.y
        lines = nudge.guides
      } else if (near) {
        const { x, y, width, height } = movers[0]
        const corner = snapCorner({ x, y }, { x: x + width + dx, y: y + height + dy }, near, reach)
        // below the smallest size that side is not where the pointer is
        const wide = corner.point.x - x >= 16
        const tall = corner.point.y - y >= 16
        if (wide) dx = corner.point.x - x - width
        if (tall) dy = corner.point.y - y - height
        lines = corner.guides.filter((line) => (line.x1 === line.x2 ? wide : tall))
      }
      state.next = state.before.shapes.map((item) => {
        if (!state.moving.has(item.id) || item.locked) return item
        if (state.kind === 'move') {
          const moved = { ...item, x: snapToGrid(item.x + dx), y: snapToGrid(item.y + dy) }
          if (moved.type !== 'arrow') return moved
          // an arrow dragged away from its objects lets go of them
          if (moved.from && !state.moving.has(moved.from)) delete moved.from
          if (moved.to && !state.moving.has(moved.to)) delete moved.to
          return withoutLoosePorts(moved)
        }
        const size = (value: number) => Math.max(16, snapToGrid(value))
        if (!('points' in item)) return stretched(item, dx, dy, size)
        const width = size(item.width + dx)
        const height = size(item.height + dy)
        return {
          ...item,
          width,
          height,
          points: item.points.map((p) => ({
            x: (p.x * width) / item.width,
            y: (p.y * height) / item.height,
          })),
        }
      })
      state.next = followConnectors(state.next)
    }
    if (state.next) setPreview(state.next)
    if (state.kind === 'move') {
      const drag = draggedTopic(state)
      const under = drag && dropUnder(state.before.shapes, drag.id, drag.at)
      if (under !== connectHover?.id) setConnectHover(under ? { id: under, drop: true } : undefined)
    }
    setGuides(lines.length ? lines : NO_GUIDES)
  }

  function pointerEnd(event: ReactPointerEvent<SVGSVGElement>, cancel = false) {
    if (event.pointerType === 'touch' && touches.current.delete(event.pointerId)) {
      // the two fingers left of three go on from where they are
      if (pinch.current && touches.current.size === 2)
        pinch.current = { camera, from: [...touches.current.values()] as [Point, Point] }
    }
    const state = gesture.current
    if (!state || event.pointerId !== state.pointer) return
    const point = worldPoint(screenPoint(event.clientX, event.clientY), state.camera)
    gesture.current = undefined
    endGesture()
    if (cancel) return
    if (state.kind === 'move' && state.hit && !state.next) {
      const now = performance.now()
      const click = lastClick.current
      if (
        click?.id === state.hit.id &&
        now - click.time < 450 &&
        Math.hypot(click.point.x - point.x, click.point.y - point.y) * state.camera.zoom < 6
      ) {
        startEdit(state.hit)
        lastClick.current = undefined
      } else {
        lastClick.current = { id: state.hit.id, time: now, point }
      }
    } else {
      lastClick.current = undefined
    }

    if (state.kind === 'marquee') {
      const { shapes } = state.before
      const dragged =
        Math.hypot(state.start.x - point.x, state.start.y - point.y) * state.camera.zoom > 3
      const frame = dragged ? undefined : frameAt(shapes, point)
      const picked = dragged ? swept(shapes, boxBetween(state.start, point)) : frame && [frame.id]
      if (picked) setSelection(withGroups(shapes, [...state.selected, ...picked]))
    }
    if (state.kind === 'draw') {
      const offset =
        snap && !event.altKey && !state.next
          ? { x: Math.round(state.start.x / 24) * 24, y: Math.round(state.start.y / 24) * 24 }
          : state.start
      const created =
        state.next?.at(-1) ??
        newShape(
          state.tool,
          state.id,
          offset,
          offset,
          [offset, { x: offset.x + 1, y: offset.y + 1 }],
          ink,
        )
      if (!state.next && state.tool === 'arrow') return
      if (live().shapes.length >= MAX_PAGE_OBJECTS) return
      const restore =
        created.type === 'text'
          ? { board: current.current, undo: [...undo.current], redo: [...redo.current] }
          : undefined
      commitShapes([...live().shapes, created])
      setSelection(new Set([created.id]))
      if (state.tool !== 'pen' && state.tool !== 'arrow') setTool('select')
      // its words are typed right away: the field is there at once, so an input method can
      // compose in it. One placed with a sample, and the start dot, are left as they are
      if (
        'text' in created &&
        !created.text &&
        !(created.type === 'rectangle' && created.shape === 'startState')
      )
        startEdit(created, restore, { drawn: created.type !== 'text' })
    } else if (state.kind === 'erase' && state.next) {
      // joined only on release: a connector healed mid-stroke would sit under the eraser
      const left = new Set(state.next.map((item) => item.id))
      const erased = state.before.shapes.filter((item) => !left.has(item.id))
      commitShapes(removeWithPools(state.before.shapes, new Set(erased.map((item) => item.id))))
      setSelection(new Set())
    } else if (state.next) {
      const drag = draggedTopic(state)
      commitShapes((drag && withDrop(state.before.shapes, drag.id, drag.at)) ?? state.next)
    }
  }

  // `only` narrows the picture to those objects
  function boardSvg(only?: readonly Shape[]) {
    if (!scene.current) return
    const ids = only && new Set(only.map((shape) => shape.id))
    const drawn = Array.from(scene.current.children).filter(
      (node) => !ids || ids.has(node.getAttribute('data-shape') ?? ''),
    )
    return pictureOf(only ?? live().shapes, drawn)
  }

  // a PDF of the board has a sheet for each page with something on it; of a selection, one sheet
  function pdfPictures(only?: readonly Shape[]) {
    const { pages } = current.current
    if (only || pages.length < 2) {
      const one = boardSvg(only)
      return one ? [one] : []
    }
    const drawn = pages.filter((item) => item.shapes.length)
    // a board with nothing on any page is still a sheet, as a board of one empty page is
    return (drawn.length ? drawn : [live()]).map(
      (item, at) => (item === live() && boardSvg()) || pagePicture(item, `p${at}-`),
    )
  }

  // what an export shows: the selection when asked for and there is one, else the whole board
  function exportScope(): Shape[] | undefined {
    if (!onlySelected || !selection.size) return
    return pictureScope(live().shapes, selection)
  }

  async function copyPicture() {
    const svg = selection.size && boardSvg(pictureScope(live().shapes, selection))
    if (!svg) return
    try {
      const canvas = await svgCanvas(svg.markup)
      await api.copyPicture(canvas.toDataURL('image/png'), canvas.width, canvas.height)
    } catch {
      setError(t('errCopyImage'))
    }
  }

  /** The name an export is offered under: the board's file name, else the name the board carries. */
  function exportName() {
    const file = filePath
      ?.split(/[\\/]/)
      .pop()
      ?.replace(/\.[^.]+$/, '')
    return (file || current.current.title || WHITEBOARD_NAME).replace(/[\\/:*?"<>|]/g, '_')
  }

  async function exportVisio() {
    const only = exportScope()
    setPanel(undefined)
    const title = exportName()
    try {
      const drawing = await api.exportVisio(only?.map((shape) => shape.id))
      download(new Blob([drawing], { type: 'application/vnd.ms-visio.drawing' }), `${title}.vsdx`)
    } catch {
      setError(t('errExportVisio'))
    }
  }

  // every mind map of the board, a sheet for a page: what is no part of one has no place there
  function exportXmind() {
    setPanel(undefined)
    const made = xmindFile(
      current.current.pages.map((page) => ({ name: page.name, shapes: page.shapes })),
      () => crypto.randomUUID(),
    )
    if (!made) {
      setError(t('errNoMindMap'))
      return
    }
    setLeftOut(made.left)
    download(
      new Blob([made.file as Uint8Array<ArrayBuffer>], { type: 'application/vnd.xmind.workbook' }),
      `${exportName()}.xmind`,
    )
  }

  async function exportBoard(format: 'svg' | 'png' | 'pdf') {
    const title = exportName()
    if (format === 'pdf') {
      const sheets = pdfPictures(exportScope()).map((picture) => ({
        svg: picture.markup,
        width: picture.pixelWidth,
        height: picture.pixelHeight,
      }))
      if (!sheets.length) return
      setPanel(undefined)
      try {
        const pdf = await api.exportPdf(sheets)
        download(new Blob([pdf], { type: 'application/pdf' }), `${title}.pdf`)
      } catch {
        setError(t('errExportPdf'))
      }
      return
    }
    const svg = boardSvg(exportScope())
    if (!svg) return
    setPanel(undefined)
    const { markup } = svg
    if (format === 'svg') {
      download(new Blob([markup], { type: 'image/svg+xml' }), `${title}.svg`)
      return
    }
    try {
      const canvas = await svgCanvas(markup)
      canvas.toBlob((png) => {
        if (png) download(png, `${title}.png`)
        else setError(t('errExportPng'))
      }, 'image/png')
    } catch (reason) {
      setError(String(reason))
    }
  }

  // The page's diagram as a table, copied for a spreadsheet or saved as a CSV. Its objects
  // keep the keys the table knows them by, so the table pasted back updates them.
  function exportTable(to: 'clipboard' | 'csv') {
    const table = diagramTable(live().shapes, () => crypto.randomUUID())
    setPanel(undefined)
    if (!table) {
      setError(t('errNoTable'))
      return
    }
    if (table.shapes !== live().shapes) commitShapes(table.shapes)
    if (to === 'clipboard') {
      void navigator.clipboard
        .writeText(tableText(table.rows, '\t'))
        .catch((reason: unknown) => setError(String(reason)))
      return
    }
    // the mark at its start lets a spreadsheet read it as UTF-8
    const csv = new Blob(['\uFEFF', tableText(table.rows, ',')], { type: 'text/csv' })
    download(csv, `${exportName()}.csv`)
  }

  async function insertBoard(target: InsertTarget) {
    const svg = boardSvg(exportScope())
    if (!svg || inserting.current) return
    setPanel(undefined)
    inserting.current = true
    try {
      const canvas = await svgCanvas(svg.markup)
      await api.insertPicture(target, canvas.toDataURL('image/png'), canvas.width, canvas.height)
    } catch {
      setError(t(target === 'docs' ? 'errInsertDocs' : 'errInsertSlides'))
    } finally {
      inserting.current = false
    }
  }

  // A template goes in the middle of the view, or to the right of what it would cover there.
  function placeTemplate(make: (point: Point) => Shape[]) {
    const { shapes } = live()
    const point = worldPoint(center(), camera)
    const aside = stepAside(
      drawnBounds(make(point)),
      shapes.map((shape) => drawnBounds([shape])),
      BESIDE_GAP,
    )
    const items = make({ x: point.x + aside, y: point.y })
    commitShapes([...shapes, ...items])
    setPanel(undefined)
    fit(items)
  }

  function diagramTemplate(kind: 'swimlane' | 'orgchart' | 'mindmap' | 'flowchart') {
    const step = (id: string, text: string, shape: string, lane?: string) => ({
      id,
      text,
      shape,
      lane,
    })
    const chain = (...ids: string[]) => ids.slice(1).map((to, index) => ({ from: ids[index], to }))
    const spec: DiagramSpec =
      kind === 'swimlane'
        ? {
            title: t('tplPoolTitle'),
            lanes: [
              { id: 'customer', label: t('tplLaneCustomer') },
              { id: 'sales', label: t('tplLaneSales') },
              { id: 'warehouse', label: t('tplLaneWarehouse') },
            ],
            nodes: [
              step('order', t('tplFlowOrder'), 'terminator', 'customer'),
              step('review', t('tplFlowReview'), 'process', 'sales'),
              step('stock', t('tplFlowInStock'), 'decision', 'warehouse'),
              step('ship', t('tplFlowShip'), 'process', 'warehouse'),
              step('receive', t('tplFlowReceive'), 'terminator', 'customer'),
            ],
            edges: chain('order', 'review', 'stock', 'ship', 'receive'),
          }
        : kind === 'flowchart'
          ? {
              direction: 'down',
              nodes: [
                step('start', t('tplFcStart'), 'terminator'),
                step('step', t('tplFcStep'), 'process'),
                step('check', t('tplFcDecision'), 'decision'),
                step('next', t('tplFcNext'), 'process'),
                step('fix', t('tplFcFix'), 'process'),
                step('end', t('tplFcEnd'), 'terminator'),
              ],
              edges: [
                ...chain('start', 'step', 'check'),
                { from: 'check', to: 'next', label: t('tplFcYes') },
                { from: 'check', to: 'fix', label: t('tplFcNo') },
                { from: 'next', to: 'end' },
                { from: 'fix', to: 'end' },
              ],
            }
          : kind === 'mindmap'
            ? {
                layout: 'mindmap',
                nodes: [
                  step('center', t('tplMindCentral'), 'rounded'),
                  ...[1, 2, 3, 4].map((n) => step(`t${n}`, `${t('tplMindTopic')} ${n}`, 'rounded')),
                ],
                edges: [1, 2, 3, 4].map((n) => ({ from: 'center', to: `t${n}` })),
              }
            : {
                layout: 'tree',
                nodes: [
                  step('root', t('tplTreeRoot'), 'rounded'),
                  step('b1', `${t('tplTreeBranch')} 1`, 'rounded'),
                  step('b2', `${t('tplTreeBranch')} 2`, 'rounded'),
                  step('b3', `${t('tplTreeBranch')} 3`, 'rounded'),
                  step('c1', `${t('tplTreeLeaf')} 1`, 'rounded'),
                  step('c2', `${t('tplTreeLeaf')} 2`, 'rounded'),
                  step('c3', `${t('tplTreeLeaf')} 3`, 'rounded'),
                ],
                edges: [
                  ...['b1', 'b2', 'b3'].map((to) => ({ from: 'root', to })),
                  { from: 'b1', to: 'c1' },
                  { from: 'b1', to: 'c2' },
                  { from: 'b3', to: 'c3' },
                ],
              }
    placeTemplate((point) =>
      diagramShapes(spec, { x: point.x - 400, y: point.y - 220 }, () => crypto.randomUUID()),
    )
  }

  function template(kind: 'brainstorm' | 'kanban' | 'retro' | 'plan') {
    const names =
      kind === 'plan'
        ? [t('tplPlanGoals'), t('tplPlanMilestones'), t('tplPlanTasks'), t('tplPlanRisks')]
        : kind === 'kanban'
          ? [t('tplTodo'), t('tplInProgress'), t('tplDone')]
          : kind === 'retro'
            ? [t('tplWentWell'), t('tplImprove'), t('tplNextActions')]
            : [t('tplIdeas'), t('tplQuestions'), t('tplNextSteps')]
    placeTemplate((point) => {
      const items: Shape[] = []
      names.forEach((name, index) => {
        const x = point.x - 380 - (names.length - 3) * 130 + index * 265
        const y = point.y - 170
        items.push({
          id: crypto.randomUUID(),
          type: 'frame',
          x,
          y,
          width: 245,
          height: 340,
          color: '#ffffff',
          text: name,
        })
        items.push({
          id: crypto.randomUUID(),
          type: 'note',
          x: x + 20,
          y: y + 24,
          width: 160,
          height: 125,
          color: [palette[0], palette[2], palette[3], palette[1]][index],
          text: '',
        })
      })
      return items
    })
  }

  const addTemplate = (kind: TemplateKind) =>
    kind === 'flowchart' || kind === 'swimlane' || kind === 'orgchart' || kind === 'mindmap'
      ? diagramTemplate(kind)
      : template(kind)

  const toolName = (type: string) => {
    const key = tools.find((entry) => entry[0] === type)?.[2]
    return key ? t(key) : type
  }
  const objectName = (shape: Shape) => {
    if ('text' in shape && shape.text) return shape.text
    const def = shapeDef(shape)
    if (def) return t(def.label)
    return shape.type === 'image'
      ? t('objImage')
      : shape.type === 'diamond'
        ? t('shapeDiamond')
        : shape.type === 'lane'
          ? t('objLane')
          : shape.type === 'pool'
            ? t('objPool')
            : toolName(shape.type)
  }
  // what collapsed topics keep is found too, and opened when picked
  const list = [...page.shapes, ...kept(page.shapes, true)].filter(
    (shape) =>
      (scope !== 'frames' || shape.type === 'frame') &&
      (scope !== 'comments' || shape.type === 'comment') &&
      objectName(shape).toLowerCase().includes(query.trim().toLowerCase()),
  )
  const hasComments = page.shapes.some((shape) => shape.type === 'comment')
  const pages = board.pages
  const onPage = pages.indexOf(page)
  const pageName = (item: Page) => item.name || t('pageNumber', { n: pages.indexOf(item) + 1 })
  const pageIds = pages.map((item) => item.id).join('\n')
  const aiBoard = useMemo(
    () => ({
      title: board.title,
      shapes: page.shapes,
      pages: pageIds.split('\n'),
      ...(page.lineJumps ? { lineJumps: page.lineJumps } : {}),
      ...(pages.length > 1
        ? {
            page: {
              number: onPage + 1,
              of: pages.length,
              ...(page.name ? { name: page.name } : {}),
            },
          }
        : {}),
    }),
    [board.title, page.shapes, page.lineJumps, page.name, onPage, pages.length, pageIds],
  )
  // a link to a page turns the board to it; any other is an address the system opens
  const openLink = (link: string) => {
    const to = linkedPage(link)
    if (to === undefined) api.openLink(link)
    else if (to !== pageId && pages.some((item) => item.id === to)) {
      // the panel is for the selection, which stays behind on the page left
      if (panel === 'link') setPanel(undefined)
      showPage(to)
    }
  }
  // what a link mark says it opens; nothing for a page that is no longer there
  const linkTitle = (link: string) => {
    const to = linkedPage(link)
    if (to === undefined) return link
    const target = pages.find((item) => item.id === to)
    return target && pageName(target)
  }
  const minimap = bounds(shapes)
  // the mark a mind-map topic folds and opens by: on every collapsed topic, and on the one selected
  const folds =
    present || editing
      ? []
      : shapes.flatMap((item) => {
          const held = !item.locked && (item.folded || (item.id === only?.id && topicOf))
          const under = held ? subtopics(shapes, item.id) : undefined
          return under ? [{ item, ...under }] : []
        })
  const fullFit = () => {
    setPanel(undefined)
    if (present) return endPresent()
    cameras.current.set(shown.current, camera)
    framing.current = 'stage'
    setPresent(true)
  }

  const panelTitle: Record<Panel, string> = {
    comments: t('panelComments'),
    find: t('panelFind'),
    pages: t('panelPages'),
    map: t('panelMap'),
    timer: t('panelTimer'),
    templates: t('panelTemplates'),
    color: t('color'),
    shapes: t('panelShapes'),
    preferences: t('panelPreferences'),
    export: t('panelExport'),
    arrange: t('panelArrange'),
    structure: t('panelStructure'),
    outline: t('panelOutline'),
    markers: t('panelMarkers'),
    style: t('panelStyle'),
    link: t('panelLink'),
    more: t('panelMore'),
    help: t('panelHelp'),
  }
  // Find and Comments read the same list, but they are two panels: Comments is the list of
  // comments and nothing else; Find is the search, with its box and its filters
  const listing = panel === 'find' || panel === 'comments'
  const fileName = useMemo(() => {
    const name = filePath?.split(/[\\/]/).pop()
    if (!name) return undefined
    const dot = name.lastIndexOf('.')
    return dot > 0
      ? { stem: name.slice(0, dot), suffix: name.slice(dot) }
      : { stem: name, suffix: '' }
  }, [filePath])
  // what the tool in hand puts down, picked beside its button before the first stroke
  const toolOptions = !panel && (tool === 'pen' || tool === 'note') && (
    <div className="panel tool-options" role="group" aria-label={t('color')}>
      <div className="option-row">
        {(tool === 'pen' ? PEN_COLORS : NOTE_COLORS).map((color) => (
          <button
            className="color-chip"
            key={color}
            type="button"
            style={{ backgroundColor: color }}
            title={colorName(t, color)}
            aria-label={colorName(t, color)}
            aria-pressed={(tool === 'pen' ? ink.penColor : ink.noteColor) === color}
            onClick={() =>
              setInk((last) =>
                tool === 'pen' ? { ...last, penColor: color } : { ...last, noteColor: color },
              )
            }
          />
        ))}
      </div>
      {tool === 'pen' && (
        <div className="option-row" role="group" aria-label={t('lineWidth')}>
          {PEN_WIDTHS.map((width) => (
            <button
              className="icon-button pen-width"
              key={width}
              type="button"
              aria-label={`${t('lineWidth')} ${width}`}
              aria-pressed={ink.penWidth === width}
              onClick={() => setInk((last) => ({ ...last, penWidth: width }))}
            >
              <svg viewBox="0 0 34 16" aria-hidden="true">
                <path
                  d="M3 11Q10 2 17 8T31 6"
                  fill="none"
                  stroke="currentColor"
                  strokeWidth={width}
                  strokeLinecap="round"
                />
              </svg>
            </button>
          ))}
        </div>
      )}
    </div>
  )
  const gridDrawn = gridAt(camera.zoom)
  const heading = !panel
    ? ''
    : listing
      ? t(panel === 'comments' ? 'panelComments' : 'panelFind')
      : panelTitle[panel]
  const allLocked = selected.every((item) => item.locked)
  const linkable = selected.filter((item) => !item.locked)
  const applyStyle = (patch: StylePatch) =>
    arrange((items, ids) => {
      const styled = restyle(items, ids, patch)
      // a class or table set in a wider family takes its rows in
      return patch.font === undefined || styled === items
        ? styled
        : styled.map((item, at) => (item === items[at] ? item : fitSections(item)))
    })
  // the colour the bar's button shows; none for a hollow object
  const painted = linkable[0] ?? selected[0]
  const shownColor = painted?.noFill ? undefined : painted?.color
  // the selection, its bar, and the panel opened from the bar, in workspace pixels
  const boardSize = {
    width: surface.current?.clientWidth ?? 900,
    height: surface.current?.clientHeight ?? 700,
  }
  const selectionEdges = selectedBox && {
    left: selectedBox.x * camera.zoom + camera.x,
    top: selectedBox.y * camera.zoom + camera.y,
    right: (selectedBox.x + selectedBox.width) * camera.zoom + camera.x,
    bottom: (selectedBox.y + selectedBox.height) * camera.zoom + camera.y,
  }
  const barAt = selectionEdges && barPlace(selectionEdges, barSize, boardSize)
  // with nothing selected any more, a panel that stays open stays where it was
  if (selectionEdges && barAt)
    popupLast.current = panelPlace(selectionEdges, { ...barAt, ...barSize }, popupSize, boardSize)
  const popupAt = panel && BY_BAR.has(panel) ? popupLast.current : undefined
  const railTool = (key: string) => {
    const entry = tools.find((item) => item[0] === key)
    if (!entry) return null
    const [name, shortcut, label] = entry
    return (
      <Button
        key={name}
        icon={TOOL_ICON[name]}
        label={`${t(label)} (${shortcut})`}
        tip={t(label)}
        kbd={shortcut}
        place="right"
        action={() => chooseTool(name)}
        pressed={tool === name}
      />
    )
  }
  const keyRows: [string, string][] = [
    [t('save'), chord('Cmd+S')],
    [t('undo'), chord('Cmd+Z')],
    [t('redo'), chord('Shift+Cmd+Z')],
    [t('menuCut'), chord('Cmd+X')],
    [t('menuCopy'), chord('Cmd+C')],
    [t('menuPaste'), chord('Cmd+V')],
    [t('menuDuplicate'), chord('Cmd+D')],
    [t('menuDelete'), IS_MAC_PLATFORM ? '\u232b' : 'Del'],
    [t('menuSelectAll'), chord('Cmd+A')],
    [t('menuEditText'), 'Enter / F2'],
    [t('menuCopyStyle'), chord('Alt+Cmd+C')],
    [t('menuPasteStyle'), chord('Alt+Cmd+V')],
    [t('group'), chord('Cmd+G')],
    [t('ungroup'), chord('Shift+Cmd+G')],
    [t('lock'), chord('Shift+Cmd+L')],
    [t('bringForward'), chord('Cmd+]')],
    [t('sendBackward'), chord('Cmd+[')],
    [t('bringToFront'), chord('Shift+Cmd+]')],
    [t('sendToBack'), chord('Shift+Cmd+[')],
    [t('panelFind'), chord('Cmd+F')],
    [t('panelMap'), 'M'],
    [t('zoomIn'), '+'],
    [t('zoomOut'), '\u2212'],
    [t('fitScreen'), '0'],
  ]
  // the address the panel opens on: the one of the object the menu was opened on, else the first
  const linked =
    linkable.find((item) => item.link && item.id === linkSource) ??
    linkable.find((item) => item.link)
  // the object the menu was opened on, when it opens an address
  const held = (selected.find((item) => item.id === menu?.hit) ?? selected[0])?.link
  const opens = held && linkTitle(held) ? held : undefined
  const layerRows: MenuItem[] = (
    [
      ['front', 'bringToFront', 'Shift+Cmd+]'],
      ['forward', 'bringForward', 'Cmd+]'],
      ['backward', 'sendBackward', 'Cmd+['],
      ['back', 'sendToBack', 'Shift+Cmd+['],
    ] as const
  ).map(([layer, key, shortcut]) => ({
    key,
    icon: LAYER_ICONS[layer],
    label: t(key),
    shortcut: chord(shortcut),
    action: () => arrange((items, ids) => reorder(items, ids, layer)),
  }))
  const pasteRow: MenuItem = {
    key: 'paste',
    icon: 'paste',
    label: t('menuPaste'),
    shortcut: chord('Cmd+V'),
    disabled: !elsewhere && !clipboard.current.length,
    action: () => pasteCopied(menu?.world),
  }
  const menuSections: MenuItem[][] = selected.length
    ? [
        [
          {
            key: 'cut',
            icon: 'cut',
            label: t('menuCut'),
            shortcut: chord('Cmd+X'),
            disabled: allLocked,
            action: () => copySelection(true),
          },
          {
            key: 'copy',
            icon: 'copy',
            label: t('menuCopy'),
            shortcut: chord('Cmd+C'),
            action: () => copySelection(),
          },
          {
            key: 'copyImage',
            icon: 'copyPicture',
            label: t('menuCopyImage'),
            shortcut: chord('Shift+Cmd+C'),
            action: () => void copyPicture(),
          },
          pasteRow,
          {
            key: 'copyStyle',
            icon: 'formatPainter',
            label: t('menuCopyStyle'),
            shortcut: chord('Alt+Cmd+C'),
            // the object under the pointer, which a selection of several need not begin with
            action: () =>
              setLook(lookOf(selected.find((item) => item.id === menu?.hit) ?? selected[0])),
          },
          {
            key: 'pasteStyle',
            icon: 'pasteStyle',
            label: t('menuPasteStyle'),
            shortcut: chord('Alt+Cmd+V'),
            disabled: !look || allLocked,
            action: pasteLook,
          },
          {
            key: 'duplicate',
            icon: 'duplicate',
            label: t('menuDuplicate'),
            shortcut: chord('Cmd+D'),
            action: () => duplicate(copyScope()),
          },
        ],
        selected.length === 1 && textOf(selected[0]) !== undefined && !selected[0].locked
          ? [
              {
                key: 'edit',
                icon: 'editText',
                label: t('menuEditText'),
                shortcut: topicOf ? 'F2' : 'Enter',
                action: () => startEdit(selected[0]),
              },
            ]
          : [],
        topicOf
          ? [
              {
                key: 'subtopic',
                icon: 'mindSubtopic',
                label: t('menuAddSubtopic'),
                shortcut: 'Tab',
                action: () => void addTopic(false),
              },
              ...(topicOf.root === selected[0].id
                ? []
                : [
                    {
                      key: 'topic',
                      icon: 'mindTopic' as const,
                      label: t('menuAddTopic'),
                      shortcut: 'Enter',
                      action: () => void addTopic(true),
                    },
                    {
                      key: 'parent',
                      icon: 'mindParent' as const,
                      label: t('mindParent'),
                      action: () => void addParent(),
                    },
                    {
                      key: 'promote',
                      icon: 'pagePrevious' as const,
                      label: t('menuPromoteTopic'),
                      shortcut: chord('Shift+Tab'),
                      disabled: !hasLevel(shapes, selected[0].id, true),
                      action: () => void moveLevel(true),
                    },
                    {
                      key: 'demote',
                      icon: 'pageNext' as const,
                      label: t('menuDemoteTopic'),
                      disabled: !hasLevel(shapes, selected[0].id, false),
                      action: () => void moveLevel(false),
                    },
                  ]),
            ]
          : [],
        topicsPicked
          ? [
              {
                key: 'boundary',
                icon: 'mindBoundary' as const,
                label: t('mindBoundary'),
                action: () => addBoundary(),
              },
              {
                key: 'summary',
                icon: 'mindSummary' as const,
                label: t('mindSummary'),
                action: () => addBoundary(t('mindSummaryName')),
              },
              {
                key: 'markers',
                icon: 'mindMarker' as const,
                label: t('panelMarkers'),
                action: () => setPanel('markers'),
              },
              ...(topicOf
                ? [
                    {
                      key: 'structure',
                      icon: 'structMap' as const,
                      label: t('panelStructure'),
                      action: () => setPanel('structure'),
                    },
                    {
                      key: 'outline',
                      icon: 'structTree' as const,
                      label: t('panelOutline'),
                      action: () => setPanel('outline'),
                    },
                  ]
                : []),
            ]
          : !present && canBeMindMap(shapes, selection)
            ? [
                {
                  key: 'mindMap',
                  icon: 'mindSubtopic' as const,
                  label: t('mindMake'),
                  action: makeMindMap,
                },
              ]
            : [],
        // a topic collapses on its mind map; a collapsed one opens wherever it was copied to
        only && !only.locked && (topicOf || only.folded) && subtopics(shapes, only.id)
          ? [
              {
                key: 'fold',
                icon: 'fit',
                label: t(only.folded ? 'menuExpandTopic' : 'menuCollapseTopic'),
                shortcut: chord('Cmd+/'),
                action: () => toggleFold(only.id),
              },
            ]
          : [],
        layerRows,
        [
          {
            key: 'group',
            icon: 'arrangeGroup',
            label: t('group'),
            shortcut: chord('Cmd+G'),
            disabled: selection.size < 2,
            action: () => arrange((items, ids) => group(items, ids, crypto.randomUUID())),
          },
          {
            key: 'ungroup',
            icon: 'arrangeUngroup',
            label: t('ungroup'),
            shortcut: chord('Shift+Cmd+G'),
            disabled: !selected.some((item) => item.group),
            action: () => arrange(ungroup),
          },
          {
            key: 'link',
            icon: 'link',
            label: panelTitle.link,
            disabled: allLocked,
            action: () => {
              setLinkSource(menu?.hit)
              setLinkAsked((asked) => asked + 1)
              setPanel('link')
            },
          },
          ...(opens
            ? [
                {
                  key: 'openLink',
                  icon: 'openLink' as const,
                  label: t('linkOpen'),
                  action: () => openLink(opens),
                },
              ]
            : []),
          {
            key: 'lock',
            icon: allLocked ? 'unlock' : 'lock',
            label: allLocked ? t('unlock') : t('lock'),
            shortcut: chord('Shift+Cmd+L'),
            action: toggleLock,
          },
        ],
        [
          {
            key: 'delete',
            icon: 'delete',
            label: t('menuDelete'),
            shortcut: IS_MAC_PLATFORM ? '\u232b' : 'Del',
            disabled: allLocked,
            action: () => removeSelection(),
          },
        ],
      ]
    : [
        [pasteRow],
        [
          {
            key: 'selectAll',
            icon: 'selectAll',
            label: t('menuSelectAll'),
            shortcut: chord('Cmd+A'),
            disabled: !page.shapes.length,
            action: () => setSelection(new Set(live().shapes.map((item) => item.id))),
          },
          {
            key: 'fit',
            icon: 'fit',
            label: t('fitScreen'),
            shortcut: '0',
            disabled: !page.shapes.length,
            action: () => fit(),
          },
        ],
      ]
  return (
    <main className={`whiteboard${present ? ' presenting' : ''}`}>
      <header className="board-header">
        <div className="title-tools" role="toolbar" aria-label={t('historyTools')}>
          {/* first on the row, above the pane it opens, as on the other editors' tab row */}
          {aiSidebarEnabled && (
            <button
              className="icon-button genspark-toggle"
              type="button"
              data-tip="Genspark"
              aria-label="Genspark"
              aria-pressed={aiOpen}
              onClick={() => {
                setPanel(undefined)
                setAiOpen((value) => !value)
              }}
            >
              <GensparkMark size={20} />
            </button>
          )}
          <label className={`autosave-toggle${autoSave ? ' on' : ''}`} data-tip={t('autoSaveTip')}>
            <input
              type="checkbox"
              role="switch"
              checked={autoSave}
              onChange={(event) => setAutoSave(event.target.checked)}
            />
            <span className="autosave-text">{t('autoSave')}</span>
            <span className="autosave-knob" />
          </label>
          <Button
            icon="save"
            size={FL_STACK}
            label={t('save')}
            keys="Cmd+S"
            action={() => void save()}
          />
          <Button
            icon="undo"
            size={FL_STACK}
            label={t('undo')}
            keys="Cmd+Z"
            action={() => undoRedo(false)}
            disabled={!undo.current.length}
          />
          <Button
            icon="redo"
            size={FL_STACK}
            label={t('redo')}
            keys="Shift+Cmd+Z"
            action={() => undoRedo(true)}
            disabled={!redo.current.length}
          />
        </div>
        {fileName && (
          <span className="board-name">
            {fileName.stem}
            <span>{fileName.suffix}</span>
          </span>
        )}
        {/* the bar spells the save state out only when it needs acting on (a failed autosave);
            the everyday wordings are announced, not drawn, as in Docs, Sheets and Slides */}
        <span className={`save-state${dirty && autoSaveFailed ? ' failed' : ''}`} role="status">
          {dirty
            ? t(autoSaveFailed ? 'statusAutoSaveFailed' : 'statusUnsaved')
            : hasSaved
              ? t('statusSaved')
              : t('statusNotSaved')}
        </span>
        <div className="navigation" role="toolbar" aria-label={t('boardNav')}>
          <Button
            icon="reviewShowComments"
            label={panelTitle.comments}
            text
            opens="comments"
            action={() => togglePanel('comments')}
            pressed={panel === 'comments'}
          />
          {timerEnd !== undefined && (
            <button className="timer-badge" data-opens="timer" onClick={() => togglePanel('timer')}>
              {Math.floor(remaining / 60)}:{String(remaining % 60).padStart(2, '0')}
            </button>
          )}
          <Button icon="present" label={t('presentation')} text action={fullFit} />
          <Button
            icon="exportBoard"
            label={panelTitle.export}
            text
            opens="export"
            action={() => togglePanel('export')}
            pressed={panel === 'export'}
          />
          <Button
            icon="more"
            label={panelTitle.more}
            opens="more"
            action={() => togglePanel('more')}
            pressed={panel === 'more'}
          />
        </div>
      </header>
      <div
        className={`workspace grid-${grid}${dragging ? ' dragging' : ''}${darkBoard ? ' board-dark' : ''}`}
        style={
          {
            '--grid-near': `${gridDrawn.near}px`,
            '--grid-far': `${gridDrawn.far}px`,
            '--grid-strength': `${gridDrawn.strength * 100}%`,
            backgroundPosition: `${camera.x}px ${camera.y}px`,
          } as CSSProperties
        }
        onDragOver={(event) => {
          if (event.dataTransfer.types.includes('Files')) {
            event.preventDefault()
            setDragging(true)
          }
        }}
        onDragLeave={(event) => {
          if (
            !(event.relatedTarget instanceof Node) ||
            !event.currentTarget.contains(event.relatedTarget)
          )
            setDragging(false)
        }}
        onDrop={(event) => {
          event.preventDefault()
          setDragging(false)
          const point = worldPoint(screenPoint(event.clientX, event.clientY), camera)
          // one after another, so they land in the order they were dropped
          void Array.from(event.dataTransfer.files).reduce(
            (done, file, index) =>
              done.then(() =>
                insertFile(file, { x: point.x + 24 * index, y: point.y + 24 * index }),
              ),
            Promise.resolve(),
          )
        }}
      >
        <svg
          className={`canvas cursor-${space ? 'hand' : tool}`}
          ref={surface}
          tabIndex={0}
          aria-label={t('canvasLabel')}
          onPointerDown={pointerStart}
          onPointerMove={pointerMove}
          onPointerLeave={() => gesture.current || setConnectHover(undefined)}
          onPointerUp={(event) => pointerEnd(event)}
          onPointerCancel={(event) => pointerEnd(event, true)}
          onLostPointerCapture={(event) => pointerEnd(event, true)}
          onContextMenu={openMenu}
        >
          <g transform={`translate(${camera.x} ${camera.y}) scale(${camera.zoom})`}>
            <g ref={scene}>
              {shapes.map((shape) => (
                <ShapeView
                  key={shape.id}
                  shape={shape}
                  editing={editing?.target === shape.id}
                  jumps={jumps.get(shape.id)}
                />
              ))}
            </g>
            {!present &&
              selected.map((item) =>
                item.type === 'arrow' ? (
                  <polyline
                    className="selection-line"
                    key={item.id}
                    points={item.points.map((p) => `${item.x + p.x},${item.y + p.y}`).join(' ')}
                  />
                ) : (
                  <rect
                    className="selection-box"
                    key={item.id}
                    transform={turned(item)}
                    x={item.x - 3 / camera.zoom}
                    y={item.y - 3 / camera.zoom}
                    width={item.width + 6 / camera.zoom}
                    height={item.height + 6 / camera.zoom}
                  />
                ),
              )}
            {connectHover &&
              (() => {
                const target = shapes.find((item) => item.id === connectHover.id)
                return (
                  target && (
                    <>
                      <rect
                        className="connect-target"
                        transform={turned(target)}
                        x={target.x - 6 / camera.zoom}
                        y={target.y - 6 / camera.zoom}
                        width={target.width + 12 / camera.zoom}
                        height={target.height + 12 / camera.zoom}
                        rx={6 / camera.zoom}
                      />
                      {!connectHover.drop &&
                        SIDE_PORTS.map((at, index) => {
                          const on = sidePortPoint(target, at)
                          return (
                            <circle
                              key={index}
                              className={`connect-port${at === connectHover.at ? ' on' : ''}`}
                              data-port={['top', 'right', 'bottom', 'left'][index]}
                              cx={on.x}
                              cy={on.y}
                              r={(at === connectHover.at ? 6 : 4) / camera.zoom}
                            />
                          )
                        })}
                    </>
                  )
                )
              })()}
            {!present &&
              shapes
                .filter((item) => item.locked && selection.has(item.id))
                .map((item) => (
                  <path
                    className="lock-mark"
                    key={`lock-${item.id}`}
                    transform={`${turned(item) ?? ''} translate(${item.x + item.width + 4 / camera.zoom} ${item.y - 18 / camera.zoom}) scale(${0.6 / camera.zoom})`}
                    d="M6 11h12v9H6zm2 0V8a4 4 0 0 1 8 0v3"
                  />
                ))}
            {shapes
              .filter((item) => item.link && linkTitle(item.link))
              .map((item) => (
                <g
                  className="link-mark"
                  key={`link-${item.id}`}
                  data-link={item.id}
                  role="link"
                  aria-label={t('linkOpen')}
                  transform={`${turned(item) ?? ''} translate(${item.x + item.width + 4 / camera.zoom} ${item.y + 2 / camera.zoom}) scale(${0.75 / camera.zoom})`}
                  onClick={() => openLink(item.link!)}
                >
                  <title>{linkTitle(item.link!)}</title>
                  <circle cx={12} cy={12} r={13} />
                  <path d="M10 14a4 4 0 0 0 5.7 0l3-3a4 4 0 0 0-5.7-5.7l-1 1m2 3.7a4 4 0 0 0-5.7 0l-3 3a4 4 0 0 0 5.7 5.7l1-1" />
                </g>
              ))}
            {/* on the side the link mark is on, it stands clear of that mark */}
            {folds.map(({ item, count, left, below }) => (
              <g
                className="fold-mark"
                key={`fold-${item.id}`}
                data-fold={item.id}
                role="button"
                aria-expanded={!item.folded}
                aria-label={t(item.folded ? 'menuExpandTopic' : 'menuCollapseTopic')}
                transform={`${turned(item) ?? ''} translate(${below !== undefined ? `${item.x + item.width * below} ${item.y + item.height + 13 / camera.zoom}` : `${left ? item.x - 13 / camera.zoom : item.x + item.width + (item.link ? 38 : 13) / camera.zoom} ${item.y + item.height / 2}`}) scale(${1 / camera.zoom})`}
                onClick={() => toggleFold(item.id)}
              >
                <circle r={9} />
                {item.folded ? (
                  <text y={3.5}>{count > 99 ? '99+' : count}</text>
                ) : (
                  <path d="M-4 0h8" />
                )}
              </g>
            ))}
            {selected.length === 1 &&
              selected[0].type === 'arrow' &&
              !selected[0].locked &&
              !editing &&
              !present &&
              worldEnds(selected[0], shapes).map((point, index) => (
                <circle
                  key={index}
                  className={`endpoint-handle${
                    (
                      index
                        ? selected[0].type === 'arrow' && selected[0].to
                        : selected[0].type === 'arrow' && selected[0].from
                    )
                      ? ' attached'
                      : ''
                  }`}
                  data-endpoint={index ? 'end' : 'start'}
                  cx={point.x}
                  cy={point.y}
                  r={6 / camera.zoom}
                />
              ))}
            {segment && (
              <circle
                className={`bend-handle segment${segment.upright ? ' upright' : ''}`}
                data-segment=""
                cx={(segment.a.x + segment.b.x) / 2}
                cy={(segment.a.y + segment.b.y) / 2}
                r={5 / camera.zoom}
              />
            )}
            {bendable &&
              bendable
                .slice(1, -1)
                .map((point, index) => (
                  <circle
                    key={`bend${index}`}
                    className="bend-handle"
                    data-bend={index + 1}
                    cx={point.x}
                    cy={point.y}
                    r={5 / camera.zoom}
                  />
                ))}
            {bendable &&
              bendable.length < MAX_LINE_POINTS &&
              bendable
                .slice(1)
                .map((point, index) => (
                  <circle
                    key={`run${index}`}
                    className="bend-handle new"
                    data-bend={index + 1}
                    data-bend-new=""
                    cx={(point.x + bendable[index].x) / 2}
                    cy={(point.y + bendable[index].y) / 2}
                    r={4 / camera.zoom}
                  />
                ))}
            {selected.length === 1 &&
              selected[0].type !== 'arrow' &&
              !selected[0].locked &&
              !editing &&
              !present && (
                <rect
                  className="resize-handle"
                  data-resize=""
                  transform={turned(selected[0])}
                  x={selected[0].x + selected[0].width - 3 / camera.zoom}
                  y={selected[0].y + selected[0].height - 3 / camera.zoom}
                  width={9 / camera.zoom}
                  height={9 / camera.zoom}
                />
              )}
            {turnHandle && !editing && !present && (
              <g transform={turnHandle.transform}>
                <line
                  className="rotate-stem"
                  x1={turnHandle.x}
                  y1={turnHandle.y}
                  x2={turnHandle.x}
                  y2={turnHandle.y - 22 / camera.zoom}
                />
                <circle
                  className="rotate-handle"
                  data-rotate=""
                  aria-label={t('rotate')}
                  cx={turnHandle.x}
                  cy={turnHandle.y - 22 / camera.zoom}
                  r={5.5 / camera.zoom}
                />
              </g>
            )}
            {pool &&
              !editing &&
              !present &&
              poolLanes(shapes, pool).map((lane) => (
                <rect
                  className="resize-handle"
                  key={`size-${lane.id}`}
                  data-resize=""
                  data-lane={lane.id}
                  x={lane.x + lane.width - 3 / camera.zoom}
                  y={lane.y + lane.height - 3 / camera.zoom}
                  width={9 / camera.zoom}
                  height={9 / camera.zoom}
                />
              ))}
            {marquee && <rect className="marquee" {...marquee} />}
            {guides.map((guide, index) => (
              <line className="guide" key={index} {...guide} />
            ))}
          </g>
        </svg>
        <div className="left-rail chrome">
          <div className="panel tools" role="toolbar" aria-label={t('drawingTools')}>
            {RAIL[0].map(railTool)}
            <span className="divider" />
            <Button
              icon="templates"
              label={panelTitle.templates}
              place="right"
              opens="templates"
              action={() => togglePanel('templates')}
              pressed={panel === 'templates'}
            />
            {RAIL[1].map(railTool)}
            <Button
              icon="shapesLine"
              glyph={libraryEntry(tool) ? <ShapeIcon name={tool as ShapeName} /> : undefined}
              label={panelTitle.shapes}
              place="right"
              opens="shapes"
              action={() => togglePanel('shapes')}
              pressed={panel === 'shapes' || libraryEntry(tool) !== undefined}
            />
            {RAIL[2].map(railTool)}
            <span className="divider" />
            {RAIL[3].map(railTool)}
            <Button
              icon="pictureLine"
              label={t('addImage')}
              place="right"
              action={() => {
                pictureFor.current = undefined
                importInput.current?.click()
              }}
            />
          </div>
          {toolOptions}
        </div>
        {!shapes.length && !present && !startClosed && (tool === 'select' || tool === 'hand') && (
          <StartTemplates
            t={t}
            dark={darkBoard}
            onPick={addTemplate}
            onAll={() => togglePanel('templates')}
            onClose={() => setStartClosed(true)}
          />
        )}
        {present && (
          <div className="panel presentation-bar">
            {pages.length > 1 && (
              <>
                <Button
                  size={12}
                  icon="pagePrevious"
                  label={t('previousPage')}
                  disabled={onPage <= 0}
                  action={() => presentPage(-1)}
                />
                <span className="presentation-page">
                  {onPage + 1} / {pages.length}
                </span>
                <Button
                  size={12}
                  icon="pageNext"
                  label={t('nextPage')}
                  disabled={onPage >= pages.length - 1}
                  action={() => presentPage(1)}
                />
              </>
            )}
            <button className="primary exit-presentation" onClick={endPresent}>
              {t('exitPresentation')}
            </button>
          </div>
        )}
        {editor && (
          <textarea
            className={`text-editor ${editor.type === 'arrow' || editor.type === 'lane' ? 'label-editor' : 'in-place'}`}
            autoFocus
            onFocus={(event) => editing?.all && event.currentTarget.select()}
            maxLength={editor.type === 'arrow' ? 200 : 20000}
            aria-label={t('editObjectText')}
            style={
              editor.type === 'arrow'
                ? (() => {
                    const at = midpoint(editor.points, editor.labelAt)
                    const width = Math.max(120, 170 * camera.zoom)
                    // a size the label carries is kept as is, so the words do not move
                    const size = editor.fontSize
                      ? editor.fontSize * camera.zoom
                      : Math.max(12, 14 * camera.zoom)
                    const lines = arrowLabelLines(
                      editor.label ?? '',
                      editor.fontSize ?? 14,
                      editor.bold,
                      editor.nowrap,
                      editor.font,
                    )
                    const height = Math.max(34, 34 * camera.zoom, lines * size * 1.35 + 18)
                    return {
                      left: (editor.x + at.x) * camera.zoom + camera.x - width / 2,
                      top: (editor.y + at.y) * camera.zoom + camera.y - height / 2,
                      width,
                      height,
                      fontSize: size,
                      ...(editor.font ? { fontFamily: fontOf(editor.font) } : {}),
                    }
                  })()
                : editor.type === 'lane'
                  ? laneEditorBox(editor, camera)
                  : (() => {
                      const at = editorBox(editor, textOf(editor) ?? '')
                      const zoom = camera.zoom
                      return {
                        left: (editor.x + at.x) * zoom + camera.x,
                        top: (editor.y + at.y) * zoom + camera.y,
                        width: at.width * zoom,
                        height: at.height * zoom,
                        padding: `${at.top * zoom}px ${at.right * zoom}px 0 ${at.left * zoom}px`,
                        fontSize: at.size * zoom,
                        fontFamily: fontOf(at.font),
                        fontWeight: at.bold ? 600 : undefined,
                        fontStyle: at.italic ? 'italic' : undefined,
                        textDecoration: at.underline ? 'underline' : undefined,
                        textAlign: at.align,
                        ...(at.nowrap ? { whiteSpace: 'pre', overflowWrap: 'normal' } : {}),
                        color: darkBoard ? darkPageColor(at.color) : at.color,
                        ...(turnOf(editor)
                          ? {
                              transform: `rotate(${turnOf(editor)}deg)`,
                              transformOrigin: `${(editor.width / 2 - at.x) * zoom}px ${(editor.height / 2 - at.y) * zoom}px`,
                            }
                          : {}),
                      }
                    })()
            }
            value={textOf(editor) ?? ''}
            onChange={(event) =>
              update(
                withPage(current.current, {
                  ...live(),
                  shapes: live().shapes.map((item) =>
                    item.id === editor.id ? withText(item, event.target.value) : item,
                  ),
                }),
              )
            }
            onBlur={() => stopEdit()}
            onKeyDown={(event) => {
              if (event.key === 'Escape') {
                event.stopPropagation()
                stopEdit(true)
              }
              const command = event.metaKey || event.ctrlKey
              if (command && event.key === 'Enter') stopEdit()
              // nothing typed yet: undo takes back the object just drawn. While an input method
              // composes, the key is its own
              if (
                command &&
                !event.nativeEvent.isComposing &&
                !event.shiftKey &&
                event.key.toLowerCase() === 'z' &&
                editing?.drawn &&
                editing.before === current.current
              ) {
                event.preventDefault()
                event.stopPropagation()
                stopEdit()
                undoRedo(false)
              }
              // a topic of a mind map is typed in a row with the next: Enter ends it, Tab ends
              // it and starts a subtopic, and Shift+Enter is the new line
              const plain = !event.shiftKey && !event.altKey && !event.metaKey && !event.ctrlKey
              const ends = event.key === 'Enter' || event.key === 'Tab'
              // the Enter that takes a candidate of an input method is not one of these
              if (!ends || !plain || event.nativeEvent.isComposing || event.keyCode === 229) return
              if (!mindMapOf(live().shapes, editor.id)) return
              event.preventDefault()
              event.stopPropagation()
              if (event.repeat) return
              stopEdit()
              if (event.key === 'Tab') addTopic(false)
            }}
          />
        )}
        {selectedBox && (!editing || editing.drawn) && !preview && !present && (
          <div
            className="panel selection-tools chrome"
            role="toolbar"
            aria-label={t('selectionTools')}
            ref={selectionBar}
            style={barAt}
          >
            <button
              className="icon-button fill-button"
              type="button"
              data-tip={t('color')}
              data-opens="color"
              aria-label={t('color')}
              aria-pressed={panel === 'color'}
              disabled={allLocked}
              onClick={() => togglePanel('color')}
            >
              <span
                className={`color-chip${shownColor ? '' : ' color-none'}`}
                style={shownColor ? { backgroundColor: shownColor } : undefined}
              />
            </button>
            <QuickText
              shapes={selected}
              apply={(patch) => {
                applyStyle(patch)
                // the keys are the board's again, not the list's
                surface.current?.focus()
              }}
            />
            <span className="divider" />
            {selected.some((item) => item.type === 'arrow') &&
              (['straight', 'elbow', 'curved'] as const).map((route) => (
                <Button
                  size={FL_STACK}
                  key={route}
                  icon={ROUTE_ICONS[route]}
                  label={t(ROUTE_LABELS[route])}
                  pressed={selected.every(
                    (item) => item.type !== 'arrow' || (item.route ?? 'straight') === route,
                  )}
                  action={() => setRoute(route)}
                />
              ))}
            {pool && (
              <>
                <Button
                  size={FL_STACK}
                  icon="laneAdd"
                  label={t('laneAdd')}
                  action={() => changeLanes(true)}
                />
                <Button
                  size={FL_STACK}
                  icon="laneRemove"
                  label={t('laneRemove')}
                  action={() => changeLanes(false)}
                  disabled={poolLanes(shapes, pool).length < 2}
                />
              </>
            )}
            {marking && (
              <Button
                size={FL_STACK}
                icon="mindMarker"
                label={panelTitle.markers}
                opens="markers"
                action={() => togglePanel('markers')}
                pressed={panel === 'markers'}
              />
            )}
            {topicsPicked && (
              <>
                {topicOf && only && (
                  <>
                    <Button
                      size={FL_STACK}
                      icon="mindSubtopic"
                      label={t('menuAddSubtopic')}
                      action={() => void addTopic(false)}
                    />
                    <Button
                      size={FL_STACK}
                      icon="mindTopic"
                      label={t('menuAddTopic')}
                      action={() => void addTopic(true)}
                      disabled={only.id === topicOf.root}
                    />
                    <Button
                      size={FL_STACK}
                      icon="mindParent"
                      label={t('mindParent')}
                      action={() => void addParent()}
                      disabled={only.id === topicOf.root}
                    />
                    <Button
                      size={FL_STACK}
                      icon="mindRelationship"
                      label={t(tying ? 'mindRelationshipTo' : 'mindRelationship')}
                      action={() => setTying(tying ? undefined : { from: only.id, board })}
                      pressed={tying?.from === only.id}
                    />
                  </>
                )}
                <Button
                  size={FL_STACK}
                  icon="mindBoundary"
                  label={t('mindBoundary')}
                  action={() => addBoundary()}
                />
                <Button
                  size={FL_STACK}
                  icon="mindSummary"
                  label={t('mindSummary')}
                  action={() => addBoundary(t('mindSummaryName'))}
                />
                {topicOf && (
                  <Button
                    size={FL_STACK}
                    icon="structMap"
                    label={panelTitle.structure}
                    opens="structure"
                    action={() => togglePanel('structure')}
                    pressed={panel === 'structure'}
                  />
                )}
                {topicOf && (
                  <Button
                    size={FL_STACK}
                    icon="structTree"
                    label={panelTitle.outline}
                    opens="outline"
                    action={() => togglePanel('outline')}
                    pressed={panel === 'outline'}
                  />
                )}
              </>
            )}
            <Button
              size={FL_STACK}
              icon="stylePanel"
              label={panelTitle.style}
              opens="style"
              action={() => togglePanel('style')}
              pressed={panel === 'style'}
              disabled={!styleable(selected)}
            />
            <Button
              size={FL_STACK}
              icon="link"
              label={panelTitle.link}
              opens="link"
              action={() => {
                setLinkSource(undefined)
                togglePanel('link')
              }}
              pressed={panel === 'link'}
              disabled={allLocked}
            />
            <Button
              size={FL_STACK}
              icon="arrange"
              label={panelTitle.arrange}
              opens="arrange"
              action={() => togglePanel('arrange')}
              pressed={panel === 'arrange'}
            />
            <Button
              size={FL_STACK}
              icon={selected.every((item) => item.locked) ? 'unlock' : 'lock'}
              label={selected.every((item) => item.locked) ? t('unlock') : t('lock')}
              action={toggleLock}
            />
            <Button
              size={FL_STACK}
              icon="duplicate"
              label={t('duplicateSelection')}
              action={() => duplicate(copyScope())}
            />
            <Button
              size={FL_STACK}
              icon="delete"
              label={t('deleteSelection')}
              action={() => removeSelection()}
            />
          </div>
        )}
        {menu && !present && (
          <ContextMenu
            key={`${menu.at.x},${menu.at.y}`}
            at={menu.at}
            sections={menuSections}
            label={t('menuLabel')}
            close={closeMenu}
          />
        )}
        {panel && !present && (
          <section
            className={`panel popup popup-${panel} gs-controls gs-controls-side`}
            key={panel}
            aria-label={heading}
            ref={popupBox}
            style={popupAt && { ...popupAt, right: 'auto', bottom: 'auto' }}
          >
            {/* only a panel that stays open is headed, over its close button; a menu is named by
                the button it hangs from, and a heading would say that name again */}
            {STAYS.has(panel) && (
              <div className="panel-heading">
                <strong>{heading}</strong>
                <Button
                  icon="close"
                  label={t('closePanel')}
                  size={FL_STACK}
                  action={() => setPanel(undefined)}
                />
              </div>
            )}
            {/* Find opens on its search box, with the filters under it. Comments is a list first:
                its box searches the comments only and takes no focus. It is there on an empty
                board too, so the panel looks the same before and after the first comment */}
            {listing && (
              <>
                <input
                  className="dlg-input"
                  type="search"
                  autoFocus={panel === 'find'}
                  aria-label={t('search')}
                  value={query}
                  placeholder={t('searchPlaceholder')}
                  onChange={(event) => setQuery(event.target.value)}
                />
                {panel === 'find' && (
                  <div className="find-scopes" role="group" aria-label={t('panelFind')}>
                    {findScopes.map(([key, label]) => (
                      <button
                        className="find-scope"
                        type="button"
                        key={key}
                        aria-pressed={scope === key}
                        onClick={() => setScope(key)}
                      >
                        {t(label)}
                      </button>
                    ))}
                  </div>
                )}
              </>
            )}
            {panel === 'pages' &&
              pages.map((page, index) => (
                <button
                  className="panel-row"
                  key={page.id}
                  aria-current={index === onPage ? 'page' : undefined}
                  onClick={() => {
                    showPage(page.id)
                    setPanel(undefined)
                  }}
                >
                  {pageName(page)}
                </button>
              ))}
            {panel === 'help' &&
              tools.map(([key, shortcut, name]) => (
                <button className="panel-row" key={key} onClick={() => chooseTool(key)}>
                  <Icon name={TOOL_ICON[key]} size={FL_STACK} />
                  {t(name)}
                  <kbd>{shortcut}</kbd>
                </button>
              ))}
            {panel === 'help' && (
              <div className="key-rows">
                {keyRows.map(([label, keys]) => (
                  <div className="key-row" key={label}>
                    {label}
                    <kbd>{keys}</kbd>
                  </div>
                ))}
              </div>
            )}
            {panel === 'color' && (
              <div className="option-row">
                {palette.map((color) => (
                  <button
                    className="color-chip"
                    key={color}
                    type="button"
                    style={{ backgroundColor: color }}
                    title={colorName(t, color)}
                    aria-label={colorName(t, color)}
                    aria-pressed={shownColor?.toLowerCase() === color}
                    onClick={() =>
                      commitShapes(
                        live().shapes.map((item) =>
                          selection.has(item.id) && !item.locked ? withColor(item, color) : item,
                        ),
                      )
                    }
                  />
                ))}
              </div>
            )}
            {listing &&
              (list.length ? (
                list.slice(0, 150).map((item) => (
                  <button
                    className="panel-row"
                    key={item.id}
                    onClick={() => {
                      const opened = revealed(live().shapes, item.id)
                      if (opened !== live().shapes) commitShapes(opened)
                      fit([opened.find((shape) => shape.id === item.id) ?? item])
                      setSelection(withGroups(opened, [item.id]))
                      if (item.type === 'lane') activeLane.current = item.id
                      setPanel(undefined)
                    }}
                  >
                    {objectName(item)}
                  </button>
                ))
              ) : (
                <p>
                  {t(
                    panel !== 'comments'
                      ? 'noMatches'
                      : hasComments
                        ? 'noCommentMatches'
                        : 'noComments',
                  )}
                </p>
              ))}
            {panel === 'templates' &&
              TEMPLATES.map(([kind, label]) => (
                <button className="panel-row" key={kind} onClick={() => addTemplate(kind)}>
                  <TemplatePicture className="row-picture" kind={kind} dark={darkBoard} />
                  {t(label)}
                </button>
              ))}
            {panel === 'shapes' &&
              SHAPE_SECTIONS.map((section) => (
                <div key={section.label} role="group" aria-label={t(section.label)}>
                  <h3 className="shape-section">{t(section.label)}</h3>
                  <div className="shape-grid">
                    {section.shapes.map((name) => (
                      <button
                        className="icon-button"
                        type="button"
                        key={name}
                        data-tip={t(LIBRARY[name].label)}
                        aria-label={t(LIBRARY[name].label)}
                        aria-pressed={tool === name}
                        onClick={() => chooseTool(name)}
                      >
                        <ShapeIcon name={name} />
                      </button>
                    ))}
                  </div>
                </div>
              ))}
            {panel === 'timer' && (
              <>
                <div className="timer-value">
                  {Math.floor(remaining / 60)}:{String(remaining % 60).padStart(2, '0')}
                </div>
                {[1, 5, 10].map((minutes) => (
                  <button
                    className="panel-row"
                    key={minutes}
                    onClick={() => {
                      setTimerDone(false)
                      setTimerEnd(Date.now() + minutes * 60000)
                    }}
                  >
                    <Icon name="timer" size={FL_STACK} />
                    {t('timerMinutes', { n: minutes })}
                  </button>
                ))}
                <button
                  className="panel-row"
                  onClick={() => {
                    setTimerEnd(undefined)
                    setRemaining(0)
                  }}
                >
                  <Icon name="timerReset" size={FL_STACK} />
                  {t('reset')}
                </button>
              </>
            )}
            {panel === 'map' && (
              <svg
                className="mini-map"
                viewBox={`${minimap.x - 32} ${minimap.y - 32} ${minimap.width + 64} ${minimap.height + 64}`}
                onClick={(event) => {
                  const matrix = event.currentTarget.getScreenCTM()
                  if (!matrix) return
                  const point = new DOMPoint(event.clientX, event.clientY).matrixTransform(
                    matrix.inverse(),
                  )
                  const middle = center()
                  setCamera({
                    ...camera,
                    x: middle.x - point.x * camera.zoom,
                    y: middle.y - point.y * camera.zoom,
                  })
                }}
              >
                {shapes.map((item) => (
                  <rect
                    key={item.id}
                    transform={turned(item)}
                    x={item.x}
                    y={item.y}
                    width={item.width}
                    height={item.height}
                    fill={darkBoard ? darkPageColor(item.color) : item.color}
                    stroke="var(--board-select)"
                    vectorEffect="non-scaling-stroke"
                  />
                ))}
                <rect
                  x={-camera.x / camera.zoom}
                  y={-camera.y / camera.zoom}
                  width={(surface.current?.clientWidth ?? 1) / camera.zoom}
                  height={(surface.current?.clientHeight ?? 1) / camera.zoom}
                  className="selection-box"
                />
              </svg>
            )}
            {panel === 'preferences' && (
              <>
                <label className="setting-row">
                  {t('grid')}
                  <Dropdown<Grid>
                    typeToPick
                    ariaLabel={t('grid')}
                    value={grid}
                    options={[
                      { value: 'dots', label: t('gridDots') },
                      { value: 'lines', label: t('gridLines') },
                      { value: 'none', label: t('gridNone') },
                    ]}
                    onPick={setGrid}
                  />
                </label>
                <label className="setting-row">
                  {t('snapToGrid')}
                  <input
                    type="checkbox"
                    checked={snap}
                    onChange={(event) => setSnap(event.target.checked)}
                  />
                </label>
                {/* the board's own line jumps, kept with the board: every line follows them */}
                <label className="setting-row">
                  {t('lineJumps')}
                  <Dropdown<JumpStyle | 'none'>
                    typeToPick
                    ariaLabel={t('lineJumps')}
                    value={page.lineJumps?.style ?? 'none'}
                    options={[
                      { value: 'none', label: t('jumpNone') },
                      ...(Object.keys(JUMP_GLYPHS) as JumpStyle[]).map((style) => ({
                        value: style,
                        label: JUMP_GLYPHS[style],
                        render: linePicture('jump', style),
                      })),
                    ]}
                    onPick={(style) =>
                      setLineJumps(
                        style === 'none'
                          ? undefined
                          : { ...page.lineJumps, style, hidden: undefined },
                      )
                    }
                  />
                </label>
                <label className="setting-row">
                  {t('showLineJumps')}
                  <input type="checkbox" checked={jumpsShown} onChange={toggleJumps} />
                </label>
                {page.lineJumps && (
                  <label className="setting-row">
                    {t('lineJumpsOn')}
                    <Dropdown
                      typeToPick
                      ariaLabel={t('lineJumpsOn')}
                      value={page.lineJumps.on ?? 'top'}
                      options={[
                        { value: 'top', label: t('jumpOnTop') },
                        { value: 'horizontal', label: t('jumpOnHorizontal') },
                        { value: 'vertical', label: t('jumpOnVertical') },
                      ]}
                      onPick={(on) => {
                        const { on: _on, ...rest } = page.lineJumps!
                        setLineJumps(
                          on === 'top' ? rest : { ...rest, on: on as 'horizontal' | 'vertical' },
                        )
                      }}
                    />
                  </label>
                )}
              </>
            )}
            {panel === 'style' && (
              <StylePanel shapes={selected} colors={palette} apply={applyStyle} />
            )}
            {panel === 'link' && (
              <LinkPanel
                key={linkAsked}
                subject={`${linkable.map((item) => item.id).join(' ')}|${linked?.id ?? ''}`}
                link={linked?.link}
                mixed={linkable.some((item) => item.link !== linked?.link)}
                pages={pages.map((item) => ({ id: item.id, label: pageName(item) }))}
                apply={(link) => arrange((items, ids) => withLink(items, ids, link))}
                open={openLink}
              />
            )}
            {panel === 'markers' && marking && (
              <MarkersPanel
                key={`${selected.map((shape) => shape.id).join(' ')}|${(selected[0].labels ?? []).join('\n')}`}
                marks={
                  new Set(
                    (selected[0].marks ?? []).filter((name) =>
                      selected.every((shape) => shape.marks?.includes(name)),
                    ),
                  )
                }
                labels={selected[0].labels ?? []}
                mark={setMark}
                label={setLabels}
                picture={
                  selected.length === 1 && takesPicture(selected[0])
                    ? {
                        has: Boolean(selected[0].picture),
                        choose: () => {
                          pictureFor.current = selected[0].id
                          importInput.current?.click()
                        },
                        remove: () => void setTopicPicture(selected[0].id),
                      }
                    : undefined
                }
              />
            )}
            {panel === 'structure' &&
              only &&
              STRUCTURES.map(([structure, label, icon]) => (
                <button
                  className="panel-row"
                  key={structure}
                  disabled={!topicOf}
                  aria-current={structureOf(shapes, only.id) === structure ? 'page' : undefined}
                  onClick={() => setStructure(structure)}
                >
                  <Icon name={icon} size={FL_STACK} />
                  {t(label)}
                </button>
              ))}
            {panel === 'structure' && only && (
              <div className="theme-row" role="group" aria-label={t('color')}>
                {MAP_THEME_NAMES.map((name) => (
                  <button
                    className="theme-pick"
                    key={name}
                    data-theme-name={name}
                    disabled={!topicOf}
                    aria-label={`${t('color')} ${MAP_THEME_NAMES.indexOf(name) + 1}`}
                    aria-pressed={themeOf(shapes, only.id) === name}
                    onClick={() => setTheme(name)}
                  >
                    {[MAP_THEMES[name].center, ...MAP_THEMES[name].branch.slice(0, 3)].map(
                      (colour, at) => (
                        <i key={at} style={{ background: colour }} />
                      ),
                    )}
                  </button>
                ))}
                {themes.map((theme, at) => (
                  <span className="theme-kept" key={at}>
                    <button
                      className="theme-pick"
                      data-theme-name={`kept-${at + 1}`}
                      disabled={!topicOf}
                      aria-label={`${t('color')} ${MAP_THEME_NAMES.length + at + 1}`}
                      aria-pressed={wearsTheme(shapes, only.id, theme)}
                      onClick={() => setTheme(theme)}
                    >
                      {[theme.center, ...theme.branch.slice(0, 3)].map((colour, part) => (
                        <i key={part} style={{ background: colour }} />
                      ))}
                    </button>
                    <button
                      className="theme-drop"
                      aria-label={t('linkRemove')}
                      title={t('linkRemove')}
                      onClick={() => keep(themes.filter((each) => each !== theme))}
                    >
                      <Icon name="close" size={10} />
                    </button>
                  </span>
                ))}
                {mapTheme &&
                  !themeOf(shapes, only.id) &&
                  !themes.some(
                    (theme) => sameTheme(theme, mapTheme) || wearsTheme(shapes, only.id, theme),
                  ) &&
                  themes.length < MAX_KEPT_THEMES && (
                    <button
                      className="theme-pick theme-keep"
                      aria-label={t('themeSave')}
                      title={t('themeSave')}
                      onClick={() => keep([...themes, mapTheme])}
                    >
                      +
                    </button>
                  )}
              </div>
            )}
            {panel === 'outline' && outline && (
              <OutlinePanel
                rows={outline}
                current={only?.id}
                focus={outlineFocus}
                label={t('panelOutline')}
                pick={(id) => {
                  const topic = live().shapes.find((shape) => shape.id === id)
                  if (!topic || (only?.id === id && selected.length === 1)) return
                  setSelection(new Set([id]))
                  showTopic(topic)
                }}
                write={(id, text) =>
                  commitShapes(
                    live().shapes.map((item) =>
                      item.id === id && !item.locked ? withText(item, text) : item,
                    ),
                  )
                }
                add={(id, sibling) => {
                  const made = withTopic(live().shapes, id, sibling, () => crypto.randomUUID())
                  if (made && made.shapes.length <= MAX_PAGE_OBJECTS)
                    outlineTo(made.topic, made.shapes)
                }}
                level={(id, up) => outlineTo(id, withLevel(live().shapes, id, up))}
                undo={undoRedo}
                fold={toggleFold}
                foldLabel={(folded) => t(folded ? 'menuExpandTopic' : 'menuCollapseTopic')}
                move={(id, to, where) =>
                  outlineTo(
                    id,
                    where === 'under'
                      ? withTopicUnder(live().shapes, id, to)
                      : withTopicBeside(live().shapes, id, to, where === 'after'),
                  )
                }
                remove={(id, next) => {
                  const maps = withoutBranches(live().shapes, new Set([id]))
                  if (maps) outlineTo(next, removeWithPools(maps.shapes, maps.rest))
                }}
              />
            )}
            {panel === 'arrange' && (
              <>
                <div className="arrange-grid" role="group" aria-label={t('alignHeading')}>
                  {(
                    [
                      ['left', 'alignLeft', 'objAlignLeft'],
                      ['center', 'alignCenter', 'objAlignCenter'],
                      ['right', 'alignRight', 'objAlignRight'],
                      ['top', 'alignTop', 'objAlignTop'],
                      ['middle', 'alignMiddle', 'objAlignMiddle'],
                      ['bottom', 'alignBottom', 'objAlignBottom'],
                    ] as const
                  ).map(([edge, label, icon]) => (
                    <Button
                      size={FL_STACK}
                      key={edge}
                      icon={icon}
                      label={t(label)}
                      disabled={selection.size < 2}
                      action={() => arrange((items, ids) => align(items, ids, edge as Align))}
                    />
                  ))}
                  <Button
                    size={FL_STACK}
                    icon="distributeH"
                    label={t('distributeH')}
                    disabled={selection.size < 3}
                    action={() => arrange((items, ids) => distribute(items, ids, 'horizontal'))}
                  />
                  <Button
                    size={FL_STACK}
                    icon="distributeV"
                    label={t('distributeV')}
                    disabled={selection.size < 3}
                    action={() => arrange((items, ids) => distribute(items, ids, 'vertical'))}
                  />
                  <Button
                    size={FL_STACK}
                    icon="rotateLeft"
                    label={t('rotateLeft')}
                    disabled={!turnable(selected)}
                    action={() => turn(-90)}
                    keys="Shift+Alt+Left"
                  />
                  <Button
                    size={FL_STACK}
                    icon="rotateRight"
                    label={t('rotateRight')}
                    disabled={!turnable(selected)}
                    action={() => turn(90)}
                    keys="Shift+Alt+Right"
                  />
                </div>
                {placed && movable && (
                  <div className="setting-row measure-row">
                    {measure('X', placed.x, (x) => place({ op: 'move', x, y: placed.y }))}
                    {measure('Y', placed.y, (y) => place({ op: 'move', x: placed.x, y }))}
                  </div>
                )}
                {placed && sizable && (
                  <div className="setting-row measure-row">
                    {measure(
                      t('boxWidth'),
                      placed.width,
                      (width) => place({ op: 'resize', width, height: placed.height }),
                      1,
                    )}
                    {measure(
                      t('boxHeight'),
                      placed.height,
                      (height) => place({ op: 'resize', width: placed.width, height }),
                      1,
                    )}
                  </div>
                )}
                {angled && (
                  <label className="setting-row">
                    {t('rotation')}
                    <NumberSpin>
                      <input
                        type="number"
                        min={-360}
                        max={360}
                        value={Math.round(turnOf(angled) * 10) / 10}
                        onChange={(event) => {
                          const angle = Number(event.target.value)
                          if (event.target.value.trim() === '' || !(Math.abs(angle) <= 360)) return
                          arrange((items, ids) =>
                            items.map((item) =>
                              ids.has(item.id) && !item.locked ? withTurn(item, angle) : item,
                            ),
                          )
                        }}
                      />
                    </NumberSpin>
                  </label>
                )}
                {(
                  [
                    ['front', 'bringToFront', 'Shift+Cmd+]'],
                    ['forward', 'bringForward', 'Cmd+]'],
                    ['backward', 'sendBackward', 'Cmd+['],
                    ['back', 'sendToBack', 'Shift+Cmd+['],
                  ] as const
                ).map(([layer, key, shortcut]) => (
                  <button
                    className="panel-row"
                    key={layer}
                    disabled={!selection.size}
                    onClick={() => arrange((items, ids) => reorder(items, ids, layer))}
                  >
                    <Icon name={LAYER_ICONS[layer]} size={FL_STACK} />
                    {t(key)}
                    <kbd>{chord(shortcut)}</kbd>
                  </button>
                ))}
                <button
                  className="panel-row"
                  disabled={selection.size < 2}
                  onClick={() => arrange((items, ids) => group(items, ids, crypto.randomUUID()))}
                >
                  <Icon name="arrangeGroup" size={FL_STACK} />
                  {t('group')}
                  <kbd>{chord('Cmd+G')}</kbd>
                </button>
                <button
                  className="panel-row"
                  disabled={!selected.some((item) => item.group)}
                  onClick={() => arrange(ungroup)}
                >
                  <Icon name="arrangeUngroup" size={FL_STACK} />
                  {t('ungroup')}
                  <kbd>{chord('Shift+Cmd+G')}</kbd>
                </button>
                <button className="panel-row" disabled={!selection.size} onClick={toggleLock}>
                  <Icon
                    name={selected.every((item) => item.locked) ? 'unlock' : 'lock'}
                    size={FL_STACK}
                  />
                  {selected.every((item) => item.locked) ? t('unlock') : t('lock')}
                  <kbd>{chord('Shift+Cmd+L')}</kbd>
                </button>
                {(
                  [
                    [undefined, 'relayout', 'relayout'],
                    ['down', 'relayoutDown', 'relayoutDown'],
                    ['right', 'relayoutRight', 'relayoutRight'],
                  ] as const
                ).map(([direction, key, icon]) => (
                  <button
                    className="panel-row"
                    key={key}
                    disabled={!page.shapes.some((s) => s.type === 'arrow' && s.from && s.to)}
                    onClick={() => tidy(direction)}
                  >
                    <Icon name={icon} size={FL_STACK} />
                    {t(key)}
                  </button>
                ))}
              </>
            )}
            {panel === 'export' && (
              <>
                <label className="setting-row">
                  {t('exportSelected')}
                  <input
                    type="checkbox"
                    checked={onlySelected && selection.size > 0}
                    disabled={!selection.size}
                    onChange={(event) => setOnlySelected(event.target.checked)}
                  />
                </label>
                <button className="panel-row" onClick={() => void exportBoard('png')}>
                  <Icon name="picture" size={FL_STACK} />
                  {t('exportPng')}
                </button>
                <button className="panel-row" onClick={() => void exportBoard('svg')}>
                  <Icon name="shapes" size={FL_STACK} />
                  {t('exportSvg')}
                </button>
                <button className="panel-row" onClick={() => void exportBoard('pdf')}>
                  <Icon name="pdfPage" size={FL_STACK} />
                  {t('exportPdf')}
                </button>
                <button className="panel-row" onClick={() => void exportVisio()}>
                  <Icon name="smartArtLayout" size={FL_STACK} />
                  {t('exportVisio')}
                </button>
                <button className="panel-row" onClick={exportXmind}>
                  <Icon name="structMap" size={FL_STACK} />
                  {t('exportXmind')}
                </button>
                <button className="panel-row" onClick={() => exportTable('csv')}>
                  <Icon name="table" size={FL_STACK} />
                  {t('exportTable')}
                </button>
                <button className="panel-row" onClick={() => exportTable('clipboard')}>
                  <Icon name="copy" size={FL_STACK} />
                  {t('copyTable')}
                </button>
                {initial.insertTargets && (
                  <>
                    <button className="panel-row" onClick={() => void insertBoard('docs')}>
                      <Icon name="textFromFile" size={FL_STACK} />
                      {t('insertDocs')}
                    </button>
                    <button className="panel-row" onClick={() => void insertBoard('slides')}>
                      <Icon name="slidePage" size={FL_STACK} />
                      {t('insertSlides')}
                    </button>
                  </>
                )}
              </>
            )}
            {panel === 'more' && (
              <>
                <button
                  className="panel-row"
                  onClick={() => {
                    setPanel(undefined)
                    void save(true)
                  }}
                >
                  <Icon name="save" size={FL_STACK} />
                  {t('saveAs')}
                </button>
                <button className="panel-row" onClick={() => togglePanel('timer')}>
                  <Icon name="timer" size={FL_STACK} />
                  {t('panelTimer')}
                </button>
                <button
                  className="panel-row"
                  onClick={() => {
                    setPanel(undefined)
                    diagramInput.current?.click()
                  }}
                >
                  <Icon name="diagramImport" size={FL_STACK} />
                  {t('importDiagram')}
                </button>
                <button
                  className="panel-row"
                  onClick={() => {
                    setPanel(undefined)
                    tableInput.current?.click()
                  }}
                >
                  <Icon name="textToTable" size={FL_STACK} />
                  {t('importTable')}
                </button>
              </>
            )}
          </section>
        )}
        {dragging && <div className="drop-hint">{t('dropImages')}</div>}
        {error && (
          <div className="panel error-banner" role="alert">
            {error}
            <Button icon="close" size={FL_STACK} label={t('dismiss')} action={() => setError('')} />
          </div>
        )}
        {timerDone && !error && (
          <div className="panel error-banner notice" role="alert">
            {t('timerDone')}
            <Button
              icon="close"
              size={FL_STACK}
              label={t('dismiss')}
              action={() => setTimerDone(false)}
            />
          </div>
        )}
        {!error && !timerDone && leftOut > 0 && (
          <div className="panel error-banner notice" role="status">
            {t('xmindLeftOut', { n: leftOut })}
            <Button
              icon="close"
              size={FL_STACK}
              label={t('dismiss')}
              action={() => setLeftOut(0)}
            />
          </div>
        )}
        {!error && !timerDone && !leftOut && importNotes.length > 0 && (
          <div className="panel error-banner notice" role="status">
            {importNotes[0].kind === 'mindMap'
              ? t('mindMapLeftOut', { n: importNotes[0].count })
              : t('visioSimplified', {
                  details: importNotes
                    .map((note) => t(VISIO_NOTE[note.kind], { n: note.count }))
                    .join(t('visioNoteSeparator')),
                })}
            <Button
              icon="close"
              size={FL_STACK}
              label={t('dismiss')}
              action={() => setImportNotes([])}
            />
          </div>
        )}
      </div>
      {api.ai && (
        <AiPanel
          api={api.ai}
          lang={lang}
          open={aiSidebarEnabled && aiOpen && !present}
          hasModelSettings={Boolean(initial.aiModelSettings)}
          board={aiBoard}
          page={pageId}
          selection={selection}
          asked={aiAsked}
          generatePicture={initial.aiPictures ? api.generatePicture : undefined}
          view={aiView}
          onClose={() => setAiOpen(false)}
          onInsert={insertAiReply}
          whenFree={whenFree}
          replyState={replyState}
          onUndo={undoReply}
          onRedo={redoReply}
        />
      )}

      {!present && (
        <PageTabs
          pages={pages}
          shown={page.id}
          nameOf={pageName}
          t={t}
          onShow={showPage}
          onAdd={addPage}
          onRename={renamePage}
          onDuplicate={duplicatePage}
          onRemove={removePage}
          onMove={movePage}
        />
      )}
      <footer className="board-status chrome">
        <div className="status-left">
          <span className="status-item">{t('statusObjects', { n: page.shapes.length })}</span>
          {selection.size > 0 && (
            <span className="status-item">{t('statusSelected', { n: selection.size })}</span>
          )}
          <span className="tool-hint">
            {tying
              ? t('mindRelationshipTo')
              : tool === 'select'
                ? t('hintSelect')
                : tool === 'hand'
                  ? t('hintHand')
                  : t('hintDraw')}
          </span>
        </div>
        <div className="bottom-tools">
          <div className="view-tools" role="toolbar" aria-label={t('boardNav')}>
            {/* the grid is part of how the board is viewed (where Miro and Freeform keep it):
                one button at the bar's outer end, and everything about the grid, its look and
                snapping to it, in the panel it opens */}
            <Button
              icon="viewGridlines"
              label={panelTitle.preferences}
              opens="preferences"
              action={() => togglePanel('preferences')}
              pressed={panel === 'preferences'}
            />
            <Button
              icon="viewDarkPage"
              label={t('darkMode')}
              pressed={darkBoard}
              action={toggleDarkBoard}
            />
            <span className="divider" />
            <Button
              icon="search"
              label={panelTitle.find}
              opens="find"
              action={() => togglePanel('find')}
              pressed={panel === 'find'}
            />
            <Button
              icon="map"
              label={panelTitle.map}
              opens="map"
              action={() => togglePanel('map')}
              pressed={panel === 'map'}
            />
            {pages.length > 1 && (
              <>
                <span className="divider" />
                <button
                  className="zoom-label page-label"
                  type="button"
                  data-tip={panelTitle.pages}
                  data-opens="pages"
                  aria-label={panelTitle.pages}
                  aria-expanded={panel === 'pages'}
                  onClick={() => togglePanel('pages')}
                >
                  {onPage + 1} / {pages.length}
                </button>
              </>
            )}
          </div>
          <span className="divider" />
          <div className="zoom-tools" role="toolbar" aria-label={t('zoom')}>
            <Button icon="fit" label={t('fitScreen')} action={() => fit()} />
            <span className="divider" />
            <Button size={12} icon="zoomOut" label={t('zoomOut')} action={() => zoom(1 / 1.2)} />
            <input
              className="zoom-slider"
              type="range"
              min={0}
              max={100}
              aria-label={t('zoom')}
              value={zoomStep(camera.zoom)}
              style={{ '--zoom-pct': `${zoomStep(camera.zoom)}%` } as CSSProperties}
              onChange={(event) => {
                const next = stepZoom(Number(event.target.value))
                setCamera((last) => zoomAt(last, center(), next))
              }}
            />
            <Button size={12} icon="zoomIn" label={t('zoomIn')} action={() => zoom(1.2)} />
            <button
              className="zoom-label"
              data-tip={t('resetZoom')}
              onClick={() => setCamera((last) => zoomAt(last, center(), 1))}
            >
              {Math.round(camera.zoom * 100)}%
            </button>
            <span className="divider" />
            <Button
              icon="help"
              label={panelTitle.help}
              opens="help"
              action={() => togglePanel('help')}
              pressed={panel === 'help'}
            />
          </div>
        </div>
      </footer>
      <input
        type="file"
        hidden
        ref={diagramInput}
        accept={DIAGRAM_ACCEPT}
        onChange={(event) => {
          const file = event.currentTarget.files?.[0]
          if (file) void insertFile(file)
          event.currentTarget.value = ''
        }}
      />
      <input
        type="file"
        hidden
        ref={tableInput}
        accept={TABLE_ACCEPT}
        onChange={(event) => {
          const file = event.currentTarget.files?.[0]
          if (file) void insertTable(file)
          event.currentTarget.value = ''
        }}
      />
      {tableData && (
        <TableDataDialog
          key={tableData.id}
          table={tableData.table}
          shapes={page.shapes}
          dark={darkBoard}
          pasted={tableData.pasted !== undefined}
          onInsert={insertTableShapes}
          onUpdate={(next) => {
            tableDone()
            commitShapes(next)
          }}
          onText={() => {
            tableDone()
            if (tableData.pasted) pasteText(tableData.pasted, true)
          }}
          onClose={tableDone}
        />
      )}
      <input
        type="file"
        hidden
        ref={importInput}
        accept="image/png,image/jpeg,image/gif,image/webp"
        onChange={(event) => {
          const file = event.currentTarget.files?.[0]
          const topic = pictureFor.current
          pictureFor.current = undefined
          if (file) void (topic ? setTopicPicture(topic, file) : insertImage(file))
          event.currentTarget.value = ''
        }}
      />
    </main>
  )
}
