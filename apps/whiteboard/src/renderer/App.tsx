import { WHITEBOARD_NAME } from '../shared/name'
import {
  useCallback,
  useEffect,
  useRef,
  useState,
  type PointerEvent as ReactPointerEvent,
} from 'react'
import {
  GensparkMark,
  aiPanelInitiallyOpen,
  rememberAiPanelOpen,
  useAiPanelPrefs,
  useAiSidebarEnabled,
} from '@genoffice/ui'
import { type Board, type Point, type Shape } from '../shared/board'
import type { Snapshot, WhiteboardApi } from '../shared/api'
import {
  bounds,
  boxBetween,
  fitTo,
  overlaps,
  worldPoint,
  zoomAt,
  type Box,
  type Camera,
} from './geometry'
import { Icon, type IconName } from './icons'
import { ShapeView } from './ShapeView'
import { AiPanel } from './ai/AiPanel'
import { makeReplyShapes, type BoardReply } from './ai/board-assistant'

const tools = [
  ['select', 'V', 'Select', '选择'],
  ['hand', 'H', 'Pan', '平移'],
  ['note', 'N', 'Sticky note', '便签'],
  ['text', 'T', 'Text', '文本'],
  ['rectangle', 'R', 'Rectangle', '矩形'],
  ['ellipse', 'O', 'Ellipse', '椭圆'],
  ['arrow', 'A', 'Arrow', '箭头'],
  ['pen', 'P', 'Draw', '画笔'],
  ['eraser', 'E', 'Eraser', '橡皮擦'],
  ['frame', 'F', 'Frame', '画框'],
  ['comment', 'C', 'Comment', '评论'],
] as const
type Tool = (typeof tools)[number][0] | 'diamond'
type Panel =
  | 'commands'
  | 'objects'
  | 'comments'
  | 'find'
  | 'frames'
  | 'map'
  | 'timer'
  | 'templates'
  | 'shapes'
  | 'preferences'
  | 'export'
  | 'more'
  | 'help'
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
const resetCamera: Camera = { x: 0, y: 0, zoom: 1 }

interface Gesture {
  pointer: number
  start: Point
  screen: Point
  camera: Camera
  before: Board
  selected: Set<string>
  kind: 'pan' | 'move' | 'resize' | 'marquee' | 'erase' | 'draw'
  tool: Tool
  id: string
  points: Point[]
  next?: Shape[]
  hit?: Shape
}

interface Edit {
  target: string
  before: Board
}

function newShape(tool: Tool, id: string, start: Point, end: Point, points: Point[]): Shape {
  if (tool === 'arrow' || tool === 'pen') {
    const path = tool === 'arrow' ? [start, end] : points
    const rectangle = bounds(path.map((p) => ({ ...p, width: 1, height: 1 })))
    return {
      ...rectangle,
      id,
      type: tool,
      color: '#253247',
      points: path.map((p) => ({ x: p.x - rectangle.x, y: p.y - rectangle.y })),
    }
  }
  const type = tool === 'select' || tool === 'hand' || tool === 'eraser' ? 'rectangle' : tool
  const isClick = Math.hypot(start.x - end.x, start.y - end.y) < 5
  const width = type === 'frame' ? 500 : type === 'note' ? 180 : type === 'text' ? 270 : 150
  const height = type === 'frame' ? 300 : type === 'note' ? 150 : type === 'text' ? 55 : 100
  return {
    ...(isClick ? { ...start, width, height } : boxBetween(start, end)),
    id,
    type,
    color: type === 'note' ? palette[0] : type === 'comment' ? palette[2] : '#ffffff',
    text: '',
  }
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
}: {
  icon: IconName
  label: string
  action(): void
  pressed?: boolean
  disabled?: boolean
}) {
  return (
    <button
      className="icon-button"
      type="button"
      title={label}
      aria-label={label}
      onClick={action}
      aria-pressed={pressed}
      disabled={disabled}
    >
      <Icon name={icon} />
    </button>
  )
}

export function App({ initial, api }: { initial: Snapshot; api: WhiteboardApi }) {
  const zh = initial.language.startsWith('zh')
  const t = (en: string, cn: string) => (zh ? cn : en)
  const [board, setBoard] = useState(initial.board)
  const current = useRef(initial.board)
  const saved = useRef(initial.board)
  const [hasSaved, setHasSaved] = useState(Boolean(initial.path))
  const dirty = saved.current !== board
  const undo = useRef<Board[]>([])
  const redo = useRef<Board[]>([])
  const [tool, setTool] = useState<Tool>('select')
  const [camera, setCamera] = useState(resetCamera)
  const [selection, setSelection] = useState(new Set<string>())
  const [preview, setPreview] = useState<Shape[] | null>(null)
  const [marquee, setMarquee] = useState<Box>()
  const [editing, setEditing] = useState<Edit>()
  const [panel, setPanel] = useState<Panel>()
  const [aiOpen, setAiOpen] = useState(() => aiPanelInitiallyOpen('whiteboard.showAi'))
  const aiSidebarEnabled = useAiSidebarEnabled(setAiOpen)
  const { side: aiSide } = useAiPanelPrefs()
  useEffect(() => rememberAiPanelOpen('whiteboard.showAi', aiOpen), [aiOpen])
  const [query, setQuery] = useState('')
  const [grid, setGrid] = useState<Grid>('dots')
  const [snap, setSnap] = useState(false)
  const [space, setSpace] = useState(false)
  const [present, setPresent] = useState(false)
  const [timerEnd, setTimerEnd] = useState<number>()
  const [remaining, setRemaining] = useState(0)
  const [error, setError] = useState('')
  const [dragging, setDragging] = useState(false)
  const [, refreshStatus] = useState(0)
  const surface = useRef<SVGSVGElement>(null)
  const scene = useRef<SVGGElement>(null)
  const importInput = useRef<HTMLInputElement>(null)
  const gesture = useRef<Gesture | undefined>(undefined)
  const clipboard = useRef<Shape[]>([])
  const lastClick = useRef<{ id: string; time: number; point: Point } | undefined>(undefined)
  const sentTitle = useRef<Board | undefined>(undefined)
  const sentForSave = useRef<Board | undefined>(undefined)
  const activeSave = useRef<Promise<void> | undefined>(undefined)
  const shapes = preview ?? board.shapes
  const selected = shapes.filter((shape) => selection.has(shape.id))
  const editor = editing && shapes.find((shape) => shape.id === editing.target && 'text' in shape)
  const selectedBox = selected.length ? bounds(selected) : undefined
  const screenPoint = (x: number, y: number) => {
    const rect = surface.current?.getBoundingClientRect()
    return { x: x - (rect?.left ?? 0), y: y - (rect?.top ?? 0) }
  }
  const center = () => ({
    x: (surface.current?.clientWidth ?? 0) / 2,
    y: (surface.current?.clientHeight ?? 0) / 2,
  })

  function update(next: Board) {
    if (next === current.current) return
    current.current = next
    setBoard(next)
    api.update(next)
  }

  function history(before: Board) {
    undo.current = [...undo.current.slice(-79), before]
    redo.current = []
  }

  function commit(next: Board) {
    history(current.current)
    update(next)
  }

  function insertAiReply(reply: BoardReply): boolean {
    const boardBounds = bounds(current.current.shapes)
    const origin = current.current.shapes.length
      ? { x: boardBounds.x + boardBounds.width + 72, y: boardBounds.y }
      : worldPoint(center(), camera)
    const generated = makeReplyShapes(reply, origin, () => crypto.randomUUID())
    if (!generated.length || current.current.shapes.length + generated.length > 5000) {
      setError(
        t(
          'The generated objects could not fit on this board.',
          '生成的对象无法加入白板，白板最多可容纳 5,000 个对象。',
        ),
      )
      return false
    }
    commitShapes([...current.current.shapes, ...generated])
    setSelection(new Set(generated.map((item) => item.id)))
    const svg = surface.current
    if (svg) {
      const reserved = Math.min(aiSide === 'left' ? 421 : 370, svg.clientWidth / 2)
      const next = fitTo(bounds(generated), svg.clientWidth - reserved, svg.clientHeight)
      setCamera({ ...next, x: next.x + (aiSide === 'left' ? reserved : 0) })
    }
    return true
  }

  function commitShapes(next: Shape[]) {
    if (next.length > 5000) {
      setError(t('This board can hold up to 5,000 objects.', '每个白板最多可包含 5,000 个对象。'))
      return
    }
    commit({ ...current.current, shapes: next })
  }

  function undoRedo(forward: boolean) {
    const source = forward ? redo.current : undo.current
    const target = forward ? undo.current : redo.current
    const next = source.pop()
    if (!next) return
    target.push(current.current)
    setSelection(new Set())
    update(next)
  }

  function startEdit(shape: Shape) {
    if ('text' in shape) setEditing({ target: shape.id, before: current.current })
  }

  function stopEdit(cancel = false) {
    if (!editing) return
    if (cancel) update(editing.before)
    else if (editing.before !== current.current) {
      history(editing.before)
      refreshStatus((v) => v + 1)
    }
    setEditing(undefined)
  }

  const save = useCallback(
    (copy = false) => {
      if (activeSave.current) return activeSave.current
      const snapshot = current.current
      sentForSave.current = snapshot
      activeSave.current = api
        .save(copy)
        .then((success) => {
          if (success) {
            saved.current = snapshot
            setHasSaved(true)
            refreshStatus((v) => v + 1)
          }
        })
        .catch((reason: unknown) => setError(String(reason)))
        .finally(() => {
          sentForSave.current = undefined
          activeSave.current = undefined
        })
      return activeSave.current
    },
    [api],
  )

  useEffect(() => {
    const unregisterSave = api.onSaveRequested((copy) => void save(copy))
    const unregisterSaved = api.onSaved(() => {
      saved.current = sentForSave.current ?? current.current
      setHasSaved(true)
      refreshStatus((v) => v + 1)
    })
    return () => {
      unregisterSave()
      unregisterSaved()
    }
  }, [api, save])

  useEffect(() => {
    if (!timerEnd) return
    const tick = () => setRemaining(Math.max(0, Math.ceil((timerEnd - Date.now()) / 1000)))
    tick()
    const interval = window.setInterval(tick, 250)
    return () => window.clearInterval(interval)
  }, [timerEnd])

  function zoom(factor: number) {
    const point = center()
    setCamera((last) => zoomAt(last, point, last.zoom * factor))
  }

  function fit(items = current.current.shapes) {
    const svg = surface.current
    if (!svg) return
    setCamera(items.length ? fitTo(bounds(items), svg.clientWidth, svg.clientHeight) : resetCamera)
  }

  useEffect(() => {
    if (initial.board.shapes.length) fit(initial.board.shapes)
    const svg = surface.current
    if (!svg) return
    const wheel = (event: WheelEvent) => {
      event.preventDefault()
      if (event.shiftKey && !event.ctrlKey && !event.metaKey) {
        setCamera((last) => ({ ...last, x: last.x - (event.deltaX || event.deltaY) }))
      } else {
        const point = screenPoint(event.clientX, event.clientY)
        setCamera((last) => zoomAt(last, point, last.zoom * Math.exp(-event.deltaY * 0.0015)))
      }
    }
    const release = () => setSpace(false)
    svg.addEventListener('wheel', wheel, { passive: false })
    window.addEventListener('blur', release)
    return () => {
      svg.removeEventListener('wheel', wheel)
      window.removeEventListener('blur', release)
    }
  }, [initial.board.shapes])

  function chooseTool(next: Tool) {
    setPanel(undefined)
    setTool(next)
  }

  function togglePanel(next: Panel) {
    setQuery('')
    setPanel((last) => (last === next ? undefined : next))
  }

  function removeSelection() {
    if (!selection.size) return
    commitShapes(current.current.shapes.filter((shape) => !selection.has(shape.id)))
    setSelection(new Set())
  }

  function duplicate(items: Shape[]) {
    if (!items.length) return
    const copies = items.map((shape) => ({
      ...shape,
      id: crypto.randomUUID(),
      x: shape.x + 24,
      y: shape.y + 24,
    }))
    commitShapes([...current.current.shapes, ...copies])
    setSelection(new Set(copies.map((shape) => shape.id)))
  }

  async function insertImage(file: File, location = worldPoint(center(), camera)) {
    try {
      if (!/^image\/(png|jpeg|gif|webp)$/.test(file.type) || file.size > 8 * 1024 * 1024) {
        throw new Error(
          t(
            'Choose a PNG, JPEG, GIF or WebP image under 8 MB.',
            '请选择小于 8 MB 的 PNG、JPEG、GIF 或 WebP 图片。',
          ),
        )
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
      commitShapes([...current.current.shapes, shape])
      setSelection(new Set([shape.id]))
      chooseTool('select')
    } catch (reason) {
      setError(String(reason))
    }
  }

  useEffect(() => {
    const paste = (event: ClipboardEvent) => {
      if (
        event.target instanceof HTMLElement &&
        event.target.closest('input,textarea,[contenteditable]')
      )
        return
      const file = Array.from(event.clipboardData?.files ?? []).find((item) =>
        item.type.startsWith('image/'),
      )
      if (file) {
        event.preventDefault()
        void insertImage(file)
        return
      }
      const text = event.clipboardData?.getData('text/plain')
      if (
        clipboard.current.length &&
        (!text ||
          text === clipboard.current.map((item) => ('text' in item ? item.text : '')).join('\n'))
      ) {
        event.preventDefault()
        duplicate(clipboard.current)
      } else if (text) {
        event.preventDefault()
        const at = worldPoint(center(), camera)
        const shape = {
          ...newShape('text', crypto.randomUUID(), at, at, []),
          text: text.slice(0, 20000),
        } as Shape
        commitShapes([...current.current.shapes, shape])
        setSelection(new Set([shape.id]))
      }
    }
    const keyDown = (event: KeyboardEvent) => {
      const editingInput =
        event.target instanceof HTMLElement &&
        event.target.closest('input,textarea,select,[contenteditable]')
      const key = event.key.toLowerCase()
      const primary = event.ctrlKey || event.metaKey
      if (primary && key === 's') {
        event.preventDefault()
        void save(event.shiftKey)
        return
      }
      if (event.key === 'Escape') {
        if (event.defaultPrevented) return
        setPanel(undefined)
        setPresent(false)
        if (event.target instanceof Element && event.target.closest('.whiteboard-ai')) {
          setAiOpen(false)
        }
        return
      }
      if (
        editingInput ||
        present ||
        (event.target instanceof HTMLElement && event.target.closest('button') && key === ' ')
      )
        return
      if (key === ' ') {
        event.preventDefault()
        setSpace(true)
        return
      }
      if (primary) {
        if (key === 'z' || key === 'y') undoRedo(event.shiftKey || key === 'y')
        else if (key === 'f' || key === 'k') togglePanel(key === 'f' ? 'find' : 'commands')
        else if (key === 'a') setSelection(new Set(current.current.shapes.map((item) => item.id)))
        else if (key === 'd') duplicate(selected)
        else if (key === 'c' || key === 'x') {
          if (!selected.length) return
          clipboard.current = selected
          void navigator.clipboard
            .writeText(selected.map((item) => ('text' in item ? item.text : '')).join('\n'))
            .catch(() => {})
          if (key === 'x') removeSelection()
        } else return
        event.preventDefault()
        return
      }
      if (event.altKey) return
      if (key === 'delete' || key === 'backspace') {
        event.preventDefault()
        removeSelection()
        return
      }
      if (key === 'enter' && selected.length === 1) {
        startEdit(selected[0])
        return
      }
      if (key.startsWith('arrow') && selected.length) {
        event.preventDefault()
        const amount = event.shiftKey ? 10 : 1
        const x = key === 'arrowleft' ? -amount : key === 'arrowright' ? amount : 0
        const y = key === 'arrowup' ? -amount : key === 'arrowdown' ? amount : 0
        commitShapes(
          current.current.shapes.map((item) =>
            selection.has(item.id) ? { ...item, x: item.x + x, y: item.y + y } : item,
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
    window.addEventListener('paste', paste)
    window.addEventListener('keydown', keyDown)
    window.addEventListener('keyup', keyUp)
    return () => {
      window.removeEventListener('paste', paste)
      window.removeEventListener('keydown', keyDown)
      window.removeEventListener('keyup', keyUp)
    }
  })

  function pointerStart(event: ReactPointerEvent<SVGSVGElement>) {
    if (event.button > 1 || gesture.current) return
    const screen = screenPoint(event.clientX, event.clientY)
    const point = worldPoint(screen, camera)
    const target = event.target as Element
    const hit = current.current.shapes.find(
      (item) => item.id === target.closest('[data-shape]')?.getAttribute('data-shape'),
    )
    const pan = tool === 'hand' || space || event.button === 1 || present
    const kind = pan
      ? 'pan'
      : tool === 'eraser'
        ? 'erase'
        : tool !== 'select'
          ? 'draw'
          : target.hasAttribute('data-resize')
            ? 'resize'
            : hit
              ? 'move'
              : 'marquee'
    const additive = event.shiftKey || event.metaKey || event.ctrlKey
    const items = new Set(
      additive || kind === 'resize' || (hit && selection.has(hit.id)) ? selection : [],
    )
    if (kind === 'move' && hit) {
      if (additive && selected.some((item) => item.id === hit.id)) items.delete(hit.id)
      else items.add(hit.id)
      setSelection(items)
    }
    if (kind === 'marquee') setSelection(items)
    event.currentTarget.focus()
    event.currentTarget.setPointerCapture(event.pointerId)
    gesture.current = {
      pointer: event.pointerId,
      start: point,
      screen,
      camera,
      before: current.current,
      selected: items,
      kind,
      tool,
      id: crypto.randomUUID(),
      points: [point],
      hit,
    }
    if (kind === 'erase' && hit) {
      gesture.current.next = current.current.shapes.filter((item) => item.id !== hit.id)
      setPreview(gesture.current.next)
    }
  }

  function pointerMove(event: ReactPointerEvent<SVGSVGElement>) {
    const state = gesture.current
    if (!state || event.pointerId !== state.pointer) return
    const screen = screenPoint(event.clientX, event.clientY)
    const point = worldPoint(screen, state.camera)
    const snapToGrid = (value: number) => (snap ? Math.round(value / 24) * 24 : value)
    const dx = point.x - state.start.x
    const dy = point.y - state.start.y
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
      if (id) state.next = (state.next ?? state.before.shapes).filter((item) => item.id !== id)
    } else if (state.kind === 'draw') {
      if (!moved) return
      if (state.tool === 'pen' && state.points.length < 12000) state.points.push(point)
      const start = { x: snapToGrid(state.start.x), y: snapToGrid(state.start.y) }
      const end = { x: snapToGrid(point.x), y: snapToGrid(point.y) }
      state.next = [
        ...state.before.shapes,
        newShape(state.tool, state.id, start, end, state.points),
      ]
    } else if (moved || state.next) {
      state.next = state.before.shapes.map((item) => {
        if (!state.selected.has(item.id)) return item
        if (state.kind === 'move')
          return { ...item, x: snapToGrid(item.x + dx), y: snapToGrid(item.y + dy) }
        const width = Math.max(16, snapToGrid(item.width + dx))
        const height = Math.max(16, snapToGrid(item.height + dy))
        return 'points' in item
          ? {
              ...item,
              width,
              height,
              points: item.points.map((p) => ({
                x: (p.x * width) / item.width,
                y: (p.y * height) / item.height,
              })),
            }
          : { ...item, width, height }
      })
    }
    if (state.next) setPreview(state.next)
  }

  function pointerEnd(event: ReactPointerEvent<SVGSVGElement>, cancel = false) {
    const state = gesture.current
    if (!state || event.pointerId !== state.pointer) return
    const point = worldPoint(screenPoint(event.clientX, event.clientY), state.camera)
    gesture.current = undefined
    setPreview(null)
    setMarquee(undefined)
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

    if (
      state.kind === 'marquee' &&
      Math.hypot(state.start.x - point.x, state.start.y - point.y) * state.camera.zoom > 3
    ) {
      const rectangle = boxBetween(state.start, point)
      setSelection(
        new Set([
          ...state.selected,
          ...state.before.shapes
            .filter((item) => item.type !== 'frame' && overlaps(rectangle, item))
            .map((item) => item.id),
        ]),
      )
    }
    if (state.kind === 'draw') {
      const offset =
        snap && !state.next
          ? { x: Math.round(state.start.x / 24) * 24, y: Math.round(state.start.y / 24) * 24 }
          : state.start
      const created =
        state.next?.at(-1) ??
        newShape(state.tool, state.id, offset, offset, [
          offset,
          { x: offset.x + 1, y: offset.y + 1 },
        ])
      if (!state.next && state.tool === 'arrow') return
      if (current.current.shapes.length >= 5000) return
      commitShapes([...current.current.shapes, created])
      setSelection(new Set([created.id]))
      if (state.tool !== 'pen' && state.tool !== 'arrow') setTool('select')
      if (
        created.type === 'note' ||
        created.type === 'text' ||
        created.type === 'comment' ||
        created.type === 'frame'
      )
        startEdit(created)
    } else if (state.next) {
      commitShapes(state.next)
      if (state.kind === 'erase') setSelection(new Set())
    }
  }

  async function exportBoard(format: 'svg' | 'png') {
    if (!scene.current) return
    setPanel(undefined)
    const box = bounds(current.current.shapes)
    const width = Math.max(320, box.width + 64)
    const height = Math.max(200, box.height + 64)
    const svg = document.createElementNS('http://www.w3.org/2000/svg', 'svg')
    svg.setAttribute('viewBox', `${box.x - 32} ${box.y - 32} ${width} ${height}`)
    const scale = Math.min(1, 4096 / Math.max(width, height))
    svg.setAttribute('width', String(Math.ceil(width * scale)))
    svg.setAttribute('height', String(Math.ceil(height * scale)))
    const background = document.createElementNS(svg.namespaceURI!, 'rect')
    background.setAttribute('x', String(box.x - 32))
    background.setAttribute('y', String(box.y - 32))
    background.setAttribute('width', String(width))
    background.setAttribute('height', String(height))
    background.setAttribute('fill', 'white')
    svg.append(background, ...Array.from(scene.current.children, (node) => node.cloneNode(true)))
    const blob = new Blob([new XMLSerializer().serializeToString(svg)], { type: 'image/svg+xml' })
    const title = (current.current.title || WHITEBOARD_NAME).replace(/[\\/:*?"<>|]/g, '_')
    if (format === 'svg') {
      download(blob, `${title}.svg`)
      return
    }
    const url = URL.createObjectURL(blob)
    try {
      const image = await imageFromUrl(url)
      const canvas = document.createElement('canvas')
      canvas.width = image.width
      canvas.height = image.height
      const ctx = canvas.getContext('2d')
      if (!ctx) throw new Error('Canvas is unavailable.')
      ctx.drawImage(image, 0, 0)
      canvas.toBlob((png) => {
        if (png) download(png, `${title}.png`)
        else setError(t('Could not export PNG.', '无法导出 PNG。'))
      }, 'image/png')
    } catch (reason) {
      setError(String(reason))
    } finally {
      URL.revokeObjectURL(url)
    }
  }

  function template(kind: 'brainstorm' | 'kanban' | 'retro') {
    const point = worldPoint(center(), camera)
    const names =
      kind === 'kanban'
        ? [t('To do', '待办'), t('In progress', '进行中'), t('Done', '已完成')]
        : kind === 'retro'
          ? [
              t('What went well', '做得好的事'),
              t('What to improve', '可以改进的事'),
              t('Next actions', '下一步'),
            ]
          : [t('Ideas', '想法'), t('Questions', '问题'), t('Next steps', '下一步')]
    const items: Shape[] = []
    names.forEach((name, index) => {
      const x = point.x - 380 + index * 265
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
        color: [palette[0], palette[2], palette[3]][index],
        text: '',
      })
    })
    commitShapes([...current.current.shapes, ...items])
    setPanel(undefined)
    fit(items)
  }

  const objectName = (shape: Shape) =>
    ('text' in shape && shape.text) ||
    (shape.type === 'image'
      ? t('Image', '图片')
      : shape.type === 'diamond'
        ? t('Diamond', '菱形')
        : (tools.find((entry) => entry[0] === shape.type)?.[zh ? 3 : 2] ?? shape.type))
  const list = board.shapes.filter(
    (shape) =>
      (panel !== 'frames' || shape.type === 'frame') &&
      (panel !== 'comments' || shape.type === 'comment') &&
      objectName(shape).toLowerCase().includes(query.trim().toLowerCase()),
  )
  const minimap = bounds(shapes)
  const fullFit = () => {
    setPresent(!present)
    setPanel(undefined)
    fit(
      board.shapes.filter((item) => item.type === 'frame').length
        ? board.shapes.filter((item) => item.type === 'frame')
        : board.shapes,
    )
  }
  const commandRows = tools.filter((entry) =>
    `${entry[1]} ${entry[2]} ${entry[3]}`.toLowerCase().includes(query.toLowerCase()),
  )
  const panelTitle: Record<Panel, string> = {
    commands: t('Command palette', '命令面板'),
    objects: t('Board objects', '白板对象'),
    comments: t('Comments', '评论'),
    find: t('Find on board', '查找白板内容'),
    frames: t('Frames and navigation', '画框导航'),
    map: t('Minimap', '小地图'),
    timer: t('Timer', '计时器'),
    templates: t('Templates', '模板'),
    shapes: t('Shapes', '形状'),
    preferences: t('Grid and snapping', '网格与吸附'),
    export: t('Export board', '导出白板'),
    more: t('More tools', '更多工具'),
    help: t('Keyboard shortcuts', '键盘快捷键'),
  }
  return (
    <main className={`whiteboard${present ? ' presenting' : ''}`}>
      <header className="board-header">
        <div className="board-heading">
          <span className="board-brand">
            <Icon name="board" />
          </span>
          <div>
            <input
              aria-label={t('Board name', '白板名称')}
              maxLength={200}
              value={board.title}
              onFocus={() => {
                sentTitle.current = current.current
              }}
              onChange={(event) => update({ ...current.current, title: event.target.value })}
              onBlur={() => {
                if (sentTitle.current && sentTitle.current !== current.current) {
                  history(sentTitle.current)
                  refreshStatus((v) => v + 1)
                }
                sentTitle.current = undefined
              }}
              onKeyDown={(event) => {
                if (event.key === 'Enter') event.currentTarget.blur()
              }}
            />
            <span className="save-state" role="status">
              {dirty
                ? t('Unsaved changes', '有未保存的更改')
                : hasSaved
                  ? t('Saved locally', '已保存到本地')
                  : t('Not saved yet', '尚未保存')}
            </span>
          </div>
        </div>
        <div className="header-actions">
          <Button
            icon="command"
            label={panelTitle.commands}
            action={() => togglePanel('commands')}
          />
          <Button
            icon="settings"
            label={panelTitle.preferences}
            action={() => togglePanel('preferences')}
          />
          <Button icon="download" label={panelTitle.export} action={() => togglePanel('export')} />
          <Button icon="more" label={panelTitle.more} action={() => togglePanel('more')} />
          <button className="primary" onClick={() => void save()}>
            <Icon name="save" />
            {t('Save', '保存')}
          </button>
        </div>
      </header>
      <div
        className={`workspace grid-${grid}${dragging ? ' dragging' : ''}`}
        style={{
          backgroundSize: `${24 * camera.zoom}px ${24 * camera.zoom}px`,
          backgroundPosition: `${camera.x}px ${camera.y}px`,
        }}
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
          Array.from(event.dataTransfer.files).forEach(
            (file, index) =>
              void insertImage(file, { x: point.x + 24 * index, y: point.y + 24 * index }),
          )
        }}
      >
        <svg
          className={`canvas cursor-${space ? 'hand' : tool}`}
          ref={surface}
          tabIndex={0}
          aria-label={t('Whiteboard canvas', '白板画布')}
          onPointerDown={pointerStart}
          onPointerMove={pointerMove}
          onPointerUp={(event) => pointerEnd(event)}
          onPointerCancel={(event) => pointerEnd(event, true)}
          onLostPointerCapture={(event) => pointerEnd(event, true)}
        >
          <g transform={`translate(${camera.x} ${camera.y}) scale(${camera.zoom})`}>
            <g ref={scene}>
              {shapes.map((shape) => (
                <ShapeView key={shape.id} shape={shape} editing={editing?.target === shape.id} />
              ))}
            </g>
            {!present &&
              selected.map((item) => (
                <rect
                  className="selection-box"
                  key={item.id}
                  x={item.x - 3 / camera.zoom}
                  y={item.y - 3 / camera.zoom}
                  width={item.width + 6 / camera.zoom}
                  height={item.height + 6 / camera.zoom}
                />
              ))}
            {selected.length === 1 && selectedBox && !editing && !present && (
              <rect
                className="resize-handle"
                data-resize=""
                x={selectedBox.x + selectedBox.width - 3 / camera.zoom}
                y={selectedBox.y + selectedBox.height - 3 / camera.zoom}
                width={9 / camera.zoom}
                height={9 / camera.zoom}
              />
            )}
            {marquee && <rect className="marquee" {...marquee} />}
          </g>
        </svg>
        <div className="canvas-top chrome">
          <span className="board-tag">{t('On this device', '此设备')}</span>
          <div
            className="panel navigation"
            role="toolbar"
            aria-label={t('Board navigation', '白板导航')}
          >
            <Button
              icon="timer"
              label={panelTitle.timer}
              action={() => togglePanel('timer')}
              pressed={panel === 'timer'}
            />
            {timerEnd !== undefined && (
              <button className="timer-badge" onClick={() => togglePanel('timer')}>
                {Math.floor(remaining / 60)}:{String(remaining % 60).padStart(2, '0')}
              </button>
            )}
            {aiSidebarEnabled && (
              <button
                className="icon-button"
                type="button"
                title="Genspark AI"
                aria-label="Genspark AI"
                aria-pressed={aiOpen}
                onClick={() => {
                  setPanel(undefined)
                  setAiOpen((value) => !value)
                }}
              >
                <GensparkMark size={20} />
              </button>
            )}
            <Button
              icon="comment"
              label={panelTitle.comments}
              action={() => togglePanel('comments')}
            />
            <Button icon="search" label={panelTitle.find} action={() => togglePanel('find')} />
            <Button icon="map" label={panelTitle.map} action={() => togglePanel('map')} />
            <Button icon="frame" label={panelTitle.frames} action={() => togglePanel('frames')} />
            <Button icon="list" label={panelTitle.objects} action={() => togglePanel('objects')} />
            <Button icon="present" label={t('Presentation', '演示')} action={fullFit} />
          </div>
        </div>
        <div className="left-rail chrome">
          <div className="panel tools" role="toolbar" aria-label={t('Drawing tools', '绘图工具')}>
            {tools.map(([key, shortcut, en, cn]) => (
              <Button
                key={key}
                icon={key}
                label={`${t(en, cn)} (${shortcut})`}
                action={() => chooseTool(key)}
                pressed={tool === key}
              />
            ))}
            <span className="divider" />
            <Button
              icon="templates"
              label={panelTitle.templates}
              action={() => togglePanel('templates')}
            />
            <Button icon="shapes" label={panelTitle.shapes} action={() => togglePanel('shapes')} />
            <Button
              icon="image"
              label={t('Add image', '添加图片')}
              action={() => importInput.current?.click()}
            />
            <Button
              icon="add"
              label={t('Add content', '添加内容')}
              action={() => togglePanel('commands')}
            />
          </div>
          <div
            className="panel history-tools"
            role="toolbar"
            aria-label={t('History and snapping', '撤销与吸附')}
          >
            <Button
              icon="undo"
              label={t('Undo', '撤销')}
              action={() => undoRedo(false)}
              disabled={!undo.current.length}
            />
            <Button
              icon="redo"
              label={t('Redo', '重做')}
              action={() => undoRedo(true)}
              disabled={!redo.current.length}
            />
            <Button
              icon="snap"
              label={t('Snap to grid', '吸附网格')}
              action={() => setSnap(!snap)}
              pressed={snap}
            />
          </div>
        </div>
        <div className="canvas-bottom chrome">
          <span className="tool-hint">
            {tool === 'select'
              ? t(
                  'Select and move · Double-click to edit · Space to pan',
                  '选择并移动 · 双击编辑 · 空格平移',
                )
              : tool === 'hand'
                ? t('Drag to move around your board', '拖动以平移画布')
                : t(
                    'Click or drag on the canvas · Esc to close panels',
                    '在画布上点击或拖动 · Esc 关闭面板',
                  )}
          </span>
          <div className="panel zoom-tools" role="toolbar" aria-label={t('Zoom', '缩放')}>
            <Button
              icon="frame"
              label={t('Fit board to screen', '适应屏幕')}
              action={() => fit()}
            />
            <span className="divider" />
            <Button icon="minus" label={t('Zoom out', '缩小')} action={() => zoom(1 / 1.2)} />
            <button
              className="zoom-label"
              title={t('Reset zoom to 100%', '重置为 100%')}
              onClick={() => setCamera((last) => zoomAt(last, center(), 1))}
            >
              {Math.round(camera.zoom * 100)}%
            </button>
            <Button icon="plus" label={t('Zoom in', '放大')} action={() => zoom(1.2)} />
            <span className="divider" />
            <Button icon="help" label={panelTitle.help} action={() => togglePanel('help')} />
          </div>
        </div>
        {present && (
          <button className="primary exit-presentation" onClick={() => setPresent(false)}>
            {t('Exit presentation', '退出演示')}
          </button>
        )}
        {editor && 'text' in editor && (
          <textarea
            className="text-editor"
            autoFocus
            maxLength={20000}
            aria-label={t('Edit object text', '编辑对象文本')}
            style={{
              left: editor.x * camera.zoom + camera.x,
              top: (editor.y - (editor.type === 'frame' ? 28 : 0)) * camera.zoom + camera.y,
              width: Math.max(110, editor.width * camera.zoom),
              height: Math.max(38, (editor.type === 'frame' ? 36 : editor.height) * camera.zoom),
              fontSize: Math.max(12, (editor.type === 'text' ? 24 : 16) * camera.zoom),
            }}
            value={editor.text}
            onChange={(event) =>
              update({
                ...current.current,
                shapes: current.current.shapes.map((item) =>
                  item.id === editor.id ? { ...item, text: event.target.value } : item,
                ),
              })
            }
            onBlur={() => stopEdit()}
            onKeyDown={(event) => {
              if (event.key === 'Escape') {
                event.stopPropagation()
                stopEdit(true)
              }
              if ((event.metaKey || event.ctrlKey) && event.key === 'Enter') stopEdit()
            }}
          />
        )}
        {selectedBox && !editing && !preview && !present && (
          <div
            className="panel selection-tools chrome"
            role="toolbar"
            aria-label={t('Selection tools', '选择工具')}
            style={{
              left: Math.max(
                78,
                Math.min(
                  (surface.current?.clientWidth ?? 900) - 244,
                  selectedBox.x * camera.zoom + camera.x,
                ),
              ),
              top: Math.max(
                61,
                Math.min(
                  (surface.current?.clientHeight ?? 700) - 105,
                  (selectedBox.y + selectedBox.height) * camera.zoom + camera.y + 14,
                ),
              ),
            }}
          >
            {palette.map((color) => (
              <button
                className="color-chip"
                key={color}
                style={{ backgroundColor: color }}
                title={color}
                aria-label={color}
                onClick={() =>
                  commitShapes(
                    current.current.shapes.map((item) =>
                      selection.has(item.id) ? { ...item, color } : item,
                    ),
                  )
                }
              />
            ))}
            <Button
              icon="copy"
              label={t('Duplicate selection', '复制选区')}
              action={() => duplicate(selected)}
            />
            <Button
              icon="trash"
              label={t('Delete selection', '删除选区')}
              action={removeSelection}
            />
          </div>
        )}
        {panel && !present && (
          <section className={`panel popup popup-${panel}`} aria-label={panelTitle[panel]}>
            <div className="panel-heading">
              <strong>{panelTitle[panel]}</strong>
              <Button
                icon="close"
                label={t('Close panel', '关闭面板')}
                action={() => setPanel(undefined)}
              />
            </div>
            {['commands', 'objects', 'find', 'frames', 'comments'].includes(panel) && (
              <input
                type="search"
                autoFocus
                aria-label={t('Search', '搜索')}
                value={query}
                placeholder={t('Search…', '搜索…')}
                onChange={(event) => setQuery(event.target.value)}
              />
            )}
            {(panel === 'commands' || panel === 'help') &&
              (panel === 'commands' ? commandRows : tools).map(([key, shortcut, en, cn]) => (
                <button className="panel-row" key={key} onClick={() => chooseTool(key)}>
                  <Icon name={key} />
                  {t(en, cn)}
                  <kbd>{shortcut}</kbd>
                </button>
              ))}
            {(panel === 'objects' ||
              panel === 'find' ||
              panel === 'frames' ||
              panel === 'comments') &&
              (list.length ? (
                list.slice(0, 150).map((item) => (
                  <button
                    className="panel-row"
                    key={item.id}
                    onClick={() => {
                      fit([item])
                      setSelection(new Set([item.id]))
                      setPanel(undefined)
                    }}
                  >
                    {objectName(item)}
                  </button>
                ))
              ) : (
                <p>{t('No matching objects', '没有匹配的对象')}</p>
              ))}
            {panel === 'templates' && (
              <>
                <button className="panel-row" onClick={() => template('brainstorm')}>
                  {t('Brainstorm', '头脑风暴')}
                </button>
                <button className="panel-row" onClick={() => template('kanban')}>
                  {t('Kanban', '看板')}
                </button>
                <button className="panel-row" onClick={() => template('retro')}>
                  {t('Retrospective', '团队复盘')}
                </button>
              </>
            )}
            {panel === 'shapes' && (
              <>
                <button className="panel-row" onClick={() => chooseTool('rectangle')}>
                  <Icon name="rectangle" />
                  {t('Rectangle', '矩形')}
                </button>
                <button className="panel-row" onClick={() => chooseTool('ellipse')}>
                  <Icon name="ellipse" />
                  {t('Ellipse', '椭圆')}
                </button>
                <button className="panel-row" onClick={() => chooseTool('diamond')}>
                  <Icon name="diamond" />
                  {t('Diamond', '菱形')}
                </button>
              </>
            )}
            {panel === 'timer' && (
              <>
                <div className="timer-value">
                  {Math.floor(remaining / 60)}:{String(remaining % 60).padStart(2, '0')}
                </div>
                {[1, 5, 10].map((minutes) => (
                  <button
                    className="panel-row"
                    key={minutes}
                    onClick={() => setTimerEnd(Date.now() + minutes * 60000)}
                  >
                    {minutes} {t('min', '分钟')}
                  </button>
                ))}
                <button
                  className="panel-row"
                  onClick={() => {
                    setTimerEnd(undefined)
                    setRemaining(0)
                  }}
                >
                  {t('Reset', '重置')}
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
                    x={item.x}
                    y={item.y}
                    width={item.width}
                    height={item.height}
                    fill={item.color}
                    stroke="var(--accent)"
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
                  {t('Grid', '网格')}
                  <select value={grid} onChange={(event) => setGrid(event.target.value as Grid)}>
                    <option value="dots">{t('Dots', '点阵')}</option>
                    <option value="lines">{t('Lines', '网格线')}</option>
                    <option value="none">{t('None', '无')}</option>
                  </select>
                </label>
                <label className="setting-row">
                  {t('Snap to grid', '吸附网格')}
                  <input
                    type="checkbox"
                    checked={snap}
                    onChange={(event) => setSnap(event.target.checked)}
                  />
                </label>
              </>
            )}
            {panel === 'export' && (
              <>
                <button className="panel-row" onClick={() => void exportBoard('png')}>
                  {t('Export PNG', '导出 PNG')}
                </button>
                <button className="panel-row" onClick={() => void exportBoard('svg')}>
                  {t('Export SVG', '导出 SVG')}
                </button>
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
                  {t('Save As…', '另存为…')}
                </button>
                <button className="panel-row" onClick={() => setPanel('preferences')}>
                  {panelTitle.preferences}
                </button>
                <button className="panel-row" onClick={() => setPanel('help')}>
                  {panelTitle.help}
                </button>
              </>
            )}
          </section>
        )}
        {api.ai && (
          <AiPanel
            api={api.ai}
            language={initial.language}
            open={aiSidebarEnabled && aiOpen && !present}
            hasModelSettings={Boolean(initial.aiModelSettings)}
            board={board}
            selection={selection}
            onClose={() => setAiOpen(false)}
            onInsert={insertAiReply}
          />
        )}
        {dragging && <div className="drop-hint">{t('Drop images here', '将图片拖到这里')}</div>}
        {error && (
          <div className="panel error-banner" role="alert">
            {error}
            <Button icon="close" label={t('Dismiss', '关闭')} action={() => setError('')} />
          </div>
        )}
      </div>
      <input
        type="file"
        hidden
        ref={importInput}
        accept="image/png,image/jpeg,image/gif,image/webp"
        onChange={(event) => {
          const file = event.currentTarget.files?.[0]
          if (file) void insertImage(file)
          event.currentTarget.value = ''
        }}
      />
    </main>
  )
}
