import type { ArrowShape, Point, Shape } from '../../shared/board'
import { libraryShape, type ShapeName } from '../shape-library'
import { boxPoint, uprightPoint } from '../rotate'
import { clampNumber, edgePoint, hexColor, lineThrough } from './look'
import { htmlText, parseXml, type XmlNode } from './xml'

const SHAPES: Record<string, ShapeName> = {
  cylinder: 'database',
  cylinder3: 'database',
  datastore: 'database',
  parallelogram: 'data',
  process: 'predefined',
  document: 'document',
  hexagon: 'preparation',
  cloud: 'cloud',
  actor: 'user',
  umlActor: 'user',
  triangle: 'triangle',
  manualInput: 'manualInput',
  delay: 'delay',
  display: 'display',
  offPageConnector: 'offPage',
}

const MAX_PAGE_BYTES = 48 * 1024 * 1024

// draw.io's default stylesheet (styles/default.xml): what a cell shows when its style names no size
const VERTEX_FONT_SIZE = 12
const EDGE_FONT_SIZE = 11
// mxGraph draws a line a pixel wide unless its style says otherwise (mxShape strokewidth)
const EDGE_STROKE_WIDTH = 1

// draw.io's line jumps (jumpStyle) as the board's; its "line" style, broken with a bar either
// side, comes in as a gap. Like the board, draw.io hops the edges drawn before an edge.
const JUMPS: Record<string, NonNullable<ArrowShape['jump']>> = {
  arc: 'arc',
  gap: 'gap',
  sharp: 'sharp',
  line: 'gap',
}

// a page's cells, kept as text: Base64 of the raw-deflated, URI-encoded XML
async function inflate(packed: string): Promise<string | undefined> {
  try {
    const bytes = Uint8Array.from(atob(packed.trim()), (char) => char.charCodeAt(0))
    const reader = new Blob([bytes])
      .stream()
      .pipeThrough(new DecompressionStream('deflate-raw'))
      .getReader()
    const parts: Uint8Array<ArrayBuffer>[] = []
    // a small file can unpack to far more than the board would ever read
    for (let size = 0; ;) {
      const { done, value } = await reader.read()
      if (done) break
      size += value.length
      if (size > MAX_PAGE_BYTES) {
        await reader.cancel()
        return undefined
      }
      parts.push(value)
    }
    return decodeURIComponent(await new Blob(parts).text())
  } catch {
    return undefined
  }
}

const find = (node: XmlNode, name: string): XmlNode | undefined =>
  node.name === name
    ? node
    : node.children.reduce<XmlNode | undefined>((hit, child) => hit ?? find(child, name), undefined)

async function firstPage(source: string): Promise<XmlNode | undefined> {
  const top = parseXml(source)
  if (!top) return
  const model = find(top, 'mxGraphModel')
  if (model) return find(model, 'root')
  const page = find(top, 'diagram')
  const xml = page?.text.trim() ? await inflate(page.text) : undefined
  const inner = xml ? parseXml(xml) : undefined
  return inner && find(inner, 'root')
}

function styleOf(text = ''): { names: string[]; keys: Record<string, string> } {
  const names: string[] = []
  const keys: Record<string, string> = {}
  for (const part of text.split(';')) {
    const at = part.indexOf('=')
    if (at < 0) {
      if (part.trim()) names.push(part.trim())
    } else keys[part.slice(0, at).trim()] = part.slice(at + 1).trim()
  }
  return { names, keys }
}

interface Cell {
  id: string
  value: string
  parent?: string
  source?: string
  target?: string
  vertex: boolean
  edge: boolean
  geometry?: XmlNode
  names: string[]
  keys: Record<string, string>
}

function cellsOf(root: XmlNode): Cell[] {
  return root.children.flatMap((node): Cell[] => {
    // a cell with custom data sits inside an <object> or <UserObject> that carries its id and label
    const cell = node.name === 'mxCell' ? node : node.children.find((c) => c.name === 'mxCell')
    if (!cell) return []
    const id = cell.attrs.id ?? node.attrs.id
    if (!id) return []
    return [
      {
        id,
        value: cell.attrs.value ?? node.attrs.label ?? '',
        parent: cell.attrs.parent,
        source: cell.attrs.source,
        target: cell.attrs.target,
        vertex: cell.attrs.vertex === '1',
        edge: cell.attrs.edge === '1',
        geometry: cell.children.find((child) => child.name === 'mxGeometry'),
        ...styleOf(cell.attrs.style),
      },
    ]
  })
}

const number = (value: string | undefined) => {
  const parsed = Number(value)
  return Number.isFinite(parsed) ? parsed : 0
}

/** How a cell's words are set: their size (draw.io's default when the style names none), colour, weight and slant. */
function lettering(keys: Record<string, string>, size: number): Partial<Shape> {
  const style = number(keys.fontStyle)
  return {
    ...(hexColor(keys.fontColor) ? { textColor: hexColor(keys.fontColor) } : {}),
    fontSize: keys.fontSize ? clampNumber(number(keys.fontSize), 1, 400) : size,
    ...(style & 1 ? { bold: true } : {}),
    ...(style & 2 ? { italic: true } : {}),
  }
}

function look(keys: Record<string, string>): Partial<Shape> {
  const stroke = keys.strokeColor === 'none' ? 'none' : hexColor(keys.strokeColor)
  const align = keys.align
  return {
    ...(stroke ? { stroke } : {}),
    ...(keys.strokeWidth ? { strokeWidth: clampNumber(number(keys.strokeWidth), 0.1, 64) } : {}),
    ...(keys.dashed === '1' ? { dash: 'dash' } : {}),
    ...lettering(keys, VERTEX_FONT_SIZE),
    ...(align === 'left' || align === 'right' || align === 'center' ? { align } : {}),
  }
}

/** The first page of a draw.io (diagrams.net) file as board objects; nothing when it is not one. */
export async function drawioShapes(source: string, id: () => string): Promise<Shape[] | undefined> {
  const root = await firstPage(source)
  if (!root) return
  const cells = cellsOf(root)
  const byId = new Map(cells.map((cell) => [cell.id, cell]))
  // a child's geometry is measured from its parent's corner
  const corner = (cell: Cell | undefined, seen = 0): Point => {
    if (!cell?.vertex || !cell.geometry || seen > 50) return { x: 0, y: 0 }
    const up = corner(cell.parent ? byId.get(cell.parent) : undefined, seen + 1)
    return { x: up.x + number(cell.geometry.attrs.x), y: up.y + number(cell.geometry.attrs.y) }
  }
  const home = (cell: Cell) => corner(cell.parent ? byId.get(cell.parent) : undefined)
  // an edge's label may be a cell of its own, with its own style
  const labels = new Map<string, Cell>()
  for (const cell of cells) {
    const owner = cell.parent ? byId.get(cell.parent) : undefined
    if (cell.vertex && owner?.edge && cell.value) labels.set(owner.id, cell)
  }
  const ids = new Map<string, string>()
  const drawn = cells.flatMap((cell): Shape[] => {
    const owner = cell.parent ? byId.get(cell.parent) : undefined
    if (!cell.vertex || !cell.geometry || owner?.edge) return []
    const { names, keys } = cell
    const text = htmlText(cell.value).slice(0, 20000)
    // a group only holds its children together
    if (names.includes('group') && !text) return []
    const at = corner(cell)
    const box = {
      x: clampNumber(at.x, -1e7, 1e7),
      y: clampNumber(at.y, -1e7, 1e7),
      width: clampNumber(number(cell.geometry.attrs.width), 1, 1e7),
      height: clampNumber(number(cell.geometry.attrs.height), 1, 1e7),
    }
    const made = id()
    const fill = hexColor(keys.fillColor)
    const paint = {
      ...look(keys),
      color: fill ?? '#ffffff',
      ...(keys.fillColor === 'none' ? { noFill: true } : {}),
      text,
    }
    const turn = ((number(keys.rotation) % 360) + 360) % 360
    const turned = turn ? { rotation: turn } : {}
    if (names.includes('swimlane')) {
      ids.set(cell.id, made)
      return [{ ...box, ...paint, id: made, type: 'frame' } as Shape]
    }
    ids.set(cell.id, made)
    if (names.includes('text'))
      return [{ ...box, ...paint, ...turned, id: made, type: 'text' } as Shape]
    const kind = keys.shape?.replace(/^mxgraph\.\w+\./, '')
    const name: ShapeName = names.includes('ellipse')
      ? 'ellipse'
      : names.includes('rhombus')
        ? 'diamond'
        : names.includes('triangle')
          ? 'triangle'
          : ((kind ? SHAPES[kind] : undefined) ?? (keys.rounded === '1' ? 'rounded' : 'rectangle'))
    return [{ ...libraryShape(name, made, box), ...paint, ...turned } as Shape]
  })
  const connectable = new Set(drawn.filter((shape) => shape.type !== 'frame').map((s) => s.id))
  const arrows = cells.flatMap((cell): Shape[] => {
    if (!cell.edge) return []
    const { keys } = cell
    const base = home(cell)
    const given = (name: string) =>
      cell.geometry?.children.find((child) => child.name === 'mxPoint' && child.attrs.as === name)
    const held = (attached: string | undefined) =>
      drawn.find((item) => item.id === ids.get(attached ?? ''))
    const end = (name: string, attached: string | undefined): Point | undefined => {
      const point = given(name)
      if (point) return { x: base.x + number(point.attrs.x), y: base.y + number(point.attrs.y) }
      const shape = held(attached)
      return shape && { x: shape.x + shape.width / 2, y: shape.y + shape.height / 2 }
    }
    const start = end('sourcePoint', cell.source)
    const stop = end('targetPoint', cell.target)
    if (!start || !stop) return []
    const waypoints = (
      cell.geometry?.children.find((child) => child.name === 'Array' && child.attrs.as === 'points')
        ?.children ?? []
    )
      .filter((child) => child.name === 'mxPoint')
      .slice(0, 62)
      .map((p) => ({ x: base.x + number(p.attrs.x), y: base.y + number(p.attrs.y) }))
    const attach = (cellId: string | undefined) => {
      const made = ids.get(cellId ?? '')
      return made && connectable.has(made) ? made : undefined
    }
    const from = attach(cell.source)
    const to = attach(cell.target)
    const heads = (key: string, fallback: string) => (keys[key] ?? fallback) !== 'none'
    const labelCell = htmlText(cell.value) ? undefined : labels.get(cell.id)
    const label = (htmlText(cell.value) || htmlText(labelCell?.value ?? '')).slice(0, 200)
    const elbow = /orthogonal|elbow|entityRelation/.test(keys.edgeStyle ?? '')
    // draw.io bends a curved edge only through its waypoints, and the board only between objects
    const bowed = keys.curved === '1' && waypoints.length > 0 && Boolean(from || to)
    const color = hexColor(keys.strokeColor)
    const arrow = {
      id: id(),
      type: 'arrow',
      x: 0,
      y: 0,
      width: 1,
      height: 1,
      color: color ?? '#253247',
      points: [],
      ...(from ? { from } : {}),
      ...(to ? { to } : {}),
      ...(elbow ? { route: 'elbow' } : bowed ? { route: 'curved' } : {}),
      ...(label ? { label, ...lettering(labelCell?.keys ?? keys, EDGE_FONT_SIZE) } : {}),
      ...(keys.dashed === '1' ? { dash: 'dash' } : {}),
      strokeWidth: keys.strokeWidth
        ? clampNumber(number(keys.strokeWidth), 0.1, 64)
        : EDGE_STROKE_WIDTH,
      ...(JUMPS[keys.jumpStyle ?? ''] ? { jump: JUMPS[keys.jumpStyle!] } : {}),
    } as ArrowShape
    const path = [start, ...waypoints, stop]
    // A line ends at the edge of what it joins, as draw.io draws it. A swimlane is a frame,
    // which holds no line, and a bent line lets go of its objects (lineThrough), so the line
    // is cut at their edge here rather than left reaching into their middle.
    const source = given('sourcePoint') ? undefined : held(cell.source)
    const target = given('targetPoint') ? undefined : held(cell.target)
    const cut = (shape: Shape | undefined) =>
      shape && (shape.type === 'frame' || waypoints.length > 0) ? shape : undefined
    const first = cut(source)
    const last = cut(target)
    // a turned object is cut on its box as it stands, not on the upright one
    const edge = (shape: Shape, toward: Point) => {
      const at = edgePoint(shape, uprightPoint(shape, toward))
      return boxPoint(shape, (at.x - shape.x) / shape.width, (at.y - shape.y) / shape.height)
    }
    if (first) path[0] = edge(first, path[1])
    if (last) path[path.length - 1] = edge(last, path[path.length - 2])
    return [
      lineThrough(arrow, path, {
        start: heads('startArrow', 'none'),
        end: heads('endArrow', 'classic'),
      }),
    ]
  })
  const shapes = [...drawn, ...arrows]
  return shapes.length ? shapes : undefined
}
