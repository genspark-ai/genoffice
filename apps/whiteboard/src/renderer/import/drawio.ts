import {
  MAX_PAGES,
  type ArrowShape,
  type LineEnd,
  type Point,
  type Shape,
  fontName,
} from '../../shared/board'
import { svgPath } from '../../main/svg-path'
import { LIBRARY, libraryShape, type GlyphDef, type ShapeName } from '../shape-library'
import { boxPoint, uprightPoint } from '../rotate'
import { clampNumber, edgePoint, hexColor, lineThrough } from './look'
import { sectionsHeight } from '../shape-layout'
import { POOL_TITLE, swimlaneShapes } from '../swimlanes'
import { closedPart, htmlText, parseXml, type XmlNode } from './xml'
import { inflated } from './zip'

const SHAPES: Record<string, ShapeName> = {
  cylinder: 'database',
  cylinder3: 'database',
  datastore: 'database',
  parallelogram: 'data',
  process: 'predefined',
  document: 'document',
  hexagon: 'hexagon',
  cloud: 'cloud',
  actor: 'user',
  umlActor: 'umlActor',
  triangle: 'triangle',
  manualInput: 'manualInput',
  delay: 'delay',
  display: 'display',
  offPageConnector: 'offPage',
  trapezoid: 'trapezoid',
  cube: 'cube',
  callout: 'callout',
  note: 'annotation',
  folder: 'folder',
  step: 'step',
  cross: 'cross',
  plus: 'cross',
  singleArrow: 'arrowRight',
  doubleArrow: 'arrowDouble',
  umlLifeline: 'lifeline',
  component: 'component',
  module: 'component',
  startState: 'startState',
}

// the way a draw.io block arrow points, where its style turns it from pointing right
const POINTING: Record<string, ShapeName> = {
  west: 'arrowLeft',
  north: 'arrowUp',
  south: 'arrowDown',
}

const MARKERS: Record<string, LineEnd> = {
  oval: 'oval',
  circle: 'oval',
  cross: 'cross',
  dash: 'bar',
  baseDash: 'bar',
  ERone: 'one',
  ERmandOne: 'onlyOne',
  ERmany: 'many',
  ERoneToMany: 'oneOrMany',
  ERzeroToOne: 'zeroOrOne',
  ERzeroToMany: 'zeroOrMany',
}

// draw.io's flowchart stencils by name; its "process" there is the plain box
const FLOWCHART: Record<string, ShapeName> = {
  process: 'process',
  decision: 'decision',
  terminator: 'terminator',
  start_1: 'terminator',
  start_2: 'ellipse',
  data: 'data',
  document: 'document',
  predefined_process: 'predefined',
  manual_input: 'manualInput',
  preparation: 'preparation',
  delay: 'delay',
  display: 'display',
  database: 'database',
  'on-page_reference': 'connector',
  'off-page_reference': 'offPage',
}

// what a vendor stencil is, by the last word of its name, where the board has that symbol
const SYMBOLS: Record<string, ShapeName> = {
  cloud: 'cloud',
  server: 'server',
  database: 'database',
  user: 'user',
  users: 'user',
  laptop: 'laptop',
  pc: 'desktop',
  desktop: 'desktop',
  mobile: 'mobile',
  phone: 'mobile',
  router: 'router',
  switch: 'switch',
  firewall: 'firewall',
  internet: 'globe',
  storage: 'storage',
  queue: 'queue',
  lock: 'lock',
}

/** The library shape a draw.io `shape=` names: one of its own, a flowchart stencil, or a vendor's symbol. */
function libraryName(shape: string | undefined): ShapeName | undefined {
  if (!shape) return
  if (!shape.startsWith('mxgraph.')) return SHAPES[shape]
  const parts = shape.split('.')
  if (parts[1] === 'flowchart') return FLOWCHART[parts[2]]
  // a stencil named as one of draw.io's own shapes is that shape
  return (parts.length === 3 ? SHAPES[parts[2]] : undefined) ?? SYMBOLS[parts[parts.length - 1]]
}

// A picture a cell carries in its style, where a ";" would end the value: draw.io leaves the
// ";base64" out of a data address. A drawing may be kept as percent-encoded text instead.
const RULE = '---'
const PICTURE = /^data:image\/(png|jpeg|gif|webp|svg\+xml),([A-Za-z0-9+/=]+)$/
const DRAWING = /^data:image\/svg\+xml,(%3[Cc][^;]*)$/
const MAX_PICTURE = 12_000_000

/** The cell a picture is drawn in: its size, and where draw.io puts a picture that does not fill it. */
export interface PictureCell {
  width: number
  height: number
  // the picture is pulled to the cell's shape instead of fitted inside it
  stretch: boolean
  // where a fitted picture sits, from the left or top (0) to the right or bottom (1)
  alignX: number
  alignY: number
}
/**
 * Turns a picture address into a bitmap a board keeps that fills `cell`, the picture fitted
 * and placed in it as draw.io would; nothing when it cannot be drawn.
 */
export type PictureReader = (src: string, cell: PictureCell) => Promise<string | undefined>

// without a reader, a bitmap is kept as it is and a drawing is left out
const bitmapOnly: PictureReader = async (src) =>
  src.startsWith('data:image/svg') ? undefined : src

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
// `budget.room` is the bytes still allowed, and goes down by what is unpacked, kept or not
async function inflate(packed: string, budget: { room: number }): Promise<string | undefined> {
  try {
    const bytes = Uint8Array.from(atob(packed.trim()), (char) => char.charCodeAt(0))
    const raw = await inflated(bytes, budget)
    return raw && decodeURIComponent(new TextDecoder().decode(raw))
  } catch {
    return undefined
  }
}

const find = (node: XmlNode, name: string): XmlNode | undefined =>
  node.name === name
    ? node
    : node.children.reduce<XmlNode | undefined>((hit, child) => hit ?? find(child, name), undefined)

const all = (node: XmlNode, name: string): XmlNode[] =>
  node.name === name ? [node] : node.children.flatMap((child) => all(child, name))

interface PageRoot {
  name?: string
  root: XmlNode
}

// the pages of a file in order, each plain or compressed; a bare graph model is one page
async function* pageRoots(source: string): AsyncGenerator<PageRoot> {
  const top = parseXml(source)
  if (!top) return
  const diagrams = all(top, 'diagram')
  if (!diagrams.length) {
    const model = find(top, 'mxGraphModel')
    const root = model && find(model, 'root')
    if (root) yield { root }
    return
  }
  // what the compressed pages unpack to is counted together
  const budget = { room: MAX_PAGE_BYTES }
  for (const diagram of diagrams) {
    let model = find(diagram, 'mxGraphModel')
    if (!model && diagram.text.trim()) {
      if (budget.room < 0) continue
      const xml = await inflate(diagram.text, budget)
      if (xml === undefined) continue
      const inner = parseXml(xml)
      model = inner && find(inner, 'mxGraphModel')
    }
    const root = model && find(model, 'root')
    const name = diagram.attrs.name?.trim().slice(0, 100)
    if (root) yield { ...(name ? { name } : {}), root }
  }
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

// a class or table is as tall as its rows, which the board sets in its own line height
function tallEnough(shape: Shape): Shape {
  const tall = sectionsHeight(shape)
  return tall !== undefined && tall > shape.height ? { ...shape, height: tall } : shape
}

const number = (value: string | undefined) => {
  const parsed = Number(value)
  return Number.isFinite(parsed) ? parsed : 0
}

/** How a cell's words are set: their size (draw.io's default when the style names none), colour, weight and slant. */
function lettering(keys: Record<string, string>, size: number): Partial<Shape> {
  const style = number(keys.fontStyle)
  const font = fontName.safeParse(
    keys.fontFamily?.split(',')[0]?.replace(/^\s*(["'])(.*)\1\s*$/, '$2'),
  )
  return {
    ...(font.success ? { font: font.data } : {}),
    ...(hexColor(keys.fontColor) ? { textColor: hexColor(keys.fontColor) } : {}),
    fontSize: keys.fontSize ? clampNumber(number(keys.fontSize), 1, 400) : size,
    ...(style & 1 ? { bold: true } : {}),
    ...(style & 2 ? { italic: true } : {}),
    ...(style & 4 ? { underline: true } : {}),
  }
}

function look(keys: Record<string, string>): Partial<Shape> {
  const stroke = keys.strokeColor === 'none' ? 'none' : hexColor(keys.strokeColor)
  const align = keys.align
  const stand = keys.verticalAlign
  return {
    ...(stroke ? { stroke } : {}),
    ...(keys.strokeWidth ? { strokeWidth: clampNumber(number(keys.strokeWidth), 0.1, 64) } : {}),
    ...(keys.dashed === '1' ? { dash: 'dash' } : {}),
    ...lettering(keys, VERTEX_FONT_SIZE),
    ...(align === 'left' || align === 'right' || align === 'center' ? { align } : {}),
    ...(stand === 'top' || stand === 'bottom' ? { valign: stand } : {}),
  }
}

type Port = { x: number; y: number }

/** `point` turned `degrees` clockwise about `middle`, as draw.io turns a cell about its own. */
function turnedAbout(middle: Point, point: Point, degrees: number): Point {
  const angle = (degrees * Math.PI) / 180
  const dx = point.x - middle.x
  const dy = point.y - middle.y
  return {
    x: middle.x + dx * Math.cos(angle) - dy * Math.sin(angle),
    y: middle.y + dx * Math.sin(angle) + dy * Math.cos(angle),
  }
}

/**
 * A library symbol's icon as outlines in a 0..1 box, its closed parts filled and its lines
 * stroked. The drawing is pulled to the box's edges, as a draw.io stencil fills its cell.
 */
function iconOutline(glyph: GlyphDef['glyph']) {
  const parts = [svgPath(glyph.fill), ...(glyph.lines ? [svgPath(glyph.lines)] : [])]
  const xs: number[] = []
  const ys: number[] = []
  let from: [number, number] = [0, 0]
  for (const [command, ...at] of parts.flat()) {
    const [x1 = 0, y1 = 0, x2 = 0, y2 = 0, x3 = 0, y3 = 0] = at
    if (command === 'C') {
      // points along the curve: its handles reach past where it is drawn
      for (let step = 1; step <= 8; step++) {
        const t = step / 8
        const along = (a: number, b: number, c: number, d: number) =>
          (1 - t) ** 3 * a + 3 * (1 - t) ** 2 * t * b + 3 * (1 - t) * t ** 2 * c + t ** 3 * d
        xs.push(along(from[0], x1, x2, x3))
        ys.push(along(from[1], y1, y2, y3))
      }
    } else if (command !== 'Z') {
      xs.push(x1)
      ys.push(y1)
    }
    if (command !== 'Z') from = command === 'C' ? [x3, y3] : [x1, y1]
  }
  const left = Math.min(...xs)
  const top = Math.min(...ys)
  const wide = Math.max(...xs) - left || 1
  const high = Math.max(...ys) - top || 1
  const share = (value: number) => String(+value.toFixed(4))
  const [fill, lines] = parts.map((part) =>
    part
      .map(([command, ...at]) =>
        [
          command,
          ...at.map((value, index) =>
            share(index % 2 ? (value - top) / high : (value - left) / wide),
          ),
        ].join(' '),
      )
      .join(' '),
  )
  return [{ d: fill }, ...(lines ? [{ d: lines, fill: 'none' }] : [])]
}

/** The words of a cell in a block of their own around `middle`: wide enough to read, tall enough to wrap. */
function wordsBlock(text: string, size: number, width: number, middle: Point) {
  const wide = Math.max(width, 120)
  const lines = text
    .split('\n')
    .reduce((sum, line) => sum + Math.max(1, Math.ceil((line.length * size * 0.6) / wide)), 0)
  const tall = Math.min(1e7, Math.ceil(lines * size * 1.4) + 4)
  return { x: middle.x - wide / 2, y: middle.y - tall / 2, width: wide, height: tall }
}

/**
 * How a draw.io orthogonal edge leaves a box toward `toward`: straight out of the side that
 * faces it, level with it when the box spans it, else from the middle of that side. A port
 * the edge names is used as it is.
 */
function sideToward(
  box: Shape,
  toward: Point,
  port?: Port,
): { point: Point; across: boolean; at: Port } {
  if (port) {
    const point = { x: box.x + box.width * port.x, y: box.y + box.height * port.y }
    return { point, across: Math.abs(port.x - 0.5) >= Math.abs(port.y - 0.5), at: port }
  }
  const middle = { x: box.x + box.width / 2, y: box.y + box.height / 2 }
  const dx = toward.x - middle.x
  const dy = toward.y - middle.y
  const across = Math.abs(dx) >= Math.abs(dy)
  const within = (value: number, low: number, size: number) => value > low && value < low + size
  const point = across
    ? {
        x: dx >= 0 ? box.x + box.width : box.x,
        y: within(toward.y, box.y, box.height) ? toward.y : middle.y,
      }
    : {
        x: within(toward.x, box.x, box.width) ? toward.x : middle.x,
        y: dy >= 0 ? box.y + box.height : box.y,
      }
  return {
    point,
    across,
    // rounding can leave the share a hair outside the box, which a board does not hold
    at: {
      x: clampNumber((point.x - box.x) / box.width, 0, 1),
      y: clampNumber((point.y - box.y) / box.height, 0, 1),
    },
  }
}

// A label's parts between its rules; a rule left open at the end is text of the last part.
function rules(value: string): string[] {
  const [closed, rest] = closedPart(value)
  const parts = closed.split(/<hr\b[^>]*>/i)
  parts[parts.length - 1] += rest
  return parts
}

/** A path through the points in runs along the axes, as draw.io routes an orthogonal edge. */
function orthogonal(points: readonly Point[], startAcross: boolean, endAcross: boolean): Point[] {
  const path = [points[0]]
  let across = startAcross
  points.slice(1).forEach((next, index) => {
    const at = path[path.length - 1]
    const last = index === points.length - 2
    if (Math.abs(at.x - next.x) < 0.5 || Math.abs(at.y - next.y) < 0.5) {
      path.push(next)
      across = Math.abs(at.y - next.y) < 0.5
      return
    }
    // the final run enters the way the end faces; any other turns once, keeping its way first
    const first = last ? !endAcross : across
    path.push(first ? { x: next.x, y: at.y } : { x: at.x, y: next.y }, next)
    across = !first
  })
  return path
}

/** The first page of a draw.io (diagrams.net) file as board objects; nothing when it is not one. */
export async function drawioShapes(
  source: string,
  id: () => string,
  readPicture: PictureReader = bitmapOnly,
): Promise<Shape[] | undefined> {
  for await (const { root } of pageRoots(source)) return rootShapes(root, id, readPicture)
}

export interface DrawioPage {
  name?: string
  shapes: Shape[]
}

/** The pages of a draw.io file that hold something, in order, up to `most`; `more` when the file has others. */
export async function drawioPages(
  source: string,
  id: () => string,
  readPicture: PictureReader = bitmapOnly,
  most = MAX_PAGES,
): Promise<{ pages: DrawioPage[]; more: boolean } | undefined> {
  const pages: DrawioPage[] = []
  let more = false
  for await (const { name, root } of pageRoots(source)) {
    const shapes = await rootShapes(root, id, readPicture)
    if (!shapes) continue
    if (pages.length >= most) {
      more = true
      break
    }
    pages.push({ ...(name ? { name } : {}), shapes })
  }
  return pages.length ? { pages, more } : undefined
}

async function rootShapes(
  root: XmlNode,
  id: () => string,
  readPicture: PictureReader,
): Promise<Shape[] | undefined> {
  const cells = cellsOf(root)
  // only the pictures a file holds itself: an address elsewhere is never fetched
  const pictures = new Map<string, string>()
  for (const cell of cells) {
    if (!cell.vertex || !cell.geometry) continue
    if (!cell.names.includes('image') && cell.keys.shape !== 'image') continue
    const held = PICTURE.exec(cell.keys.image ?? '')
    const address = held
      ? `data:image/${held[1]};base64,${held[2]}`
      : DRAWING.test(cell.keys.image ?? '')
        ? cell.keys.image
        : undefined
    if (!address || address.length > MAX_PICTURE) continue
    const side = (value: string | undefined, low: string, high: string) =>
      value === low ? 0 : value === high ? 1 : 0.5
    const picture = await readPicture(address, {
      width: number(cell.geometry.attrs.width),
      height: number(cell.geometry.attrs.height),
      stretch: cell.keys.imageAspect === '0',
      alignX: side(cell.keys.imageAlign, 'left', 'right'),
      alignY: side(cell.keys.imageVerticalAlign, 'top', 'bottom'),
    }).catch(() => undefined)
    if (picture && picture.length <= MAX_PICTURE) pictures.set(cell.id, picture)
  }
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
  // A cell's words as a text of their own, where the style sets the label of a picture or a
  // symbol: under the cell, over it, or on its middle. They turn about the cell's middle with
  // it, and are in `group` with it so the two move as one.
  const labelled = (
    box: { x: number; y: number; width: number; height: number },
    text: string,
    keys: Record<string, string>,
    turn: number,
    group: string,
    where: 'bottom' | 'top' | 'middle',
  ): Shape => {
    const size = keys.fontSize ? clampNumber(number(keys.fontSize), 1, 400) : VERTEX_FONT_SIZE
    const middle = { x: box.x + box.width / 2, y: box.y + box.height / 2 }
    const block = wordsBlock(text, size, box.width, middle)
    const reach = box.height / 2 + 2 + block.height / 2
    const y = middle.y + (where === 'bottom' ? reach : where === 'top' ? -reach : 0)
    const at = turnedAbout(middle, { x: middle.x, y }, turn)
    return {
      ...lettering(keys, VERTEX_FONT_SIZE),
      id: id(),
      type: 'text',
      x: at.x - block.width / 2,
      y: at.y - block.height / 2,
      width: block.width,
      height: block.height,
      color: '#ffffff',
      align: 'center',
      text,
      group,
      ...(turn ? { rotation: turn } : {}),
    } as Shape
  }
  const labelPlace = (keys: Record<string, string>, unset: 'bottom' | 'middle') => {
    const place = keys.verticalLabelPosition ?? unset
    return place === 'bottom' || place === 'top' ? place : 'middle'
  }
  // A class or table as draw.io stacks it: a titled cell over rows of text, a rule cell between
  // its sections. It is one object here, its rows the lines of its text (sectionsOf).
  const kids = new Map<string, Cell[]>()
  for (const cell of cells) {
    if (!cell.vertex || !cell.geometry || !cell.parent) continue
    kids.set(cell.parent, [...(kids.get(cell.parent) ?? []), cell])
  }
  const isRule = (cell: Cell) => cell.names.includes('line') || cell.keys.shape === 'line'
  const isRow = (cell: Cell) =>
    cell.names.includes('text') || cell.keys.shape === 'partialRectangle' || isRule(cell)
  const stacks = new Map<string, { text: string; table: boolean }>()
  const absorbed = new Map<string, string>()
  for (const cell of cells) {
    const rows = kids.get(cell.id)
    if (!cell.vertex || !rows || !cell.names.includes('swimlane')) continue
    if (cell.keys.childLayout !== 'stackLayout' || cell.keys.horizontalStack === '1') continue
    if (cell.keys.horizontal === '0' || !rows.every(isRow)) continue
    const down = [...rows].sort((a, b) => number(a.geometry?.attrs.y) - number(b.geometry?.attrs.y))
    const lines = [htmlText(cell.value), RULE]
    for (const row of down) {
      absorbed.set(row.id, cell.id)
      // a table row keeps its key in a cell of its own, before its name
      const parts = (kids.get(row.id) ?? []).map((part) => {
        absorbed.set(part.id, cell.id)
        return htmlText(part.value)
      })
      if (isRule(row)) {
        if (lines.at(-1) !== RULE) lines.push(RULE)
        continue
      }
      const words = [...parts, htmlText(row.value)].filter(Boolean).join(' ')
      lines.push(words.replace(/\n/g, ' '))
      if (row.keys.shape === 'partialRectangle' && row.keys.bottom === '1') lines.push(RULE)
    }
    while (lines.at(-1) === RULE && lines.length > 2) lines.pop()
    stacks.set(cell.id, {
      text: lines.join('\n').slice(0, 20000),
      table: rows.some((row) => row.keys.shape === 'partialRectangle'),
    })
  }
  // A swimlane whose cells are all swimlanes side by side is a pool of lanes: the board's own,
  // rows where its title runs up its side and columns where it lies on top.
  const START = 23
  const pools = new Map<string, { lanes: Cell[]; rows: boolean }>()
  const laned = new Set<string>()
  const depth = (cell: Cell | undefined, seen = 0): number =>
    cell?.parent && seen <= 50 ? 1 + depth(byId.get(cell.parent), seen + 1) : 0
  // outermost first, wherever a cell stands in the file: a lane of a pool is no pool itself
  for (const cell of [...cells].sort((a, b) => depth(a) - depth(b))) {
    const inside = kids.get(cell.id)
    if (!cell.vertex || !cell.geometry || !inside?.length || laned.has(cell.id)) continue
    if (!cell.names.includes('swimlane') || stacks.has(cell.id)) continue
    const rows = cell.keys.horizontal === '0'
    const plain = (lane: Cell) =>
      lane.names.includes('swimlane') &&
      !stacks.has(lane.id) &&
      (lane.keys.horizontal === '0') === rows &&
      !number(lane.keys.rotation)
    if (number(cell.keys.rotation) || !inside.every(plain)) continue
    const strip = cell.keys.startSize === undefined ? START : number(cell.keys.startSize)
    const place = (lane: Cell) => ({
      along: number(lane.geometry?.attrs[rows ? 'y' : 'x']),
      size: number(lane.geometry?.attrs[rows ? 'height' : 'width']),
      across: number(lane.geometry?.attrs[rows ? 'x' : 'y']),
      reach: number(lane.geometry?.attrs[rows ? 'width' : 'height']),
    })
    // from the title strip to the far side of the pool
    const span = number(cell.geometry.attrs[rows ? 'width' : 'height']) - strip
    const lanes = [...inside].sort((a, b) => place(a).along - place(b).along)
    let next = rows ? 0 : place(lanes[0]).along
    const tiled = lanes.every((lane) => {
      const at = place(lane)
      const fits =
        Math.abs(at.along - next) <= 2 &&
        Math.abs(at.across - strip) <= 2 &&
        Math.abs(at.reach - span) <= 2
      next = at.along + at.size
      return fits && at.size >= 1
    })
    if (!tiled || (rows ? 0 : Math.abs(place(lanes[0]).along)) > 2) continue
    pools.set(cell.id, { lanes, rows })
    for (const lane of lanes) laned.add(lane.id)
  }
  // a pool as one box, where a line to it ends
  const wholes = new Map<string, Shape>()
  // where a line ends on a cell that is drawn as a line itself
  const anchors = new Map<string, Point>()
  // cells whose words run bottom to top: kept as the box on its side, turned a quarter back
  const sideways = new Set<string>()
  const drawn = cells.flatMap((cell): Shape[] => {
    const owner = cell.parent ? byId.get(cell.parent) : undefined
    if (!cell.vertex || !cell.geometry || owner?.edge || absorbed.has(cell.id)) return []
    const { names, keys } = cell
    // a label parted by rules is a class with its sections
    const parted =
      /<hr\b/i.test(cell.value) && !names.includes('swimlane') && !names.includes('text')
    const text = (
      parted
        ? rules(cell.value)
            .map(htmlText)
            .reduce(
              (all, part, index) =>
                all + (index ? `\n${RULE}` : '') + (part && index ? '\n' : '') + part,
              '',
            )
        : htmlText(cell.value)
    ).slice(0, 20000)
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
    const stroke = hexColor(keys.strokeColor)
    const turn = ((number(keys.rotation) % 360) + 360) % 360
    const turned = turn ? { rotation: turn } : {}
    if (names.includes('line') || keys.shape === 'line') {
      // a rule across the middle of its box, or down it
      const down = keys.direction === 'south' || keys.direction === 'north'
      const middle = { x: box.x + box.width / 2, y: box.y + box.height / 2 }
      anchors.set(cell.id, middle)
      // a rule without a stroke shows nothing but its words
      if (keys.strokeColor === 'none') {
        if (!text) return []
        const size = keys.fontSize ? clampNumber(number(keys.fontSize), 1, 400) : VERTEX_FONT_SIZE
        const words = { ...wordsBlock(text, size, box.width, middle), ...turned }
        return [
          {
            ...lettering(keys, VERTEX_FONT_SIZE),
            ...words,
            id: made,
            type: 'text',
            color: '#ffffff',
            align: 'center',
            text,
          } as Shape,
        ]
      }
      const rule = {
        id: made,
        type: 'arrow',
        x: 0,
        y: 0,
        width: 1,
        height: 1,
        color: stroke ?? '#253247',
        points: [],
        ...(text ? { label: text.slice(0, 200), ...lettering(keys, VERTEX_FONT_SIZE) } : {}),
        ...(keys.dashed === '1' ? { dash: 'dash' } : {}),
        strokeWidth: keys.strokeWidth
          ? clampNumber(number(keys.strokeWidth), 0.1, 64)
          : EDGE_STROKE_WIDTH,
      } as ArrowShape
      const path = down
        ? [
            { x: middle.x, y: box.y },
            { x: middle.x, y: box.y + box.height },
          ]
        : [
            { x: box.x, y: middle.y },
            { x: box.x + box.width, y: middle.y },
          ]
      const ends = turn ? path.map((point) => turnedAbout(middle, point, turn)) : path
      return [lineThrough(rule, ends, { start: false, end: false })]
    }
    const picture = pictures.get(cell.id)
    if (picture) {
      ids.set(cell.id, made)
      // the bitmap fills the cell, so the object is the cell: its box, its turn, its ports
      const image = { ...box, ...turned, id: made, type: 'image', color: '#ffffff', src: picture }
      if (!text) return [image as Shape]
      const group = id()
      // draw.io's image style sets the words under the picture unless the cell says otherwise
      const where = labelPlace(keys, names.includes('image') ? 'bottom' : 'middle')
      return [{ ...image, group } as Shape, labelled(box, text, keys, turn, group, where)]
    }
    const stack = stacks.get(cell.id)
    if (stack) {
      ids.set(cell.id, made)
      const body = hexColor(keys.swimlaneFillColor)
      const shape = {
        ...libraryShape(stack.table ? 'entity' : 'umlClass', made, box),
        ...paint,
        ...turned,
        text: stack.text,
      } as Shape
      // the title's fill is the cell's; the rows stand on the fill of its body
      if (body) {
        shape.color = body
        delete shape.noFill
      }
      // the title's weight and place are the title's alone: the rows are set as rows
      delete shape.bold
      delete shape.align
      return [tallEnough(shape)]
    }
    if (laned.has(cell.id)) return []
    const pool = pools.get(cell.id)
    if (pool) {
      const strip = keys.startSize === undefined ? START : number(keys.startSize)
      const sizes = pool.lanes.map((lane) =>
        clampNumber(number(lane.geometry?.attrs[pool.rows ? 'height' : 'width']), 1, 1e7),
      )
      const title = text ? POOL_TITLE : 0
      const parts = swimlaneShapes(
        {
          title: text || undefined,
          lanes: pool.lanes.map((lane) => htmlText(lane.value).slice(0, 20000)),
          orientation: pool.rows ? 'horizontal' : 'vertical',
          origin: { x: box.x, y: pool.rows ? box.y - title : box.y + strip - title },
          laneSize: {
            length: pool.rows ? box.width : Math.max(1, box.height - strip),
            thickness: sizes,
          },
        },
        id,
      )
      const lanes = parts.filter((part) => part.type === 'lane')
      pool.lanes.forEach((lane, index) => {
        ids.set(lane.id, lanes[index].id)
        const filled = hexColor(lane.keys.fillColor)
        if (filled) lanes[index].color = filled
      })
      ids.set(cell.id, parts[0].id)
      if (text && fill) parts[0].color = fill
      const top = Math.min(...parts.map((part) => part.y))
      const bottom = Math.max(...parts.map((part) => part.y + part.height))
      const right = Math.max(...parts.map((part) => part.x + part.width))
      const whole = { ...parts[0], x: box.x, y: top, width: right - box.x, height: bottom - top }
      wholes.set(cell.id, whole)
      return parts
    }
    if (names.includes('swimlane')) {
      ids.set(cell.id, made)
      return [{ ...box, ...paint, id: made, type: 'frame' } as Shape]
    }
    ids.set(cell.id, made)
    // words that run bottom to top: the box on its side, turned a quarter back
    const lying = {
      x: box.x + (box.width - box.height) / 2,
      y: box.y + (box.height - box.width) / 2,
      width: box.height,
      height: box.width,
    }
    const upward = keys.horizontal === '0' && text !== ''
    // a box with cells of its own, or one styled as a container, carries what lies in it
    const holds = !parted && (kids.has(cell.id) || keys.container === '1') ? { holds: true } : {}
    const quarter = { rotation: (turn + 270) % 360 }
    if (names.includes('text')) {
      if (upward) sideways.add(cell.id)
      const placed = upward ? { ...lying, ...quarter } : { ...box, ...turned }
      return [{ ...placed, ...paint, id: made, type: 'text' } as Shape]
    }
    const name: ShapeName = parted
      ? 'umlClass'
      : names.includes('ellipse')
        ? 'ellipse'
        : names.includes('rhombus')
          ? 'diamond'
          : names.includes('triangle')
            ? 'triangle'
            : ((keys.shape === 'singleArrow' ? POINTING[keys.direction ?? ''] : undefined) ??
              libraryName(keys.shape) ??
              (keys.rounded === '1' ? 'rounded' : 'rectangle'))
    const plain = libraryShape(name, made, lying)
    const kind = plain.type === 'rectangle' ? (plain.shape ?? 'rectangle') : plain.type
    // only a shape that looks the same on its side
    if (upward && ['rectangle', 'rounded', 'ellipse', 'diamond'].includes(kind)) {
      sideways.add(cell.id)
      return [
        { ...plain, ...paint, ...quarter, ...(plain.type === 'rectangle' ? holds : {}) } as Shape,
      ]
    }
    // A double arrow that runs up and down is the library's on its side; its words stay level,
    // so they are a text of their own on it.
    if (name === 'arrowDouble' && (keys.direction === 'north' || keys.direction === 'south')) {
      sideways.add(cell.id)
      const arrow = { ...plain, ...paint, ...quarter, text: '' }
      if (!text) return [arrow as Shape]
      const group = id()
      return [{ ...arrow, group } as Shape, labelled(box, text, keys, turn, group, 'middle')]
    }
    const def = LIBRARY[name]
    if ('glyph' in def) {
      // A symbol fills its cell, its words on it, under it or over it as the style says. The
      // board's own symbol keeps a band of its box for them, so this one is drawn as the
      // icon's outlines in the cell's box: its size, turn and ports are the cell's.
      const where = labelPlace(keys, 'middle')
      const outside = where !== 'middle'
      const symbol = {
        ...box,
        strokeWidth: 1.6,
        ...paint,
        ...turned,
        id: made,
        type: 'rectangle',
        text: outside ? '' : text,
        outline: iconOutline(def.glyph),
      }
      if (!text || !outside) return [symbol as Shape]
      const group = id()
      return [{ ...symbol, group } as Shape, labelled(box, text, keys, turn, group, where)]
    }
    // draw.io fills its start state dark where the style names no fill
    const dark = name === 'startState' && !fill && !paint.noFill ? { color: '#000000' } : {}
    const shape = { ...libraryShape(name, made, box), ...paint, ...dark, ...turned } as Shape
    if (shape.type === 'rectangle') Object.assign(shape, holds)
    return [parted ? tallEnough(shape) : shape]
  })
  // a line to a row of a class or table goes to the object the row is part of
  for (const [row, stack] of absorbed) {
    const made = ids.get(stack)
    if (made) ids.set(row, made)
  }
  const edged = (shape: Shape) => ['frame', 'lane', 'pool'].includes(shape.type)
  const connectable = new Set(drawn.filter((shape) => !edged(shape)).map((s) => s.id))
  const arrows = cells.flatMap((cell): Shape[] => {
    if (!cell.edge) return []
    const { keys } = cell
    const base = home(cell)
    const given = (name: string) =>
      cell.geometry?.children.find((child) => child.name === 'mxPoint' && child.attrs.as === name)
    const held = (attached: string | undefined) =>
      wholes.get(attached ?? '') ?? drawn.find((item) => item.id === ids.get(attached ?? ''))
    // draw.io keeps an end's last loose place in the file after the end is attached, and
    // ignores it
    const end = (name: string, attached: string | undefined): Point | undefined => {
      const shape = held(attached)
      if (shape) return { x: shape.x + shape.width / 2, y: shape.y + shape.height / 2 }
      const anchor = anchors.get(attached ?? '')
      if (anchor) return anchor
      const point = given(name)
      return point && { x: base.x + number(point.attrs.x), y: base.y + number(point.attrs.y) }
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
    // draw.io's end markers as the board's; one it has no like of is the open head
    const heads = (key: 'startArrow' | 'endArrow', fallback: string): LineEnd => {
      const name = keys[key] ?? fallback
      const hollow = keys[key === 'startArrow' ? 'startFill' : 'endFill'] === '0'
      if (name === 'none') return 'none'
      if (/^block/.test(name)) return hollow ? 'hollowTriangle' : 'triangle'
      if (/^diamond/.test(name)) return hollow ? 'hollowDiamond' : 'diamond'
      if (name === 'oval' || name === 'circle') return hollow ? 'hollowOval' : 'oval'
      return MARKERS[name] ?? 'open'
    }
    const labelCell = htmlText(cell.value) ? undefined : labels.get(cell.id)
    const label = (htmlText(cell.value) || htmlText(labelCell?.value ?? '')).slice(0, 200)
    const elbow = /orthogonal|elbow|entityRelation/.test(keys.edgeStyle ?? '')
    const port = (x: string | undefined, y: string | undefined): Port | undefined =>
      x === undefined || y === undefined || x === '' || y === ''
        ? undefined
        : { x: clampNumber(number(x), 0, 1), y: clampNumber(number(y), 0, 1) }
    // a port of a box kept on its side is the same place on the turned box
    const kept = (cellId: string | undefined, at: Port | undefined) =>
      at && sideways.has(cellId ?? '') ? { x: 1 - at.y, y: at.x } : at
    const exit = from ? port(keys.exitX, keys.exitY) : undefined
    const entry = to ? port(keys.entryX, keys.entryY) : undefined
    const fromAt = kept(cell.source, exit)
    const toAt = kept(cell.target, entry)
    // a label's place along the edge: draw.io keeps it from -1 (start) to 1 (end)
    const along = labelCell ? labelCell.geometry?.attrs.x : cell.geometry?.attrs.x
    const labelAt = along && number(along) ? clampNumber((number(along) + 1) / 2, 0, 1) : undefined
    // draw.io wraps an edge label only when its style says so
    const wraps = (labelCell?.keys ?? keys).whiteSpace === 'wrap'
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
      ...(fromAt ? { fromAt } : {}),
      ...(toAt ? { toAt } : {}),
      ...(label
        ? {
            label,
            ...lettering(labelCell?.keys ?? keys, EDGE_FONT_SIZE),
            ...(labelAt !== undefined ? { labelAt } : {}),
            ...(wraps ? {} : { nowrap: true }),
          }
        : {}),
      ...(keys.dashed === '1' ? { dash: 'dash' } : {}),
      strokeWidth: keys.strokeWidth
        ? clampNumber(number(keys.strokeWidth), 0.1, 64)
        : EDGE_STROKE_WIDTH,
      ...(JUMPS[keys.jumpStyle ?? ''] ? { jump: JUMPS[keys.jumpStyle!] } : {}),
    } as ArrowShape
    const source = held(cell.source)
    const target = held(cell.target)
    const heading = { start: heads('startArrow', 'none'), end: heads('endArrow', 'classic') }
    if (elbow && waypoints.length) {
      // an orthogonal edge through waypoints: its runs and turns become the bends of a held
      // straight line, and where it leaves and enters become its ports, so it stays square
      // a box kept on its side is met as it stands in the drawing
      const standing = (cellId: string | undefined, shape: Shape) =>
        sideways.has(cellId ?? '')
          ? {
              ...shape,
              x: shape.x + (shape.width - shape.height) / 2,
              y: shape.y + (shape.height - shape.width) / 2,
              width: shape.height,
              height: shape.width,
            }
          : shape
      const leave = source && sideToward(standing(cell.source, source), waypoints[0], exit)
      const enter =
        target && sideToward(standing(cell.target, target), waypoints[waypoints.length - 1], entry)
      const ends = [leave?.point ?? start, ...waypoints, enter?.point ?? stop]
      const square = orthogonal(ends, leave?.across ?? true, enter?.across ?? true)
      const { route: _elbow, ...straight } = arrow
      const ported = {
        ...straight,
        ...(from && leave ? { fromAt: kept(cell.source, leave.at) } : {}),
        ...(to && enter ? { toAt: kept(cell.target, enter.at) } : {}),
      } as ArrowShape
      return [lineThrough(ported, square, heading)]
    }
    const path = [start, ...waypoints, stop]
    // A line ends at the edge of what it joins, as draw.io draws it. A swimlane is a frame or
    // a lane, which holds no line, and a bent line is held through its bends, so the line is cut at
    // their edge here rather than left reaching into their middle.
    const cut = (shape: Shape | undefined) =>
      shape && (edged(shape) || waypoints.length > 0) ? shape : undefined
    const first = cut(source)
    const last = cut(target)
    // a turned object is cut on its box as it stands, not on the upright one
    const edge = (shape: Shape, toward: Point) => {
      const at = edgePoint(shape, uprightPoint(shape, toward))
      return boxPoint(shape, (at.x - shape.x) / shape.width, (at.y - shape.y) / shape.height)
    }
    if (first) path[0] = edge(first, path[1])
    if (last) path[path.length - 1] = edge(last, path[path.length - 2])
    return [lineThrough(arrow, path, heading)]
  })
  const shapes = [...drawn, ...arrows]
  return shapes.length ? shapes : undefined
}
