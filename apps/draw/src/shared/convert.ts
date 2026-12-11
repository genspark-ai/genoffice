import { drawioPageModel } from './drawio-pages'
import { ROOT_CELLS } from './mxfile'

export interface ExcalidrawElement {
  id: string
  type: string
  x: number
  y: number
  width: number
  height: number
  [key: string]: unknown
}

export interface ExcalidrawScene {
  elements: ExcalidrawElement[]
  appState: Record<string, unknown>
  files: Record<string, unknown>
}

export interface ConvertResult<T> {
  data: T
  warnings: string[]
}

type Style = Record<string, string>

function parseXml(xml: string): Document | null {
  const doc = new DOMParser().parseFromString(xml, 'text/xml')
  return doc.getElementsByTagName('parsererror').length ? null : doc
}

function parseStyle(value: string | null): Style {
  const style: Style = {}
  for (const entry of (value ?? '').split(';')) {
    const trimmed = entry.trim()
    if (!trimmed) continue
    const index = trimmed.indexOf('=')
    if (index === -1) style[trimmed] = ''
    else style[trimmed.slice(0, index)] = trimmed.slice(index + 1)
  }
  return style
}

function number(value: string | null | undefined, fallback: number): number {
  const parsed = Number.parseFloat(value ?? '')
  return Number.isFinite(parsed) ? parsed : fallback
}

function cssColor(value: string | undefined, fallback: string): string {
  const color = value?.trim()
  if (!color) return fallback
  if (color === 'none') return 'transparent'
  if (/^#[0-9a-f]{3,8}$/i.test(color)) return color
  if (/^(?:rgb|hsl)a?\(/i.test(color)) return color
  if (/^[a-z]+$/i.test(color)) return color
  return fallback
}

function htmlToText(value: string): string {
  if (!value) return ''
  const withBreaks = value
    .replace(/<br\s*\/?>/gi, '\n')
    .replace(/<\/(?:div|p|li|tr|h[1-6])>/gi, '\n')
  return withBreaks
    .replace(/<[^>]*>/g, '')
    .replace(/\u00a0/g, ' ')
    .replace(/\n{3,}/g, '\n\n')
    .trim()
}

function seedFor(text: string): number {
  let hash = 2166136261
  for (let index = 0; index < text.length; index++) {
    hash ^= text.charCodeAt(index)
    hash = Math.imul(hash, 16777619)
  }
  return Math.abs(hash) % 2_000_000_000
}

function textLines(text: string): number {
  return Math.max(1, text.split('\n').length)
}

export function newBaseElement(
  type: string,
  id: string,
  x: number,
  y: number,
  width: number,
  height: number,
): ExcalidrawElement {
  return {
    id,
    type,
    x,
    y,
    width,
    height,
    angle: 0,
    strokeColor: '#1e1e1e',
    backgroundColor: 'transparent',
    fillStyle: 'solid',
    strokeWidth: 2,
    strokeStyle: 'solid',
    roughness: 0,
    opacity: 100,
    groupIds: [],
    frameId: null,
    roundness: null,
    seed: seedFor(id) + 1,
    version: 1,
    versionNonce: seedFor(`${id}:nonce`),
    isDeleted: false,
    boundElements: [] as { type: string; id: string }[],
    updated: 1,
    link: null,
    locked: false,
  }
}

interface Vertex {
  id: string
  label: string
  style: Style
  x: number
  y: number
  width: number
  height: number
  rotation: number
  center: { x: number; y: number }
}

function readCellLabel(cell: Element): string {
  const value = cell.getAttribute('value') ?? ''
  if (value) return htmlToText(value)
  const wrapper = cell.parentElement
  return wrapper && /^(?:userobject|object)$/i.test(wrapper.tagName)
    ? htmlToText(wrapper.getAttribute('label') ?? '')
    : ''
}

function readVertex(cell: Element): Vertex | undefined {
  const id = cell.getAttribute('id')
  if (!id) return undefined
  const geometry = cell.getElementsByTagName('mxGeometry')[0]
  if (!geometry) return undefined
  const width = Math.max(1, number(geometry.getAttribute('width'), 120))
  const height = Math.max(1, number(geometry.getAttribute('height'), 60))
  const x = number(geometry.getAttribute('x'), 0)
  const y = number(geometry.getAttribute('y'), 0)
  const style = parseStyle(cell.getAttribute('style'))
  return {
    id,
    label: readCellLabel(cell),
    style,
    x,
    y,
    width,
    height,
    rotation: number(style.rotation, 0),
    center: { x: x + width / 2, y: y + height / 2 },
  }
}

function readPoint(parent: Element, selector: string): { x: number; y: number } | undefined {
  const points = Array.from(parent.getElementsByTagName('mxPoint'))
  const point = points.find((item) => item.getAttribute('as') === selector)
  if (!point) return undefined
  return { x: number(point.getAttribute('x'), 0), y: number(point.getAttribute('y'), 0) }
}

function readWaypoints(geometry: Element): { x: number; y: number }[] {
  const array = Array.from(geometry.children).find(
    (child) => child.tagName === 'Array' && child.getAttribute('as') === 'points',
  )
  if (!array) return []
  return Array.from(array.getElementsByTagName('mxPoint')).map((point) => ({
    x: number(point.getAttribute('x'), 0),
    y: number(point.getAttribute('y'), 0),
  }))
}

function rotateBy(x: number, y: number, radians: number): { x: number; y: number } {
  return {
    x: x * Math.cos(radians) - y * Math.sin(radians),
    y: x * Math.sin(radians) + y * Math.cos(radians),
  }
}

function vertexRadians(vertex: Vertex): number {
  return (vertex.rotation * Math.PI) / 180
}

/** A normalized connection constraint such as exitX=0.5;exitY=1. */
function connectionConstraint(
  vertex: Vertex,
  style: Style,
  side: 'source' | 'target',
): { x: number; y: number } | undefined {
  const x = side === 'source' ? style.exitX : style.entryX
  const y = side === 'source' ? style.exitY : style.entryY
  if (x === undefined && y === undefined) return undefined
  const local = rotateBy(
    (number(x, 0.5) - 0.5) * vertex.width,
    (number(y, 0.5) - 0.5) * vertex.height,
    vertexRadians(vertex),
  )
  return { x: vertex.center.x + local.x, y: vertex.center.y + local.y }
}

/** The outline point of a shape along the ray from its center toward `toward`. */
function perimeterPoint(
  vertex: Vertex,
  toward: { x: number; y: number },
): { x: number; y: number } {
  const dx = toward.x - vertex.center.x
  const dy = toward.y - vertex.center.y
  if (dx === 0 && dy === 0) return vertex.center
  const radians = vertexRadians(vertex)
  const inverse = rotateBy(dx, dy, -radians)
  const rx = vertex.width / 2
  const ry = vertex.height / 2
  const type = vertexType(vertex)
  const scale =
    type === 'ellipse'
      ? 1 / Math.hypot(inverse.x / rx, inverse.y / ry)
      : type === 'diamond'
        ? 1 / (Math.abs(inverse.x) / rx + Math.abs(inverse.y) / ry)
        : 1 / Math.max(Math.abs(inverse.x) / rx, Math.abs(inverse.y) / ry)
  const local = rotateBy(inverse.x * scale, inverse.y * scale, radians)
  return { x: vertex.center.x + local.x, y: vertex.center.y + local.y }
}

function vertexType(vertex: Vertex): 'rectangle' | 'ellipse' | 'diamond' | 'text' | 'image' {
  const style = vertex.style
  if (style.shape === 'image' || style.image) return 'image'
  if (style.shape === 'ellipse' || 'ellipse' in style) return 'ellipse'
  if (style.shape === 'rhombus' || 'rhombus' in style) return 'diamond'
  if (style.shape === 'text' || ('text' in style && !style.fillColor && !style.strokeColor))
    return 'text'
  return 'rectangle'
}

function boundText(
  vertex: Vertex,
  textId: string,
  containerId: string,
  text: string,
): ExcalidrawElement {
  const fontSize = Math.max(8, number(vertex.style.fontSize, 14))
  const width = Math.max(20, vertex.width - 16)
  const height = Math.max(fontSize * 1.25, textLines(text) * fontSize * 1.25)
  return {
    ...newBaseElement(
      'text',
      textId,
      vertex.x + (vertex.width - width) / 2,
      vertex.y + (vertex.height - height) / 2,
      width,
      height,
    ),
    text,
    originalText: text,
    fontSize,
    fontFamily: 2,
    textAlign: 'center',
    verticalAlign: 'middle',
    containerId,
    lineHeight: 1.25,
    baseline: fontSize,
    autoResize: false,
  }
}

/** Convert the selected draw.io page into an Excalidraw scene. */
export function drawioToExcalidraw(
  xml: string,
  pageIndex = 0,
): ConvertResult<{ elements: ExcalidrawElement[] }> {
  const warnings: string[] = []
  const model = drawioPageModel(xml, pageIndex)
  const doc = parseXml(model)
  if (!doc) throw new Error('The draw.io diagram is not valid XML.')

  const cells = Array.from(doc.getElementsByTagName('mxCell'))
  const vertices = new Map<string, Vertex>()
  for (const cell of cells) {
    if (cell.getAttribute('vertex') !== '1') continue
    const vertex = readVertex(cell)
    if (vertex) vertices.set(vertex.id, vertex)
  }

  const elements: ExcalidrawElement[] = []
  const textByContainer = new Map<string, string>()

  for (const vertex of vertices.values()) {
    const type = vertexType(vertex)
    if (type === 'image') {
      warnings.push(`Image cell "${vertex.label || vertex.id}" was kept as a placeholder.`)
      const element = newBaseElement(
        'rectangle',
        vertex.id,
        vertex.x,
        vertex.y,
        vertex.width,
        vertex.height,
      )
      element.backgroundColor = '#eef2f7'
      element.strokeStyle = 'dashed'
      elements.push(element)
      if (vertex.label) {
        const textId = `${vertex.id}-text`
        elements.push(boundText(vertex, textId, vertex.id, vertex.label))
        element.boundElements = [{ type: 'text', id: textId }]
        textByContainer.set(vertex.id, vertex.label)
      }
      continue
    }

    if (type === 'text') {
      const fontSize = Math.max(8, number(vertex.style.fontSize, 14))
      const element: ExcalidrawElement = {
        ...newBaseElement('text', vertex.id, vertex.x, vertex.y, vertex.width, vertex.height),
        text: vertex.label,
        originalText: vertex.label,
        fontSize,
        fontFamily: 2,
        textAlign: 'left',
        verticalAlign: 'top',
        containerId: null,
        lineHeight: 1.25,
        baseline: fontSize,
        autoResize: true,
        strokeColor: cssColor(vertex.style.fontColor, '#1e1e1e'),
      }
      elements.push(element)
      continue
    }

    const element = newBaseElement(type, vertex.id, vertex.x, vertex.y, vertex.width, vertex.height)
    element.strokeColor = cssColor(vertex.style.strokeColor, '#1e1e1e')
    element.backgroundColor = cssColor(
      vertex.style.fillColor,
      type === 'rectangle' ? '#ffffff' : 'transparent',
    )
    element.strokeStyle = vertex.style.dashed === '1' ? 'dashed' : 'solid'
    element.opacity = Math.max(0, Math.min(100, number(vertex.style.opacity, 100)))
    if (type === 'rectangle' && vertex.style.rounded === '1') element.roundness = { type: 3 }
    if (vertex.rotation) element.angle = (vertex.rotation * Math.PI) / 180
    elements.push(element)

    if (vertex.label) {
      const textId = `${vertex.id}-text`
      elements.push(boundText(vertex, textId, vertex.id, vertex.label))
      element.boundElements = [{ type: 'text', id: textId }]
    }
  }

  for (const cell of cells) {
    if (cell.getAttribute('edge') !== '1') continue
    const id = cell.getAttribute('id')
    if (!id) continue
    const geometry = cell.getElementsByTagName('mxGeometry')[0]
    if (!geometry) continue
    const source = cell.getAttribute('source') || undefined
    const target = cell.getAttribute('target') || undefined
    const sourceVertex = source ? vertices.get(source) : undefined
    const targetVertex = target ? vertices.get(target) : undefined
    const sourcePoint = readPoint(geometry, 'sourcePoint')
    const targetPoint = readPoint(geometry, 'targetPoint')
    const waypoints = readWaypoints(geometry)
    const style = parseStyle(cell.getAttribute('style'))

    // draw.io stores sourcePoint/targetPoint and Array points in page
    // coordinates. The geometry's relative flag only affects label offsets, so
    // adding a vertex center here would move every bend point toward (0, 0).
    // Bound terminals are clipped to the shape outline like draw.io does.
    const start =
      (sourceVertex ? connectionConstraint(sourceVertex, style, 'source') : undefined) ??
      (sourceVertex
        ? perimeterPoint(
            sourceVertex,
            waypoints[0] ?? targetVertex?.center ?? targetPoint ?? sourceVertex.center,
          )
        : (sourcePoint ?? { x: 0, y: 0 }))
    const end =
      (targetVertex ? connectionConstraint(targetVertex, style, 'target') : undefined) ??
      (targetVertex
        ? perimeterPoint(
            targetVertex,
            waypoints[waypoints.length - 1] ??
              sourceVertex?.center ??
              sourcePoint ??
              targetVertex.center,
          )
        : (targetPoint ?? sourcePoint ?? start))
    const path = [start, ...waypoints, end]
    if (path.length < 2 || path.every((point) => point.x === start.x && point.y === start.y)) {
      warnings.push('An edge without geometry was skipped.')
      continue
    }

    // mxGraph's default edge style ends with a classic arrow; an explicit
    // endArrow=none is what turns an edge into a plain line.
    const endArrow = style.endArrow === undefined ? true : style.endArrow !== 'none'
    const startArrow = style.startArrow !== undefined && style.startArrow !== 'none'
    const element = newBaseElement(
      endArrow || startArrow ? 'arrow' : 'line',
      id,
      path[0].x,
      path[0].y,
      Math.max(1, Math.abs(path[path.length - 1].x - path[0].x)),
      Math.max(1, Math.abs(path[path.length - 1].y - path[0].y)),
    )
    // Excalidraw 0.18 stores linear points as [x, y] tuples; objects make the
    // whole scene restore with NaN geometry.
    element.points = path.map((point) => [point.x - path[0].x, point.y - path[0].y])
    element.strokeColor = cssColor(style.strokeColor, '#1e1e1e')
    element.strokeStyle = style.dashed === '1' ? 'dashed' : 'solid'
    element.strokeWidth = Math.max(1, number(style.strokeWidth, 2))
    element.startBinding = source ? { elementId: source, focus: 0, gap: 4 } : null
    element.endBinding = target ? { elementId: target, focus: 0, gap: 4 } : null
    element.startArrowhead = startArrow ? 'arrow' : null
    element.endArrowhead = endArrow ? 'arrow' : null
    element.lastCommittedPoint = null
    element.elbowed = false
    element.roundness = null
    element.groupIds = []
    element.backgroundColor = 'transparent'
    element.seed = seedFor(id) + 1

    const label = readCellLabel(cell)
    if (label) {
      const textId = `${id}-text`
      const fontSize = Math.max(8, number(style.fontSize, 14))
      const textWidth = 140
      const textHeight = fontSize * 1.25
      element.boundElements = [{ type: 'text', id: textId }]
      elements.push(element, {
        ...newBaseElement(
          'text',
          textId,
          (start.x + end.x) / 2 - textWidth / 2,
          (start.y + end.y) / 2 - textHeight / 2,
          textWidth,
          textHeight,
        ),
        text: label,
        originalText: label,
        fontSize,
        fontFamily: 2,
        textAlign: 'center',
        verticalAlign: 'middle',
        containerId: id,
        lineHeight: 1.25,
        baseline: fontSize,
        autoResize: false,
        strokeColor: cssColor(style.fontColor, '#1e1e1e'),
      })
    } else {
      elements.push(element)
    }
  }

  return { data: { elements }, warnings }
}

function styleString(entries: Array<[string, string | number | undefined]>): string {
  return entries
    .filter(([, value]) => value !== undefined && value !== '')
    .map(([key, value]) => (value === '' ? key : `${key}=${value}`))
    .join(';')
}

function colorValue(value: unknown, fallback: string): string {
  return typeof value === 'string' && value && value !== 'transparent' ? value : fallback
}

function escapeCellValue(label: string): string {
  return label
    .replace(/&/g, '&amp;')
    .replace(/"/g, '&quot;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
}

/** Convert Excalidraw elements into a one-page draw.io document. */
export function excalidrawToDrawio(
  elements: readonly ExcalidrawElement[],
): ConvertResult<{ xml: string }> {
  const warnings: string[] = []
  const live = elements.filter((element) => !element.isDeleted)
  const byId = new Map(live.map((element) => [element.id, element]))
  const boundText = new Map<string, string>()
  for (const element of live) {
    if (element.type === 'text' && typeof element.containerId === 'string') {
      const text = typeof element.text === 'string' ? element.text : ''
      if (!boundText.has(element.containerId)) boundText.set(element.containerId, text)
    }
  }

  const cells: string[] = []
  let skipped = 0
  const groups = new Set<string>()

  for (const element of live) {
    if (element.type === 'text' && typeof element.containerId === 'string') continue
    if (Array.isArray(element.groupIds) && element.groupIds.length) groups.add(element.id)
    const id = String(element.id || `el-${cells.length}`)
    const x = number(String(element.x), 0)
    const y = number(String(element.y), 0)
    const width = Math.max(1, number(String(element.width), 1))
    const height = Math.max(1, number(String(element.height), 1))
    const label =
      boundText.get(element.id) ??
      (element.type === 'text' && typeof element.text === 'string' ? element.text : '')
    const rotation = Math.round(((number(String(element.angle), 0) * 180) / Math.PI) * 100) / 100

    if (element.type === 'arrow' || element.type === 'line') {
      const points = Array.isArray(element.points) ? element.points : []
      const absolute = points.map((point) => {
        if (Array.isArray(point)) {
          return {
            x: x + number(String((point as [number, number])[0]), 0),
            y: y + number(String((point as [number, number])[1]), 0),
          }
        }
        const item = point as { x?: number; y?: number }
        return { x: x + number(String(item.x), 0), y: y + number(String(item.y), 0) }
      })
      if (absolute.length < 2) {
        warnings.push('An Excalidraw line without points was skipped.')
        continue
      }
      const source = (element.startBinding as { elementId?: string } | null)?.elementId
      const target = (element.endBinding as { elementId?: string } | null)?.elementId
      const boundSource = source && byId.has(source) ? source : undefined
      const boundTarget = target && byId.has(target) ? target : undefined
      const style = styleString([
        ['endArrow', element.endArrowhead ? 'classic' : 'none'],
        ['startArrow', element.startArrowhead ? 'classic' : 'none'],
        ['html', '1'],
        ['rounded', '0'],
        ['strokeColor', colorValue(element.strokeColor, '#1e1e1e')],
        ['strokeWidth', number(String(element.strokeWidth), 2)],
        ['dashed', element.strokeStyle === 'dashed' ? '1' : undefined],
        ['opacity', number(String(element.opacity), 100)],
      ])
      // draw.io reads mxPoint coordinates as page coordinates for both bound
      // and floating edges. Writing them relative to the source vertex center
      // collapses every bend onto one point near the page origin.
      const waypoints = absolute.slice(1, -1)
      const pointXml = (point: { x: number; y: number }) =>
        `<mxPoint x="${point.x}" y="${point.y}"/>`
      const arrayXml = waypoints.length
        ? `<Array as="points">${waypoints.map(pointXml).join('')}</Array>`
        : ''
      const terminalsXml =
        (boundSource
          ? ''
          : `<mxPoint x="${absolute[0].x}" y="${absolute[0].y}" as="sourcePoint"/>`) +
        (boundTarget
          ? ''
          : `<mxPoint x="${absolute[absolute.length - 1].x}" y="${absolute[absolute.length - 1].y}" as="targetPoint"/>`)
      const geometry = boundSource
        ? `<mxGeometry relative="1" as="geometry">${terminalsXml}${arrayXml}</mxGeometry>`
        : `<mxGeometry relative="0" as="geometry">${terminalsXml}${arrayXml}</mxGeometry>`
      const bindings =
        (boundSource ? ` source="${boundSource.replace(/"/g, '&quot;')}"` : '') +
        (boundTarget ? ` target="${boundTarget.replace(/"/g, '&quot;')}"` : '')
      const valueAttr = label ? ` value="${escapeCellValue(label)}"` : ''
      cells.push(
        `<mxCell id="${id.replace(/"/g, '&quot;')}"${valueAttr} style="${style}" edge="1" parent="1"${bindings}>${geometry}</mxCell>`,
      )
      continue
    }

    const type = element.type
    if (type === 'freedraw' || type === 'embed' || type === 'iframe' || type === 'webembed') {
      skipped++
      continue
    }

    let shapeStyle: string
    if (type === 'ellipse') shapeStyle = 'ellipse;whiteSpace=wrap;html=1;'
    else if (type === 'diamond') shapeStyle = 'rhombus;whiteSpace=wrap;html=1;'
    else if (type === 'text')
      shapeStyle = 'text;html=1;whiteSpace=wrap;align=left;verticalAlign=top;'
    else if (type === 'frame') shapeStyle = 'rounded=0;whiteSpace=wrap;html=1;dashed=1;'
    else shapeStyle = `rounded=${element.roundness ? 1 : 0};whiteSpace=wrap;html=1;`

    if (type === 'image') warnings.push('An Excalidraw image was kept as a rectangle placeholder.')

    const style = styleString([
      ['fillColor', colorValue(element.backgroundColor, type === 'text' ? 'none' : '#ffffff')],
      ['strokeColor', colorValue(element.strokeColor, '#1e1e1e')],
      ['fontColor', colorValue(element.fontColor, '#1e1e1e')],
      [
        'fontSize',
        element.fontSize === undefined ? undefined : number(String(element.fontSize), 14),
      ],
      ['dashed', element.strokeStyle === 'dashed' ? '1' : undefined],
      ['opacity', number(String(element.opacity), 100)],
      ['rotation', rotation || undefined],
    ])
    const value = escapeCellValue(label)
    cells.push(
      `<mxCell id="${id.replace(/"/g, '&quot;')}" value="${value}" style="${shapeStyle}${style}" vertex="1" parent="1"><mxGeometry x="${x}" y="${y}" width="${width}" height="${height}" as="geometry"/></mxCell>`,
    )
  }

  if (skipped) warnings.push(`${skipped} unsupported freehand element(s) were skipped.`)
  if (groups.size) warnings.push('Groups were flattened when converting to draw.io.')

  const model = `<mxGraphModel dx="1000" dy="800" grid="1" gridSize="10" guides="1" tooltips="1" connect="1" arrows="1" fold="1" page="1" pageScale="1" pageWidth="1169" pageHeight="827" math="0" shadow="0"><root>${ROOT_CELLS}${cells.join('')}</root></mxGraphModel>`
  const xml = `<mxfile host="genoffice" agent="AI DRAW-IO"><diagram id="page-1" name="Page-1">${model}</diagram></mxfile>`
  return { data: { xml }, warnings }
}

export function parseExcalidrawFile(text: string): ExcalidrawScene | undefined {
  try {
    const parsed = JSON.parse(text) as unknown
    if (Array.isArray(parsed)) {
      return { elements: parsed as ExcalidrawElement[], appState: {}, files: {} }
    }
    if (parsed && typeof parsed === 'object') {
      const value = parsed as Record<string, unknown>
      if (Array.isArray(value.elements)) {
        return {
          elements: value.elements as ExcalidrawElement[],
          appState:
            value.appState && typeof value.appState === 'object'
              ? (value.appState as Record<string, unknown>)
              : {},
          files:
            value.files && typeof value.files === 'object'
              ? (value.files as Record<string, unknown>)
              : {},
        }
      }
    }
  } catch {
    return undefined
  }
  return undefined
}

export function serializeExcalidrawFile(scene: ExcalidrawScene): string {
  return JSON.stringify(
    {
      type: 'excalidraw',
      version: 2,
      source: 'AI DRAW-IO',
      elements: scene.elements,
      appState: scene.appState,
      files: scene.files,
    },
    null,
    2,
  )
}

const APP_STATE_KEYS = [
  'viewBackgroundColor',
  'gridSize',
  'gridStep',
  'gridModeEnabled',
  'zenModeEnabled',
]

/** Excalidraw's appState carries viewport/collaboration objects we must not persist. */
export function compactAppState(appState: Record<string, unknown> | null): Record<string, unknown> {
  if (!appState) return {}
  const compact: Record<string, unknown> = {}
  for (const key of APP_STATE_KEYS) {
    const value = appState[key]
    if (value !== undefined && typeof value !== 'object') compact[key] = value
  }
  return compact
}
