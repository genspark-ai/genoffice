import type { ArrowShape, Point, Shape } from '../../shared/board'
import { bounds, turnedPoint } from '../geometry'
import { libraryShape } from '../shape-library'
import { clampNumber, hexColor, lineThrough } from './look'

type Element = Record<string, unknown>

const IMAGE = /^data:image\/(?:png|jpeg|gif|webp);base64,[A-Za-z0-9+/=]+$/
const text = (value: unknown) => (typeof value === 'string' ? value : '')
const record = (value: unknown): Element | undefined =>
  value && typeof value === 'object' && !Array.isArray(value) ? (value as Element) : undefined

// at most `most` of the points, the first and the last among them
function thinned(points: Point[], most: number): Point[] {
  if (points.length <= most) return points
  const step = (points.length - 1) / (most - 1)
  return Array.from({ length: most }, (_, index) => points[Math.round(index * step)])
}

const REACH = 5e6
const degreesOf = (element: Element) =>
  ((((clampNumber(element.angle, -1e4, 1e4) * 180) / Math.PI) % 360) + 360) % 360

// the points of a stroke on the board, turned about the middle of them as the stroke is
function pathOf(element: Element): Point[] {
  const x = clampNumber(element.x, -REACH, REACH)
  const y = clampNumber(element.y, -REACH, REACH)
  const points = Array.isArray(element.points) ? element.points : []
  const path = points.flatMap((point): Point[] =>
    Array.isArray(point) && typeof point[0] === 'number' && typeof point[1] === 'number'
      ? [
          {
            x: x + clampNumber(point[0], -REACH, REACH),
            y: y + clampNumber(point[1], -REACH, REACH),
          },
        ]
      : [],
  )
  const turn = degreesOf(element)
  if (!turn || path.length < 2) return path
  const box = bounds(path.map((point) => ({ ...point, width: 0, height: 0 })))
  const middle = { x: box.x + box.width / 2, y: box.y + box.height / 2 }
  return path.map((point) => turnedPoint(point, middle, turn))
}

/** An Excalidraw scene as board objects; nothing when the text is not one. */
export function excalidrawShapes(source: string, id: () => string): Shape[] | undefined {
  let scene: Element | undefined
  try {
    scene = record(JSON.parse(source))
  } catch {
    return
  }
  if (scene?.type !== 'excalidraw' || !Array.isArray(scene.elements)) return
  const files = record(scene.files) ?? {}
  const elements = scene.elements.flatMap((item): Element[] => {
    const element = record(item)
    return element && !element.isDeleted && typeof element.id === 'string' ? [element] : []
  })
  const ids = new Map(elements.map((element) => [element.id as string, id()]))
  const groups = new Map<string, string>()
  const held = new Map<string, Element>()
  for (const element of elements)
    if (element.type === 'text' && typeof element.containerId === 'string')
      held.set(element.containerId, element)
  const attachable = new Set(
    elements
      .filter((e) => ['rectangle', 'ellipse', 'diamond', 'image', 'text'].includes(text(e.type)))
      .map((e) => e.id as string),
  )
  const shapes = elements.flatMap((element): Shape[] => {
    const type = text(element.type)
    const own = element.id as string
    if (type === 'text' && held.get(text(element.containerId)) === element) return []
    const outer = Array.isArray(element.groupIds) ? element.groupIds.at(-1) : undefined
    if (typeof outer === 'string' && !groups.has(outer)) groups.set(outer, id())
    const stroke = hexColor(element.strokeColor)
    const fill = hexColor(element.backgroundColor)
    const inner = held.get(own)
    const dash =
      element.strokeStyle === 'dashed' ? 'dash' : element.strokeStyle === 'dotted' ? 'dot' : ''
    const common = {
      id: ids.get(own)!,
      ...(typeof outer === 'string' ? { group: groups.get(outer) } : {}),
      ...(typeof element.strokeWidth === 'number'
        ? { strokeWidth: clampNumber(element.strokeWidth, 0.1, 64) }
        : {}),
      ...(dash ? { dash } : {}),
      ...(element.locked === true ? { locked: true } : {}),
    }
    if (type === 'arrow' || type === 'line' || type === 'freedraw') {
      const path = pathOf(element)
      if (path.length < 2) return []
      if (type === 'freedraw') {
        const points = thinned(path, 12000).map((point) => ({
          x: clampNumber(point.x, -REACH, REACH),
          y: clampNumber(point.y, -REACH, REACH),
        }))
        const left = Math.min(...points.map((p) => p.x))
        const top = Math.min(...points.map((p) => p.y))
        return [
          {
            ...common,
            type: 'pen',
            x: left,
            y: top,
            width: Math.max(1, Math.max(...points.map((p) => p.x)) - left),
            height: Math.max(1, Math.max(...points.map((p) => p.y)) - top),
            color: stroke ?? '#253247',
            points: points.map((p) => ({ x: p.x - left, y: p.y - top })),
          } as Shape,
        ]
      }
      const bound = (binding: unknown) => {
        const target = text(record(binding)?.elementId)
        return attachable.has(target) ? ids.get(target) : undefined
      }
      const from = bound(element.startBinding)
      const to = bound(element.endBinding)
      const label = text(inner?.text).slice(0, 200)
      const arrow = {
        ...common,
        type: 'arrow',
        x: 0,
        y: 0,
        width: 1,
        height: 1,
        color: stroke ?? '#253247',
        points: [],
        ...(from ? { from } : {}),
        ...(to ? { to } : {}),
        ...(element.elbowed === true ? { route: 'elbow' } : {}),
        ...(label ? { label } : {}),
      } as ArrowShape
      return [
        lineThrough(arrow, thinned(path, 64), {
          start: type === 'arrow' && Boolean(element.startArrowhead),
          end: type === 'arrow' && Boolean(element.endArrowhead),
        }),
      ]
    }
    const box = {
      x: clampNumber(element.x, -1e7, 1e7),
      y: clampNumber(element.y, -1e7, 1e7),
      width: clampNumber(element.width, 1, 1e7),
      height: clampNumber(element.height, 1, 1e7),
    }
    const turn = Math.round(degreesOf(element) * 100) / 100
    const turned = turn ? { rotation: turn } : {}
    const size = (from: Element | undefined) =>
      typeof from?.fontSize === 'number' ? { fontSize: clampNumber(from.fontSize, 1, 400) } : {}
    if (type === 'text') {
      const align = element.textAlign
      return [
        {
          ...common,
          ...box,
          ...turned,
          ...size(element),
          type: 'text',
          color: '#ffffff',
          text: text(element.text).slice(0, 20000),
          ...(stroke ? { textColor: stroke } : {}),
          ...(align === 'left' || align === 'center' || align === 'right' ? { align } : {}),
        } as Shape,
      ]
    }
    if (type === 'image') {
      const src = text(record(files[text(element.fileId)])?.dataURL)
      if (!IMAGE.test(src) || src.length > 12_000_000) return []
      return [{ ...common, ...box, ...turned, type: 'image', color: '#ffffff', src } as Shape]
    }
    if (type === 'frame' || type === 'magicframe')
      return [
        {
          ...common,
          ...box,
          type: 'frame',
          color: '#ffffff',
          text: text(element.name).slice(0, 20000),
        } as Shape,
      ]
    if (type !== 'rectangle' && type !== 'ellipse' && type !== 'diamond') return []
    const name = type === 'rectangle' ? (element.roundness ? 'rounded' : 'rectangle') : type
    const inside = hexColor(inner?.strokeColor)
    return [
      {
        ...libraryShape(name, common.id, box),
        ...common,
        ...turned,
        ...size(inner),
        color: fill ?? '#ffffff',
        ...(fill ? {} : { noFill: true }),
        ...(stroke ? { stroke } : {}),
        ...(inside ? { textColor: inside } : {}),
        text: text(inner?.text).slice(0, 20000),
      } as Shape,
    ]
  })
  return shapes.length ? shapes : undefined
}
