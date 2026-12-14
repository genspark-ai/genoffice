import type { Point } from '../shared/board'

export interface Box extends Point {
  width: number
  height: number
}
export interface Camera extends Point {
  zoom: number
}

export function boxBetween(a: Point, b: Point): Box {
  return {
    x: Math.min(a.x, b.x),
    y: Math.min(a.y, b.y),
    width: Math.max(1, Math.abs(b.x - a.x)),
    height: Math.max(1, Math.abs(b.y - a.y)),
  }
}

export interface Turned extends Box {
  rotation?: number
}

// quarter turns come out exact, so a box on its side still sits on whole units
function turn(degrees: number): { cos: number; sin: number } {
  const quarter = degrees / 90
  if (Number.isInteger(quarter)) {
    const at = ((quarter % 4) + 4) % 4
    return { cos: [1, 0, -1, 0][at], sin: [0, 1, 0, -1][at] }
  }
  const angle = (degrees * Math.PI) / 180
  return { cos: Math.cos(angle), sin: Math.sin(angle) }
}

export function turnedPoint(point: Point, about: Point, degrees: number): Point {
  if (!degrees) return point
  const { cos, sin } = turn(degrees)
  const dx = point.x - about.x
  const dy = point.y - about.y
  return { x: about.x + dx * cos - dy * sin, y: about.y + dx * sin + dy * cos }
}

/** The upright box around the object as it stands. */
export function extent(shape: Turned): Box {
  if (!shape.rotation) return shape
  const by = turn(shape.rotation)
  const cos = Math.abs(by.cos)
  const sin = Math.abs(by.sin)
  const width = shape.width * cos + shape.height * sin
  const height = shape.width * sin + shape.height * cos
  return {
    x: shape.x + (shape.width - width) / 2,
    y: shape.y + (shape.height - height) / 2,
    width,
    height,
  }
}

export function bounds(shapes: readonly Turned[]): Box {
  if (!shapes.length) return { x: 0, y: 0, width: 1, height: 1 }
  let left = Infinity,
    top = Infinity,
    right = -Infinity,
    bottom = -Infinity
  for (const turned of shapes) {
    const shape = extent(turned)
    left = Math.min(left, shape.x)
    top = Math.min(top, shape.y)
    right = Math.max(right, shape.x + shape.width)
    bottom = Math.max(bottom, shape.y + shape.height)
  }
  return { x: left, y: top, width: right - left, height: bottom - top }
}

export function overlaps(a: Box, b: Box): boolean {
  return (
    a.x <= b.x + b.width && a.x + a.width >= b.x && a.y <= b.y + b.height && a.y + a.height >= b.y
  )
}

export function worldPoint(screen: Point, camera: Camera): Point {
  return { x: (screen.x - camera.x) / camera.zoom, y: (screen.y - camera.y) / camera.zoom }
}

export function zoomAt(camera: Camera, screen: Point, requested: number): Camera {
  const zoom = Math.min(4, Math.max(0.1, requested))
  const world = worldPoint(screen, camera)
  return { x: screen.x - world.x * zoom, y: screen.y - world.y * zoom, zoom }
}

export function fitTo(box: Box, width: number, height: number): Camera {
  const zoom = Math.max(0.1, Math.min(1.5, (width - 160) / box.width, (height - 110) / box.height))
  return {
    x: (width - box.width * zoom) / 2 - box.x * zoom,
    y: (height - box.height * zoom) / 2 - box.y * zoom,
    zoom,
  }
}
