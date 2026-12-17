import type { Shape } from '../shared/board'

/** Every unlocked object named opens `link`, or nothing; the list itself when none of them changes. */
export function withLink(shapes: Shape[], ids: ReadonlySet<string>, link?: string): Shape[] {
  let changed = false
  const next = shapes.map((shape) => {
    if (!ids.has(shape.id) || shape.locked || shape.link === link) return shape
    changed = true
    const { link: _link, ...rest } = shape
    return (link ? { ...rest, link } : rest) as Shape
  })
  return changed ? next : shapes
}
