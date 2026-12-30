import { textOf, type Shape } from '../shared/board'
import { placeAmong } from './ai/diagram-layout'
import { branchOf, mindMapOf, structureOf } from './mind-map'
import { labelRoom } from './shape-layout'

export type OutlineRow = {
  id: string
  depth: number
  text: string
  /** how many topics the topic is collapsed over */
  folded: number
  /** how many topics hang from it on the board */
  kids: number
}

/** The mind map of the topic as an outline: its topics from the central one down, a row each. */
export function outlineOf(shapes: readonly Shape[], id: string): OutlineRow[] | undefined {
  const map = mindMapOf(shapes, id)
  if (!map) return
  const byId = new Map(shapes.map((shape) => [shape.id, shape]))
  const middle = (shape: Shape) => ({
    x: shape.x + shape.width / 2,
    y: shape.y + (shape.height + labelRoom(shape)) / 2,
  })
  const structure = structureOf(shapes, id) ?? 'map'
  const center = middle(byId.get(map.root)!)
  const rows: OutlineRow[] = []
  const walk = (topic: string, depth: number) => {
    const shape = byId.get(topic)
    if (!shape) return
    const folded = branchOf(shape).filter((item) => item.type !== 'arrow').length
    rows.push({
      id: topic,
      depth,
      text: textOf(shape) ?? '',
      folded,
      kids: map.children.get(topic)?.length ?? 0,
    })
    // the lines are in the order the structure of the map has its topics on the board
    const among = placeAmong(structure, topic === map.root, center)
    const kids = (map.children.get(topic) ?? []).flatMap((kid) => byId.get(kid) ?? [])
    // around the central topic of a map the right side is read first, then the left
    const side = (kid: Shape) =>
      structure === 'map' && topic === map.root && middle(kid).x < center.x ? 1 : 0
    const order = (a: Shape, b: Shape) => side(a) - side(b) || among(middle(a)) - among(middle(b))
    for (const kid of kids.sort(order)) walk(kid.id, depth + 1)
  }
  walk(map.root, 0)
  return rows
}
