import { textOf, turnOf, type Canvas } from '../shared/board'
import { libraryEntry } from '../renderer/shape-library'
import { laneAt } from '../renderer/swimlanes'

export interface BoardObject {
  id: string
  type: string
  x: number
  y: number
  width: number
  height: number
  color: string
  text?: string
  lane?: string
  locked?: true
  group?: string
  fontSize?: number
  /** degrees clockwise */
  rotation?: number
  from?: string
  to?: string
}

export interface DescribeScope {
  ids?: ReadonlySet<string>
  maxObjects?: number
  maxText?: number
  /** characters kept per object */
  maxEach?: number
}

/** The objects as a model or a command sees them: where, what kind, what they say. Pictures are left out. */
export function describeBoard(
  board: Pick<Canvas, 'shapes'>,
  scope: DescribeScope = {},
): BoardObject[] {
  const { ids, maxObjects = 200, maxEach = 1000 } = scope
  let remaining = scope.maxText ?? 12000
  const lanes = board.shapes.filter((shape) => shape.type === 'lane')
  const objects: BoardObject[] = []
  for (const shape of board.shapes) {
    if (objects.length >= maxObjects) break
    if (ids && !ids.has(shape.id)) continue
    const text = textOf(shape)?.slice(0, Math.max(0, Math.min(remaining, maxEach)))
    const lane =
      shape.type === 'lane' || shape.type === 'pool' || shape.type === 'arrow' || !lanes.length
        ? undefined
        : laneAt(lanes, shape)?.text.slice(0, 60)
    remaining -= (text?.length ?? 0) + (lane?.length ?? 0)
    objects.push({
      id: shape.id,
      type: shape.type === 'rectangle' && libraryEntry(shape.shape) ? shape.shape! : shape.type,
      x: Math.round(shape.x),
      y: Math.round(shape.y),
      width: Math.round(shape.width),
      height: Math.round(shape.height),
      color: shape.color,
      ...(text ? { text } : {}),
      ...(lane ? { lane } : {}),
      ...(shape.locked ? { locked: true as const } : {}),
      ...(shape.group ? { group: shape.group } : {}),
      ...(shape.fontSize ? { fontSize: Math.round(shape.fontSize) } : {}),
      ...(turnOf(shape) ? { rotation: Math.round(turnOf(shape)) } : {}),
      ...(shape.type === 'arrow' && shape.from ? { from: shape.from } : {}),
      ...(shape.type === 'arrow' && shape.to ? { to: shape.to } : {}),
    })
  }
  return objects
}
