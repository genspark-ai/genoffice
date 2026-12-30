import { lineEnds, linkedPage, textOf, turnOf, type Canvas, type Shape } from '../shared/board'
import { branchOf, themeOf } from '../renderer/mind-map'
import { libraryEntry } from '../renderer/shape-library'
import { framesAround, laneAt } from '../renderer/swimlanes'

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
  font?: string
  fontSize?: number
  /** degrees clockwise */
  rotation?: number
  from?: string
  to?: string
  /** on a connector that is a branch of a mind map */
  branch?: true
  /** on the central topic of a mind map: the structure it is laid out in */
  mindMap?: string
  theme?: string
  /** on any other topic: the topic it hangs from */
  parent?: string
  markers?: string[]
  labels?: string[]
  /** on a topic that carries a picture over its words: the size it is shown at */
  picture?: { width: number; height: number }
  /** how many objects a collapsed topic keeps off the page */
  folded?: number
  /** on a frame that is a summary: the side of its topics its brace is on */
  summary?: string
  /** the frame or container the object stands in, the smallest of several */
  frame?: string
  /** the outline's colour, or "none" */
  stroke?: string
  strokeWidth?: number
  dash?: string
  noFill?: true
  textColor?: string
  bold?: true
  /** on a connector: how it runs, and what each end shows when it is not a plain arrow */
  route?: string
  startHead?: string
  endHead?: string
  /** on a connector end that is attached to nothing: where it is */
  start?: { x: number; y: number }
  end?: { x: number; y: number }
  /** what the object opens: an address, or a page of the board counted from 1 */
  link?: string
  page?: number
}

export interface DescribeScope {
  ids?: ReadonlySet<string>
  /** the ids of the board's pages in order, by which a link to one is read */
  pages?: readonly string[]
  maxObjects?: number
  maxText?: number
  /** characters kept per object */
  maxEach?: number
}

/** The objects as a model or a command sees them: where, what kind, what they say. */
export function describeBoard(
  board: Pick<Canvas, 'shapes'>,
  scope: DescribeScope = {},
): BoardObject[] {
  const { ids, maxObjects = 200, maxEach = 1000 } = scope
  let remaining = scope.maxText ?? 12000
  const lanes = board.shapes.filter((shape) => shape.type === 'lane')
  // the topics of the mind maps: what each hangs from by a branch
  const parent = new Map<string, string>()
  for (const shape of board.shapes)
    if (shape.type === 'arrow' && shape.branch && shape.from && shape.to)
      parent.set(shape.to, shape.from)
  // a collapsed topic keeps its branches with it
  const collapsed = board.shapes.filter((shape) =>
    branchOf(shape).some((kept) => kept.type === 'arrow' && kept.branch && kept.from === shape.id),
  )
  const central = new Set(
    [...parent.values(), ...collapsed.map((shape) => shape.id)].filter((id) => !parent.has(id)),
  )
  const frames = framesAround(board.shapes)
  const linkOf = (shape: Shape) => {
    const page = linkedPage(shape.link)
    if (!page) return shape.link ? { link: shape.link.slice(0, 300) } : {}
    const at = scope.pages?.indexOf(page) ?? -1
    // a page the reader cannot number is still a link
    return at < 0 ? { link: shape.link } : { page: at + 1 }
  }
  const lineOf = (shape: Shape) => {
    if (shape.type !== 'arrow') return {}
    const ends = lineEnds(shape)
    const [first, last] = [shape.points[0], shape.points[shape.points.length - 1]]
    const at = (point: { x: number; y: number }) => ({
      x: Math.round(shape.x + point.x),
      y: Math.round(shape.y + point.y),
    })
    return {
      ...(shape.route && shape.route !== 'straight' ? { route: shape.route } : {}),
      ...(ends.start !== 'none' ? { startHead: ends.start } : {}),
      ...(ends.end !== 'open' ? { endHead: ends.end } : {}),
      ...(shape.from ? {} : { start: at(first) }),
      ...(shape.to ? {} : { end: at(last) }),
    }
  }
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
      ...(shape.font ? { font: shape.font } : {}),
      ...(shape.fontSize ? { fontSize: Math.round(shape.fontSize) } : {}),
      ...(turnOf(shape) ? { rotation: Math.round(turnOf(shape)) } : {}),
      ...(shape.type === 'arrow' && shape.from ? { from: shape.from } : {}),
      ...(shape.type === 'arrow' && shape.to ? { to: shape.to } : {}),
      ...(shape.type === 'arrow' && shape.branch ? { branch: true as const } : {}),
      ...(central.has(shape.id) ? { mindMap: shape.structure ?? 'map' } : {}),
      ...(central.has(shape.id) && themeOf(board.shapes, shape.id)
        ? { theme: themeOf(board.shapes, shape.id) }
        : {}),
      ...(parent.has(shape.id) ? { parent: parent.get(shape.id) } : {}),
      ...(shape.marks?.length ? { markers: shape.marks } : {}),
      ...(shape.labels?.length ? { labels: shape.labels } : {}),
      ...(shape.picture
        ? {
            picture: {
              width: Math.round(shape.picture.width),
              height: Math.round(shape.picture.height),
            },
          }
        : {}),
      ...(shape.folded?.length ? { folded: shape.folded.length } : {}),
      ...(shape.type === 'frame' && shape.summary ? { summary: shape.summary } : {}),
      ...(frames.has(shape.id) ? { frame: frames.get(shape.id)!.id } : {}),
      ...(shape.stroke ? { stroke: shape.stroke } : {}),
      ...(shape.strokeWidth ? { strokeWidth: shape.strokeWidth } : {}),
      ...(shape.dash ? { dash: shape.dash } : {}),
      ...(shape.noFill ? { noFill: true as const } : {}),
      ...(shape.textColor ? { textColor: shape.textColor } : {}),
      ...(shape.bold ? { bold: true as const } : {}),
      ...lineOf(shape),
      ...linkOf(shape),
    })
  }
  return objects
}
