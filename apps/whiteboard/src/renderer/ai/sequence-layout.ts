import type { ArrowShape, Point, Shape } from '../../shared/board'
import { arrowThrough } from '../connectors'
import { libraryEntry } from '../shape-library'
import { nodeShape } from './diagram-layout'

export interface SequenceSpec {
  title?: string
  // `shape` is a shape-library name, such as user or database; a box otherwise
  participants: { id: string; label: string; shape?: string }[]
  // in the order they happen; a reply is dashed, an asynchronous one has an open head
  messages: { from: string; to: string; text?: string; kind?: 'reply' | 'async' }[]
}

const COLUMN = 240
const HEAD = { width: 168, height: 56 }
const ROW = 52
const LOOP = { out: 56, down: 26 }
const INK = '#253247'

// how many lines the label around an arrow wraps to, a wide character counting for two
function labelLines(text = ''): number {
  const units = Array.from(text).reduce((n, char) => n + (char.codePointAt(0)! > 255 ? 2 : 1), 0)
  return Math.max(1, Math.ceil(units / 22))
}

const line = (id: string, group: string, points: Point[], look: Partial<ArrowShape>): Shape =>
  arrowThrough(
    {
      id,
      type: 'arrow',
      x: 0,
      y: 0,
      width: 1,
      height: 1,
      color: INK,
      points,
      group,
      strokeWidth: 2,
      ...look,
    } as ArrowShape,
    points,
  )

/**
 * A sequence diagram: the participants in a row, a lifeline under each, and the messages
 * between the lifelines from top to bottom. All of it is one group, so it moves as a whole.
 */
export function sequenceShapes(spec: SequenceSpec, origin: Point, id: () => string): Shape[] {
  const group = id()
  const column = new Map<string, number>()
  const heads = spec.participants.flatMap((participant) => {
    if (column.has(participant.id)) return []
    column.set(participant.id, column.size)
    const known = libraryEntry(participant.shape)
    const shape = nodeShape(known ? participant.shape! : 'rectangle', id(), participant.label)
    if (known && 'glyph' in known) return [shape]
    // an outline from the library keeps its look and takes the size of a head
    const drawn = shape.type !== 'rectangle' || Boolean(shape.shape)
    return [{ ...shape, ...HEAD, ...(drawn ? {} : { color: '#bfdbfe' }) }]
  })
  const title: Shape[] = spec.title
    ? [
        {
          id: id(),
          type: 'text',
          x: origin.x,
          y: origin.y,
          width: Math.max(HEAD.width, (heads.length - 1) * COLUMN + HEAD.width),
          height: 40,
          color: '#ffffff',
          bold: true,
          align: 'center',
          text: spec.title,
          group,
        },
      ]
    : []
  const top = origin.y + (title.length ? 60 : 0)
  const tall = Math.max(...heads.map((head) => head.height))
  const middle = (index: number) => origin.x + HEAD.width / 2 + index * COLUMN
  const placed = heads.map((head, index): Shape => ({
    ...head,
    x: middle(index) - head.width / 2,
    y: top + tall - head.height,
    group,
  }))
  let y = top + tall + ROW
  const messages = spec.messages.flatMap((message): Shape[] => {
    const from = column.get(message.from)
    const to = column.get(message.to)
    if (from === undefined || to === undefined) return []
    const look: Partial<ArrowShape> = {
      ...(message.text ? { label: message.text } : {}),
      ...(message.kind === 'reply' ? { dash: 'dash' } : {}),
      ...(message.kind ? {} : { head: 'triangle' }),
    }
    const at = y
    if (from === to) {
      y += ROW + LOOP.down + (labelLines(message.text) - 1) * 19
      const x = middle(from)
      return [
        line(
          id(),
          group,
          [
            { x, y: at },
            { x: x + LOOP.out, y: at },
            { x: x + LOOP.out, y: at + LOOP.down },
            { x, y: at + LOOP.down },
          ],
          look,
        ),
      ]
    }
    y += ROW + (labelLines(message.text) - 1) * 19
    return [
      line(
        id(),
        group,
        [
          { x: middle(from), y: at },
          { x: middle(to), y: at },
        ],
        look,
      ),
    ]
  })
  const lifelines = placed.map((_, index) =>
    line(
      id(),
      group,
      [
        { x: middle(index), y: top + tall + 4 },
        { x: middle(index), y },
      ],
      { color: '#94a3b8', strokeWidth: 1.5, dash: 'dash', ends: 'none' },
    ),
  )
  return [...title, ...lifelines, ...messages, ...placed]
}
