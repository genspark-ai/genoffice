import type { Shape, SummarySide } from '../shared/board'
import { midpoint } from './connectors'
import { bounds, type Box } from './geometry'
import { GLYPH_LABEL, header, shapeDef } from './shape-library'
import { LANE_HEADER } from './swimlanes'
import { marksWidth } from '../shared/mind-markers'

export const LINE = 1.35
const RULE = /^\s*-{3,}\s*$/
const SECTION_PAD = 4
export const SECTION_SIDE = 8
/** The labels of a topic: a row of them under it. */
export const LABELS = { gap: 4, height: 18, size: 11, pad: 6, apart: 4 }
const labelWidth = (label: string): number =>
  Array.from(label).reduce((sum, char) => sum + (char.codePointAt(0)! > 255 ? 1 : 0.6), 0) *
  LABELS.size
/**
 * The labels under an object, each where it stands from the object's corner: in rows no wider
 * than the object, a label too long for a row cut short.
 */
export function labelRows(shape: Shape): { text: string; x: number; y: number; width: number }[] {
  const most = Math.max(shape.width, LABELS.pad * 2 + LABELS.size * 2)
  let [x, y] = [0, shape.height + LABELS.gap]
  return (shape.labels ?? []).map((label) => {
    let text = label
    if (labelWidth(text) + LABELS.pad * 2 > most) {
      const chars = Array.from(label)
      while (chars.length > 1 && labelWidth(`${chars.join('')}\u2026`) + LABELS.pad * 2 > most)
        chars.pop()
      text = `${chars.join('')}\u2026`
    }
    const width = Math.min(labelWidth(text) + LABELS.pad * 2, most)
    if (x > 0 && x + width > most) [x, y] = [0, y + LABELS.height + LABELS.apart]
    const at = { text, x, y, width }
    x += width + LABELS.apart
    return at
  })
}
/** How far under an object its labels reach. */
export function labelRoom(shape: Shape): number {
  const last = labelRows(shape).at(-1)
  return last ? last.y + LABELS.height - shape.height : 0
}
/** Where the labels under an object stand: nothing for one without any. */
export function labelsBox(shape: Shape): { x: number; y: number; width: number; height: number }[] {
  const rows = labelRows(shape)
  if (!rows.length) return []
  const width = Math.max(...rows.map((row) => row.x + row.width))
  return [{ x: shape.x, y: shape.y + shape.height, width, height: labelRoom(shape) }]
}

/** The brace of a summary: how far it stands off what it is around, and how deep it is. */
export const BRACE = { off: 4, deep: 12, name: 6, wide: 200, tall: 28 }

/** The brace a summary draws along its side of a box, pointing away from it. */
export function bracePath(side: SummarySide, width: number, height: number): string {
  const across = side === 'right' || side === 'left'
  const long = across ? height : width
  const out = side === 'right' || side === 'down' ? 1 : -1
  const from = (side === 'right' ? width : side === 'down' ? height : 0) + out * BRACE.off
  const half = BRACE.deep / 2
  const turn = Math.min(half, long / 4)
  // along the side `a`, away from it `b`
  const at = (a: number, b: number) =>
    across
      ? `${+(from + out * b).toFixed(2)} ${+a.toFixed(2)}`
      : `${+a.toFixed(2)} ${+(from + out * b).toFixed(2)}`
  return [
    `M${at(0, 0)}`,
    `Q${at(0, half)} ${at(turn, half)}`,
    `L${at(long / 2 - turn, half)}`,
    `Q${at(long / 2, half)} ${at(long / 2, BRACE.deep)}`,
    `Q${at(long / 2, half)} ${at(long / 2 + turn, half)}`,
    `L${at(long - turn, half)}`,
    `Q${at(long, half)} ${at(long, 0)}`,
  ].join('')
}

// where the name of a summary is written: beyond the point of its brace
function summaryArea(side: SummarySide, width: number, height: number) {
  const far = BRACE.off + BRACE.deep + BRACE.name
  return side === 'right'
    ? { x: width + far, y: height / 2 - BRACE.tall / 2, width: BRACE.wide, height: BRACE.tall }
    : side === 'left'
      ? {
          x: -far - BRACE.wide,
          y: height / 2 - BRACE.tall / 2,
          width: BRACE.wide,
          height: BRACE.tall,
        }
      : {
          x: width / 2 - BRACE.wide / 2,
          y: side === 'down' ? height + far : -far - BRACE.tall,
          width: BRACE.wide,
          height: BRACE.tall,
        }
}

// where the label of a line wraps (ShapeView), and the room round its words
export const LINE_LABEL = { wide: 160, pad: 12 }

// about the room the label of a line takes, which may stand out past the line's own box
function lineLabelBox(shape: Extract<Shape, { type: 'arrow' }>) {
  if (!shape.label) return []
  const size = shape.fontSize ?? 14
  const long = shape.label.split('\n').map((line) => (labelWidth(line) / LABELS.size) * size)
  const most = shape.nowrap ? Infinity : LINE_LABEL.wide
  const rows = long.reduce((sum, width) => sum + Math.max(1, Math.ceil(width / most)), 0)
  const width = Math.min(most, Math.max(...long)) + LINE_LABEL.pad
  const height = rows * size * LINE + 6
  const at = midpoint(shape.points, shape.labelAt)
  return [{ x: shape.x + at.x - width / 2, y: shape.y + at.y - height / 2, width, height }]
}

/**
 * About where what an object draws outside its own box stands: the labels under a topic, the
 * label of a line, the brace and the name of a summary. Nothing for an object that draws nothing there.
 */
export function overhang(shape: Shape): { x: number; y: number; width: number; height: number }[] {
  if (shape.type === 'arrow') return lineLabelBox(shape)
  if (shape.type !== 'frame' || !shape.summary) return labelsBox(shape)
  const summary = shape.summary
  const area = summaryArea(summary, shape.width, shape.height)
  const words = Math.min(
    BRACE.wide,
    Math.max(
      0,
      ...shape.text
        .split('\n')
        .map((line) => (labelWidth(line) / LABELS.size) * (shape.fontSize ?? 16)),
    ),
  )
  const x =
    summary === 'left'
      ? area.x + area.width - words
      : summary === 'right'
        ? area.x
        : area.x + (area.width - words) / 2
  const left = Math.min(x, summary === 'left' ? -BRACE.off - BRACE.deep : 0)
  // a name of more lines than its place holds is written on past it, away from the brace
  const size = shape.fontSize ?? 16
  const rows = shape.text
    .split('\n')
    .reduce(
      (sum, line) =>
        sum + Math.max(1, Math.ceil(((labelWidth(line) / LABELS.size) * size) / BRACE.wide)),
      0,
    )
  const more = Math.max(0, rows * size * LINE - area.height)
  const above = summary === 'up' ? more : summary === 'down' ? 0 : more / 2
  const top = Math.min(area.y - above, summary === 'up' ? -BRACE.off - BRACE.deep : 0)
  const right = Math.max(x + words, summary === 'right' ? shape.width + BRACE.off + BRACE.deep : 0)
  const bottom = Math.max(
    area.y + area.height + more - above,
    summary === 'down' ? shape.height + BRACE.off + BRACE.deep : 0,
  )
  return [{ x: shape.x + left, y: shape.y + top, width: right - left, height: bottom - top }]
}

/** The area objects take with what they draw outside their own boxes. */
export const drawnBounds = (shapes: readonly Shape[]): Box =>
  bounds([...shapes, ...shapes.flatMap(overhang)])

export interface Sections {
  size: number
  // each line of the text where it is written, from the top of the box; the name's are `title`
  rows: { y: number; text: string; title: boolean }[]
  // how far down each line between two sections is drawn
  rules: number[]
  // where the last section ends
  bottom: number
}

/**
 * A class or table as its text divides it: the name on top, then a section for every line of
 * dashes, one member to a line. Nothing where the shape is not such a one or has no such line.
 */
export function sectionsOf(shape: Shape, text?: string): Sections | undefined {
  if (shape.type !== 'rectangle' || shape.outline) return
  const def = shapeDef(shape)
  if (!def || !('sections' in def) || !def.sections) return
  const lines = (text ?? shape.text).split('\n')
  if (!lines.some((line) => RULE.test(line))) return
  const size = shape.fontSize ?? 16
  const row = size * LINE
  const rows: Sections['rows'] = []
  const rules: number[] = []
  let top = 0
  let section: string[] = []
  const close = (last: boolean) => {
    const title = rules.length === 0
    const tall = section.length * row + SECTION_PAD * 2
    // the name keeps the band an unparted shape gives it, its lines in the middle
    const height = title ? Math.max(header(shape.height), tall) : tall
    const first = top + (title ? (height - section.length * row) / 2 : SECTION_PAD)
    section.forEach((line, index) => rows.push({ y: first + index * row, text: line, title }))
    top += height
    if (!last) rules.push(top)
    section = []
  }
  for (const line of lines) {
    if (RULE.test(line)) close(false)
    else section.push(line)
  }
  close(true)
  return { size, rows, rules, bottom: top }
}

/**
 * How tall a parted shape must be to hold every row; nothing for a shape that is not parted.
 * The name's band is a share of the height, so the rows are laid out again at each height tried.
 */
export function sectionsHeight(shape: Shape): number | undefined {
  const bottom = (height: number) => sectionsOf({ ...shape, height } as Shape)?.bottom
  if (bottom(shape.height) === undefined) return
  let height = shape.height
  for (let pass = 0; pass < 8; pass++) {
    const needed = bottom(height)!
    if (needed <= height) return height
    height = Math.ceil(needed)
  }
  // the band stops growing with the box, so the rows as they lie in a very tall one always fit
  return Math.ceil(bottom(1e6)!)
}

export const rulesPath = (rules: number[], width: number): string =>
  rules.map((y) => `M0 ${+y.toFixed(2)}H${+width.toFixed(2)}`).join('')

// between a topic's picture and its words
export const PICTURE_GAP = 6
const PICTURE_PAD = 12

/** How much taller and how wide at least a topic is for the picture it carries. */
export function pictureRoom(picture?: { width: number; height: number }) {
  return picture
    ? { width: picture.width + PICTURE_PAD * 2, height: picture.height + PICTURE_GAP }
    : { width: 0, height: 0 }
}

/**
 * Where the picture of a topic is drawn, from the topic's corner: in the middle across, at the
 * top of its text block, smaller where the topic has been made too small for it.
 */
export function pictureBox(shape: Shape, block: { y: number; height: number }) {
  const { picture } = shape
  if (!picture) return
  const scale = Math.min(
    1,
    Math.max(1, shape.width - PICTURE_PAD * 2) / picture.width,
    Math.max(1, block.height - PICTURE_GAP) / picture.height,
  )
  const width = picture.width * scale
  const height = picture.height * scale
  return { x: (shape.width - width) / 2, y: block.y, width, height }
}

/** How an object is drawn: which outline it takes and the block its text is laid out in. */
export function layoutOf(shape: Shape) {
  const { type, width, height } = shape
  const frame = type === 'frame'
  const summary = shape.type === 'frame' ? shape.summary : undefined
  const heading = shape.type === 'frame' ? shape.container?.heading : undefined
  const textOnly = type === 'text'
  const filled = type === 'note' || type === 'comment'
  // an imported size comes with its own text block, so the board's roomy padding gives way
  const sized = shape.fontSize !== undefined && !shape.roomy
  const size = shape.fontSize ?? (textOnly ? 24 : 16)
  const padding = sized ? (textOnly ? 0 : Math.min(12, Math.max(2, size / 3))) : textOnly ? 3 : 12
  const lane = type === 'lane'
  const drawn = type === 'rectangle' ? shape.outline : undefined
  const def = drawn ? undefined : shapeDef(shape)
  const glyph = def && 'glyph' in def ? def.glyph : undefined
  const outline = def && 'path' in def ? def : undefined
  const centered =
    type === 'rectangle' ||
    type === 'ellipse' ||
    type === 'diamond' ||
    type === 'pool' ||
    heading !== undefined ||
    lane ||
    (textOnly && shape.align !== undefined && !shape.roomy)
  // a diamond's or ellipse's text area is narrower than its box
  const inset = type === 'diamond' ? width / 6 : type === 'ellipse' ? width / (sized ? 24 : 12) : 0
  // the markers of a topic stand before its words
  const marksAllowed = 'text' in shape && !glyph && !lane && !frame && type !== 'pool'
  const marks = marksAllowed ? marksWidth(shape.marks?.length ?? 0) : 0
  const block = glyph
    ? { x: 0, y: Math.max(0, height - GLYPH_LABEL) + 4, width, height: 0 }
    : lane
      ? { x: 4, y: 4, width: width - 8, height: LANE_HEADER - 8 }
      : type === 'pool'
        ? { x: 8, y: 4, width: width - 16, height: height - 8 }
        : heading
          ? { x: 4, y: 0, width: width - 8, height: Math.min(heading.height, height) }
          : summary
            ? summaryArea(summary, width, height)
            : (outline?.text?.(width, height) ?? {
                x: padding,
                y: frame ? -26 : padding,
                width: width - padding * 2,
                height: frame ? 24 : height - padding * 2,
              })
  // the picture of a topic stands over its words
  const picture = marksAllowed ? pictureBox(shape, block) : undefined
  const under = picture ? Math.min(block.height, picture.height + PICTURE_GAP) : 0
  const area = {
    ...block,
    x: block.x + marks,
    width: block.width - marks,
    y: block.y + under,
    height: block.height - under,
  }
  // where text stands in a block with room above or below it; a title, a label under a
  // symbol and free text have none
  const fixed = Boolean(glyph) || lane || frame || type === 'pool' || textOnly
  // the name of a summary grows away from its brace
  const vertical =
    (!fixed && shape.valign) ||
    (summary === 'up' ? 'bottom' : centered || (summary && summary !== 'down') ? 'middle' : 'top')
  // the name of a summary starts at its brace
  const nameSide = summary
    ? ({ left: 'right', right: 'left', down: 'center', up: 'center' } as const)[summary]
    : undefined
  return {
    vertical,
    frame,
    textOnly,
    filled,
    sized,
    size,
    lane,
    drawn,
    def,
    glyph,
    outline,
    centered,
    inset,
    area,
    marks,
    picture,
    summary,
    nameSide,
  }
}
