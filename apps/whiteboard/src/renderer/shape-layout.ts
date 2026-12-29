import type { Shape } from '../shared/board'
import { GLYPH_LABEL, header, shapeDef } from './shape-library'
import { LANE_HEADER } from './swimlanes'

export const LINE = 1.35
const RULE = /^\s*-{3,}\s*$/
const SECTION_PAD = 4
export const SECTION_SIDE = 8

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

/** How an object is drawn: which outline it takes and the block its text is laid out in. */
export function layoutOf(shape: Shape) {
  const { type, width, height } = shape
  const frame = type === 'frame'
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
  const area = glyph
    ? { x: 0, y: Math.max(0, height - GLYPH_LABEL) + 4, width, height: 0 }
    : lane
      ? { x: 4, y: 4, width: width - 8, height: LANE_HEADER - 8 }
      : type === 'pool'
        ? { x: 8, y: 4, width: width - 16, height: height - 8 }
        : heading
          ? { x: 4, y: 0, width: width - 8, height: Math.min(heading.height, height) }
          : (outline?.text?.(width, height) ?? {
              x: padding,
              y: frame ? -26 : padding,
              width: width - padding * 2,
              height: frame ? 24 : height - padding * 2,
            })
  // where text stands in a block with room above or below it; a title, a label under a
  // symbol and free text have none
  const fixed = Boolean(glyph) || lane || frame || type === 'pool' || textOnly
  const vertical = (!fixed && shape.valign) || (centered ? 'middle' : 'top')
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
  }
}
