import type { Shape } from '../shared/board'
import { GLYPH_LABEL, shapeDef } from './shape-library'
import { LANE_HEADER } from './swimlanes'

/** How an object is drawn: which outline it takes and the block its text is laid out in. */
export function layoutOf(shape: Shape) {
  const { type, width, height } = shape
  const frame = type === 'frame'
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
        : (outline?.text?.(width, height) ?? {
            x: padding,
            y: frame ? -26 : padding,
            width: width - padding * 2,
            height: frame ? 24 : height - padding * 2,
          })
  return {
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
