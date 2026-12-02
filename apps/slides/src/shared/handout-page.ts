import type { HandoutSlidesPerPage } from '@genoffice/pptx-engine'

export type { HandoutSlidesPerPage }

/** Handout Master's six layout buttons, in PowerPoint's order */
export const HANDOUT_PICKS = [2, 3, 4, 6, 9, 'outline'] as const
export type HandoutPick = (typeof HANDOUT_PICKS)[number]

export interface HandoutBox {
  x: number
  y: number
  w: number
  h: number
}

// the part of the handout page its slides share, clear of the header and footer rows
const AREA = { x: 0.08, y: 0.1, w: 0.84, h: 0.8 }
const GAP = 0.04

/**
 * Where the slides sit on a handout page of the given size, row by row:
 * each cell of the layout's grid holds one slide, fitted and centred. Three
 * per page keeps the slides in a column on the left, lines for writing beside them.
 */
export function handoutSlideBoxes(
  perPage: HandoutSlidesPerPage | 'outline',
  pageW: number,
  pageH: number,
  slideRatio: number,
): HandoutBox[] {
  const landscape = pageW > pageH
  const whole = { x: AREA.x * pageW, y: AREA.y * pageH, w: AREA.w * pageW, h: AREA.h * pageH }
  // Slide Outline: the page's body is one area of text, with no slide images
  if (perPage === 'outline') {
    return [
      {
        x: Math.round(whole.x),
        y: Math.round(whole.y),
        w: Math.round(whole.w),
        h: Math.round(whole.h),
      },
    ]
  }
  const [cols, rows] =
    perPage === 1
      ? [1, 1]
      : perPage === 2
        ? landscape
          ? [2, 1]
          : [1, 2]
        : perPage === 3
          ? [2, 3]
          : perPage === 4
            ? [2, 2]
            : perPage === 6
              ? landscape
                ? [3, 2]
                : [2, 3]
              : [3, 3]
  const area = { x: AREA.x * pageW, y: AREA.y * pageH, w: AREA.w * pageW, h: AREA.h * pageH }
  const gap = GAP * Math.min(pageW, pageH)
  const cellW = (area.w - gap * (cols - 1)) / cols
  const cellH = (area.h - gap * (rows - 1)) / rows
  const w = Math.min(cellW, cellH * slideRatio)
  const h = w / slideRatio
  const out: HandoutBox[] = []
  for (let r = 0; r < rows; r++) {
    for (let c = 0; c < cols; c++) {
      if (perPage === 3 && c > 0) continue
      out.push({
        x: Math.round(area.x + c * (cellW + gap) + (cellW - w) / 2),
        y: Math.round(area.y + r * (cellH + gap) + (cellH - h) / 2),
        w: Math.round(w),
        h: Math.round(h),
      })
    }
  }
  return out
}
