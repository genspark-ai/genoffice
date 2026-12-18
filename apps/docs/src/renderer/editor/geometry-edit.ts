import { pageFramesFromGaps, paperTopsOf } from './pagination-gaps'

/** A direct layout gesture needs its final paper geometry before the next paint. */
export const COMMIT_GEOMETRY = 'commitDocumentGeometry'

/** Retain the previous page and gesture preview until the new layout is visible. */
export const HOLD_GEOMETRY_PAINT = 'holdGeometryPaint'

export interface GeometryPaintHold {
  release(): void
  revealPicture?: boolean
}

/** Pin this paper to the same client position across the committed layout. */
export interface GeometryPaperAnchor {
  index: number
  left: number
  top: number
}

/** The actual paper and margin origins for a visible object, in client pixels. */
export function dragPaperAt(pm: HTMLElement, top: number, zoom: number) {
  const wrap = pm.closest<HTMLElement>('.page-wrap')
  if (!wrap) return
  // Mixed-width papers are placed from the paginator's cuts. The DOM gaps
  // can lack that placement, so read the same sheets the editor paints.
  const sheets = wrap.querySelectorAll<HTMLElement>(':scope > .page-sheets > .page-sheet')
  for (const sheet of sheets) {
    const { left, right, top: paperTop, bottom } = sheet.getBoundingClientRect()
    if (top < paperTop - 0.5 || top >= bottom) continue
    const margin = (side: string) =>
      (parseFloat(sheet.style.getPropertyValue(`--crop-${side}`)) || 0) * zoom
    return {
      index: Number(sheet.dataset.paperIndex),
      left,
      right,
      top: paperTop,
      bottom,
      marginLeft: left + margin('left'),
      marginRight: right - margin('right'),
      marginTop: paperTop + margin('top'),
    }
  }
  if (sheets.length) return
  const origin = wrap.getBoundingClientRect()
  const frames = pageFramesFromGaps(wrap, zoom)
  const margins = paperTopsOf(pm, zoom)
  if (frames.length !== margins.length + 1) return
  const y = (top - origin.top) / zoom
  const index = frames.findIndex((frame) => y >= frame.top - 0.5 && y < frame.bottom)
  if (index < 0) return
  const frame = frames[index]
  const style = getComputedStyle(pm)
  const ml = index === 0 ? parseFloat(style.paddingLeft) || 0 : margins[index - 1].ml
  const mr =
    (index === 0 ? undefined : margins[index - 1].mr) ?? (parseFloat(style.paddingRight) || 0)
  const mt = index === 0 ? parseFloat(style.paddingTop) || 0 : margins[index - 1].mt
  const left = origin.left + frame.left * zoom
  const right = left + frame.width * zoom
  const paperTop = origin.top + frame.top * zoom
  return {
    index,
    left,
    right,
    top: paperTop,
    bottom: origin.top + frame.bottom * zoom,
    marginLeft: left + ml * zoom,
    marginRight: right - mr * zoom,
    marginTop: paperTop + mt * zoom,
  }
}
