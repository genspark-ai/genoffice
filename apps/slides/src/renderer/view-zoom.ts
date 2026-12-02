/** The View › Zoom dialog's fixed choices, as PowerPoint lists them. */
export const VIEW_ZOOM_PERCENTS = [400, 200, 100, 66, 50, 33] as const

export type ViewZoomChoice = 'fit' | number

/** The percent typed into the field, or null when it is not a number the view can take. */
export function parseZoomPercent(text: string, min: number, max: number): number | null {
  const t = text.trim().replace(/%$/, '')
  if (!/^\d+(\.\d+)?$/.test(t)) return null
  const percent = Number(t)
  return percent >= min * 100 && percent <= max * 100 ? percent : null
}

/**
 * The room Fit measures: the box without its scrollbars. Fit hides them, so a
 * fit taken while a larger zoom still shows them would come out smaller than
 * the same fit taken on the settled view.
 */
export function fitViewport(el: {
  offsetWidth: number
  offsetHeight: number
  clientLeft: number
  clientTop: number
}): { w: number; h: number } {
  return { w: el.offsetWidth - 2 * el.clientLeft, h: el.offsetHeight - 2 * el.clientTop }
}
