/**
 * Moving what an open document shows without changing it: the `view` request of
 * `window.__genofficeControl`, which the shell sends for a spoken "next page" or "zoom in".
 */
export type ViewStep = 'down' | 'up' | 'left' | 'right' | 'next' | 'previous' | 'start' | 'end'
export type ViewZoom = 'in' | 'out' | 'fit' | number

export type ViewRequest =
  | { step: ViewStep; times?: number }
  /** 1-based page of a document, or slide of a deck */
  | { page: number }
  | { sheet: string }
  | { zoom: ViewZoom }

export type ViewReply =
  | { status: 'ok'; result: { moved: boolean; at: string } }
  | { status: 'not_ready' }
  | {
      status: 'error'
      error: { reason: string; message: string; detail?: Record<string, unknown> }
    }

export const viewOk = (moved: boolean, at: string): ViewReply => ({
  status: 'ok',
  result: { moved, at },
})

export const viewError = (
  reason: 'out_of_range' | 'unsupported' | 'invalid_argument' | 'sheet_not_found',
  message: string,
  detail?: Record<string, unknown>,
): ViewReply => ({ status: 'error', error: { reason, message, ...(detail ? { detail } : {}) } })

/** A zoom an app applied: the percent it is at now, and whether that is a change (false at either end of its range). */
export interface ZoomResult {
  percent: number
  changed: boolean
}

export const viewZoomed = ({ percent, changed }: ZoomResult): ViewReply =>
  viewOk(changed, `zoom ${percent}%`)

export const viewTimes = (times: number | undefined): number =>
  Math.max(1, Math.min(20, Math.round(Number(times)) || 1))

export const isBackward = (step: ViewStep): boolean =>
  step === 'up' || step === 'left' || step === 'previous'

const OVERLAP = 40

export type Scroller = Pick<
  HTMLElement,
  'scrollTop' | 'scrollLeft' | 'scrollHeight' | 'clientHeight' | 'clientWidth'
>

/** Where a document without pages is scrolled to, in words. */
export function scrolledTo(top: number, range: number): string {
  if (range <= 0 || top <= 0) return 'the top'
  return top >= range - 1 ? 'the end' : `${Math.round((top / range) * 100)}% of the way down`
}

/** What a continuous document (no pages, one zoom in percent) needs to answer a view request. */
export interface FlowViewHost {
  scroller: () => Scroller | null
  zoom: { now: number; min: number; max: number; step: number; set: (percent: number) => void }
}

export function flowZoom(zoom: FlowViewHost['zoom'], to: ViewZoom): ViewReply {
  const clamp = (percent: number): number => Math.min(zoom.max, Math.max(zoom.min, percent))
  const next =
    to === 'fit'
      ? 100
      : typeof to === 'number'
        ? clamp(Math.round(to))
        : clamp(Math.round(zoom.now) + (to === 'in' ? zoom.step : -zoom.step))
  zoom.set(next)
  return viewOk(next !== zoom.now, `zoom ${next}%`)
}

export function viewFlow(view: ViewRequest, host: FlowViewHost): ViewReply {
  if ('zoom' in view) return flowZoom(host.zoom, view.zoom)
  if ('page' in view) return viewError('unsupported', 'this document has no pages: scroll it')
  if ('sheet' in view) return viewError('unsupported', 'this document has no worksheets')
  const el = host.scroller()
  if (!el) return { status: 'not_ready' }
  const moved = scrollScreens(el, view.step, view.times)
  return viewOk(moved, scrolledTo(el.scrollTop, el.scrollHeight - el.clientHeight))
}

/** Scrolls by screenfuls, or to an edge; false when the element was already as far as it goes. */
export function scrollScreens(el: Scroller, step: ViewStep, times?: number): boolean {
  const left = el.scrollLeft
  const top = el.scrollTop
  if (step === 'start') el.scrollTop = 0
  else if (step === 'end') el.scrollTop = el.scrollHeight
  else {
    const sideways = step === 'left' || step === 'right'
    const screen = Math.max(OVERLAP, (sideways ? el.clientWidth : el.clientHeight) - OVERLAP)
    const by = screen * viewTimes(times) * (isBackward(step) ? -1 : 1)
    if (sideways) el.scrollLeft += by
    else el.scrollTop += by
  }
  return Math.abs(el.scrollLeft - left) >= 1 || Math.abs(el.scrollTop - top) >= 1
}

/** The next larger or smaller of an app's zoom stops, or the percent asked for, kept inside them. */
export function zoomStop(stops: readonly number[], now: number, to: 'in' | 'out' | number): number {
  const min = stops[0]!
  const max = stops[stops.length - 1]!
  if (typeof to === 'number') return Math.min(max, Math.max(min, to))
  return to === 'in'
    ? (stops.find((stop) => stop > now + 0.001) ?? max)
    : ([...stops].reverse().find((stop) => stop < now - 0.001) ?? min)
}
