import {
  isBackward,
  scrollScreens,
  viewError,
  viewOk,
  viewZoomed,
  viewTimes,
  type ViewRequest,
  type ViewZoom,
  type ZoomResult,
} from '@genoffice/ui/view-control'

/** Request/reply the shell relays from `genoffice open --page`, `genoffice selection` and voice control. */
export type ControlRequest =
  | { cmd: 'goto'; target: { kind: string; page?: number } }
  | { cmd: 'selection' }
  | { cmd: 'view'; view: ViewRequest }

export type ControlReply =
  | { status: 'ok'; result: Record<string, unknown> }
  | { status: 'not_ready' }
  | {
      status: 'error'
      error: { reason: string; message: string; detail?: Record<string, unknown> }
    }

export interface PdfControlState {
  loaded: boolean
  pageCount: number
  currentPage: number
  scrollToPage: (page: number) => void
  selectedText: () => string
  scroller: () => HTMLElement | null
  /** the page the scroll position is on now, before the scroll event has updated `currentPage` */
  pageNow: () => number
  /** the page at the top of the window: zoomed out, `pageNow` is pages further on */
  pageAtTop: () => number
  /** the first page of the row `dir` rows away: a pair moves together in two-page mode */
  stepPage: (page: number, dir: 1 | -1) => number
  zoom: (to: ViewZoom) => ZoomResult
}

function viewPdf(view: ViewRequest, state: PdfControlState): ControlReply {
  const where = (page: number): string => `page ${page} of ${state.pageCount}`
  if ('zoom' in view) return viewZoomed(state.zoom(view.zoom))
  if ('sheet' in view) return viewError('unsupported', 'a PDF has pages, not worksheets')
  const el = state.scroller()
  if (!el) return { status: 'not_ready' }
  const show = (page: number): ControlReply => {
    const top = el.scrollTop
    state.scrollToPage(page)
    return viewOk(Math.abs(el.scrollTop - top) >= 1, where(page))
  }
  if ('page' in view) {
    const { page } = view
    if (!Number.isInteger(page) || page < 1 || page > state.pageCount) {
      return viewError('out_of_range', `there is no page ${page}: ${where(state.pageNow())}`)
    }
    return show(page)
  }
  if (view.step === 'next' || view.step === 'previous') {
    let page = state.pageAtTop()
    for (let n = viewTimes(view.times); n > 0; n--) {
      page = state.stepPage(page, isBackward(view.step) ? -1 : 1)
    }
    return show(page)
  }
  const moved = scrollScreens(el, view.step, view.times)
  return viewOk(moved, where(state.pageNow()))
}

export function handlePdfControl(req: ControlRequest, state: PdfControlState): ControlReply {
  if (!state.loaded || state.pageCount === 0) return { status: 'not_ready' }
  if (req.cmd === 'view') return viewPdf(req.view, state)
  if (req.cmd === 'selection') {
    const text = state.selectedText()
    return { status: 'ok', result: { page: state.currentPage, ...(text ? { text } : {}) } }
  }
  const { page } = req.target
  if (page === undefined || !Number.isInteger(page) || page < 1 || page > state.pageCount) {
    return {
      status: 'error',
      error: {
        reason: 'out_of_range',
        message: `page ${page} is out of range (the document has ${state.pageCount} pages)`,
        detail: { valid_range: `1-${state.pageCount}` },
      },
    }
  }
  state.scrollToPage(page)
  return { status: 'ok', result: { page } }
}
