import type { Editor } from '@tiptap/core'
import { navigateToBlock } from './ai/doc-nav'

import {
  isBackward,
  scrollScreens,
  scrolledTo,
  viewError,
  viewOk,
  viewZoomed,
  viewTimes,
  type Scroller,
  type ViewRequest,
  type ViewZoom,
  type ZoomResult,
} from '@genoffice/ui/view-control'

/** Request/reply the shell relays from `genoffice open --block`, `genoffice selection` and voice control. */
export type ControlRequest =
  | { cmd: 'goto'; target: { kind: string; block?: number } }
  | { cmd: 'selection' }
  | { cmd: 'view'; view: ViewRequest }

/** What moving the view needs from the app. The caret stays where it is, as it does under the wheel. */
export interface DocsViewHost {
  scroller: () => HTMLElement | null
  /** the scroll offset that puts each paper's top edge in view; null in a view that draws no pages */
  pageTops: () => number[] | null
  zoom: (to: ViewZoom) => ZoomResult
}

/** 1-based page whose paper is at or above `y` */
const pageAt = (tops: number[], y: number): number => {
  let page = 1
  for (let i = 1; i < tops.length; i++) if (tops[i]! <= y) page = i + 1
  return page
}

function viewDocs(view: ViewRequest, host: DocsViewHost): ControlReply {
  if ('zoom' in view) return viewZoomed(host.zoom(view.zoom))
  if ('sheet' in view) return viewError('unsupported', 'a document has pages, not worksheets')
  const el: Scroller | null = host.scroller()
  if (!el) return { status: 'not_ready' }
  const tops = host.pageTops()
  // the page under the middle of the window is the one the status bar names
  const where = (): string =>
    tops
      ? `page ${pageAt(tops, el.scrollTop + el.clientHeight / 2)} of ${tops.length}`
      : scrolledTo(el.scrollTop, el.scrollHeight - el.clientHeight)
  const show = (page: number): ControlReply => {
    const from = el.scrollTop
    el.scrollTop = tops![page - 1]!
    return viewOk(Math.abs(el.scrollTop - from) >= 1, `page ${page} of ${tops!.length}`)
  }
  if ('page' in view) {
    if (!tops) return viewError('unsupported', 'this view draws no pages: scroll it instead')
    if (!Number.isInteger(view.page) || view.page < 1 || view.page > tops.length) {
      return viewError('out_of_range', `there is no page ${view.page}: ${where()}`)
    }
    return show(view.page)
  }
  if (tops && (view.step === 'next' || view.step === 'previous')) {
    // counted from the paper at the top of the window: zoomed out, the middle is pages further on
    const from = pageAt(tops, el.scrollTop + 1)
    const by = viewTimes(view.times) * (isBackward(view.step) ? -1 : 1)
    return show(Math.min(tops.length, Math.max(1, from + by)))
  }
  return viewOk(scrollScreens(el, view.step, view.times), where())
}

export type ControlReply =
  | { status: 'ok'; result: Record<string, unknown> }
  | { status: 'not_ready' }
  | {
      status: 'error'
      error: { reason: string; message: string; detail?: Record<string, unknown> }
    }

export function handleDocsControl(
  req: ControlRequest,
  editor: Editor | null,
  loaded: boolean,
  host?: DocsViewHost,
): ControlReply {
  if (!editor || !loaded) return { status: 'not_ready' }
  if (req.cmd === 'view') return host ? viewDocs(req.view, host) : { status: 'not_ready' }
  const doc = editor.state.doc
  if (req.cmd === 'selection') {
    const { from, to, empty } = editor.state.selection
    const lastIndex = doc.childCount - 1
    // a caret after the last node resolves to childCount; `to` is exclusive, so a
    // whole-paragraph selection ends on the next block's boundary
    const first = Math.min(doc.resolve(from).index(0), lastIndex)
    const last = empty ? first : Math.min(doc.resolve(Math.max(from, to - 1)).index(0), lastIndex)
    return {
      status: 'ok',
      result: {
        blocks: [first, Math.max(first, last)],
        text: empty ? '' : doc.textBetween(from, to, '\n'),
        collapsed: empty,
      },
    }
  }
  const { block } = req.target
  if (block === undefined || !Number.isInteger(block) || block < 0 || block >= doc.childCount) {
    return {
      status: 'error',
      error: {
        reason: 'out_of_range',
        message: `block ${block} is out of range (the document has ${doc.childCount} blocks)`,
        detail: { valid_range: `0-${doc.childCount - 1}` },
      },
    }
  }
  navigateToBlock(editor, block)
  return { status: 'ok', result: { block, type: doc.child(block).type.name } }
}
