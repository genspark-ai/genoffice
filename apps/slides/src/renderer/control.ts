import type { RenderNode, RenderSlide } from '@genoffice/pptx-render'

import {
  isBackward,
  viewError,
  viewOk,
  viewZoomed,
  viewTimes,
  type ViewRequest,
  type ViewZoom,
  type ZoomResult,
} from '@genoffice/ui/view-control'
import type { ShowNav, ShowRemote } from './show-remote'

/** Request/reply the shell relays from `genoffice open --slide/--el`, `genoffice selection` and voice control. */
export type ControlRequest =
  | { cmd: 'goto'; target: { kind: string; slide?: number; el?: string } }
  | { cmd: 'selection' }
  | { cmd: 'view'; view: ViewRequest }

export type ControlReply =
  | { status: 'ok'; result: Record<string, unknown> }
  | { status: 'not_ready' }
  | {
      status: 'error'
      error: { reason: string; message: string; detail?: Record<string, unknown> }
    }

export interface SlidesControlState {
  slides: RenderSlide[]
  path: string | null
  current: number
  selectedIds: string[]
  setCurrent: (index: number) => void
  setSelectedIds: (ids: string[]) => void
  clearEditing: () => void
  /** a slide show or presenter view is up: the editor's slide is not what shows */
  showRunning: boolean
  /** the running show, once it has mounted */
  show: ShowRemote | null
  /** resolves once the show has taken the step before: its position is read, and the next step starts, from there */
  showSettled: () => Promise<void>
  masterOpen: boolean
  zoom: (to: ViewZoom) => ZoomResult
}

const SHOW_STEPS: Record<string, 'next' | 'prev' | 'first' | 'last'> = {
  down: 'next',
  right: 'next',
  next: 'next',
  up: 'prev',
  left: 'prev',
  previous: 'prev',
  start: 'first',
  end: 'last',
}

async function viewShow(
  view: Exclude<ViewRequest, { sheet: string } | { zoom: unknown }>,
  state: SlidesControlState,
  show: ShowRemote,
): Promise<ControlReply> {
  const count = state.slides.length
  const before = show.at()
  const actions: ShowNav[] =
    'page' in view
      ? [{ type: 'goto', slideNumber: view.page }]
      : Array.from(
          { length: view.step === 'start' || view.step === 'end' ? 1 : viewTimes(view.times) },
          () => ({ type: SHOW_STEPS[view.step]! }),
        )
  for (const [n, action] of actions.entries()) {
    if (n) await state.showSettled()
    const taken = show.nav(action)
    if (taken === 'held') {
      return viewError('unsupported', 'the slide show is not taking steps right now')
    }
    if (taken === 'restored') {
      const { slide } = show.at()
      return viewOk(
        true,
        `slide ${slide} of ${count} in the slide show, back from the blank screen`,
      )
    }
  }
  await state.showSettled()
  const after = show.at()
  // a step forward always does something: the next animation, the next slide, or the end of the show
  const moved =
    actions[0]!.type === 'next' || after.pos !== before.pos || after.ended !== before.ended
  return viewOk(moved, `slide ${after.slide} of ${count} in the slide show`)
}

function viewSlides(
  view: ViewRequest,
  state: SlidesControlState,
): ControlReply | Promise<ControlReply> {
  const count = state.slides.length
  const where = (index: number): string => `slide ${index + 1} of ${count}`
  if ('sheet' in view) return viewError('unsupported', 'a presentation has slides, not worksheets')
  if (state.showRunning) {
    if ('zoom' in view) return viewError('unsupported', 'the slide show is running: it has no zoom')
    if ('page' in view && (!Number.isInteger(view.page) || view.page < 1 || view.page > count)) {
      return viewError('out_of_range', `there is no slide ${view.page}: the deck has ${count}`)
    }
    return state.show ? viewShow(view, state, state.show) : { status: 'not_ready' }
  }
  if (state.masterOpen) {
    return viewError('unsupported', 'the master view is open: close it to move between slides')
  }
  if ('zoom' in view) return viewZoomed(state.zoom(view.zoom))
  let target: number
  if ('page' in view) {
    if (!Number.isInteger(view.page) || view.page < 1 || view.page > count) {
      return viewError('out_of_range', `there is no slide ${view.page}: ${where(state.current)}`)
    }
    target = view.page - 1
  } else if (view.step === 'start') target = 0
  else if (view.step === 'end') target = count - 1
  else {
    const by = viewTimes(view.times) * (isBackward(view.step) ? -1 : 1)
    target = Math.min(count - 1, Math.max(0, state.current + by))
  }
  if (target === state.current) return viewOk(false, where(target))
  state.clearEditing()
  state.setCurrent(target)
  state.setSelectedIds([])
  return viewOk(true, where(target))
}

const publicId = (node: RenderNode) => node.durableId ?? node.sourceId

/** Selected ids are child sourceIds once the user has entered a group. */
function findNode(nodes: RenderNode[], id: string): RenderNode | null {
  for (const n of nodes) {
    if (n.sourceId === id || n.id === id) return n
    if (n.type === 'group') {
      const inner = findNode(n.children, id)
      if (inner) return inner
    }
  }
  return null
}

/** The top-level node that is or contains the element with this id. */
function topLevelNodeFor(slide: RenderSlide, id: string): RenderNode | null {
  const matches = (n: RenderNode) => n.durableId === id || n.sourceId === id || n.id === id
  const contains = (n: RenderNode): boolean =>
    matches(n) || (n.type === 'group' && n.children.some(contains))
  return slide.nodes.find((n) => !n.decoration && contains(n)) ?? null
}

export function handleSlidesControl(
  req: ControlRequest,
  state: SlidesControlState,
): ControlReply | Promise<ControlReply> {
  // a deck that was never saved has no path for the CLI to name, and is still there to look through
  if (req.cmd === 'view') {
    return state.slides.length === 0 ? { status: 'not_ready' } : viewSlides(req.view, state)
  }
  if (!state.path || state.slides.length === 0) return { status: 'not_ready' }
  if (req.cmd === 'selection') {
    const slide = state.slides[state.current]
    const selected = state.selectedIds
      .map((id) => (slide ? findNode(slide.nodes, id) : null))
      .filter((n): n is RenderNode => Boolean(n))
    return {
      status: 'ok',
      result: {
        slide: state.current,
        elements: selected.map(publicId),
        types: selected.map((n) => n.type),
      },
    }
  }
  const { slide, el } = req.target
  const count = state.slides.length
  if (slide === undefined || !Number.isInteger(slide) || slide < 0 || slide >= count) {
    return {
      status: 'error',
      error: {
        reason: 'out_of_range',
        message: `slide ${slide} is out of range (the deck has ${count} slides)`,
        detail: { valid_range: `0-${count - 1}` },
      },
    }
  }
  const target = state.slides[slide]!
  if (el !== undefined) {
    const node = topLevelNodeFor(target, el)
    if (!node) {
      return {
        status: 'error',
        error: {
          reason: 'target_not_found',
          message: `no element ${el} on slide ${slide}`,
          detail: { available: target.nodes.filter((n) => !n.decoration).map(publicId) },
        },
      }
    }
    state.clearEditing()
    if (slide !== state.current) state.setCurrent(slide)
    state.setSelectedIds([node.sourceId])
    return { status: 'ok', result: { slide, element: publicId(node), type: node.type } }
  }
  state.clearEditing()
  if (slide !== state.current) state.setCurrent(slide)
  state.setSelectedIds([])
  return { status: 'ok', result: { slide } }
}
