import { createZoomWheelClassifier, notchStep } from '@genoffice/ui'
import { getNextWheelZoomRatio } from '@univerjs/engine-render'

import { SHEET_ZOOM_MAX as MAX_PERCENT, SHEET_ZOOM_MIN as MIN_PERCENT } from './zoom-range'

/// Same range as the status-bar slider and +/- buttons, as a ratio.
export const SHEET_ZOOM_MIN = MIN_PERCENT / 100
export const SHEET_ZOOM_MAX = MAX_PERCENT / 100

export interface WheelZoomTarget {
  readonly getZoom: () => number | undefined
  readonly setZoom: (zoom: number) => void
  readonly isCellEditing: () => boolean
  /// Take the continuous pinch outside the cell editor too, rather than leave
  /// it to Univer. Univer's pinch clamps the ratio it draws at to 0.1-4, which
  /// is the slider's 10-400% only where 100% draws at 1.0 (zoom-range.ts); here
  /// the same continuous step runs on the zoom `getZoom` gives and stops at the
  /// slider's ends.
  readonly continuousZoom?: boolean
}

type WheelLike = Pick<
  WheelEvent,
  | 'deltaY'
  | 'deltaMode'
  | 'ctrlKey'
  | 'metaKey'
  | 'timeStamp'
  | 'preventDefault'
  | 'stopPropagation'
> &
  Partial<Pick<WheelEvent, 'deltaX'>>

/// A trackpad pinch arrives as a stream of small wheel deltas; accumulate them
/// into the same 10-point step a mouse notch produces so both gestures zoom by
/// the same amount while a cell is being edited.
const PINCH_STEP_DELTA = 40

/// Silence this long ends a pinch, matching the classifier's own gesture gap:
/// the remainder of one pinch must not be spent on the next one.
const PINCH_GAP_MS = 200

/// Runs ahead of Univer's own Ctrl+wheel zoom (which scales by pixel delta, so
/// a Windows mouse notch jumps 14 points): a notch steps 10 points here and is
/// stopped before Univer sees it. Outside the cell editor a trackpad pinch
/// still falls through to Univer's continuous zoom (with `continuousZoom`, the
/// same continuous step is taken here instead); while a cell is being
/// edited that path is refused by `SetZoomRatioCommand`, so the pinch is
/// accumulated into the same step — Excel keeps zooming in both cases and the
/// two input paths must agree.
export function createWheelZoomStepper(target: WheelZoomTarget): (event: WheelLike) => void {
  const classifier = createZoomWheelClassifier()
  let pinchDelta = 0
  let lastPinchAt = -Infinity

  const step = (direction: 1 | -1) => {
    const zoom = target.getZoom()
    if (zoom === undefined) return
    const next = notchStep(zoom, direction, SHEET_ZOOM_MIN, SHEET_ZOOM_MAX)
    if (next !== zoom) target.setZoom(next)
  }

  return (event) => {
    if (!event.ctrlKey && !event.metaKey) return
    const intent = classifier.feed(event, event.timeStamp)
    if (intent === 'pinch') {
      if (!target.isCellEditing()) {
        // the pinch is continuous outside the editor, Univer's or the one
        // below, so nothing here may hold on to a delta it did not use.
        pinchDelta = 0
        if (!target.continuousZoom) return
        event.preventDefault()
        event.stopPropagation()
        const zoom = target.getZoom()
        if (zoom === undefined) return
        // Univer's own step, on the zoom the slider shows
        const next = Math.min(
          SHEET_ZOOM_MAX,
          Math.max(
            SHEET_ZOOM_MIN,
            getNextWheelZoomRatio(zoom, {
              deltaMode: event.deltaMode,
              deltaX: event.deltaX ?? 0,
              deltaY: event.deltaY,
            }),
          ),
        )
        if (next !== zoom) target.setZoom(next)
        return
      }
      event.preventDefault()
      event.stopPropagation()
      if (event.timeStamp - lastPinchAt > PINCH_GAP_MS) pinchDelta = 0
      lastPinchAt = event.timeStamp
      pinchDelta += event.deltaY
      if (Math.abs(pinchDelta) < PINCH_STEP_DELTA) return
      step(pinchDelta > 0 ? -1 : 1)
      pinchDelta = 0
      return
    }
    // a notch (or the tail of a Cmd+wheel stream) is its own gesture
    pinchDelta = 0
    event.preventDefault()
    event.stopPropagation()
    if (!intent) return
    step(intent === 'zoom-in' ? 1 : -1)
  }
}

export function installWheelZoomSteps(host: HTMLElement, target: WheelZoomTarget): () => void {
  const step = createWheelZoomStepper(target)
  const onWheel = (event: WheelEvent) => {
    if ((event.target as HTMLElement | null)?.closest?.('.chart-editor')) return
    step(event)
  }
  host.addEventListener('wheel', onWheel, { capture: true, passive: false })
  return () => host.removeEventListener('wheel', onWheel, { capture: true })
}
