import { clampZoom, notchStep, type ZoomWheelIntent } from '@genoffice/ui'

export const DOCS_ZOOM_MIN = 10
export const DOCS_ZOOM_MAX = 500

/** How long a wheel/pinch zoom gesture may rest before the real layout commits. */
export const ZOOM_PREVIEW_IDLE_MS = 220

/** Crop the window screenshot to the editor viewport before the preview scales it. */
export function zoomPreviewClipPath(rect: {
  left: number
  top: number
  width: number
  height: number
  innerWidth: number
  innerHeight: number
}): string {
  const right = Math.max(0, rect.innerWidth - rect.left - rect.width)
  const bottom = Math.max(0, rect.innerHeight - rect.top - rect.height)
  return `inset(${rect.top}px ${right}px ${bottom}px ${rect.left}px)`
}

export function clampDocsZoom(zoom: number): number {
  return clampZoom(zoom, DOCS_ZOOM_MIN, DOCS_ZOOM_MAX)
}

/** Word's Zoom In / Zoom Out buttons and shortcuts: ten whole points per press. */
export function stepDocsZoom(zoom: number, dir: 1 | -1): number {
  return clampDocsZoom(Math.round(zoom) + dir * 10)
}

/** Word steps 10 percentage points per wheel notch; a pinch stays continuous. */
export function nextDocsZoom(
  zoom: number,
  intent: Exclude<ZoomWheelIntent, null>,
  deltaY: number,
): number {
  if (intent === 'pinch') return clampDocsZoom(zoom - deltaY * 0.6)
  const dir = intent === 'zoom-in' ? 1 : -1
  return Math.round(notchStep(zoom / 100, dir, DOCS_ZOOM_MIN / 100, DOCS_ZOOM_MAX / 100) * 100)
}

export type ZoomFitMode = 'width' | 'text' | 'page' | 'multi'
