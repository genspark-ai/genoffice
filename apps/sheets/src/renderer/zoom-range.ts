/**
 * Excel's zoom range, in the percent the user sees. Univer's facade
 * (`worksheet.zoom()`) and its own pinch clamp the ratio to 0.1-4, which is
 * this range only where 100% draws at 1.0, so zooming goes through the
 * operation (App.tsx `applyZoom`), which takes any ratio.
 */
export const SHEET_ZOOM_MIN = 10
export const SHEET_ZOOM_MAX = 400
export const ZOOM_STEP = 10

/**
 * What Univer draws at for a zoom of 100%. Excel for Mac draws a point as one
 * screen point (72 per inch), where Univer, like Excel for Windows, draws at
 * 96 per inch: the same sheet at "100%" showed a third larger than in Excel
 * on a Mac, 37 rows where Excel shows 53. On a Mac the percent the user sees,
 * and the one the file saves (sheetView/@zoomScale), stay Excel's, and Univer
 * draws at three quarters of it.
 */
export function sheetZoomBase(
  platform: string = typeof navigator === 'undefined' ? '' : navigator.platform,
): number {
  return /mac/i.test(platform) ? 0.75 : 1
}

export const SHEET_ZOOM_BASE = sheetZoomBase()

export function clampZoomPercent(percent: number): number {
  if (!Number.isFinite(percent)) return 100
  return Math.min(SHEET_ZOOM_MAX, Math.max(SHEET_ZOOM_MIN, Math.round(percent)))
}

/** the ratio Univer draws a zoom percent at: 10% on a Mac is 0.075 */
export function ratioFromPercent(percent: number, base = SHEET_ZOOM_BASE): number {
  return (clampZoomPercent(percent) * base) / 100
}

/** the zoom percent the user sees, and the file saves, for the ratio Univer draws at */
export function percentFromRatio(ratio: number, base = SHEET_ZOOM_BASE): number {
  return clampZoomPercent((ratio / base) * 100)
}

export function stepZoomPercent(percent: number, direction: 1 | -1): number {
  return clampZoomPercent(percent + direction * ZOOM_STEP)
}
