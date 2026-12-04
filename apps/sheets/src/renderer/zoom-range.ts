/** Excel's zoom range; Univer's facade clamps to the same 0.1-4 ratio. */
export const SHEET_ZOOM_MIN = 10
export const SHEET_ZOOM_MAX = 400
export const ZOOM_STEP = 10

/// Univer's own limits on the ratio it draws at.
const RATIO_MIN = 0.1
const RATIO_MAX = 4

/**
 * What Univer draws at for a zoom of 100%. Excel for Mac draws a point as one
 * screen point (72 per inch), where Univer, like Excel for Windows, draws at
 * 96 per inch: the same sheet at "100%" showed a third larger than in Excel
 * on a Mac, 37 rows where Excel shows 53. On a Mac the percent the user sees,
 * and the one the file saves (sheetView/@zoomScale), stay Excel's, and Univer
 * draws at three quarters of it.
 *
 * Only on a Retina screen (two or more device pixels per point): on a one-
 * pixel-per-point monitor three quarters puts the one-pixel gridlines on
 * quarter pixels, and Chromium drops whole runs of the vertical ones. The
 * base is read once, when the window opens.
 */
export function sheetZoomBase(
  platform: string = typeof navigator === 'undefined' ? '' : navigator.platform,
  pixelRatio: number = typeof window === 'undefined' ? 2 : window.devicePixelRatio,
): number {
  return /mac/i.test(platform) && pixelRatio >= 2 ? 0.75 : 1
}

export const SHEET_ZOOM_BASE = sheetZoomBase()

export function clampZoomPercent(percent: number): number {
  if (!Number.isFinite(percent)) return 100
  return Math.min(SHEET_ZOOM_MAX, Math.max(SHEET_ZOOM_MIN, Math.round(percent)))
}

/** a ratio Univer draws at, within its limits */
export function clampZoomRatio(ratio: number): number {
  if (!Number.isFinite(ratio)) return SHEET_ZOOM_BASE
  return Math.min(RATIO_MAX, Math.max(RATIO_MIN, ratio))
}

/** the ratio Univer draws a zoom percent at */
export function ratioFromPercent(percent: number, base = SHEET_ZOOM_BASE): number {
  return clampZoomRatio((clampZoomPercent(percent) / 100) * base)
}

/** the zoom percent the user sees, and the file saves, for the ratio Univer draws at */
export function percentFromRatio(ratio: number, base = SHEET_ZOOM_BASE): number {
  return clampZoomPercent((ratio / base) * 100)
}

export function stepZoomPercent(percent: number, direction: 1 | -1): number {
  return clampZoomPercent(percent + direction * ZOOM_STEP)
}
