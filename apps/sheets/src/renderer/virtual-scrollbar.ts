import type { Worksheet } from '@univerjs/core'
import { ScrollBar, Viewport } from '@univerjs/engine-render'
import type { UniverRuntime } from './univer-state'

/// Excel sizes its scroll thumbs by the used range and the part already
/// scrolled through, not by the sheet's capacity: an empty sheet shows an
/// almost full-length thumb, which shortens as data grows or as the view goes
/// past it. Univer sizes the thumb by the whole sheet (1000+ rows, a grid
/// grown ahead of the view), so an empty sheet showed a sliver.
///
/// The bars of the main viewport get a virtual content size instead: the used
/// range or the scrolled-to edge, whichever is further, plus a slice of a screen
/// of slack, never past the real sheet. The wheel and the keyboard scroll the
/// sheet itself (Univer limits them by the sheet, not the bar), so the view
/// still moves on into empty rows; after every scroll the virtual size is
/// worked out again, and the thumb shortens as it goes, as Excel's does.

/// Thumb length is viewport / content: a little under the full track at rest.
const MIN_EXTENT_SCREENS = 1.15
const SLACK_SCREENS = 0.15

export function virtualExtent(
  real: number,
  used: number,
  scrolledEnd: number,
  viewport: number,
): number {
  if (!(real > 0) || !(viewport > 0)) return real
  const wanted = Math.max(used, scrolledEnd) + viewport * SLACK_SCREENS
  return Math.min(real, Math.max(wanted, viewport * MIN_EXTENT_SCREENS))
}

interface ViewportLike {
  viewportKey?: string
  viewportScrollX: number
  viewportScrollY: number
  scrollX: number
  scrollY: number
  _paddingStartX?: number
  _paddingStartY?: number
  scene: { scaleX: number; scaleY: number }
  getScrollBar(): ScrollBarLike | null | undefined
  transViewportScroll2ScrollValue(x: number, y: number): { x: number; y: number }
}

interface ScrollBarLike {
  _viewport?: ViewportLike
  _viewportW: number
  _viewportH: number
  _contentW: number
  _contentH: number
  __realContentW?: number
  __realContentH?: number
  resize(vw?: number, vh?: number, cw?: number, ch?: number): void
  makeDirty(state: boolean): void
}

/// Used extent of the active sheet in scene pixels (unscaled).
type UsedExtent = () => { width: number; height: number }

let usedExtent: UsedExtent = () => ({ width: 0, height: 0 })
let installed = false

function patch(): void {
  if (installed) return
  installed = true
  const bar = ScrollBar.prototype as unknown as ScrollBarLike
  const resize = bar.resize
  bar.resize = function (this: ScrollBarLike, vw = 0, vh = 0, cw = 0, ch = 0) {
    const viewport = this._viewport
    if (viewport?.viewportKey !== 'viewMain') return resize.call(this, vw, vh, cw, ch)
    this.__realContentW = cw
    this.__realContentH = ch
    const { scaleX, scaleY } = viewport.scene
    const used = usedExtent()
    const endX = ((viewport.viewportScrollX ?? 0) - (viewport._paddingStartX ?? 0)) * scaleX + vw
    const endY = ((viewport.viewportScrollY ?? 0) - (viewport._paddingStartY ?? 0)) * scaleY + vh
    return resize.call(
      this,
      vw,
      vh,
      virtualExtent(cw, used.width * scaleX, endX, vw),
      virtualExtent(ch, used.height * scaleY, endY, vh),
    )
  }

  // After a wheel, keyboard or programmatic scroll the virtual size follows
  // the view, and the thumb with it. A thumb drag keeps the range it started
  // with (the mapping under the pointer must not shift mid-drag, as in
  // Excel) and is settled once the pointer is released.
  const view = Viewport.prototype as unknown as Record<string, (...args: unknown[]) => unknown>
  const byViewport = view._scrollToViewportPosCore
  if (byViewport) {
    view._scrollToViewportPosCore = function (this: ViewportLike, ...args: unknown[]) {
      const result = byViewport.apply(this, args)
      // a drag also echoes back through here (the sheet's scroll operation);
      // the range holds until the pointer is released
      if (this.viewportKey === 'viewMain' && !draggedViewports.has(this)) resync(this)
      return result
    }
  }
  const byBar = view._scrollToBarPosCore
  if (byBar) {
    view._scrollToBarPosCore = function (this: ViewportLike, ...args: unknown[]) {
      const result = byBar.apply(this, args)
      if (this.viewportKey === 'viewMain') draggedViewports.add(this)
      return result
    }
  }
  if (typeof window !== 'undefined') {
    window.addEventListener(
      'pointerup',
      () => {
        for (const viewport of draggedViewports) resync(viewport)
        draggedViewports.clear()
      },
      true,
    )
  }
}

/// main viewports scrolled by their bar since the last pointer release
const draggedViewports = new Set<ViewportLike>()

function resync(viewport: ViewportLike): void {
  const scrollBar = viewport.getScrollBar()
  if (!scrollBar || scrollBar.__realContentW === undefined) return
  const before = `${scrollBar._contentW}x${scrollBar._contentH}`
  scrollBar.resize(
    scrollBar._viewportW,
    scrollBar._viewportH,
    scrollBar.__realContentW,
    scrollBar.__realContentH,
  )
  if (`${scrollBar._contentW}x${scrollBar._contentH}` === before) return
  const position = viewport.transViewportScroll2ScrollValue(
    viewport.viewportScrollX,
    viewport.viewportScrollY,
  )
  viewport.scrollX = position.x
  viewport.scrollY = position.y
  scrollBar.makeDirty(true)
}

interface SkeletonLike {
  rowHeightAccumulation: readonly number[]
  columnWidthAccumulation: readonly number[]
}

/// A streamed sheet can have data beyond the loaded window, and local
/// edits can extend past the file. Never address a line beyond the grid.
function usedPixels(ends: readonly number[], loaded: number, file = -1): number {
  return ends[Math.min(Math.max(loaded, file), ends.length - 1)] ?? 0
}

/// Reads the used range of the active sheet; cached briefly, since it runs on
/// every scroll and a large sheet scans its rows to find the last one.
export function installVirtualScrollbar(
  runtime: UniverRuntime,
  usedEndOf: (sheetId: string) => { row: number; column: number } | null,
): () => void {
  patch()
  const empty = { width: 0, height: 0 }
  let cached = empty
  let cachedSheet: Worksheet | undefined
  let at = 0
  usedExtent = () => {
    const now = performance.now()
    try {
      const worksheet = runtime.univerAPI.getActiveWorkbook()?.getActiveSheet()
      const sheet = worksheet?.getSheet()
      if (!sheet) return empty
      if (sheet === cachedSheet && now - at < 300) return cached
      const skeleton = (
        worksheet as unknown as { getSkeleton?(): SkeletonLike | null } | undefined
      )?.getSkeleton?.()
      if (!skeleton) return empty
      const fileEnd = usedEndOf(sheet.getSheetId())
      cached = {
        width: usedPixels(
          skeleton.columnWidthAccumulation,
          sheet.getLastColumnWithContent(),
          fileEnd?.column,
        ),
        height: usedPixels(
          skeleton.rowHeightAccumulation,
          sheet.getLastRowWithContent(),
          fileEnd?.row,
        ),
      }
      cachedSheet = sheet
      at = now
    } catch {
      return empty
    }
    return cached
  }
  return () => {
    usedExtent = () => ({ width: 0, height: 0 })
  }
}
