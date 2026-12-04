import { IRenderManagerService } from '@univerjs/engine-render'
import type { UniverRuntime } from './univer-state'

interface EngineLike {
  resize(): void
  getCanvasElement(): HTMLCanvasElement
  /// runs every registered render function once (the engine's frame body)
  _renderFrame?(timestamp: number): void
}

/// Univer's engine resizes its canvas from a ResizeObserver that waits for a
/// requestIdleCallback with no timeout. While the page stays busy (a workbook
/// streaming in, a recalculation, a window dragged wider at that moment) the
/// callback can wait indefinitely: the canvas keeps its old size, the grid
/// stops short of the window and the vertical scrollbar stays where the old
/// edge was, until something else (a zoom) redraws.
///
/// This observer resizes the canvas inside its own ResizeObserver callback,
/// which runs after the frame's animation callbacks and before paint, and
/// draws the sheet again right there. Resizing a canvas clears it; done in a
/// later animation frame (after the engine had drawn), every step of a window
/// drag showed one blank frame, which read as the sheet reloading. `resize()`
/// returns at once when the size has not changed, so the stock path and this
/// one never fight.
export function installCanvasResize(runtime: UniverRuntime): () => void {
  let observed: Element | null = null
  let frame = 0
  let disposed = false

  const engine = (): EngineLike | null => {
    try {
      const workbook = runtime.univerAPI.getActiveWorkbook()
      if (!workbook) return null
      const render = runtime.univer
        .__getInjector()
        .get(IRenderManagerService)
        .getRenderById(workbook.getId()) as { engine?: EngineLike } | null
      return render?.engine ?? null
    } catch {
      return null
    }
  }
  const resize = (): void => {
    frame = 0
    if (disposed) return
    try {
      const current = engine()
      if (!current) return
      const canvas = current.getCanvasElement()
      const before = `${canvas.width}x${canvas.height}`
      current.resize()
      // a resized canvas is blank until drawn: draw before this frame paints
      if (`${canvas.width}x${canvas.height}` !== before) current._renderFrame?.(performance.now())
    } catch {
      // the render unit may be mid-replacement; the next change catches up
    }
  }
  const schedule = (): void => {
    if (!frame && !disposed) frame = requestAnimationFrame(resize)
  }
  const observer = new ResizeObserver(() => {
    if (frame) cancelAnimationFrame(frame)
    resize()
  })
  // the render unit (and the canvas host) changes when a workbook replaces
  // another, so the host is looked up again now and then
  const attach = (): void => {
    const host = engine()?.getCanvasElement().parentElement ?? null
    if (!host || host === observed) return
    if (observed) observer.unobserve(observed)
    observer.observe(host)
    observed = host
    schedule()
  }
  attach()
  const timer = window.setInterval(attach, 1_000)
  window.addEventListener('resize', schedule)
  return () => {
    disposed = true
    observer.disconnect()
    window.clearInterval(timer)
    window.removeEventListener('resize', schedule)
    if (frame) cancelAnimationFrame(frame)
  }
}
