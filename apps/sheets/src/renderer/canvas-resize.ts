import { IRenderManagerService } from '@univerjs/engine-render'
import type { UniverRuntime } from './univer-state'

interface EngineLike {
  resize(): void
  getCanvasElement(): HTMLCanvasElement
}

/// Univer's engine resizes its canvas from a ResizeObserver that waits for a
/// requestIdleCallback with no timeout. While the page stays busy (a workbook
/// streaming in, a recalculation, a window dragged wider at that moment) the
/// callback can wait indefinitely: the canvas keeps its old size, the grid
/// stops short of the window and the vertical scrollbar stays where the old
/// edge was, until something else (a zoom) redraws. This observer asks the
/// engine to resize on the next animation frame instead; `resize()` returns
/// at once when the size has not changed, so the stock path and this one
/// never fight.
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
      engine()?.resize()
    } catch {
      // the render unit may be mid-replacement; the next change catches up
    }
  }
  const schedule = (): void => {
    if (!frame && !disposed) frame = requestAnimationFrame(resize)
  }
  const observer = new ResizeObserver(schedule)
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
