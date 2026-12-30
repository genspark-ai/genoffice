const EDGE_PX = 24

/** how far `y` reaches into the pane's top (negative) or bottom (positive) edge band; a pointer outside the pane counts as on its edge */
export function edgeDepth(y: number, top: number, bottom: number): number {
  const edge = Math.min(EDGE_PX, (bottom - top) / 2)
  const inside = Math.max(top + 1, Math.min(bottom - 1, y))
  return inside - Math.max(top + edge, Math.min(bottom - edge, inside))
}

/** px to scroll after `elapsedMs` at that depth: about 700 px/s at the edge itself, independent of the mouse event rate */
export function edgeScrollStep(depth: number, elapsedMs: number): number {
  return Math.sign(depth) * Math.ceil((Math.abs(depth) * elapsedMs) / 32)
}

export interface DragAutoscroll {
  /** report the pointer; returns it held inside the pane */
  track(clientY: number): number
  stop(): void
}

/**
 * Scrolls `pane` while a drag holds the pointer in its top or bottom edge
 * band, for drags that do not get the browser's own selection autoscroll.
 * `onScroll` runs after each step, so the drag can extend under a pointer
 * that is not moving.
 */
export function dragAutoscroll(pane: HTMLElement, onScroll: () => void): DragAutoscroll {
  let frame = 0
  let y = 0
  const bounds = () => {
    const top = pane.getBoundingClientRect().top + pane.clientTop
    return { top, bottom: top + pane.clientHeight }
  }
  const run = (elapsed: number) => {
    if (frame || !pane.clientHeight) return
    const { top, bottom } = bounds()
    const depth = edgeDepth(y, top, bottom)
    if (!depth) return
    if (elapsed) {
      const before = pane.scrollTop
      pane.scrollTop += edgeScrollStep(depth, elapsed)
      if (pane.scrollTop === before) return
      onScroll()
    }
    const start = performance.now()
    frame = requestAnimationFrame(() => {
      frame = 0
      run(Math.min(50, performance.now() - start))
    })
  }
  return {
    track(clientY) {
      y = clientY
      if (!pane.clientHeight) return clientY
      run(0)
      const { top, bottom } = bounds()
      return Math.max(top + 1, Math.min(bottom - 1, clientY))
    },
    stop() {
      if (frame) cancelAnimationFrame(frame)
      frame = 0
    },
  }
}
