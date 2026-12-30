import React, { useEffect, useRef, useState } from 'react'

export const PANE_WIDTH_DEFAULT = 296
export const PANE_WIDTH_MIN = 280
export const PANE_WIDTH_MAX = 520

const within = (width: number, max: number): number =>
  Math.round(Math.min(Math.max(width, PANE_WIDTH_MIN), Math.max(PANE_WIDTH_MIN, max)))

/** at most half of the window, so the document keeps its place */
export const clampPaneWidth = (width: number): number =>
  within(width, Math.min(PANE_WIDTH_MAX, window.innerWidth / 2))

function savedWidth(key: string): number {
  try {
    const saved = Number(localStorage.getItem(key))
    return saved > 0 ? within(saved, PANE_WIDTH_MAX) : PANE_WIDTH_DEFAULT
  } catch {
    return PANE_WIDTH_DEFAULT
  }
}

/**
 * The width of an app's format panes, kept under `key`: as it was last dragged, less in a
 * window too narrow for it.
 */
export function usePaneWidth(key: string): [number, (width: number) => void] {
  const wanted = useRef<number | null>(null)
  wanted.current ??= savedWidth(key)
  const [width, setWidth] = useState(() => clampPaneWidth(wanted.current!))
  useEffect(() => {
    const onResize = () => setWidth(clampPaneWidth(wanted.current!))
    window.addEventListener('resize', onResize)
    return () => window.removeEventListener('resize', onResize)
  }, [])
  const drag = (next: number) => {
    wanted.current = clampPaneWidth(next)
    setWidth(wanted.current)
    try {
      localStorage.setItem(key, String(wanted.current))
    } catch {
      // not remembered, still resized
    }
  }
  return [width, drag]
}

/**
 * The edge of a pane towards the document: dragged, it sets the width of the pane. The pane
 * is positioned; the look is in dialog.css.
 */
export function PaneResizer({
  width,
  onWidth,
}: {
  readonly width: number
  readonly onWidth: (width: number) => void
}): React.JSX.Element {
  const endRef = useRef<(() => void) | null>(null)
  useEffect(() => () => endRef.current?.(), [])
  const start = (e: React.PointerEvent<HTMLDivElement>) => {
    if (e.button !== 0) return
    e.preventDefault()
    const handle = e.currentTarget
    const from = e.clientX
    // the pane is on the left of the document in a right-to-left interface
    const sign = getComputedStyle(handle).direction === 'rtl' ? 1 : -1
    const move = (ev: PointerEvent) => onWidth(width + sign * (ev.clientX - from))
    const end = () => {
      endRef.current = null
      window.removeEventListener('pointermove', move)
      window.removeEventListener('pointerup', end)
      window.removeEventListener('pointercancel', end)
      document.body.style.cursor = ''
      document.body.style.userSelect = ''
    }
    endRef.current?.()
    endRef.current = end
    document.body.style.cursor = 'col-resize'
    document.body.style.userSelect = 'none'
    window.addEventListener('pointermove', move)
    window.addEventListener('pointerup', end)
    window.addEventListener('pointercancel', end)
    handle.setPointerCapture?.(e.pointerId)
  }
  return <div className="gs-pane-resizer" aria-hidden="true" onPointerDown={start} />
}
