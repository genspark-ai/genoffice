/**
 * The pen tools of a running show: one hook for the full-screen show and the
 * presenter's slide pane. Strokes stay with their slide until the show ends.
 */
import { useCallback, useEffect, useRef, useState } from 'react'
import type { ShowInkEvent } from '../shared/ipc'
import {
  DEFAULT_INK_COLOR,
  inkOf,
  eraseSlide,
  eraseStrokeAt,
  extendStroke,
  startStroke,
  strokesOf,
  type ShowInk,
  type ShowInkTool,
  type ShowStroke,
} from './show-ink'

export type ShowInkPointer = 'pen' | 'highlighter' | 'eraser'

export interface ShowInkTools {
  /** every slide's strokes, for Keep at the end of the show */
  ink: ShowInk
  /** the ink of the slide on screen */
  strokes: ShowStroke[]
  /** the colour each drawing tool draws in; Pen Color sets the one in hand */
  colors: Record<ShowInkTool, string>
  setColor: (tool: ShowInkTool, color: string) => void
  /** pointer down / dragged with `tool` at a point of the slide (0..1) */
  press: (tool: ShowInkPointer, x: number, y: number) => void
  drag: (tool: ShowInkPointer, x: number, y: number) => void
  /** pointer up, or the press taken away (pointercancel): the stroke in progress ends */
  release: () => void
  /** Erase All Ink on Slide */
  eraseAll: () => void
}

/**
 * `slide` is the deck index of the slide on screen, `aspect` its height over
 * its width; `emit` mirrors each change (the presenter sends it to the audience).
 */
export function useShowInk(
  slide: number | undefined,
  aspect: number,
  emit?: (event: ShowInkEvent) => void,
): ShowInkTools {
  const [ink, setInk] = useState<ShowInk>({})
  const [colors, setColors] = useState(DEFAULT_INK_COLOR)
  const setColor = useCallback(
    (tool: ShowInkTool, color: string) => setColors((c) => ({ ...c, [tool]: color })),
    [],
  )
  const inkRef = useRef(ink)
  inkRef.current = ink
  const emitRef = useRef(emit)
  emitRef.current = emit
  /** the slide the stroke being drawn (or the eraser drag) belongs to */
  const active = useRef<number | null>(null)

  const commit = useCallback((next: ShowInk) => {
    inkRef.current = next
    setInk(next)
  }, [])

  // a slide change ends the stroke in progress on the slide it was begun on, and keeps it
  useEffect(() => {
    active.current = null
    emitRef.current?.({ type: 'set', strokes: inkOf(strokesOf(inkRef.current, slide)) })
  }, [slide])

  const erase = useCallback(
    (at: number, x: number, y: number) => {
      const before = strokesOf(inkRef.current, at)
      const after = eraseStrokeAt(before, x, y, aspect)
      if (after === before) return
      commit(after.length ? { ...inkRef.current, [at]: after } : eraseSlide(inkRef.current, at))
      emitRef.current?.({ type: 'set', strokes: inkOf(after) })
    },
    [aspect, commit],
  )

  const press = useCallback(
    (tool: ShowInkPointer, x: number, y: number) => {
      if (slide == null) return
      active.current = slide
      if (tool === 'eraser') return erase(slide, x, y)
      const color = colors[tool]
      commit(startStroke(inkRef.current, slide, tool, color, x, y, Date.now()))
      emitRef.current?.({ type: 'stroke-start', x, y, color, tool })
    },
    [slide, colors, erase, commit],
  )

  const drag = useCallback(
    (tool: ShowInkPointer, x: number, y: number) => {
      const at = active.current
      if (at == null || at !== slide) return
      if (tool === 'eraser') return erase(at, x, y)
      commit(extendStroke(inkRef.current, at, x, y))
      emitRef.current?.({ type: 'stroke-move', x, y })
    },
    [slide, erase, commit],
  )

  const release = useCallback(() => {
    active.current = null
  }, [])

  const eraseAll = useCallback(() => {
    if (slide == null) return
    active.current = null
    commit(eraseSlide(inkRef.current, slide))
    emitRef.current?.({ type: 'set', strokes: [] })
  }, [slide, commit])

  return {
    ink,
    strokes: inkOf(strokesOf(ink, slide)),
    colors,
    setColor,
    press,
    drag,
    release,
    eraseAll,
  }
}
