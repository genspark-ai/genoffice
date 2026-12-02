/**
 * The drawing guides over a slide, a slide master or a layout. Its own guides
 * are dragged, dropped off the page or double-clicked to remove, and
 * right-clicked for their menu; the ones a page shows from the layer above it
 * are only drawn.
 */
import React from 'react'
import type { ViewGuide } from '../../shared/ipc'
import { guideLineColor, type GuideKind } from '../guide-colors'

export interface GuideEdit {
  preview: (guides: ViewGuide[]) => void
  commit: (guides: ViewGuide[]) => void
  remove: (index: number) => void
  menu: (index: number, x: number, y: number) => void
  /** the position being dragged to, for the readout by the pointer; null when the drag ends */
  readout?: (at: { x: number; y: number; axis: 'v' | 'h'; pos: number } | null) => void
  tip: string
}

export function GuideLines({
  guides,
  kind,
  edit,
}: {
  guides: readonly ViewGuide[]
  kind: GuideKind
  edit?: GuideEdit
}) {
  return (
    <>
      {guides.map((g, gi) => (
        <div
          key={`${kind}${g.axis}${gi}`}
          className={`guide-line guide-${g.axis}${edit ? ' guide-draggable' : ''}`}
          data-guide={kind}
          style={{
            ...({ '--slides-guide-color': guideLineColor(g, kind) } as React.CSSProperties),
            ...(g.axis === 'v' ? { left: `${g.pos * 100}%` } : { top: `${g.pos * 100}%` }),
          }}
          data-tip={edit?.tip}
          onContextMenu={
            edit &&
            ((e) => {
              e.preventDefault()
              e.stopPropagation()
              edit.menu(gi, e.clientX, e.clientY)
            })
          }
          onPointerDown={
            edit &&
            ((e) => {
              if (e.button !== 0) return
              e.preventDefault()
              e.currentTarget.setPointerCapture(e.pointerId)
              const rect = e.currentTarget.parentElement!.getBoundingClientRect()
              let moved: ViewGuide[] | null = null
              const move = (ev: PointerEvent) => {
                const along =
                  g.axis === 'v'
                    ? (ev.clientX - rect.left) / rect.width
                    : (ev.clientY - rect.top) / rect.height
                const pos = Math.min(1, Math.max(0, along))
                moved = guides.map((x, i) => (i === gi ? { ...x, pos } : x))
                edit.preview(moved)
                edit.readout?.({ x: ev.clientX, y: ev.clientY, axis: g.axis, pos })
              }
              const up = (ev: PointerEvent) => {
                window.removeEventListener('pointermove', move)
                window.removeEventListener('pointerup', up)
                edit.readout?.(null)
                // dropped off the page: the guide goes
                const outside =
                  ev.clientX < rect.left - 24 ||
                  ev.clientX > rect.right + 24 ||
                  ev.clientY < rect.top - 24 ||
                  ev.clientY > rect.bottom + 24
                if (outside) edit.remove(gi)
                else if (moved) edit.commit(moved)
              }
              window.addEventListener('pointermove', move)
              window.addEventListener('pointerup', up)
            })
          }
          onDoubleClick={edit && (() => edit.remove(gi))}
        />
      ))}
    </>
  )
}
