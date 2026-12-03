/**
 * Reorder Objects / Reorder Overlapping Objects: the slide's objects pulled
 * apart into a row of tilted layers, back to front, to drag into a new order.
 */
import React, { useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react'
import type { RenderNode, RenderSlide } from '@genoffice/pptx-render'
import { useI18n } from '../i18n/locale'
import { dropIndex, moveLayer } from '../reorder-view'
import { SlideThumb } from '../SlideThumb'
import { useModalDialog } from './modal-dialog'

const CARD_W = 300
const MAX_STEP = 150
const MIN_STEP = 28

interface Props {
  slide: RenderSlide
  images: Map<string, HTMLImageElement>
  /** the layers to arrange, back to front */
  layers: RenderNode[]
  names: Map<string, string>
  /** the layer to start on */
  focusId?: string
  onApply: (order: string[]) => void
  onClose: () => void
}

export function ReorderObjectsView({
  slide,
  images,
  layers,
  names,
  focusId,
  onApply,
  onClose,
}: Props) {
  const { t } = useI18n()
  const { titleId, dialogProps } = useModalDialog(onClose)
  const initial = useMemo(() => layers.map((n) => n.sourceId), [layers])
  const [order, setOrder] = useState(initial)
  const [active, setActive] = useState(focusId ?? initial[initial.length - 1] ?? '')
  const [drag, setDrag] = useState<{ id: string; from: number; dx: number } | null>(null)
  const rowRef = useRef<HTMLDivElement>(null)
  const [rowW, setRowW] = useState(900)

  useLayoutEffect(() => {
    const el = rowRef.current
    if (!el) return
    const measure = () => setRowW(el.clientWidth)
    measure()
    const ro = new ResizeObserver(measure)
    ro.observe(el)
    return () => ro.disconnect()
  }, [])

  const cardH = (CARD_W * slide.heightPx) / slide.widthPx
  // the tilted cards take about half their width each; the row always fits the window
  const tiltedW = CARD_W * 0.62
  const step =
    order.length > 1
      ? Math.max(MIN_STEP, Math.min(MAX_STEP, (rowW - tiltedW - 32) / (order.length - 1)))
      : 0
  const span = step * (order.length - 1) + tiltedW
  const left0 = Math.max(16, (rowW - span) / 2)

  const cards = useMemo(
    () =>
      new Map(
        layers.map((node) => [
          node.sourceId,
          { ...slide, background: { kind: 'none' as const }, nodes: [node] } as RenderSlide,
        ]),
      ),
    [layers, slide],
  )

  const target = drag ? dropIndex(drag.from, drag.dx, step, order.length) : -1
  const shown = drag ? moveLayer(order, drag.from, target) : order
  const changed = order.some((id, i) => id !== initial[i])

  const nudge = (id: string, by: number) => {
    const at = order.indexOf(id)
    const to = at + by
    if (at < 0 || to < 0 || to >= order.length) return
    setOrder(moveLayer(order, at, to))
  }

  useEffect(() => {
    rowRef.current?.querySelector<HTMLElement>(`[data-layer="${CSS.escape(active)}"]`)?.focus()
    // only on open: later focus follows the user's own keys and clicks
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [])

  return (
    <div className="reorder-view" onMouseDown={(e) => e.stopPropagation()}>
      <div className="reorder-view-card" {...dialogProps}>
        <h2 id={titleId} className="reorder-view-title">
          {t('ribbonReorderObjects')}
        </h2>
        <p className="reorder-view-hint">{t('appReorderHint')}</p>
        <div
          ref={rowRef}
          className="reorder-view-row"
          role="listbox"
          aria-orientation="horizontal"
          aria-labelledby={titleId}
          style={{ height: cardH + 64 }}
        >
          {order.map((id) => {
            const slot = shown.indexOf(id)
            const dragging = drag?.id === id
            const x = left0 + slot * step + (dragging ? drag.dx - (slot - drag.from) * step : 0)
            return (
              <div
                key={id}
                data-layer={id}
                role="option"
                tabIndex={id === active ? 0 : -1}
                aria-selected={id === active}
                aria-label={`${slot + 1}. ${names.get(id) ?? ''}`}
                className={`reorder-layer${id === active ? ' active' : ''}${dragging ? ' dragging' : ''}`}
                style={{
                  width: CARD_W,
                  height: cardH,
                  zIndex: dragging ? order.length + 1 : slot + 1,
                  transform: `translateX(${x}px) rotateY(52deg)`,
                }}
                onFocus={() => setActive(id)}
                onKeyDown={(e) => {
                  // the keys stay in this view: on the slide behind it they would nudge the selection
                  if (e.key === 'ArrowRight' || e.key === 'ArrowLeft') {
                    e.preventDefault()
                    e.stopPropagation()
                    const by = e.key === 'ArrowRight' ? 1 : -1
                    if (e.altKey || e.metaKey || e.shiftKey) nudge(id, by)
                    else {
                      const next = order[order.indexOf(id) + by]
                      if (next) {
                        setActive(next)
                        rowRef.current
                          ?.querySelector<HTMLElement>(`[data-layer="${CSS.escape(next)}"]`)
                          ?.focus()
                      }
                    }
                  } else if (e.key === 'Enter') {
                    e.preventDefault()
                    e.stopPropagation()
                    onApply(order)
                  }
                }}
                onPointerDown={(e) => {
                  if (e.button !== 0) return
                  e.currentTarget.setPointerCapture(e.pointerId)
                  e.currentTarget.focus()
                  const startX = e.clientX
                  const from = order.indexOf(id)
                  setDrag({ id, from, dx: 0 })
                  const el = e.currentTarget
                  const move = (ev: PointerEvent) => setDrag({ id, from, dx: ev.clientX - startX })
                  const up = (ev: PointerEvent) => {
                    el.removeEventListener('pointermove', move)
                    el.removeEventListener('pointerup', up)
                    el.removeEventListener('pointercancel', up)
                    setDrag(null)
                    if (ev.type === 'pointerup') {
                      const to = dropIndex(from, ev.clientX - startX, step, order.length)
                      if (to !== from) setOrder((now) => moveLayer(now, now.indexOf(id), to))
                    }
                  }
                  el.addEventListener('pointermove', move)
                  el.addEventListener('pointerup', up)
                  el.addEventListener('pointercancel', up)
                }}
              >
                <SlideThumb slide={cards.get(id)!} images={images} width={CARD_W} />
                <span className="reorder-layer-num">{slot + 1}</span>
              </div>
            )
          })}
        </div>
        <div className="reorder-view-name" aria-live="polite">
          {names.get(active) ?? ''}
        </div>
        <div className="modal-actions reorder-view-actions">
          <button onClick={onClose}>{t('ribbonCancel')}</button>
          <button className="primary" disabled={!changed} onClick={() => onApply(order)}>
            {t('ribbonOk')}
          </button>
        </div>
      </div>
    </div>
  )
}
