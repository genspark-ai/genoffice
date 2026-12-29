/**
 * Picture crop mode overlay.
 *
 * Entry: context menu "Crop picture" → receives the picture node's box + current srcRect.
 * Interaction: drag 8 handles to adjust the crop frame, drag the picture to move it under the
 * frame; Enter / click outside the picture to confirm; Esc to cancel.
 * Output: onConfirm({ l, t, r, b }) or onCancel().
 *
 * Coordinate system: everything in the Konva Stage's CSS px (fitWidth viewport).
 * Non-destructive: the full original image is shown ghosted behind the crop frame
 * (reconstructed from the current srcRect), and the frame may be dragged OUTWARD
 * to restore cropped-away content. As in PowerPoint nothing holds the two together:
 * a side of the frame may pass the image's edge, and the image may be dragged under
 * the frame until none of it is inside. The confirmed l/t/r/b are absolute fractions
 * of the full original image (negative past its edge); null = frame covers the whole
 * original (crop removed).
 */
import React, { useCallback, useEffect, useLayoutEffect, useRef, useState } from 'react'
import { moveBack, resizedFrame, srcRectFromRect, type CropHandle, type Matrix } from './crop-frame'
import { useEscOverlay } from './esc-overlay'
import { isModalOpen } from './modal-open'

export interface CropRect {
  l: number
  t: number
  r: number
  b: number
}

export interface NodeBox {
  x: number
  y: number
  w: number
  h: number
}

interface Props {
  /** The picture element's current (cropped) pixel box — the frame's start position */
  box: NodeBox
  /** Full original-image extent, where the picture is drawn before it is dragged here */
  fullBox: NodeBox
  /** Source bitmap for the ghost preview (crop area beyond the current view) */
  imgSrc?: string
  /** A turned or flipped picture, or one in such a group: `box` and `fullBox` are upright and this takes them to the slide */
  matrix?: Matrix
  /** Absolute fractions of the full original image, null = crop removed; and the frame the picture takes */
  onConfirm: (rect: CropRect | null, frame: NodeBox) => void
  onCancel: () => void
}

type HandleId = CropHandle

const HANDLE_SIZE = 8
const HANDLE_HALF = HANDLE_SIZE / 2

/**
 * Swallow the next `click` the browser synthesizes from the current mousedown.
 * Lives outside the component: `confirm()` unmounts the overlay before the
 * mouseup/click fire, so an effect-scoped listener would be removed by the
 * cleanup and never see the click it is meant to block.
 */
function swallowNextClick() {
  const timer = window.setTimeout(() => {
    window.removeEventListener('click', swallow, { capture: true })
  }, 400)
  function swallow(ev: MouseEvent) {
    window.clearTimeout(timer)
    ev.preventDefault()
    ev.stopPropagation()
  }
  window.addEventListener('click', swallow, { capture: true, once: true })
}

/** PowerPoint-style crop cursor for the edge-midpoint handles: a T-bar (⊥) whose
 * stem points outward from the picture; dragging pushes that edge inward. */
function cropCursor(rotation: number, fallback: string): string {
  const svg =
    '<svg xmlns="http://www.w3.org/2000/svg" width="20" height="20" viewBox="0 0 24 24">' +
    `<g transform="rotate(${rotation} 12 12)">` +
    '<path d="M9 3h6v9h5v5H4v-5h5z" fill="#000" stroke="#fff" stroke-width="1.5" stroke-linejoin="round"/>' +
    '</g></svg>'
  return `url("data:image/svg+xml,${encodeURIComponent(svg)}") 10 10, ${fallback}`
}

const CURSOR: Record<HandleId, string> = {
  nw: 'nwse-resize',
  n: cropCursor(0, 'ns-resize'),
  ne: 'nesw-resize',
  e: cropCursor(90, 'ew-resize'),
  se: 'nwse-resize',
  s: cropCursor(180, 'ns-resize'),
  sw: 'nesw-resize',
  w: cropCursor(270, 'ew-resize'),
}

/**
 * Positions of the 8 handles relative to the crop frame's top-left
 */
function handlePositions(cx: number, cy: number, cw: number, ch: number) {
  const mx = cx + cw / 2
  const my = cy + ch / 2
  const ex = cx + cw
  const ey = cy + ch
  return {
    nw: { x: cx, y: cy },
    n: { x: mx, y: cy },
    ne: { x: ex, y: cy },
    e: { x: ex, y: my },
    se: { x: ex, y: ey },
    s: { x: mx, y: ey },
    sw: { x: cx, y: ey },
    w: { x: cx, y: my },
  } as Record<HandleId, { x: number; y: number }>
}

export function CropOverlay({ box, fullBox, imgSrc, matrix, onConfirm, onCancel }: Props) {
  useEscOverlay(true)
  // The frame starts at the current visible region; the ghost of the full original
  // renders behind it, so dragging outward reveals (and restores) cropped content.
  const [cx, setCx] = useState(box.x)
  const [cy, setCy] = useState(box.y)
  const [cw, setCw] = useState(box.w)
  const [ch, setCh] = useState(box.h)

  // the picture itself can be dragged under the frame, as far as the pointer goes
  const [pan, setPan] = useState({ x: 0, y: 0 })
  const full = { x: fullBox.x + pan.x, y: fullBox.y + pan.y, w: fullBox.w, h: fullBox.h }

  const dragRef = useRef<{
    handle: CropHandle | 'pan'
    startMouseX: number
    startMouseY: number
    frame: NodeBox
    pan: { x: number; y: number }
  } | null>(null)

  const onMouseDown = useCallback(
    (handle: CropHandle | 'pan', e: React.MouseEvent) => {
      e.stopPropagation()
      e.preventDefault()
      dragRef.current = {
        handle,
        startMouseX: e.clientX,
        startMouseY: e.clientY,
        frame: { x: cx, y: cy, w: cw, h: ch },
        pan,
      }
    },
    [cx, cy, cw, ch, pan],
  )

  useEffect(() => {
    const onMove = (e: MouseEvent) => {
      const d = dragRef.current
      if (!d) return
      // the pointer's move along the picture's own axes
      const [dx, dy] = matrix
        ? moveBack(matrix, e.clientX - d.startMouseX, e.clientY - d.startMouseY)
        : [e.clientX - d.startMouseX, e.clientY - d.startMouseY]
      if (d.handle === 'pan') {
        setPan({ x: d.pan.x + dx, y: d.pan.y + dy })
        return
      }
      const next = resizedFrame(d.handle, d.frame, dx, dy)
      setCx(next.x)
      setCy(next.y)
      setCw(next.w)
      setCh(next.h)
    }
    const onUp = () => {
      dragRef.current = null
    }
    window.addEventListener('mousemove', onMove)
    window.addEventListener('mouseup', onUp)
    return () => {
      window.removeEventListener('mousemove', onMove)
      window.removeEventListener('mouseup', onUp)
    }
  }, [matrix])

  const confirm = useCallback(() => {
    const r = srcRectFromRect(
      { x: fullBox.x + pan.x, y: fullBox.y + pan.y, w: fullBox.w, h: fullBox.h },
      cx,
      cy,
      cw,
      ch,
    )
    const isEmpty = !r.l && !r.t && !r.r && !r.b
    onConfirm(isEmpty ? null : r, { x: cx, y: cy, w: cw, h: ch })
  }, [fullBox, pan, cx, cy, cw, ch, onConfirm])

  // Keyboard: Enter confirm, Esc cancel. A layout effect, like the outside press below: the
  // overlay is never in the page without them, where a passive effect waits for the first paint
  useLayoutEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      // a dialog's key, or the Enter that just closed one
      if (isModalOpen() || e.defaultPrevented) return
      if (e.key === 'Enter') {
        e.preventDefault()
        confirm()
      } else if (e.key === 'Escape') {
        e.preventDefault()
        onCancel()
      }
    }
    window.addEventListener('keydown', onKey)
    return () => window.removeEventListener('keydown', onKey)
  }, [confirm, onCancel])

  // The overlay only covers the slide canvas; a mousedown anywhere beyond it
  // (thumbnails, ribbon, the gray backdrop) also confirms — capture phase so the
  // crop lands before whatever was clicked reacts to its own event.
  const rootRef = useRef<HTMLDivElement>(null)
  useLayoutEffect(() => {
    const onDown = (e: MouseEvent) => {
      const root = rootRef.current
      if (root && e.target instanceof Node && root.contains(e.target)) return
      if (e.button !== 0) return // primary button only (right-click = context menu)
      // The first outside press only confirms: swallow it (and the click it
      // synthesizes) so the control under the cursor does not also act - e.g. Undo
      // racing the in-flight crop IPC, or the Crop button re-entering crop mode
      // from pre-commit geometry. The click swallower is registered outside this
      // effect so unmounting the overlay cannot cancel it.
      e.preventDefault()
      e.stopPropagation()
      swallowNextClick()
      confirm()
    }
    window.addEventListener('mousedown', onDown, true)
    return () => {
      window.removeEventListener('mousedown', onDown, true)
    }
  }, [confirm])

  const handles = handlePositions(cx, cy, cw, ch)
  // the masks dim the image only: a frame edge past the image has nothing to dim
  const fullRight = full.x + full.w
  const fullBottom = full.y + full.h
  const clampX = (v: number) => Math.min(fullRight, Math.max(full.x, v))
  const maskTop = Math.min(fullBottom, Math.max(full.y, cy))
  const maskBottom = Math.min(fullBottom, Math.max(full.y, cy + ch))

  return (
    <div
      ref={rootRef}
      className="crop-overlay"
      onMouseDown={(e) => {
        // Clicking outside the handles = confirm
        e.stopPropagation()
        confirm()
      }}
      style={{ position: 'absolute', inset: 0, cursor: 'default' }}
    >
      <div
        className="crop-turned"
        style={{
          position: 'absolute',
          inset: 0,
          ...(matrix ? { transform: `matrix(${matrix.join(',')})`, transformOrigin: '0 0' } : {}),
        }}
      >
        {/* Ghost of the FULL original image: crisp inside the frame (masks dim the rest) */}
        {imgSrc && (
          <img
            src={imgSrc}
            alt=""
            draggable={false}
            style={{
              position: 'absolute',
              left: full.x,
              top: full.y,
              width: full.w,
              height: full.h,
              pointerEvents: 'none',
            }}
          />
        )}
        <div
          className="crop-pan"
          style={{ left: full.x, top: full.y, width: full.w, height: full.h }}
          onMouseDown={(e) => onMouseDown('pan', e)}
        />

        {/* Mask layer: translucent outside the crop frame, over the whole original */}
        {/* top */}
        <div
          className="crop-mask"
          style={{ left: full.x, top: full.y, width: full.w, height: maskTop - full.y }}
        />
        {/* bottom */}
        <div
          className="crop-mask"
          style={{
            left: full.x,
            top: maskBottom,
            width: full.w,
            height: fullBottom - maskBottom,
          }}
        />
        {/* left (middle strip) */}
        <div
          className="crop-mask"
          style={{
            left: full.x,
            top: maskTop,
            width: clampX(cx) - full.x,
            height: maskBottom - maskTop,
          }}
        />
        {/* right (middle strip) */}
        <div
          className="crop-mask"
          style={{
            left: clampX(cx + cw),
            top: maskTop,
            width: fullRight - clampX(cx + cw),
            height: maskBottom - maskTop,
          }}
        />

        {/* Crop frame border */}
        <div
          className="crop-frame"
          style={{ left: cx, top: cy, width: cw, height: ch }}
          onMouseDown={(e) => e.stopPropagation()}
        />

        {/* The 8 handles */}
        {(Object.entries(handles) as [HandleId, { x: number; y: number }][]).map(([id, pos]) => (
          <div
            key={id}
            className="crop-handle"
            style={{
              left: pos.x - HANDLE_HALF,
              top: pos.y - HANDLE_HALF,
              width: HANDLE_SIZE,
              height: HANDLE_SIZE,
              cursor: CURSOR[id],
            }}
            onMouseDown={(e) => onMouseDown(id, e)}
          />
        ))}
      </div>
    </div>
  )
}
