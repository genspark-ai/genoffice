/**
 * Set Transparent Color: lies over the picture's frame, turned with it, and
 * reports where in the frame the next click lands. Esc or a click elsewhere ends it.
 */
import React, { useEffect } from 'react'
import { useEscOverlay } from './esc-overlay'

interface Props {
  box: { x: number; y: number; w: number; h: number; rotationDeg?: number }
  /** the click's place in the frame, 0..1 each way */
  onPick: (fx: number, fy: number) => void
  onCancel: () => void
}

export function TransparentColorOverlay({ box, onPick, onCancel }: Props) {
  useEscOverlay(true, onCancel)
  useEffect(() => {
    // a press that is not on the picture gives the pointer back
    const away = (e: MouseEvent) => {
      if (!(e.target as HTMLElement | null)?.closest?.('.pic-transparent-pick')) onCancel()
    }
    window.addEventListener('mousedown', away, true)
    return () => window.removeEventListener('mousedown', away, true)
  }, [onCancel])
  return (
    <div
      className="pic-transparent-pick"
      data-testid="pic-transparent-pick"
      style={{
        left: box.x,
        top: box.y,
        width: box.w,
        height: box.h,
        transform: box.rotationDeg ? `rotate(${box.rotationDeg}deg)` : undefined,
      }}
      onMouseDown={(e) => e.stopPropagation()}
      onClick={(e) => {
        e.stopPropagation()
        // offsetX/Y are in the element's own space, so the turn is already taken out
        onPick(e.nativeEvent.offsetX / box.w, e.nativeEvent.offsetY / box.h)
      }}
    />
  )
}
