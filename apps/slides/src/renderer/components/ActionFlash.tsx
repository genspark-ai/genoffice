/** Highlight click / Highlight when mouse over: the object flashes inverted for a moment */
import { useEffect } from 'react'

export interface ActionFlashState {
  box: { x: number; y: number; w: number; h: number }
  nonce: number
}

const FLASH_MS = 220

export function ActionFlash({
  flash,
  slideWidth,
  slideHeight,
  onDone,
}: {
  flash: ActionFlashState | null
  slideWidth: number
  slideHeight: number
  onDone: () => void
}) {
  useEffect(() => {
    if (!flash) return
    const timer = window.setTimeout(onDone, FLASH_MS)
    return () => window.clearTimeout(timer)
  }, [flash]) // eslint-disable-line react-hooks/exhaustive-deps
  if (!flash) return null
  const { box } = flash
  return (
    <div
      className="ss-action-flash"
      data-testid="action-flash"
      style={{
        left: `${(box.x / slideWidth) * 100}%`,
        top: `${(box.y / slideHeight) * 100}%`,
        width: `${(box.w / slideWidth) * 100}%`,
        height: `${(box.h / slideHeight) * 100}%`,
      }}
    />
  )
}
