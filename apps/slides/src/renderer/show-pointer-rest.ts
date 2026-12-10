/** The show's Automatic pointer: the arrow goes once the mouse has rested, and any move brings it back. */
import { useCallback, useEffect, useRef, useState, type MouseEvent } from 'react'
import { POINTER_IDLE_MS } from './show-keys'

export function usePointerRest(automatic: boolean): {
  idle: boolean
  onMouseMove: (e: MouseEvent) => void
} {
  const [idle, setIdle] = useState(false)
  const ref = useRef<{ timer: number | null; x: number; y: number }>({ timer: null, x: -1, y: -1 })
  const rest = useCallback(() => {
    const at = ref.current
    if (at.timer != null) window.clearTimeout(at.timer)
    at.timer = window.setTimeout(() => setIdle(true), POINTER_IDLE_MS)
  }, [])
  useEffect(() => {
    const at = ref.current
    setIdle(false)
    if (automatic) rest()
    return () => {
      if (at.timer != null) window.clearTimeout(at.timer)
      at.timer = null
    }
  }, [automatic, rest])
  const onMouseMove = useCallback(
    (e: MouseEvent) => {
      const at = ref.current
      // hiding the cursor can itself report a move at the same spot
      const moved = e.clientX !== at.x || e.clientY !== at.y
      at.x = e.clientX
      at.y = e.clientY
      if (!automatic || !moved) return
      setIdle(false)
      rest()
    },
    [automatic, rest],
  )
  return { idle, onMouseMove }
}
