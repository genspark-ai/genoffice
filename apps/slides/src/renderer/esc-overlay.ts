import { useEffect, useLayoutEffect, useRef, useSyncExternalStore } from 'react'

// Overlays that consume Escape from their own window listeners register here so
// the global shortcut handler (attached first, so it cannot see their
// preventDefault) leaves the key to them. They stack in the order they open:
// Escape is answered by the one on top, so a dialog opened from a dialog closes
// alone and what was changed underneath is still there.
const stack: object[] = []
const listeners = new Set<() => void>()
const notify = (): void => listeners.forEach((l) => l())

export function useEscOverlay(open: boolean, onEscape?: () => void): void {
  const cb = useRef(onEscape)
  useEffect(() => {
    cb.current = onEscape
  }, [onEscape])
  // at commit, not after the first paint: Escape pressed on an overlay that has just
  // appeared must already find it here, or the global shortcuts act on what is under it
  useLayoutEffect(() => {
    if (!open) return
    const self = {}
    stack.push(self)
    notify()
    const onKey = (e: KeyboardEvent): void => {
      // the Escape that drops an IME candidate is not the overlay's
      if (e.key === 'Escape' && !e.isComposing && stack[stack.length - 1] === self) cb.current?.()
    }
    window.addEventListener('keydown', onKey)
    return () => {
      window.removeEventListener('keydown', onKey)
      stack.splice(stack.indexOf(self), 1)
      notify()
    }
  }, [open])
}

export function useEscOverlayOpen(): boolean {
  return useSyncExternalStore(
    (l) => {
      listeners.add(l)
      return () => listeners.delete(l)
    },
    () => stack.length > 0,
  )
}
