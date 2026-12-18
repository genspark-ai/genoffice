import { PAINTED_FRAME_FALLBACK_MS } from '../phased-content'

/** A page mounted inside a frame callback is not painted yet. Leave it a
 * browser paint before starting the remaining main-thread pagination. */
export function afterInitialViewportPaint(
  win: Window,
  signal: AbortSignal,
  present: (mounted: () => void) => void,
) {
  return new Promise<void>((resolve, reject) => {
    signal.throwIfAborted()
    let first = 0
    let second = 0
    let fallback = 0
    let finished = false
    let mounted = false
    function finish() {
      if (finished) return
      finished = true
      win.cancelAnimationFrame(first)
      win.cancelAnimationFrame(second)
      win.clearTimeout(fallback)
      signal.removeEventListener('abort', finish)
      if (signal.aborted) reject(signal.reason)
      else resolve()
    }
    signal.addEventListener('abort', finish, { once: true })
    try {
      present(() => {
        if (finished || mounted) return
        mounted = true
        // Host-side background tabs may throttle animation frames.
        fallback = win.setTimeout(finish, PAINTED_FRAME_FALLBACK_MS)
        first = win.requestAnimationFrame(() => {
          second = win.requestAnimationFrame(finish)
        })
      })
    } catch (error) {
      reject(error)
      finish()
    }
  })
}
