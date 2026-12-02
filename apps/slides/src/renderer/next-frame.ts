/** How long a frame is waited for before going on without it */
export const FRAME_WAIT_MS = 120

/**
 * The next frame, or a short wait where the window gives none. A window that is
 * hidden or fully covered is given no frames at all, so waiting on one alone
 * never ends: a screenshot for the layout check hung there until the window was
 * shown again. Drawing a stage to a canvas does not need the frame; the wait
 * only lets a pending batch draw land first where frames do come.
 */
export function nextFrame(): Promise<void> {
  return new Promise((resolve) => {
    let done = false
    const finish = () => {
      if (done) return
      done = true
      clearTimeout(timer)
      resolve()
    }
    const timer = setTimeout(finish, FRAME_WAIT_MS)
    requestAnimationFrame(finish)
  })
}
