/**
 * Runs background work that blocks the page between the user's inputs. A
 * serialized recovery copy of a long document takes most of a second; on a
 * fixed timer it landed in the middle of a sentence being typed.
 */

const INPUT_EVENTS = ['keydown', 'pointerdown', 'wheel', 'input', 'compositionupdate'] as const

/** how often a state that sends no events is looked at again */
const ACTIVE_POLL_MS = 250

let lastInput = 0
/** a button held down: a drag is input for as long as it lasts */
let pointerHeld = false

// from the start: attached only once work is asked for, the typing before
// the first request would not count
if (typeof window !== 'undefined') {
  const on = (type: string, handler: (e: Event) => void) =>
    window.addEventListener(type, handler, { capture: true, passive: true })
  const note = () => {
    lastInput = performance.now()
  }
  const release = () => {
    pointerHeld = false
    note()
  }
  for (const type of INPUT_EVENTS) on(type, note)
  on('pointerdown', () => {
    pointerHeld = true
  })
  on('pointerup', release)
  on('pointercancel', release)
  // the window's own blur: a control losing focus mid-drag is captured here too
  on('blur', (e) => {
    if (e.target === e.currentTarget) release()
  })
}

export interface InputIdleOptions {
  /** how long the user must have been quiet */
  idleMs?: number
  /** the work runs after this long however busy the user is */
  maxWaitMs?: number
  /** input the events above do not show, such as an open composition */
  busy?: () => boolean
}

/** Run `task` once the user pauses; returns a function that cancels it. */
export function runWhenInputIdle(task: () => void, options: InputIdleOptions = {}): () => void {
  const { idleMs = 1500, maxWaitMs = 20_000, busy } = options
  const asked = performance.now()
  let timer = 0
  const check = () => {
    const now = performance.now()
    // reading the candidates of a composition, or holding a drag still, sends
    // no event: while it lasts it is the latest input, so the pause is
    // counted from its end
    const active = pointerHeld || !!busy?.()
    if (active) lastInput = now
    const quiet = now - lastInput
    const waited = now - asked
    if (quiet >= idleMs || waited >= maxWaitMs) {
      timer = 0
      task()
      return
    }
    const next = active ? ACTIVE_POLL_MS : idleMs - quiet
    timer = window.setTimeout(check, Math.min(next, maxWaitMs - waited))
  }
  check()
  return () => {
    if (timer) window.clearTimeout(timer)
    timer = 0
  }
}
