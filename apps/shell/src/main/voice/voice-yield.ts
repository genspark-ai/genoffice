/**
 * The user comes first while a spoken command acts: their own mouse or keyboard,
 * a sentence they have begun, or text they are typing to the assistant holds the
 * next action back until they are done. Electron-free, so it runs under vitest.
 */

/** quiet time after the user's last input before the command goes on */
export const RESUME_MS = 1500
/** a sentence or a typed line that never ends does not hold a command for good */
export const HELD_MAX_MS = 8000
const POLL_MS = 100

export const USER_TOOK_OVER =
  'Not done: the user used the mouse or keyboard just now, so what is in front may have changed. Read the window or look at the screen again, then go on from what it shows.'
export const USER_SPOKE =
  'Not done: the user said something while you were working. It follows these results: decide from it what to do.'

export interface Yielding {
  /** the user's own input, seen now; `own` when it went to the assistant's window and changed nothing else */
  input(own: boolean): void
  /** resolves once the user has been quiet for RESUME_MS and is neither speaking nor typing to the assistant */
  quiet(signal: AbortSignal): Promise<void>
  /** whether the user has worked the screen since it was last read */
  took(): boolean
  /** how much the user has done so far: taken before a reading starts */
  stamp(): number
  /** the screen has been read again; a reading the user acted during leaves the takeover standing */
  read(stamp: number): void
  reset(): void
}

export function createYielding(deps: {
  now(): number
  pause(ms: number): Promise<void>
  /** the user is in the middle of a sentence, or of a line typed to the assistant */
  busy(): boolean
  /** a wait began or ended; `forInput` when it is the user's mouse or keyboard that is waited for */
  onWait?(waiting: boolean, forInput: boolean): void
}): Yielding {
  let lastInput = -Infinity
  let took = false
  let inputs = 0
  // kept between waits: one endless sentence holds the command once, not once per action
  let heldSince: number | null = null
  return {
    input(own) {
      lastInput = deps.now()
      if (own) return
      took = true
      inputs += 1
    },
    async quiet(signal) {
      let waited = false
      let shown: boolean | null = null
      try {
        for (;;) {
          signal.throwIfAborted()
          const now = deps.now()
          if (deps.busy()) heldSince ??= now
          else heldSince = null
          const held = heldSince !== null && now - heldSince < HELD_MAX_MS
          if (!held && now - lastInput >= RESUME_MS) return
          // a wait that began for a sentence may go on for the mouse: the badge follows
          const forInput = now - lastInput < RESUME_MS
          if (forInput !== shown) deps.onWait?.(true, (shown = forInput))
          waited = true
          await deps.pause(POLL_MS)
        }
      } finally {
        if (waited) deps.onWait?.(false, false)
      }
    },
    took: () => took,
    stamp: () => inputs,
    read(stamp) {
      if (stamp === inputs) took = false
    },
    reset() {
      lastInput = -Infinity
      took = false
      heldSince = null
    },
  }
}

/** Whether this call shows the screen as it is now; a window's text alone leaves its numbered controls as they were read. */
export const readsTheScreen = (name: string, args: Record<string, unknown>): boolean =>
  name === 'look_screen' || (name === 'read_window' && args.whole !== true)

/** Tools that act on what was read or seen before: stale once the user has worked the screen. */
export const ACTS_ON_WHAT_WAS_READ = new Set([
  'press_control',
  'type_in_control',
  'drag_control',
  'set_control',
  'scroll_window',
  'press_keys',
  'click_point',
  'drag_point',
  'point_out',
])
