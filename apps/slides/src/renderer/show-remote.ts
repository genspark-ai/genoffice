import { gotoPosition } from './show-keys'

/** Stepping a running show from outside it (voice control), without a key press to stand in for it. */
export type ShowNav =
  | { type: 'next' | 'prev' | 'first' | 'last' }
  /** 1-based slide number as printed in the deck */
  | { type: 'goto'; slideNumber: number }

export interface ShowRemote {
  /**
   * `held`: the show is not taking steps now (a menu or a question is up, or it runs by itself).
   * `restored`: the screen was blacked out, and like a key the step only brought the slide back.
   */
  nav(action: ShowNav): 'ran' | 'restored' | 'held'
  at(): { pos: number; slide: number; ended: boolean }
}

interface ShowMoves {
  next(): void
  prev(): void
  goTo(pos: number): void
  setEnded(ended: boolean): void
  order: readonly number[]
}

/** The steps the show's keys and its remote share. */
export function runShowNav(action: ShowNav, show: ShowMoves): void {
  if (action.type === 'next') return show.next()
  if (action.type === 'prev') return show.prev()
  const pos =
    action.type === 'goto'
      ? gotoPosition(action.slideNumber, show.order)
      : action.type === 'first'
        ? 0
        : show.order.length - 1
  if (pos == null) return
  show.setEnded(false)
  show.goTo(pos)
}

let running: ShowRemote | null = null

export function registerShowRemote(remote: ShowRemote): () => void {
  running = remote
  return () => {
    if (running === remote) running = null
  }
}

export const showRemote = (): ShowRemote | null => running
