import type { VoiceConfirm } from '../../shared/voice-api'
import type { ConsentTarget } from './voice-guard'

/**
 * An action that sends, deletes or pays is put to the user while its call waits:
 * a card with two buttons in the voice window, read aloud, answered by a button
 * or by voice. The call goes on with that same action on a yes, and ends the
 * command otherwise. Electron-free, so it runs under vitest.
 */

/** with no answer by then, nothing is done */
export const CONFIRM_MS = 60_000

/** `other`: the user said something that is not an answer, and that is what they want now */
export type ConfirmAnswer = 'yes' | 'no' | 'timeout' | 'other'
/** how a yes or a no was given */
export interface Confirmed {
  answer: ConfirmAnswer
  by?: 'button' | 'said'
}

export interface Confirmer {
  /** resolves with the user's answer; rejects when `signal` aborts */
  ask(
    target: ConsentTarget,
    card: Omit<VoiceConfirm, 'id'>,
    signal: AbortSignal,
  ): Promise<Confirmed>
  /** one of the card's buttons */
  press(id: string, yes: boolean): void
  /**
   * Something was said or typed, begun at `began`: null when no question is open, else whether it was a yes to it.
   * `early`: it names the action but was begun before the question showed, so it repeats the command and answers nothing.
   */
  heard(said: string, began: number): 'yes' | 'other' | 'early' | null
}

export function createConfirmer(deps: {
  show(card: VoiceConfirm): void
  hide(id: string): void
  agrees(said: string, target: ConsentTarget): boolean
  now(): number
}): Confirmer {
  let open: {
    id: string
    target: ConsentTarget
    shownAt: number
    settle(answer: ConfirmAnswer, by?: Confirmed['by']): void
  } | null = null
  let count = 0
  return {
    ask(target, card, signal) {
      open?.settle('other')
      const id = String(++count)
      return new Promise<Confirmed>((resolve, reject) => {
        signal.throwIfAborted()
        const close = (): void => {
          clearTimeout(timer)
          signal.removeEventListener('abort', aborted)
          open = null
          deps.hide(id)
        }
        const aborted = (): void => {
          close()
          reject(signal.reason instanceof Error ? signal.reason : new Error('aborted'))
        }
        const settle = (answer: ConfirmAnswer, by?: Confirmed['by']): void => {
          close()
          resolve(by ? { answer, by } : { answer })
        }
        const timer = setTimeout(() => settle('timeout'), CONFIRM_MS)
        signal.addEventListener('abort', aborted)
        open = { id, target, shownAt: deps.now(), settle }
        deps.show({ ...card, id })
      })
    },
    press(id, yes) {
      if (open?.id === id) open.settle(yes ? 'yes' : 'no', 'button')
    },
    heard(said, began) {
      if (!open) return null
      const yes = deps.agrees(said, open.target)
      if (yes && began < open.shownAt) return 'early'
      open.settle(yes ? 'yes' : 'other', 'said')
      return yes ? 'yes' : 'other'
    },
  }
}
