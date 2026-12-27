import { useSyncExternalStore } from 'react'

/**
 * Word's Lock aspect ratio for the selected picture, shown by the ribbon's Size
 * group and the Format Picture pane alike. It is per picture: the ribbon turns
 * it back on when another picture is selected.
 */
let locked = true
const listeners = new Set<() => void>()

export function setPictureAspectLock(on: boolean): void {
  if (locked === on) return
  locked = on
  for (const fn of listeners) fn()
}

export const usePictureAspectLock = (): boolean =>
  useSyncExternalStore(
    (fn) => {
      listeners.add(fn)
      return () => {
        listeners.delete(fn)
      }
    },
    () => locked,
  )
