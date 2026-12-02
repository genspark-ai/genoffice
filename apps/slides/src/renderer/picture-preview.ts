/** The picture the canvas shows in place of a picture's own while a gallery cell is hovered. */
import { useSyncExternalStore } from 'react'

export interface PicturePreview {
  sourceId: string
  image: HTMLCanvasElement
  /** names this rendering in the canvas's processed-image caches */
  key: string
}

let current: PicturePreview | null = null
const listeners = new Set<() => void>()

export function setPicturePreview(next: PicturePreview | null): void {
  if (current === next) return
  current = next
  for (const fn of listeners) fn()
}

const subscribe = (fn: () => void) => {
  listeners.add(fn)
  return () => listeners.delete(fn)
}

export function usePicturePreview(sourceId: string): PicturePreview | null {
  const now = useSyncExternalStore(subscribe, () => current)
  return now?.sourceId === sourceId ? now : null
}
