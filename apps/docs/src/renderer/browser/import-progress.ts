import type { OneShotProgress } from '@genoffice/host/one-shot-worker'

/**
 * How far the import of the file being opened has got, for the "Opening…"
 * screen and the status bar: a PDF converts for seconds to minutes before
 * the editor has anything to show. Null when no import is running.
 */
let current: OneShotProgress | null = null
const listeners = new Set<() => void>()

export function setImportProgress(progress: OneShotProgress | null): void {
  if (progress === current) return
  current = progress
  for (const listener of listeners) listener()
}

/** the running import's progress (useSyncExternalStore snapshot) */
export function importProgress(): OneShotProgress | null {
  return current
}

export function subscribeImportProgress(listener: () => void): () => void {
  listeners.add(listener)
  return () => listeners.delete(listener)
}

/** whole percent done, never 100 before the import has finished */
export function importPercent(progress: OneShotProgress): number {
  if (!(progress.total > 0)) return 0
  return Math.min(99, Math.max(0, Math.floor((100 * progress.done) / progress.total)))
}
