/**
 * Pages a running PDF export has printed; total 0 while its sheets are still
 * being built. overEditor: the export opened the preview itself, so the
 * preview stays out of sight and the progress shows over the document, which
 * is parked for the export: backdrop is the picture of it taken beforehand.
 */
export type ExportProgress = {
  done: number
  total: number
  overEditor: boolean
  canceling: boolean
  /** false once the export is down to one job that prints and writes the file */
  cancelable: boolean
  backdrop: string | null
}

let current: ExportProgress | null = null
const listeners = new Set<() => void>()

function publish(next: ExportProgress | null): void {
  current = next
  listeners.forEach((l) => l())
}

export function setExportProgress(
  next: { done: number; total: number; overEditor: boolean; cancelable?: boolean } | null,
): void {
  if (!next) {
    if (current) publish(null)
    return
  }
  if (
    current &&
    current.done === next.done &&
    current.total === next.total &&
    current.overEditor === next.overEditor &&
    current.cancelable === (next.cancelable ?? true)
  )
    return
  publish({
    ...next,
    cancelable: next.cancelable ?? true,
    canceling: current?.canceling ?? false,
    backdrop: current?.backdrop ?? null,
  })
}

export function setExportBackdrop(backdrop: string): void {
  if (current) publish({ ...current, backdrop })
}

export function requestExportCancel(): void {
  if (current && current.cancelable && !current.canceling) publish({ ...current, canceling: true })
}

export function exportCancelRequested(): boolean {
  return current?.canceling === true
}

export function subscribeExportProgress(listener: () => void): () => void {
  listeners.add(listener)
  return () => listeners.delete(listener)
}

export function exportProgress(): ExportProgress | null {
  return current
}
