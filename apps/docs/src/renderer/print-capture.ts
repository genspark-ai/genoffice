// Chromium captures the live sheets asynchronously, including while a system
// dialog is open. Keep the document, sheet visibility and zoom owned by one job.
export { PDF_PRINT_GROUP_PAGES } from '../shared/ipc'
export const PRINT_CANVAS_PARKED = 'genoffice:print-canvas-parked'
export const PRINT_CANVAS_RESUMED = 'genoffice:print-canvas-resumed'

let capture: Promise<void> | undefined
let groupJob: AbortController | undefined
let resources = new AbortController()
let replacements = 0

export function outputResourcesSignal(): AbortSignal {
  return resources.signal
}

/** Called immediately before switching the document's fonts and media. Superseding
 * opens may overlap until the older one notices it has been cancelled. */
export function beginOutputResourceChange(): () => void {
  replacements++
  resources.abort()
  return () => {
    if (--replacements === 0) resources = new AbortController()
  }
}

export function activePrintCapture() {
  return capture
}

export function cancelGroupedPrint(): void {
  groupJob?.abort()
}

export function commitGroupedPrint(signal: AbortSignal): void {
  signal.throwIfAborted()
  if (groupJob?.signal === signal) groupJob = undefined
}

export function beginPrintCapture(job?: AbortController): (() => void) | undefined {
  if (capture || resources.signal.aborted) return
  groupJob = job
  let release!: () => void
  capture = new Promise<void>((resolve) => {
    release = () => {
      capture = undefined
      groupJob = undefined
      resolve()
    }
  })
  return release
}
