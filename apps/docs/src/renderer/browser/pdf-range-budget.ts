/**
 * How many PDFium instances convert one PDF (pdf-import-worker.ts): enough to
 * use the cores on a long file, few enough that their copies of it fit the
 * device's memory.
 */

/** a share of fewer pages than this is not worth a worker's start-up */
const PAGES_PER_WORKER = 40
/** most PDFium instances one conversion runs, this worker's included */
const MAX_RANGE_WORKERS = 4
/** what the extra instances' copies of the PDF may take, at most */
const RANGE_COPIES_MAX_BYTES = 400 * 1024 * 1024
/** ... and per GiB of the device's memory (navigator.deviceMemory) */
const RANGE_COPIES_BYTES_PER_GIB = 96 * 1024 * 1024
/** the memory assumed where the browser does not tell */
const DEFAULT_DEVICE_MEMORY_GIB = 4

/**
 * What the extra instances' copies of the PDF may take on this device. Each
 * extra instance holds the file once, in its PDFium heap (its JS copy is
 * released when the document opens), next to the pages it converts: a small
 * device gets fewer instances, down to this worker alone.
 */
export function rangeCopiesBudget(deviceMemoryGib: number | undefined): number {
  const gib =
    typeof deviceMemoryGib === 'number' && deviceMemoryGib > 0
      ? deviceMemoryGib
      : DEFAULT_DEVICE_MEMORY_GIB
  return Math.min(RANGE_COPIES_MAX_BYTES, Math.floor(gib * RANGE_COPIES_BYTES_PER_GIB))
}

/** how many PDFium instances convert a PDF of `pdfBytes` bytes and `pages` pages */
export function rangeInstanceCount(
  pages: number,
  pdfBytes: number,
  cores: number,
  deviceMemoryGib: number | undefined,
): number {
  const extraByMemory = Math.floor(rangeCopiesBudget(deviceMemoryGib) / Math.max(1, pdfBytes))
  return Math.max(
    1,
    Math.min(
      MAX_RANGE_WORKERS,
      Math.max(1, cores - 1),
      Math.floor(pages / PAGES_PER_WORKER),
      1 + extraByMemory,
    ),
  )
}
