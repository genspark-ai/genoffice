/**
 * The formula preview (function-formula-preview.ts) is drawn through the
 * cell-content interceptor, which every display read goes through. A read
 * that ends up in a file must see the cell's own content, not the preview.
 */
let suspended = 0

export const formulaPreviewSuspended = (): boolean => suspended > 0

/** Runs a synchronous display read with the formula preview off */
export function withoutFormulaPreview<T>(read: () => T): T {
  suspended += 1
  try {
    return read()
  } finally {
    suspended -= 1
  }
}
