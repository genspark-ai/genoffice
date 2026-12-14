import { describe, expect, it } from 'vitest'
import {
  formulaPreviewSuspended,
  withoutFormulaPreview,
} from '../src/renderer/formula-preview-suspend'

// A display read that goes into a file (CSV) must not carry the formula an
// open Insert Function dialog is previewing in its target cell
describe('withoutFormulaPreview', () => {
  it('is off only for the duration of the read, nested reads included', () => {
    expect(formulaPreviewSuspended()).toBe(false)
    const seen = withoutFormulaPreview(() => [
      formulaPreviewSuspended(),
      withoutFormulaPreview(formulaPreviewSuspended),
      formulaPreviewSuspended(),
    ])
    expect(seen).toEqual([true, true, true])
    expect(formulaPreviewSuspended()).toBe(false)
  })

  it('comes back on when the read throws', () => {
    expect(() =>
      withoutFormulaPreview(() => {
        throw new Error('read failed')
      }),
    ).toThrow('read failed')
    expect(formulaPreviewSuspended()).toBe(false)
  })
})
