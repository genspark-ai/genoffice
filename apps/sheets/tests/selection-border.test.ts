import { describe, expect, it } from 'vitest'

import { excelSelectionStyle } from '../src/renderer/selection-border'

const defaults = { stroke: '#217346', strokeWidth: 1 }

describe('Excel selection outline', () => {
  it('draws the normal selection two pixels wide', () => {
    expect(excelSelectionStyle(undefined, defaults, defaults)).toMatchObject({ strokeWidth: 2 })
    expect(excelSelectionStyle({ stroke: '#217346' }, undefined, defaults)).toMatchObject({
      strokeWidth: 2,
    })
  })

  it('leaves formula reference ranges and the dashed copy outline alone', () => {
    const reference = { stroke: '#9e6de3', strokeWidth: 1 }
    expect(excelSelectionStyle(reference, undefined, defaults)).toBe(reference)
    const copy = { stroke: '#217346', strokeWidth: 1, strokeDash: 8 }
    expect(excelSelectionStyle(copy, undefined, defaults)).toBe(copy)
  })

  it('keeps a width a caller already chose', () => {
    const thick = { stroke: '#217346', strokeWidth: 3 }
    expect(excelSelectionStyle(thick, undefined, defaults)).toBe(thick)
  })
})
