/**
 * Print: a degraded-object chip keeps the height its type label gives it.
 * Removing the label box made the chip shorter in print than on the canvas the
 * page windows were sliced on, so every later sheet opened too far down the
 * clone and lost the lines at its top.
 */
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { describe, expect, it } from 'vitest'

const css = readFileSync(join(__dirname, '../src/renderer/styles.css'), 'utf8')

describe('print chip label', () => {
  it('hides the label without taking its box out of the flow', () => {
    const print = css.slice(css.lastIndexOf('@media print {', css.indexOf('#hf-strip-probe')))
    const m = print.match(/\n {2}\.doc-protected-label \{([^}]*)\}/)
    expect(m, 'print .doc-protected-label rule').toBeTruthy()
    expect(m![1]).toMatch(/visibility: hidden !important;/)
    expect(m![1]).not.toMatch(/display:/)
  })
})
