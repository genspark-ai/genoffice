import { readFileSync } from 'node:fs'
import { resolve } from 'node:path'
import { describe, expect, it } from 'vitest'

const MAINS = ['src/main/index.ts', '../sheets/src/main/sheets-main.ts']

describe('accessibility support', () => {
  // Chromium turns it on by itself when an assistive client asks; forced, every window
  // keeps and re-serializes an accessibility tree, tens of ms a keystroke in a long document
  it.each(MAINS)('is left to Chromium in %s', (file) => {
    expect(readFileSync(resolve(__dirname, '..', file), 'utf8')).not.toContain(
      'setAccessibilitySupportEnabled(true)',
    )
  })
})
