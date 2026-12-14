import { describe, expect, it } from 'vitest'

import { isCommandKey } from '../src/command-key'

const keys = (metaKey: boolean, ctrlKey: boolean) => ({ metaKey, ctrlKey })

describe('isCommandKey', () => {
  it('is ⌘ on the Mac, leaving Control to the text system', () => {
    expect(isCommandKey(keys(true, false), true)).toBe(true)
    expect(isCommandKey(keys(false, true), true)).toBe(false)
    // ⌃⌘ chords (Paste Special) still carry the command key
    expect(isCommandKey(keys(true, true), true)).toBe(true)
  })

  it('is Ctrl on Windows and Linux, without the Windows / Super key', () => {
    expect(isCommandKey(keys(false, true), false)).toBe(true)
    expect(isCommandKey(keys(true, false), false)).toBe(false)
    expect(isCommandKey(keys(true, true), false)).toBe(false)
  })
})
