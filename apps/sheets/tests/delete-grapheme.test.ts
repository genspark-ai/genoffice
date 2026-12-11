// genoffice#3166: Backspace/Delete remove one character in connected scripts
import { describe, expect, it } from 'vitest'

import {
  graphemeAfter,
  graphemeBefore,
  narrowedDeleteLength,
} from '../src/renderer/delete-grapheme'

const ARABIC = 'مرحبا' // مرحبا, laid out as one shaped glyph
const word = { count: 5, content: ARABIC, streamType: '' }

describe('grapheme lengths', () => {
  it('counts one cluster at the caret', () => {
    expect(graphemeBefore(`${ARABIC}\r\n`, 5)).toBe(1)
    expect(graphemeAfter(`${ARABIC}\r\n`, 0)).toBe(1)
    // an emoji (two code units) and a letter with a combining mark stay whole
    expect(graphemeBefore('a\u{1F600}', 3)).toBe(2)
    expect(graphemeBefore('é', 2)).toBe(2)
    expect(graphemeBefore('abc', 0)).toBe(0)
    expect(graphemeAfter('abc', 3)).toBe(0)
  })
})

describe('narrowedDeleteLength', () => {
  it('narrows a delete inside a shaped Arabic word to one letter', () => {
    expect(narrowedDeleteLength(`${ARABIC}\r\n`, 5, 'left', word)).toBe(1)
    expect(narrowedDeleteLength(`${ARABIC}\r\n`, 0, 'right', word)).toBe(1)
  })

  it('leaves ordinary glyphs, paragraph marks and pictures to Univer', () => {
    expect(
      narrowedDeleteLength('hello\r\n', 5, 'left', { count: 1, content: 'o', streamType: '' }),
    ).toBeNull()
    expect(
      narrowedDeleteLength('a\r\n', 2, 'left', { count: 1, content: '\r', streamType: '\r' }),
    ).toBeNull()
    expect(
      narrowedDeleteLength('\b\r\n', 1, 'left', { count: 1, content: '\b', streamType: '\b' }),
    ).toBeNull()
    expect(narrowedDeleteLength(`${ARABIC}\r\n`, 5, 'left', null)).toBeNull()
  })

  it('keeps a multi-unit cluster whole when it is the whole glyph', () => {
    expect(
      narrowedDeleteLength('a\u{1F600}\r\n', 3, 'left', {
        count: 2,
        content: '\u{1F600}',
        streamType: '',
      }),
    ).toBeNull()
  })
})
