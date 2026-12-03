import { describe, expect, it } from 'vitest'
import { decodeXlsxEscapes, decodeXmlText, encodeXlsxEscapes } from '../src/gateway/xlsx-escapes'

describe('decodeXmlText numeric character references', () => {
  it('decodes in-range references and named entities', () => {
    expect(decodeXmlText('&#65;&#x4e2d;&amp;&quot;')).toBe('A\u4e2d&"')
  })

  it('keeps out-of-range references as text', () => {
    expect(decodeXmlText('a&#x110000;b')).toBe('a&#x110000;b')
  })

  it('keeps lone surrogate references as text so a resave stays valid XML', () => {
    expect(decodeXmlText('&#xD800;')).toBe('&#xD800;')
    const text = decodeXmlText('x&#xD83D;DE00y')
    expect(text).not.toMatch(/[\uD800-\uDFFF]/)
    expect(encodeXlsxEscapes(text)).not.toMatch(/[\uD800-\uDFFF]/)
  })

  it('decodes a surrogate pair written as two references into one character', () => {
    expect(decodeXmlText('a&#xD83D;&#xDE00;b')).toBe('a\u{1F600}b')
    expect(decodeXmlText('&#65;&#55357;&#56832;&#66;')).toBe('A\u{1F600}B')
    // halves that do not pair stay as text
    expect(decodeXmlText('&#xDE00;&#xD83D;')).toBe('&#xDE00;&#xD83D;')
    expect(decodeXmlText('&#xD83D;&#65;')).toBe('&#xD83D;A')
  })

  it('still rejects surrogate _xHHHH_ escapes', () => {
    expect(decodeXlsxEscapes('a_xD800_b')).toBe('a_xD800_b')
    expect(decodeXlsxEscapes('a_xD83D_DE00b')).toBe('a_xD83D_DE00b')
  })
})
