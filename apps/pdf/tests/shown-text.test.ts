import { describe, expect, it } from 'vitest'
import { shownTextBytes } from '../src/main/shown-text'

const count = (content: string, enough = 1000) =>
  shownTextBytes(
    Uint8Array.from(content, (c) => c.charCodeAt(0)),
    enough,
  )

describe('shownTextBytes', () => {
  it('counts the strings of every text-showing operator', () => {
    expect(count('BT /F1 12 Tf (abc) Tj [(de) -20 <0041 0042>] TJ (f) \' 1 2 (gh) " ET')).toBe(10)
  })

  it('counts nested and escaped parentheses as string bytes', () => {
    expect(count('(a(b)c\\)) Tj')).toBe(6)
  })

  it('ignores strings no operator shows', () => {
    expect(count('/Span <</ActualText (hidden)>> BDC 0 0 m (x) 10 20 l S EMC')).toBe(0)
  })

  it('does not read comments, string content or inline image data as operators', () => {
    expect(count('% (a) Tj\n((b) Tj) pop BI /W 1 /H 1 ID (c) Tj EI Q')).toBe(0)
  })

  it('leaves spaces and NUL bytes out of the count', () => {
    expect(count('(a b  c) Tj <0020 0041 2000> Tj')).toBe(3 + 1)
  })

  it('reads escapes for what they stand for', () => {
    expect(count('(\\040\\000\\40 \\n\\\n) Tj')).toBe(0)
    expect(count('(\\101\\\\\\(\\)) Tj')).toBe(4)
  })

  it('stops at the amount asked for', () => {
    expect(count('(abcdef) Tj (ghijkl) Tj (mnopqr) Tj', 8)).toBe(8)
  })
})
