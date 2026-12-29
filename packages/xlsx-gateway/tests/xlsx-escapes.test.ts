import { describe, expect, it } from 'vitest'
import { decodeXlsxEscapes, encodeXlsxEscapes } from '../src/gateway/xlsx-escapes'

describe('encodeXlsxEscapes', () => {
  it('encodes C0 controls and noncharacters as _xHHHH_', () => {
    expect(encodeXlsxEscapes('a\u0001b')).toBe('a_x0001_b')
    expect(encodeXlsxEscapes('a\uFFFEb\uFFFFc')).toBe('a_xFFFE_b_xFFFF_c')
  })

  it('drops lone surrogates without splitting valid emoji pairs', () => {
    // dropped, not escaped: decodeXlsxEscapes won't rehydrate a _xD8xx_-shaped
    // escape, so writing one would surface as that literal text instead of
    // being restored or removed
    expect(encodeXlsxEscapes('Revenue\uD840Q1')).toBe('RevenueQ1')
    expect(encodeXlsxEscapes('x\uDFFFy')).toBe('xy')
    expect(encodeXlsxEscapes('ok \u{1F600} end')).toBe('ok \u{1F600} end')
    expect(encodeXlsxEscapes('ok \u{1F600} end')).toContain('\u{1F600}')
  })

  it('still escapes a literal _xHHHH_ marker prefix', () => {
    expect(encodeXlsxEscapes('see _x0001_ raw')).toBe('see _x005F_x0001_ raw')
  })

  it('strips a lone surrogate before the _x005F_ guard so a split marker stays literal', () => {
    // Guard-then-strip would store "_x0041_", which reopens as "A".
    expect(encodeXlsxEscapes('_\uD800x0041_')).toBe('_x005F_x0041_')
    expect(decodeXlsxEscapes(encodeXlsxEscapes('_\uD800x0041_'))).toBe('_x0041_')
    expect(encodeXlsxEscapes('a_\uD83Dx0001_')).toBe('a_x005F_x0001_')
    expect(decodeXlsxEscapes(encodeXlsxEscapes('a_\uD83Dx0001_'))).toBe('a_x0001_')
  })
})

describe('decodeXlsxEscapes', () => {
  it('restores encoded controls but refuses to rehydrate surrogate hex', () => {
    expect(decodeXlsxEscapes('a_x0001_b')).toBe('a\u0001b')
    expect(decodeXlsxEscapes('Revenue_xD840_Q1')).toBe('Revenue_xD840_Q1')
  })
})
