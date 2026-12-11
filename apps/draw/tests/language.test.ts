import { describe, expect, it } from 'vitest'
import { drawioLanguage } from '../src/shared/language'

describe('draw.io language', () => {
  it('maps GenOffice language tags to draw.io locale codes', () => {
    expect(drawioLanguage('zh')).toBe('zh')
    expect(drawioLanguage('zh-CN')).toBe('zh')
    expect(drawioLanguage('zh-TW')).toBe('zh-tw')
    expect(drawioLanguage('pt')).toBe('pt-br')
    expect(drawioLanguage('de-DE')).toBe('de')
    expect(drawioLanguage('ja')).toBe('ja')
  })

  it('falls back to English for unsupported locales', () => {
    expect(drawioLanguage('xx-YY')).toBe('en')
  })
})
