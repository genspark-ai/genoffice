import { describe, expect, it } from 'vitest'
import { arabicContextualForms } from '../src/index'

const hex = (text: string) => [...text].map((ch) => ch.codePointAt(0)!.toString(16)).join(' ')

describe('arabicContextualForms', () => {
  it('leaves text without Arabic letters alone', () => {
    expect(arabicContextualForms('Margin 42%')).toBe('Margin 42%')
  })

  it('gives each letter the form its neighbours join it into', () => {
    // beh yeh teh: initial, medial, final
    expect(hex(arabicContextualForms('\u0628\u064a\u062a'))).toBe('fe91 fef4 fe96')
    // dal joins only backwards: the letter after it starts again
    expect(hex(arabicContextualForms('\u0628\u062f\u0628'))).toBe('fe91 feaa fe8f')
    // a letter alone, and words apart, stay isolated or start again
    expect(hex(arabicContextualForms('\u0628 \u0628\u0628'))).toBe('fe8f 20 fe91 fe90')
  })

  it('joins across marks and draws lam + alef as one glyph', () => {
    expect(hex(arabicContextualForms('\u0628\u064e\u0628'))).toBe('fe91 64e fe90')
    expect(hex(arabicContextualForms('\u0644\u0627'))).toBe('fefb')
    expect(hex(arabicContextualForms('\u0628\u0644\u0627\u0628'))).toBe('fe91 fefc fe8f')
  })

  it('ends a word in alef maksura with its final form', () => {
    expect(hex(arabicContextualForms('\u0639\u0644\u0649'))).toBe('fecb fee0 fef0')
    expect(hex(arabicContextualForms('\u0649'))).toBe('feef')
  })

  it('joins across direction marks and beside a zero-width joiner, not across a non-joiner', () => {
    expect(hex(arabicContextualForms('\u0628\u200f\u0628'))).toBe('fe91 200f fe90')
    expect(hex(arabicContextualForms('\u0628\u200d'))).toBe('fe91 200d')
    expect(hex(arabicContextualForms('\u200d\u0628'))).toBe('200d fe90')
    expect(hex(arabicContextualForms('\u0628\u200c\u0628'))).toBe('fe8f 200c fe8f')
  })

  it('joins the Persian letters as well', () => {
    // peh, farsi yeh
    expect(hex(arabicContextualForms('\u067e\u06cc'))).toBe('fb58 fbfd')
  })

  it('normalizes back to the letters', () => {
    const word = '\u0627\u0644\u0633\u0644\u0627\u0645'
    expect(arabicContextualForms(word).normalize('NFKC')).toBe(word)
  })
})
