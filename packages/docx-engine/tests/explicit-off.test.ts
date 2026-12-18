/**
 * A run's own toggle off (bold, italic, strike, dstrike) must reach the saved
 * rPr even when the raw rPr has no element for it: leaving it out lets a
 * character style that turns the toggle on win again.
 */
import { describe, expect, it } from 'vitest'
import { mergeRPrModel } from '../src/generate'

const STYLED = '<w:rPr><w:rStyle w:val="Strong"/></w:rPr>'
const styled = { text: 'x', styleId: 'Strong', rawRPr: STYLED }

describe('explicit toggle off on a styled run', () => {
  it('keeps an explicit bold off on a styled run', () => {
    expect(mergeRPrModel(STYLED, styled, false)).toBe(STYLED)
    const xml = mergeRPrModel(STYLED, { ...styled, bold: false }, false)
    expect(xml).toContain('<w:rStyle w:val="Strong"/>')
    expect(xml).toContain('<w:b w:val="0"/>')
  })

  it('writes the complex-script twin off for an rtl run', () => {
    const xml = mergeRPrModel(STYLED, { ...styled, cs: true, bold: false }, false)
    expect(xml).toContain('<w:bCs w:val="0"/>')
  })

  it('writes italic, strike and dstrike off the same way', () => {
    expect(mergeRPrModel(STYLED, { ...styled, italic: false }, false)).toContain('<w:i w:val="0"/>')
    expect(mergeRPrModel(STYLED, { ...styled, strike: false }, false)).toContain(
      '<w:strike w:val="0"/>',
    )
    expect(mergeRPrModel(STYLED, { ...styled, dstrike: false }, false)).toContain(
      '<w:dstrike w:val="0"/>',
    )
  })

  it('keeps the bytes of an off already in the raw rPr', () => {
    const raw = '<w:rPr><w:rStyle w:val="Strong"/><w:b w:val="false"/></w:rPr>'
    expect(mergeRPrModel(raw, { ...styled, rawRPr: raw, bold: false }, false)).toBe(raw)
  })

  it('still clears a raw bold when the model drops it', () => {
    const raw = '<w:rPr><w:b/></w:rPr>'
    expect(mergeRPrModel(raw, { text: 'x', rawRPr: raw }, false)).not.toContain('<w:b/>')
  })
})
