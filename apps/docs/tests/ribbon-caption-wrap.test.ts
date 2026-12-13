import { describe, expect, it } from 'vitest'
import {
  captionWrapWidth,
  keepsOneLine,
  twoLineWidth,
  wrapBigCaptions,
} from '../src/renderer/components/ribbon-caption-wrap'

describe('twoLineWidth', () => {
  it('puts the break where the wider line is narrowest', () => {
    // "Insert Table of Figures": Insert Table | of Figures
    expect(twoLineWidth([34, 30, 12, 42], 3)).toBe(67)
  })

  it('gives each of two words its own line', () => {
    expect(twoLineWidth([30, 45], 3)).toBe(45)
  })
})

describe('captionWrapWidth', () => {
  it('leaves a caption that fits the one-line cap on one line', () => {
    // "Web Layout" at 11px: 25 + 3 + 22 = 50 <= 55
    expect(captionWrapWidth([25, 22], 3, 55)).toBeNull()
  })

  it('balances a caption past the cap over two lines', () => {
    // "Alle Fenster zusammenführen": Alle Fenster | zusammenführen
    expect(captionWrapWidth([20, 33, 76], 3, 55)).toBe(76)
  })
})

describe('keepsOneLine', () => {
  it('keeps a CJK caption whole, Latin token and all', () => {
    // "AI" in front of a Han caption, and in front of a Han + kana one
    expect(keepsOneLine('AI \u601d\u7ef4\u5bfc\u56fe')).toBe(true)
    expect(keepsOneLine('AI \u8981\u7d04')).toBe(true)
  })

  it('keeps the product name whole', () => {
    expect(keepsOneLine('Genspark AI')).toBe(true)
  })

  it('lets a caption of Latin words fold', () => {
    expect(keepsOneLine('Table of Contents')).toBe(false)
    expect(keepsOneLine('Alle Fenster zusammenführen')).toBe(false)
  })
})

describe('wrapBigCaptions', () => {
  it('drops the width a longer caption left behind once the caption is one word', () => {
    const root = document.createElement('div')
    root.innerHTML =
      '<button class="rb-big"><span class="rb-big-icon"></span><span>Seitenzahl</span></button>'
    const caption = root.querySelector<HTMLElement>('.rb-big > span:not(.rb-big-icon)')!
    caption.style.maxWidth = '40px'
    wrapBigCaptions(root)
    expect(caption.style.maxWidth).toBe('')
  })
})
