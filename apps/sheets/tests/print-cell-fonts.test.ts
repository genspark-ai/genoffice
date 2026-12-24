import { describe, expect, it } from 'vitest'

import { cellFontFaceCss } from '../src/renderer/cell-font-fallback'

function documentWith(
  sheets: readonly { href: string | null; rules: readonly string[] | null }[],
): Document {
  return {
    baseURI: 'file:///app/renderer/index.html',
    styleSheets: sheets.map((sheet) => ({
      href: sheet.href,
      get cssRules() {
        if (sheet.rules === null) throw new Error('cross-origin')
        return sheet.rules.map((cssText) => ({
          cssText,
          type: cssText.startsWith('@font-face') ? 5 : 1,
        }))
      },
    })),
  } as unknown as Document
}

describe('the cell font faces handed to the print page', () => {
  it('keeps the @font-face rules and drops the rest', () => {
    const css = cellFontFaceCss(
      documentWith([
        {
          href: null,
          rules: ['.grid { color: red; }', "@font-face { font-family: Calibri; src: local('X'); }"],
        },
      ]),
    )
    expect(css).toBe("@font-face { font-family: Calibri; src: local('X'); }")
  })

  it('resolves a font url against the stylesheet it came from', () => {
    const css = cellFontFaceCss(
      documentWith([
        {
          href: 'file:///app/renderer/assets/index.css',
          rules: ['@font-face { font-family: Calibri; src: url("./Carlito.ttf"); }'],
        },
        { href: null, rules: ["@font-face { font-family: Aptos; src: url('fonts/A.ttf'); }"] },
      ]),
    )
    expect(css).toContain('url("file:///app/renderer/assets/Carlito.ttf")')
    expect(css).toContain('url("file:///app/renderer/fonts/A.ttf")')
  })

  it('skips a stylesheet it may not read', () => {
    expect(
      cellFontFaceCss(documentWith([{ href: 'https://example.com/a.css', rules: null }])),
    ).toBe('')
  })
})
