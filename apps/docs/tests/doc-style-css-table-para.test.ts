import { describe, expect, it } from 'vitest'
import type { ParsedDocFull, StyleInfo } from '@genoffice/docx-engine'
import { docStyleCss } from '../src/renderer/doc-style-css'

;(globalThis as { CSS?: unknown }).CSS ??= { escape: (s: string) => s }

const REFLECTION = { startAlpha: 0.5, endPos: 0.55, blurPt: 0.5, distPt: 0 }

function parsedWith(...infos: (Partial<StyleInfo> & { styleId: string })[]): ParsedDocFull {
  const styles = new Map<string, StyleInfo>()
  for (const info of infos)
    styles.set(info.styleId, { name: info.styleId, type: 'paragraph', ...info } as StyleInfo)
  return { styles, docDefaults: {}, blocks: [] } as unknown as ParsedDocFull
}

describe('docStyleCss and the text reflection of a style', () => {
  it('declares nothing for it: the mirror image is laid on whole paragraphs after layout', () => {
    const css = docStyleCss(
      parsedWith(
        { styleId: 'Title', display: { textReflection: REFLECTION } },
        { styleId: 'Glow', type: 'character', display: { textReflection: REFLECTION } },
      ),
    )
    expect(css).not.toContain('box-reflect')
    expect(css).not.toContain('inline-block')
  })
})

describe('docStyleCss table-style paragraph values', () => {
  const table = {
    styleId: 'Grid',
    type: 'table',
    tableDisplay: { paraSpacing: { beforeTwips: 0, afterTwips: 0 } },
  } as unknown as StyleInfo
  const normal = { styleId: 'Normal', isDefault: true, display: {} }
  const rule = (css: string, decl: string) =>
    css
      .split('\n')
      .find((line) => line.includes('[data-tbl-style="Grid"] td p') && line.includes(decl))

  it('stay off a cell paragraph whose own style declares the value', () => {
    const css = docStyleCss(
      parsedWith(normal, table, { styleId: 'Cell', display: { spaceAfterTwips: 60 } }),
    )
    expect(rule(css, 'margin-bottom:0')).toContain('td p:where(:not([data-style="Cell"])),')
    expect(rule(css, 'margin-bottom:0')).toContain('th .doc-li:where(:not([data-style="Cell"])) {')
    expect(rule(css, 'margin-bottom:0')).not.toContain('margin-top:')
    expect(rule(css, 'margin-top:')).not.toContain(':not(')
  })

  it('are one unscoped rule when no other style declares any of them', () => {
    const css = docStyleCss(parsedWith(normal, table, { styleId: 'Cell', display: { bold: true } }))
    expect(rule(css, 'margin-bottom:0')).toBe(rule(css, 'margin-top:'))
    expect(rule(css, 'margin-bottom:0')).not.toContain(':not(')
  })

  it('keep the run line height of the table style off a paragraph whose style sets its own line', () => {
    const atLeast = {
      styleId: 'Grid',
      type: 'table',
      tableDisplay: { paraSpacing: { lineRule: 'atLeast', lineRawTwips: 300, lineSpacing: 1.25 } },
    } as unknown as StyleInfo
    const css = docStyleCss(
      parsedWith(normal, atLeast, {
        styleId: 'Double',
        display: { lineRule: 'auto', lineRawTwips: 480, lineSpacing: 2 },
      }),
    )
    const stretch = css
      .split('\n')
      .find((line) => line.includes('td p') && line.includes('.doc-run-lf'))
    expect(stretch).toContain('td p:where(:not([data-style="Double"])) .doc-run-lf')
  })
})
