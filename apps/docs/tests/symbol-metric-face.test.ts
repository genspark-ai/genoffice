import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { Editor } from '@tiptap/core'
import { describe, expect, it } from 'vitest'
import { parseDocx } from '@genoffice/docx-engine'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { blocksToPmDoc } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import {
  latinParaFactor,
  layoutParaOfRuns,
  paraRunFontFamily,
} from '../src/renderer/editor/para-layout-spec'
import { runFaceDecls } from '../src/renderer/text-layout/run-faces'
import type { Run } from '@genoffice/docx-engine'

const fontsCss = readFileSync(join(__dirname, '../src/renderer/fonts/fonts.generated.css'), 'utf8')

describe('display face of text decoded from the Symbol font (genoffice#3319)', () => {
  it('draws the run in the metric face', () => {
    const { decls } = runFaceDecls({ metricFace: 'Times New Roman' }, null)
    expect(decls.some((d) => /^font-family:.*Times New Roman/.test(d))).toBe(true)
  })

  // Word probe: a 14pt Symbol brace beside 10.5pt SimSun or 10pt Times text is a
  // 17.16pt line, alone 17.04; 10pt alone 12.24 (1.0054 up + 0.2163 down)
  it('sizes its line by the Symbol font, not by the face the paragraph inherits', () => {
    const { decls } = runFaceDecls({ metricFace: 'Times New Roman' }, null)
    expect(decls).toContain('--doc-run-lh:1.2217')
    const brace: Run = { text: '{}', metricFace: 'Times New Roman', sizeHalfPoints: 28 }
    const times: Run = { text: 'x', fontAscii: 'Times New Roman', sizeHalfPoints: 20 }
    expect(latinParaFactor(layoutParaOfRuns([brace], '{}', null), 'var(--x)')).toBe('1.2217')
    expect(latinParaFactor(layoutParaOfRuns([times, brace], 'x{}', null), 'var(--x)')).toBe(
      '1.2217',
    )
    // an operator is no Latin ink, and still the tallest face on a CJK line
    const cjk: Run = { text: '\u8bbe' }
    const op: Run = { text: '\u2265', metricFace: 'Times New Roman', sizeHalfPoints: 28 }
    expect(
      latinParaFactor(layoutParaOfRuns([cjk, op], '\u8bbe\u2265', null), 'var(--x)', true),
    ).toBe('1.2217')
  })

  it('stands the strut of a paragraph of Symbol text alone in the metric face', () => {
    const brace: Run = { text: '{}', metricFace: 'Times New Roman' }
    expect(paraRunFontFamily(layoutParaOfRuns([brace], '{}', null))).toMatch(/^'Times New Roman'/)
  })

  it('puts the Symbol font of the system ahead of it', () => {
    const { decls, family } = runFaceDecls({ metricFace: 'Times New Roman' }, null)
    expect(family).toMatch(/^'GenOffice Symbol','Times New Roman'/)
    expect(decls).toContain(`--doc-run-ff:${family}`)
  })

  // Symbol's own line metrics (0.70 up, 0.30 down) would lower the line the
  // run sits on; ASCII stays with the text face, cut to the same widths
  it('declares that font on the line metrics of Times New Roman, for the codes past ASCII', () => {
    const face = /@font-face\s*\{[^}]*font-family:\s*'GenOffice Symbol'[^}]*\}/.exec(fontsCss)?.[0]
    expect(face).toContain("src: local('Symbol')")
    expect(face).toContain('ascent-override: 89.11%')
    expect(face).toContain('descent-override: 21.63%')
    expect(face).toContain('line-gap-override: 4.25%')
    const range = /unicode-range:([^;]*);/.exec(face ?? '')?.[1] ?? ''
    expect(range).toContain('U+2000-23FF')
    expect(range).toContain('U+391-3D6')
    expect(range).not.toMatch(/U\+(2|3|4|5|6|7)[0-9A-F]\b/)
  })

  it('keeps its face beside a longer run of a declared face', () => {
    const mark = (attrs: Record<string, unknown>) => [{ type: 'docTextStyle', attrs }]
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: {
        type: 'doc',
        content: [
          {
            type: 'docParagraph',
            content: [
              { type: 'text', text: 'hello', marks: mark({ fontAscii: 'Times New Roman' }) },
              {
                type: 'text',
                text: '\u2265\u221e',
                marks: mark({ metricFace: 'Times New Roman' }),
              },
            ],
          },
        ],
      } as never,
    })
    const html = editor.view.dom.innerHTML
    editor.destroy()
    expect(html).toContain('GenOffice Symbol')
    expect(html).not.toContain('--doc-latin-chain')
  })

  it('stands the strut in its chain when it outweighs the inheriting text', () => {
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: {
        type: 'doc',
        content: [
          {
            type: 'docParagraph',
            content: [
              { type: 'text', text: 'a' },
              {
                type: 'text',
                text: '{()}',
                marks: [{ type: 'docTextStyle', attrs: { metricFace: 'Times New Roman' } }],
              },
            ],
          },
        ],
      } as never,
    })
    const p = editor.view.dom.querySelector('p') as HTMLElement
    const style = p.getAttribute('style') ?? ''
    editor.destroy()
    expect(style).toMatch(/font-family:\s*['"]?GenOffice Symbol['"]?,\s*['"]?Times New Roman/)
  })

  it('lets a declared face win', () => {
    const { decls } = runFaceDecls({ fontAscii: 'Arial', metricFace: 'Times New Roman' }, null)
    expect(decls.find((d) => d.startsWith('font-family:'))).not.toContain('Times New Roman')
  })

  it('reaches the editor mark', async () => {
    const bodyXml =
      '<w:p><w:r><w:rPr><w:rFonts w:ascii="Symbol" w:hAnsi="Symbol"/></w:rPr><w:t>&#xF028;</w:t></w:r></w:p>'
    const parsed = await parseDocx(await buildDocx({ bodyXml }))
    expect(JSON.stringify(blocksToPmDoc(parsed.blocks))).toContain('"metricFace":"Times New Roman"')
  })
})
