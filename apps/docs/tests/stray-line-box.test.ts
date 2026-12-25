import { readFileSync } from 'node:fs'
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { describe, expect, it } from 'vitest'
import type { Run } from '@genoffice/docx-engine'
import { DocProtected } from '../src/renderer/editor/extensions'
import { layoutParaOfRuns } from '../src/renderer/editor/para-layout-spec'
import { strayLineBox, textParaLineBox } from '../src/renderer/text-layout/para-line-box'

const SONGTI = '\u5b8b\u4f53'
const inherited = (text: string): Run => ({ text, sizeHalfPoints: 21 }) as Run
const declared = (text: string): Run =>
  ({ text, font: SONGTI, fontAscii: SONGTI, sizeHalfPoints: 21 }) as Run
// "(1) <CJK> <quote> A <quote>": inheriting runs around quotes that declare a CJK face
const MIXED = [
  inherited('(1)\t\u95ed\u5408\u5f00\u5173\u540e'),
  declared('\u201c'),
  inherited('A '),
  declared('\u201d'),
]

describe('strayLineBox', () => {
  it('gives the anchor paragraph text the strut class and face of the same runs in a paragraph', () => {
    const box = strayLineBox(MIXED, 'auto')
    const text = MIXED.map((r) => r.text).join('')
    const para = textParaLineBox(layoutParaOfRuns(MIXED, text, 'auto'), { strut: false })
    expect(box).toEqual(para)
    expect(box?.classes).toContain('doc-grid-strut')
  })

  it('leaves the line at the mark size: no strut font-size', () => {
    const box = strayLineBox(MIXED, 'auto')
    expect(
      box?.styles.some((d) => d.startsWith('font-size:') || d.startsWith('--doc-strut:')),
    ).toBe(false)
  })

  it('takes the CJK strut for inheriting CJK text', () => {
    expect(strayLineBox([inherited('\u6b63\u786e\u5b9e\u9a8c g')], 'auto')?.classes).toContain(
      'doc-ea-strut',
    )
  })

  it('keeps the mark box for a line without ink', () => {
    expect(strayLineBox([inherited('  ')], 'auto')).toBeNull()
    expect(strayLineBox([], null)).toBeNull()
  })
})

describe('stray line of a floating text box block', () => {
  const stray = (anchorLine: Record<string, unknown>) => {
    const out = DocProtected.config.renderHTML!.call(
      DocProtected as never,
      {
        node: {
          attrs: {
            blockType: 'passthrough',
            docxIndex: 3,
            label: 'Text box',
            textboxes: [{ paras: [], floating: true, widthPx: 83, heightPx: 62 }],
            anchorLine,
            strayRuns: MIXED,
          },
        },
        HTMLAttributes: {},
      } as never,
    ) as unknown as unknown[]
    return out
      .slice(2)
      .find(
        (c) =>
          Array.isArray(c) && (c[1] as Record<string, string>).class?.includes('doc-textbox-stray'),
      ) as [string, Record<string, string>]
  }

  it('lays the text out on the paragraph strut, with the paragraph line rule', () => {
    const [, attrs] = stray({ styleId: null, lineSpacing: 1.2, lineRule: 'auto' })
    expect(attrs.class).toContain('doc-grid-strut')
    expect(attrs.style).toContain('--doc-line-mult:1.2')
    expect(attrs.style.match(/--doc-line-factor:/g)).toHaveLength(1)
  })

  it('an exact line stays the rule height: its static runs take no box', () => {
    const [, attrs] = stray({ styleId: null, lineRawTwips: 312, lineRule: 'exact' })
    expect(attrs.class).toContain('doc-lh-exact')
    const css = readFileSync(
      join(dirname(fileURLToPath(import.meta.url)), '../src/renderer/styles.css'),
      'utf8',
    )
    expect(css).toMatch(
      /\.doc-textbox-stray\.doc-lh-exact\s+span:not\([^)]*\.doc-inline-math[^)]*\) \{\s+line-height: 0;/,
    )
  })
})
