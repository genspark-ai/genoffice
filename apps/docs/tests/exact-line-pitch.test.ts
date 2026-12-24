/**
 * An exact line rule is a fixed line pitch: a larger run or an inline picture
 * on the line must not grow it (genoffice#2798). Chromium unions every run box
 * with the paragraph strut, and a capped run box still sits on the run's own
 * baseline-relative centre, so a 20pt run in an exact 14pt line grew the line
 * to 17pt and a 30pt inline picture to 34pt (direct rule, style rule and table
 * cells alike).
 */
import { readFileSync } from 'node:fs'
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'
import type { DocDefaults, ParsedDocFull, StyleInfo } from '@genoffice/docx-engine'
import { Editor } from '@tiptap/core'
import { describe, expect, it } from 'vitest'
import { docStyleCss } from '../src/renderer/doc-style-css'
import { editorExtensions } from '../src/renderer/editor/extensions'

;(globalThis as { CSS?: unknown }).CSS ??= { escape: (s: string) => s }

const css = readFileSync(
  join(dirname(fileURLToPath(import.meta.url)), '../src/renderer/styles.css'),
  'utf8',
)

function paragraph(
  attrs: Record<string, unknown>,
  picture: Record<string, unknown> = { widthPx: 40, heightPx: 40 },
) {
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: {
      type: 'doc',
      content: [
        {
          type: 'docParagraph',
          attrs: { docxIndex: null, ...attrs },
          content: [
            { type: 'text', text: 'x ' },
            {
              type: 'docInlineImage',
              attrs: { src: 'data:image/png;base64,AA==', ...picture },
            },
          ],
        },
      ],
    },
  })
  const p = editor.view.dom.querySelector('p')!
  const result = {
    classes: [...p.classList],
    picHeight: p
      .querySelector<HTMLElement>('.doc-inline-pic')
      ?.style.getPropertyValue('--doc-pic-h'),
  }
  editor.destroy()
  return result
}

function docCss(
  where: 'normal' | 'docDefaults',
  rule: 'atLeast' | 'exact',
  extra: StyleInfo[] = [],
): string {
  const line = { lineRule: rule, lineRawTwips: 280 }
  const styles = new Map<string, StyleInfo>()
  styles.set('Normal', {
    styleId: 'Normal',
    name: 'Normal',
    type: 'paragraph',
    isDefault: true,
    display: where === 'normal' ? line : {},
  } as StyleInfo)
  for (const info of extra) styles.set(info.styleId, info)
  const docDefaults = (where === 'docDefaults' ? line : {}) as DocDefaults
  return docStyleCss({ styles, docDefaults, blocks: [] } as unknown as ParsedDocFull)
}

const RUN = "span[data-doc-style]:not([data-ea-vert], [style*='inline-block'])"
const PIC = ".doc-inline-pic[style*='--doc-pic-h']"

const DOC_PARA =
  '.doc-page :is(p, h1, h2, h3, h4, h5, h6, .doc-li, .doc-textbox-para):not(.doc-lh-fixed):not([style*="--doc-line-mult"])'

function styleCss(rule: 'atLeast' | 'exact'): string {
  const styles = new Map<string, StyleInfo>()
  styles.set('Tight', {
    styleId: 'Tight',
    name: 'Tight',
    type: 'paragraph',
    display: { lineRule: rule, lineRawTwips: 280 },
  } as StyleInfo)
  const doc = { styles, docDefaults: {} as DocDefaults, blocks: [] } as unknown as ParsedDocFull
  return docStyleCss(doc)
}

describe('an exact line keeps its pitch with larger runs and inline pictures', () => {
  it('marks a direct exact paragraph, not an atLeast or auto one', () => {
    expect(paragraph({ lineRule: 'exact', lineRawTwips: 280 }).classes).toContain('doc-lh-exact')
    const atLeast = paragraph({ lineRule: 'atLeast', lineRawTwips: 280 }).classes
    expect(atLeast).toContain('doc-lh-fixed')
    expect(atLeast).not.toContain('doc-lh-exact')
    expect(paragraph({ lineRule: 'auto', lineRawTwips: 360 }).classes).not.toContain('doc-lh-exact')
  })

  it('gives runs on an exact line no line box of their own', () => {
    expect(css).toMatch(
      /\.doc-lh-exact span\[data-doc-style\]:not\(\[data-ea-vert\], \[style\*='inline-block'\]\),\s*\.doc-textbox-stray\.doc-lh-exact\s+span:not\([^)]*\) \{\s*line-height: 0;\s*\}/,
    )
    // no rule zeroes every span of an exact paragraph: the rows of combined and
    // enclosed characters are plain spans inside a box of their own
    expect(css).not.toMatch(/\.doc-lh-exact span \{/)
  })

  it('takes an inline picture on an exact line out of the line box and cuts it at the line top', () => {
    expect(paragraph({ lineRule: 'exact', lineRawTwips: 280 }).picHeight).toBe('40px')
    // no declared height (height:auto): nothing until the picture is laid out
    expect(paragraph({ lineRule: 'exact', lineRawTwips: 280 }, { widthPx: 40 }).picHeight).toBe('')
    // a turned, raised or lowered picture keeps its line box (and is not cut)
    const exact = { lineRule: 'exact', lineRawTwips: 280 }
    for (const extra of [
      { rotDeg: 90 },
      { rotDeg: 30 },
      { baselineShiftPt: -6 },
      { baselineShiftPt: 6 },
    ])
      expect(paragraph(exact, { widthPx: 40, heightPx: 40, ...extra }).picHeight).toBe('')
    expect(css).toMatch(
      /\.doc-lh-exact \.doc-inline-pic\[style\*='--doc-pic-h'\] \{\s*margin-top: calc\(-1 \* var\(--doc-pic-h\)\);\s*\}/,
    )
    expect(css).toMatch(
      /\.doc-lh-exact \.doc-inline-pic\[style\*='--doc-pic-h'\] > img \{\s*clip-path: inset\(max\(0px, calc\(100% - 0\.8 \* var\(--doc-lh-cap, 9999px\)\)\) 0 0 0\);\s*\}/,
    )
  })

  it('applies the same to a style-level exact rule unless the paragraph sets its own auto rule', () => {
    const exact = styleCss('exact')
    const para = '.doc-page [data-style="Tight"]:not(.doc-lh-fixed):not([style*="--doc-line-mult"])'
    expect(exact).toContain(`${para} ${RUN} { line-height:0 }`)
    expect(exact).toContain(
      `${para}:not(.doc-p-pic) ${PIC} { margin-top:calc(-1 * var(--doc-pic-h)) }`,
    )
    expect(exact).toContain(`${para}:not(.doc-p-pic) ${PIC} > img { clip-path:`)
  })

  it('leaves a style-level atLeast rule growing with its runs and pictures', () => {
    const atLeast = styleCss('atLeast')
    expect(atLeast).not.toMatch(/\[data-style="Tight"\][^{]* span \{ line-height:0 \}/)
    expect(atLeast).not.toContain('--doc-pic-h')
  })

  it('applies the same to an exact rule inherited from Normal or docDefaults', () => {
    for (const where of ['normal', 'docDefaults'] as const) {
      const css = docCss(where, 'exact')
      expect(css).toContain(`${DOC_PARA} ${RUN} { line-height:0 }`)
      expect(css).toContain(
        `${DOC_PARA}:not(.doc-p-pic) ${PIC} { margin-top:calc(-1 * var(--doc-pic-h)) }`,
      )
      expect(css).toContain(`${DOC_PARA}:not(.doc-p-pic) ${PIC} > img { clip-path:`)
      expect(docCss(where, 'atLeast')).not.toContain(`${DOC_PARA} ${RUN} { line-height:0 }`)
    }
  })

  it('leaves out paragraphs whose style sets a line rule other than exact', () => {
    const loose = {
      styleId: 'Loose',
      name: 'Loose',
      type: 'paragraph',
      display: { lineRule: 'auto', lineRawTwips: 240 },
    } as StyleInfo
    const tight = {
      styleId: 'Tight',
      name: 'Tight',
      type: 'paragraph',
      display: { lineRule: 'exact', lineRawTwips: 200 },
    } as StyleInfo
    const css = docCss('normal', 'exact', [loose, tight])
    expect(css).toContain(`${DOC_PARA}:not([data-style="Loose"]) ${RUN} { line-height:0 }`)
  })
})
