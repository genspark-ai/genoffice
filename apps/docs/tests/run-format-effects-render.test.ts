/** Rendering of legacy text effects, glow, w:w compression, distribute and the Hyperlink style. */
import { Editor } from '@tiptap/core'
import { DOMSerializer } from '@tiptap/pm/model'
import { parseDocx } from '@genoffice/docx-engine'
import type { ParsedDocFull, StyleDisplay, StyleInfo } from '@genoffice/docx-engine'
import { describe, expect, it } from 'vitest'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { docStyleCss } from '../src/renderer/doc-style-css'
import { blocksToPmDoc } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { renderFieldSpec } from '../src/renderer/editor/protected-render'
import { inlineRunsOf, inlineSegments } from '../src/renderer/text-layout/inline-segments'
import {
  charScaleXDecls,
  charScaleXFits,
  glowDecl,
  textAlignDecl,
  textEffectDecls,
} from '../src/renderer/editor/text-effects'

;(globalThis as { CSS?: unknown }).CSS ??= { escape: (s: string) => s }

function parsedWith(
  styleId: string,
  type: StyleInfo['type'],
  display: StyleDisplay,
): ParsedDocFull {
  const styles = new Map<string, StyleInfo>()
  styles.set(styleId, { styleId, name: styleId, type, display } as StyleInfo)
  return { styles, docDefaults: {}, blocks: [] } as unknown as ParsedDocFull
}

async function renderSpans(bodyXml: string): Promise<HTMLElement[]> {
  const parsed = await parseDocx(await buildDocx({ bodyXml }))
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
  const spans = [...editor.view.dom.querySelectorAll('p span')] as HTMLElement[]
  editor.destroy()
  return spans
}

describe('text effect declarations', () => {
  it('hollows outline glyphs and paints engraved glyphs in the paper colour', () => {
    expect(textEffectDecls('outline')).toEqual([
      '-webkit-text-stroke:0.5px currentColor',
      '-webkit-text-fill-color:transparent',
    ])
    expect(textEffectDecls('imprint')[0]).toBe('color:var(--docs-paper)')
    expect(textEffectDecls('imprint')[1]).toContain('text-shadow:-1px -1px')
    expect(textEffectDecls('emboss')[1]).toContain('text-shadow:1px 1px')
  })

  it('maps glow to a blurred shadow with alpha', () => {
    expect(glowDecl({ color: 'FF0000', radiusPt: 8, alpha: 0.6 })).toBe(
      'text-shadow:0 0 4pt rgba(255,0,0,0.6),0 0 8pt rgba(255,0,0,0.6)',
    )
  })

  it('compresses a whitespace-free run and gives the saved width back', () => {
    expect(charScaleXDecls('{"s":0.33,"gapEm":-0.348}')).toEqual([
      'display:inline-block',
      'transform:scaleX(0.33)',
      'transform-origin:0 50%',
      'margin-right:-0.348em',
      'text-indent:0',
    ])
    expect(charScaleXDecls('nope')).toEqual([])
  })

  it('spreads every line of a distributed paragraph', () => {
    expect(textAlignDecl('distribute')).toBe(
      'text-align:justify;text-align-last:justify;text-justify:distribute',
    )
    expect(textAlignDecl('right')).toBe('text-align:right')
  })
})

describe('editor run rendering', () => {
  it('engraved white text stays visible through its shadow', async () => {
    const spans = await renderSpans(
      '<w:p><w:r><w:rPr><w:imprint/><w:color w:val="FFFFFF"/></w:rPr><w:t>engraved</w:t></w:r></w:p>',
    )
    const span = spans.find((s) => s.textContent === 'engraved')!
    expect(span.style.color).toBe('var(--docs-paper)')
    expect(span.style.textShadow).toBe('-1px -1px 0 var(--docs-paper-ink-mid)')
    expect(span.getAttribute('style')).not.toContain('--dk-c')
  })

  it('scales a single glyph with w:w instead of letter-spacing it', async () => {
    const spans = await renderSpans(
      '<w:p><w:r><w:rPr><w:w w:val="33"/></w:rPr><w:t>x</w:t></w:r>' +
        '<w:r><w:t xml:space="preserve"> </w:t></w:r>' +
        '<w:r><w:rPr><w:w w:val="50"/></w:rPr><w:t xml:space="preserve">two words</w:t></w:r></w:p>',
    )
    const single = spans.find((s) => s.textContent === 'x')!
    expect(single.style.transform).toBe('scaleX(0.33)')
    expect(single.style.marginRight).toBe('-0.348em')
    expect(single.style.letterSpacing).toBe('')
    const spaced = spans.find((s) => s.textContent === 'two words')!
    expect(spaced.style.letterSpacing).not.toBe('')
    expect(spaced.style.transform).toBe('')
  })

  it('falls back to letter-spacing when w:w runs split a Latin word across runs', async () => {
    const spans = await renderSpans(
      '<w:p><w:r><w:rPr><w:w w:val="105"/></w:rPr><w:t>de</w:t></w:r>' +
        '<w:r><w:rPr><w:w w:val="111"/></w:rPr><w:t>rmatosis</w:t></w:r></w:p>',
    )
    expect(spans).toHaveLength(2)
    for (const span of spans) {
      expect(span.style.display).toBe('')
      expect(span.style.transform).toBe('')
      expect(span.style.letterSpacing).not.toBe('')
    }
  })

  it('letter-spaces a scaled East Asian run long enough to wrap', async () => {
    const short = '\u65e5\u672c\u8a9e'
    const long = '\u65e5\u672c\u8a9e\u306e\u6587'.repeat(4)
    const spans = await renderSpans(
      `<w:p><w:r><w:rPr><w:w w:val="85"/></w:rPr><w:t>${short}</w:t></w:r>` +
        `<w:r><w:rPr><w:b/><w:w w:val="85"/></w:rPr><w:t>${long}</w:t></w:r></w:p>`,
    )
    const box = spans.find((s) => s.textContent === short)!
    expect(box.style.transform).toBe('scaleX(0.85)')
    const flow = spans.find((s) => s.textContent === long)!
    expect(flow.style.transform).toBe('')
    expect(flow.style.display).toBe('')
    expect(flow.style.letterSpacing).toMatch(/^-0\.\d+em$/)
    expect(charScaleXFits('unbreakablelatinword')).toBe(true)
    expect(charScaleXFits('two words')).toBe(false)
  })

  it('compresses long Han headings at glyph boundaries without double-scaling short runs', async () => {
    const text = '\u516c\u53f8\u529e\u516c\u5ba4\u6587\u4ef6\u901a\u77e5\u4e66'
    const para = (t: string) =>
      `<w:p><w:r><w:rPr><w:w w:val="50"/><w:sz w:val="88"/></w:rPr><w:t>${t}</w:t></w:r></w:p>`
    const spans = await renderSpans(para(text) + para(text.slice(0, 3)))
    const glyphs = spans.filter((s) => s.classList.contains('doc-scaled-han'))
    expect(glyphs.map((g) => g.textContent).join('')).toBe(text)
    expect(
      glyphs.every((g) => g.style.transform === 'scaleX(0.5)' && g.style.width === '0.5em'),
    ).toBe(true)
    expect(spans.find((s) => s.textContent === text.slice(0, 3))?.style.transform).toBe(
      'scaleX(0.5)',
    )
  })

  it('preserves supplementary Han characters and authored spacing in static text', () => {
    const text = '\u{20000}\u6587'
    const { runs } = inlineRunsOf([
      { text, charScalePct: 50, charSpacingTwips: 10 },
      { text, charScalePct: 50, fitTextTwips: 800 },
      { text, charScalePct: 100 },
    ])
    const { segments } = inlineSegments({
      runs,
      autospace: null,
      inheritedAscii: null,
      inheritedEa: null,
      wordWrap: true,
      balancedSpaces: false,
      justified: false,
      simsunGapLineHeight: null,
    })
    const glyphs = segments.filter((s) => s.cls === 'doc-scaled-han')
    expect(glyphs.map((s) => [s.from, s.to])).toEqual([
      [0, 2],
      [2, 3],
    ])
    expect(glyphs[0].style).toContain('margin-right:0.5pt')
  })

  it('lowers a run by its w:position', async () => {
    const spans = await renderSpans(
      '<w:p><w:r><w:rPr><w:position w:val="-8"/></w:rPr><w:t>low</w:t></w:r></w:p>',
    )
    const low = spans.find((s) => s.textContent === 'low')!
    // the box moves with the glyphs: a lowered run deepens its line (Word probe 2026-12-24)
    expect(low.style.getPropertyValue('--doc-pos')).toBe('-4pt')
    expect(low.getAttribute('style')).toContain('calc(-4pt - var(--doc-pos-base,0pt))')
    expect(low.style.position).toBe('')
  })
})

describe('Hyperlink style rendering', () => {
  it('lets a defined Hyperlink style beat the default link look', () => {
    const css = docStyleCss(
      parsedWith('Hyperlink', 'character', { color: '008000', underline: false }),
    )
    expect(css).toContain('[data-style="Hyperlink"] { color:#008000 }')
    expect(css).toContain(
      '.doc-link:has([data-style="Hyperlink"]) { color:inherit;text-decoration:none }',
    )
    expect(docStyleCss(parsedWith('Body', 'paragraph', { align: 'distribute' }))).toContain(
      'text-align-last:justify',
    )
    expect(docStyleCss(parsedWith('Body', 'paragraph', {}))).not.toContain('.doc-link:has')
  })

  it('carries the entry run style onto the TOC title', () => {
    const dom = DOMSerializer.renderSpec(
      document,
      renderFieldSpec({
        kind: 'tocLine',
        left: 'H1',
        right: '1',
        runStyleId: 'Hyperlink',
      }) as never,
    ).dom as HTMLElement
    expect(dom.querySelector('.doc-toc-title')?.getAttribute('data-style')).toBe('Hyperlink')
  })

  it('sizes a TOC line by the union of the title and page faces (Word probe 2026-11-07)', () => {
    const render = (pageFontFamily?: string) =>
      DOMSerializer.renderSpec(
        document,
        renderFieldSpec({
          kind: 'tocLine',
          left: 'Article 1',
          right: '5',
          fontFamily: 'Century Gothic',
          ...(pageFontFamily ? { pageFontFamily } : {}),
        }) as never,
      ).dom as HTMLElement
    expect(render('Calibri').style.getPropertyValue('--doc-line-factor')).toBe('1.2745')
    expect(render().style.getPropertyValue('--doc-line-factor')).toBe('1.2261')
  })

  it('counts a TOC number face like any inked face: inside the title box it adds nothing', () => {
    const render = (fontFamily: string, numFontFamily: string) =>
      DOMSerializer.renderSpec(
        document,
        renderFieldSpec({
          kind: 'tocLine',
          num: '1.2.3',
          left: 'Article 1',
          right: '5',
          fontFamily,
          numFontFamily,
        }) as never,
      ).dom as HTMLElement
    const inside = render('Aptos', 'Arial')
    expect(inside.style.getPropertyValue('--doc-line-factor')).toBe('1.2207')
    expect(inside.querySelector<HTMLElement>('.doc-toc-num')?.style.lineHeight).toBe('0')
    expect(render('Calibri', 'Century Gothic').style.getPropertyValue('--doc-line-factor')).toBe(
      '1.2745',
    )
  })
})
