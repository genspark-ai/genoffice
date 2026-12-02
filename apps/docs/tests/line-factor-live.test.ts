/**
 * The per-block --doc-line-factor must follow the live text, not the
 * text the block had when its DOM was first rendered (blockAttrs bakes it into
 * toDOM output, which ProseMirror reuses while typing).
 */
import { Editor } from '@tiptap/core'
import { afterEach, describe, expect, it } from 'vitest'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { lineHeightFactor, setDocFontTable } from '../src/renderer/text-layout/font-rules'
import { cssMinorityRunBox, shadowLineGrowthPt } from '../src/renderer/line-metrics'

const factorOf = (editor: Editor, index = 0): string => {
  const p = editor.view.dom.querySelectorAll('p')[index] as HTMLElement
  return p.style.getPropertyValue('--doc-line-factor')
}

// jsdom's CSSOM drops the min() font-size, so assert the --doc-strut custom
// property it references (font-size:min(var(--doc-strut), 1em) rides along)
const fontSizeOf = (editor: Editor, index = 0): string => {
  const p = editor.view.dom.querySelectorAll('p')[index] as HTMLElement
  return p.style.getPropertyValue('--doc-strut')
}

const sizedParagraph = (text: string, sizeHalfPoints: number) =>
  ({
    type: 'doc',
    content: [
      {
        type: 'docParagraph',
        content: [
          { type: 'text', text, marks: [{ type: 'docTextStyle', attrs: { sizeHalfPoints } }] },
        ],
      },
    ],
  }) as never

describe('live line-height factor decorations', () => {
  it('typing CJK into a paragraph created empty switches its factor to the CJK var', () => {
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: { type: 'doc', content: [{ type: 'docParagraph' }] } as never,
    })
    // Created empty: the mark's inherited ascii face sizes the line (Latin var)
    expect(factorOf(editor)).toBe('var(--doc-line-factor-latin,1.2)')

    editor.commands.insertContentAt(1, '中文正文')
    expect(factorOf(editor)).toBe('var(--doc-line-factor-cjk,1.7)')

    editor.destroy()
  })

  it('replacing CJK text with Western text switches back to the Latin factor', () => {
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: {
        type: 'doc',
        content: [{ type: 'docParagraph', content: [{ type: 'text', text: '中文' }] }],
      } as never,
    })
    expect(factorOf(editor)).toBe('var(--doc-line-factor-cjk,1.7)')

    editor.commands.setTextSelection({ from: 1, to: 3 })
    editor.commands.insertContent('latin')
    expect(factorOf(editor)).toBe('var(--doc-line-factor-latin,1.2)')

    editor.destroy()
  })
})

describe('fontTable-driven per-block factor', () => {
  afterEach(() => setDocFontTable(null))

  const krParagraph = {
    type: 'doc',
    content: [
      {
        type: 'docParagraph',
        content: [
          {
            type: 'text',
            text: '한국어 본문',
            marks: [{ type: 'docTextStyle', attrs: { font: '원신한 Light' } }],
          },
        ],
      },
    ],
  } as never

  it('a missing hangul-named run face with a sans PANOSE still bakes the Batang factor (probe 2026-10-22)', () => {
    // registry must be set before content, mirroring file-actions' open order
    setDocFontTable([{ name: '원신한 Light', panose: '020B0303000000000000' }])
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: krParagraph,
    })
    expect(factorOf(editor)).toBe('1.3')
    editor.destroy()
  })

  it('without a fontTable the same face stays Batang-ward', () => {
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: krParagraph,
    })
    expect(factorOf(editor)).toBe('1.3')
    editor.destroy()
  })
})

describe('live strut font-size decorations', () => {
  it('changing the run font size updates the paragraph strut font-size', () => {
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: sizedParagraph('sized', 24),
    })
    expect(fontSizeOf(editor)).toBe('12pt')

    editor.commands.setTextSelection({ from: 1, to: 6 })
    editor.commands.setMark('docTextStyle', { sizeHalfPoints: 28 })
    expect(fontSizeOf(editor)).toBe('14pt')

    editor.destroy()
  })

  it('removes the strut font-size when part of the text loses its explicit size', () => {
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: sizedParagraph('sized', 24),
    })
    expect(fontSizeOf(editor)).toBe('12pt')

    editor.commands.setTextSelection({ from: 1, to: 3 })
    editor.commands.unsetMark('docTextStyle')
    expect(fontSizeOf(editor)).toBe('')

    editor.destroy()
  })

  it('deleting the only sized run removes the paragraph strut font-size', () => {
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: sizedParagraph('sized', 24),
    })
    expect(fontSizeOf(editor)).toBe('12pt')

    editor.commands.deleteRange({ from: 1, to: 6 })
    expect(fontSizeOf(editor)).toBe('')

    editor.destroy()
  })
})

describe('declared run fonts drive the Latin factor and the paragraph face', () => {
  const fontParagraph = (runs: Array<{ text: string; font?: string }>) =>
    ({
      type: 'doc',
      content: [
        {
          type: 'docParagraph',
          content: runs.map((r) => ({
            type: 'text',
            text: r.text,
            // a run declaring the face in every slot (ascii, hAnsi and eastAsia)
            ...(r.font
              ? {
                  marks: [
                    {
                      type: 'docTextStyle',
                      attrs: { font: r.font, fontAscii: r.font, eastAsiaFont: r.font },
                    },
                  ],
                }
              : {}),
          })),
        },
      ],
    }) as never

  it('all runs declaring Calibri: run-font factor and the run face on the paragraph', () => {
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: fontParagraph([{ text: 'declared', font: 'Calibri' }]),
    })
    expect(factorOf(editor)).toBe('1.2207')
    const p = editor.view.dom.querySelector('p') as HTMLElement
    expect(p.style.fontFamily).toContain('Calibri')
    editor.destroy()
  })

  it('a declared run beside an inheriting one: the strut takes the smaller factor, no paragraph face', () => {
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: fontParagraph([{ text: 'declared ', font: 'Calibri' }, { text: 'inherited' }]),
    })
    expect(factorOf(editor)).toBe('min(1.2207, var(--doc-line-factor-latin,1.2))')
    const p = editor.view.dom.querySelector('p') as HTMLElement
    expect(p.style.fontFamily).toBe('')
    editor.destroy()
  })

  it('a break-only paragraph lays its line with the Latin mark factor like an empty one', () => {
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: {
        type: 'doc',
        content: [
          { type: 'docParagraph', content: [{ type: 'hardBreak', attrs: { pageBreak: true } }] },
          { type: 'docParagraph' },
        ],
      } as never,
    })
    expect(factorOf(editor, 0)).toBe('var(--doc-line-factor-latin,1.2)')
    expect(factorOf(editor, 1)).toBe('var(--doc-line-factor-latin,1.2)')
    editor.destroy()
  })

  it('a Latin run declaring only an eastAsia face keeps the doc Latin var', () => {
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: {
        type: 'doc',
        content: [
          {
            type: 'docParagraph',
            content: [
              {
                type: 'text',
                text: 'latin only',
                // eastAsia-only rFonts: parse puts the EA name in `font` and
                // leaves fontAscii unset (prod sample 13's bullets)
                marks: [{ type: 'docTextStyle', attrs: { font: 'Arial Unicode MS' } }],
              },
            ],
          },
        ],
      } as never,
    })
    expect(factorOf(editor)).toBe('var(--doc-line-factor-latin,1.2)')
    editor.destroy()
  })

  it('CJK runs declaring a JP-variant Noto face take the JA substitution factor', () => {
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: fontParagraph([{ text: '日本語本文', font: 'Noto Sans CJK JP' }]),
    })
    expect(factorOf(editor)).toBe('1.3')
    editor.destroy()
  })

  it('unsetting the font mark live drops the factor override and the paragraph face', () => {
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: fontParagraph([{ text: 'declared', font: 'Calibri' }]),
    })
    expect(factorOf(editor)).toBe('1.2207')

    editor.commands.setTextSelection({ from: 1, to: 9 })
    editor.commands.unsetMark('docTextStyle')
    expect(factorOf(editor)).toBe('var(--doc-line-factor-latin,1.2)')
    const p = editor.view.dom.querySelector('p') as HTMLElement
    expect(p.style.fontFamily).toBe('')
    editor.destroy()
  })
})

describe('ascii-only CJK face: CJK lines keep the EA var, ascii-slot glyphs lift', () => {
  const yahei = '\u5fae\u8f6f\u96c5\u9ed1'
  const markedDoc = (text: string, attrs: Record<string, string>) =>
    ({
      type: 'doc',
      content: [
        {
          type: 'docParagraph',
          content: [{ type: 'text', text, marks: [{ type: 'docTextStyle', attrs }] }],
        },
      ],
    }) as never
  const asciiOnlyDoc = (text: string, eastAsiaFont?: string) =>
    markedDoc(text, { font: yahei, fontAscii: yahei, ...(eastAsiaFont ? { eastAsiaFont } : {}) })
  const liftSpans = (editor: Editor) =>
    Array.from(editor.view.dom.querySelectorAll('span.doc-run-lf')).map((s) => [
      s.textContent,
      (s as HTMLElement).style.getPropertyValue('--doc-line-factor'),
    ])

  it('a pure-CJK paragraph takes the document EA factor, not the ascii face', () => {
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: asciiOnlyDoc('\u56e2\u961f\u5bb9\u6613\u62b1\u6028\u3002'),
    })
    expect(factorOf(editor)).toBe('var(--doc-line-factor-cjk,1.7)')
    editor.destroy()
  })

  it('the same face declared in the eastAsia slot keeps its own factor', () => {
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: asciiOnlyDoc('\u56e2\u961f\u5bb9\u6613\u62b1\u6028\u3002', yahei),
    })
    expect(factorOf(editor)).toBe('1.7157')
    editor.destroy()
  })

  it('digits and curly quotes drawn by the ascii face lift only their own stretch', () => {
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: asciiOnlyDoc('\u56e2\u961f 12 \u201c\u6210\u5458\u201d'),
    })
    expect(factorOf(editor)).toBe('var(--doc-line-factor-latin,1.2)')
    expect(liftSpans(editor)).toEqual([
      ['\u56e2\u961f', 'var(--doc-line-factor-cjk,1.7)'],
      [' 12 \u201c', '1.7157'],
      ['\u6210\u5458', 'var(--doc-line-factor-cjk,1.7)'],
      ['\u201d', '1.7157'],
    ])
    editor.destroy()
  })

  it('the SimSun gap lift follows the same slot rule', () => {
    const simsun = '\u5b8b\u4f53'
    const gapSpans = (editor: Editor) =>
      Array.from(editor.view.dom.querySelectorAll('p span')).filter((s) =>
        (s as HTMLElement).style.lineHeight.includes('1.7157'),
      ).length
    const asciiOnly = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: markedDoc('\u56e2\u961f\u30fb\u6210\u5458', { font: simsun, fontAscii: simsun }),
    })
    expect(gapSpans(asciiOnly)).toBe(0)
    asciiOnly.destroy()
    const eaSlot = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: markedDoc('\u56e2\u961f\u30fb\u6210\u5458', {
        font: simsun,
        fontAscii: simsun,
        eastAsiaFont: simsun,
      }),
    })
    expect(gapSpans(eaSlot)).toBe(1)
    eaSlot.destroy()
  })
})

describe('SimSun-substitution ・/〜 line lift decorations', () => {
  const gapDoc = (text: string, font: string, attrs?: Record<string, unknown>) =>
    ({
      type: 'doc',
      content: [
        {
          type: 'docParagraph',
          ...(attrs ? { attrs } : {}),
          content: [{ type: 'text', text, marks: [{ type: 'docTextStyle', attrs: { font } }] }],
        },
      ],
    }) as never

  const liftSpans = (editor: Editor): HTMLElement[] =>
    Array.from(editor.view.dom.querySelectorAll('span')).filter(
      (s) => (s as HTMLElement).style.lineHeight !== '',
    ) as HTMLElement[]

  it('wraps \u30fb and \u301c in a 1.7157 line-height span under a SimSun-substituted face', () => {
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: gapDoc('項目・内容〜まで', 'Noto Sans CJK JP'),
    })
    const spans = liftSpans(editor)
    expect(spans.map((s) => s.textContent)).toEqual(['・', '〜'])
    // no own spacing: the inherited (style / docDefaults) multiple scales the lift
    expect(spans[0].style.lineHeight).toBe(
      'max(calc(var(--doc-grid-pitch,0.0001px) * var(--doc-line-mult,1)), calc(round(up, calc(1.7157 * 1em - var(--doc-grid-pitch,0.0001px) * 0.004), var(--doc-grid-pitch,0.0001px)) * var(--doc-grid-single-mult,var(--doc-line-mult,1))))',
    )
    editor.destroy()
    const single = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: gapDoc('\u9805\u76ee\u30fb\u5185\u5bb9', 'Noto Sans CJK JP', {
        lineRule: 'auto',
        lineRawTwips: 240,
      }),
    })
    expect(liftSpans(single)[0].style.lineHeight).toBe(
      'round(up, calc(1.7157 * 1em - var(--doc-grid-pitch,0.0001px) * 0.004), var(--doc-grid-pitch,0.0001px))',
    )
    single.destroy()
  })

  it('lifts runs without their own font through the inherited style face', () => {
    const styledDoc = (styleId: string) =>
      ({
        type: 'doc',
        content: [
          {
            type: 'docParagraph',
            attrs: { styleId },
            content: [{ type: 'text', text: '\u9805\u76ee\u30fb\u5185\u5bb9' }],
          },
        ],
      }) as never
    const style = (styleId: string, extra: Record<string, unknown>) =>
      [styleId, { styleId, name: styleId, type: 'paragraph', ...extra }] as const
    const open = (styles: ReadonlyArray<readonly [string, object]>, styleId: string) => {
      const editor = new Editor({
        element: document.createElement('div'),
        extensions: editorExtensions,
      })
      editor.storage.listNumbering.styles = new Map(styles) as never
      editor.commands.setContent(styledDoc(styleId))
      return editor
    }
    const normal = style('Normal', {
      isDefault: true,
      display: { font: 'Noto Sans CJK JP', fontAscii: 'Noto Sans CJK JP' },
    })
    const body = style('Body', { basedOn: 'Normal', display: {} })
    for (const styleId of ['Normal', 'Body', 'Missing']) {
      const editor = open([normal, body], styleId)
      expect(liftSpans(editor).map((s) => s.textContent)).toEqual(['\u30fb'])
      editor.destroy()
    }
    const yahei = open(
      [style('Normal', { isDefault: true, display: { font: 'Microsoft YaHei' } })],
      'Normal',
    )
    expect(liftSpans(yahei)).toEqual([])
    yahei.destroy()
  })

  it('scales the lift by an explicit line-spacing multiple', () => {
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: gapDoc('項目・内容', 'Noto Sans JP', { lineRule: 'auto', lineSpacing: 2 }),
    })
    expect(liftSpans(editor)[0].style.lineHeight).toBe(
      'max(calc(var(--doc-grid-pitch,0.0001px) * 2), calc(round(up, calc(1.7157 * 1em - var(--doc-grid-pitch,0.0001px) * 0.004), var(--doc-grid-pitch,0.0001px)) * var(--doc-grid-single-mult,2)))',
    )
    editor.destroy()
  })

  it('does not lift under non-SimSun faces, without ・/〜, or with an exact rule', () => {
    for (const content of [
      gapDoc('項目・内容', 'Microsoft YaHei'),
      gapDoc('바탕・본문', 'Batang'),
      gapDoc('項目と内容', 'Noto Sans CJK JP'),
      gapDoc('項目・内容', 'Noto Sans CJK JP', { lineRule: 'exact', lineRawTwips: 240 }),
    ]) {
      const editor = new Editor({
        element: document.createElement('div'),
        extensions: editorExtensions,
        content,
      })
      expect(liftSpans(editor)).toEqual([])
      editor.destroy()
    }
  })
})

describe('empty paragraph line size (emptyRunSize attr)', () => {
  it('renders a run-less paragraph at its paragraph-mark size', () => {
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: {
        type: 'doc',
        content: [{ type: 'docParagraph', attrs: { emptyRunSize: 2 } }],
      } as never,
    })
    const p = editor.view.dom.querySelector('p') as HTMLElement
    expect(p.style.fontSize).toBe('1pt')
    editor.destroy()
  })

  it('lays the empty line with the paragraph-mark face metrics (CJK included)', () => {
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: {
        type: 'doc',
        content: [
          { type: 'docParagraph', attrs: { emptyRunFont: 'Times New Roman' } },
          { type: 'docParagraph', attrs: { emptyRunFont: '맑은 고딕' } },
          { type: 'docParagraph', attrs: { emptyRunFont: '\u5b8b\u4f53' } },
        ],
      } as never,
    })
    const [tnr, malgun, simsun] = Array.from(editor.view.dom.querySelectorAll('p')) as HTMLElement[]
    expect(tnr.style.getPropertyValue('--doc-line-factor')).toBe('1.1499')
    expect(tnr.style.fontFamily).toContain('Times New Roman')
    // empty-line probe 2026-08-25: CJK marks size by their own face too
    expect(malgun.style.getPropertyValue('--doc-line-factor')).toBe('1.7291')
    expect(simsun.style.getPropertyValue('--doc-line-factor')).toBe('1.3')
    editor.destroy()
  })

  it('falls back to the Latin factor when the mark declares no face', () => {
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: {
        type: 'doc',
        content: [
          { type: 'docParagraph', attrs: { emptyRunSize: 27 } },
          { type: 'docParagraph' },
          { type: 'docParagraph', content: [{ type: 'text', text: '\u4e2d\u6587' }] },
        ],
      } as never,
    })
    const [sized, bare, cjk] = Array.from(editor.view.dom.querySelectorAll('p')) as HTMLElement[]
    // sample 028: half-point marks (sz 27) inheriting Times New Roman inflated
    // 1.15 -> 1.30 per empty line and pushed the page-top padding onto p4/p9
    expect(sized.style.fontSize).toBe('13.5pt')
    expect(sized.style.getPropertyValue('--doc-line-factor')).toBe(
      'var(--doc-line-factor-latin,1.2)',
    )
    expect(bare.style.getPropertyValue('--doc-line-factor')).toBe(
      'var(--doc-line-factor-latin,1.2)',
    )
    expect(cjk.style.getPropertyValue('--doc-line-factor')).toBe('var(--doc-line-factor-cjk,1.7)')
    editor.destroy()
  })

  it('a space plus page-break paragraph is mark-sized like a break-only one', () => {
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: {
        type: 'doc',
        content: [
          {
            type: 'docParagraph',
            attrs: { emptyRunFont: 'Times New Roman', emptyRunSize: 22 },
            content: [
              { type: 'text', text: ' ' },
              { type: 'hardBreak', attrs: { pageBreak: true } },
            ],
          },
          {
            type: 'docParagraph',
            attrs: { emptyRunFont: 'Times New Roman' },
            content: [{ type: 'hardBreak', attrs: { pageBreak: true } }],
          },
          {
            type: 'docParagraph',
            attrs: { emptyRunFont: 'Times New Roman' },
            content: [{ type: 'text', text: ' ' }, { type: 'hardBreak' }],
          },
        ],
      } as never,
    })
    const [spaced, bare, softBreak] = Array.from(
      editor.view.dom.querySelectorAll('p'),
    ) as HTMLElement[]
    expect(spaced.style.getPropertyValue('--doc-line-factor')).toBe('1.1499')
    expect(spaced.style.fontFamily).toContain('Times New Roman')
    expect(spaced.style.fontSize).toBe('11pt')
    expect(bare.style.getPropertyValue('--doc-line-factor')).toBe('1.1499')
    // a soft line break is content: the paragraph keeps the content path
    expect(softBreak.style.fontFamily).not.toContain('Times New Roman')
    editor.destroy()
  })
})

describe('per-line factors in mixed-script paragraphs', () => {
  const arial = { type: 'docTextStyle', attrs: { font: 'Arial', fontAscii: 'Arial' } }
  const mixedDoc = (attrs: Record<string, unknown> = {}, latinInk = true) =>
    ({
      type: 'doc',
      content: [
        {
          type: 'docParagraph',
          attrs,
          content: [
            { type: 'text', text: latinInk ? '수소는 결정. 결함' : '수소는 결정 결함' },
            { type: 'text', text: '(Dangling bond)', marks: [arial] },
            { type: 'text', text: ' 결합해' },
          ],
        },
      ],
    }) as never
  const open = (content: unknown) =>
    new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: content as never,
    })
  const stretches = (editor: Editor) =>
    Array.from(editor.view.dom.querySelectorAll('p span.doc-run-lf')) as HTMLElement[]

  it('lays the strut at the Latin base and lifts only the Hangul stretches', () => {
    const editor = open(mixedDoc())
    expect(factorOf(editor)).toBe(
      `max(var(--doc-line-factor-latin,1.2), ${lineHeightFactor('Arial')})`,
    )
    const lifted = stretches(editor)
    // Script-font decorations may split a stretch without changing its line
    // metrics; the space between the words keeps the paragraph line box.
    expect(lifted.map((s) => s.textContent).join('')).toBe('수소는결정결함결합해')
    for (const s of lifted) {
      expect(s.style.getPropertyValue('--doc-line-factor')).toBe('var(--doc-line-factor-kr,1.3)')
      expect(s.style.getPropertyValue('line-height')).toBe('')
    }
    const latin = editor.view.dom.querySelector('p span[data-doc-style]') as HTMLElement
    // the Korean no-break joiner widget sits at the hangul/paren seam
    expect(latin.textContent?.replace(/\u2060/g, '')).toBe('(Dangling bond)')
    expect(latin.querySelector('.doc-kr-wj')).not.toBeNull()
    expect(latin.querySelector('.doc-run-lf')).toBeNull()
    editor.destroy()
  })

  it('takes the Latin base from the runs that carry Latin ink only', () => {
    const editor = open(mixedDoc({}, false))
    expect(factorOf(editor)).toBe(String(lineHeightFactor('Arial')))
    editor.destroy()
  })

  it('keeps the paragraph-level factor for pure-CJK paragraphs', () => {
    const editor = open({
      type: 'doc',
      content: [{ type: 'docParagraph', content: [{ type: 'text', text: '수소는 결정 결함' }] }],
    } as never)
    expect(factorOf(editor)).toBe('var(--doc-line-factor-kr,1.3)')
    expect(stretches(editor)).toHaveLength(0)
    editor.destroy()
  })

  it('a stretch in a run with a declared CJK face takes that face', () => {
    const editor = open({
      type: 'doc',
      content: [
        {
          type: 'docParagraph',
          content: [
            {
              type: 'text',
              text: '中文 abc',
              marks: [
                { type: 'docTextStyle', attrs: { font: 'SimSun', fontAscii: 'Times New Roman' } },
              ],
            },
          ],
        },
      ],
    } as never)
    expect(factorOf(editor)).toBe(String(lineHeightFactor('Times New Roman')))
    const [zh] = stretches(editor)
    expect(zh.textContent).toBe('中文')
    expect(zh.style.getPropertyValue('--doc-line-factor')).toBe(String(lineHeightFactor('SimSun')))
    editor.destroy()
  })

  it('mirrors an own atLeast rule on the stretch and never lifts exact lines', () => {
    const atLeast = open(mixedDoc({ lineRule: 'atLeast', lineRawTwips: 240 }))
    expect(stretches(atLeast)[0].style.getPropertyValue('line-height')).toBe(
      'max(12.0pt, var(--doc-line-grid, calc(var(--doc-line-factor,1.2) * 1em)))',
    )
    atLeast.destroy()
    const exact = open(mixedDoc({ lineRule: 'exact', lineRawTwips: 240 }))
    expect(stretches(exact)).toHaveLength(0)
    exact.destroy()
  })
})

describe('Latin runs of different faces size their own lines', () => {
  const mixed = (lineRule?: string) =>
    ({
      type: 'doc',
      content: [
        {
          type: 'docParagraph',
          attrs: lineRule ? { lineRule, lineRawTwips: 300 } : {},
          content: [
            {
              type: 'text',
              text: 'serif body text ',
              marks: [
                {
                  type: 'docTextStyle',
                  attrs: { fontAscii: 'Times New Roman', sizeHalfPoints: 24 },
                },
              ],
            },
            { type: 'text', text: 'default face' },
            {
              type: 'text',
              text: ' more serif text',
              marks: [
                {
                  type: 'docTextStyle',
                  attrs: { fontAscii: 'Times New Roman', sizeHalfPoints: 24 },
                },
              ],
            },
          ],
        },
      ],
    }) as never

  const make = (content: never) =>
    new Editor({ element: document.createElement('div'), extensions: editorExtensions, content })

  it('the strut takes the smallest factor and each run carries its own', () => {
    const editor = make(mixed())
    const times = String(lineHeightFactor('Times New Roman'))
    expect(factorOf(editor)).toBe(`min(${times}, var(--doc-line-factor-latin,1.2))`)
    const lifted = [...editor.view.dom.querySelectorAll<HTMLElement>('.doc-run-lf')]
    expect(
      lifted.map((el) => [el.textContent, el.style.getPropertyValue('--doc-line-factor')]),
    ).toEqual([
      ['serif body text ', times],
      ['default face', 'var(--doc-line-factor-latin,1.2)'],
      [' more serif text', times],
    ])
    editor.destroy()
  })

  it('a run off the majority face takes the box that unions with it', () => {
    const editor = make(mixed())
    const [serif, inherited] = [...editor.view.dom.querySelectorAll<HTMLElement>('.doc-run-lf')]
    expect(serif.style.getPropertyValue('--doc-run-box')).toBe('')
    expect(inherited.style.getPropertyValue('--doc-run-box')).toContain('var(--rb-t)')
    expect(inherited.style.getPropertyValue('--rb-d')).toContain('var(--doc-latin-descent)')
    editor.destroy()
    const floor = make(mixed('atLeast'))
    for (const el of floor.view.dom.querySelectorAll<HTMLElement>('.doc-run-lf'))
      expect(el.style.getPropertyValue('--doc-run-box')).toBe('')
    floor.destroy()
  })

  it('a run declaring only an eastAsia face votes with the inheriting runs', () => {
    const run = (text: string, attrs?: Record<string, unknown>) => ({
      type: 'text',
      text,
      ...(attrs ? { marks: [{ type: 'docTextStyle', attrs }] } : {}),
    })
    const editor = make({
      type: 'doc',
      content: [
        {
          type: 'docParagraph',
          content: [
            run('eastAsia slot only, twenty', { font: 'SimSun' }),
            run(' inherited '),
            run('serif minority', { fontAscii: 'Times New Roman', sizeHalfPoints: 24 }),
          ],
        },
      ],
    } as never)
    const p = editor.view.dom.querySelector('p') as HTMLElement
    expect(p.style.fontFamily).toBe('')
    const [ea] = [...editor.view.dom.querySelectorAll<HTMLElement>('.doc-run-lf')]
    expect(ea.style.getPropertyValue('--doc-line-factor')).toBe('var(--doc-line-factor-latin,1.2)')
    expect(ea.style.fontFamily).toBe('')
    editor.destroy()
  })

  it('one face keeps the paragraph factor and adds no run boxes', () => {
    const editor = make(sizedParagraph('plain text', 24))
    expect(factorOf(editor)).toBe('var(--doc-line-factor-latin,1.2)')
    expect(editor.view.dom.querySelector('.doc-run-lf')).toBeNull()
    editor.destroy()
  })

  it('exact lines never lift', () => {
    const editor = make(mixed('exact'))
    expect(editor.view.dom.querySelector('.doc-run-lf')).toBeNull()
    editor.destroy()
  })
})

describe('w14:shadow runs grow the lines they are on', () => {
  const SHADOW = JSON.stringify({ color: '000000', alpha: 0.6, blurPt: 3, distPt: 1.5, dirDeg: 45 })
  const run = (text: string, shadow: boolean) => ({
    type: 'text',
    text,
    marks: [
      {
        type: 'docTextStyle',
        attrs: {
          fontAscii: 'Arial',
          sizeHalfPoints: 26,
          ...(shadow ? { textShadow: SHADOW } : {}),
        },
      },
    ],
  })
  const make = (runs: unknown[]) =>
    new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: { type: 'doc', content: [{ type: 'docParagraph', content: runs }] } as never,
    })
  const arial = String(lineHeightFactor('Arial'))

  it('Word probe: 3pt blur, 1.5pt at 45 degrees adds 2 x 3 x k at every size', () => {
    const shadow = { blurPt: 3, distPt: 1.5, dirDeg: 45 }
    expect(shadowLineGrowthPt(shadow, 11.5)).toBeCloseTo(1.65, 1)
    expect(shadowLineGrowthPt(shadow, 24)).toBeCloseTo(2.74, 1)
    expect(shadowLineGrowthPt(shadow, 36)).toBeCloseTo(3.78, 1)
    // an offset past the blur grows one side only
    expect(shadowLineGrowthPt({ blurPt: 0, distPt: 4, dirDeg: 90 }, 36)).toBeCloseTo(2.52, 1)
    expect(shadowLineGrowthPt({ blurPt: 0, distPt: 0, dirDeg: 45 }, 13)).toBe(0)
  })

  it('a fully shadowed paragraph lifts its runs, the strut keeps the face factor', () => {
    const editor = make([run('shadowed heading', true)])
    const lift =
      Math.round((shadowLineGrowthPt({ blurPt: 3, distPt: 1.5, dirDeg: 45 }, 13) / 13) * 1e4) / 1e4
    expect(factorOf(editor)).toBe(arial)
    const el = editor.view.dom.querySelector<HTMLElement>('.doc-run-lf')
    expect(el?.style.getPropertyValue('--doc-line-factor')).toBe(`calc(${arial} + ${lift})`)
    editor.destroy()
  })

  it('one shadowed run lifts only its own box', () => {
    const editor = make([run('plain ', false), run('shadowed', true), run(' plain', false)])
    const lifted = [...editor.view.dom.querySelectorAll<HTMLElement>('.doc-run-lf')]
    expect(lifted.map((el) => el.textContent)).toEqual(['shadowed'])
    expect(lifted[0].style.getPropertyValue('--doc-line-factor')).toMatch(/^calc\(/)
    expect(factorOf(editor)).toBe(arial)
    editor.destroy()
  })
})

describe('minority run box: the union with the majority box is max ascent + max descent', () => {
  // Chromium boxes (hhea ascent / descent) and Word factors / descents of the two faces
  const TIMES = { asc: 0.8911, desc: 0.2163, factor: 1.1499, wordDesc: 0.2163 }
  const CALIBRI = { asc: 0.75, desc: 0.25, factor: 1.2207, wordDesc: 0.2686 }
  const timesChain = "'Times New Roman','Liberation Serif',serif"
  const calibriChain = "Calibri,'Carlito GO',sans-serif"

  const evaluate = (decls: string[], em: number, mult: number): number => {
    const vars = new Map<string, string>([['--doc-line-mult', String(mult)]])
    for (const d of decls) vars.set(d.slice(0, d.indexOf(':')), d.slice(d.indexOf(':') + 1))
    const expand = (v: string): string =>
      v.replace(/var\((--[\w-]+)(?:,[^()]*)?\)/g, (_, name) => `(${expand(vars.get(name)!)})`)
    const js = expand(vars.get('--doc-run-box')!)
      .replace(/calc\(/g, '(')
      .replace(/\b(min|max)\(/g, 'Math.$1(')
      .replace(/([\d.]+)pt/g, '$1')
      .replace(/1em/g, String(em))
    return new Function(`return ${js}`)() as number
  }
  const union = (
    ref: typeof TIMES,
    refPt: number,
    run: typeof TIMES,
    runPt: number,
    box: number,
    mult: number,
  ) => {
    const half = (face: typeof TIMES, pt: number, line: number) =>
      (line - (face.asc + face.desc) * pt) / 2
    const r = half(ref, refPt, ref.factor * refPt * mult)
    const m = half(run, runPt, box)
    return (
      Math.max(ref.asc * refPt + r, run.asc * runPt + m) +
      Math.max(ref.desc * refPt + r, run.desc * runPt + m)
    )
  }
  const word = (a: typeof TIMES, aPt: number, b: typeof TIMES, bPt: number, mult: number) =>
    (Math.max((a.factor - a.wordDesc) * aPt, (b.factor - b.wordDesc) * bPt) +
      Math.max(a.wordDesc * aPt, b.wordDesc * bPt)) *
    mult

  it.each([
    ['a deeper descent only', TIMES, 12, timesChain, CALIBRI, 11, calibriChain, 259 / 240],
    ['a taller ascent only', CALIBRI, 11, calibriChain, TIMES, 12, timesChain, 1],
    ['both sides taller', TIMES, 10, timesChain, CALIBRI, 11, calibriChain, 1.15],
    ['inside the majority box', TIMES, 14, timesChain, CALIBRI, 9, calibriChain, 1],
  ] as const)('%s', (_, ref, refPt, refChain, run, runPt, runChain, mult) => {
    const refFamily = ref === TIMES ? 'Times New Roman' : 'Calibri'
    const runFamily = run === TIMES ? 'Times New Roman' : 'Calibri'
    const decls = cssMinorityRunBox(
      { family: refFamily, chain: refChain, sizePt: refPt },
      { family: runFamily, chain: runChain },
      String(run.factor),
      'inherited',
    )
    const box = evaluate(decls, runPt, mult)
    expect(union(ref, refPt, run, runPt, box, mult)).toBeCloseTo(
      word(ref, refPt, run, runPt, mult),
      2,
    )
  })

  it('Calibri 11 in Times New Roman 12 at 259/240 lays the 15.3pt line Word does', () => {
    expect(word(TIMES, 12, CALIBRI, 11, 259 / 240)).toBeCloseTo(15.28, 1)
  })

  it('an unknown face keeps its own box', () => {
    expect(
      cssMinorityRunBox(
        { family: 'Times New Roman', chain: timesChain, sizePt: 12 },
        { family: 'No Such Face', chain: "'No Such Face',serif" },
        '1.2',
        1,
      ),
    ).toEqual([])
  })
})
