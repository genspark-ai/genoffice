/**
 * Text-edit save fidelity regression: the full chain of layout -> editor DOM -> extraction ->
 * main-process mapping -> XML patch. Watches three classes of historical defects: run
 * fragmentation (CJK per-character/Latin per-word commits), run field whitelist truncation
 * (letterSpacing/hyperlink/field etc. lost after one edit), and paragraph attributes shifting
 * by index (wrong inheritance when splitting paragraphs).
 */
import { describe, it, expect } from 'vitest'
import { layoutText, makeViewport, HeuristicMetrics } from '@genoffice/pptx-render'
import {
  generateParagraphXml,
  patchTextElementXml,
  type Paragraph,
  type TextElement,
} from '@genoffice/pptx-engine'
import {
  populateEditorDom,
  extractParagraphs,
  releaseEditorLayoutConstraints,
  releaseFragmentsAtEdit,
  applySelectionParagraphFormat,
  applySelectionRunMarks,
  selectionRunMarks,
  selectionSourceParagraphs,
  type RunMarks,
} from '../src/renderer/TextEditOverlay'
import {
  indentToFile,
  paragraphDialogPatch,
  readParagraphValues,
} from '../src/renderer/text-dialogs'
import type { ActionCtx } from '../src/renderer/action-context'
import { applyEditParagraphs, collectParagraphFormatPatches } from '@genoffice/pptx-ops'

const vp = makeViewport({ cx: 12192000, cy: 6858000 }, 1280) // scale = 1
const metrics = new HeuristicMetrics()
const NO_INSETS = { l: 0, t: 0, r: 0, b: 0 }

function layout(paragraphs: Paragraph[], boxWidthPx = 800) {
  return layoutText({
    body: { paragraphs, insets: NO_INSETS },
    boxWidthPx,
    boxHeightPx: 400,
    metrics,
    vp,
  })
}

/** Layout -> editor DOM -> extraction (simulates entering edit mode and committing immediately with no changes). */
function roundTrip(paragraphs: Paragraph[], boxWidthPx = 800) {
  const div = document.createElement('div')
  document.body.appendChild(div)
  populateEditorDom(div, layout(paragraphs, boxWidthPx).lines)
  const out = extractParagraphs(div, 1)
  div.remove()
  return out
}

describe('run fragmentation: layout fragments merge back into original runs by srcRun', () => {
  it('shows PPT letter spacing in the editor DOM to match canvas', () => {
    const div = document.createElement('div')
    document.body.appendChild(div)
    const lines = layout([{ runs: [{ text: '新能源汽车市场100', letterSpacing: -1.5 }] }]).lines
    populateEditorDom(div, lines)
    expect(div.querySelector<HTMLElement>('[data-layout-fragment]')?.style.letterSpacing).toBe(
      `${lines[0]!.runs[0]!.letterSpacingPx}px`,
    )
    div.remove()
  })

  it('preserves multilingual text order across layout fragments', () => {
    const text = '中文 English 日本語 한글 123'
    expect(
      roundTrip([{ runs: [{ text }] }])[0]!
        .runs.map((r) => r.text)
        .join(''),
    ).toBe(text)
  })

  it('restores logical text order from mixed RTL/LTR canvas runs', () => {
    const text = 'English العربية 123 עברית'
    expect(
      roundTrip([{ runs: [{ text }] }])[0]!
        .runs.map((r) => r.text)
        .join(''),
    ).toBe(text)
  })

  it('releases stale fragment widths after input so text can reflow', () => {
    const div = document.createElement('div')
    populateEditorDom(div, layout([{ runs: [{ text: '可编辑文字' }] }]).lines)
    const fragments = [...div.querySelectorAll<HTMLElement>('[data-layout-fragment]')]
    expect(fragments.some((fragment) => fragment.style.width !== '')).toBe(true)
    releaseEditorLayoutConstraints(div)
    expect(
      fragments.every(
        (fragment) =>
          fragment.style.width === '' &&
          fragment.style.display === '' &&
          fragment.style.whiteSpace === '',
      ),
    ).toBe(true)
  })

  it('fixed-width cells never wrap inside themselves (contentEditable defaults to break-word)', () => {
    const div = document.createElement('div')
    populateEditorDom(
      div,
      layout([{ runs: [{ text: 'AI \u539f\u751f APP \u65ad\u5c42\u7b2c\u4e00', bold: true }] }])
        .lines,
    )
    const cells = [...div.querySelectorAll<HTMLElement>('[data-layout-fragment]')].filter(
      (f) => f.style.width !== '',
    )
    expect(cells.map((f) => f.textContent)).toContain('APP')
    expect(cells.every((f) => f.style.whiteSpace === 'pre')).toBe(true)
    const caret = document.createRange()
    const app = cells.find((f) => f.textContent === 'APP')!
    caret.setStart(app.firstChild!, 1)
    caret.collapse(true)
    releaseFragmentsAtEdit(div, [caret])
    expect(app.style.whiteSpace).toBe('')
  })

  it('a collapsed-caret edit releases only the touched fragment and its neighbors', () => {
    const div = document.createElement('div')
    populateEditorDom(div, layout([{ runs: [{ text: '可编辑文字排版' }] }]).lines)
    const fragments = [...div.querySelectorAll<HTMLElement>('[data-layout-fragment]')]
    expect(fragments.length).toBeGreaterThan(4)
    const caret = document.createRange()
    caret.setStart(fragments[2]!.firstChild!, 1)
    caret.collapse(true)
    releaseFragmentsAtEdit(div, [caret])
    const released = fragments.map((f) => f.style.width === '')
    expect(released.slice(1, 4)).toEqual([true, true, true])
    // the rest keep their canvas-measured advances, so the surrounding text doesn't jump
    expect(released[0]).toBe(false)
    expect(released.slice(4).every((r) => !r)).toBe(true)
  })

  it('a ranged edit releases every fragment the range intersects', () => {
    const div = document.createElement('div')
    populateEditorDom(div, layout([{ runs: [{ text: '可编辑文字排版' }] }]).lines)
    const fragments = [...div.querySelectorAll<HTMLElement>('[data-layout-fragment]')]
    const range = document.createRange()
    range.setStart(fragments[1]!.firstChild!, 0)
    range.setEnd(fragments[3]!.firstChild!, 1)
    releaseFragmentsAtEdit(div, [range])
    const released = fragments.map((f) => f.style.width === '')
    expect(released.slice(1, 4)).toEqual([true, true, true])
    expect(released[0]).toBe(false)
    expect(released.slice(4).every((r) => !r)).toBe(true)
  })

  it('CJK paragraph (laid out per character) is still a single run after commit', () => {
    const paras: Paragraph[] = [{ runs: [{ text: '产品路线图规划', fontSize: 18 }] }]
    const out = roundTrip(paras)
    expect(out).toHaveLength(1)
    expect(out[0]!.runs).toHaveLength(1)
    expect(out[0]!.runs[0]!.text).toBe('产品路线图规划')
    expect(out[0]!.runs[0]!.srcRun).toBe(0)
  })

  it('multi-run paragraph keeps original run boundaries and order (with format differences)', () => {
    const paras: Paragraph[] = [
      {
        runs: [
          { text: '你好世界', bold: true, fontSize: 18, color: '#112233' },
          { text: ' plain text', fontSize: 18, color: '#445566' },
        ],
      },
    ]
    const out = roundTrip(paras)
    expect(out[0]!.runs.map((r) => r.text)).toEqual(['你好世界', ' plain text'])
    expect(out[0]!.runs.map((r) => r.srcRun)).toEqual([0, 1])
    expect(out[0]!.runs[0]!.bold).toBe(true)
    expect(out[0]!.runs[1]!.bold).toBe(false)
  })

  it('a super/subscript run keeps its size through an edit: the 2/3 size it is shown at is not read back', () => {
    const paras: Paragraph[] = [
      {
        runs: [
          { text: 'x', fontSize: 20 },
          { text: '2', fontSize: 20, baseline: 30 },
          { text: 'i', fontSize: 20, baseline: -25 },
        ],
      },
    ]
    const once = roundTrip(paras)[0]!.runs
    expect(once.map((r) => r.fontSize)).toEqual([20, 20, 20])
    expect(once.map((r) => r.baseline)).toEqual([0, 30, -25])
    const twice = roundTrip([
      { runs: once.map(({ text, fontSize, baseline }) => ({ text, fontSize, baseline })) },
    ])
    expect(twice[0]!.runs.map((r) => r.fontSize)).toEqual([20, 20, 20])
  })

  it('a size set on a super/subscript run while editing is committed as set', () => {
    const div = document.createElement('div')
    document.body.appendChild(div)
    populateEditorDom(div, layout([{ runs: [{ text: '2', fontSize: 20, baseline: 30 }] }]).lines)
    const span = div.querySelector<HTMLElement>('span[data-script-size]')!
    span.style.fontSize = '32px'
    expect(extractParagraphs(div, 1)[0]!.runs[0]!.fontSize).toBe(24)
    div.remove()
  })

  it('spaces swallowed by auto-wrap are restored exactly via trailingSpace (lossless text)', () => {
    const paras: Paragraph[] = [{ runs: [{ text: 'Hello World Again', fontSize: 18 }] }]
    const out = roundTrip(paras, 90) // narrow box forces wrapping
    expect(out[0]!.runs).toHaveLength(1)
    expect(out[0]!.runs[0]!.text).toBe('Hello World Again')
  })

  it('restored wrap-swallowed spaces flow naturally, never inside a fixed-width fragment (words glued after reflow)', () => {
    // The engine strips the space at each wrap point before measuring, so no fixed fragment
    // advance accounts for it. A restored space baked into a fixed-width fragment renders
    // zero-width once an edit reflows it mid-line ("scriptautant", "quevous").
    const div = document.createElement('div')
    document.body.appendChild(div)
    populateEditorDom(
      div,
      layout([{ runs: [{ text: 'Hello World Again', fontSize: 18 }] }], 90).lines,
    )
    const fragments = [...div.querySelectorAll<HTMLElement>('[data-layout-fragment]')]
    const restored = fragments.filter((f) => /^\s+$/.test(f.textContent ?? ''))
    expect(restored.length).toBeGreaterThan(0) // the narrow box wrapped at least once
    for (const f of restored) {
      expect(f.style.width).toBe('')
      expect(f.style.display).toBe('')
    }
    // and the text still round-trips losslessly through extraction
    expect(extractParagraphs(div, 1)[0]!.runs[0]!.text).toBe('Hello World Again')
    div.remove()
  })

  it('hard-wrapped long URL no longer gets spaces injected (historical bug: URL rewritten after one edit round-trip)', () => {
    const url = 'https://example.com/aaaa/bbbb'
    const paras: Paragraph[] = [{ runs: [{ text: url, fontSize: 18 }] }]
    const out = roundTrip(paras, 60)
    expect(out[0]!.runs[0]!.text).toBe(url)
  })

  it('multiple paragraphs → each div carries srcPara; empty paragraphs keep their identity', () => {
    const paras: Paragraph[] = [
      { runs: [{ text: '第一段', fontSize: 18 }] },
      { runs: [{ text: '', fontSize: 18 }] },
      { runs: [{ text: '第三段', fontSize: 18 }] },
    ]
    const out = roundTrip(paras)
    expect(out.map((p) => p.srcPara)).toEqual([0, 1, 2])
  })
})

describe('applyEditParagraphs: srcPara/srcRun tracing + unedited fields preserved', () => {
  it('splitting a paragraph: both halves inherit source paragraph props (bullet/line spacing), later paragraphs stay aligned', () => {
    const oldParas: Paragraph[] = [
      { runs: [{ text: 'AB' }], bullet: { type: 'char', char: '•' }, lineHeight: 90 },
      { runs: [{ text: 'C' }], bullet: { type: 'number' }, level: 1 },
    ]
    const out = applyEditParagraphs(oldParas, [
      { runs: [{ text: 'A', srcRun: 0 }], srcPara: 0 },
      { runs: [{ text: 'B', srcRun: 0 }], srcPara: 0 },
      { runs: [{ text: 'C', srcRun: 0 }], srcPara: 1 },
    ])
    expect(out[0]!.bullet).toEqual({ type: 'char', char: '•' })
    expect(out[1]!.bullet).toEqual({ type: 'char', char: '•' }) // the split-off second half shares the source
    expect(out[1]!.lineHeight).toBe(90)
    expect(out[2]!.bullet).toEqual({ type: 'number' })
    expect(out[2]!.level).toBe(1)
  })

  it('run fields the editor cannot express (letter spacing/hyperlink/field/strikethrough) survive editing', () => {
    const oldParas: Paragraph[] = [
      {
        runs: [
          { text: 'link', hyperlink: 'https://a.com', letterSpacing: -2.25, strike: true },
          { text: '3', field: 'slidenum' },
        ],
      },
    ]
    const out = applyEditParagraphs(oldParas, [
      {
        runs: [
          { text: 'edited link', srcRun: 0, bold: false, italic: false, underline: false },
          { text: '3', srcRun: 1, bold: false, italic: false, underline: false },
        ],
        srcPara: 0,
      },
    ])
    const r0 = out[0]!.runs[0]!
    expect(r0.text).toBe('edited link')
    expect(r0.hyperlink).toBe('https://a.com')
    expect(r0.letterSpacing).toBe(-2.25)
    expect(r0.strike).toBe(true)
    expect(out[0]!.runs[1]!.field).toBe('slidenum')
  })

  it('untraced paragraphs past the end continue the last paragraph (AI tools send plain paragraphs)', () => {
    const oldParas: Paragraph[] = [
      { runs: [{ text: 'Title', bold: true, fontSize: 24 }] },
      { runs: [{ text: 'One', fontSize: 14 }], bullet: { type: 'char', char: '•' }, level: 1 },
    ]
    const out = applyEditParagraphs(oldParas, [
      { runs: [{ text: 'New title' }] },
      { runs: [{ text: 'First' }] },
      { runs: [{ text: 'Second' }] },
      { runs: [{ text: 'Third' }] },
    ])
    expect(out[0]!.runs[0]).toMatchObject({ text: 'New title', bold: true, fontSize: 24 })
    for (const [i, text] of [
      [1, 'First'],
      [2, 'Second'],
      [3, 'Third'],
    ] as const) {
      expect(out[i]!.bullet).toEqual({ type: 'char', char: '•' })
      expect(out[i]!.level).toBe(1)
      expect(out[i]!.runs[0]).toMatchObject({ text, fontSize: 14 })
      expect(out[i]!.runs[0]!.bold).toBeUndefined()
    }
    // a traced paragraph never falls back: an out-of-range source stays unformatted
    expect(
      applyEditParagraphs(oldParas, [{ runs: [{ text: 'x' }], srcPara: 7 }])[0]!.bullet,
    ).toBeUndefined()
  })

  it('an untraced single run over a mixed paragraph takes the dominant run, not the label run', () => {
    const oldParas: Paragraph[] = [
      {
        runs: [
          { text: 'Revenue: ', bold: true, fontSize: 14 },
          { text: 'up 5% year over year on strong demand', fontSize: 14, color: '595959' },
        ],
      },
    ]
    const [rewritten] = applyEditParagraphs(oldParas, [{ runs: [{ text: 'Revenue grew 5%' }] }])
    expect(rewritten!.runs).toHaveLength(1)
    expect(rewritten!.runs[0]).toMatchObject({
      text: 'Revenue grew 5%',
      fontSize: 14,
      color: '595959',
    })
    expect(rewritten!.runs[0]!.bold).toBeUndefined()
    // traced (editor) and positional multi-run edits keep the first run's formatting
    const [traced] = applyEditParagraphs(oldParas, [{ runs: [{ text: 'Revenue', srcRun: 0 }] }])
    expect(traced!.runs[0]!.bold).toBe(true)
    const [twoRuns] = applyEditParagraphs(oldParas, [
      { runs: [{ text: 'Sales: ' }, { text: 'flat' }] },
    ])
    expect(twoRuns!.runs[0]!.bold).toBe(true)
    expect(twoRuns!.runs[1]!.bold).toBeUndefined()
  })

  it('the dominant run is never a field or a link: plain replacement text stays plain text', () => {
    // the longest run is a datetime field — a rewrite must not become a field
    // PowerPoint overwrites on open
    const [dated] = applyEditParagraphs(
      [
        {
          runs: [
            { text: 'As of ', fontSize: 12, color: '595959' },
            { text: 'September 2, 2026', field: 'datetime1', fontSize: 12, bold: true },
          ],
        },
      ],
      [{ runs: [{ text: 'Updated quarterly' }] }],
    )
    expect(dated!.runs[0]).toMatchObject({
      text: 'Updated quarterly',
      fontSize: 12,
      color: '595959',
    })
    expect(dated!.runs[0]!.field).toBeUndefined()
    expect(dated!.runs[0]!.bold).toBeUndefined()

    // the longest run is a hyperlink — the rewrite keeps the trailing plain run's look
    const [linked] = applyEditParagraphs(
      [
        {
          runs: [
            {
              text: 'Read the full report',
              hyperlink: 'https://a.com/report',
              hyperlinkRId: 'rId7',
              underline: true,
              underlineImplicit: true,
              fontSize: 12,
            },
            { text: ' (PDF)', fontSize: 12, color: '595959' },
          ],
        },
      ],
      [{ runs: [{ text: 'Summary attached' }] }],
    )
    expect(linked!.runs[0]).toMatchObject({
      text: 'Summary attached',
      fontSize: 12,
      color: '595959',
    })
    expect(linked!.runs[0]!.hyperlink).toBeUndefined()
    expect(linked!.runs[0]!.hyperlinkRId).toBeUndefined()
    expect(linked!.runs[0]!.underline).toBeUndefined()

    // a short plain run next to a field still wins over the field
    const [footer] = applyEditParagraphs(
      [
        {
          runs: [
            { text: 'p', fontSize: 9 },
            { text: '12', field: 'slidenum', fontSize: 11 },
          ],
        },
      ],
      [{ runs: [{ text: 'Page 12' }] }],
    )
    expect(footer!.runs[0]).toMatchObject({ text: 'Page 12', fontSize: 9 })
    expect(footer!.runs[0]!.field).toBeUndefined()
  })

  it('explicit bold:false is not overridden by the old value via ?? fallback (unbolding must take effect)', () => {
    const oldParas: Paragraph[] = [{ runs: [{ text: 'x', bold: true }] }]
    const out = applyEditParagraphs(oldParas, [
      {
        runs: [{ text: 'x', srcRun: 0, bold: false, italic: false, underline: false }],
        srcPara: 0,
      },
    ])
    expect(out[0]!.runs[0]!.bold).toBe(false)
  })

  it('editor un-underline/un-strike sets the explicit-none markers so rebuilds keep the override', () => {
    const oldParas: Paragraph[] = [
      {
        runs: [
          {
            text: 'u',
            underline: true,
            underlineStyle: 'dbl',
            strike: true,
            strikeStyle: 'sngStrike',
          },
        ],
      },
    ]
    const out = applyEditParagraphs(oldParas, [
      {
        runs: [
          { text: 'u', srcRun: 0, bold: false, italic: false, underline: false, strike: false },
        ],
        srcPara: 0,
      },
    ])
    const r = out[0]!.runs[0]!
    expect(r.underline).toBe(false)
    expect(r.underlineExplicitNone).toBe(true)
    expect(r.strikeExplicitNone).toBe(true)
    // unchanged resolved-false values must NOT bake an override in
    const out2 = applyEditParagraphs(
      [{ runs: [{ text: 'p' }] }],
      [
        {
          runs: [
            { text: 'p', srcRun: 0, bold: false, italic: false, underline: false, strike: false },
          ],
          srcPara: 0,
        },
      ],
    )
    expect(out2[0]!.runs[0]!.underlineExplicitNone).toBeUndefined()
    expect(out2[0]!.runs[0]!.strikeExplicitNone).toBeUndefined()
    // link-derived underline (underlineImplicit): dropping it via unlink keeps
    // omitting u — no explicit none baked in
    const out3 = applyEditParagraphs(
      [
        {
          runs: [
            { text: 'l', underline: true, underlineImplicit: true, hyperlink: 'https://a.com' },
          ],
        },
      ],
      [
        {
          runs: [
            { text: 'l', srcRun: 0, bold: false, italic: false, underline: false, link: null },
          ],
          srcPara: 0,
        },
      ],
    )
    expect(out3[0]!.runs[0]!.underline).toBe(false)
    expect(out3[0]!.runs[0]!.underlineExplicitNone).toBeUndefined()
    // un-underlining a run that KEEPS its link must bake the explicit none in,
    // or the reparse re-derives the link underline and the removal never sticks
    const out4 = applyEditParagraphs(
      [
        {
          runs: [
            { text: 'l', underline: true, underlineImplicit: true, hyperlink: 'https://a.com' },
          ],
        },
      ],
      [
        {
          runs: [{ text: 'l', srcRun: 0, bold: false, italic: false, underline: false }],
          srcPara: 0,
        },
      ],
    )
    expect(out4[0]!.runs[0]!.underline).toBe(false)
    expect(out4[0]!.runs[0]!.underlineExplicitNone).toBe(true)
    expect(out4[0]!.runs[0]!.underlineImplicit).toBeUndefined()
    expect(out4[0]!.runs[0]!.hyperlink).toBe('https://a.com')
    // same when the edit re-states the link explicitly (link kept, not removed)
    const out5 = applyEditParagraphs(
      [
        {
          runs: [
            {
              text: 'l',
              underline: true,
              underlineImplicit: true,
              hyperlink: 'https://a.com',
              hyperlinkRId: 'rId3',
            },
          ],
        },
      ],
      [
        {
          runs: [
            {
              text: 'l',
              srcRun: 0,
              bold: false,
              italic: false,
              underline: false,
              link: { kind: 'url', url: 'https://a.com' },
            },
          ],
          srcPara: 0,
        },
      ],
    )
    expect(out5[0]!.runs[0]!.underline).toBe(false)
    expect(out5[0]!.runs[0]!.underlineExplicitNone).toBe(true)
  })

  it('no srcPara/srcRun (newly typed paragraph) falls back to position without crashing', () => {
    const oldParas: Paragraph[] = [{ runs: [{ text: 'a', fontSize: 20 }] }]
    const out = applyEditParagraphs(oldParas, [
      { runs: [{ text: 'a', srcRun: 0 }], srcPara: 0 },
      { runs: [{ text: 'new paragraph' }] },
    ])
    expect(out[1]!.runs[0]!.text).toBe('new paragraph')
  })
})

describe('full chain: one edit → lossless in-place patch path (run count stable)', () => {
  const ORIGINAL_XML =
    '<p:sp><p:nvSpPr><p:cNvPr id="5" name="T"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>' +
    '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="3048000" cy="1000000"/></a:xfrm></p:spPr>' +
    '<p:txBody><a:bodyPr wrap="square" lIns="0" tIns="0" rIns="0" bIns="0"/><a:lstStyle/>' +
    '<a:p><a:pPr algn="l"><a:buNone/></a:pPr>' +
    '<a:r><a:rPr lang="en-US" sz="1800" b="1" spc="-100"><a:solidFill><a:srgbClr val="112233"/></a:solidFill></a:rPr><a:t>你好世界</a:t></a:r>' +
    '<a:r><a:rPr sz="1800"><a:solidFill><a:srgbClr val="445566"/></a:solidFill></a:rPr><a:t> plain text</a:t></a:r>' +
    '</a:p></p:txBody></p:sp>'

  const modelParas: Paragraph[] = [
    {
      runs: [
        { text: '你好世界', bold: true, fontSize: 18, letterSpacing: -1, color: '#112233' },
        { text: ' plain text', fontSize: 18, color: '#445566' },
      ],
      align: 'left',
      bullet: { type: 'none' },
    },
  ]

  function editAndPatch(mutate?: (div: HTMLElement) => void): string {
    const div = document.createElement('div')
    document.body.appendChild(div)
    populateEditorDom(div, layout(modelParas).lines)
    mutate?.(div)
    const edited = extractParagraphs(div, 1)
    div.remove()
    const newParas = applyEditParagraphs(modelParas, edited)
    const el = {
      id: 'e1',
      type: 'text',
      text: { paragraphs: newParas },
    } as unknown as TextElement
    return patchTextElementXml(el, ORIGINAL_XML)
  }

  it('no-op commit: takes patch path, spc/pPr(buNone)/bodyPr/text all preserved', () => {
    const out = editAndPatch()
    expect(out).toContain('spc="-100"') // letter spacing not truncated
    expect(out).toContain('<a:buNone/>') // pPr original bytes kept (the patch path doesn't rebuild paragraphs)
    expect(out).toContain('lIns="0"') // bodyPr untouched
    expect(out).toContain('<a:t>你好世界</a:t>')
    expect(out).toContain('<a:t> plain text</a:t>')
    expect((out.match(/<a:r>/g) ?? []).length + (out.match(/<a:r\s/g) ?? []).length).toBe(2)
  })

  it('text-only edit: patch path replaces text, all other bytes preserved', () => {
    const out = editAndPatch((div) => {
      const span = div.querySelector('span[data-src-run="0"]')!
      span.textContent = '早上好世界'
    })
    expect(out).toContain('<a:t>早上好世界</a:t>')
    expect(out).toContain('spc="-100"')
    expect(out).toContain('<a:buNone/>')
    expect(out).toContain('val="445566"') // unedited run's color as-is
  })
})

describe('theme colors: schemeClr is not needlessly baked into srgbClr by edits', () => {
  const THEME_XML =
    '<p:sp><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>' +
    '<a:p><a:r><a:rPr sz="1800"><a:solidFill><a:schemeClr val="accent1"><a:lumMod val="75000"/></a:schemeClr></a:solidFill></a:rPr><a:t>主题色文字</a:t></a:r></a:p>' +
    '</p:txBody></p:sp>'
  // Model shape after parse: color is the resolved display value + the colorFollowsTheme flag
  const themeParas: Paragraph[] = [
    { runs: [{ text: '主题色文字', fontSize: 18, color: '#C00000', colorFollowsTheme: true }] },
  ]

  function editThemeAndPatch(mutate?: (div: HTMLElement) => void): string {
    const div = document.createElement('div')
    document.body.appendChild(div)
    populateEditorDom(div, layout(themeParas).lines)
    mutate?.(div)
    const edited = extractParagraphs(div, 1)
    div.remove()
    const el = {
      id: 'e1',
      type: 'text',
      text: { paragraphs: applyEditParagraphs(themeParas, edited) },
    } as unknown as TextElement
    return patchTextElementXml(el, THEME_XML)
  }

  it('text-only edit: schemeClr (with lumMod) bytes preserved, still follows theme switches', () => {
    const out = editThemeAndPatch((div) => {
      div.querySelector('span[data-src-run="0"]')!.textContent = '改过的文字'
    })
    expect(out).toContain('<a:schemeClr val="accent1"><a:lumMod val="75000"/></a:schemeClr>')
    expect(out).not.toContain('srgbClr')
    expect(out).toContain('<a:t>改过的文字</a:t>')
  })

  it('user actually changed the color: baked into srgbClr (correct behavior)', () => {
    const out = editThemeAndPatch((div) => {
      const span = div.querySelector('span[data-src-run="0"]') as HTMLElement
      span.style.color = 'rgb(255, 0, 0)'
    })
    expect(out).toContain('<a:srgbClr val="FF0000"/>')
    expect(out).not.toContain('schemeClr')
  })

  it('applyEditParagraphs: unchanged color keeps colorFollowsTheme, changed color clears it', () => {
    const oldParas: Paragraph[] = [
      { runs: [{ text: 'x', color: '#C00000', colorFollowsTheme: true }] },
    ]
    const same = applyEditParagraphs(oldParas, [
      { runs: [{ text: 'y', srcRun: 0, color: '#C00000' }], srcPara: 0 },
    ])
    expect(same[0]!.runs[0]!.colorFollowsTheme).toBe(true)
    const changed = applyEditParagraphs(oldParas, [
      { runs: [{ text: 'y', srcRun: 0, color: '#00FF00' }], srcPara: 0 },
    ])
    expect(changed[0]!.runs[0]!.colorFollowsTheme).toBeUndefined()
    expect(changed[0]!.runs[0]!.color).toBe('#00FF00')
  })
})

describe('implicit bold/italic/color: inherited values are not stamped into rewritten runs', () => {
  // Model shape after parse of <a:r><a:rPr sz="1800"/>…</a:r> under a bold master style:
  // resolved booleans plus the implicit markers, color resolved with colorInherited
  const INHERIT_XML =
    '<p:sp><p:nvSpPr><p:cNvPr id="7" name="T"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr/>' +
    '<p:txBody><a:bodyPr/><a:lstStyle/>' +
    '<a:p><a:r><a:rPr lang="en-US" sz="1800"/><a:t>inherited style</a:t></a:r></a:p>' +
    '</p:txBody></p:sp>'
  const inheritParas: Paragraph[] = [
    {
      runs: [
        {
          text: 'inherited style',
          bold: true,
          boldImplicit: true,
          italic: false,
          italicImplicit: true,
          fontSize: 18,
          color: '#FFFFFF',
          colorFollowsTheme: true,
          colorInherited: true,
        },
      ],
    },
  ]

  function patch(paras: Paragraph[]): string {
    const el = { id: 'e7', type: 'text', text: { paragraphs: paras } } as unknown as TextElement
    return patchTextElementXml(el, INHERIT_XML)
  }

  it('identity rewrite keeps b/i/solidFill out of the rPr (master linkage intact)', () => {
    const out = patch(
      applyEditParagraphs(inheritParas, [
        { runs: [{ text: 'inherited style', srcRun: 0, bold: true, italic: false }], srcPara: 0 },
      ]),
    )
    expect(out).not.toContain(' b="')
    expect(out).not.toContain(' i="')
    expect(out).not.toContain('solidFill')
  })

  it('a real bold/italic toggle clears the markers and writes explicit overrides', () => {
    const out = patch(
      applyEditParagraphs(inheritParas, [
        { runs: [{ text: 'inherited style', srcRun: 0, bold: false, italic: true }], srcPara: 0 },
      ]),
    )
    expect(out).toContain(' b="0"')
    expect(out).toContain(' i="1"')
  })

  it('generateParagraphXml (rebuild path) also omits implicit b/i', () => {
    const xml = generateParagraphXml(inheritParas[0]!)
    expect(xml).not.toContain(' b="')
    expect(xml).not.toContain(' i="')
    expect(xml).not.toContain('solidFill')
  })
})

describe('normAutofit fontScale: files already shrunk by PowerPoint render at the stored scale', () => {
  it('stored fontScale is used as-is (no scaling back up even if content fits)', () => {
    const body = {
      paragraphs: [{ runs: [{ text: 'Hello', fontSize: 20 }] }] as Paragraph[],
      insets: NO_INSETS,
      autofit: 'shrink' as const,
      fontScale: 0.625,
    }
    const out = layoutText({ body, boxWidthPx: 800, boxHeightPx: 400, metrics, vp })
    expect(out.fontScale).toBeCloseTo(0.625, 3)
    // 20pt × 0.625 = 12.5pt → PPT quantizes autofit sizes to whole points (13pt = 17.33px)
    expect(out.lines[0]!.runs[0]!.fontSizePx).toBeCloseTo(13 * (96 / 72), 1)
  })

  it('stored scale renders as-is; refitAutofit (edit flow) bisects downward below it', () => {
    const body = {
      paragraphs: Array.from({ length: 20 }, () => ({
        runs: [{ text: '很长的一行文字内容', fontSize: 20 }],
      })) as Paragraph[],
      insets: NO_INSETS,
      autofit: 'shrink' as const,
      fontScale: 0.8,
    }
    // Probe-measured: PowerPoint renders the cached ratio as-is on open and overflows
    const plain = layoutText({ body, boxWidthPx: 400, boxHeightPx: 120, metrics, vp })
    expect(plain.fontScale).toBe(0.8)
    const refit = layoutText({
      body,
      boxWidthPx: 400,
      boxHeightPx: 120,
      metrics,
      vp,
      refitAutofit: true,
    })
    expect(refit.fontScale).toBeLessThan(0.8)
  })

  it('lnSpcReduction compresses line spacing (fixed lineExact unaffected)', () => {
    const mk = (red?: number) =>
      layoutText({
        body: {
          paragraphs: [{ runs: [{ text: '甲\n乙\n丙', fontSize: 20 }] }] as Paragraph[],
          insets: NO_INSETS,
          autofit: 'shrink' as const,
          fontScale: 1,
          ...(red != null ? { lnSpcReduction: red } : {}),
        },
        boxWidthPx: 800,
        boxHeightPx: 400,
        metrics,
        vp,
      })
    const plain = mk()
    const reduced = mk(0.2)
    expect(reduced.contentHeight).toBeCloseTo(plain.contentHeight * 0.8, 1)
  })
})

describe('edit-mode vertical metrics: line/paragraph spacing derived back from layout lines onto paragraph divs', () => {
  it('line-height = layout line height (px), paragraph margin-top = space before/after', () => {
    const paras: Paragraph[] = [
      { runs: [{ text: 'first', fontSize: 20 }], spaceAfter: 6 },
      { runs: [{ text: 'second', fontSize: 20 }], lineHeight: 150, spaceBefore: 12 },
    ]
    const out = layout(paras)
    const div = document.createElement('div')
    document.body.appendChild(div)
    populateEditorDom(div, out.lines)
    const [p1, p2] = [...div.children] as HTMLElement[]
    expect(parseFloat(p1!.style.lineHeight)).toBeCloseTo(out.lines[0]!.height, 1)
    expect(parseFloat(p2!.style.lineHeight)).toBeCloseTo(out.lines[1]!.height, 1)
    expect(parseFloat(p2!.style.lineHeight)).toBeGreaterThan(parseFloat(p1!.style.lineHeight) * 1.4)
    // Second paragraph's margin-top = spcAft(6pt) + spcBef(12pt) = 18pt -> 24px
    expect(parseFloat(p2!.style.marginTop)).toBeCloseTo(
      out.lines[1]!.top - out.lines[0]!.top - out.lines[0]!.height,
      1,
    )
    expect(parseFloat(p2!.style.marginTop)).toBeCloseTo(24, 0)
    expect(p1!.style.marginTop).toBe('')
    div.remove()
  })

  it('first paragraph spcBef is dropped (PowerPoint ignores it at the frame top)', () => {
    const paras: Paragraph[] = [{ runs: [{ text: 'x', fontSize: 20 }], spaceBefore: 9 }]
    const out = layout(paras)
    const div = document.createElement('div')
    document.body.appendChild(div)
    populateEditorDom(div, out.lines)
    expect((div.firstElementChild as HTMLElement).style.marginTop || '0').toBe('0')
    expect(out.lines[0]!.top).toBe(0)
    div.remove()
  })

  it('dy baked into line top by middle anchor is excluded, not miscounted as first-paragraph spacing', () => {
    const body = {
      paragraphs: [{ runs: [{ text: 'x', fontSize: 20 }] }] as Paragraph[],
      insets: NO_INSETS,
      anchor: 'middle' as const,
    }
    const out = layoutText({ body, boxWidthPx: 800, boxHeightPx: 400, metrics, vp })
    const dy = (400 - out.contentHeight) / 2
    expect(out.lines[0]!.top).toBeCloseTo(dy, 1) // precondition: the engine does bake dy into top
    const div = document.createElement('div')
    document.body.appendChild(div)
    populateEditorDom(div, out.lines, dy)
    expect((div.firstElementChild as HTMLElement).style.marginTop).toBe('')
    div.remove()
  })

  it('lnSpcReduction compression is reflected in line-height', () => {
    const mk = (red?: number) => {
      const body = {
        paragraphs: [{ runs: [{ text: '甲乙', fontSize: 20 }] }] as Paragraph[],
        insets: NO_INSETS,
        ...(red != null ? { autofit: 'shrink' as const, fontScale: 1, lnSpcReduction: red } : {}),
      }
      return layoutText({ body, boxWidthPx: 800, boxHeightPx: 400, metrics, vp })
    }
    const div = document.createElement('div')
    document.body.appendChild(div)
    populateEditorDom(div, mk(0.2).lines)
    const reduced = parseFloat((div.firstElementChild as HTMLElement).style.lineHeight)
    populateEditorDom(div, mk().lines)
    const plain = parseFloat((div.firstElementChild as HTMLElement).style.lineHeight)
    expect(reduced).toBeCloseTo(plain * 0.8, 1)
    div.remove()
  })
})

describe('soft line break <a:br/>: visible in edit mode + preserved on commit + written back on save', () => {
  // The parse layer rewrites <a:br/> as a sentinel run with text="\n"; the model looks like this
  const brParas: Paragraph[] = [
    {
      runs: [
        { text: '第一行', fontSize: 18, color: '#112233' },
        { text: '\n', fontSize: 18 },
        { text: '第二行', fontSize: 18, color: '#112233' },
      ],
    },
  ]

  it('layout → editor DOM → extraction: sentinel run round-trips (shown as a line break in edit mode)', () => {
    const out = roundTrip(brParas)
    expect(out).toHaveLength(1) // soft line breaks are no longer treated as paragraph splits
    expect(out[0]!.runs.map((r) => r.text)).toEqual(['第一行', '\n', '第二行'])
    expect(out[0]!.runs.map((r) => r.srcRun)).toEqual([0, 1, 2])
  })

  it('no-op commit takes the patch path: <a:br/> bytes preserved', () => {
    const XML =
      '<p:sp><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>' +
      '<a:p><a:r><a:rPr sz="1800" spc="-50"/><a:t>第一行</a:t></a:r>' +
      '<a:br/>' +
      '<a:r><a:rPr sz="1800"/><a:t>第二行</a:t></a:r></a:p></p:txBody></p:sp>'
    const div = document.createElement('div')
    document.body.appendChild(div)
    populateEditorDom(div, layout(brParas).lines)
    const edited = extractParagraphs(div, 1)
    div.remove()
    const el = {
      id: 'e1',
      type: 'text',
      text: { paragraphs: applyEditParagraphs(brParas, edited) },
    } as unknown as TextElement
    const out = patchTextElementXml(el, XML)
    expect(out).toContain('<a:br/>')
    expect(out).toContain('spc="-50"') // the patch path was hit (a rebuild would lose spc)
    expect(out).toContain('<a:t>第一行</a:t>')
    expect(out).toContain('<a:t>第二行</a:t>')
  })

  it('user-typed \\n (Shift+Enter) is split into sentinel runs on commit', () => {
    const paras: Paragraph[] = [{ runs: [{ text: '甲乙丙', fontSize: 18 }] }]
    const div = document.createElement('div')
    document.body.appendChild(div)
    populateEditorDom(div, layout(paras).lines)
    div.querySelector('span[data-src-run="0"]')!.textContent = '甲\n乙丙'
    const edited = extractParagraphs(div, 1)
    div.remove()
    expect(edited[0]!.runs.map((r) => r.text)).toEqual(['甲', '\n', '乙丙'])
  })

  it('rebuild path writes sentinel/embedded \\n back as <a:br/>', () => {
    expect(generateParagraphXml(brParas[0]!)).toContain('<a:br/>')
    expect(generateParagraphXml({ runs: [{ text: 'a\nb' }] })).toBe(
      '<a:p><a:r><a:rPr/><a:t>a</a:t></a:r><a:br/><a:r><a:rPr/><a:t>b</a:t></a:r></a:p>',
    )
  })
})

describe('applyEditParagraphs: font/underline fidelity markers', () => {
  const oldParas: Paragraph[] = [
    {
      runs: [
        {
          text: '混排',
          fontFamily: '微软雅黑',
          latinFont: 'Calibri',
          eaFont: '微软雅黑',
          underline: true,
          underlineStyle: 'dbl',
        },
      ],
    },
  ]

  it('font unchanged (display-name alias passed back): latin/ea markers preserved', () => {
    const out = applyEditParagraphs(oldParas, [
      { runs: [{ text: '改了字', srcRun: 0, fontFamily: 'Microsoft YaHei' }], srcPara: 0 },
    ])
    expect(out[0]!.runs[0]!.latinFont).toBe('Calibri')
    expect(out[0]!.runs[0]!.eaFont).toBe('微软雅黑')
  })

  it('font actually changed: markers cleared (new font written back)', () => {
    const out = applyEditParagraphs(oldParas, [
      { runs: [{ text: 'x', srcRun: 0, fontFamily: 'Arial' }], srcPara: 0 },
    ])
    expect(out[0]!.runs[0]!.latinFont).toBeUndefined()
    expect(out[0]!.runs[0]!.eaFont).toBeUndefined()
    expect(out[0]!.runs[0]!.fontFamily).toBe('Arial')
  })

  it('display stack head != model name and not in alias table (JP/KR/TC fonts): data-font returns the original name, markers preserved', () => {
    // The display stack head for the JP Hiragino Kaku Gothic name below is 'Hiragino Sans'; FONT_ALIAS has no such mapping
    const jpParas: Paragraph[] = [
      {
        runs: [
          {
            text: '日本語テキスト',
            fontSize: 18,
            fontFamily: 'ヒラギノ角ゴシック',
            latinFont: 'Calibri',
            eaFont: 'ヒラギノ角ゴシック',
          },
        ],
      },
    ]
    const out = roundTrip(jpParas)
    expect(out[0]!.runs[0]!.fontFamily).toBe('ヒラギノ角ゴシック')
    const applied = applyEditParagraphs(jpParas, out)
    expect(applied[0]!.runs[0]!.latinFont).toBe('Calibri')
    expect(applied[0]!.runs[0]!.eaFont).toBe('ヒラギノ角ゴシック')
  })

  it('font actually changed while editing: extraction returns the new font name (data-font does not hijack)', () => {
    const jpParas: Paragraph[] = [
      { runs: [{ text: 'テキスト', fontSize: 18, fontFamily: 'ヒラギノ角ゴシック' }] },
    ]
    const div = document.createElement('div')
    document.body.appendChild(div)
    populateEditorDom(div, layout(jpParas).lines)
    const span = div.querySelector('span[data-src-run="0"]') as HTMLElement
    span.style.fontFamily = 'Arial, sans-serif' // simulate applySelectionFontFamily output
    const out = extractParagraphs(div, 1)
    div.remove()
    expect(out[0]!.runs[0]!.fontFamily).toBe('Arial')
  })

  it('run without explicit font + bold in edit mode does not commit the layout Arial fallback', () => {
    // No fontFamily on the model run: layout falls back to DEFAULT_FONT 'Arial' for display only
    const paras: Paragraph[] = [{ runs: [{ text: '等线加粗测试 Bold' }] }]
    const div = document.createElement('div')
    document.body.appendChild(div)
    populateEditorDom(div, layout(paras).lines)
    // Simulate Chromium execCommand('bold') on select-all: contents wrapped in <b>
    const container = div.querySelector('span[data-src-run="0"]') as HTMLElement
    const b = document.createElement('b')
    while (container.firstChild) b.appendChild(container.firstChild)
    container.appendChild(b)
    const out = extractParagraphs(div, 1)
    div.remove()
    expect(out[0]!.runs[0]!.bold).toBe(true)
    expect(out[0]!.runs[0]!.fontFamily).toBeUndefined()
    const applied = applyEditParagraphs(paras, out)
    expect(applied[0]!.runs[0]!.fontFamily).toBeUndefined()
    expect(generateParagraphXml(applied[0]!)).not.toContain('Arial')
  })

  it('missing-font substitution (等线 displayed as Arial) still commits the model name', () => {
    const paras: Paragraph[] = [
      { runs: [{ text: '等线文字', fontFamily: '等线', latinFont: '等线', eaFont: '等线' }] },
    ]
    // Simulate a platform without DengXian: metrics substitutes every run's display font with Arial
    const subst = {
      metrics: (s: Parameters<typeof metrics.metrics>[0]) => metrics.metrics(s),
      measure: (t: string, s: Parameters<typeof metrics.metrics>[0]) => metrics.measure(t, s),
      displayFamily: () => 'Arial',
    }
    const laidOut = layoutText({
      body: { paragraphs: paras, insets: NO_INSETS },
      boxWidthPx: 800,
      boxHeightPx: 400,
      metrics: subst,
      vp,
    })
    expect(laidOut.lines[0]!.runs[0]!.fontFamily).toBe('Arial')
    expect(laidOut.lines[0]!.runs[0]!.srcFontFamily).toBe('等线')
    const div = document.createElement('div')
    document.body.appendChild(div)
    populateEditorDom(div, laidOut.lines)
    const container = div.querySelector('span[data-src-run="0"]') as HTMLElement
    const b = document.createElement('b')
    while (container.firstChild) b.appendChild(container.firstChild)
    container.appendChild(b)
    const out = extractParagraphs(div, 1)
    div.remove()
    expect(out[0]!.runs[0]!.bold).toBe(true)
    expect(out[0]!.runs[0]!.fontFamily).toBe('等线')
    // Unchanged font: latin/ea preservation markers survive, nothing rewritten as Arial
    const applied = applyEditParagraphs(paras, out)
    expect(applied[0]!.runs[0]!.latinFont).toBe('等线')
    expect(applied[0]!.runs[0]!.eaFont).toBe('等线')
  })

  it('underline keeps dbl; style cleared after removal', () => {
    const keep = applyEditParagraphs(oldParas, [
      { runs: [{ text: 'x', srcRun: 0, underline: true }], srcPara: 0 },
    ])
    expect(keep[0]!.runs[0]!.underlineStyle).toBe('dbl')
    const off = applyEditParagraphs(oldParas, [
      { runs: [{ text: 'x', srcRun: 0, underline: false }], srcPara: 0 },
    ])
    expect(off[0]!.runs[0]!.underline).toBe(false)
    expect(off[0]!.runs[0]!.underlineStyle).toBeUndefined()
  })
})

describe('vertical text (bodyPr vert): horizontal edit overlay round-trips losslessly', () => {
  const layoutVert = (paragraphs: Paragraph[], boxHeightPx: number) =>
    layoutText({
      body: { paragraphs, insets: NO_INSETS, vert: 'eaVert' },
      boxWidthPx: 800,
      boxHeightPx,
      metrics,
      vp,
    })

  it('eaVert per-character column layout → DOM → extraction: runs merge back intact, paragraph structure preserved', () => {
    const paras: Paragraph[] = [
      { runs: [{ text: '縦書きテキスト', fontSize: 18 }] },
      { runs: [{ text: '第二段 with latin', fontSize: 18 }] },
    ]
    const div = document.createElement('div')
    document.body.appendChild(div)
    // Short box forces over-height column wrap: continued column has paraStart=false; splitting still follows model paragraphs
    populateEditorDom(div, layoutVert(paras, 100).lines)
    const out = extractParagraphs(div, 1)
    div.remove()
    expect(out).toHaveLength(2)
    expect(out[0]!.runs).toHaveLength(1)
    expect(out[0]!.runs[0]!.text).toBe('縦書きテキスト')
    expect(out[0]!.runs[0]!.srcRun).toBe(0)
    expect(out[1]!.runs.map((r) => r.text).join('')).toBe('第二段 with latin')
  })

  it('soft break <a:br/> still round-trips as a \\n sentinel in vertical column layout', () => {
    const paras: Paragraph[] = [
      {
        runs: [
          { text: '上段', fontSize: 18 },
          { text: '\n', fontSize: 18 },
          { text: '下段', fontSize: 18 },
        ],
      },
    ]
    const div = document.createElement('div')
    document.body.appendChild(div)
    populateEditorDom(div, layoutVert(paras, 400).lines)
    const out = extractParagraphs(div, 1)
    div.remove()
    expect(out).toHaveLength(1)
    expect(out[0]!.runs.map((r) => r.text)).toEqual(['上段', '\n', '下段'])
  })
})

describe('per-paragraph format on the editing selection', () => {
  const HEADING_AND_BODY: Paragraph[] = [
    { runs: [{ text: '智能教务', fontSize: 16, bold: true }], pPrExplicit: {} },
    {
      runs: [{ text: '校历管理、招生分班', fontSize: 12 }],
      bullet: { type: 'char', char: '•' },
      marL: 228600,
      indent: -228600,
      pPrExplicit: { bullet: true, marL: true, indent: true },
    },
  ]

  function populate(paragraphs: Paragraph[]) {
    const div = document.createElement('div')
    document.body.appendChild(div)
    populateEditorDom(div, layout(paragraphs).lines)
    return div
  }

  it('populate marks the original bullet kind per paragraph (toggle-off reference)', () => {
    const div = populate(HEADING_AND_BODY)
    const blocks = div.querySelectorAll<HTMLElement>('[data-src-para]')
    expect(blocks[0]!.dataset.hadBullet).toBeUndefined()
    expect(blocks[1]!.dataset.hadBullet).toBe('char')
    div.remove()
  })

  it('applySelectionParagraphFormat marks only the selected paragraph; extraction carries it', () => {
    const div = populate(HEADING_AND_BODY)
    div.contentEditable = 'true'
    div.focus()
    const blocks = div.querySelectorAll<HTMLElement>('[data-src-para]')
    const sel = window.getSelection()!
    const range = document.createRange()
    range.selectNodeContents(blocks[1]!)
    sel.removeAllRanges()
    sel.addRange(range)
    expect(applySelectionParagraphFormat({ bullet: 'char', bulletChar: '○' })).toBe(true)

    const out = extractParagraphs(div, 1)
    expect(out[0]!.bullet).toBeUndefined()
    expect(out[1]!.bullet).toBe('char')
    expect(out[1]!.bulletChar).toBe('○')
    div.remove()
  })

  it('toggle-off: applying the current kind again turns the bullet off', () => {
    const div = populate(HEADING_AND_BODY)
    div.contentEditable = 'true'
    div.focus()
    const blocks = div.querySelectorAll<HTMLElement>('[data-src-para]')
    const sel = window.getSelection()!
    const range = document.createRange()
    range.selectNodeContents(blocks[1]!)
    sel.removeAllRanges()
    sel.addRange(range)
    expect(applySelectionParagraphFormat({ bullet: 'char' })).toBe(true)
    expect(blocks[1]!.dataset.bullet).toBe('none')
    div.remove()
  })

  it('unchanged round-trip carries no per-paragraph format (no spurious commits)', () => {
    const out = roundTrip(HEADING_AND_BODY)
    expect(out.every((p) => p.bullet === undefined && p.lineSpacingPct === undefined)).toBe(true)
  })

  it('collectParagraphFormatPatches maps marks to engine patches by paragraph index', () => {
    const out = collectParagraphFormatPatches([
      { runs: [{ text: 'a' }] },
      { runs: [{ text: 'b' }], bullet: 'char', bulletChar: '○', lineSpacingPct: 150 },
      { runs: [{ text: 'c' }], bullet: 'none', spaceAfterPt: 6 },
    ])
    expect(out).toEqual([
      { index: 1, patch: { bullet: 'char', bulletChar: '○', lineSpacingPct: 150 } },
      { index: 2, patch: { bullet: 'none', spaceAfterPt: 6 } },
    ])
  })

  it('numbering scheme / start number / picture source travel with the marks', () => {
    const img = { base64: 'AAAA', ext: 'png' }
    const out = collectParagraphFormatPatches([
      { runs: [{ text: 'a' }], bullet: 'number', numType: 'romanUcPeriod', startAt: 3 },
      { runs: [{ text: 'b' }], numType: 'alphaLcParenR' },
      { runs: [{ text: 'c' }], bullet: 'blip', bulletImage: img },
      // a char pick never carries a stale scheme
      { runs: [{ text: 'd' }], bullet: 'char', bulletChar: '★', numType: 'arabicPeriod' },
    ])
    expect(out).toEqual([
      { index: 0, patch: { bullet: 'number', numType: 'romanUcPeriod', startAt: 3 } },
      { index: 1, patch: { numType: 'alphaLcParenR' } },
      { index: 2, patch: { bullet: 'blip', bulletImage: img } },
      { index: 3, patch: { bullet: 'char', bulletChar: '★' } },
    ])
  })
})

describe('run hyperlinks: overlay round-trip + merge semantics', () => {
  it('linked run round-trips through the editor DOM as <a href>', () => {
    const out = roundTrip([
      {
        runs: [
          { text: 'see ' },
          { text: 'docs', hyperlink: 'https://d.dev/x', underline: true, underlineImplicit: true },
        ],
      },
    ])
    const runs = out[0]!.runs
    expect(runs.find((r) => r.text.includes('docs'))?.link).toEqual({
      kind: 'url',
      url: 'https://d.dev/x',
    })
    expect(runs.find((r) => r.text.includes('see'))?.link).toBeNull()
  })

  it('slide-jump encoding round-trips as a slide target', () => {
    const out = roundTrip([{ runs: [{ text: '附录', hyperlink: 'slide:41' }] }])
    expect(out[0]!.runs[0]!.link).toEqual({ kind: 'slide', slideIndex: 41 })
  })

  it('adding a link clears the stale rId so ensureRunLinkRels reallocates', () => {
    const oldParas: Paragraph[] = [{ runs: [{ text: 'plain' }] }]
    const out = applyEditParagraphs(oldParas, [
      {
        runs: [{ text: 'plain', srcRun: 0, link: { kind: 'url', url: 'https://n.dev' } }],
        srcPara: 0,
      },
    ])
    const r = out[0]!.runs[0]!
    expect(r.hyperlink).toBe('https://n.dev')
    expect(r.hyperlinkRId).toBeUndefined()
  })

  it('removing a link drops rId/action and the hlink-derived underline', () => {
    const oldParas: Paragraph[] = [
      {
        runs: [
          {
            text: 'linked',
            hyperlink: 'slide:3',
            hyperlinkRId: 'rId8',
            hyperlinkAction: 'ppaction://hlinksldjump',
            underline: true,
            underlineImplicit: true,
          },
        ],
      },
    ]
    const out = applyEditParagraphs(oldParas, [
      { runs: [{ text: 'linked', srcRun: 0, link: null, underline: true }], srcPara: 0 },
    ])
    const r = out[0]!.runs[0]!
    expect(r.hyperlink).toBeUndefined()
    expect(r.hyperlinkRId).toBeUndefined()
    expect(r.hyperlinkAction).toBeUndefined()
    expect(r.underline).toBe(false)
    expect(r.underlineImplicit).toBeUndefined()
  })

  it('retargeting a link keeps it and reallocates the relationship', () => {
    const oldParas: Paragraph[] = [
      { runs: [{ text: 'go', hyperlink: 'https://old.dev', hyperlinkRId: 'rId4' }] },
    ]
    const out = applyEditParagraphs(oldParas, [
      { runs: [{ text: 'go', srcRun: 0, link: { kind: 'slide', slideIndex: 2 } }], srcPara: 0 },
    ])
    const r = out[0]!.runs[0]!
    expect(r.hyperlink).toBe('slide:2')
    expect(r.hyperlinkRId).toBeUndefined()
  })

  it('an unresolvable rId (not representable in the DOM) survives a commit reporting no link', () => {
    const oldParas: Paragraph[] = [{ runs: [{ text: 'x', hyperlinkRId: 'rId9' }] }]
    const out = applyEditParagraphs(oldParas, [
      { runs: [{ text: 'x edited', srcRun: 0, link: null }], srcPara: 0 },
    ])
    expect(out[0]!.runs[0]!.hyperlinkRId).toBe('rId9')
  })
})

describe('vertical text editing (bodyPr vert)', () => {
  const vertLayout = (paragraphs: Paragraph[]) =>
    layoutText({
      body: { paragraphs, insets: NO_INSETS, vert: 'vert' },
      boxWidthPx: 96,
      boxHeightPx: 104,
      metrics,
      vp,
    })

  it('column fragments round-trip back to the source paragraph text', () => {
    const div = document.createElement('div')
    document.body.appendChild(div)
    const text = '上建设潇洒历史'
    const lines = vertLayout([{ runs: [{ text }] }]).lines
    expect(lines.length).toBeGreaterThan(1) // the narrow box splits the paragraph into columns
    populateEditorDom(div, lines, 0, undefined, true)
    // One DOM paragraph per source paragraph, not one per layout column
    expect(div.children.length).toBe(1)
    const out = extractParagraphs(div, 1)
    expect(out.map((p) => p.runs.map((r) => r.text).join('')).join('\n')).toBe(text)
    div.remove()
  })

  it('eaVert cells carry the engine pitch as letter-spacing (CSS advances 1em, the canvas by the line box)', () => {
    // CJK-like face: ascent+descent = 1.2em, so each upright cell must gain 0.2em after it;
    // its ink drops by ascent − 0.88em (the canvas draws at the cell baseline)
    const cjkMetrics: typeof metrics = Object.assign(Object.create(metrics), {
      metrics: (st: { fontSizePx: number }) => ({
        ascent: st.fontSizePx * 1.0,
        descent: st.fontSizePx * 0.2,
        lineHeight: st.fontSizePx * 1.2,
      }),
    })
    const lines = layoutText({
      body: {
        paragraphs: [{ runs: [{ text: '\u5149\u74f6\u9152 2024', fontSize: 30 }] }],
        insets: NO_INSETS,
        vert: 'eaVert',
      },
      boxWidthPx: 400,
      boxHeightPx: 400,
      metrics: cjkMetrics,
      vp,
    }).lines
    const div = document.createElement('div')
    document.body.appendChild(div)
    populateEditorDom(div, lines, 0, undefined, true)
    const frags = [...div.querySelectorAll<HTMLElement>('[data-layout-fragment]')]
    const px = lines[0]!.runs[0]!.fontSizePx
    const cjk = frags.filter((f) => /[\u4e00-\u9fff]/.test(f.textContent ?? ''))
    expect(cjk).toHaveLength(3)
    for (const f of cjk) {
      expect(parseFloat(f.style.letterSpacing)).toBeCloseTo(px * 0.2, 3)
      expect(f.style.position).toBe('relative')
      expect(parseFloat(f.style.top)).toBeCloseTo(px * 0.12, 3)
    }
    // the rotated Latin word advances by its own width on both sides: no spacing, no drop
    const latin = frags.find((f) => f.textContent === '2024')!
    expect(latin.style.letterSpacing).toBe('')
    expect(latin.style.top).toBe('')
    // mixed sizes in one column: each cell's pitch is its own line box, not the baseline delta
    populateEditorDom(
      div,
      layoutText({
        body: {
          paragraphs: [
            {
              runs: [
                { text: '\u5149', fontSize: 30 },
                { text: '\u74f6\u9152', fontSize: 15 },
              ],
            },
          ],
          insets: NO_INSETS,
          vert: 'eaVert',
        },
        boxWidthPx: 400,
        boxHeightPx: 400,
        metrics: cjkMetrics,
        vp,
      }).lines,
      0,
      undefined,
      true,
    )
    const mixed = [...div.querySelectorAll<HTMLElement>('[data-layout-fragment]')].map((f) =>
      parseFloat(f.style.letterSpacing),
    )
    expect(mixed[0]).toBeCloseTo(px * 0.2, 3)
    expect(mixed[1]).toBeCloseTo((px / 2) * 0.2, 3)
    expect(mixed[2]).toBeCloseTo((px / 2) * 0.2, 3)
    // the horizontal editor never gets the synthetic spacing
    populateEditorDom(div, layout([{ runs: [{ text: '\u5149\u74f6\u9152', fontSize: 30 }] }]).lines)
    expect(
      [...div.querySelectorAll<HTMLElement>('[data-layout-fragment]')].every(
        (f) => f.style.letterSpacing === '',
      ),
    ).toBe(true)
    div.remove()
  })

  it('skips horizontal-flow metric baking (line-height, gaps, fixed advances)', () => {
    const div = document.createElement('div')
    document.body.appendChild(div)
    populateEditorDom(
      div,
      vertLayout([{ runs: [{ text: '上建设潇洒历史' }] }]).lines,
      0,
      undefined,
      true,
    )
    const p = div.firstElementChild as HTMLElement
    expect(p.style.lineHeight).toBe('')
    expect(p.style.marginTop).toBe('')
    const fragments = [...div.querySelectorAll<HTMLElement>('[data-layout-fragment]')]
    expect(fragments.length).toBeGreaterThan(0)
    expect(fragments.every((f) => f.style.width === '' && f.style.display === '')).toBe(true)
    div.remove()
  })
})

describe('paragraph direction rtl: overlay marks + patch collection', () => {
  it('populateEditorDom sets explicit dir only when the effective base disagrees with inference', () => {
    const div = document.createElement('div')
    document.body.appendChild(div)
    populateEditorDom(
      div,
      layout([
        { runs: [{ text: 'plain latin' }] }, // inferred LTR, effective LTR
        { runs: [{ text: 'forced rtl' }], rtl: true }, // inferred LTR, explicit RTL base
        { runs: [{ text: 'שלום' }], rtl: false }, // inferred RTL, explicit LTR base
      ]).lines,
    )
    const blocks = Array.from(div.children) as HTMLElement[]
    expect(blocks.map((b) => b.getAttribute('dir'))).toEqual(['auto', 'rtl', 'ltr'])
    div.remove()
  })

  it('untoggled paragraphs commit no rtl; a data-rtl mark reaches the format patch', () => {
    const clean = roundTrip([{ runs: [{ text: 'hello' }] }, { runs: [{ text: 'שלום' }] }])
    expect(clean.every((p) => p.rtl === undefined)).toBe(true)
    expect(collectParagraphFormatPatches(clean)).toEqual([])

    const div = document.createElement('div')
    document.body.appendChild(div)
    populateEditorDom(div, layout([{ runs: [{ text: 'a' }] }, { runs: [{ text: 'b' }] }]).lines)
    const second = div.children[1] as HTMLElement
    second.dataset.rtl = '1'
    second.dir = 'rtl'
    const out = extractParagraphs(div, 1)
    div.remove()
    expect(out[0]!.rtl).toBeUndefined()
    expect(out[1]!.rtl).toBe(true)
    expect(collectParagraphFormatPatches(out)).toEqual([{ index: 1, patch: { rtl: true } }])
  })
})

describe('bullets of right-to-left paragraphs while editing (genoffice#3520)', () => {
  const ARABIC = '\u0645\u0631\u062d\u0628\u0627 \u0628\u0627\u0644\u0639\u0627\u0644\u0645'
  const BOX_W = 800
  const item = (o: Partial<Paragraph> = {}): Paragraph => ({
    runs: [{ text: ARABIC, fontSize: 18 }],
    bullet: { type: 'char', char: '\u2022' },
    marL: 342900,
    indent: -342900,
    ...o,
  })

  function edit(paragraphs: Paragraph[]) {
    const { lines } = layout(paragraphs, BOX_W)
    const div = document.createElement('div')
    document.body.appendChild(div)
    populateEditorDom(div, lines, 0, BOX_W)
    const starts = lines.filter((l) => l.paraStart !== false)
    const blocks = Array.from(div.children) as HTMLElement[]
    return { div, blocks, starts }
  }

  /** Where the editor puts the bullet box and the text, from the paragraph's start edge (px) */
  const placed = (p: HTMLElement) => {
    const marL = parseFloat(p.style.marginInlineStart) || 0
    const hang = parseFloat(p.style.getPropertyValue('--bullet-hang'))
    const width = parseFloat(p.style.getPropertyValue('--bullet-w'))
    return { bullet: marL - hang, text: marL - hang + width }
  }

  /** The same two distances as the canvas lays the first line out */
  const drawn = (line: ReturnType<typeof layout>['lines'][number], rtl: boolean) => {
    const bullet = line.runs.find((r) => r.isBullet)!
    const text = line.runs.filter((r) => !r.isBullet)
    if (!rtl) return { bullet: bullet.x, text: Math.min(...text.map((r) => r.x)) }
    return {
      bullet: BOX_W - (bullet.x + bullet.widthPx),
      text: BOX_W - Math.max(...text.map((r) => r.x + r.widthPx)),
    }
  }

  const expectPlacedAsDrawn = (p: HTMLElement, line: Parameters<typeof drawn>[0], rtl: boolean) => {
    const a = placed(p)
    const b = drawn(line, rtl)
    expect(a.bullet).toBeCloseTo(b.bullet, 3)
    expect(a.text).toBeCloseTo(b.text, 3)
  }

  it('a bulleted Arabic paragraph shows its bullet, hanging from the right as on the canvas', () => {
    const { div, blocks, starts } = edit([item()])
    const p = blocks[0]!
    expect(starts[0]!.rtl).toBe(true)
    expect(p.dataset.bulletText).toBe('\u2022')
    expect(p.style.marginInlineStart).toBe('36px')
    expect(p.style.marginLeft).toBe('')
    expectPlacedAsDrawn(p, starts[0]!, true)
    // the bullet sits right of the text
    expect(drawn(starts[0]!, true).bullet).toBeLessThan(drawn(starts[0]!, true).text)
    div.remove()
  })

  it('numbered Arabic paragraphs show their numbers, also one wider than its hanging indent', () => {
    const numbered = { bullet: { type: 'number' as const } }
    const tight = { ...numbered, marL: 95250, indent: -95250 }
    const { div, blocks, starts } = edit([item(numbered), item(numbered), item(tight)])
    expect(blocks.map((b) => b.dataset.bulletText)).toEqual(['1.', '2.', '3.'])
    blocks.forEach((p, i) => expectPlacedAsDrawn(p, starts[i]!, true))
    const wide = starts[2]!.runs.find((r) => r.isBullet)!
    expect(parseFloat(blocks[2]!.style.getPropertyValue('--bullet-w'))).toBeCloseTo(wide.widthPx, 3)
    div.remove()
  })

  it('a box with both directions places each paragraph by its own', () => {
    const latin = { runs: [{ text: 'Left to right', fontSize: 18 }] }
    const { div, blocks, starts } = edit([item(latin), item(), item({ ...latin, rtl: true })])
    expect(blocks.map((b) => b.getAttribute('dir'))).toEqual(['auto', 'auto', 'rtl'])
    expect(blocks.map((b) => b.dataset.bulletText)).toEqual(['\u2022', '\u2022', '\u2022'])
    expectPlacedAsDrawn(blocks[0]!, starts[0]!, false)
    expectPlacedAsDrawn(blocks[1]!, starts[1]!, true)
    expectPlacedAsDrawn(blocks[2]!, starts[2]!, true)
    div.remove()
  })

  it('an Arabic paragraph without a bullet keeps its margin on the right', () => {
    const { div, blocks } = edit([item({ bullet: { type: 'none' }, indent: 0 })])
    expect(blocks[0]!.style.marginInlineStart).toBe('36px')
    expect(blocks[0]!.style.marginLeft).toBe('')
    expect(blocks[0]!.dataset.bulletText).toBeUndefined()
    div.remove()
  })

  it('a bullet turned on while editing an Arabic paragraph is indented from the right', () => {
    const { div, blocks } = edit([{ runs: [{ text: ARABIC, fontSize: 18 }] }])
    div.contentEditable = 'true'
    div.focus()
    const range = document.createRange()
    range.selectNodeContents(blocks[0]!)
    const sel = window.getSelection()!
    sel.removeAllRanges()
    sel.addRange(range)
    expect(applySelectionParagraphFormat({ bullet: 'char' })).toBe(true)
    expect(blocks[0]!.dataset.bulletText).toBe('\u2022')
    expect(blocks[0]!.style.marginInlineStart).toBe('22.5px')
    expect(blocks[0]!.style.marginLeft).toBe('')
    div.remove()
  })
})

describe('casing, spacing, decoration styles, offset and Asian face through the editor', () => {
  const HEAD =
    '<p:sp><p:nvSpPr><p:cNvPr id="5" name="T"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>' +
    '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="9144000" cy="1000000"/></a:xfrm></p:spPr>' +
    '<p:txBody><a:bodyPr wrap="square" lIns="0" tIns="0" rIns="0" bIns="0"/><a:lstStyle/><a:p>'
  const TAIL = '</a:p></p:txBody></p:sp>'
  const CAPS =
    '<a:r><a:rPr lang="en-US" sz="2000" cap="small" spc="300"/><a:t>small Caps here</a:t></a:r>'
  const WAVY =
    '<a:r><a:rPr lang="en-US" sz="2000" u="wavy" strike="dblStrike"><a:uFill><a:solidFill>' +
    '<a:srgbClr val="FF0000"/></a:solidFill></a:uFill></a:rPr><a:t> wavy</a:t></a:r>'
  const RAISED =
    '<a:r><a:rPr lang="en-US" sz="2000" baseline="40000"><a:latin typeface="Arial"/>' +
    '<a:ea typeface="SimSun"/></a:rPr><a:t>x\u4e2d</a:t></a:r>'
  const PLAIN = '<a:r><a:rPr lang="en-US" sz="2000"/><a:t> plain words</a:t></a:r>'
  const ORIGINAL = HEAD + CAPS + WAVY + RAISED + PLAIN + TAIL
  // as parse leaves a run that states no weight, slant or colour of its own
  const INHERITED = {
    bold: false,
    boldImplicit: true,
    italic: false,
    italicImplicit: true,
    color: '#000000',
    colorFollowsTheme: true,
    colorInherited: true,
    fontSize: 20,
  }
  const model = (): Paragraph[] => [
    {
      runs: [
        {
          ...INHERITED,
          text: 'small Caps here',
          cap: 'small',
          capExplicit: 'small',
          letterSpacing: 3,
        },
        {
          ...INHERITED,
          text: ' wavy',
          underline: true,
          underlineStyle: 'wavy',
          underlineColor: '#FF0000',
          strike: true,
          strikeStyle: 'dblStrike',
        },
        {
          ...INHERITED,
          text: 'x\u4e2d',
          baseline: 40,
          fontFamily: 'SimSun',
          latinFamily: 'Arial',
          latinFont: 'Arial',
          eaFont: 'SimSun',
        },
        { ...INHERITED, text: ' plain words' },
      ],
    },
  ]

  /** One edit session: open on the paragraphs, change the DOM, commit, and patch the file text. */
  function edit(paras: Paragraph[], xml: string, mutate?: (div: HTMLElement) => void) {
    const div = document.createElement('div')
    div.setAttribute('contenteditable', 'true')
    document.body.appendChild(div)
    populateEditorDom(div, layout(paras).lines)
    mutate?.(div)
    const edited = extractParagraphs(div, 1)
    div.remove()
    const next = applyEditParagraphs(paras, edited)
    const el = { id: 'e1', type: 'text', text: { paragraphs: next } } as unknown as TextElement
    return { paras: next, xml: patchTextElementXml(el, xml), edited }
  }

  /** Select `word` inside the text of source run `src` and set marks on it. */
  function mark(div: HTMLElement, src: number, word: string, marks: RunMarks) {
    const walker = document.createTreeWalker(div, NodeFilter.SHOW_TEXT)
    const texts: Text[] = []
    for (let n = walker.nextNode(); n; n = walker.nextNode())
      if (n.parentElement?.closest(`[data-src-run="${src}"]`)) texts.push(n as Text)
    const whole = texts.map((t) => t.data).join('')
    const from = whole.indexOf(word)
    expect(from).toBeGreaterThanOrEqual(0)
    const at = (offset: number, end: boolean): [Text, number] => {
      let seen = 0
      for (const t of texts) {
        if (offset < seen + t.data.length || (end && offset === seen + t.data.length))
          return [t, offset - seen]
        seen += t.data.length
      }
      throw new Error('offset past the run')
    }
    const range = document.createRange()
    range.setStart(...at(from, false))
    range.setEnd(...at(from + word.length, true))
    const sel = window.getSelection()!
    sel.removeAllRanges()
    sel.addRange(range)
    const shown = selectionRunMarks()
    expect(applySelectionRunMarks(marks)).toBe(true)
    return shown
  }

  it('two commits that change nothing leave every byte', () => {
    const first = edit(model(), ORIGINAL)
    expect(first.xml).toBe(ORIGINAL)
    const second = edit(first.paras, first.xml)
    expect(second.xml).toBe(ORIGINAL)
  })

  it('a cased run is edited in the letters the file holds, at the size the file holds', () => {
    const div = document.createElement('div')
    document.body.appendChild(div)
    populateEditorDom(div, layout(model()).lines)
    const caps = div.querySelector<HTMLElement>('[data-src-run="0"]')!
    expect(caps.textContent).toBe('small Caps here')
    // the run opens on a lowercase stretch, which is laid out reduced
    expect(parseFloat(caps.style.fontSize)).toBeCloseTo((20 * 96) / 72, 3)
    div.remove()
    expect(edit(model(), ORIGINAL).edited[0]!.runs[0]).toMatchObject({
      text: 'small Caps here',
      fontSize: 20,
      cap: 'small',
      letterSpacing: 3,
    })
  })

  it('typing into each run twice keeps its casing, spacing, lines, offset and faces', () => {
    const type = (div: HTMLElement) => {
      for (const src of [0, 1, 2]) {
        const last = [
          ...div.querySelectorAll(`[data-src-run="${src}"] [data-layout-fragment]`),
        ].pop()!
        last.textContent += 'q'
      }
    }
    const first = edit(model(), ORIGINAL, type)
    const second = edit(first.paras, first.xml, type)
    expect(second.xml).toBe(
      HEAD +
        CAPS.replace('here<', 'hereqq<') +
        WAVY.replace('wavy<', 'wavyqq<') +
        RAISED.replace('\u4e2d<', '\u4e2dqq<') +
        PLAIN +
        TAIL,
    )
  })

  it('small caps and spacing set on a selection make a run of their own', () => {
    const out = edit(model(), ORIGINAL, (div) => {
      const shown = mark(div, 3, 'plain', { cap: 'small', letterSpacingPt: 2 })
      expect(shown).toMatchObject({ cap: 'none', letterSpacingPt: 0 })
      expect(selectionRunMarks()).toMatchObject({ cap: 'small', letterSpacingPt: 2 })
    })
    expect(out.edited[0]!.runs.slice(3).map((r) => [r.text, r.cap, r.letterSpacing])).toEqual([
      [' ', undefined, undefined],
      ['plain', 'small', 2],
      [' words', undefined, undefined],
    ])
    expect(out.xml).toContain('cap="small" spc="200"')
    expect(out.xml).toContain('<a:t>plain</a:t>')
    // a run was split, so the paragraph is rebuilt: the other runs come out with what they had
    const bare = (run: string) => run.replace(' lang="en-US"', '')
    expect(out.xml).toContain(bare(CAPS) + bare(WAVY) + bare(RAISED))
    // and the marks hold through the next edit
    const again = edit(out.paras, out.xml)
    expect(again.xml).toBe(out.xml)
  })

  it('a proofing language and the no-proofing flag set on a selection make a run of their own', () => {
    const out = edit(model(), ORIGINAL, (div) => {
      const shown = mark(div, 3, 'plain', { lang: 'fr-FR', noProof: true })
      expect(shown).toMatchObject({ lang: '', noProof: false })
      expect(selectionRunMarks()).toMatchObject({ lang: 'fr-FR', noProof: true })
      expect(div.querySelector<HTMLElement>('[data-lang="fr-FR"]')!.dataset.noProof).toBe('1')
    })
    expect(out.edited[0]!.runs.slice(3).map((r) => [r.text, r.lang, r.noProof])).toEqual([
      [' ', undefined, undefined],
      ['plain', 'fr-FR', true],
      [' words', undefined, undefined],
    ])
    expect(out.xml).toContain('<a:rPr lang="fr-FR" noProof="1" sz="2000"/><a:t>plain</a:t>')
    const marked = out.paras[0]!.runs.find((r) => r.text === 'plain')!
    expect(marked).toMatchObject({ lang: 'fr-FR', noProof: true, eaLang: 'none' })
    // the marks hold through the next edit, and proofing can be turned back on
    const again = edit(out.paras, out.xml)
    expect(again.xml).toBe(out.xml)
    const back = edit(out.paras, out.xml, (div) => mark(div, 4, 'plain', { noProof: false }))
    expect(back.xml).toContain('<a:rPr lang="fr-FR" noProof="0" sz="2000"/><a:t>plain</a:t>')
  })

  it('casing taken off part of a cased run leaves the rest cased', () => {
    const out = edit(model(), ORIGINAL, (div) => mark(div, 0, 'Caps', { cap: 'none' }))
    const runs = out.paras[0]!.runs
    expect(runs.slice(0, 3).map((r) => [r.text, r.cap ?? 'none'])).toEqual([
      ['small ', 'small'],
      ['Caps', 'none'],
      [' here', 'small'],
    ])
    expect(out.xml).toContain('cap="none"')
  })

  it('an underline style with a colour and a double strikethrough set on a selection', () => {
    const out = edit(model(), ORIGINAL, (div) =>
      mark(div, 3, 'words', {
        underlineStyle: 'dotted',
        underlineColor: '#00AA00',
        strikeStyle: 'dblStrike',
      }),
    )
    const run = out.paras[0]!.runs.find((r) => r.text === 'words')!
    expect(run).toMatchObject({
      underline: true,
      underlineStyle: 'dotted',
      underlineColor: '#00AA00',
      strike: true,
      strikeStyle: 'dblStrike',
    })
    expect(out.xml).toMatch(
      /u="dotted" strike="dblStrike"[^>]*><a:uFill><a:solidFill><a:srgbClr val="00AA00"\/><\/a:solidFill><\/a:uFill><\/a:rPr><a:t>words</,
    )
    expect(edit(out.paras, out.xml).xml).toBe(out.xml)
  })

  it('an underline colour set back to the text colour drops a:uFill and keeps the style', () => {
    const out = edit(model(), ORIGINAL, (div) => {
      expect(mark(div, 1, ' wavy', { underlineColor: '' })).toMatchObject({
        underlineStyle: 'wavy',
        underlineColor: '#FF0000',
        strikeStyle: 'dblStrike',
      })
    })
    expect(out.xml).not.toContain('<a:uFill>')
    expect(out.xml).toContain('u="wavy"')
  })

  it('an offset and an Asian face set on a selection are written as stated', () => {
    const out = edit(model(), ORIGINAL, (div) => {
      expect(mark(div, 3, 'plain', { baselinePct: 55, eaFont: 'KaiTi' })).toMatchObject({
        baselinePct: 0,
        eaFont: '',
      })
      // shown reduced by the stylesheet, so no size is read back
      expect(div.querySelector<HTMLElement>('[data-baseline="55"]')!.style.fontSize).toBe('')
    })
    const run = out.paras[0]!.runs.find((r) => r.text === 'plain')!
    expect(run).toMatchObject({ baseline: 55, eaFont: 'KaiTi', fontSize: 20 })
    expect(out.xml).toMatch(/baseline="55000"[^>]*><a:ea typeface="KaiTi"\/><\/a:rPr><a:t>plain</)
    expect(edit(out.paras, out.xml).xml).toBe(out.xml)
    // the offset the file had is kept where it was not touched, and can be taken off
    const flat = edit(model(), ORIGINAL, (div) => mark(div, 2, 'x', { baselinePct: 0 }))
    expect(flat.paras[0]!.runs.map((r) => [r.text, r.baseline ?? 0]).slice(2, 4)).toEqual([
      ['x', 0],
      ['\u4e2d', 40],
    ])
  })
  it('an outlined run keeps its outline through typing, and both halves keep it when it is split', () => {
    const OUTLINED =
      '<a:r><a:rPr lang="en-US" sz="2000"><a:ln w="19050"><a:solidFill><a:srgbClr val="0000FF"/>' +
      '</a:solidFill></a:ln></a:rPr><a:t>outlined words</a:t></a:r>'
    const xml = HEAD + OUTLINED + TAIL
    const paras = (): Paragraph[] => [
      {
        runs: [
          { ...INHERITED, text: 'outlined words', outline: { color: '#0000FF', widthEmu: 19050 } },
        ],
      },
    ]
    const type = (div: HTMLElement) => {
      const last = [...div.querySelectorAll('[data-src-run="0"] [data-layout-fragment]')].pop()!
      last.textContent += 'q'
    }
    const first = edit(paras(), xml, type)
    const second = edit(first.paras, first.xml, type)
    expect(second.xml).toBe(HEAD + OUTLINED.replace('words<', 'wordsqq<') + TAIL)

    const split = edit(paras(), xml, (div) => void mark(div, 0, 'words', { cap: 'all' }))
    expect(split.paras[0]!.runs.map((r) => r.outline)).toEqual([
      { color: '#0000FF', widthEmu: 19050 },
      { color: '#0000FF', widthEmu: 19050 },
    ])
    expect(split.xml.match(/<a:ln w="19050">/g)).toHaveLength(2)
  })
})

describe('Format > Paragraph while typing: the paragraphs under the caret', () => {
  const paras = (): Paragraph[] => [
    { runs: [{ text: 'first', fontSize: 18 }], marL: 457200, indent: -228600 },
    { runs: [{ text: 'second', fontSize: 18 }], marL: 914400 },
  ]

  it('opens with the caret paragraph, and a first-line indent set there lands only there', () => {
    const lines = layout(paras()).lines
    const div = document.createElement('div')
    div.setAttribute('contenteditable', 'true')
    document.body.appendChild(div)
    populateEditorDom(div, lines)
    const second = div.querySelectorAll<HTMLElement>('[data-src-para]')[1]!
    const range = document.createRange()
    range.selectNodeContents(second)
    range.collapse(false)
    const sel = window.getSelection()!
    sel.removeAllRanges()
    sel.addRange(range)
    expect(selectionSourceParagraphs()).toEqual([1])

    const ctx = {
      editing: { sourceId: 'a' },
      editingCell: null,
      selectedIds: ['a'],
      findNodeCtx: () => ({ node: { sourceId: 'a', type: 'shape', text: { lines } } }),
    } as unknown as ActionCtx
    const initial = readParagraphValues(ctx, 'left')
    // the two paragraphs differ, the one being typed in does not
    expect(initial).toMatchObject({ beforeTextEmu: 914400, special: 'none', byEmu: 0 })

    const patch = paragraphDialogPatch(initial, { ...initial, special: 'firstLine', byEmu: 457200 })
    expect(patch).toEqual(indentToFile(914400, 'firstLine', 457200))
    expect(applySelectionParagraphFormat(patch)).toBe(true)
    const edited = extractParagraphs(div, 1)
    div.remove()
    expect(collectParagraphFormatPatches(edited)).toEqual([
      { index: 1, patch: { marLEmu: 914400, indentEmu: 457200 } },
    ])
  })

  it('a selection across paragraphs that differ still opens blank where they differ', () => {
    const lines = layout(paras()).lines
    const div = document.createElement('div')
    div.setAttribute('contenteditable', 'true')
    document.body.appendChild(div)
    populateEditorDom(div, lines)
    const range = document.createRange()
    range.selectNodeContents(div)
    const sel = window.getSelection()!
    sel.removeAllRanges()
    sel.addRange(range)
    expect(selectionSourceParagraphs()).toEqual([0, 1])
    const ctx = {
      editing: { sourceId: 'a' },
      editingCell: null,
      selectedIds: ['a'],
      findNodeCtx: () => ({ node: { sourceId: 'a', type: 'shape', text: { lines } } }),
    } as unknown as ActionCtx
    expect(readParagraphValues(ctx, 'left')).toMatchObject({ beforeTextEmu: null, special: '' })
    div.remove()
  })
})
