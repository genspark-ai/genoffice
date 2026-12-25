import { Editor } from '@tiptap/core'
import { DOMSerializer } from '@tiptap/pm/model'
import { describe, expect, it } from 'vitest'
import type { TextboxDisplay } from '@genoffice/docx-engine'
import { renderTextboxSpec } from '../src/renderer/editor/protected-render'
import { scriptSizeSegmentsOf, textboxEditorExtensions } from '../src/renderer/editor/extensions'
import {
  inlineSegments,
  scriptSizeSegments,
  withScriptSizes,
} from '../src/renderer/text-layout/inline-segments'
import {
  scriptFaceSizeEm,
  scriptSizeDecl,
  scriptSizeRanges,
} from '../src/renderer/text-layout/font-rules'

const renderSpec = (spec: unknown): HTMLElement =>
  DOMSerializer.renderSpec(document, spec as never).dom as HTMLElement

const SONG = String.fromCharCode(0x5b8b, 0x4f53)
const HAMMER = String.fromCharCode(0x9524)
const TNR = 'Times New Roman'
// 0.5em glyph inside a run at two thirds
const HALF = 'font-size:0.75em'

describe('size of raised and lowered glyphs (Word probe 2026-12-23)', () => {
  it('is half an em in the SimSun-class faces and two thirds elsewhere', () => {
    for (const face of [SONG, 'SimSun', 'NSimSun', 'SimHei', 'KaiTi', 'FangSong', 'DengXian'])
      expect(scriptFaceSizeEm(face)).toBe(0.5)
    for (const face of [TNR, 'Calibri', 'Microsoft YaHei', null])
      expect(scriptFaceSizeEm(face)).toBeCloseTo(2 / 3)
  })

  it('goes by the slot face that draws each character', () => {
    const mixed = `${HAMMER}2a${HAMMER}`
    expect(scriptSizeRanges(mixed, { ascii: TNR, eastAsia: SONG })).toEqual([
      { from: 0, to: 1, scale: 0.75 },
      { from: 3, to: 4, scale: 0.75 },
    ])
    expect(scriptSizeRanges(mixed, { ascii: 'SimSun', eastAsia: SONG })).toEqual([
      { from: 0, to: 4, scale: 0.75 },
    ])
    expect(scriptSizeRanges('2', { ascii: 'SimSun', eastAsia: null })).toHaveLength(1)
    expect(scriptSizeRanges(mixed, { ascii: TNR, eastAsia: 'Microsoft YaHei' })).toEqual([])
  })

  const sub = (text: string, fontAscii: string, eastAsiaFont: string) => ({
    text,
    fontAscii,
    eastAsiaFont,
    font: eastAsiaFont,
    vertAlign: 'subscript' as const,
  })

  it('only touches raised and lowered runs, and falls back to the inherited faces', () => {
    const inherited = { ascii: TNR, eastAsia: SONG }
    const plain = { text: HAMMER, offset: 0, attrs: { eastAsiaFont: SONG } }
    expect(scriptSizeSegments([plain], inherited)).toEqual([])
    const bare = { text: `${HAMMER}2`, offset: 3, attrs: { vertAlign: 'superscript' } }
    expect(scriptSizeSegments([bare], inherited)).toEqual([{ from: 3, to: 4, style: HALF }])
    expect(scriptSizeSegments([bare], { ascii: TNR, eastAsia: null })).toEqual([])
  })

  it('sizes a glyph that another segment rule already wraps', () => {
    const attrs = { fontAscii: 'SimSun', eastAsiaFont: SONG, vertAlign: 'subscript' }
    const { segments } = inlineSegments({
      runs: [
        { text: `${HAMMER} `, offset: 0, size: 2, attrs },
        { text: HAMMER, offset: 2, size: 1, attrs: null },
      ],
      autospace: null,
      inheritedAscii: null,
      inheritedEa: null,
      wordWrap: true,
      balancedSpaces: true,
      justified: false,
      simsunGapLineHeight: null,
    })
    expect(segments.find((s) => s.from === 0)).toEqual({ from: 0, to: 1, style: HALF })
    const space = segments.find((s) => s.from === 1)
    expect(space?.cls).toContain('doc-balanced-space')
    expect(space?.style).toBe(HALF)
  })

  const paragraph = {
    autospace: null,
    inheritedAscii: null,
    inheritedEa: null,
    wordWrap: true,
    balancedSpaces: false,
    justified: false,
    simsunGapLineHeight: null,
  }
  const byFrom = <T extends { from: number }>(segments: T[]): T[] =>
    [...segments].sort((x, y) => x.from - y.from)

  it('cuts a glued range at the edge of a sized stretch and keeps it glued', () => {
    const text = `${HAMMER} \u00b72`
    const attrs = { fontAscii: TNR, eastAsiaFont: SONG, vertAlign: 'subscript' }
    const { segments, joiners } = inlineSegments({
      ...paragraph,
      runs: [{ text, offset: 0, size: text.length, attrs }],
    })
    expect(byFrom(segments)).toEqual([
      { from: 0, to: 1, cls: 'doc-nobreak', style: HALF },
      { from: 1, to: 2, cls: 'doc-nobreak' },
    ])
    expect(joiners).toEqual([1])
  })

  it('sizes each part of a segment by the stretch it lies in', () => {
    const scripts = [
      { from: 2, to: 3, style: HALF },
      { from: 3, to: 4, style: 'font-size:0.8em' },
    ]
    // a whitespace run over a glyph of each size, then one reaching in from the run before
    expect(withScriptSizes([{ from: 2, to: 5, cls: 'doc-ws-run' }], scripts)).toEqual({
      segments: [
        { from: 2, to: 3, cls: 'doc-ws-run', style: HALF },
        { from: 3, to: 4, cls: 'doc-ws-run', style: 'font-size:0.8em' },
        { from: 4, to: 5, cls: 'doc-ws-run' },
      ],
      joiners: [],
    })
    expect(
      withScriptSizes([{ from: 0, to: 3, cls: 'doc-cs-ascii', style: 'font-family:x' }], scripts),
    ).toEqual({
      segments: [
        { from: 0, to: 2, cls: 'doc-cs-ascii', style: 'font-family:x' },
        { from: 2, to: 3, cls: 'doc-cs-ascii', style: `font-family:x;${HALF}` },
      ],
      joiners: [],
    })
    expect(withScriptSizes([{ from: 1, to: 4, cls: 'doc-nobreak' }], scripts).joiners).toEqual([
      2, 3,
    ])
  })

  it('leaves a padded glyph inside a stretch one span with one pad', () => {
    const attrs = { fontAscii: 'SimSun', eastAsiaFont: SONG, vertAlign: 'subscript' }
    const { segments, joiners } = inlineSegments({
      ...paragraph,
      autospace: true,
      runs: [{ text: `a${HAMMER}2`, offset: 0, size: 3, attrs }],
    })
    const pads = segments.filter((s) => s.cls?.includes('doc-autospace-pad'))
    expect(pads.map((s) => [s.from, s.to])).toEqual([
      [1, 2],
      [2, 3],
    ])
    for (const pad of pads) expect(pad.style).toContain(HALF)
    expect(byFrom(segments).map((s) => [s.from, s.to])).toEqual([
      [0, 1],
      [1, 2],
      [2, 3],
    ])
    expect(joiners).toEqual([])
  })

  const runs = [
    { text: 'S', sizeHalfPoints: 18 },
    sub(`${HAMMER}2`, TNR, SONG),
    sub('2', 'SimSun', 'SimSun'),
    sub(HAMMER, TNR, 'Microsoft YaHei'),
  ]
  /** [text, font-size chain] of every text node under a lowered span */
  const lowered = (root: Element): string[][] => {
    const out: string[][] = []
    for (const span of root.querySelectorAll<HTMLElement>('[style*="vertical-align"]')) {
      const walk = (el: HTMLElement, chain: string) => {
        for (const child of el.childNodes) {
          if (child.nodeType === 3) out.push([child.textContent ?? '', chain])
          else {
            const size = (child as HTMLElement).style.fontSize
            walk(child as HTMLElement, size ? `${chain} ${size}` : chain)
          }
        }
      }
      walk(span, span.style.fontSize)
    }
    return out
  }
  const expected = [
    [HAMMER, '0.667em 0.75em'],
    ['2', '0.667em'],
    ['2', '0.667em 0.75em'],
    [HAMMER, '0.667em'],
  ]

  it('draws the static text box and its editor alike', () => {
    const box: TextboxDisplay = { paras: [{ runs }] }
    expect(lowered(renderSpec(renderTextboxSpec(box)))).toEqual(expected)

    const host = document.createElement('div')
    document.body.appendChild(host)
    const editor = new Editor({
      element: host,
      extensions: textboxEditorExtensions,
      content: {
        type: 'doc',
        content: [
          {
            type: 'docParagraph',
            content: runs.map(({ text, ...attrs }) => ({
              type: 'text',
              text,
              marks: [{ type: 'docTextStyle', attrs }],
            })),
          },
        ],
      } as never,
    })
    expect(scriptSizeSegmentsOf(editor.state.doc.firstChild!)).toHaveLength(2)
    expect(lowered(host)).toEqual(expected)
    editor.destroy()
    host.remove()
  })
})

// Word export of genoffice#3319: the subscript of a 10.5pt run is set at
// 6.96pt, and a row of them decides whether a column-wide formula line wraps
describe('size of superscript and subscript text', () => {
  it('is two thirds of the size the run names', () => {
    expect(scriptSizeDecl(21)).toBe('font-size:7pt')
    expect(scriptSizeDecl(20)).toBe('font-size:6.67pt')
    expect(scriptSizeDecl(12)).toBe('font-size:4pt')
  })

  it('is two thirds of the text around it when the run names none', () => {
    expect(scriptSizeDecl()).toBe('font-size:0.667em')
    expect(scriptSizeDecl(null)).toBe('font-size:0.667em')
    expect(scriptSizeDecl(0)).toBe('font-size:0.667em')
  })
})
