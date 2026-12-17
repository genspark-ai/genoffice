/**
 * Word orders the number groups of an rtl run right to left across "/", "-"
 * and "+", and keeps them in reading order across "." "," ":" (Word for Mac
 * probe 2026-12-16, genoffice#2994).
 */
import { Editor } from '@tiptap/core'
import { parseDocx, saveDocx, type Run } from '@genoffice/docx-engine'
import { describe, expect, it } from 'vitest'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { blocksToPmDoc, pmDocToSavePlan, type PmNode } from '../src/renderer/editor/convert'
import { editorExtensions, textboxEditorExtensions } from '../src/renderer/editor/extensions'
import { hfRtlSeparators, hfTextParts } from '../src/renderer/editor/hf-dom'
import { loneRunSegments } from '../src/renderer/editor/protected-render'
import {
  inlineRunsOf,
  inlineSegments,
  rtlNumberSeparators,
  runIsRtl,
} from '../src/renderer/text-layout/inline-segments'

const MEEM = '\u0645'
const YEAR = '\u0639\u0627\u0645'

type Probe = { text: string; cs?: boolean; rtl?: boolean; effRtl?: boolean; csFont?: string }

const isolated = (runs: Probe[]) =>
  rtlNumberSeparators(runs.map((r) => ({ text: r.text, attrs: { rtl: runIsRtl(r) } })))

const rtl = (text: string): Probe => ({ text, cs: true, rtl: true, effRtl: true })

describe('number separators of an rtl run', () => {
  it('isolates slash, hyphen and plus between two digit groups', () => {
    expect(isolated([rtl(`12/1/2020${MEEM}`)])).toEqual([[2, 4]])
    expect(isolated([rtl(`${YEAR} 10-20`)])).toEqual([[YEAR.length + 3]])
    expect(isolated([rtl('12+3')])).toEqual([[2]])
    expect(isolated([rtl('\u0661\u0662/\u0663/\u0664\u0665')])).toEqual([[2, 4]])
    expect(isolated([rtl('\u06f1\u06f2/\u06f3/\u06f4\u06f5')])).toEqual([[2, 4]])
  })

  it('leaves decimal, thousands and time separators joined', () => {
    for (const text of ['3.14', '1,000', '12:30:45', `${YEAR} 2020`, '966 55 123'])
      expect(isolated([rtl(text)])).toEqual([[]])
  })

  it('needs a digit of the same kind on both sides', () => {
    for (const text of ['ab/cd', 'ab/12/cd', '12/', '/12', '-5', '12 / 3', '12/\u0663', '1--2'])
      expect(isolated([rtl(text)])).toEqual([[]])
  })

  it('reads the resolved w:rtl, not the Cs flag', () => {
    expect(isolated([{ text: '12/1/2020' }])).toEqual([[]])
    expect(isolated([{ text: `12/1/2020${MEEM}`, cs: true }])).toEqual([[]])
    expect(isolated([{ text: '12/1/2020', cs: true, effRtl: true }])).toEqual([[2, 4]])
  })

  it('lets an own w:rtl set since parsing win over the resolved value', () => {
    expect(runIsRtl({ rtl: false, effRtl: true })).toBe(false)
    expect(runIsRtl({ rtl: true })).toBe(true)
    expect(runIsRtl({ rtl: null, effRtl: true })).toBe(true)
    expect(runIsRtl({ rtl: null, effRtl: null })).toBe(false)
  })

  it('counts a seam between runs when the separator or a neighbouring digit is rtl', () => {
    expect(isolated([rtl('12'), { text: '/' }, rtl('3')])).toEqual([[], [0], []])
    expect(isolated([{ text: '12' }, rtl('/'), { text: '3' }])).toEqual([[], [0], []])
    expect(isolated([{ text: '12/3' }, rtl(MEEM)])).toEqual([[], []])
    expect(isolated([rtl('12/'), { text: '', cs: true, rtl: true }, rtl('3')])).toEqual([
      [],
      [],
      [],
    ])
  })
})

describe('inlineSegments doc-rtl-sep', () => {
  const para = (runs: Probe[]) => ({
    runs: inlineRunsOf(runs).runs,
    autospace: null,
    inheritedAscii: 'Calibri',
    inheritedEa: null,
    wordWrap: true,
    balancedSpaces: false,
    justified: false,
    simsunGapLineHeight: null,
    lineMultiple: null,
  })

  it('wraps each separator in an isolating span', () => {
    const segs = inlineSegments(para([rtl(`12/1/2020${MEEM}`)])).segments
    expect(segs).toEqual([
      { from: 2, to: 3, cls: 'doc-rtl-sep', style: 'unicode-bidi:isolate' },
      { from: 4, to: 5, cls: 'doc-rtl-sep', style: 'unicode-bidi:isolate' },
    ])
  })

  it('keeps the ascii face of a number that moved off the cs face', () => {
    const segs = inlineSegments(para([{ ...rtl(`12/3 ${YEAR}`), csFont: 'Arial' }])).segments
    const at = (from: number) => segs.find((s) => s.from === from)!
    expect(segs.map((s) => [s.from, s.to])).toEqual([
      [2, 3],
      [0, 2],
      [3, 4],
    ])
    expect(at(2).cls).toBe('doc-cs-ascii doc-rtl-sep')
    expect(at(2).style).toBe(`${at(0).style};unicode-bidi:isolate`)
    expect(at(0).cls).toBe('doc-cs-ascii')
  })

  it('adds nothing to a paragraph without rtl runs', () => {
    expect(inlineSegments(para([{ text: '12/1/2020 10-20' }])).segments).toEqual([])
  })
})

describe('runs rendered one at a time', () => {
  const run = (text: string, rtlRun = true): Run =>
    rtlRun ? { text, rtl: true, cs: true, effRtl: true } : { text }
  const classes = (runs: Run[]) =>
    loneRunSegments(runs).map((segs) => (segs?.segments ?? []).map((s) => [s.from, s.cls]))

  it('finds a separator that is its own run between two digit runs', () => {
    expect(classes([run('12'), run('/'), run('1'), run('/'), run(`2020${MEEM}`)])).toEqual([
      [],
      [[0, 'doc-rtl-sep']],
      [],
      [[0, 'doc-rtl-sep']],
      [],
    ])
  })

  it('finds a separator at a run edge and skips empty runs between', () => {
    expect(classes([run('12/'), run(''), run('3')])).toEqual([[[2, 'doc-rtl-sep']], [], []])
    expect(classes([run('12'), run('.'), run('3')])).toEqual([[], [], []])
  })

  it('keeps runs of a line without rtl runs on the plain path', () => {
    expect(loneRunSegments([run('12', false), run('/', false), run('3', false)])).toEqual([
      undefined,
      undefined,
      undefined,
    ])
  })
})

describe('header and footer run text', () => {
  it('reads the resolved flag of each run', () => {
    const runs: Run[] = [
      { text: '12/1', cs: true, effRtl: true },
      { text: '12/1', cs: true },
    ]
    expect(hfRtlSeparators([runs[0]], ['12/1'])).toEqual([[2]])
    expect(hfRtlSeparators([runs[1]], ['12/1'])).toEqual([[]])
  })

  it('cuts a hyphenated run at its break points and at its separators', () => {
    expect(
      hfTextParts('extraordinary 12/1/2020', ['extra', 'ordinary 12/1/2020'], [16, 18]),
    ).toEqual([
      { text: 'extra' },
      { text: 'ordinary 12', shy: true },
      { text: '/', sep: true },
      { text: '1' },
      { text: '/', sep: true },
      { text: '2020' },
    ])
    expect(hfTextParts('12/1', undefined, [2])).toEqual([
      { text: '12' },
      { text: '/', sep: true },
      { text: '1' },
    ])
    expect(hfTextParts('ab-cd', ['ab-', 'cd'], [])).toEqual([
      { text: 'ab-' },
      { text: 'cd', shy: true },
    ])
  })
})

describe('the resolved flag in the editor', () => {
  const STYLES =
    '<w:style w:type="paragraph" w:styleId="RtlPara"><w:name w:val="Rtl Para"/>' +
    '<w:rPr><w:rtl/></w:rPr></w:style>'
  const para = (rPr: string, style = true) =>
    `<w:p><w:pPr>${style ? '<w:pStyle w:val="RtlPara"/>' : ''}<w:bidi/></w:pPr>` +
    `<w:r><w:rPr>${rPr}</w:rPr><w:t>12/1/2020${MEEM}</w:t></w:r></w:p>`
  const BODY = para('<w:cs/>') + para('<w:cs/>', false) + '<w:p><w:r><w:t>other</w:t></w:r></w:p>'

  async function open() {
    const source = await buildDocx({ bodyXml: BODY, extraStylesXml: STYLES })
    const parsed = await parseDocx(source)
    const host = document.createElement('div')
    document.body.appendChild(host)
    const editor = new Editor({
      element: host,
      extensions: editorExtensions,
      content: blocksToPmDoc(parsed.blocks) as never,
    })
    return { source, parsed, editor, host }
  }
  const seps = (host: HTMLElement, index: number) =>
    host.querySelector('.ProseMirror')!.children[index].querySelectorAll('.doc-rtl-sep').length

  it('isolates the separators of a w:cs run that inherits w:rtl, not of a w:cs-only run', async () => {
    const { editor, host } = await open()
    expect(seps(host, 0)).toBe(2)
    expect(seps(host, 1)).toBe(0)
    expect(host.innerHTML).not.toContain('effRtl')
    editor.destroy()
    host.remove()
  })

  it('carries to text typed into the run and never reaches the saved file', async () => {
    const { source, parsed, editor, host } = await open()
    const untouched = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
    expect(untouched.changedCount).toBe(0)
    expect(await saveDocx(parsed, untouched.saveBlocks)).toEqual(source)
    editor.commands.insertContentAt(3, '/7')
    expect(seps(host, 0)).toBe(3)
    const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
    expect(plan.changedCount).toBe(1)
    const bytes = await saveDocx(parsed, plan.saveBlocks)
    const xml = new TextDecoder().decode(bytes)
    expect(xml).not.toContain('effRtl')
    const again = await parseDocx(bytes)
    expect(again.blocks[0].runs![0]).toMatchObject({ text: `12/7/1/2020${MEEM}`, effRtl: true })
    expect(again.blocks[0].runs![0].rawRPr).toBe(parsed.blocks[0].runs![0].rawRPr)
    editor.destroy()
    host.remove()
  })

  it('decorates the header, footer and text box editors', async () => {
    const parsed = await parseDocx(await buildDocx({ bodyXml: BODY, extraStylesXml: STYLES }))
    const host = document.createElement('div')
    document.body.appendChild(host)
    const editor = new Editor({
      element: host,
      extensions: textboxEditorExtensions,
      content: blocksToPmDoc(parsed.blocks.slice(0, 2)) as never,
    })
    expect(seps(host, 0)).toBe(2)
    expect(seps(host, 1)).toBe(0)
    editor.destroy()
    host.remove()
  })
})
