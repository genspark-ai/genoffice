import { afterEach, describe, expect, it, vi } from 'vitest'
import type { Editor } from '@tiptap/core'
import {
  buildBlankDocx,
  PAGE_MARK,
  parseDocx,
  saveDocx,
  SECTION_PAGES_MARK,
  TOTAL_PAGES_MARK,
  type HeaderFooter,
  type SaveBlock,
} from '@genoffice/docx-engine'
import { closeFieldCodes, insertFieldChars } from '../src/renderer/editor/field-chars'
import { hfPageNumberOnly } from '../src/renderer/editor/hf-dom'
import {
  atHfCellEdge,
  HF_LIVE_COMMIT_MS,
  hfDocJson,
  hfValueFromDoc,
  insertHfField,
  insertHfInstrField,
  mountHfEditor,
  type HfEditorHandle,
} from '../src/renderer/editor/hf-editor'
import { setSpellMarksActive, spellMarkWords } from '../src/renderer/editor/spell-marks'
import { ignoreSpellingOnce } from '../src/renderer/editor/spell-menu'
import type { PmNode } from '../src/renderer/editor/convert'

const handles: HfEditorHandle[] = []
afterEach(() => {
  for (const h of handles.splice(0)) {
    if (!h.editor.isDestroyed) h.exit()
  }
})

function mount(value: HeaderFooter, onCommit: (next: HeaderFooter) => void = () => {}) {
  const host = document.createElement('div')
  document.body.append(host)
  const handle = mountHfEditor(host, {
    value,
    pageNo: '3',
    pageTotal: '9',
    spellcheck: false,
    onCommit,
    onExit: () => host.remove(),
  })
  handles.push(handle)
  return { host, handle, editor: handle.editor as Editor }
}

const RICH: HeaderFooter = {
  text: '',
  pageNumber: true,
  paras: [
    { runs: [], cells: [{ paras: [[{ text: 'logo row' }]] }] },
    {
      align: 'right',
      tabStops: [{ pos: 4680, val: 'right' }],
      runs: [
        { text: 'Report', bold: true },
        { text: '\tPage ' },
        { text: PAGE_MARK, italic: true },
        { text: ` of ${TOTAL_PAGES_MARK}` },
      ],
    },
    { align: 'center', runs: [{ text: 'second line', color: 'FF0000' }] },
  ],
}

describe('hfDocJson / hfValueFromDoc', () => {
  it('maps text paragraphs to editor nodes with field atoms and rows to cell nodes', () => {
    const doc = hfDocJson(RICH)
    expect(doc.content).toHaveLength(3)
    const row = doc.content![0]
    expect(row.type).toBe('hfRow')
    expect(row.attrs).toMatchObject({ hfIndex: 0 })
    expect(row.content![0].type).toBe('hfCell')
    expect(row.content![0].content![0]).toMatchObject({ type: 'docParagraph' })
    expect(row.content![0].content![0].content![0]).toMatchObject({ text: 'logo row' })
    const first = doc.content![1]
    expect(first.attrs).toMatchObject({ align: 'right', hfIndex: 1 })
    expect(JSON.parse(String(first.attrs!.tabStops))).toEqual([{ pos: 4680, val: 'right' }])
    const types = (first.content ?? []).map((n) => n.type)
    expect(types).toEqual(['text', 'text', 'hfField', 'text', 'hfField'])
    const fields = (first.content ?? []).filter((n) => n.type === 'hfField')
    expect(fields.map((n) => n.attrs?.kind)).toEqual(['PAGE', 'NUMPAGES'])
    // the sentinel's own formatting stays on the atom
    expect(fields[0].marks).toEqual([{ type: 'italic' }])
  })

  it('round-trips unchanged content and splices the row back at its slot', () => {
    const back = hfValueFromDoc(hfDocJson(RICH), RICH)
    expect(back.paras).toHaveLength(3)
    expect(back.paras![0].cells).toBeTruthy()
    expect(back.paras![1]).toMatchObject({
      align: 'right',
      tabStops: [{ pos: 4680, val: 'right' }],
    })
    expect(back.paras![1].runs.map((r) => r.text).join('')).toBe(
      `Report\tPage ${PAGE_MARK} of ${TOTAL_PAGES_MARK}`,
    )
    expect(back.paras![1].runs[0]).toMatchObject({ text: 'Report', bold: true })
    expect(back.paras![1].runs.find((r) => r.text === PAGE_MARK)).toMatchObject({ italic: true })
    expect(back.paras![2].runs[0]).toMatchObject({ text: 'second line', color: 'FF0000' })
    expect(back.pageNumber).toBe(true)
  })

  it('a new paragraph split from an existing one inherits that paragraph as its template', () => {
    const doc = hfDocJson(RICH)
    const [row, p1, p2] = doc.content!
    const extra: PmNode = {
      type: 'docParagraph',
      attrs: { ...p1.attrs },
      content: [{ type: 'text', text: 'new' }],
    }
    const back = hfValueFromDoc({ type: 'doc', content: [row, p1, extra, p2] }, RICH)
    expect(back.paras!.map((p) => p.align)).toEqual([undefined, 'right', 'right', 'center'])
    expect(back.paras![2].runs[0].text).toBe('new')
    expect(back.text).toBe(`Report\tPage ${PAGE_MARK} of ${TOTAL_PAGES_MARK}newsecond line`)
  })

  it('a paragraph that shares its line with a drawing keeps that through the editor; a new one does not take it', () => {
    const value: HeaderFooter = {
      text: '',
      paras: [
        { runs: [{ text: 'Line above' }] },
        { align: 'right', runs: [{ text: 'Text around the picture' }], source: { at: '1' } },
      ],
    }
    const doc = hfDocJson(value)
    expect(hfValueFromDoc(doc, value).paras!.map((p) => p.source?.at)).toEqual([undefined, '1'])
    // typed above it, a paragraph of its own does not take the drawing of the last one
    const fresh: PmNode = { type: 'docParagraph', content: [{ type: 'text', text: 'new' }] }
    const back = hfValueFromDoc({ type: 'doc', content: [fresh, ...doc.content!] }, value)
    expect(back.paras!.map((p) => p.runs[0].text)).toEqual([
      'new',
      'Line above',
      'Text around the picture',
    ])
    expect(back.paras!.map((p) => p.source?.at)).toEqual([undefined, undefined, '1'])
  })

  it('an untouched row round-trips without a rewrite flag; an edited cell gets one', () => {
    const same = hfValueFromDoc(hfDocJson(RICH), RICH)
    expect(same.paras![0].cells![0].rewrite).toBeUndefined()
    expect(same.paras![0].cells![0].paras).toEqual([[{ text: 'logo row' }]])

    const doc = hfDocJson(RICH)
    const cell = doc.content![0].content![0]
    cell.content![0].content = [{ type: 'text', text: 'Company ', marks: [{ type: 'bold' }] }]
    cell.content!.push({
      type: 'docParagraph',
      attrs: {},
      content: [{ type: 'text', text: 'Ltd' }],
    })
    const back = hfValueFromDoc(doc, RICH)
    const edited = back.paras![0].cells![0]
    expect(edited.rewrite).toBe(true)
    expect(edited.paras).toEqual([[{ text: 'Company ', bold: true }], [{ text: 'Ltd' }]])
    // the row keeps its slot ahead of the text paragraphs
    expect(back.paras![1].runs[0]).toMatchObject({ text: 'Report', bold: true })
    expect(back.text).toBe(`Report\tPage ${PAGE_MARK} of ${TOTAL_PAGES_MARK}second line`)
  })

  it('Backspace at a cell start and Delete at a cell end are swallowed, inner joins still work', () => {
    const { editor } = mount(RICH)
    const posOf = (text: string, atEnd = false) => {
      let pos = -1
      editor.state.doc.descendants((n, p) => {
        if (pos < 0 && n.isTextblock && n.textContent === text)
          pos = atEnd ? p + 1 + n.content.size : p + 1
        return pos < 0
      })
      return pos
    }
    const key = (k: 'Backspace' | 'Delete') =>
      editor.view.someProp('handleKeyDown', (f) =>
        f(editor.view, new KeyboardEvent('keydown', { key: k, cancelable: true })),
      )
    editor.commands.setTextSelection(posOf('logo row'))
    const before = JSON.stringify(editor.getJSON())
    expect(atHfCellEdge(editor.state, -1)).toBe(true)
    expect(key('Backspace')).toBe(true)
    editor.commands.setTextSelection(posOf('logo row', true))
    expect(atHfCellEdge(editor.state, 1)).toBe(true)
    expect(key('Delete')).toBe(true)
    expect(JSON.stringify(editor.getJSON())).toBe(before)
    // two paragraphs inside one cell still join on Backspace
    editor.commands.splitBlock()
    editor.commands.insertContent('more')
    editor.commands.setTextSelection(posOf('more'))
    expect(atHfCellEdge(editor.state, -1)).toBe(false)
    expect(editor.commands.keyboardShortcut('Backspace')).toBe(true)
    const cell = (editor.getJSON() as PmNode).content![0].content![0]
    expect(cell.content).toHaveLength(1)
    expect(cell.content![0].content![0].text).toBe('logo rowmore')
  })

  it('an untouched picture cell is not flagged when another cell changes; a format change is', () => {
    const picture = {
      dataUrl: 'data:image/png;base64,AA==',
      widthPx: 40,
      heightPx: 20,
      xml: '<w:drawing>logo</w:drawing>',
    }
    const value: HeaderFooter = {
      text: '',
      paras: [
        {
          runs: [],
          cells: [
            { paras: [[{ text: '', image: picture }]], widthTwips: 2835 },
            {
              paras: [[{ text: 'Company' }], [{ text: 'Sub' }]],
              paraProps: [undefined, { spaceAfter: 40 }],
              widthTwips: 7370,
            },
          ],
        },
      ],
    }
    let committed: HeaderFooter | null = null
    const { editor, handle } = mount(value, (next) => (committed = next))
    // the loaded doc already carries the schema's non-null defaults (leadRule: false ...)
    expect(handle.changed()).toBeNull()
    let pos = -1
    editor.state.doc.descendants((n, p) => {
      if (pos < 0 && n.isTextblock && n.textContent === 'Company') pos = p + 1 + n.content.size
      return pos < 0
    })
    editor.commands.setTextSelection(pos)
    editor.commands.insertContent(' Ltd')
    const next = handle.changed()!
    expect(next.paras![0].cells![0].rewrite).toBeUndefined()
    expect(next.paras![0].cells![1].rewrite).toBe(true)
    expect(next.paras![0].cells![1].rewriteFormat).toBeUndefined()
    expect(next.paras![0].cells![1].paras[0][0].text).toBe('Company Ltd')
    // ribbon alignment on the second cell paragraph: that paragraph's pPr is rebuilt on save
    let subPos = -1
    editor.state.doc.descendants((n, p) => {
      if (subPos < 0 && n.isTextblock && n.textContent === 'Sub') subPos = p
      return subPos < 0
    })
    editor.view.dispatch(
      editor.state.tr.setNodeMarkup(subPos, undefined, {
        ...editor.state.doc.nodeAt(subPos)!.attrs,
        align: 'right',
      }),
    )
    const formatted = handle.changed()!
    const cell = formatted.paras![0].cells![1]
    expect(cell.rewriteFormat).toEqual([1])
    expect(cell.paraProps![1]).toEqual({ spaceAfter: 40, align: 'right' })
    expect(cell.priorParaProps).toEqual([undefined, { spaceAfter: 40 }])
    handle.exit()
    expect(committed).not.toBeNull()
  })

  it('a locked row (flattened nested table) stays out of the editor and in its slot', () => {
    const locked: HeaderFooter = {
      text: '',
      paras: [
        { runs: [], cells: [{ paras: [[{ text: 'nested' }]], locked: true }] },
        { runs: [{ text: 'line' }] },
      ],
    }
    const doc = hfDocJson(locked)
    expect(doc.content!.map((n) => n.type)).toEqual(['docParagraph'])
    const back = hfValueFromDoc(doc, locked)
    expect(back.paras![0].cells![0].locked).toBe(true)
    expect(back.paras![1].runs[0].text).toBe('line')
  })

  it('an empty legacy value edits as one paragraph; a typed PAGE field sets pageNumber', () => {
    const doc = hfDocJson({ text: '' })
    expect(doc.content).toHaveLength(1)
    const back = hfValueFromDoc(
      {
        type: 'doc',
        content: [
          {
            type: 'docParagraph',
            attrs: { align: 'center' },
            content: [{ type: 'hfField', attrs: { kind: 'PAGE' } }],
          },
        ],
      },
      { text: '' },
    )
    expect(back.paras![0].runs[0].text).toBe(PAGE_MARK)
    expect(back.pageNumber).toBe(true)
  })
})

describe('mountHfEditor', () => {
  it('marks misspelled words itself when spelling is on, with the markers of the browser off', () => {
    const host = document.createElement('div')
    document.body.append(host)
    const handle = mountHfEditor(host, {
      value: RICH,
      pageNo: '1',
      pageTotal: '1',
      spellcheck: true,
      onCommit: () => {},
      onExit: () => host.remove(),
    })
    handles.push(handle)
    const { state, view } = handle.editor
    expect(view.dom.getAttribute('spellcheck')).toBe('false')
    const words = spellMarkWords(state, 0, state.doc.content.size, (word) => word === 'second')
    expect(words.map((w) => w.word)).toEqual(['second'])
    // Ignore Once takes the line off that occurrence, as in the body
    ignoreSpellingOnce(handle.editor, words[0])
    const after = handle.editor.state
    expect(spellMarkWords(after, 0, after.doc.content.size, (word) => word === 'second')).toEqual(
      [],
    )
    // off: the same editor draws none
    const { editor } = mount(RICH)
    expect(spellMarkWords(editor.state, 0, editor.state.doc.content.size, () => true)).toEqual([])
    // turned on while the strip is open
    setSpellMarksActive(editor, true)
    const on = editor.state
    expect(spellMarkWords(on, 0, on.doc.content.size, (word) => word === 'logo')).toHaveLength(1)
  })

  it('renders field atoms with the live numbers and commits typed formatting on exit', () => {
    const commits: HeaderFooter[] = []
    const { host, handle, editor } = mount(RICH, (next) => commits.push(next))
    const fields = host.querySelectorAll('.hf-field')
    expect(Array.from(fields, (f) => f.getAttribute('data-hf-num'))).toEqual(['3', '9'])
    editor.commands.focus('end')
    editor.chain().insertContent(' tail').setMark('bold').run()
    editor.commands.insertContent('X')
    expect(
      handle
        .changed()
        ?.paras?.[2].runs.map((r) => r.text)
        .join(''),
    ).toBe('second line tailX')
    handle.exit()
    expect(commits).toHaveLength(1)
    const last = commits[0].paras![2]
    expect(last.runs.at(-1)).toMatchObject({ text: 'X', bold: true })
    expect(editor.isDestroyed).toBe(true)
  })

  it('keeps tracked header runs through an edit instead of resurrecting deleted text', () => {
    const rev = { author: 'Ann', date: '2026-09-29T12:23:00Z' }
    const value: HeaderFooter = {
      text: 'Kept goneadded',
      paras: [
        {
          runs: [{ text: 'Kept ' }, { text: 'gone', del: rev }, { text: 'added', ins: rev }],
        },
      ],
    }
    const commits: HeaderFooter[] = []
    const { host, handle, editor } = mount(value, (next) => commits.push(next))
    expect(host.querySelector('.doc-del')?.textContent).toBe('gone')
    expect(host.querySelector('.doc-ins')?.textContent).toBe('added')
    editor.commands.focus('end')
    editor.commands.insertContent('!')
    handle.exit()
    expect(commits[0].paras![0].runs.map((r) => [r.text, !!r.del, !!r.ins])).toEqual([
      ['Kept ', false, false],
      ['gone', true, false],
      ['added', false, true],
      ['!', false, false],
    ])
    expect(commits[0].paras![0].runs[1].del).toMatchObject(rev)
  })

  it('commits at each pause in the typing, also when the text is taken back', () => {
    vi.useFakeTimers()
    try {
      const commits: string[] = []
      const { handle, editor } = mount({ text: 'Report' }, (next) =>
        commits.push(next.paras![0].runs.map((r) => r.text).join('')),
      )
      const end = editor.state.selection.to
      editor.commands.insertContent(' draft')
      vi.advanceTimersByTime(HF_LIVE_COMMIT_MS)
      expect(commits).toEqual(['Report draft'])
      editor.commands.deleteRange({ from: end, to: editor.state.selection.to })
      vi.advanceTimersByTime(HF_LIVE_COMMIT_MS)
      expect(commits).toEqual(['Report draft', 'Report'])
      // nothing is left to commit
      expect(handle.changed()).toBeNull()
      handle.exit()
      expect(commits).toHaveLength(2)
    } finally {
      vi.useRealTimers()
    }
  })

  it('does not commit when nothing changed', () => {
    let commits = 0
    const { handle } = mount(RICH, () => commits++)
    handle.exit()
    expect(commits).toBe(0)
  })

  it('stays open when its strip is detached under the caret, exits on a real blur', async () => {
    const { host, editor } = mount(RICH)
    const blur = () => editor.view.dom.dispatchEvent(new FocusEvent('focusout', { bubbles: true }))
    // Blink blurs the focused element before removing it: the host is still connected
    blur()
    host.remove()
    await Promise.resolve()
    expect(editor.isDestroyed).toBe(false)
    document.body.append(host)
    blur()
    expect(editor.isDestroyed).toBe(false)
    await Promise.resolve()
    expect(editor.isDestroyed).toBe(true)
  })

  it('inserts PAGE / NUMPAGES atoms and DATE fields through the ribbon helpers', () => {
    const commits: HeaderFooter[] = []
    const { handle, editor } = mount({ text: '' }, (next) => commits.push(next))
    insertHfField(editor, 'PAGE')
    editor.commands.insertContent(' / ')
    insertHfField(editor, 'NUMPAGES')
    insertHfInstrField(editor, 'DATE', '2026-09-23')
    handle.exit()
    const runs = commits[0].paras![0].runs
    expect(runs.map((r) => r.text).join('')).toBe(`${PAGE_MARK} / ${TOTAL_PAGES_MARK}2026-09-23`)
    expect(runs.at(-1)).toMatchObject({ text: '2026-09-23', instrField: 'DATE' })
    expect(commits[0].pageNumber).toBe(true)
  })

  it('a page code typed between field braces becomes the live field on Update Field', () => {
    const commits: HeaderFooter[] = []
    const { host, handle, editor } = mount({ text: '' }, (next) => commits.push(next))
    const typeCode = (code: string) => {
      editor.commands.focus('end')
      expect(insertFieldChars(editor)).toBe(true)
      editor.commands.insertContent(code)
    }
    editor.commands.insertContent('Page ')
    typeCode('page')
    expect(closeFieldCodes(editor, () => '7')).toBe(1)
    editor.commands.focus('end')
    editor.commands.insertContent(' of ')
    typeCode('NUMPAGES')
    typeCode('PAGE \\* roman')
    expect(closeFieldCodes(editor, () => '7')).toBe(2)
    expect(
      Array.from(host.querySelectorAll('.hf-field'), (f) => f.getAttribute('data-hf-num')),
    ).toEqual(['3', '9'])
    handle.exit()
    const runs = commits[0].paras![0].runs
    expect(runs.map((r) => r.text).join('')).toBe(`Page ${PAGE_MARK} of ${TOTAL_PAGES_MARK}7`)
    // a page field with a switch keeps the cached form
    expect(runs.map((r) => r.instrField ?? null)).toEqual([null, 'PAGE \\* roman'])
    expect(commits[0].pageNumber).toBe(true)
  })

  it('a page code left between its braces is committed as the live field', () => {
    const commits: HeaderFooter[] = []
    const { handle, editor } = mount({ text: '' }, (next) => commits.push(next))
    insertFieldChars(editor)
    editor.commands.insertContent('SECTIONPAGES')
    editor.commands.focus('end')
    insertFieldChars(editor)
    editor.commands.insertContent('DATE')
    handle.exit()
    const runs = commits[0].paras![0].runs
    expect(runs.map((r) => [r.text, r.instrField ?? null, r.fldDirty ?? false])).toEqual([
      [SECTION_PAGES_MARK, null, false],
      [' ', 'DATE', true],
    ])
  })
})

async function blankDocument() {
  const parsed = await parseDocx(await buildBlankDocx())
  const saveBlocks: SaveBlock[] = parsed.blocks
    .filter((b) => !b.hidden && b.docxIndex !== null)
    .map((b) => ({ kind: 'original', docxIndex: b.docxIndex! }))
  return { parsed, saveBlocks }
}

describe('edited header saves with its formatting', () => {
  it('bold run, tab, PAGE and NUMPAGES fields survive save and reparse', async () => {
    const { parsed, saveBlocks } = await blankDocument()
    let committed: HeaderFooter | null = null
    const { handle, editor } = mount({ text: '' }, (next) => (committed = next))
    editor.commands.focus('end')
    editor.commands.insertContent([
      { type: 'text', text: 'Title', marks: [{ type: 'bold' }] },
      { type: 'text', text: '\tp. ' },
    ])
    insertHfField(editor, 'PAGE')
    handle.exit()
    const saved = await saveDocx(parsed, saveBlocks, { header: committed! })
    const zip = await (await import('jszip')).default.loadAsync(saved)
    const hdr = await zip.file('word/header1.xml')!.async('string')
    expect(hdr).toMatch(/<w:r><w:rPr><w:b\/>.*<\/w:rPr><w:t[^>]*>Title<\/w:t>/)
    expect(hdr).toContain('<w:tab/>')
    expect(hdr).toContain('<w:instrText xml:space="preserve"> PAGE </w:instrText>')
    const reparsed = await parseDocx(saved)
    expect(reparsed.headerParas![0].runs[0]).toMatchObject({ text: 'Title', bold: true })
    expect(reparsed.headerHasPageNumber).toBe(true)
  })

  it('a gallery page number edited in the strip saves the PAGE field, not its placeholder', async () => {
    const { parsed, saveBlocks } = await blankDocument()
    let committed: HeaderFooter | null = null
    const { handle, editor } = mount(hfPageNumberOnly('center'), (next) => (committed = next))
    editor.commands.focus('start')
    editor.commands.insertContent('Page ')
    handle.exit()
    expect(committed!.pageNumber).toBe(true)
    const saved = await saveDocx(parsed, saveBlocks, { footer: committed! })
    const zip = await (await import('jszip')).default.loadAsync(saved)
    const ftr = await zip.file('word/footer1.xml')!.async('string')
    expect(ftr).toContain('<w:instrText xml:space="preserve"> PAGE </w:instrText>')
    expect(ftr).not.toContain('#')
    expect((await parseDocx(saved)).footerHasPageNumber).toBe(true)
  })
})
