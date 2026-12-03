/**
 * INCLUDETEXT / LINK fields of a header and of a note as Edit > Links has them: listed,
 * locked, given another source and broken in the part the save writes, and a change to a
 * header's taken back by Undo.
 */
import { afterEach, describe, expect, it } from 'vitest'
import { Editor } from '@tiptap/core'
import JSZip from 'jszip'
import {
  parseDocx,
  readSections,
  saveDocx,
  withLinkSource,
  type HeaderFooter,
  type NoteInfo,
} from '@genoffice/docx-engine'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { blocksToPmDoc, pmDocToSavePlan } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import {
  hfEditSwaps,
  recordHfEdit,
  replayedHfEdits,
  replayHfEditSwaps,
  type HfEditSwap,
} from '../src/renderer/editor/hf-link-history'
import {
  breakLinks,
  linkOutsideDoc,
  linkSourceOf,
  linkTypeOf,
  linkUpdatable,
  noteFieldLinks,
  partFieldLink,
  setLinksLocked,
} from '../src/renderer/editor/link-fields'
import {
  hfFieldLinkRows,
  hfSaveOptions,
  withHfEdit,
  withHfFieldLink,
  type HfSectionState,
} from '../src/renderer/hf-sections'

const begin = (instr: string) =>
  '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
  `<w:r><w:instrText xml:space="preserve"> ${instr} </w:instrText></w:r>` +
  '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
const END = '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
const text = (s: string) => `<w:r><w:t xml:space="preserve">${s}</w:t></w:r>`
const INCLUDE = 'INCLUDETEXT "C:\\\\docs\\\\terms.docx" Clause'
const LINK = 'LINK Excel.Sheet.12 "C:\\\\data\\\\book.xlsx" "Sheet1!R1C1" \\t'
const HEADER =
  `<w:p>${text('Terms: ')}${begin(INCLUDE)}${text('as agreed')}${END}</w:p>` +
  `<w:p>${begin(LINK)}${text('42')}${END}</w:p>`

async function opened() {
  const bytes = await buildDocx({
    bodyXml: '<w:p><w:r><w:t>body</w:t></w:r></w:p>',
    headerXml: HEADER,
  })
  const parsed = await parseDocx(bytes)
  const state: HfSectionState = {
    sections: readSections(parsed),
    edits: {},
    links: {},
    parsed: { hfParts: parsed.hfParts },
  }
  return { bytes, parsed, state }
}

type Opened = Awaited<ReturnType<typeof opened>>

async function savedHeader({ parsed }: Opened, state: HfSectionState) {
  const plan = pmDocToSavePlan(blocksToPmDoc(parsed.blocks) as never, parsed.blocks)
  const bytes = await saveDocx(parsed, plan.saveBlocks, hfSaveOptions(state))
  return {
    bytes,
    xml: await (await JSZip.loadAsync(bytes)).file('word/header1.xml')!.async('string'),
  }
}

const apply = (state: HfSectionState, next: Pick<HfSectionState, 'edits' | 'links'> | null) => {
  expect(next).not.toBeNull()
  return { ...state, ...next! }
}

const live: Editor[] = []
afterEach(() => {
  for (const editor of live.splice(0)) editor.destroy()
})

describe('link fields of a header in Edit > Links', () => {
  it('are listed as links kept outside the document, and an untouched save keeps every byte', async () => {
    const doc = await opened()
    const rows = hfFieldLinkRows(doc.state)
    expect(rows.map((r) => [r.kind, r.variant, r.index, r.instr.trim(), r.locked])).toEqual([
      ['header', 'default', 0, INCLUDE, false],
      ['header', 'default', 1, LINK, false],
    ])
    const links = rows.map((row) => partFieldLink(row, { in: 'hf', row })!)
    expect(links.map(linkTypeOf)).toEqual(['document', 'object'])
    expect(links.map(linkSourceOf)).toEqual(['C:\\docs\\terms.docx', 'C:\\data\\book.xlsx'])
    expect(links.map(linkOutsideDoc)).toEqual([true, true])
    expect(links.map(linkUpdatable)).toEqual([false, false])
    expect((await savedHeader(doc, doc.state)).bytes).toEqual(doc.bytes)
  })

  it('lock, another source and Break Link are written into the part, its other bytes kept', async () => {
    const doc = await opened()
    const [include, link] = hfFieldLinkRows(doc.state)
    let state = apply(doc.state, withHfFieldLink(doc.state, include, { locked: true }))
    state = apply(
      state,
      withHfFieldLink(state, include, { instr: withLinkSource(include.instr, 'D:\\new.docx') }),
    )
    state = apply(state, withHfFieldLink(state, link, { broken: true }))
    expect(hfFieldLinkRows(state).map((r) => [r.index, r.instr.trim(), r.locked])).toEqual([
      [0, 'INCLUDETEXT "D:\\\\new.docx" Clause', true],
    ])
    const before = (await savedHeader(doc, doc.state)).xml
    const after = await savedHeader(doc, state)
    expect(after.xml).toBe(
      before
        .replace('w:fldCharType="begin"/>', 'w:fldCharType="begin" w:fldLock="true"/>')
        .replace(` ${INCLUDE} `, ' INCLUDETEXT "D:\\\\new.docx" Clause ')
        .replace(begin(LINK), '')
        .replace(`${text('42')}${END}`, text('42')),
    )
    const again = await parseDocx(after.bytes)
    expect(Object.values(again.hfParts ?? {})[0].linkFields).toEqual([
      { index: 0, instr: ' INCLUDETEXT "D:\\\\new.docx" Clause ', locked: true },
    ])
  })

  it('a header typed into is written from its runs: its fields are no longer listed', async () => {
    const doc = await opened()
    const typed: HeaderFooter = { text: 'New header', paras: [{ runs: [{ text: 'New header' }] }] }
    const state = apply(doc.state, withHfEdit(doc.state, 0, 'header', 'default', typed))
    expect(hfFieldLinkRows(state)).toEqual([])
  })

  it('a change is one step of the undo history, and Undo gives the strip back what it had', async () => {
    const doc = await opened()
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: blocksToPmDoc(doc.parsed.blocks) as never,
    })
    live.push(editor)
    let edits = doc.state.edits
    let parsed = doc.state.parsed
    const replayed: HfEditSwap[][] = []
    editor.on('transaction', ({ transaction }) => {
      const swaps = replayedHfEdits(transaction)
      if (swaps.length === 0) return
      replayed.push(swaps)
      edits = replayHfEditSwaps({ ...doc.state, parsed, edits }, swaps)
    })
    const change = (
      next: Pick<HfSectionState, 'edits'> | null,
      join = false,
      field?: HfEditSwap['field'],
    ) => {
      const before = edits
      edits = next!.edits
      recordHfEdit(editor, hfEditSwaps(before, edits, { era: parsed ?? null, field }), join)
    }
    const [include, link] = hfFieldLinkRows(doc.state)
    const body = editor.state.doc
    change(withHfFieldLink({ ...doc.state, edits }, include, { locked: true }), false, {
      row: include,
      was: { instr: include.instr, locked: false },
      becomes: { instr: include.instr, locked: true },
    })
    // recording is not a replay, and the document's content stays
    expect(replayed).toEqual([])
    expect(editor.state.doc.eq(body)).toBe(true)
    expect(editor.state.doc).not.toBe(body)
    const lockedOnly = edits
    // two rows broken by one click: the second joins the first
    change(withHfFieldLink({ ...doc.state, edits }, include, { broken: true }))
    change(withHfFieldLink({ ...doc.state, edits }, link, { broken: true }), true)
    expect(hfFieldLinkRows({ ...doc.state, edits })).toEqual([])

    editor.commands.undo()
    expect(Object.values(edits)).toEqual(Object.values(lockedOnly))
    expect(Object.values(edits)[0]).toBe(Object.values(lockedOnly)[0])
    expect(hfFieldLinkRows({ ...doc.state, edits }).map((r) => r.locked)).toEqual([true, false])
    editor.commands.undo()
    expect(edits).toEqual({})
    expect(hfFieldLinkRows({ ...doc.state, edits }).map((r) => r.locked)).toEqual([false, false])
    editor.commands.redo()
    expect(Object.values(edits)[0]).toBe(Object.values(lockedOnly)[0])
    expect(editor.can().undo()).toBe(true)

    // a save writes the strip and nothing is pending: Undo unlocks the field the file now has
    const saved = await savedHeader(doc, { ...doc.state, edits })
    expect(saved.xml).toContain('w:fldLock="true"')
    parsed = { hfParts: (await parseDocx(saved.bytes)).hfParts }
    edits = {}
    editor.commands.undo()
    const after = { ...doc.state, parsed, edits }
    expect(hfFieldLinkRows(after).map((r) => r.locked)).toEqual([false, false])
    const again = await savedHeader({ ...doc, parsed: await parseDocx(saved.bytes) }, after)
    expect(again.xml).not.toContain('w:fldLock')
    // and Redo locks it again
    editor.commands.redo()
    expect(hfFieldLinkRows({ ...doc.state, parsed, edits }).map((r) => r.locked)).toEqual([
      true,
      false,
    ])
  })

  it('Undo leaves a strip alone that changed since the step was made', () => {
    const a: HeaderFooter = { text: 'a' }
    const b: HeaderFooter = { text: 'b' }
    const typed: HeaderFooter = { text: 'typed since' }
    const swaps = hfEditSwaps({ k: a }, { k: b, n: b })
    expect(swaps).toEqual([
      { key: 'k', from: a, to: b },
      { key: 'n', from: undefined, to: b },
    ])
    const back = swaps.map(({ key, from, to }) => ({ key, from: to, to: from }))
    const state = (edits: Record<string, HeaderFooter>): HfSectionState => ({
      sections: [],
      links: {},
      edits,
    })
    expect(replayHfEditSwaps(state({ k: b, n: b }), back)).toEqual({ k: a })
    expect(replayHfEditSwaps(state({ k: typed, n: b }), back)).toEqual({ k: typed })
    // a picture's link changed before a save is not put back into the strips the save wrote
    const earlier = back.map((swap) => ({ ...swap, era: {} }))
    expect(replayHfEditSwaps(state({ k: b, n: b }), earlier)).toEqual({ k: b, n: b })
  })
})

describe('link fields of a note in Edit > Links', () => {
  const field = { index: 0, instr: ` ${INCLUDE} `, locked: false }
  const notes: NoteInfo[] = [
    { id: '2', text: 'See the terms', linkFields: [field] },
    { id: '3', text: 'Plain' },
    { id: '4', text: 'Made here', linkFields: [field], created: true },
  ]

  it('lists the fields of the notes the file holds, with what was done to them', () => {
    const links = noteFieldLinks('footnote', notes)
    expect(links).toHaveLength(1)
    expect(links[0]).toMatchObject({
      type: 'blockField',
      index: 0,
      locked: false,
      part: { in: 'note', kind: 'footnote', id: '2' },
    })
    expect(linkSourceOf(links[0])).toBe('C:\\docs\\terms.docx')
    const locked = [{ ...notes[0], linkFieldEdits: { 0: { locked: true } } }]
    expect(noteFieldLinks('endnote', locked)[0]).toMatchObject({
      locked: true,
      part: { in: 'note', kind: 'endnote', id: '2' },
    })
    const broken = [{ ...notes[0], linkFieldEdits: { 0: { broken: true as const } } }]
    expect(noteFieldLinks('footnote', broken)).toEqual([])
  })

  it('the commands that edit the document leave a link kept outside it to its part', async () => {
    const doc = await opened()
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: blocksToPmDoc(doc.parsed.blocks) as never,
    })
    live.push(editor)
    const links = noteFieldLinks('footnote', notes)
    const before = editor.state.doc
    expect(setLinksLocked(editor, links, doc.parsed.blocks, true)).toBe(0)
    expect(breakLinks(editor, links, doc.parsed.blocks)).toBe(0)
    expect(editor.state.doc).toBe(before)
  })
})
