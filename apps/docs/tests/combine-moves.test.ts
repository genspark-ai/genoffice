/**
 * Compare / Combine written into the open document: text taken out in one
 * place and brought in at another is one tracked move, in the editor and in
 * the saved file, and resolves as the deletion and insertion it replaces.
 */
import { afterEach, describe, expect, it } from 'vitest'
import { Editor } from '@tiptap/core'
import { parseDocx, readSections, saveDocx } from '@genoffice/docx-engine'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { applyTrackedChangesXml } from '../../../packages/docx-engine/src/revision-xml'
import { editorExtensions } from '../src/renderer/editor/extensions'
import {
  blocksToPmDoc,
  pmDocOptions,
  pmDocToSavePlan,
  type PmNode,
} from '../src/renderer/editor/convert'
import { combineDocuments, type CombineOptions } from '../src/renderer/editor/combine'
import {
  acceptAllRevisions,
  collectRevisions,
  rejectAllRevisions,
} from '../src/renderer/editor/revisions'

;(globalThis as { CSS?: unknown }).CSS ??= { escape: (s: string) => s }

const AUTHOR = 'Rae Visor'
const DATE = '2026-11-25T10:00:00Z'
const BEA = 'w:author="Bea Revise" w:date="2026-11-02T09:00:00Z"'

const r = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`
const p = (content: string) => `<w:p>${content.startsWith('<') ? content : r(content)}</w:p>`
const tc = (content: string) =>
  `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${p(content)}</w:tc>`
const tbl = (rows: string[][]) =>
  `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${rows
    .map((cells) => `<w:tr>${cells.map(tc).join('')}</w:tr>`)
    .join('')}</w:tbl>`

const INTRO = p('This agreement is made between the supplier and the customer.')
const SIGNED = p('Signed by both parties.')
const A = 'The supplier shall deliver the goods to the address of the customer.'
const B = 'Delivery takes place on working days only.'
const C = 'The customer inspects the goods on arrival.'
const TERMS = 'Payment is due within thirty days of the invoice.'
const NOTICE = 'Either party may end this agreement with one month of notice.'
const LAW = 'This agreement is governed by the law of the place of delivery.'

const editors: Editor[] = []
afterEach(() => {
  for (const editor of editors.splice(0)) editor.destroy()
})

async function load(bodyXml: string) {
  const parsed = await parseDocx(await buildDocx({ bodyXml }))
  return { parsed, json: blocksToPmDoc(parsed.blocks, readSections(parsed), pmDocOptions(parsed)) }
}

async function combine(originalXml: string, revisedXml: string, options: Partial<CombineOptions>) {
  const original = await load(originalXml)
  const revised = await load(revisedXml)
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    editorProps: { handleScrollToSelection: () => true },
    content: original.json,
  })
  editors.push(editor)
  const summary = combineDocuments(editor, revised.json.content ?? [], {
    author: AUTHOR,
    date: DATE,
    moves: true,
    ...options,
  })
  const save = async () => {
    const plan = pmDocToSavePlan(editor.getJSON() as PmNode, original.parsed.blocks)
    const bytes = await saveDocx(original.parsed, plan.saveBlocks, {})
    const xml = (await parseDocx(bytes)).internal.documentXml
    return /<w:body>([\s\S]*)<w:sectPr/.exec(xml)?.[1] ?? ''
  }
  return { editor, summary, save }
}

const kinds = (editor: Editor) => collectRevisions(editor.state.doc).map((rev) => rev.kind)
const texts = (editor: Editor): string[] => {
  const out: string[] = []
  editor.state.doc.descendants((node) => {
    if (!node.isTextblock) return true
    out.push(node.textContent)
    return false
  })
  return out
}
const xmlTexts = (xml: string): string[] =>
  [...xml.matchAll(/<w:p[ >][\s\S]*?<\/w:p>/g)].map((m) =>
    [...m[0].matchAll(/<w:t[^>]*>([^<]*)<\/w:t>/g)].map((t) => t[1]).join(''),
  )
function resolved(xml: string, mode: 'accept' | 'reject'): string[] {
  const out = applyTrackedChangesXml(xml, mode)
  expect(out.remaining).toBe(0)
  return xmlTexts(out.xml)
}
const moveNames = (xml: string) =>
  [...xml.matchAll(/<w:move(?:From|To)RangeStart [^>]*w:name="([^"]+)"/g)].map((m) => m[1])
const count = (xml: string, re: RegExp) => (xml.match(re) ?? []).length

describe('moves compared into the open document', () => {
  const original = INTRO + p(TERMS) + p(NOTICE) + p(LAW) + SIGNED
  const revised = INTRO + p(NOTICE) + p(LAW) + p(TERMS) + SIGNED
  const plain = (xml: string) => xmlTexts(xml)

  it('a paragraph that changed place is one move, saved as moveFrom and moveTo under one name', async () => {
    const { editor, summary, save } = await combine(original, revised, {})
    expect(summary).toMatchObject({ moves: 1, insertions: 0, deletions: 0 })
    expect(kinds(editor).filter((kind) => kind === 'moveFrom')).toHaveLength(1)
    expect(kinds(editor).filter((kind) => kind === 'moveTo')).toHaveLength(1)
    expect(kinds(editor).filter((kind) => kind === 'ins' || kind === 'del')).toEqual([])
    const body = await save()
    expect(count(body, /<w:moveFrom /g)).toBe(1)
    expect(count(body, /<w:moveTo /g)).toBe(1)
    const names = moveNames(body)
    expect(names).toHaveLength(2)
    expect(names[0]).toBe(names[1])
    expect(resolved(body, 'accept')).toEqual(plain(revised))
    expect(resolved(body, 'reject')).toEqual(plain(original))
  })

  it('accepting in the editor leaves the revised order, rejecting the original', async () => {
    const accepted = await combine(original, revised, {})
    acceptAllRevisions(accepted.editor)
    expect(texts(accepted.editor)).toEqual(plain(revised))
    expect(kinds(accepted.editor)).toEqual([])
    const rejected = await combine(original, revised, {})
    rejectAllRevisions(rejected.editor)
    expect(texts(rejected.editor)).toEqual(plain(original))
    expect(kinds(rejected.editor)).toEqual([])
  })

  it('with Moves off the same difference is a deletion and an insertion', async () => {
    const { editor, summary, save } = await combine(original, revised, { moves: false })
    expect(summary).toMatchObject({ moves: 0, insertions: 1, deletions: 1 })
    expect(kinds(editor)).not.toContain('moveFrom')
    expect(await save()).not.toContain('w:moveFrom')
  })

  it('a sentence that changed place inside its paragraph is a move', async () => {
    const { editor, summary, save } = await combine(
      INTRO + p(`${A} ${B} ${C}`) + SIGNED,
      INTRO + p(`${B} ${A} ${C}`) + SIGNED,
      {},
    )
    expect(summary).toMatchObject({ moves: 1, insertions: 0, deletions: 0 })
    expect(kinds(editor).sort()).toEqual(['moveFrom', 'moveTo'])
    const body = await save()
    expect(count(body, /<w:(?:ins|del) /g)).toBe(0)
    expect(resolved(body, 'accept')[1]).toBe(`${B} ${A} ${C}`)
    expect(resolved(body, 'reject')[1]).toBe(`${A} ${B} ${C}`)
  })

  it('a few words that repeat elsewhere stay a deletion and an insertion', async () => {
    const { summary } = await combine(
      INTRO + p(`Short bit. ${A}`) + SIGNED,
      INTRO + p(`${A} Short bit.`) + SIGNED,
      {},
    )
    expect(summary.moves).toBe(0)
  })

  it('a sentence that went to another table cell is a move', async () => {
    const { summary, save } = await combine(
      INTRO + tbl([[`${A} ${B}`, C]]) + SIGNED,
      INTRO + tbl([[A, `${C} ${B}`]]) + SIGNED,
      { tables: true },
    )
    expect(summary).toMatchObject({ moves: 1, insertions: 0, deletions: 0 })
    const body = await save()
    expect(count(body, /<w:moveFrom /g)).toBe(1)
    expect(count(body, /<w:moveTo /g)).toBe(1)
    expect(resolved(body, 'accept')).toEqual(expect.arrayContaining([A, `${C} ${B}`]))
    expect(resolved(body, 'reject')).toEqual(expect.arrayContaining([`${A} ${B}`, C]))
  })

  it('shown in the revised document, the move reads from the original place to the open one', async () => {
    const { editor, summary } = await combine(revised, original, { openIsRevised: true })
    expect(summary).toMatchObject({ moves: 1, insertions: 0, deletions: 0 })
    const accepted = texts(editor).length
    acceptAllRevisions(editor)
    expect(texts(editor)).toEqual(plain(revised))
    expect(accepted).toBe(plain(revised).length + 1)
  })

  it('under Combine a move is recognised, and text a side already tracks is not relabelled', async () => {
    const beas = `<w:ins w:id="70" ${BEA}>${r(' Bea added these few words here.')}</w:ins>`
    const { editor, summary, save } = await combine(
      original,
      INTRO + p(NOTICE) + p(r(LAW) + beas) + p(TERMS) + SIGNED,
      { keepRevisions: true },
    )
    expect(summary.moves).toBe(1)
    expect(kinds(editor).filter((kind) => kind === 'moveFrom')).toHaveLength(1)
    const body = await save()
    expect(body).toMatch(/<w:ins [^>]*w:author="Bea Revise"/)
    expect(body).not.toMatch(/<w:move(?:From|To) [^>]*w:author="Bea Revise"/)
  })

  it('a move name the document already uses is not taken again', async () => {
    const own =
      `<w:moveFromRangeStart w:id="80" ${BEA} w:name="move1"/><w:moveFrom w:id="81" ${BEA}>${r('Old place of a line. ')}</w:moveFrom><w:moveFromRangeEnd w:id="80"/>` +
      r('Kept words in this paragraph. ') +
      `<w:moveToRangeStart w:id="82" ${BEA} w:name="move1"/><w:moveTo w:id="83" ${BEA}>${r('Old place of a line. ')}</w:moveTo><w:moveToRangeEnd w:id="82"/>`
    const { save, summary } = await combine(
      INTRO + p(own) + p(TERMS) + p(NOTICE) + p(LAW) + SIGNED,
      INTRO +
        p('Kept words in this paragraph. Old place of a line. ') +
        p(NOTICE) +
        p(LAW) +
        p(TERMS) +
        SIGNED,
      {},
    )
    expect(summary.moves).toBe(1)
    const names = moveNames(await save())
    expect(new Set(names).size).toBe(2)
    expect(names.filter((name) => name === 'move1')).toHaveLength(2)
  })
})
