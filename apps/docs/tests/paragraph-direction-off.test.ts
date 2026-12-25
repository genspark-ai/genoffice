/**
 * A paragraph that says left-to-right itself (w:bidi switched off) is one
 * state from the file to the screen and back: it is read as such, is not
 * guessed right-to-left again from its style or text, survives the edits that
 * copy a paragraph, is written wherever it was set, and a tracked paragraph
 * formatting change records and restores it.
 */
import { afterEach, describe, expect, it } from 'vitest'
import { Editor } from '@tiptap/core'
import { TextSelection } from '@tiptap/pm/state'
import JSZip from 'jszip'
import { parseDocx, saveDocx } from '@genoffice/docx-engine'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { editorExtensions, textboxParaRtl } from '../src/renderer/editor/extensions'
import { paraRtl } from '../src/renderer/editor/para-layout-spec'
import { blocksToPmDoc, pmDocToSavePlan, type PmNode } from '../src/renderer/editor/convert'
import { effectiveBidi, setParagraphDirection } from '../src/renderer/editor/direction'
import {
  acceptAllRevisions,
  rejectAllRevisions,
  type TrackChangesStorage,
} from '../src/renderer/editor/revisions'

;(globalThis as { CSS?: unknown }).CSS ??= { escape: (s: string) => s }

const ARABIC = 'مرحبا بالعالم'
const OFF = '<w:bidi w:val="0"/>'
const RTL_STYLES =
  '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
  '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/>' +
  '<w:pPr><w:bidi/></w:pPr></w:style></w:styles>'
const p = (pPr: string, text: string) =>
  `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}<w:r><w:t>${text}</w:t></w:r></w:p>`

const editors: Editor[] = []
afterEach(() => {
  for (const editor of editors.splice(0)) editor.destroy()
})

type Parsed = Awaited<ReturnType<typeof parseDocx>>

function edit(parsed: Parsed): Editor {
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
  editors.push(editor)
  editor.view.dispatch(editor.state.tr.setSelection(TextSelection.create(editor.state.doc, 2)))
  return editor
}

async function open(bodyXml: string, stylesXml?: string) {
  const bytes = await buildDocx({ bodyXml, ...(stylesXml ? { stylesXml } : {}) })
  const parsed = await parseDocx(bytes)
  return { bytes, parsed, editor: edit(parsed) }
}

async function save(editor: Editor, parsed: Parsed) {
  const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
  const bytes = await saveDocx(parsed, plan.saveBlocks)
  const xml = await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string')
  return { plan, bytes, xml, body: /<w:body>([\s\S]*?)<w:sectPr/.exec(xml)?.[1] ?? xml }
}

const attrsOf = (editor: Editor, index = 0) => editor.state.doc.child(index).attrs
const drawnRtl = (editor: Editor, index = 0) =>
  (editor.view.dom.querySelectorAll('p')[index] as HTMLElement).style.direction === 'rtl'
const track = (editor: Editor) => {
  const storage = editor.storage.trackChanges as TrackChangesStorage
  storage.enabled = true
  storage.author = 'Dir Reviewer'
}

describe('read', () => {
  it('an own off is not guessed right-to-left from the text, and saves byte for byte', async () => {
    const { bytes, parsed, editor } = await open(p(OFF, ARABIC) + p('', ARABIC))
    expect(attrsOf(editor, 0)).toMatchObject({ bidi: false, bidiOff: true, bidiInferred: false })
    expect(effectiveBidi(attrsOf(editor, 0))).toBe(false)
    expect(drawnRtl(editor, 0)).toBe(false)
    // the neighbour without a w:bidi is still guessed from its text
    expect(attrsOf(editor, 1)).toMatchObject({ bidiOff: false, bidiInferred: true })
    const saved = await save(editor, parsed)
    expect(saved.plan.saveBlocks[0]).toEqual({ kind: 'original', docxIndex: 0 })
    expect(saved.bytes).toEqual(bytes)
  })

  it('an own off is not taken right-to-left by its style', async () => {
    const { editor } = await open(p(OFF, 'plain') + p('', 'inherits'), RTL_STYLES)
    expect(attrsOf(editor, 0)).toMatchObject({
      bidi: false,
      bidiOff: true,
      bidiInherited: false,
      bidiInferred: false,
    })
    expect(drawnRtl(editor, 0)).toBe(false)
    expect(attrsOf(editor, 1)).toMatchObject({ bidiOff: false, bidiInherited: true })
    expect(drawnRtl(editor, 1)).toBe(true)
  })
})

describe('a text box paragraph', () => {
  it('with an own off is not guessed right-to-left, drawn or edited', () => {
    const runs = [{ text: ARABIC }]
    expect(paraRtl({}, runs)).toBe(true)
    expect(paraRtl({ bidi: false }, runs)).toBe(false)
    expect(textboxParaRtl({ attrs: { bidi: null }, textContent: ARABIC })).toBe(true)
    expect(textboxParaRtl({ attrs: { bidi: false }, textContent: ARABIC })).toBe(false)
  })
})

describe('edit and write', () => {
  it.each([
    ['its own w:bidi', '<w:bidi/>'],
    ['only its text', ''],
  ])('a paragraph right-to-left by %s, turned left-to-right, reopens so', async (_, pPr) => {
    const { parsed, editor } = await open(p(pPr, ARABIC))
    expect(effectiveBidi(attrsOf(editor))).toBe(true)
    expect(setParagraphDirection(editor, 'ltr')).toBe(true)
    expect(attrsOf(editor)).toMatchObject({ bidi: false, bidiOff: true, bidiInferred: false })
    const saved = await save(editor, parsed)
    expect(saved.body).toContain(`<w:pPr>${OFF}</w:pPr>`)
    const again = edit(await parseDocx(saved.bytes))
    expect(effectiveBidi(attrsOf(again))).toBe(false)
    expect(drawnRtl(again)).toBe(false)
    // and right-to-left again takes the off back out
    setParagraphDirection(again, 'rtl')
    expect(attrsOf(again)).toMatchObject({ bidi: true, bidiOff: false })
  })

  it('Enter keeps it on both halves, and both are written', async () => {
    const { parsed, editor } = await open(p(OFF, 'plain text'), RTL_STYLES)
    editor.chain().setTextSelection(6).splitBlock().run()
    expect(editor.state.doc.childCount).toBe(2)
    expect(attrsOf(editor, 0).bidiOff).toBe(true)
    expect(attrsOf(editor, 1).bidiOff).toBe(true)
    expect(drawnRtl(editor, 1)).toBe(false)
    const { body } = await save(editor, parsed)
    expect(body.split(OFF).length - 1).toBe(2)
  })

  it('the clipboard keeps it', async () => {
    const { editor } = await open(p(OFF, ARABIC))
    const html = editor.getHTML()
    editor.commands.setContent(html)
    expect(attrsOf(editor)).toMatchObject({ bidi: false, bidiOff: true, bidiInferred: false })
  })

  it('another property changed beside it leaves the off where it is', async () => {
    const { parsed, editor } = await open(p(OFF, 'plain'), RTL_STYLES)
    editor.commands.updateAttributes('docParagraph', { align: 'center' })
    expect((await save(editor, parsed)).body).toContain(
      `<w:pPr>${OFF}<w:jc w:val="center"/></w:pPr>`,
    )
  })
})

describe('tracked paragraph formatting', () => {
  it('records an own off as the old direction; reject restores it, accept keeps the new one', async () => {
    const { parsed, editor } = await open(p(OFF, 'plain'), RTL_STYLES)
    track(editor)
    setParagraphDirection(editor, 'rtl')
    expect(attrsOf(editor)).toMatchObject({ bidi: true, bidiOff: false })
    const saved = await save(editor, parsed)
    expect(saved.body).toMatch(
      /<w:pPr><w:bidi\/><w:pPrChange [^>]*><w:pPr><w:bidi w:val="0"\/><\/w:pPr><\/w:pPrChange><\/w:pPr>/,
    )

    const reparsed = await parseDocx(saved.bytes)
    expect(reparsed.blocks[0].pPrChangeInfo?.old).toMatchObject({ bidi: false })
    const rejected = edit(reparsed)
    rejectAllRevisions(rejected)
    expect(attrsOf(rejected)).toMatchObject({ bidi: false, bidiOff: true, pPrChange: null })
    const afterReject = await save(rejected, reparsed)
    expect(afterReject.body).toContain(`<w:pPr>${OFF}</w:pPr>`)
    expect(afterReject.body).not.toContain('w:pPrChange')

    const accepted = edit(reparsed)
    acceptAllRevisions(accepted)
    expect(attrsOf(accepted)).toMatchObject({ bidi: true, bidiOff: false, pPrChange: null })
    const afterAccept = await save(accepted, reparsed)
    expect(afterAccept.body).toContain('<w:pPr><w:bidi/></w:pPr>')
  })

  it('rejects in the same session to the off it recorded', async () => {
    const { editor } = await open(p(OFF, 'plain'), RTL_STYLES)
    track(editor)
    setParagraphDirection(editor, 'rtl')
    rejectAllRevisions(editor)
    expect(attrsOf(editor)).toMatchObject({ bidi: false, bidiOff: true })
  })

  it('turning a right-to-left paragraph left-to-right is a tracked change that writes the off', async () => {
    const { parsed, editor } = await open(p('<w:bidi/>', ARABIC))
    track(editor)
    setParagraphDirection(editor, 'ltr')
    expect((await save(editor, parsed)).body).toMatch(
      /<w:pPr><w:bidi w:val="0"\/><w:pPrChange [^>]*><w:pPr><w:bidi\/><\/w:pPr><\/w:pPrChange><\/w:pPr>/,
    )
  })

  it('a paragraph that never had an off records none', async () => {
    const { parsed, editor } = await open(p('<w:jc w:val="left"/>', 'plain'))
    track(editor)
    editor.commands.updateAttributes('docParagraph', { align: 'center' })
    expect((await save(editor, parsed)).body).toMatch(
      /<w:pPr><w:jc w:val="center"\/><w:pPrChange [^>]*><w:pPr><w:jc w:val="left"\/><\/w:pPr><\/w:pPrChange><\/w:pPr>/,
    )
  })
})
