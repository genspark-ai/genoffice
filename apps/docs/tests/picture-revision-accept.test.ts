/**
 * Word writes a replaced figure as a deleted picture paragraph followed by an
 * inserted one.
 * Accept All keeps the new figure and removes the old one, Reject All the
 * reverse, and the saved file holds the kept picture with no change markers.
 */
import { Editor } from '@tiptap/core'
import { parseDocx, saveDocx } from '@genoffice/docx-engine'
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import {
  buildDocx,
  IMAGE_PARAGRAPH_XML,
} from '../../../packages/docx-engine/tests/helpers/build-docx'
import { blocksToPmDoc, pmDocToSavePlan, type PmNode } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { acceptAllRevisions, rejectAllRevisions } from '../src/renderer/editor/revisions'

const DRAWING_RUN = IMAGE_PARAGRAPH_XML.replace(/^<w:p>/, '').replace(/<\/w:p>$/, '')
const pictureParagraph = (kind: 'ins' | 'del', cx: string) =>
  `<w:p><w:pPr><w:jc w:val="center"/><w:rPr><w:${kind} w:id="8" w:author="A" w:date="2026-11-26T00:00:00Z"/></w:rPr></w:pPr>` +
  `<w:${kind} w:id="7" w:author="A" w:date="2026-11-26T00:00:00Z">${DRAWING_RUN.replace('cx="914400"', `cx="${cx}"`)}</w:${kind}></w:p>`

async function open() {
  const source = await buildDocx({
    bodyXml:
      '<w:p><w:r><w:t>Before</w:t></w:r></w:p>' +
      pictureParagraph('del', '111111') +
      pictureParagraph('ins', '222222') +
      '<w:p><w:r><w:t>After</w:t></w:r></w:p>',
    withImage: true,
  })
  const parsed = await parseDocx(source)
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
  const save = async () => {
    const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
    const bytes = await saveDocx(parsed, plan.saveBlocks)
    return (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string')
  }
  return { editor, save }
}

describe('a replaced figure under Accept All / Reject All', () => {
  it('Accept All keeps the inserted figure only, without markers', async () => {
    const { editor, save } = await open()
    acceptAllRevisions(editor)
    const pictures: string[] = []
    editor.state.doc.forEach((n) => {
      if (n.type.name === 'docProtected') pictures.push(String(n.attrs.blockRevision ?? 'none'))
    })
    expect(pictures).toEqual(['none'])
    const xml = await save()
    expect(xml.match(/<w:drawing>/g)?.length).toBe(1)
    expect(xml).toContain('cx="222222"')
    expect(xml).not.toContain('cx="111111"')
    expect(xml).not.toMatch(/<w:(?:ins|del)\b/)
    editor.destroy()
  })

  it('Reject All keeps the deleted figure only, without markers', async () => {
    const { editor, save } = await open()
    rejectAllRevisions(editor)
    const xml = await save()
    expect(xml.match(/<w:drawing>/g)?.length).toBe(1)
    expect(xml).toContain('cx="111111"')
    expect(xml).not.toContain('cx="222222"')
    expect(xml).not.toMatch(/<w:(?:ins|del)\b/)
    editor.destroy()
  })
})
