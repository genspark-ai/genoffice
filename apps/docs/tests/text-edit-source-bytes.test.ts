import { Editor } from '@tiptap/core'
import JSZip from 'jszip'
import { parseDocx, saveDocx } from '@genoffice/docx-engine'
import { expect, it } from 'vitest'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { blocksToPmDoc, pmDocToSavePlan, type PmNode } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'

const COMMENTED =
  '<w:commentRangeStart w:id="0"/><w:r w:rsidR="00AB"><w:t>noted</w:t></w:r><w:commentRangeEnd w:id="0"/>' +
  '<w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="0"/></w:r>'

async function edited(bodyXml: string, edit: (editor: Editor) => void): Promise<string> {
  const parsed = await parseDocx(await buildDocx({ bodyXml }))
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
  edit(editor)
  const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
  editor.destroy()
  const zip = await JSZip.loadAsync(await saveDocx(parsed, plan.saveBlocks))
  return zip.file('word/document.xml')!.async('string')
}

const body = `<w:p w:rsidR="00CD"><w:r><w:t xml:space="preserve">one two </w:t></w:r>${COMMENTED}</w:p>`

it('typing keeps the rest of the paragraph as it was in the file', async () => {
  const xml = await edited(body, (e) => e.view.dispatch(e.state.tr.insertText('X', 4)))
  expect(xml).toContain(body.replace('one two', 'oneX two'))
})

it('typing inside a content control keeps the control and the paragraph', async () => {
  const control = `<w:sdt><w:sdtPr><w:tag w:val="t"/></w:sdtPr><w:sdtContent>${body}</w:sdtContent></w:sdt>`
  const xml = await edited(control, (e) => e.view.dispatch(e.state.tr.insertText('X', 4)))
  expect(xml).toContain(control.replace('one two', 'oneX two'))
})

it('formatting changed together with the text is saved', async () => {
  const xml = await edited(body, (e) => {
    e.view.dispatch(e.state.tr.insertText('X', 4))
    e.view.dispatch(e.state.tr.addMark(1, 4, e.schema.marks.bold.create()))
  })
  expect(xml).toContain('<w:b/>')
  expect(xml).toContain('X two ')
})

it('a comment removed together with a text edit leaves no anchor', async () => {
  const xml = await edited(body, (e) => {
    const { doc, schema } = e.state
    e.view.dispatch(e.state.tr.removeMark(0, doc.content.size, schema.marks.comment))
    e.view.dispatch(e.state.tr.insertText('X', 4))
  })
  expect(xml).toContain('oneX two noted')
  expect(xml).not.toMatch(/<w:comment(?:Range|Reference)/)
})

it('a split paragraph writes its permission markers once', async () => {
  const open = `<w:p><w:permStart w:id="7" w:edGrp="everyone"/><w:r><w:t>one two</w:t></w:r><w:permEnd w:id="7"/></w:p>`
  const xml = await edited(open, (e) => e.view.dispatch(e.state.tr.split(4)))
  expect(xml.match(/<w:permStart/g)).toHaveLength(1)
  expect(xml.match(/<w:permEnd/g)).toHaveLength(1)
})
