import { describe, expect, it } from 'vitest'
import { Editor } from '@tiptap/core'
import { parseDocx, saveDocx } from '@genoffice/docx-engine'
import { blocksToPmDoc, pmDocToSavePlan, type PmNode } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import {
  buildDocx,
  IMAGE_PARAGRAPH_XML,
} from '../../../packages/docx-engine/tests/helpers/build-docx'

const para = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`
const cell = (content: string, tcPr = '') => `<w:tc><w:tcPr>${tcPr}</w:tcPr>${content}</w:tc>`
const row = (...cells: string[]) => `<w:tr>${cells.join('')}</w:tr>`
const table = (...rows: string[]) =>
  `<w:tbl><w:tblPr/><w:tblGrid>${'<w:gridCol w:w="2000"/>'.repeat(4)}</w:tblGrid>${rows.join('')}</w:tbl>`
const alternate = (xml: string) =>
  `<mc:AlternateContent><mc:Choice Requires="wps">${xml}</mc:Choice><mc:Fallback>${xml}</mc:Fallback></mc:AlternateContent>`
const box = (xml: string) =>
  `<w:p><w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" style="width:90pt;height:30pt"><v:textbox><w:txbxContent>${xml}<w:p/></w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p>`
const control = (xml: string) => `<w:sdt><w:sdtPr/><w:sdtContent>${xml}</w:sdtContent></w:sdt>`
const marker = '<w:permStart w:id="1" w:ed="Eva &lt;eva@example.org>"/><w:permEnd w:id="1"/>'
const merged = cell(para('Total'), '<w:hMerge w:val="restart"/>') + cell('<w:p/>', '<w:hMerge/>')
const other = cell(para('88'))
const typed = cell(para('Ada'))
const filled = table(row(other, other))
const bold =
  '<w:p w:rsidR="00A1"><w:pPr><w:jc w:val="center"/></w:pPr><w:bookmarkStart w:id="0" w:name="a"/>' +
  '<w:r><w:t>By:</w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>Ada</w:t></w:r><w:bookmarkEnd w:id="0"/></w:p>'
const inner = (before: string) => table(row(cell(before + table(row(typed, other)) + '<w:p/>')))

/** the table saved after `edit`, as its XML reads when the file is opened again */
async function save(bodyXml: string, edit: (editor: Editor, at: number) => void): Promise<string> {
  const docRootExtraAttrs =
    'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" ' +
    'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"'
  const parsed = await parseDocx(await buildDocx({ bodyXml, docRootExtraAttrs, withImage: true }))
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
  let at = -1
  editor.state.doc.descendants((node, pos) => {
    if (node.text === 'Ada') at = pos
  })
  edit(editor, at)
  const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
  editor.destroy()
  return (await parseDocx(await saveDocx(parsed, plan.saveBlocks))).blocks[0].originalXml!
}

describe('an edit in a table lands in the cell it was made in', () => {
  it.each([
    ['cells merged with w:hMerge before it', table(row(merged, other, typed))],
    ['a picture in the cell before it', table(row(merged, cell(IMAGE_PARAGRAPH_XML), typed))],
    ['a row without cells', table('<w:tr/>', row(other), row(typed))],
    ['an alternate cell before it', table(row(alternate(other), other, typed))],
    ['an alternate row before it', table(alternate(row(other)), row(other), row(typed))],
    ['a quoted > in a marker before it', table(row(other, marker, typed))],
    [
      'a line break inside its tag',
      table(row(merged, other, typed.replace('<w:tc>', '<w:tc\n w:id="a">'))),
    ],
    ['a merge that starts after another cell', table(row(other, merged, typed))],
    ['a first cell marked as merged', table(row(cell(para('88'), '<w:hMerge/>'), typed))],
    ['content controls around row and cell', table(control(row(merged, control(typed))))],
    ['another table in alternate content', inner(alternate(table(row(other, other))))],
    ['another table in a text box', inner(box(table(row(other, other))))],
    ['a table without rows', inner(table())],
    [
      'its inner table in a content control',
      table(row(cell(control(table(row(typed, other))) + '<w:p/>'))),
    ],
    ['a table below it in the cell', table(row(cell(para('Ada') + filled + '<w:p/>'), other))],
    ['a table above it in the cell', table(row(cell(filled + bold + filled), other))],
    ['all of it in an inner table', table(row(cell(table(row(merged, other, typed)) + '<w:p/>')))],
  ])('with %s', async (name, xml) => {
    const saved = await save(xml, (editor, at) => {
      if (at >= 0) editor.view.dispatch(editor.state.tr.insertText('X', at + 1))
      else
        editor.state.doc.descendants((node, pos) => {
          if (node.type.name !== 'docNestedTable') return
          const { model } = node.attrs
          const cells = model.rows[0].map((c: { paras: string[] }) =>
            c.paras[0] === 'Ada' ? { ...c, paras: ['AXda'], richParas: undefined } : c,
          )
          const attrs = { model: { ...model, rows: [cells] } }
          editor.view.dispatch(editor.view.state.tr.setNodeMarkup(pos, undefined, attrs))
        })
    })
    expect(saved.replace(' xml:space="preserve"', ''), name).toBe(xml.replace('Ada', 'AXda'))
  })
})
