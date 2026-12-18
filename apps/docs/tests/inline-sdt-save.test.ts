import { Editor } from '@tiptap/core'
import { parseDocx, saveDocx } from '@genoffice/docx-engine'
import JSZip from 'jszip'
import { expect, it } from 'vitest'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { blocksToPmDoc, pmDocToSavePlan, type PmNode } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'

const word = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

async function paragraph(bytes: Uint8Array) {
  const part = (await JSZip.loadAsync(bytes)).file('word/document.xml')!
  const xml = new DOMParser().parseFromString(await part.async('string'), 'application/xml')
  return xml.getElementsByTagNameNS(word, 'p')[0]
}

it('preserves the adjacent Word form control when editing the label and saving twice', async () => {
  const font = '<w:rPr><w:rFonts w:asciiTheme="minorEastAsia"/><w:sz w:val="28"/></w:rPr>'
  const properties =
    '<w:sdtPr><w:alias w:val="&#x5730;&#x5740;"/><w:tag w:val="address"/><w:id w:val="123"/>' +
    '<w:placeholder><w:docPart w:val="DefaultPlaceholder"/></w:placeholder><w:text/></w:sdtPr>'
  const control =
    '<w:sdt>' +
    properties +
    '<w:sdtEndPr>' +
    font +
    '</w:sdtEndPr>' +
    '<w:sdtContent><w:r>' +
    font +
    '<w:t xml:space="preserve">    </w:t></w:r></w:sdtContent></w:sdt>'
  let bytes = await buildDocx({
    bodyXml:
      '<w:p><w:pPr><w:spacing w:line="360" w:lineRule="auto"/></w:pPr>' +
      '<w:r>' +
      font +
      '<w:t>Address</w:t></w:r>' +
      control +
      '</w:p>',
  })
  const original = await paragraph(bytes)
  let label = 'Address'
  for (const prefix of ['New ', 'Updated ']) {
    const parsed = await parseDocx(bytes)
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: blocksToPmDoc(parsed.blocks) as never,
    })
    try {
      editor.view.dispatch(editor.state.tr.insertText(prefix, 1))
      const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
      bytes = await saveDocx(parsed, plan.saveBlocks)
    } finally {
      editor.destroy()
    }
    label = prefix + label
    const saved = await paragraph(bytes)
    expect(saved.textContent).toBe(label + '    ')
    const controls = saved.getElementsByTagNameNS(word, 'sdt')
    expect(controls).toHaveLength(1)
    expect(controls[0].isEqualNode(original.getElementsByTagNameNS(word, 'sdt')[0])).toBe(true)
    expect(saved.firstElementChild?.isEqualNode(original.firstElementChild)).toBe(true)
    const labelRun = saved.getElementsByTagNameNS(word, 'r')[0]
    expect(labelRun.parentElement).toBe(saved)
    expect(
      labelRun.firstElementChild?.isEqualNode(
        original.getElementsByTagNameNS(word, 'r')[0].firstElementChild,
      ),
    ).toBe(true)
  }
})
