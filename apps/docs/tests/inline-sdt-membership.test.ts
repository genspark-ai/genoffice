import { Editor } from '@tiptap/core'
import { parseDocx } from '@genoffice/docx-engine'
import { expect, it } from 'vitest'
import { inlineRunsXml } from '../../../packages/docx-engine/src/generate'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { blocksToPmDoc, inlineToRuns, type PmNode } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'

const text = (s: string) => `<w:r><w:t>${s}</w:t></w:r>`
const control = (s: string) =>
  '<w:sdt xmlns:x="urn:extension" x:key="same"><w:sdtPr><w:alias w:val="&#22320;&amp;#22320;"/><x:custom/></w:sdtPr>' +
  '<w:sdtEndPr><w:rPr><w:i/></w:rPr></w:sdtEndPr>' +
  `<w:sdtContent x:key="content">${s}</w:sdtContent></w:sdt>`

it('keeps nested and adjacent identical controls distinct across text and format edits', async () => {
  const content = control(text('ab') + control(text('cd')) + text('ef')) + control(text('gh'))
  const doc = await parseDocx(await buildDocx({ bodyXml: '<w:p>' + content + '</w:p>' }))
  const editor = new Editor({
    extensions: editorExtensions,
    content: blocksToPmDoc(doc.blocks) as never,
  })
  try {
    editor.view.dispatch(editor.state.tr.insertText('X', 4))
    editor.view.dispatch(editor.state.tr.addMark(3, 4, editor.schema.marks.bold.create()))
    const xml = inlineRunsXml(inlineToRuns((editor.getJSON() as PmNode).content![0].content!))
    const wrapper = new DOMParser().parseFromString(
      '<p xmlns:w="urn:word">' + xml + '</p>',
      'application/xml',
    )
    const controls = [...wrapper.getElementsByTagNameNS('urn:word', 'sdt')]
    expect(controls.map((el) => el.textContent)).toEqual(['abcXdef', 'cXd', 'gh'])
    expect(controls[1].parentElement?.parentElement).toBe(controls[0])
    expect(controls[2].parentElement).toBe(wrapper.documentElement)
    expect(controls[1].getElementsByTagNameNS('urn:word', 'b')).toHaveLength(1)
    for (const el of controls) {
      expect(el.getAttributeNS('urn:extension', 'key')).toBe('same')
      expect(
        el.getElementsByTagNameNS('urn:word', 'alias')[0].getAttributeNS('urn:word', 'val'),
      ).toBe('地&#22320;')
      expect(el.lastElementChild?.getAttributeNS('urn:extension', 'key')).toBe('content')
      expect(el.children[1].localName).toBe('sdtEndPr')
    }
  } finally {
    editor.destroy()
  }
})

it('round-trips a field and a hyperlink in a control beside an empty control', async () => {
  const field = '<w:fldSimple w:instr="DATE">' + text('November') + '</w:fldSimple>'
  const linked = '<w:hyperlink w:anchor="a">' + text('link') + '</w:hyperlink>'
  const empty = '<w:sdt><w:sdtPr><w:richText/></w:sdtPr><w:sdtContent/></w:sdt>'
  const doc = await parseDocx(
    await buildDocx({
      bodyXml: '<w:p>' + text('before') + control(field + linked) + empty + '</w:p>',
    }),
  )
  const pm = blocksToPmDoc(doc.blocks)
  const xml = inlineRunsXml(inlineToRuns(pm.content![0].content!))
  const result = new DOMParser().parseFromString(
    '<p xmlns:w="urn:word">' + xml + '</p>',
    'application/xml',
  )
  const [rich, blank] = [...result.getElementsByTagNameNS('urn:word', 'sdt')]
  expect(rich.getElementsByTagNameNS('urn:word', 'instrText')[0].textContent?.trim()).toBe('DATE')
  expect(rich.getElementsByTagNameNS('urn:word', 'hyperlink')[0].textContent).toBe('link')
  expect(blank.outerHTML).toContain('<w:richText/>')
  expect(blank.textContent).toBe('')
})

it('retains shared outer membership when typing at an edge and replacing all inner text', async () => {
  const content = control(text('a') + control(text('bc')) + text('d'))
  const doc = await parseDocx(await buildDocx({ bodyXml: '<w:p>' + content + '</w:p>' }))
  const editor = new Editor({
    extensions: editorExtensions,
    content: blocksToPmDoc(doc.blocks) as never,
  })
  try {
    editor.view.dispatch(editor.state.tr.insertText('X', 2))
    editor.view.dispatch(editor.state.tr.insertText('Y', 3, 5))
    editor.commands.setTextSelection({ from: 1, to: 5 })
    editor.commands.unsetAllMarks()
    const xml = inlineRunsXml(inlineToRuns((editor.getJSON() as PmNode).content![0].content!))
    const dom = new DOMParser().parseFromString(
      '<p xmlns:w="urn:word">' + xml + '</p>',
      'application/xml',
    )
    expect([...dom.getElementsByTagNameNS('urn:word', 'sdt')].map((el) => el.textContent)).toEqual([
      'aXYd',
      'Y',
    ])
    editor.view.dispatch(editor.state.tr.delete(3, 4))
    const remaining = inlineRunsXml(inlineToRuns((editor.getJSON() as PmNode).content![0].content!))
    expect(remaining.match(/<w:sdt[\s>]/g)).toHaveLength(1)
  } finally {
    editor.destroy()
  }
})

it('pastes a distinct control without its original document ID', async () => {
  const content = control(text('copy')).replace('<w:sdtPr>', '<w:sdtPr><w:id w:val="942"/>')
  const doc = await parseDocx(await buildDocx({ bodyXml: '<w:p>' + content + '</w:p>' }))
  const editor = new Editor({
    extensions: editorExtensions,
    content: blocksToPmDoc(doc.blocks) as never,
  })
  try {
    editor.commands.setTextSelection({ from: 1, to: 5 })
    const { dom } = editor.view.serializeForClipboard(editor.state.selection.content())
    editor.commands.setTextSelection(5)
    editor.view.pasteHTML(dom.innerHTML, new Event('paste') as ClipboardEvent)
    const xml = inlineRunsXml(inlineToRuns((editor.getJSON() as PmNode).content![0].content!))
    const result = new DOMParser().parseFromString(
      '<p xmlns:w="urn:word">' + xml + '</p>',
      'application/xml',
    )
    const copies = [...result.getElementsByTagNameNS('urn:word', 'sdt')]
    expect(copies.map((el) => el.textContent)).toEqual(['copy', 'copy'])
    expect(copies.map((el) => el.getElementsByTagNameNS('urn:word', 'id').length)).toEqual([1, 0])
  } finally {
    editor.destroy()
  }
})

it('keeps separate control occurrences when paragraphs join and gives a split control a new identity', async () => {
  const same = control(text('B'))
  const first = control(text('AC')).replace('<w:sdtPr>', '<w:sdtPr><w:id w:val="942"/>')
  const doc = await parseDocx(
    await buildDocx({ bodyXml: [first, same, same].map((s) => '<w:p>' + s + '</w:p>').join('') }),
  )
  const editor = new Editor({
    extensions: editorExtensions,
    content: blocksToPmDoc(doc.blocks) as never,
  })
  try {
    const firstSize = editor.state.doc.child(0).nodeSize
    editor.view.dispatch(editor.state.tr.join(firstSize + editor.state.doc.child(1).nodeSize))
    editor.commands.setTextSelection(2)
    editor.commands.splitBlock()
    const blocks = (editor.getJSON() as PmNode).content!
    const all = blocks.map((block) => inlineRunsXml(inlineToRuns(block.content ?? []))).join('')
    const dom = new DOMParser().parseFromString(
      '<p xmlns:w="urn:word">' + all + '</p>',
      'application/xml',
    )
    expect([...dom.getElementsByTagNameNS('urn:word', 'sdt')].map((el) => el.textContent)).toEqual([
      'A',
      'C',
      'B',
      'B',
    ])
    expect(dom.getElementsByTagNameNS('urn:word', 'id')).toHaveLength(1)
  } finally {
    editor.destroy()
  }
})
