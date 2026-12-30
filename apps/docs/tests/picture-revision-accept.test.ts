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
import { revisionAuthorCss } from '../src/renderer/editor/revision-filters'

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

const names = (editor: Editor): string[] => {
  const out: string[] = []
  editor.state.doc.forEach((n) => out.push(n.textContent || n.firstChild?.type.name || n.type.name))
  return out
}

describe('a replaced figure under Accept All / Reject All', () => {
  it('Accept All keeps the inserted figure only, without markers', async () => {
    const { editor, save } = await open()
    acceptAllRevisions(editor)
    const pictures: string[][] = []
    editor.state.doc.descendants((n) => {
      if (n.type.name === 'docInlineImage') pictures.push(n.marks.map((m) => m.type.name))
    })
    expect(pictures.map((marks) => marks.filter((m) => m === 'ins' || m === 'del'))).toEqual([[]])
    expect(names(editor)).toEqual(['Before', 'docInlineImage', 'After'])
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
    expect(names(editor)).toEqual(['Before', 'docInlineImage', 'After'])
    const xml = await save()
    expect(xml.match(/<w:drawing>/g)?.length).toBe(1)
    expect(xml).toContain('cx="111111"')
    expect(xml).not.toContain('cx="222222"')
    expect(xml).not.toMatch(/<w:(?:ins|del)\b/)
    editor.destroy()
  })

  it("marks the pictures for the Markup views, in their authors' ink", async () => {
    const { editor } = await open()
    const marked = [...editor.view.dom.querySelectorAll<HTMLElement>('.doc-del, .doc-ins')]
    expect(marked.every((span) => span.querySelector('img.doc-inline-img'))).toBe(true)
    expect(
      marked.map((span) => [span.className, span.dataset.delAuthor, span.dataset.insAuthor]),
    ).toEqual([
      ['doc-del', 'A', undefined],
      ['doc-ins', undefined, 'A'],
    ])
    // the deleted figure's paragraph goes with it
    const paragraphs = [...editor.view.dom.querySelectorAll<HTMLElement>('p.doc-p-pic-one')]
    expect(paragraphs.map((p) => p.classList.contains('doc-para-mark-del'))).toEqual([true, false])
    // a second author's ink and the author filter reach the pictures too
    const css = revisionAuthorCss(['X', 'A'], ['A'])
    expect(css).toMatch(
      /\.doc-del\[data-del-author="A"\]:not\(\.doc-move-from\)[^{]*\{--docs-paper-rev-ink/,
    )
    expect(css).toContain('.doc-del[data-del-author="A"]{display:none}')
    expect(css).toContain('.doc-ins[data-ins-author="A"] .doc-inline-pic::after{content:none}')
    // and the floating picture blocks
    expect(css).toContain('.doc-protected[data-del-author="A"]{--docs-paper-rev-ink')
    expect(css).toContain(`.doc-protected[data-block-rev='del'][data-del-author="A"]{display:none}`)
    editor.destroy()
  })
})
