/**
 * TOC page-number persistence: an editor-generated TOC line whose fieldDisplay
 * page was auto-refreshed after repagination must save the refreshed number
 * (the genXml still carries the number from generation time).
 */
import { afterEach, describe, expect, it, vi } from 'vitest'
import { Editor } from '@tiptap/core'
import { generateTocFieldXml, parseDocx } from '@genoffice/docx-engine'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { blocksToPmDoc, pmDocToSavePlan, type PmNode } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import {
  applyTocPageDisplays,
  refreshOutputToc,
  tocBookmarkPages,
} from '../src/renderer/editor/toc-refresh'
import { createModelMeasureWindow } from '../src/renderer/editor/model-measure-window'
import { completedOutputLayout } from '../src/renderer/editor/model-viewport-session'

/** Editors created during the current test; destroyed in afterEach so ProseMirror's
 * DOMObserver timers can't fire after the JSDOM environment is torn down. */
const liveEditors: Editor[] = []

afterEach(() => {
  for (const editor of liveEditors.splice(0)) editor.destroy()
})

async function openBlankDoc() {
  const source = await buildDocx({ bodyXml: '<w:p><w:r><w:t>Body text</w:t></w:r></w:p>' })
  const parsed = await parseDocx(source)
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
  liveEditors.push(editor)
  return { editor, parsed }
}

describe('TOC auto page refresh persistence', () => {
  it('saves the refreshed page number of a generated TOC line', async () => {
    const { editor, parsed } = await openBlankDoc()
    const [xml] = generateTocFieldXml([{ level: 1, text: 'Chapter One', pageNo: 1 }])
    editor.commands.insertContentAt(0, {
      type: 'docProtected',
      attrs: {
        docxIndex: null,
        blockType: 'passthrough',
        label: 'TOC line',
        genXml: xml,
        // repagination auto-refresh moved the heading to page 3
        fieldDisplay: { kind: 'tocLine', left: 'Chapter One', right: '3', level: 1 },
      },
    })
    const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
    const xmlBlock = plan.saveBlocks.find(
      (b) => b.kind === 'xml' && b.xml.includes('Chapter One'),
    ) as { xml: string } | undefined
    expect(xmlBlock).toBeDefined()
    expect(xmlBlock!.xml).toMatch(/<w:t[^>]*>3<\/w:t>/)
    expect(xmlBlock!.xml).not.toMatch(/<w:t[^>]*>1<\/w:t>/)
  })
})

function tocLineNode(title: string, right = '') {
  return {
    type: 'docProtected',
    attrs: {
      docxIndex: null,
      blockType: 'passthrough',
      label: 'TOC line',
      genXml: generateTocFieldXml([{ level: 1, text: title, pageNo: 1 }])[0],
      fieldDisplay: { kind: 'tocLine', left: title, right, level: 1 },
    },
  }
}

function tocRights(editor: Editor): string[] {
  const rights: string[] = []
  editor.state.doc.forEach((node) => {
    const field = node.attrs.fieldDisplay as { kind?: string; right?: string } | null
    if (field?.kind === 'tocLine') rights.push(field.right ?? '')
  })
  return rights
}

describe('applyTocPageDisplays', () => {
  it('saves the page of a plain PAGEREF bookmark without making the entry a hyperlink', async () => {
    const title = 'Summary'
    const [entry] = generateTocFieldXml([{ level: 1, text: title, pageNo: 19 }])
    const pageRef =
      '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
      '<w:r><w:instrText> PAGE</w:instrText></w:r><w:r><w:instrText>REF &quot;Second&quot; </w:instrText></w:r>' +
      '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>19</w:t></w:r>' +
      '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
    const heading = (id: number, name: string) =>
      `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:bookmarkStart w:id="${id}" w:name="${name}"/>` +
      `<w:r><w:t>${title}</w:t></w:r><w:bookmarkEnd w:id="${id}"/></w:p>`
    const parsed = await parseDocx(
      await buildDocx({
        bodyXml:
          entry.replace('<w:r><w:rPr><w:noProof/></w:rPr><w:t>19</w:t></w:r>', pageRef) +
          heading(1, 'First') +
          heading(2, 'Second'),
      }),
    )
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: blocksToPmDoc(parsed.blocks) as never,
    })
    liveEditors.push(editor)
    const pages = tocBookmarkPages(parsed.blocks, {
      blocks: parsed.blocks.map(({ docxIndex }, i) => ({
        docxIndex: docxIndex ?? undefined,
        top: i * 100,
      })),
      cuts: [
        { start: 0, display: 'i' },
        { start: 150, display: 'ii' },
      ],
    })
    const tr = editor.state.tr
    const headings = [1, 2].map((pos) => ({ text: title, level: 1, pos }))
    expect(applyTocPageDisplays(editor.state.doc, tr, headings, ['i', 'ii'], pages)).toBe(true)
    expect(tr.doc.firstChild!.attrs.fieldDisplay.right).toBe('ii')
    expect(tr.doc.firstChild!.attrs.fieldDisplay.anchor).toBeUndefined()
    const unmatched = editor.state.tr
    expect(
      applyTocPageDisplays(
        editor.state.doc,
        unmatched,
        [{ text: 'Unrelated', level: 1, pos: 1 }],
        ['i'],
        pages,
      ),
    ).toBe(false)
    expect(unmatched.doc.firstChild!.attrs.fieldDisplay.right).toBe('19')
  })
  it('invalidates the previous TOC geometry when a paper change keeps the same document', async () => {
    const { editor } = await openBlankDoc()
    const doc = editor.state.doc
    const settings = new AbortController()
    const previous = { layout: { document: doc }, signal: settings.signal, partial: false }
    expect(completedOutputLayout(previous, doc)).toBe(previous.layout)
    settings.abort()
    expect(completedOutputLayout(previous, doc)).toBeUndefined()
    const next = { layout: { document: doc }, signal: new AbortController().signal, partial: true }
    expect(completedOutputLayout(next, doc)).toBeUndefined()
    expect(completedOutputLayout({ ...next, partial: false }, doc)).toBe(next.layout)
  })

  it('refreshes private output with section display numbers, keeping the source and pristine caches', async () => {
    const { editor } = await openBlankDoc()
    const line = tocLineNode('Preface', '19')
    editor.commands.insertContentAt(0, [
      {
        ...line,
        attrs: {
          ...line.attrs,
          fieldDisplay: { ...line.attrs.fieldDisplay, anchor: 'ChapterOne' },
        },
      },
      tocLineNode('Preface', '21'),
      { type: 'docHeading', attrs: { level: 1 }, content: [{ type: 'text', text: 'Preface' }] },
    ] as never)
    const source = editor.state
    const paper = createModelMeasureWindow(document.createElement('div'), source, {
      nodeViews: editor.extensionManager.nodeViews,
    })
    try {
      const view = paper.render(0, source.doc.childCount).view
      const pageText = () =>
        Array.from(view.dom.querySelectorAll('.doc-toc-page'), (el) => el.textContent)
      const geometry = {
        blocks: [
          { top: 120, sourcePos: 2 },
          { top: 250, docxIndex: 7 },
        ],
        cuts: [
          { start: 0, display: 'i' },
          { start: 100, display: 'ii' },
          { start: 200, display: 'A' },
        ],
      }
      const bookmarks = [{ docxIndex: 7, bookmarks: ['ChapterOne'] }]
      refreshOutputToc(view, geometry, bookmarks, undefined, false)
      expect(pageText()).toEqual(['19', '21'])
      refreshOutputToc(view, geometry, bookmarks, undefined, true)
      expect(pageText()).toEqual(['A', 'ii'])
      // The private view may need a second pagination pass after a longer
      // field moves its tail to a new line. A stable pass reads no heights.
      const line = view.dom.querySelector<HTMLElement>('.doc-toc-line')!
      const rect = vi.spyOn(line, 'getBoundingClientRect').mockImplementation(
        () =>
          ({
            height: (line.querySelector('.doc-toc-page')?.textContent?.length ?? 0) > 2 ? 36 : 18,
          }) as DOMRect,
      )
      geometry.cuts[2].display = 'viii'
      expect(refreshOutputToc(view, geometry, bookmarks, undefined, true, true)).toBe(true)
      expect(pageText()).toEqual(['viii', 'ii'])
      rect.mockClear()
      expect(refreshOutputToc(view, geometry, bookmarks, undefined, true, true)).toBe(false)
      expect(rect).not.toHaveBeenCalled()
      // Even when the new result matches the original cached value, the DOM
      // still contains the previous pass's result and must be updated.
      geometry.cuts[2].display = '19'
      geometry.cuts[1].display = '21'
      expect(refreshOutputToc(view, geometry, bookmarks, undefined, true, true)).toBe(true)
      expect(pageText()).toEqual(['19', '21'])

      expect(editor.state).toBe(source)
      expect(tocRights(editor)).toEqual(['19', '21'])
    } finally {
      paper.destroy()
    }
  })

  it('keeps the formatted page string (no Arabic coercion)', async () => {
    const { editor } = await openBlankDoc()
    editor.commands.insertContentAt(0, tocLineNode('Preface', '2'))
    const tr = editor.state.tr
    const changed = applyTocPageDisplays(
      editor.state.doc,
      tr,
      [{ text: 'Preface', level: 1, pos: 0 }],
      ['iv'],
    )
    expect(changed).toBe(true)
    editor.view.dispatch(tr)
    expect(tocRights(editor)).toEqual(['iv'])
  })

  it('assigns duplicate titles their own pages in document order', async () => {
    const { editor } = await openBlankDoc()
    editor.commands.insertContentAt(0, [
      tocLineNode('Summary', '1'),
      tocLineNode('Summary', '1'),
    ] as never)
    const headings = [
      { text: 'Summary', level: 1, pos: 0 },
      { text: 'Summary', level: 1, pos: 10 },
    ]
    const tr = editor.state.tr
    expect(applyTocPageDisplays(editor.state.doc, tr, headings, ['2', '7'])).toBe(true)
    editor.view.dispatch(tr)
    expect(tocRights(editor)).toEqual(['2', '7'])
  })

  it('skips unmeasured headings and reports no change when values match', async () => {
    const { editor } = await openBlankDoc()
    editor.commands.insertContentAt(0, tocLineNode('Chapter', '5'))
    const tr = editor.state.tr
    const changed = applyTocPageDisplays(
      editor.state.doc,
      tr,
      [
        { text: 'Chapter', level: 1, pos: 0 },
        { text: 'Chapter', level: 1, pos: 10 },
      ],
      [undefined, '5'],
    )
    expect(changed).toBe(false)
  })
})
