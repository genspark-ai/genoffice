import { readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { Editor } from '@tiptap/core'
import { NodeSelection, TextSelection } from '@tiptap/pm/state'
import { parseDocx, saveDocx } from '@genoffice/docx-engine'
import { expect, it } from 'vitest'
import { blocksToPmDoc, pmDocToSavePlan, type PmNode } from '../src/renderer/editor/convert'
import { addBookmark, collectBookmarks, goToBookmark } from '../src/renderer/editor/cross-reference'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { setMathClipboardDocument } from '../src/renderer/editor/math-clipboard'
import { inlineEquationNodeJson } from '../src/renderer/editor/equation'
import { editorExtensions } from '../src/renderer/editor/extensions'

it('preserves a MathType-authored number and reference while converting the equation', async () => {
  // One fresh equation in Word, created using MathType's Right-numbered and Insert Reference
  // commands. The bookmark spans the printed number inside MTPlaceRef.
  const bytes = await readFile(join(__dirname, 'fixtures', 'mathtype-numbered-word.docx'))
  const parsed = await parseDocx(bytes)
  const [equation, reference] = parsed.blocks
  const number = equation.runs?.find((run) => run.text === '(1.1)')
  expect(number?.mathTypeFieldXml).toMatch(/MTPlaceRef.*<w:bookmarkStart\b[^>]*ZEqnNum/s)
  expect(number?.mathTypeFieldXml).toMatch(/<w:bookmarkEnd\b.*fldCharType="end"/s)
  expect(reference.originalXml).toMatch(/GOTOBUTTON ZEqnNum.*REF ZEqnNum/s)

  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks),
  })
  try {
    const [bookmark] = collectBookmarks(editor.state.doc)
    expect(bookmark).toMatchObject({ name: expect.stringMatching(/^ZEqnNum/), preview: '(1.1)' })
    expect(reference.originalXml).toContain(`REF ${bookmark.name} `)
    let pos = -1
    editor.state.doc.descendants((node, at) => {
      if (node.type.name === 'docInlineMath' && node.attrs.oleXml) pos = at
    })
    expect(pos).toBeGreaterThan(0)
    const formula = editor.state.doc.nodeAt(pos)!
    editor.view.dispatch(
      editor.state.tr.setNodeMarkup(
        pos,
        undefined,
        inlineEquationNodeJson(formula.attrs.latex).attrs,
      ),
    )
    const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
    const saved = await parseDocx(await saveDocx(parsed, plan.saveBlocks))
    const [reopened, savedRef] = saved.blocks
    expect(reopened.runs?.find((run) => run.math)?.math?.omml).toContain('<m:oMath>')
    expect(reopened.originalXml).not.toContain('<w:object')
    expect(reopened.runs?.find((run) => run.text === '(1.1)')?.mathTypeFieldXml).toBe(
      number!.mathTypeFieldXml,
    )
    expect(savedRef.originalXml).toBe(reference.originalXml)
  } finally {
    editor.destroy()
  }
})

async function sampleEditor() {
  const parsed = await parseDocx(
    await readFile(join(__dirname, 'fixtures', 'mathtype-numbered-word.docx')),
  )
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks),
  })
  setMathClipboardDocument(editor, parsed.blocks)
  return { editor, parsed }
}

function pasteAtEnd(editor: Editor, html: string): void {
  const tr = editor.state.tr
  tr.insert(
    tr.doc.content.size,
    editor.schema.nodes.docParagraph.create(null, editor.schema.text('Here: ')),
  )
  editor.view.dispatch(tr.setSelection(TextSelection.create(tr.doc, tr.doc.content.size - 1)))
  expect(editor.view.pasteHTML(html, new Event('paste') as ClipboardEvent)).toBe(true)
}

it.each(['copy', 'cut'])(
  '%s and paste a complete numbered paragraph in the source file',
  async (how) => {
    const { editor, parsed } = await sampleEditor()
    try {
      const [anchor] = collectBookmarks(editor.state.doc)
      editor.view.dispatch(editor.state.tr.setSelection(NodeSelection.create(editor.state.doc, 0)))
      const { dom } = editor.view.serializeForClipboard(editor.state.selection.content())
      if (how === 'cut') editor.commands.deleteSelection()
      pasteAtEnd(editor, dom.innerHTML)
      expect(collectBookmarks(editor.state.doc).map((b) => b.name)).toEqual([anchor.name])

      const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
      const saved = await parseDocx(await saveDocx(parsed, plan.saveBlocks))
      const xml = saved.blocks.map((block) => block.originalXml ?? '').join('')
      expect(xml.match(/<w:bookmarkStart\b/g)).toHaveLength(1)
      expect(xml.match(/<w:bookmarkEnd\b/g)).toHaveLength(1)
      expect(xml).toContain(`REF ${anchor.name} `)
      const formulas = saved.blocks.flatMap((b) => (b.runs ?? []).filter((r) => r.math))
      expect(formulas.map((r) => r.text)).toEqual(how === 'copy' ? ['x', 'x'] : ['x'])
      expect(formulas.map((r) => Boolean(r.math?.oleXml))).toEqual(
        how === 'copy' ? [true, false] : [true],
      )
      expect(formulas[0].math?.oleXml).toBe(
        parsed.blocks[0].runs?.find((r) => r.math)?.math?.oleXml,
      )
      expect(
        saved.blocks.flatMap((b) => (b.runs ?? []).filter((r) => r.text === '(1.1)')),
      ).toHaveLength(how === 'copy' ? 2 : 1)
    } finally {
      editor.destroy()
    }
  },
)

it('preserves incoming and destination bookmark targets when their numeric ids collide', async () => {
  const { editor: source } = await sampleEditor()
  const targetFile = await parseDocx(
    await buildDocx({
      bodyXml:
        "<w:p><w:bookmarkStart w:id = '0' w:name='_RefOther'/><w:r><w:t>Target</w:t></w:r><w:bookmarkEnd w:id = '0'/></w:p>",
    }),
  )
  const target = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: blocksToPmDoc(targetFile.blocks),
  })
  setMathClipboardDocument(target, targetFile.blocks)
  try {
    const [anchor] = collectBookmarks(source.state.doc)
    goToBookmark(source, anchor)
    const { dom } = source.view.serializeForClipboard(source.state.selection.content())
    pasteAtEnd(target, dom.innerHTML)
    const tr = target.state.tr
    tr.insert(
      tr.doc.content.size,
      target.schema.nodes.docParagraph.create(null, target.schema.text('Other')),
    )
    target.view.dispatch(tr.setSelection(TextSelection.create(tr.doc, tr.doc.content.size - 1)))
    expect(addBookmark(target, 'Another')).toBe(true)
    const plan = pmDocToSavePlan(target.getJSON() as PmNode, targetFile.blocks)
    const saved = await parseDocx(await saveDocx(targetFile, plan.saveBlocks))
    const xml = saved.blocks.map((b) => b.originalXml).join('')
    for (const name of ['_RefOther', anchor.name, 'Another'])
      expect(xml).toMatch(new RegExp(`w:name=["']${name}["']`))
    const ids = [...xml.matchAll(/<w:bookmarkStart\b[^>]*\bw:id\s*=\s*["'](\d+)["']/g)].map(
      (m) => m[1],
    )
    expect(ids).toHaveLength(3)
    expect(new Set(ids).size).toBe(3)
    const ends = [...xml.matchAll(/<w:bookmarkEnd\b[^>]*\bw:id\s*=\s*["'](\d+)["']/g)].map(
      (m) => m[1],
    )
    expect(ends.sort()).toEqual(ids.sort())
  } finally {
    source.destroy()
    target.destroy()
  }
})

it('pastes native math if the embedding was cut before the file was saved', async () => {
  const { editor, parsed } = await sampleEditor()
  try {
    editor.view.dispatch(editor.state.tr.setSelection(NodeSelection.create(editor.state.doc, 0)))
    const { dom } = editor.view.serializeForClipboard(editor.state.selection.content())
    editor.commands.deleteSelection()
    const cut = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
    const next = await parseDocx(await saveDocx(parsed, cut.saveBlocks))
    editor.commands.setContent(blocksToPmDoc(next.blocks))
    setMathClipboardDocument(editor, next.blocks)
    pasteAtEnd(editor, dom.innerHTML)
    const pasted = pmDocToSavePlan(editor.getJSON() as PmNode, next.blocks)
    const saved = await parseDocx(await saveDocx(next, pasted.saveBlocks))
    const formulas = saved.blocks.flatMap((b) => (b.runs ?? []).filter((r) => r.math))
    expect(formulas.map((r) => r.text)).toEqual(['x'])
    expect(formulas[0].math?.oleXml).toBeUndefined()
    expect(saved.blocks.some((b) => b.originalXml?.includes('<m:oMath>'))).toBe(true)
  } finally {
    editor.destroy()
  }
})
