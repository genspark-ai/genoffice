import { readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { Editor } from '@tiptap/core'
import { parseDocx, saveDocx } from '@genoffice/docx-engine'
import { expect, it } from 'vitest'
import { blocksToPmDoc, pmDocToSavePlan, type PmNode } from '../src/renderer/editor/convert'
import { collectBookmarks } from '../src/renderer/editor/cross-reference'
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
