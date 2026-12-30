/**
 * A tracked paragraph-format change records the tab stops and the drop cap the
 * paragraph had: the document saves, and rejecting the change, in the same
 * session or from a file, brings them back.
 */
import { afterEach, describe, expect, it } from 'vitest'
import { Editor } from '@tiptap/core'
import { parseDocx, saveDocx } from '@genoffice/docx-engine'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { executeOps } from '../src/renderer/ai/ops'
import { blocksToPmDoc, pmDocToSavePlan, type PmNode } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { rejectAllRevisions } from '../src/renderer/editor/revisions'

const TABS =
  '<w:tabs><w:tab w:val="left" w:pos="1440"/><w:tab w:val="right" w:pos="9000" w:leader="dot"/></w:tabs>'
const DROP_CAP =
  '<w:framePr w:dropCap="drop" w:lines="3" w:wrap="around" w:vAnchor="text" w:hAnchor="text"/>'
const CENTERED = '<w:jc w:val="center"/>'
const record = (old: string) =>
  `<w:pPrChange w:id="5" w:author="A" w:date="2026-01-01T00:00:00Z"><w:pPr>${old}</w:pPr></w:pPrChange>`

const editors: Editor[] = []
afterEach(() => {
  for (const editor of editors.splice(0)) editor.destroy()
})

async function open(pPr: string) {
  const bodyXml = `<w:p><w:pPr>${pPr}</w:pPr><w:r><w:t>Name</w:t></w:r><w:r><w:tab/></w:r><w:r><w:t>Value</w:t></w:r></w:p>`
  const parsed = await parseDocx(await buildDocx({ bodyXml }))
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
  editors.push(editor)
  const savedPPr = async () => {
    const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
    const saved = await parseDocx(await saveDocx(parsed, plan.saveBlocks))
    return /<w:p><w:pPr>([\s\S]*?)<\/w:pPr><w:r>/.exec(saved.internal.documentXml)?.[1]
  }
  return { editor, savedPPr }
}

describe.each([
  ['tab stops', TABS],
  ['a drop cap', DROP_CAP],
])('a tracked format change on a paragraph with %s', (_, own) => {
  it('is saved with them on record, and rejecting it brings them back', async () => {
    const { editor, savedPPr } = await open(own)
    editor.storage.trackChanges.enabled = true
    const target = { blockIndexes: [0] }
    executeOps(editor, [{ op: 'setParagraphFormat', target, align: 'center' }])
    const pPr = await savedPPr()
    expect(pPr).toContain(CENTERED)
    expect(pPr?.split('<w:pPrChange ')[1]).toContain(`<w:pPr>${own}</w:pPr>`)

    rejectAllRevisions(editor)
    expect(await savedPPr()).toBe(own)
  })

  it('that a file holds gives them back when it is rejected', async () => {
    const { editor, savedPPr } = await open(CENTERED + record(own))
    rejectAllRevisions(editor)
    expect(await savedPPr()).toBe(own)
  })
})
