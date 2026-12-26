import { afterEach, describe, expect, it, vi } from 'vitest'
import { Editor } from '@tiptap/core'
import { nextDefaultLabel } from '@genoffice/agent-core/redact-core'
import { parseDocx, saveDocx } from '@genoffice/docx-engine'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { buildDocumentContext } from '../src/renderer/ai/protocol'
import { blocksToPmDoc, pmDocToSavePlan, type PmNode } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { redactLabelsInFile, redactionLabelIn } from '../src/renderer/editor/redaction'
import { hfContents, type HfSectionState } from '../src/renderer/hf-sections'

/**
 * A span hidden under the default name, as far as the request the model gets and
 * through the file: the name goes to the model, so it must not carry the words.
 */

const PHONE = '13800138000'
const editors: Editor[] = []
afterEach(() => editors.splice(0).forEach((editor) => editor.destroy()))

const next = (...parts: unknown[]) =>
  nextDefaultLabel('Hidden content', [], redactLabelsInFile(...parts))

async function open(bytes: Uint8Array): Promise<{
  editor: Editor
  parsed: Awaited<ReturnType<typeof parseDocx>>
}> {
  const parsed = await parseDocx(bytes)
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
  editors.push(editor)
  return { editor, parsed }
}

function find(editor: Editor, text: string): { from: number; to: number } {
  let from = -1
  editor.state.doc.descendants((node, pos) => {
    const at = node.isText ? node.text!.indexOf(text) : -1
    if (from < 0 && at >= 0) from = pos + at
  })
  expect(from).toBeGreaterThan(0)
  return { from, to: from + text.length }
}

/** what accepting the dialog as it opens does */
function hide(editor: Editor, text: string): string {
  const label = next(editor.getJSON())
  editor.chain().setTextSelection(find(editor, text)).setRedaction(label).run()
  return label
}

const file = () =>
  buildDocx({
    bodyXml:
      `<w:p><w:r><w:t>Call ${PHONE} now</w:t></w:r></w:p>` +
      '<w:p><w:r><w:t>Ship to Pudong today</w:t></w:r></w:p>' +
      '<w:p><w:r><w:t>Price is 4200 net</w:t></w:r></w:p>',
  })

describe('hiding under the default name', () => {
  it('keeps the words out of the context the model gets, and names each place anew', async () => {
    const { editor } = await open(await file())
    expect(hide(editor, PHONE)).toBe('Hidden content 1')
    expect(hide(editor, 'Pudong')).toBe('Hidden content 2')
    const context = buildDocumentContext(editor)
    expect(context).not.toContain(PHONE)
    expect(context).not.toContain('Pudong')
    expect(context).toContain('{{Hidden content 1}}')
    expect(context).toContain('{{Hidden content 2}}')
  })

  it('goes on counting after a save and a reopen, and keeps the stored names', async () => {
    const { editor, parsed } = await open(await file())
    hide(editor, PHONE)
    hide(editor, 'Pudong')
    const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
    const again = await open(await saveDocx(parsed, plan.saveBlocks))
    const { from, to } = find(again.editor, PHONE)
    expect(redactionLabelIn(again.editor, from, to)).toBe('Hidden content 1')
    expect(hide(again.editor, '4200')).toBe('Hidden content 3')
    expect(buildDocumentContext(again.editor)).not.toContain(PHONE)
  })

  it('counts names that only the runs of a header, a text box or a table carry', () => {
    const rawRPr = '<w:rPr><go:redact w:label="Hidden content 6"/></w:rPr>'
    expect(next({ edits: { a: { paras: [{ runs: [{ text: 'x', rawRPr }] }] } } })).toBe(
      'Hidden content 7',
    )
  })

  it('counts names of every header and footer part, and none that only the opened body has', () => {
    const paras = (n: number) => [
      { runs: [{ rawRPr: `<w:rPr><go:redact w:label="Hidden content ${n}"/></w:rPr>` }] },
    ]
    const state = (parsed: object) =>
      hfContents({ sections: [], edits: {}, links: {}, parsed } as unknown as HfSectionState)
    expect(next(state({ hfParts: { 'word/header1.xml': { paras: paras(4) } } }))).toBe(
      'Hidden content 5',
    )
    expect(next(state({ footerEven: { paras: paras(2) } }))).toBe('Hidden content 3')
    // the editor holds the body as it is now; the one that was opened may name what is gone
    expect(next(state({ blocks: [{ paras: paras(8) }] }))).toBe('Hidden content 1')
  })

  it('does not walk the bytes of a file or a picture', () => {
    const bytes = new Uint8Array(1024)
    const values = vi.spyOn(Object, 'values')
    try {
      redactLabelsInFile({ image: { bytes } }, bytes)
      expect(values.mock.calls.some(([value]) => (value as unknown) === bytes)).toBe(false)
    } finally {
      values.mockRestore()
    }
  })

  it('has no stored name for a range that is only partly hidden', async () => {
    const { editor } = await open(await file())
    hide(editor, PHONE)
    const { from, to } = find(editor, PHONE)
    expect(redactionLabelIn(editor, from - 2, to)).toBeNull()
  })
})
