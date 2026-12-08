import { Editor } from '@tiptap/core'
import { afterEach, describe, expect, it, vi } from 'vitest'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { rowSplitCss } from '../src/renderer/pagination-lines'
import { leadLeakCss } from '../src/renderer/components/PaginationPreview'
import type { BlockBox, PageSlice } from '../src/renderer/pagination-types'

const cell = {
  type: 'docTableCell',
  content: [{ type: 'docParagraph', content: [{ type: 'text', text: 'x' }] }],
}
const row = { type: 'docTableRow', content: [cell] }

const liveEditors: Editor[] = []
afterEach(() => {
  for (const editor of liveEditors.splice(0)) editor.destroy()
})

/** a three-row table in a live editor, and what the editor's observer is handed */
function liveTable() {
  const element = document.createElement('div')
  document.body.appendChild(element)
  const editor = new Editor({
    element,
    extensions: editorExtensions,
    content: { type: 'doc', content: [{ type: 'docTable', content: [row, row, row] }] },
  })
  liveEditors.push(editor)
  const el = editor.view.dom.querySelector('table') as HTMLElement
  const observer = (
    editor.view as unknown as { domObserver: { registerMutation(m: MutationRecord): unknown } }
  ).domObserver
  const seen = vi.spyOn(observer, 'registerMutation')
  const block: BlockBox = {
    top: 100,
    height: 500,
    el,
    tableRows: [{ height: 200 }, { height: 200 }, { height: 100 }],
  }
  return { editor, el, block, seen }
}

const rowsSeen = (seen: { mock: { calls: unknown[][] } }) =>
  seen.mock.calls.filter(([m]) => ((m as MutationRecord).target as Element).nodeName === 'TR')
    .length

const settle = () => new Promise((resolve) => setTimeout(resolve, 40))

describe('the print preview stamps rows of the live editor', () => {
  it('the lead-row stamp is not read by the editor as an edit', async () => {
    const { editor, el, block, seen } = liveTable()
    const before = editor.state.doc
    const slices: PageSlice[] = [
      { start: 0, end: 300, section: 0 },
      { start: 300, end: 700, section: 0 },
    ]
    expect(leadLeakCss([block], slices)).toContain('data-pv-lead')
    expect(el.querySelector('tr[data-pv-lead]')).not.toBeNull()
    await settle()
    expect(rowsSeen(seen)).toBe(0)
    expect(editor.state.doc).toBe(before)
  })

  it('the split-row stamp is not read by the editor as an edit', async () => {
    const { editor, el, block, seen } = liveTable()
    const before = editor.state.doc
    const css = rowSplitCss(
      [
        {
          blockTop: 100,
          row: 1,
          rules: [{ from: 320, cell: 0, child: 0, tail: true, hide: true }],
        },
      ],
      [block],
      [{ start: 0 }, { start: 300 }],
    )
    expect(css).toContain('data-pv-split')
    expect(el.querySelector('tr[data-pv-split]')).not.toBeNull()
    await settle()
    expect(rowsSeen(seen)).toBe(0)
    expect(editor.state.doc).toBe(before)
  })
})
