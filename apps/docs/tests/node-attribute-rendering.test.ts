import { afterEach, describe, expect, it } from 'vitest'
import { Editor, type AnyExtension } from '@tiptap/core'
import { editorExtensions, editorExtensionsAsDeclared } from '../src/renderer/editor/extensions'

const live: Editor[] = []
afterEach(() => {
  for (const editor of live.splice(0)) editor.destroy()
})

const para = (text: string, attrs: Record<string, unknown> = {}) => ({
  type: 'docParagraph',
  attrs,
  ...(text ? { content: [{ type: 'text', text }] } : {}),
})
const content = {
  type: 'doc',
  content: [
    para('plain'),
    para('centred, spaced', { align: 'center', spaceBeforeTwips: 240, styleId: 'Title' }),
    { type: 'docHeading', attrs: { level: 2 }, content: [{ type: 'text', text: 'heading' }] },
    {
      type: 'docListItem',
      attrs: { ordered: true, level: 0 },
      content: [{ type: 'text', text: 'item' }],
    },
    {
      type: 'docTable',
      content: [
        {
          type: 'docTableRow',
          attrs: { repeatHeader: true, heightTwips: 400 },
          content: [
            { type: 'docTableCell', content: [para('a')] },
            { type: 'docTableHeader', content: [para('b', { align: 'right' })] },
          ],
        },
        {
          type: 'docTableRow',
          content: [{ type: 'docTableCell', attrs: { colspan: 2 }, content: [para('wide')] }],
        },
      ],
    },
    para(''),
  ],
}

function htmlWith(extensions: AnyExtension[]): string {
  const editor = new Editor({ element: document.createElement('div'), extensions, content })
  live.push(editor)
  return editor.view.dom.innerHTML
}

describe('nodes that write their own element', () => {
  it('render the same HTML without the default rendering of their attributes', () => {
    const html = htmlWith(editorExtensions)
    expect(html).toBe(htmlWith(editorExtensionsAsDeclared))
    expect(html).toContain('<table')
    expect(html).toContain('data-repeat-header="1"')
  })

  it('keep the default rendering wherever renderHTML takes HTMLAttributes', () => {
    const render = (ext: AnyExtension) => (ext.config as { renderHTML?: unknown }).renderHTML
    const usesThem = (ext: AnyExtension) => String(render(ext) ?? '').includes('HTMLAttributes')
    const nodes = editorExtensionsAsDeclared.filter(
      (e) => e.type === 'node' && typeof render(e) === 'function',
    )
    expect(nodes.length).toBeGreaterThan(10)
    expect(nodes.some(usesThem)).toBe(true)
    for (const [i, declared] of editorExtensionsAsDeclared.entries()) {
      if (!nodes.includes(declared)) continue
      const used = editorExtensions[i]
      if (usesThem(declared)) expect(used, declared.name).toBe(declared)
      else expect(used, declared.name).not.toBe(declared)
    }
  })
})
