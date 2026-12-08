import { afterEach, describe, expect, it, vi } from 'vitest'
import { Editor } from '@tiptap/core'
import { buildExtensions } from '../src/renderer/editor/extensions'
import { linkFragmentPosition, resolveLinkTarget } from '../src/renderer/editor/linkFollow'
import { buildSourceMap, spliceMarkdown } from '../src/renderer/markdown/sourceSplice'

;(globalThis as { CSS?: unknown }).CSS ??= { escape: (v: string) => v }

const editors: Editor[] = []
afterEach(() => editors.splice(0).forEach((e) => e.destroy()))

interface Hooks {
  onOpen?: (path: string) => unknown
  openExternal?: () => void
  onLinkUnfollowed?: (reason: string, href: string) => void
  path?: string
}

function open(source: string, hooks: Hooks = {}) {
  const editor = new Editor({
    extensions: buildExtensions({
      slashController: { onOpen() {}, onUpdate() {}, onKeyDown: () => false, onClose() {} },
      slashItems: () => [],
      wikiLink: {
        getDocumentPath: () => hooks.path ?? '/notes/Index.md',
        onOpen: hooks.onOpen ?? (() => {}),
      },
      openExternal: hooks.openExternal ?? (() => {}),
      onLinkUnfollowed: hooks.onLinkUnfollowed,
    }),
    content: '',
  })
  editors.push(editor)
  editor.chain().setContent(source, { contentType: 'markdown' }).run()
  return editor
}

// jsdom has no layout for posAtCoords, so the handler is called on the pressed element
function clickLink(editor: Editor, href: string, modifier = true): boolean {
  const el = [...editor.view.dom.querySelectorAll('a[href]')].find(
    (a) => a.getAttribute('href') === href,
  )
  if (!el) throw new Error(`no link rendered for ${href}`)
  const event = { target: el, metaKey: false, ctrlKey: modifier } as unknown as MouseEvent
  let handled = false
  editor.view.someProp('handleClick', (f) => {
    handled = f(editor.view, 0, event) === true
    return handled
  })
  return handled
}

describe('resolveLinkTarget', () => {
  it('sends web and mail addresses out and refuses other schemes', () => {
    expect(resolveLinkTarget('https://example.com/a#b', '/n/a.md')).toEqual({
      kind: 'external',
      url: 'https://example.com/a#b',
    })
    expect(resolveLinkTarget('mailto:a@example.com', '')).toEqual({
      kind: 'external',
      url: 'mailto:a@example.com',
    })
    expect(resolveLinkTarget('javascript:alert(1)', '/n/a.md')).toBeNull()
    expect(resolveLinkTarget('file:///etc/passwd', '/n/a.md')).toBeNull()
  })

  it('resolves a relative path against the document and splits off the fragment', () => {
    expect(resolveLinkTarget('./docs/My%20Note.md#Set-up', '/notes/Index.md')).toEqual({
      kind: 'file',
      path: '/notes/docs/My Note.md',
      fragment: 'Set-up',
    })
    expect(resolveLinkTarget('../README.en.md', '/notes/sub/Index.md')).toEqual({
      kind: 'file',
      path: '/notes/README.en.md',
      fragment: '',
    })
    expect(resolveLinkTarget('docs\\b.md', 'C:\\notes\\Index.md')).toEqual({
      kind: 'file',
      path: 'C:\\notes\\docs\\b.md',
      fragment: '',
    })
    expect(resolveLinkTarget('other.md', '')).toEqual({ kind: 'unsaved' })
    expect(resolveLinkTarget('/abs/other.md', '')).toMatchObject({ kind: 'file' })
  })

  it('reads a bare fragment as a place in this document', () => {
    expect(resolveLinkTarget('#%E5%BF%AB', '/n/a.md')).toEqual({
      kind: 'fragment',
      fragment: '\u5feb',
    })
  })
})

describe('following a link', () => {
  it('opens a web link only with the modifier held', () => {
    const openExternal = vi.fn()
    const editor = open('See [site](https://example.com/x).', { openExternal })
    expect(clickLink(editor, 'https://example.com/x', false)).toBe(false)
    expect(openExternal).not.toHaveBeenCalled()
    expect(clickLink(editor, 'https://example.com/x')).toBe(true)
    expect(openExternal).toHaveBeenCalledWith('https://example.com/x')
  })

  it('opens a file beside the document', () => {
    const onOpen = vi.fn()
    const editor = open('[EN](./README.en.md#Usage)', { onOpen })
    expect(clickLink(editor, './README.en.md#Usage')).toBe(true)
    expect(onOpen).toHaveBeenCalledWith('/notes/README.en.md', 'Usage')
  })

  it('jumps to the heading a fragment names, by text or by its anchor', () => {
    const editor = open(
      '[go](#quick-start)\n\n# Intro\n\ntext\n\n## Quick Start!\n\nbody\n\n## Quick Start!\n\nmore',
    )
    const doc = editor.state.doc
    const first = linkFragmentPosition(doc, 'quick-start')
    const second = linkFragmentPosition(doc, 'quick-start-1')
    expect(first).not.toBeNull()
    expect(second).toBeGreaterThan(first!)
    expect(linkFragmentPosition(doc, 'Intro')).not.toBeNull()
    expect(linkFragmentPosition(doc, 'missing')).toBeNull()
    expect(clickLink(editor, '#quick-start')).toBe(true)
    expect(editor.state.selection.$from.parent.textContent).toBe('Quick Start!')
  })

  it('jumps to an id written as raw HTML: an empty anchor or an HTML heading', () => {
    const source = [
      '[wsl](#windows-wsl2-setup-options) [mac](#mac) [old](#legacy) [cell](#in-cell)',
      '<a id="windows-wsl2-setup-options"></a>',
      '## Windows',
      '<h2 id="mac">macOS setup</h2>',
      'Before <a name="legacy"></a>after',
      '| a | b |\n| --- | --- |\n| [up](#mac) | <a id="in-cell"></a>cell text |',
    ].join('\n\n')
    const editor = open(source)
    const landed = (href: string) => {
      expect(clickLink(editor, href)).toBe(true)
      return editor.state.selection.$from.parent.textContent
    }
    expect(landed('#mac')).toBe('macOS setup')
    expect(landed('#legacy')).toBe('Before after')
    expect(landed('#in-cell')).toBe('cell text')
    landed('#windows-wsl2-setup-options')
    const { $from } = editor.state.selection
    expect($from.parent.firstChild?.type.name).toBe('htmlAnchor')
    expect(editor.state.doc.child($from.index(0) + 1).textContent).toBe('Windows')
  })

  it('follows a link written as raw HTML', () => {
    const editor = open('<p align="center"><a href="#target">raw</a></p>\n\n## Target\n')
    expect(clickLink(editor, '#target')).toBe(true)
    expect(editor.state.selection.$from.parent.textContent).toBe('Target')
  })

  it('takes an anchor holding only whitespace as a place to land', () => {
    const editor = open('[gap](#gap)\n\nBefore <a id="gap"> </a>after\n')
    expect(clickLink(editor, '#gap')).toBe(true)
    expect(editor.state.selection.$from.parent.textContent).toBe('Before after')
  })

  it('keeps the whitespace of an anchor that is all that separates two words', () => {
    const source = 'one<a id="gap"> </a>two\n'
    const editor = open(source)
    expect(editor.view.dom.textContent).toBe('one two')
    const map = buildSourceMap(editor, editor.state.doc, source)
    editor.commands.insertContentAt(editor.state.doc.content.size - 1, '!')
    expect(spliceMarkdown(editor, editor.state.doc, map!)).toBe('one<a id="gap"> </a>two!\n')
  })

  it('keeps an anchor that wraps text as plain text', () => {
    const editor = open('See <a id="x">this part</a> here.\n')
    expect(editor.state.doc.textContent).toBe('See this part here.')
  })

  it('reports a click that leads nowhere', () => {
    const onLinkUnfollowed = vi.fn()
    const editor = open('[gone](#nowhere) [rel](./other.md) [js](javascript:void)\n\n# Here\n', {
      onLinkUnfollowed,
      path: '',
    })
    expect(clickLink(editor, '#nowhere', false)).toBe(false)
    expect(onLinkUnfollowed).not.toHaveBeenCalled()
    expect(clickLink(editor, '#nowhere')).toBe(true)
    expect(onLinkUnfollowed).toHaveBeenLastCalledWith('fragment', '#nowhere')
    expect(clickLink(editor, './other.md')).toBe(true)
    expect(onLinkUnfollowed).toHaveBeenLastCalledWith('unsaved', './other.md')
    expect(onLinkUnfollowed).toHaveBeenCalledTimes(2)
  })

  it('reports a file link that did not open, with the reason the opener gave', async () => {
    const onLinkUnfollowed = vi.fn()
    const answers: Record<string, unknown> = {
      '/notes/gone.md': 'missing',
      '/elsewhere/other.md': 'refused',
    }
    const editor = open('[gone](./gone.md) [out](/elsewhere/other.md) [ok](./there.md)\n', {
      onLinkUnfollowed,
      onOpen: (path) => Promise.resolve(answers[path]),
    })
    for (const href of ['./gone.md', '/elsewhere/other.md', './there.md'])
      expect(clickLink(editor, href)).toBe(true)
    await Promise.resolve()
    await Promise.resolve()
    expect(onLinkUnfollowed.mock.calls).toEqual([
      ['missing', './gone.md'],
      ['refused', '/elsewhere/other.md'],
    ])
  })
})

describe('raw HTML ids on save', () => {
  const source = [
    '<a id="top"></a>',
    '## Windows',
    '<h2 id="mac">macOS setup</h2>',
    'Before <a name="legacy"></a>after',
    'Last paragraph',
    '',
  ].join('\n\n')

  function save(edit: (editor: Editor) => void): string {
    const editor = open(source)
    const map = buildSourceMap(editor, editor.state.doc, source)
    expect(map).not.toBeNull()
    edit(editor)
    return spliceMarkdown(editor, editor.state.doc, map!)
  }

  const endOf = (editor: Editor, text: string): number => {
    let end = -1
    editor.state.doc.descendants((node, pos) => {
      if (node.isTextblock && node.textContent === text) end = pos + node.nodeSize - 1
    })
    return end
  }

  it('writes the file back unchanged when nothing was edited', () => {
    expect(save(() => {})).toBe(source)
  })

  it('leaves every HTML block as written when another block is edited', () => {
    const saved = save((editor) => {
      editor.commands.insertContentAt(endOf(editor, 'Last paragraph'), '!')
    })
    expect(saved).toBe(source.replace('Last paragraph', 'Last paragraph!'))
  })

  it('keeps the anchor of a paragraph that is edited', () => {
    const saved = save((editor) => {
      editor.commands.insertContentAt(endOf(editor, 'Before after'), '!')
    })
    expect(saved).toBe(source.replace('</a>after', '</a>after!'))
  })

  it('keeps the id of an HTML heading that is edited, and a link to it still lands', () => {
    const saved = save((editor) => {
      editor.commands.insertContentAt(endOf(editor, 'macOS setup'), '!')
    })
    expect(saved).toBe(
      source.replace('<h2 id="mac">macOS setup</h2>', '## <a id="mac"></a>macOS setup!'),
    )
    const reopened = open(`[mac](#mac)\n\n${saved}`)
    expect(clickLink(reopened, '#mac')).toBe(true)
    expect(reopened.state.selection.$from.parent.textContent).toBe('macOS setup!')
  })

  it('gives a heading pasted from a web page no id of its own, and keeps one copied inside the editor', () => {
    const editor = open('Intro')
    editor.commands.focus('end')
    // jsdom has no ClipboardEvent for the view to make
    editor.view.pasteHTML(
      '<p>Lead</p><h2 id="History" class="mw">History</h2><h3 data-html-id="mac">Mac</h3>',
      new Event('paste') as ClipboardEvent,
    )
    const headings: Array<[string, unknown]> = []
    editor.state.doc.descendants((node) => {
      if (node.type.name === 'heading') headings.push([node.textContent, node.attrs.htmlId])
    })
    expect(headings).toEqual([
      ['History', null],
      ['Mac', 'mac'],
    ])
    expect(editor.getMarkdown()).toContain('## History')
    expect(editor.getMarkdown()).not.toContain('<a id="History">')
  })
})
