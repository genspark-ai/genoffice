import { Editor } from '@tiptap/core'
import { EditorState, Plugin, PluginKey } from '@tiptap/pm/state'
import { Decoration, DecorationSet } from '@tiptap/pm/view'
import { describe, expect, it, vi } from 'vitest'
import { AuthoredDocument, AuthoredEditor } from '../src/renderer/editor/authored-document'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { createModelMeasureWindow } from '../src/renderer/editor/model-measure-window'
import { setPageGaps } from '../src/renderer/editor/pagination-gaps'
import {
  blockLocalTypography,
  type TypographyState,
} from '../src/renderer/editor/window-typography'
import {
  commitTypographyWidth,
  observeTypographyWidth,
} from '../src/renderer/editor/typography-width'

describe('model measurement window', () => {
  it('measures each paper width once, including its synchronous installation', () => {
    const paper = document.createElement('div')
    const owner = document.createElement('div')
    let width = 600
    Object.defineProperty(paper, 'offsetWidth', { get: () => width })
    const calls: string[] = []
    const stopCjk = observeTypographyWidth(paper, () => calls.push('cjk'))
    const invalidateTabs = vi.fn()
    const stopTabs = observeTypographyWidth(paper, () => calls.push('tabs'), invalidateTabs)
    const stopOwner = observeTypographyWidth(owner, () => calls.push('owner'))
    try {
      expect(calls).toEqual(['cjk', 'tabs', 'owner'])
      commitTypographyWidth(paper)
      commitTypographyWidth(paper)
      expect(calls).toEqual(['cjk', 'tabs', 'owner'])
      expect(invalidateTabs).not.toHaveBeenCalled()
      width++
      stopCjk()
      commitTypographyWidth(paper)
      expect(calls).toEqual(['cjk', 'tabs', 'owner', 'tabs'])
      expect(invalidateTabs).toHaveBeenCalledTimes(1)
    } finally {
      stopCjk()
      stopTabs()
      stopOwner()
    }
  })

  it('leaves committed page paper and its owned DOM in the active editor', () => {
    const owner = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: { type: 'doc', content: [{ type: 'docParagraph' }, { type: 'docParagraph' }] },
    })
    const footer = document.createElement('footer')
    const notes = document.createElement('aside')
    const first = document.createElement('header')
    const view = owner.view
    setPageGaps(
      view,
      [
        {
          el: view.dom.children[1] as HTMLElement,
          metrics: { marginTop: 80, marginBottom: 80, marginLeft: 80, marginRight: 80 },
          hfEls: [footer],
          notes,
        },
      ],
      { els: [first], key: 'first' },
    )
    const paper = footer.parentElement
    expect(paper?.contains(notes)).toBe(true)
    expect(view.dom.contains(first)).toBe(true)
    const measurement = createModelMeasureWindow(document.createElement('div'), owner.state)
    try {
      const local = measurement.render(0, 2).view.dom
      expect(local.children).toHaveLength(2)
      expect(view.dom.contains(first)).toBe(true)
      expect(view.dom.contains(footer)).toBe(true)
      expect(notes.parentElement).toBe(paper)
      expect(footer.parentElement).toBe(paper)
    } finally {
      measurement.destroy()
      owner.destroy()
    }
  })

  it('constructs only the requested source blocks with the Docs schema and node views', () => {
    const owner = new Editor({ element: null, extensions: editorExtensions })
    const { schema } = owner
    const blocks = Array.from({ length: 1000 }, (_, i) =>
      schema.nodes.docParagraph.create(null, schema.text(String(i))),
    )
    const equation = schema.nodes.docInlineMath.create({
      mathml: '<math><mi>x</mi></math>',
      text: 'x',
    })
    blocks[992] = schema.nodes.docParagraph.create(null, equation)
    const source = EditorState.create({ doc: schema.topNodeType.create(null, blocks) })
    const host = document.createElement('div')
    const window = createModelMeasureWindow(host, source, {
      attributes: { class: 'doc-page' },
      nodeViews: owner.extensionManager.nodeViews,
      markViews: owner.extensionManager.markViews,
    })
    try {
      const { view, sourceFrom, sourceTo } = window.render(990, 994)
      expect(view.state.doc.childCount).toBe(4)
      expect(view.state.doc.child(2)).toBe(blocks[992])
      expect(view.dom.children).toHaveLength(4)
      expect(view.dom.classList.contains('doc-page')).toBe(true)
      expect(view.dom.querySelector('math mi')?.textContent).toBe('x')
      expect(source.doc.nodeAt(sourceFrom)).toBe(blocks[990])
      expect(source.doc.nodeAt(sourceTo)).toBe(blocks[994])
      expect(view.editable).toBe(false)
      window.render(0, 1)
      expect(host.children).toHaveLength(1)
      expect(host.textContent).toBe('0')
      expect(window.render.bind(window, 1, 1001)).toThrow(RangeError)
    } finally {
      window.destroy()
      owner.destroy()
    }
    expect(host.children).toHaveLength(0)
  })

  it('computes typography only for the mounted blocks and resolves the full native view on demand', () => {
    const owner = new Editor({ element: null, extensions: editorExtensions })
    const { schema } = owner
    const blocks = Array.from({ length: 130 }, (_, i) =>
      schema.nodes.docParagraph.create(null, schema.text(`正文 ${i}`)),
    )
    const doc = schema.topNodeType.create(null, blocks)
    const build = vi.fn((body: typeof doc) => {
      const spans: Decoration[] = []
      body.forEach((node, pos) =>
        spans.push(Decoration.inline(pos + 1, pos + 3, { class: 'test-font' })),
      )
      return DecorationSet.create(body, spans)
    })
    const key = new PluginKey<TypographyState>()
    const plugin = blockLocalTypography(key, build, (tr) => build(tr.doc))
    const source = EditorState.create({ doc, plugins: [plugin] })
    const window = createModelMeasureWindow(document.createElement('div'), source)
    try {
      expect(build).not.toHaveBeenCalled()
      const first = window.render(0, 1)
      expect(first.view.dom.querySelector('.test-font')?.textContent).toBe('正文')
      expect(build.mock.calls.map(([body]) => body.childCount)).toEqual([1])
      const last = window.render(129, 130)
      expect(last.view.dom.textContent).toBe('正文 129')
      expect(last.view.dom.querySelector('.test-font')?.textContent).toBe('正文')
      expect(build.mock.calls.map(([body]) => body.childCount)).toEqual([1, 1])
      expect(key.getState(source)?.whole().find()).toHaveLength(130)
      expect(key.getState(source)?.whole().find()).toHaveLength(130)
      expect(build.mock.calls.map(([body]) => body.childCount)).toEqual([1, 1, 130])
    } finally {
      window.destroy()
      owner.destroy()
    }
  })

  it('uses the same real typography on a far edited block and on native handoff', () => {
    const editor = new AuthoredEditor(editorExtensions)
    const { schema } = editor
    const para = (text: string) =>
      schema.nodes.docParagraph.create({ lineRule: 'auto', lineRawTwips: 330 }, schema.text(text))
    const blocks = Array.from({ length: 70 }, (_, i) => para(`Block ${i} 字体`))
    const owner = new AuthoredDocument(editor, schema.topNodeType.create(null, blocks), () => {})
    const { state } = owner.read()
    const end = state.doc.content.size - 1
    editor.view.dispatch(state.tr.insertText(' 漢字 ｶﾅ', end))
    const model = owner.read().state
    const measurement = createModelMeasureWindow(document.createElement('div'), model)
    try {
      const { view } = measurement.render(69, 70)
      const local = view.dom.querySelector('p')!
      expect(local.textContent).toBe('Block 69 字体 漢字 ｶﾅ')
      expect(
        [...local.querySelectorAll('.doc-east-asian-font')].map((span) => span.textContent),
      ).toEqual(['字体', '漢字', 'ｶﾅ'])
      editor.mountNative(document.createElement('div'))
      const native = editor.view.dom.querySelector('p:last-child')!
      expect(native.innerHTML).toBe(local.innerHTML)
      expect(native.getAttribute('style')).toBe(local.getAttribute('style'))
    } finally {
      measurement.destroy()
      owner.destroy()
    }
  })

  it('maps source decorations and side-sensitive boundary widgets without running owner plugin views', () => {
    const owner = new Editor({ element: null, extensions: editorExtensions })
    const { schema } = owner
    const block = (s: string) => schema.nodes.docParagraph.create(null, schema.text(s))
    const blocks = ['left', 'middle', 'right'].map(block)
    const doc = schema.topNodeType.create(null, blocks)
    const from = blocks[0].nodeSize
    const to = from + blocks[1].nodeSize
    const widget = (pos: number, side: number, label: string) =>
      Decoration.widget(pos, () => document.createTextNode(label), { side })
    const decorations = vi.fn((state: EditorState) => {
      expect(state.doc).toBe(doc)
      return DecorationSet.create(state.doc, [
        Decoration.inline(1, to + 2, { class: 'marked' }),
        Decoration.node(from, to, { class: 'center' }),
        widget(from, -1, 'outside-left'),
        widget(from, 1, '['),
        widget(to, -1, ']'),
        widget(to, 1, 'outside-right'),
      ])
    })
    const pluginView = vi.fn(() => ({}))
    const plugin = new Plugin({ props: { decorations }, view: pluginView })
    const source = EditorState.create({ doc, plugins: [plugin] })
    const window = createModelMeasureWindow(document.createElement('div'), source)
    try {
      const { view } = window.render(1, 2)
      expect(view.dom.querySelector('p.center .marked')?.textContent).toBe('middle')
      expect(view.dom.textContent).toBe('[middle]')
      const next = window.render(0, 1)
      expect(next.view.dom.textContent).toBe('leftoutside-left')
      expect(view.isDestroyed).toBe(true)
      expect(decorations).toHaveBeenCalledTimes(1)
      expect(pluginView).not.toHaveBeenCalled()
    } finally {
      window.destroy()
      owner.destroy()
    }
  })
})
