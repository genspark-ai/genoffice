import { afterEach, describe, expect, it, vi } from 'vitest'
import {
  MAX_PARA_ROUNDS,
  SettledParagraphCache,
  domAtWithin,
  measureNatural,
  noteFloatTransaction,
  structureGeneration,
} from '../src/renderer/editor/settled-measure'
import type { EditorView } from '@tiptap/pm/view'
import type { Node as ProseMirrorNode } from '@tiptap/pm/model'
import { Editor } from '@tiptap/core'
import { editorExtensions } from '../src/renderer/editor/extensions'

function fakeView(el: HTMLElement) {
  return {
    dom: document.createElement('div'),
    nodeDOM: () => el,
  } as unknown as EditorView
}

/** jsdom has no layout: give the paragraph the box the test wants */
function sized(el: HTMLElement, box: () => { width: number; height: number }) {
  Object.defineProperty(el, 'offsetWidth', { get: () => box().width })
  Object.defineProperty(el, 'offsetHeight', { get: () => box().height })
}

const shiftAll = (r: number[], d: number) => r.map((v) => v + d)

/** Editors created during the current test; destroyed in afterEach so ProseMirror's
 * DOMObserver timers can't fire after the JSDOM environment is torn down. */
const liveEditors: Editor[] = []

function makeEditor(): Editor {
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: {
      type: 'doc',
      content: [{ type: 'docParagraph', content: [{ type: 'text', text: 'abc' }] }],
    },
  })
  liveEditors.push(editor)
  return editor
}

afterEach(() => {
  for (const editor of liveEditors.splice(0)) editor.destroy()
})

/** a transaction that inserts a node: the float scan runs again on the next pass */
const nodeInsert = (editor: Editor) =>
  editor.state.tr.insert(0, editor.schema.nodes.docParagraph.create())

describe('SettledParagraphCache', () => {
  const node = {} as ProseMirrorNode

  it('re-measures until two consecutive passes agree, then reuses the result', () => {
    const el = document.createElement('p')
    const view = fakeView(el)
    const cache = new SettledParagraphCache<number[]>(shiftAll)
    const fn = vi.fn<() => number[]>()
    const pass = () => {
      cache.beginPass(view)
      return cache.measure(view, node, 1, fn)
    }
    fn.mockReturnValueOnce([1]).mockReturnValueOnce([2]).mockReturnValueOnce([2])
    expect(pass()).toEqual([1])
    expect(pass()).toEqual([2])
    expect(pass()).toEqual([2])
    expect(fn).toHaveBeenCalledTimes(3)
    expect(pass()).toEqual([2])
    expect(pass()).toEqual([2])
    expect(fn).toHaveBeenCalledTimes(3)
  })

  it('measures again the paragraphs of the blocks named, and keeps the rest', () => {
    const cache = new SettledParagraphCache<number[]>(shiftAll)
    const paras = [0, 1].map((i) => {
      const el = document.createElement('p')
      const para = { isTextblock: true } as unknown as ProseMirrorNode
      Object.assign(el, { pmViewDesc: { node: para } })
      return { el, para, pos: 1 + i * 10, fn: vi.fn(() => [i]) }
    })
    const pass = () => {
      cache.beginPass(fakeView(paras[0].el))
      for (const p of paras) cache.measure(fakeView(p.el), p.para, p.pos, p.fn)
    }
    pass()
    pass()
    pass()
    expect(paras.map((p) => p.fn.mock.calls.length)).toEqual([2, 2])
    expect(cache.forgetWithin([paras[1].el])).toEqual([paras[1].para])
    pass()
    expect(paras.map((p) => p.fn.mock.calls.length)).toEqual([2, 3])
    cache.forget(paras[0].para)
    pass()
    expect(paras.map((p) => p.fn.mock.calls.length)).toEqual([3, 4])
  })

  it('keeps the last answer of a paragraph that never repeats itself', () => {
    const el = document.createElement('p')
    const view = fakeView(el)
    const cache = new SettledParagraphCache<number[]>(shiftAll)
    let n = 0
    const fn = vi.fn(() => [++n])
    const pass = () => {
      cache.beginPass(view)
      return cache.measure(view, node, 1, fn)
    }
    for (let i = 1; i <= MAX_PARA_ROUNDS; i++) expect(pass()).toEqual([i])
    expect(pass()).toEqual([MAX_PARA_ROUNDS])
    expect(pass()).toEqual([MAX_PARA_ROUNDS])
    expect(fn).toHaveBeenCalledTimes(MAX_PARA_ROUNDS)
    // a layout change (box) measures afresh and the count starts over
    cache.clear()
    expect(pass()).toEqual([MAX_PARA_ROUNDS + 1])
    expect(pass()).toEqual([MAX_PARA_ROUNDS + 2])
  })

  it('invalidates on clear(), a different node, a box change or an unmeasurable pass', () => {
    const el = document.createElement('p')
    const view = fakeView(el)
    const cache = new SettledParagraphCache<number[]>(shiftAll)
    let rect = { top: 0, bottom: 10, height: 10, width: 100 }
    sized(el, () => rect)
    const fn = vi.fn<() => number[] | null>(() => [7])
    const pass = (n: ProseMirrorNode = node) => {
      cache.beginPass(view)
      return cache.measure(view, n, 1, fn)
    }
    pass()
    pass()
    pass()
    expect(fn).toHaveBeenCalledTimes(2)
    rect = { ...rect, height: 20 }
    pass()
    expect(fn).toHaveBeenCalledTimes(3)
    pass()
    expect(fn).toHaveBeenCalledTimes(3)
    pass({} as ProseMirrorNode)
    expect(fn).toHaveBeenCalledTimes(4)
    cache.clear()
    pass()
    pass()
    pass()
    expect(fn).toHaveBeenCalledTimes(6)
    fn.mockReturnValueOnce(null)
    cache.clear()
    expect(pass()).toBeNull()
    pass()
    pass()
    pass()
    expect(fn).toHaveBeenCalledTimes(9)
  })

  it('keys on vertical position only beside a float', () => {
    const editor = makeEditor()
    const el = document.createElement('p')
    const view = fakeView(el)
    let top = 0
    el.getBoundingClientRect = () => ({ top, bottom: top + 10, height: 10, width: 100 }) as DOMRect
    sized(el, () => ({ width: 100, height: 10 }))
    const cache = new SettledParagraphCache<number[]>(shiftAll)
    const fn = vi.fn<() => number[]>(() => [1])
    const pass = () => {
      cache.beginPass(view)
      return cache.measure(view, node, 1, fn)
    }
    pass()
    pass()
    top = 50
    pass()
    expect(fn).toHaveBeenCalledTimes(2)
    const float = document.createElement('div')
    float.className = 'doc-table doc-table-float-left'
    float.getBoundingClientRect = () => ({ top: 40, bottom: 80 }) as DOMRect
    view.dom.appendChild(float)
    noteFloatTransaction(nodeInsert(editor))
    // flowed in place by the paginator: not a float until that class goes
    float.classList.add('doc-table-float-flow')
    pass()
    expect(fn).toHaveBeenCalledTimes(2)
    float.classList.remove('doc-table-float-flow')
    pass()
    expect(fn).toHaveBeenCalledTimes(3)
    top = 60
    pass()
    expect(fn).toHaveBeenCalledTimes(4)
    top = 200
    pass()
    pass()
    pass()
    expect(fn).toHaveBeenCalledTimes(5)
  })

  it('keeps a settled paragraph across an edit elsewhere and re-bases its positions', () => {
    const el = document.createElement('p')
    const view = fakeView(el)
    const cache = new SettledParagraphCache<number[]>(shiftAll)
    const fn = vi.fn<() => number[]>(() => [12, 15])
    const pass = (pos: number) => {
      cache.beginPass(view)
      return cache.measure(view, node, pos, fn)
    }
    expect(pass(10)).toEqual([12, 15])
    expect(pass(10)).toEqual([12, 15])
    expect(fn).toHaveBeenCalledTimes(2)
    // text inserted above the paragraph: same node, new position, no re-measure
    expect(pass(13)).toEqual([15, 18])
    expect(pass(13)).toEqual([15, 18])
    expect(fn).toHaveBeenCalledTimes(2)
    // a result re-measured at a new position settles against the position-independent key
    const other = {} as ProseMirrorNode
    fn.mockReturnValueOnce([3]).mockReturnValueOnce([5])
    cache.beginPass(view)
    expect(cache.measure(view, other, 1, fn)).toEqual([3])
    cache.beginPass(view)
    expect(cache.measure(view, other, 3, fn)).toEqual([5])
    cache.beginPass(view)
    expect(cache.measure(view, other, 3, fn)).toEqual([5])
    expect(fn).toHaveBeenCalledTimes(4)
  })

  it('prunes paragraphs a pass does not visit (deleted nodes)', () => {
    const el = document.createElement('p')
    const view = fakeView(el)
    const cache = new SettledParagraphCache<number[]>(shiftAll)
    const fn = vi.fn<() => number[]>(() => [1])
    const a = {} as ProseMirrorNode
    const b = {} as ProseMirrorNode
    for (let i = 0; i < 2; i++) {
      cache.beginPass(view)
      cache.measure(view, a, 1, fn)
      cache.measure(view, b, 5, fn)
    }
    expect(fn).toHaveBeenCalledTimes(4)
    // b disappears for two passes → its entry is dropped; a stays settled
    cache.beginPass(view)
    cache.measure(view, a, 1, fn)
    cache.beginPass(view)
    cache.measure(view, a, 1, fn)
    expect(fn).toHaveBeenCalledTimes(4)
    cache.beginPass(view)
    cache.measure(view, b, 5, fn)
    expect(fn).toHaveBeenCalledTimes(5)
  })

  it('reads top-level block DOM off the view descriptors', () => {
    const view = fakeView(document.createElement('p'))
    const a = {} as ProseMirrorNode
    const b = {} as ProseMirrorNode
    const pa = document.createElement('p')
    const pb = document.createElement('p')
    ;(pa as unknown as { pmViewDesc: unknown }).pmViewDesc = { node: a }
    ;(pb as unknown as { pmViewDesc: unknown }).pmViewDesc = { node: b }
    const widget = document.createElement('span') // no desc node
    view.dom.append(pa, widget, pb, document.createTextNode('x'))
    const map = SettledParagraphCache.topLevelDom(view)
    expect(map.get(a)).toBe(pa)
    expect(map.get(b)).toBe(pb)
    expect(map.size).toBe(2)
    // the hint replaces nodeDOM for the lookup
    const cache = new SettledParagraphCache<number[]>(shiftAll)
    const fn = vi.fn<(el: HTMLElement) => number[]>(() => [1])
    cache.beginPass(view)
    cache.measure(view, a, 1, fn, pa)
    expect(fn).toHaveBeenCalledWith(pa)
  })

  it('scans for floats once per editor state and only again after a node insert', () => {
    const editor = makeEditor()
    const dom = document.createElement('div')
    const el = document.createElement('p')
    const view = { dom, nodeDOM: () => el, state: {} } as unknown as EditorView
    const scan = vi.spyOn(dom, 'querySelectorAll')
    const pass = () => new SettledParagraphCache<number[]>(shiftAll).beginPass(view)
    noteFloatTransaction(nodeInsert(editor))
    pass()
    pass()
    expect(scan).toHaveBeenCalledTimes(1)
    ;(view as unknown as { state: object }).state = {}
    noteFloatTransaction(editor.state.tr.insertText('x', 2))
    pass()
    expect(scan).toHaveBeenCalledTimes(1)
    ;(view as unknown as { state: object }).state = {}
    noteFloatTransaction(nodeInsert(editor))
    pass()
    expect(scan).toHaveBeenCalledTimes(2)
  })
})

describe('measureNatural', () => {
  it('hides the inline page gaps of the paragraph while measuring and restores them', () => {
    const el = document.createElement('p')
    const gap = document.createElement('span')
    gap.className = 'page-gap page-gap-inline'
    gap.style.display = 'inline-block'
    el.append('before', gap, 'after')
    const seen = measureNatural(el, () => gap.style.display)
    expect(seen).toBe('none')
    expect(gap.style.display).toBe('inline-block')
  })

  it('restores the gaps when the measurement throws', () => {
    const el = document.createElement('p')
    const gap = document.createElement('span')
    gap.className = 'page-gap-inline'
    el.append(gap)
    expect(() =>
      measureNatural(el, () => {
        throw new Error('x')
      }),
    ).toThrow('x')
    expect(gap.style.display).toBe('')
  })

  it('keys the cache on the natural box, not the box with the gap in it', () => {
    const el = document.createElement('p')
    const gap = document.createElement('span')
    gap.className = 'page-gap-inline'
    el.append(gap)
    sized(el, () => ({
      width: 100,
      height: !gap.isConnected || gap.style.display === 'none' ? 20 : 120,
    }))
    const view = fakeView(el)
    const node = {} as ProseMirrorNode
    const cache = new SettledParagraphCache<number[]>(shiftAll)
    const fn = vi.fn<() => number[]>().mockReturnValue([1])
    cache.beginPass(view)
    cache.measure(view, node, 1, fn)
    cache.beginPass(view)
    cache.measure(view, node, 1, fn)
    cache.beginPass(view)
    gap.remove()
    cache.measure(view, node, 1, fn)
    expect(fn).toHaveBeenCalledTimes(2)
  })
})

describe('SettledParagraphCache.measureAll', () => {
  function para(top: number, withGap: boolean) {
    const el = document.createElement('p')
    const gap = withGap ? document.createElement('span') : null
    if (gap) {
      gap.className = 'page-gap page-gap-inline'
      gap.style.display = 'inline-block'
      el.appendChild(gap)
    }
    el.getBoundingClientRect = () => ({ top, bottom: top + 10, height: 10, width: 100 }) as DOMRect
    sized(el, () => ({ width: 100, height: 10 }))
    return { el, gap }
  }

  function setup(items: Array<ReturnType<typeof para>>) {
    const dom = document.createElement('div')
    const view = {
      dom,
      nodeDOM: (pos: number) => items[pos].el,
    } as unknown as EditorView
    const paras = items.map((_, pos) => ({ node: {} as ProseMirrorNode, pos }))
    const hiddenAt: string[][] = []
    const cache = new SettledParagraphCache<number[]>(shiftAll)
    const run = () =>
      cache.measureAll(view, paras, (p) => {
        hiddenAt[p.pos] = items.map((it) => it.gap?.style.display ?? '-')
        return [p.pos]
      })
    return { dom, run, hiddenAt }
  }

  it('hides every inline gap for the whole pass, returns results in order and restores', () => {
    const items = [para(0, true), para(20, false), para(40, true)]
    const { run, hiddenAt } = setup(items)
    expect(run()).toEqual([[0], [1], [2]])
    for (const seen of hiddenAt) expect(seen).toEqual(['none', '-', 'none'])
    expect(items.map((it) => it.gap?.style.display)).toEqual([
      'inline-block',
      undefined,
      'inline-block',
    ])
  })

  it('measures a paragraph beside a float with only its own gaps hidden', () => {
    const items = [para(0, true), para(50, true), para(200, false)]
    const { dom, run, hiddenAt } = setup(items)
    const float = document.createElement('div')
    float.className = 'doc-table doc-table-float-left'
    float.getBoundingClientRect = () => ({ top: 40, bottom: 80 }) as DOMRect
    dom.appendChild(float)
    expect(run()).toEqual([[0], [1], [2]])
    expect(hiddenAt[0]).toEqual(['none', 'none', '-'])
    expect(hiddenAt[1]).toEqual(['inline-block', 'none', '-'])
    expect(hiddenAt[2]).toEqual(['none', 'none', '-'])
  })

  it('measures the cells of a content-sized table one at a time when one holds a gap', () => {
    const items = [para(0, true), para(20, false), para(40, true)]
    const { run, hiddenAt } = setup(items)
    const table = document.createElement('table')
    table.className = 'doc-table doc-table-autofit-contents'
    table.append(items[0].el, items[1].el)
    expect(run()).toEqual([[0], [1], [2]])
    expect(hiddenAt[0]).toEqual(['none', '-', 'inline-block'])
    expect(hiddenAt[1]).toEqual(['inline-block', '-', 'inline-block'])
    expect(hiddenAt[2]).toEqual(['none', '-', 'none'])
  })

  it('restores the gaps when a measurement throws', () => {
    const items = [para(0, true), para(20, true)]
    const { dom } = setup(items)
    const view = { dom, nodeDOM: (pos: number) => items[pos].el } as unknown as EditorView
    const cache = new SettledParagraphCache<number[]>(shiftAll)
    const paras = items.map((_, pos) => ({ node: {} as ProseMirrorNode, pos }))
    expect(() =>
      cache.measureAll(view, paras, () => {
        throw new Error('boom')
      }),
    ).toThrow('boom')
    expect(items.map((it) => it.gap?.style.display)).toEqual(['inline-block', 'inline-block'])
  })
})

describe('SettledParagraphCache.measureAll after an edit', () => {
  function setup() {
    const editor = makeEditor()
    const para = (text: string) => ({ type: 'docParagraph', content: [{ type: 'text', text }] })
    editor.commands.setContent({ type: 'doc', content: [para('one'), para('two'), para('three')] })
    const cache = new SettledParagraphCache<number[]>(shiftAll)
    const measured: number[] = []
    const boxReads = { count: 0 }
    const run = (afterEdit = true) => {
      const paras: Array<{ node: ProseMirrorNode; pos: number }> = []
      editor.state.doc.forEach((node, pos) => paras.push({ node, pos }))
      measured.length = 0
      return cache.measureAll(
        editor.view,
        paras,
        (p) => {
          measured.push(p.pos)
          return [p.pos]
        },
        afterEdit,
      )
    }
    const watchLast = () => {
      const el = editor.view.dom.lastElementChild as HTMLElement
      Object.defineProperty(el, 'offsetHeight', { get: () => (boxReads.count++, 20) })
    }
    run()
    run()
    watchLast()
    return { editor, run, measured, boxReads }
  }

  it('measures the typed-in paragraph alone and re-bases the rest unasked', () => {
    const { editor, run, measured, boxReads } = setup()
    editor.view.dispatch(editor.state.tr.insertText('x', 7))
    expect(run()).toEqual([[0], [5], [11]])
    expect(measured).toEqual([5])
    expect(boxReads.count).toBe(0)
  })

  it('asks every paragraph for its box when the pass does not follow an edit', () => {
    const { editor, run, boxReads } = setup()
    editor.view.dispatch(editor.state.tr.insertText('x', 7))
    run(false)
    expect(boxReads.count).toBeGreaterThan(0)
  })

  it('asks every paragraph again after an edit that is more than text in one paragraph', () => {
    const { editor, run, boxReads } = setup()
    editor.view.dispatch(editor.state.tr.split(7))
    run()
    expect(boxReads.count).toBeGreaterThan(0)
  })

  it('keeps to the typed-in paragraph over consecutive edits', () => {
    const { editor, run, measured } = setup()
    editor.view.dispatch(editor.state.tr.insertText('x', 7))
    run()
    editor.view.dispatch(editor.state.tr.insertText('y', 7))
    expect(run()).toEqual([[0], [5], [12]])
    expect(measured).toEqual([5])
  })

  it('asks every paragraph again after typing in a table that sizes itself to its content', () => {
    const editor = makeEditor()
    const para = (text: string) => ({ type: 'docParagraph', content: [{ type: 'text', text }] })
    const cell = { type: 'docTableCell', content: [para('cell')] }
    const table = { type: 'docTable', content: [{ type: 'docTableRow', content: [cell] }] }
    editor.commands.setContent({ type: 'doc', content: [para('one'), table] })
    const cache = new SettledParagraphCache<number[]>(shiftAll)
    let boxReads = 0
    const run = () =>
      cache.measureAll(editor.view, [{ node: editor.state.doc.child(0), pos: 0 }], () => [0], true)
    run()
    run()
    Object.defineProperty(editor.view.dom.firstElementChild, 'offsetHeight', {
      get: () => (boxReads++, 20),
    })
    let inCell = -1
    editor.state.doc.descendants((node, pos) => {
      if (node.isTextblock && node.textContent === 'cell') inCell = pos + 1
    })
    // not a candidate itself, but the cell it widens re-wraps the others (jsdom tables are not fixed-layout)
    editor.view.dispatch(editor.state.tr.insertText('x', inCell))
    run()
    expect(boxReads).toBeGreaterThan(0)
  })

  it('with a float, asks every paragraph again once an edited block stands taller', () => {
    const editor = makeEditor()
    const para = (text: string) => ({ type: 'docParagraph', content: [{ type: 'text', text }] })
    editor.commands.setContent({ type: 'doc', content: [para('one'), para('two')] })
    const dom = document.createElement('div')
    const [first, second, float] = ['p', 'p', 'div'].map((tag) => document.createElement(tag))
    float.className = 'doc-cell-boxes'
    float.getBoundingClientRect = () => ({ top: 500, bottom: 600 }) as DOMRect
    let firstHeight = 20
    let boxReads = 0
    sized(first, () => ({ width: 100, height: firstHeight }))
    sized(second, () => (boxReads++, { width: 100, height: 20 }))
    for (const el of [first, second])
      el.getBoundingClientRect = () => ({ top: 0, bottom: 20 }) as DOMRect
    dom.append(first, second, float)
    Object.defineProperty(dom, 'offsetHeight', { get: () => 700 })
    const cache = new SettledParagraphCache<number[]>(shiftAll)
    const run = () => {
      const view = {
        dom,
        state: editor.state,
        nodeDOM: (pos: number) => (pos === 0 ? first : second),
      } as unknown as EditorView
      const paras: Array<{ node: ProseMirrorNode; pos: number }> = []
      editor.state.doc.forEach((node, pos) => paras.push({ node, pos }))
      boxReads = 0
      cache.measureAll(view, paras, (p) => [p.pos], true)
      // the pass snapshots each block once; the paragraph is asked on top of that
      return boxReads
    }
    run()
    run()
    editor.view.dispatch(editor.state.tr.insertText('x', 1))
    const typed = run()
    firstHeight = 40
    editor.view.dispatch(editor.state.tr.insertText('y', 1))
    expect(run()).toBeGreaterThan(typed)
  })

  it('measures every place of a node that stands at several', () => {
    const els = [0, 1, 2].map(() => document.createElement('p'))
    // the two places are boxes of their own, and the one entry holds the last
    els.forEach((el, i) => sized(el, () => ({ width: 100, height: 10 * (i + 1) })))
    const view = {
      dom: document.createElement('div'),
      state: { doc: { resolve: () => ({ depth: 1 }) } },
      nodeDOM: (pos: number) => els[pos],
    } as unknown as EditorView
    const twin = {} as ProseMirrorNode
    const paras = [twin, {} as ProseMirrorNode, twin].map((node, pos) => ({ node, pos }))
    const cache = new SettledParagraphCache<number[]>(shiftAll)
    const measured: number[] = []
    const run = () => {
      measured.length = 0
      return cache.measureAll(view, paras, (p) => (measured.push(p.pos), [p.pos]), true)
    }
    run()
    run()
    expect(run()).toEqual([[0], [1], [2]])
    expect(measured).toEqual([0, 2])
  })
})

describe('SettledParagraphCache.textblockDom', () => {
  it('finds every textblock: top-level as topLevelDom does, nested as view.nodeDOM does', () => {
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: {
        type: 'doc',
        content: [
          { type: 'docParagraph', content: [{ type: 'text', text: 'one' }] },
          {
            type: 'docTable',
            content: [
              {
                type: 'docTableRow',
                content: ['a', 'bc'].map((text) => ({
                  type: 'docTableCell',
                  content: [{ type: 'docParagraph', content: [{ type: 'text', text }] }],
                })),
              },
            ],
          },
          { type: 'docParagraph' },
        ],
      },
    })
    liveEditors.push(editor)
    const byPos = SettledParagraphCache.textblockDom(editor.view)
    const topLevel = SettledParagraphCache.topLevelDom(editor.view)
    const expected: number[] = []
    editor.state.doc.descendants((n, pos) => {
      if (!n.isTextblock) return true
      expected.push(pos)
      expect(byPos.get(pos)).toBe(topLevel.get(n) ?? editor.view.nodeDOM(pos))
      return false
    })
    expect(expected.length).toBe(4)
    expect(Array.from(byPos.keys())).toEqual(expected)
  })
})

describe('domAtWithin', () => {
  it('answers as view.domAtPos does for every position in a textblock, without asking the view', () => {
    const cell = (text: string) => ({
      type: 'docTableCell',
      content: [{ type: 'docParagraph', content: [{ type: 'text', text }] }],
    })
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: {
        type: 'doc',
        content: [
          { type: 'docParagraph', content: [{ type: 'text', text: 'one two' }] },
          {
            type: 'docParagraph',
            content: [
              { type: 'text', text: 'plain ' },
              { type: 'text', text: 'bold', marks: [{ type: 'bold' }] },
              { type: 'hardBreak' },
              { type: 'text', text: ' tail words' },
            ],
          },
          {
            type: 'docTable',
            content: [{ type: 'docTableRow', content: [cell('a b'), cell('cd')] }],
          },
          { type: 'docParagraph' },
        ],
      },
    })
    liveEditors.push(editor)
    const { view } = editor
    const byPos = SettledParagraphCache.textblockDom(view)
    const expected: Array<{ node: Node; offset: number }> = []
    const places: Array<{ node: ProseMirrorNode; pos: number; at: number }> = []
    view.state.doc.descendants((n, pos) => {
      if (!n.isTextblock) return true
      for (let at = pos + 1; at < pos + n.nodeSize; at++) {
        const { node, offset } = view.domAtPos(at)
        expected.push({ node, offset })
        places.push({ node: n, pos, at })
      }
      return false
    })
    expect(places.length).toBeGreaterThan(30)
    const asked = vi.spyOn(view, 'domAtPos')
    const got = places.map(({ node, pos, at }) => {
      const found = domAtWithin(view, node, pos, byPos.get(pos)!)(at)
      return { node: found.node, offset: found.offset }
    })
    expect(asked).not.toHaveBeenCalled()
    got.forEach((g, i) => {
      expect(g.node).toBe(expected[i].node)
      expect(g.offset).toBe(expected[i].offset)
    })
  })

  it('asks the view when the element is not the paragraph it was given', () => {
    const editor = makeEditor()
    const { view } = editor
    const para = view.state.doc.firstChild!
    const stray = document.createElement('p')
    expect(domAtWithin(view, para, 0, stray)(2)).toEqual(view.domAtPos(2))
  })
})

describe('DeferredMeasure', () => {
  afterEach(() => vi.useRealTimers())

  it('measures once after edits pause, however many arrive', async () => {
    const { DeferredMeasure, EDIT_MEASURE_DELAY_MS } =
      await import('../src/renderer/editor/settled-measure')
    vi.useFakeTimers()
    const measure = vi.fn()
    const later = new DeferredMeasure(measure)
    for (let i = 0; i < 5; i++) {
      later.schedule()
      vi.advanceTimersByTime(EDIT_MEASURE_DELAY_MS - 10)
    }
    expect(measure).not.toHaveBeenCalled()
    vi.advanceTimersByTime(20)
    expect(measure).toHaveBeenCalledTimes(1)
    vi.advanceTimersByTime(EDIT_MEASURE_DELAY_MS * 4)
    expect(measure).toHaveBeenCalledTimes(1)
  })

  it('measures at once when a pagination pass asks, and not again when the wait runs out', async () => {
    const { DeferredMeasure, EDIT_MEASURE_DELAY_MS, flushDeferredMeasures } =
      await import('../src/renderer/editor/settled-measure')
    vi.useFakeTimers()
    const a = vi.fn()
    const b = vi.fn()
    const first = new DeferredMeasure(a)
    const second = new DeferredMeasure(b)
    first.schedule()
    second.schedule()
    second.cancel()
    flushDeferredMeasures()
    expect(a).toHaveBeenCalledTimes(1)
    expect(b).not.toHaveBeenCalled()
    flushDeferredMeasures()
    vi.advanceTimersByTime(EDIT_MEASURE_DELAY_MS * 2)
    expect(a).toHaveBeenCalledTimes(1)
    expect(b).not.toHaveBeenCalled()
  })
})

describe('a measurement that reads the lines as they stand', () => {
  it('leaves the inline page gaps shown', () => {
    const el = document.createElement('p')
    const gap = document.createElement('span')
    gap.className = 'page-gap page-gap-inline'
    gap.style.display = 'inline-block'
    el.appendChild(gap)
    sized(el, () => ({ width: 100, height: 10 }))
    const cache = new SettledParagraphCache<number[]>(shiftAll, undefined, false)
    const seen: string[] = []
    const measure = () => {
      seen.push(gap.style.display)
      return [0]
    }
    cache.measureAll(fakeView(el), [{ node: {} as ProseMirrorNode, pos: 0 }], measure)
    cache.measure(fakeView(el), {} as ProseMirrorNode, 0, measure)
    expect(seen).toEqual(['inline-block', 'inline-block'])
  })
})

describe('structureGeneration', () => {
  it('stands still while one paragraph is typed in and moves with any other edit', () => {
    const editor = makeEditor()
    const typed = editor.state.tr.insertText('x', 2)
    noteFloatTransaction(typed)
    editor.view.dispatch(typed)
    const before = structureGeneration()
    const more = editor.state.tr.insertText('y', 2)
    noteFloatTransaction(more)
    editor.view.dispatch(more)
    expect(structureGeneration()).toBe(before)
    const split = editor.state.tr.split(2)
    noteFloatTransaction(split)
    editor.view.dispatch(split)
    expect(structureGeneration()).toBe(before + 1)
  })
})

describe('rounds counted while a tail streamed', () => {
  it('do not cut short a paragraph whose box moved once the tail has settled', () => {
    const el = document.createElement('p')
    let height = 20
    sized(el, () => ({ width: 400, height }))
    const view = fakeView(el)
    const cache = new SettledParagraphCache<number[]>(shiftAll)
    const fn = vi.fn<() => number[]>()
    const node = {} as ProseMirrorNode
    const passOn = () => {
      cache.beginPass(view)
      return cache.measure(view, node, 1, fn)
    }
    for (let i = 1; i <= MAX_PARA_ROUNDS; i++) fn.mockReturnValueOnce([i])
    for (let i = 1; i <= MAX_PARA_ROUNDS; i++) passOn()
    height = 40
    cache.restartRounds()
    fn.mockReturnValueOnce([7]).mockReturnValueOnce([8]).mockReturnValueOnce([8])
    expect(passOn()).toEqual([7])
    expect(passOn()).toEqual([8])
    expect(passOn()).toEqual([8])
    expect(passOn()).toEqual([8])
    expect(fn).toHaveBeenCalledTimes(MAX_PARA_ROUNDS + 3)
  })
})

describe('paragraphs a late pass re-wraps in place', () => {
  it('are measured again once the tail has settled; the others keep their results', () => {
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: {
        type: 'doc',
        content: ['plain words', 'tab\there'].map((text) => ({
          type: 'docParagraph',
          content: [{ type: 'text', text }],
        })),
      },
    })
    liveEditors.push(editor)
    const { view } = editor
    const cache = new SettledParagraphCache<number[]>(shiftAll, () => true)
    const paras: Array<{ node: ProseMirrorNode; pos: number }> = []
    view.state.doc.descendants((node, pos) => {
      if (node.isTextblock) paras.push({ node, pos })
      return !node.isTextblock
    })
    for (const el of Array.from(view.dom.children))
      sized(el as HTMLElement, () => ({ width: 400, height: 20 }))
    const measured: string[] = []
    const pass = () =>
      cache.measureAll(view, paras, (para) => {
        measured.push(para.node.textContent)
        return []
      })
    pass()
    pass()
    expect(measured).toEqual(['plain words', 'tab\there'])
    expect(cache.forgetLateRewrapped(view.state.doc)).toEqual([paras[1].node])
    pass()
    expect(measured).toEqual(['plain words', 'tab\there', 'tab\there'])
  })
})
