import { describe, expect, it, vi } from 'vitest'
import { SearchQuery } from '@codemirror/search'
import { EditorState, Text } from '@codemirror/state'
import { EditorView } from '@codemirror/view'
import type { FindOptions } from '@genoffice/ui'
import { collectMatches, findHighlight, type FindRange } from '../src/renderer/source/cm-find'
import { cmFindTarget } from '../src/renderer/source/find-target'

const opts = { matchCase: false, wholeWord: false }

function cmReference(doc: Text, query: string, options: FindOptions): FindRange[] {
  if (!query) return []
  const q = new SearchQuery({
    search: query,
    caseSensitive: options.matchCase,
    wholeWord: options.wholeWord,
    literal: true,
  })
  const out: FindRange[] = []
  const cursor = q.getCursor(doc)
  for (let m = cursor.next(); !m.done; m = cursor.next()) {
    out.push({ from: m.value.from, to: m.value.to })
  }
  return out
}

describe('collectMatches', () => {
  it('honors matchCase and wholeWord', () => {
    const doc = EditorState.create({ doc: '<p class="a">Cat cats CAT</p>' }).doc
    expect(collectMatches(doc, 'cat', opts)).toHaveLength(3)
    expect(collectMatches(doc, 'cat', { matchCase: false, wholeWord: true })).toHaveLength(2)
    expect(collectMatches(doc, 'CAT', { matchCase: true, wholeWord: false })).toHaveLength(1)
    expect(collectMatches(doc, '', opts)).toEqual([])
  })

  it('treats the query literally', () => {
    const doc = EditorState.create({ doc: 'a.b axb a.b' }).doc
    expect(collectMatches(doc, 'a.b', opts)).toEqual([
      { from: 0, to: 3 },
      { from: 8, to: 11 },
    ])
  })

  it('matches CodeMirror SearchQuery identically across whole-word, NFKD, Turkish, and multi-line cases', () => {
    const docs = [
      'afoo foo Foo bar\nalpha İstanbul foo\ncafé cafe ﬁ fi\n¹ 1 \u00A0 space\ntext<p> <pre> <p>text <> a<>b\nxa.a.a a.a\naaa aaaa xaaa\n<td class="x">hello</td>\n한글 foo 테스트\nﬁ',
      'text<p>hello</p>\n_foo foo_ foo\nfoo\nfoo\n',
    ]
    const queries = [
      'foo',
      '<p',
      'p>',
      '<>',
      'a.a',
      'aa',
      'cafe',
      'café',
      'fi',
      'ﬁ',
      'e',
      '1',
      ' ',
      'İstanbul',
      'i\u0307stanbul',
      '한글',
      'foo\nfoo',
    ]
    const optMatrix: FindOptions[] = [
      { matchCase: false, wholeWord: false },
      { matchCase: true, wholeWord: false },
      { matchCase: false, wholeWord: true },
      { matchCase: true, wholeWord: true },
    ]

    for (const src of docs) {
      const doc = Text.of(src.split('\n'))
      for (const q of queries) {
        for (const o of optMatrix) {
          expect(collectMatches(doc, q, o)).toEqual(cmReference(doc, q, o))
        }
      }
    }

    // Explicit regressions for the review cases:
    expect(
      collectMatches(Text.of(['text<p>']), '<p', { matchCase: false, wholeWord: true }),
    ).toEqual([{ from: 4, to: 6 }])
    expect(collectMatches(Text.of(['café']), 'cafe', opts)).toEqual([{ from: 0, to: 4 }])
    expect(collectMatches(Text.of(['ﬁ']), 'fi', opts)).toEqual([{ from: 0, to: 1 }])
    expect(collectMatches(Text.of(['alpha İstanbul foo']), 'i\u0307stanbul', opts)).toEqual([
      { from: 6, to: 14 },
    ])
  })

  it('does not silently cap matches beyond 20,000', () => {
    const count = 25_000
    const doc = Text.of(Array.from({ length: count }, () => '<td>x</td>'))
    expect(collectMatches(doc, '<td>', opts)).toHaveLength(count)
  })
})

describe('cmFindTarget', () => {
  function setup(text: string, onBeforeReplace?: (view: EditorView) => void) {
    const changed = new Set<() => void>()
    const onChange = vi.fn()
    const view = new EditorView({
      state: EditorState.create({ doc: text, extensions: [findHighlight] }),
      parent: document.body,
      dispatchTransactions: (trs, v) => {
        v.update(trs)
        if (trs.some((tr) => tr.docChanged)) {
          onChange(v.state.doc.toString())
          for (const l of changed) l()
        }
      },
    })
    const target = cmFindTarget(
      view,
      (l) => {
        changed.add(l)
        return () => changed.delete(l)
      },
      onBeforeReplace ? () => onBeforeReplace(view) : undefined,
    )
    return { view, target, onChange }
  }

  it('paints hits and replaces through regular transactions', () => {
    const { view, target, onChange } = setup('<h1>Hello</h1>\n<p>hello hello</p>')
    expect(target.search('hello', opts, 0)).toBe(3)
    expect(onChange).not.toHaveBeenCalled()
    let hits = 0
    view.state.field(findHighlight).between(0, view.state.doc.length, () => {
      hits++
    })
    expect(hits).toBe(3)

    target.replaceOne(0, 'Bye')
    expect(view.state.doc.toString()).toBe('<h1>Bye</h1>\n<p>hello hello</p>')
    expect(onChange).toHaveBeenCalledTimes(1)

    expect(target.search('hello', opts, 0)).toBe(2)
    target.replaceAll('x')
    expect(view.state.doc.toString()).toBe('<h1>Bye</h1>\n<p>x x</p>')
    expect(target.search('hello', opts, 0)).toBe(0)
    view.destroy()
  })

  it('updates active hit incrementally without dropping highlights', () => {
    const { view, target } = setup('foo one foo two foo')
    expect(target.search('foo', { matchCase: false, wholeWord: true }, 0)).toBe(3)
    const activeRanges = () => {
      const active: Array<[number, number]> = []
      let total = 0
      view.state.field(findHighlight).between(0, view.state.doc.length, (from, to, val) => {
        total++
        if ((val.spec as { class?: string }).class?.includes('search-hit-active')) {
          active.push([from, to])
        }
      })
      return { total, active }
    }
    expect(activeRanges()).toEqual({ total: 3, active: [[0, 3]] })
    target.activate(2)
    expect(view.state.selection.main).toMatchObject({ from: 16, to: 19 })
    expect(activeRanges()).toEqual({ total: 3, active: [[16, 19]] })
    target.activate(1)
    expect(view.state.selection.main).toMatchObject({ from: 8, to: 11 })
    expect(activeRanges()).toEqual({ total: 3, active: [[8, 11]] })
    target.clear()
    expect(activeRanges()).toEqual({ total: 0, active: [] })
    view.destroy()
  })

  it('replaces all matches even above 20,000 hits', () => {
    const count = 25_000
    const { view, target } = setup(Array.from({ length: count }, () => '<td>x</td>').join('\n'))
    expect(target.search('<td>', opts, 0)).toBe(count)
    target.replaceAll('<th>')
    expect(target.search('<td>', opts, 0)).toBe(0)
    expect(target.search('<th>', opts, 0)).toBe(count)
    view.destroy()
  })

  it('flushes pending drafts immediately before replacements', () => {
    const order: string[] = []
    const { view, target } = setup('<p>before</p>', (editor) => {
      order.push(editor.state.doc.toString())
      editor.dispatch({ changes: { from: 0, insert: 'x' } })
    })
    target.search('before', opts, 0)
    target.replaceAll('after')
    expect(order).toEqual(['<p>before</p>'])
    expect(view.state.doc.toString()).toBe('x<p>after</p>')
    view.destroy()
  })

  it('notifies doc changes once per edit and stops after unsubscribe', () => {
    const { view, target } = setup('abc')
    const listener = vi.fn()
    const off = target.onDocChanged(listener)
    target.search('abc', opts, 0)
    target.activate(0)
    expect(listener).not.toHaveBeenCalled()
    view.dispatch({ changes: { from: 0, insert: 'z' } })
    expect(listener).toHaveBeenCalledTimes(1)
    off()
    view.dispatch({ changes: { from: 0, insert: 'z' } })
    expect(listener).toHaveBeenCalledTimes(1)
    view.destroy()
  })
})
