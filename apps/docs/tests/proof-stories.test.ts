/**
 * The stories a spelling check goes through after the body: headers and footers read without
 * being opened, text boxes in page order, and the Ignore Once words a closed header keeps.
 */
import { afterEach, describe, expect, it, vi } from 'vitest'
import { Editor } from '@tiptap/core'
import type { HeaderFooter } from '@genoffice/docx-engine'
import { textboxEditorsIn, trackTextboxEditor } from '../src/renderer/editor/active-editor'
import { textboxSubExtensions } from '../src/renderer/editor/extensions'
import { hfStoryDoc, mountHfEditor, type HfEditorHandle } from '../src/renderer/editor/hf-editor'
import { docHyphenation, hasHyphenWords, hyphenationOf } from '../src/renderer/editor/hyphenation'
import {
  misspellingAfterCaret,
  misspellingFrom,
  replaceEveryWord,
  type ProofStory,
} from '../src/renderer/editor/proof-stories'
import {
  forgetKeptIgnoredOnce,
  ignoreSpellingOnce,
  keptIgnoredOnce,
  spellingDismissed,
} from '../src/renderer/editor/spell-menu'
import { spellWords } from '../src/renderer/editor/spell-walk'

const wrong = (word: string) => word.startsWith('x')
const editors: Editor[] = []
const handles: HfEditorHandle[] = []

afterEach(() => {
  for (const h of handles.splice(0)) if (!h.editor.isDestroyed) h.exit()
  for (const e of editors.splice(0)) if (!e.isDestroyed) e.destroy()
  document.body.replaceChildren()
  forgetKeptIgnoredOnce()
})

function box(...lines: string[]): Editor {
  const element = document.createElement('div')
  document.body.append(element)
  const editor = new Editor({
    element,
    extensions: textboxSubExtensions,
    content: {
      type: 'doc',
      content: lines.map((line) => ({
        type: 'docParagraph',
        content: line ? [{ type: 'text', text: line }] : undefined,
      })),
    },
  })
  editors.push(editor)
  return editor
}

const header = (...lines: string[]): HeaderFooter => ({
  text: '',
  paras: lines.map((line) => ({ runs: [{ text: line }] })),
})

function mount(value: HeaderFooter, storyKey?: string): HfEditorHandle {
  const host = document.createElement('div')
  document.body.append(host)
  const handle = mountHfEditor(host, {
    value,
    pageNo: '1',
    pageTotal: '1',
    spellcheck: false,
    storyKey,
    onCommit: () => {},
    onExit: () => host.remove(),
  })
  handles.push(handle)
  return handle
}

const open = vi.fn()
const story = (editor: Editor): ProofStory => ({
  doc: () => (editor.isDestroyed ? null : editor.state.doc),
  editor: () => editor,
  open: () => {
    open()
    return Promise.resolve(editor)
  },
  dismissed: (word) => spellingDismissed(editor.state, word),
})
const closed = (value: HeaderFooter, key: string): ProofStory => ({
  doc: () => hfStoryDoc(value),
  editor: () => null,
  open: () => Promise.resolve(null),
  dismissed: (word) => keptIgnoredOnce(key, word),
})

describe('a header or footer read without opening it', () => {
  it('holds the text at the positions its editor gives it, table rows included', () => {
    const value: HeaderFooter = {
      text: '',
      paras: [
        {
          runs: [],
          cells: [{ paras: [[{ text: 'logo xrow' }]] }, { paras: [[{ text: 'right' }]] }],
        },
        { runs: [{ text: 'Annual ' }, { text: 'xreport', bold: true }] },
      ],
    }
    const doc = hfStoryDoc(value)!
    expect(doc.toJSON()).toEqual(mount(value).editor.state.doc.toJSON())
    expect(
      spellWords(doc)
        .filter((w) => wrong(w.word))
        .map((w) => w.word),
    ).toEqual(['xrow', 'xreport'])
    expect(hfStoryDoc(value)).toBe(doc)
    expect(hfStoryDoc(null)).toBeNull()
  })
})

describe('the walk through the stories', () => {
  it('goes on from a place in one story through the ones after it, and opens none', () => {
    open.mockClear()
    const stories = [
      closed(header('fine xhead here'), 'h'),
      story(box('all good')),
      story(box('xbox one', 'and xtwo')),
    ]
    const first = misspellingFrom(stories, 0, 0, wrong)!
    expect([first.story, first.word.word]).toEqual([0, 'xhead'])
    const second = misspellingFrom(stories, 0, first.word.to, wrong)!
    expect([second.story, second.word.word]).toEqual([2, 'xbox'])
    const third = misspellingFrom(stories, 2, second.word.to, wrong)!
    expect([third.story, third.word.word]).toEqual([2, 'xtwo'])
    expect(misspellingFrom(stories, 2, third.word.to, wrong)).toBeNull()
    expect(misspellingFrom(stories, 3, 0, wrong)).toBeNull()
    expect(open).not.toHaveBeenCalled()
  })

  it('passes a story that is gone and a word set aside', () => {
    const gone = box('xgone')
    const kept = box('xkept xnext')
    ignoreSpellingOnce(kept, { from: 1, to: 6 })
    gone.destroy()
    const hit = misspellingFrom([story(gone), story(kept)], 0, 0, wrong)!
    expect([hit.story, hit.word.word]).toEqual([1, 'xnext'])
  })

  it('Next Misspelling starts at the caret, takes the other stories in order and comes round', () => {
    const body = box('xfirst then xsecond')
    const stories = [story(body), closed(header('xhead'), 'h'), story(box('xbox'))]
    const asked: string[] = []
    const lookup = (word: string) => {
      asked.push(word)
      return wrong(word)
    }
    const at = (start: number, empty: boolean, to: number) => {
      const hit = misspellingAfterCaret(stories, start, { empty, to }, lookup)
      return hit && `${hit.story}:${hit.word.word}`
    }
    // the word the caret is in counts, a selected one does not
    expect(at(0, true, 3)).toBe('0:xfirst')
    expect(at(0, false, 7)).toBe('0:xsecond')
    expect(at(0, false, 20)).toBe('1:xhead')
    expect(at(1, false, 6)).toBe('2:xbox')
    expect(at(2, false, 5)).toBe('0:xfirst')
    asked.length = 0
    expect(at(0, false, 20)).toBe('1:xhead')
    expect(asked).toEqual(['xhead'])
    expect(misspellingAfterCaret(stories, 0, { empty: true, to: 1 }, () => false)).toBeNull()
    // one story: the words before the caret come last
    expect(misspellingAfterCaret([stories[0]], 0, { empty: false, to: 20 }, wrong)!.word.word).toBe(
      'xfirst',
    )
  })

  it('Change All in a story changes every occurrence there and keeps the format', () => {
    const editor = box('xteh cat', 'and xteh dog xtehs')
    editor.chain().setTextSelection({ from: 1, to: 5 }).setMark('bold').run()
    expect(replaceEveryWord(editor, 'xteh', 'the')).toBe(2)
    expect(editor.state.doc.textContent).toBe('the catand the dog xtehs')
    expect(editor.state.doc.nodeAt(1)!.marks.map((m) => m.type.name)).toContain('bold')
    expect(replaceEveryWord(editor, 'xteh', 'the')).toBe(0)
  })
})

describe('Ignore Once in a header', () => {
  it('holds after the header closes and when it opens again', () => {
    const value = header('an xodd word and xodd again')
    const first = mount(value, 'part')
    const [once, twice] = spellWords(first.editor.state.doc).filter((w) => w.word === 'xodd')
    ignoreSpellingOnce(first.editor, once)
    first.exit()
    expect(keptIgnoredOnce('part', once)).toBe(true)
    expect(keptIgnoredOnce('part', twice)).toBe(false)
    expect(keptIgnoredOnce('other', once)).toBe(false)
    // the closed header is walked past the word
    expect(misspellingFrom([closed(value, 'part')], 0, 0, wrong)!.word).toEqual(twice)

    const again = mount(value, 'part')
    expect(spellingDismissed(again.editor.state, once)).toBe(true)
    expect(spellingDismissed(again.editor.state, twice)).toBe(false)
    again.exit()
    expect(keptIgnoredOnce('part', once)).toBe(true)
  })

  it('is not carried to other text standing at the same place, nor to another document', () => {
    const first = mount(header('an xodd word'), 'part')
    ignoreSpellingOnce(first.editor, { from: 4, to: 8 })
    first.exit()
    const other = mount(header('an xelse word'), 'part')
    expect(spellingDismissed(other.editor.state, { from: 4, to: 9, word: 'xelse' })).toBe(false)
    other.exit()
    expect(keptIgnoredOnce('part', { from: 4, to: 8, word: 'xodd' })).toBe(false)

    const third = mount(header('an xodd word'), 'part')
    ignoreSpellingOnce(third.editor, { from: 4, to: 8 })
    third.exit()
    forgetKeptIgnoredOnce()
    expect(keptIgnoredOnce('part', { from: 4, to: 8, word: 'xodd' })).toBe(false)
  })

  it('a header mounted without a part name keeps nothing', () => {
    const handle = mount(header('an xodd word'))
    ignoreSpellingOnce(handle.editor, { from: 4, to: 8 })
    handle.exit()
    const again = mount(header('an xodd word'))
    expect(spellingDismissed(again.editor.state, { from: 4, to: 8, word: 'xodd' })).toBe(false)
  })
})

describe('the text boxes of the page', () => {
  it('are listed in the order they stand, without the ones that are gone or elsewhere', () => {
    const root = document.createElement('div')
    document.body.append(root)
    const a = box('a')
    const b = box('b')
    const c = box('c')
    const outside = box('outside')
    root.append(c.view.dom.parentElement!, a.view.dom.parentElement!, b.view.dom.parentElement!)
    const commit = vi.fn()
    const setEditing = vi.fn()
    const drops = [a, b, c, outside].map((editor) =>
      trackTextboxEditor({ editor, commit, setEditing }),
    )
    expect(textboxEditorsIn(root).map((t) => t.editor)).toEqual([c, a, b])
    a.destroy()
    expect(textboxEditorsIn(root).map((t) => t.editor)).toEqual([c, b])
    drops[2]()
    expect(textboxEditorsIn(root).map((t) => t.editor)).toEqual([b])
    for (const drop of drops) drop()
    expect(textboxEditorsIn(document.body)).toEqual([])
  })

  it('take Ignore Once, and break words by the rules of the document', () => {
    const editor = box('xone xtwo')
    ignoreSpellingOnce(editor, { from: 1, to: 5 })
    expect(spellingDismissed(editor.state, { from: 1, to: 5, word: 'xone' })).toBe(true)
    expect(spellingDismissed(editor.state, { from: 6, to: 10, word: 'xtwo' })).toBe(false)
    expect(hyphenationOf(editor)).toBe(docHyphenation())
    expect(hyphenationOf(mount(header('text')).editor)).toBe(docHyphenation())
    expect(hasHyphenWords(editor.state.doc, { ...docHyphenation(), on: false })).toBe(false)
  })
})
