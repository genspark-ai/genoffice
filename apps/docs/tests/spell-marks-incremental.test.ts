/** The spelling lines are kept up change by change: how much work an edit costs, and that it cannot drift from a full read. */
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { Editor } from '@tiptap/core'
import { Decoration, DecorationSet } from '@tiptap/pm/view'
import { editorExtensions } from '../src/renderer/editor/extensions'
import {
  SPELL_HIGHLIGHT,
  refreshSpellMarks,
  setSpellMarksActive,
  spanAfterChange,
  spellMarkWords,
} from '../src/renderer/editor/spell-marks'
import {
  forgetIgnoredWords,
  ignoreSpellingOnce,
  setWordAside,
} from '../src/renderer/editor/spell-menu'

const PARAGRAPHS = 200
const WORDS = 10
const LETTERS = 'bcdfghjklm'
/** a made-up word no dictionary holds, different for every number */
const madeUp = (n: number) =>
  'q' +
  String(n)
    .split('')
    .map((d) => LETTERS[Number(d)])
    .join('') +
  'x'
const paragraph = (p: number) => ({
  type: 'docParagraph',
  content: [
    {
      type: 'text',
      text: Array.from({ length: WORDS }, (_, w) => madeUp(p * WORDS + w)).join(' '),
    },
  ],
})

type Globals = { CSS?: unknown; Highlight?: unknown; desktop?: unknown }

describe('spelling marks kept up incrementally', () => {
  let editor: Editor
  let element: HTMLElement
  let highlight: Set<Range>
  let lookups: ReturnType<typeof vi.fn>
  let created: ReturnType<typeof vi.spyOn>
  let added: ReturnType<typeof vi.spyOn>
  let removed: ReturnType<typeof vi.spyOn>
  let layoutReads: ReturnType<typeof vi.spyOn>
  const globals = globalThis as Globals
  const before = { CSS: globals.CSS, Highlight: globals.Highlight }

  beforeEach(() => {
    globals.CSS = { highlights: new Map<string, Set<Range>>() }
    globals.Highlight = class extends Set<Range> {}
    lookups = vi.fn((word: string) => /^q[b-m]*x?$/.test(word) || word === 'teh')
    ;(window as unknown as Globals).desktop = { spellIsMisspelled: lookups }
    element = document.createElement('div')
    document.body.appendChild(element)
    editor = new Editor({
      element,
      extensions: editorExtensions,
      content: {
        type: 'doc',
        content: Array.from({ length: PARAGRAPHS }, (_, p) => paragraph(p)),
      },
    })
    refreshSpellMarks(editor)
    setSpellMarksActive(editor, true)
    highlight = (globals.CSS as { highlights: Map<string, Set<Range>> }).highlights.get(
      SPELL_HIGHLIGHT,
    )!
    created = vi.spyOn(document, 'createRange')
    added = vi.spyOn(highlight, 'add')
    removed = vi.spyOn(highlight, 'delete')
    layoutReads = vi.spyOn(Element.prototype, 'getBoundingClientRect')
    lookups.mockClear()
  })
  afterEach(() => {
    vi.restoreAllMocks()
    forgetIgnoredWords()
    editor.destroy()
    element.remove()
    globals.CSS = before.CSS
    globals.Highlight = before.Highlight
    delete (window as unknown as Globals).desktop
  })

  /** what is on the page, in document order */
  const drawn = () =>
    [...highlight]
      .map((range) => ({
        from: editor.view.posAtDOM(range.startContainer, range.startOffset),
        word: range.toString(),
      }))
      .sort((a, b) => a.from - b.from)
      .map((m) => `${m.word}@${m.from}`)
  /** what reading the whole document afresh gives */
  const full = () =>
    spellMarkWords(editor.state, 0, editor.state.doc.content.size).map((w) => `${w.word}@${w.from}`)
  const reset = () => {
    for (const spy of [lookups, created, added, removed, layoutReads]) spy.mockClear()
  }

  it('draws every misspelled word when Spelling is turned on', () => {
    expect(highlight.size).toBe(PARAGRAPHS * WORDS)
    expect(drawn()).toEqual(full())
  })

  it('redraws only the paragraph typed in, and reads no layout for it', () => {
    const KEYS = 50
    editor.commands.setTextSelection(editor.state.doc.content.size - 1)
    reset()
    for (let i = 0; i < KEYS; i++) editor.commands.insertContent(i % 6 === 5 ? ' ' : 'k')
    // the typed words are new to the dictionary cache; the 2000 the page came with are not asked again
    expect(lookups.mock.calls.length).toBeLessThanOrEqual(KEYS)
    // each key re-reads at most the words of its own paragraph, not the document's
    const most = KEYS * (WORDS + KEYS / 6 + 2)
    expect(created.mock.calls.length).toBeLessThanOrEqual(most)
    expect(added.mock.calls.length).toBeLessThanOrEqual(most)
    expect(removed.mock.calls.length).toBeLessThanOrEqual(most)
    expect(layoutReads).not.toHaveBeenCalled()
    expect(drawn()).toEqual(full())
  })

  it('does nothing when only the selection moves inside a paragraph', () => {
    editor.commands.setTextSelection(30)
    reset()
    for (const at of [31, 32, 33, 40, 400, 9000]) editor.commands.setTextSelection(at)
    editor.view.dispatch(editor.state.tr.setMeta('unrelated', true))
    expect(lookups).not.toHaveBeenCalled()
    expect(created).not.toHaveBeenCalled()
    expect(added).not.toHaveBeenCalled()
    expect(removed).not.toHaveBeenCalled()
    expect(layoutReads).not.toHaveBeenCalled()
    expect(drawn()).toEqual(full())
  })

  it('stays equal to a full read through a series of edits', () => {
    const size = () => editor.state.doc.content.size
    const steps: (() => void)[] = [
      () => editor.commands.setTextSelection(5),
      () => editor.commands.insertContent('teh '),
      () => editor.commands.insertContent('k'),
      () => editor.commands.splitBlock(),
      () => editor.commands.setTextSelection(Math.floor(size() / 2)),
      () => editor.commands.insertContent(' qbbx qccx '),
      () => editor.commands.deleteRange({ from: 40, to: 260 }),
      () => editor.commands.setTextSelection({ from: 300, to: 320 }),
      () => editor.commands.setMark('bold'),
      () => editor.commands.joinBackward(),
      () => ignoreSpellingOnce(editor, spellMarkWords(editor.state, 0, size())[3]),
      () => {
        setWordAside(madeUp(1500), 'ignored')
        refreshSpellMarks(editor)
      },
      () => editor.commands.undo(),
      () => editor.commands.undo(),
      () => editor.commands.setTextSelection(size() - 1),
      () => {
        for (const key of ' teh qddx') editor.commands.insertContent(key)
      },
      () => editor.commands.setTextSelection(1),
      () => editor.view.dispatch(editor.state.tr.delete(1, 500)),
      () => {
        const first = editor.state.doc.firstChild!
        editor.view.dispatch(editor.state.tr.insert(size(), [first, first]))
      },
      () => setSpellMarksActive(editor, false),
      () => setSpellMarksActive(editor, true),
    ]
    steps.forEach((step, i) => {
      step()
      expect(drawn(), `after step ${i}`).toEqual(full())
      expect(new Set(drawn()).size, `after step ${i}`).toBe(highlight.size)
    })
  })

  it('tells two copies of one paragraph node apart when only one of them is marked', () => {
    const size = () => editor.state.doc.content.size
    const first = editor.state.doc.firstChild!
    editor.view.dispatch(editor.state.tr.insert(size(), [first, first]))
    const copy = size() - 2 * first.nodeSize
    const inCopy = spellMarkWords(editor.state, copy, copy + first.nodeSize - 1)
    expect(inCopy).toHaveLength(WORDS)
    for (const word of inCopy) ignoreSpellingOnce(editor, word)
    expect(drawn()).toEqual(full())
    // the paragraph before a deleted one and the one after it end up at one position
    editor.view.dispatch(editor.state.tr.delete(0, first.nodeSize))
    expect(drawn()).toEqual(full())
    editor.view.dispatch(editor.state.tr.delete(copy - first.nodeSize, copy))
    expect(drawn()).toEqual(full())
    expect(highlight.size).toBe(full().length)
  })

  it('follows the window when it scrolls, also from one copy of a paragraph node to another', async () => {
    const first = editor.state.doc.firstChild!
    editor.view.dispatch(editor.state.tr.insert(editor.state.doc.content.size, first))
    const size = editor.state.doc.content.size
    let shown = 100
    layoutReads.mockReturnValue({ top: 0, bottom: 600, left: 0, right: 800 } as DOMRect)
    vi.spyOn(editor.view, 'posAtCoords').mockImplementation(() => ({ pos: shown, inside: -1 }))
    const scrolled = async (to: number) => {
      shown = to
      document.dispatchEvent(new Event('scroll'))
      await new Promise((done) => requestAnimationFrame(done))
      return spellMarkWords(editor.state, to - 6000, to + 6000).map((w) => `${w.word}@${w.from}`)
    }
    const top = await scrolled(100)
    expect(top.length).toBeGreaterThan(WORDS)
    expect(top.length).toBeLessThan(full().length)
    expect(drawn()).toEqual(top)
    // only the second copy is in reach now
    const bottom = await scrolled(size - 100)
    expect(bottom[0]).not.toBe(top[0])
    expect(drawn()).toEqual(bottom)
    const back = await scrolled(100)
    expect(drawn()).toEqual(back)
  })

  it('draws a range again when the view re-rendered its text without a change of the document', () => {
    const range = [...highlight][0]
    reset()
    // a decoration of some other feature wraps part of the first word: its text node is split
    editor.view.setProps({
      decorations: (state) =>
        DecorationSet.create(state.doc, [Decoration.inline(2, 4, { class: 'other' })]),
    })
    expect(lookups).not.toHaveBeenCalled()
    // the first paragraph's lines, not the document's
    expect(created.mock.calls.length).toBeLessThanOrEqual(WORDS)
    expect(removed.mock.calls.length).toBeGreaterThan(0)
    expect(highlight.has(range)).toBe(false)
    expect(drawn()).toEqual(full())
    expect(highlight.size).toBe(PARAGRAPHS * WORDS)
  })

  it('takes every line off when the editor goes away or Spelling is turned off', () => {
    setSpellMarksActive(editor, false)
    expect(highlight.size).toBe(0)
    setSpellMarksActive(editor, true)
    expect(highlight.size).toBe(PARAGRAPHS * WORDS)
    editor.destroy()
    expect(highlight.size).toBe(0)
  })
})

describe('the shown span follows an edit without a layout read', () => {
  const doc = (...paragraphs: string[]) =>
    new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: {
        type: 'doc',
        content: paragraphs.map((text) => ({
          type: 'docParagraph',
          content: text ? [{ type: 'text', text }] : [],
        })),
      },
    })

  it('shifts the end for an edit inside it, both ends for one before it, neither for one after', () => {
    const editor = doc('aaaa aaaa', 'bbbb bbbb', 'cccc cccc')
    const before = editor.state.doc
    editor.view.dispatch(editor.state.tr.insertText('xy', 14))
    const after = editor.state.doc
    expect(spanAfterChange({ from: 2, to: 30 }, before, after)).toEqual({ from: 2, to: 32 })
    expect(spanAfterChange({ from: 20, to: 30 }, before, after)).toEqual({ from: 22, to: 32 })
    expect(spanAfterChange({ from: -50, to: 8 }, before, after)).toEqual({ from: -50, to: 8 })
    expect(spanAfterChange({ from: 2, to: 30 }, after, after)).toEqual({ from: 2, to: 30 })
    // a repeated letter: the two ends of the difference overlap
    editor.view.dispatch(editor.state.tr.insertText('a', 3))
    expect(spanAfterChange({ from: 2, to: 32 }, after, editor.state.doc)).toEqual({
      from: 2,
      to: 33,
    })
    editor.destroy()
  })

  it('cannot tell when an end of the span is inside the changed text', () => {
    const editor = doc('aaaa aaaa', 'bbbb bbbb', 'cccc cccc')
    const before = editor.state.doc
    editor.view.dispatch(editor.state.tr.delete(3, 25))
    expect(spanAfterChange({ from: 10, to: 30 }, before, editor.state.doc)).toBeUndefined()
    editor.destroy()
  })
})
