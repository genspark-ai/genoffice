/**
 * The grammar check outside the body: headers, footers and text boxes are read in the same
 * request, each keeps its own findings and Ignore Once, and the dialog walks them after the body.
 */
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { act, createElement } from 'react'
import { createRoot } from 'react-dom/client'
import { Editor } from '@tiptap/core'
import type { HeaderFooter } from '@genoffice/docx-engine'
import { checkGrammarStories, type GrammarFinding } from '../src/renderer/ai/grammar'
import { SpellingDialog } from '../src/renderer/components/SpellingDialog'
import { editorExtensions, textboxSubExtensions } from '../src/renderer/editor/extensions'
import {
  GRAMMAR_HIGHLIGHT,
  grammarEditorOf,
  grammarState,
  ignoreGrammarFinding,
  setGrammarFindings,
  setGrammarHiddenEverywhere,
} from '../src/renderer/editor/grammar-marks'
import {
  forgetStoryGrammar,
  keptGrammarIgnored,
  keptStoryGrammar,
  resetIgnoredGrammarInStories,
  setKeptStoryGrammar,
} from '../src/renderer/editor/grammar-stories'
import { hfStoryDoc, mountHfEditor, type HfEditorHandle } from '../src/renderer/editor/hf-editor'
import { proofIssueFrom, type ProofStory } from '../src/renderer/editor/proof-stories'
import { CHECK_GRAMMAR_KEY } from '../src/renderer/grammar-pref'
import { LocaleProvider, setModuleLang } from '../src/renderer/i18n/locale'

type Globals = { CSS?: unknown; Highlight?: unknown }
const globals = globalThis as Globals
const before = { CSS: globals.CSS, Highlight: globals.Highlight }
const editors: Editor[] = []
const handles: HfEditorHandle[] = []
let highlights: Map<string, Set<Range>>

beforeEach(() => {
  highlights = new Map()
  globals.CSS = { highlights }
  globals.Highlight = class extends Set<Range> {}
  setModuleLang('en')
})

afterEach(() => {
  vi.restoreAllMocks()
  for (const h of handles.splice(0)) if (!h.editor.isDestroyed) h.exit()
  for (const e of editors.splice(0)) if (!e.isDestroyed) e.destroy()
  document.body.replaceChildren()
  forgetStoryGrammar()
  setGrammarHiddenEverywhere(false)
  localStorage.clear()
  globals.CSS = before.CSS
  globals.Highlight = before.Highlight
})

const paragraphs = (lines: string[]) => ({
  type: 'doc',
  content: lines.map((line) => ({
    type: 'docParagraph',
    content: line ? [{ type: 'text', text: line }] : undefined,
  })),
})

function make(extensions: typeof editorExtensions, lines: string[]): Editor {
  const element = document.createElement('div')
  document.body.append(element)
  const editor = new Editor({ element, extensions, content: paragraphs(lines) as never })
  editors.push(editor)
  return editor
}
const body = (...lines: string[]) => make(editorExtensions, lines)
const box = (...lines: string[]) => {
  const editor = make(textboxSubExtensions as typeof editorExtensions, lines)
  editor.setEditable(false, false)
  return editor
}

const header = (...lines: string[]): HeaderFooter => ({
  text: '',
  paras: lines.map((line) => ({ runs: [{ text: line }] })),
})

function mount(value: HeaderFooter, storyKey: string, onCommit?: (next: HeaderFooter) => void) {
  const host = document.createElement('div')
  document.body.append(host)
  const handle = mountHfEditor(host, {
    value,
    pageNo: '1',
    pageTotal: '1',
    spellcheck: false,
    storyKey,
    onCommit: onCommit ?? (() => {}),
    onExit: () => host.remove(),
  })
  handles.push(handle)
  return handle
}

const finding = (id: string, from: number, quote: string, fix = 'fixed'): GrammarFinding => ({
  id,
  from,
  to: from + quote.length,
  quote,
  message: `wrong: ${quote}`,
  suggestions: [fix],
  key: `k-${id}`,
})

/** a model that reports every "They is" and "It are" it is sent */
const chat = vi.fn(async (_system: string, user: string) => {
  const sent = JSON.parse(user) as Array<{ p: number; text: string }>
  const items = sent.flatMap(({ p, text }) =>
    [
      ['They is', 'They are'],
      ['It are', 'It is'],
    ]
      .filter(([quote]) => text.includes(quote))
      .map(([quote, fix]) => ({
        p,
        quote,
        occurrence: 0,
        message: 'agreement',
        suggestions: [fix],
      })),
  )
  return { ok: true, content: JSON.stringify(items) }
})

const marks = () => [...(highlights.get(GRAMMAR_HIGHLIGHT) ?? [])].map((r) => r.toString())

describe('one check over the body, the headers and footers and the text boxes', () => {
  it('sends them in order under one numbering and locates each finding in its own text', async () => {
    chat.mockClear()
    const main = body('Fine here.', 'They is here.')
    const head = hfStoryDoc(header('Report: It are late.'))
    const side = box('Fine.', 'So They is.')
    const result = await checkGrammarStories([main.state.doc, head, null, side.state.doc], {
      lang: 'en',
      chat,
    })
    expect(chat).toHaveBeenCalledTimes(1)
    const sent = JSON.parse(chat.mock.calls[0][1]) as Array<{ p: number; text: string }>
    expect(sent.map((s) => s.p)).toEqual([0, 1, 2, 3, 4])
    expect(result).toMatchObject({ checked: 5, total: 5 })
    expect(result.findings.map((f) => f.map((x) => x.quote))).toEqual([
      ['They is'],
      ['It are'],
      [],
      ['They is'],
    ])
    const [inBody] = result.findings[0]
    expect(main.state.doc.textBetween(inBody.from, inBody.to)).toBe('They is')
    const [inHead] = result.findings[1]
    expect(head!.textBetween(inHead.from, inHead.to)).toBe('It are')
    const [inBox] = result.findings[3]
    expect(side.state.doc.textBetween(inBox.from, inBox.to)).toBe('They is')
  })

  it('leaves out what Ignore Once set aside in that text only', async () => {
    const main = body('They is here.')
    const side = box('They is here.')
    const first = await checkGrammarStories([main.state.doc, side.state.doc], { lang: 'en', chat })
    const result = await checkGrammarStories([main.state.doc, side.state.doc], {
      lang: 'en',
      chat,
      ignored: (story) => (story === 1 ? new Set([first.findings[1][0].key]) : undefined),
    })
    expect(result.findings.map((f) => f.length)).toEqual([1, 0])
  })

  it('walks the findings of a story along with its misspelled words', () => {
    const doc = box('They is xhere today.').state.doc
    const found = [finding('a', 1, 'They is')]
    const story: ProofStory = {
      doc: () => doc,
      editor: () => null,
      open: () => Promise.resolve(null),
      dismissed: () => false,
      grammar: () => found,
    }
    const wrong = (word: string) => word.startsWith('x')
    const blank: ProofStory = { ...story, doc: () => box('Fine.').state.doc, grammar: () => [] }
    expect(proofIssueFrom([blank, story], 0, 0, wrong, true)).toMatchObject({
      story: 1,
      grammar: { id: 'a' },
      word: { from: 1, to: 8, word: 'They is' },
    })
    expect(proofIssueFrom([blank, story], 1, 8, wrong, true)).toMatchObject({
      story: 1,
      word: { word: 'xhere' },
    })
    expect(proofIssueFrom([blank, story], 0, 0, wrong, false)?.word.word).toBe('xhere')
    expect(proofIssueFrom([blank, story], 1, 14, wrong, true)).toBeNull()
  })
})

describe('the findings of a header or footer', () => {
  const value = header('Report: It are late.', 'They is here.')

  it('wait while it is closed, are marked when it opens and go with an edited paragraph', () => {
    const doc = hfStoryDoc(value)
    setKeptStoryGrammar('h1', [finding('a', 9, 'It are'), finding('b', 23, 'They is')])
    expect(doc!.textBetween(23, 30)).toBe('They is')
    expect(keptStoryGrammar('h1', doc).map((f) => f.id)).toEqual(['a', 'b'])
    expect(marks()).toEqual([])

    const open = mount(value, 'h1')
    expect(grammarState(open.editor.state)!.findings.map((f) => f.id)).toEqual(['a', 'b'])
    expect(marks()).toEqual(['It are', 'They is'])
    expect(grammarEditorOf('b')).toBe(open.editor)
    open.editor.commands.insertContentAt(1, 'A ')
    expect(grammarState(open.editor.state)!.findings.map((f) => f.id)).toEqual(['b'])
    expect(marks()).toEqual(['They is'])
    open.exit()
    expect(marks()).toEqual([])
    // the part as it was saved is not the text the finding was made in any more
    expect(keptStoryGrammar('h1', doc).map((f) => f.id)).toEqual([])
    expect(
      keptStoryGrammar('h1', hfStoryDoc(header('A Report: It are late.', 'They is here.'))),
    ).toHaveLength(1)
    expect(keptStoryGrammar('h2', doc)).toEqual([])
  })

  it('keep Ignore Once through closing, until the ignored ones are reset', () => {
    setKeptStoryGrammar('h1', [finding('a', 9, 'It are')])
    const open = mount(value, 'h1')
    ignoreGrammarFinding(open.editor, 'a')
    open.exit()
    expect(keptStoryGrammar('h1', hfStoryDoc(value))).toEqual([])
    expect([...keptGrammarIgnored('h1')!]).toEqual(['k-a'])
    const again = mount(value, 'h1')
    expect([...grammarState(again.editor.state)!.ignored]).toEqual(['k-a'])
    resetIgnoredGrammarInStories()
    expect(grammarState(again.editor.state)!.ignored.size).toBe(0)
    again.exit()
    expect(keptGrammarIgnored('h1')).toBeUndefined()

    setKeptStoryGrammar('h1', [finding('a', 9, 'It are')])
    forgetStoryGrammar()
    expect(keptStoryGrammar('h1', hfStoryDoc(value))).toEqual([])
  })
})

describe('the marks of a text box', () => {
  it('are drawn while it is in text mode, and hidden with Hide Grammar Errors', () => {
    const side = box('They is here.', 'It are late.')
    setGrammarFindings(side, [finding('a', 1, 'They is'), finding('b', 16, 'It are')])
    expect(marks()).toEqual([])
    side.setEditable(true, false)
    expect(marks()).toEqual(['They is', 'It are'])
    setGrammarHiddenEverywhere(true)
    expect(marks()).toEqual([])
    expect(grammarState(side.state)!.findings).toHaveLength(2)
    // an editor made while they are hidden starts hidden
    expect(grammarState(box('They is.').state)!.hidden).toBe(true)
    setGrammarHiddenEverywhere(false)
    expect(marks()).toEqual(['They is', 'It are'])
    side.setEditable(false, false)
    expect(marks()).toEqual([])
  })

  it('cost nothing on an update that changes neither the findings nor their text', () => {
    const lines = Array.from({ length: 40 }, (_, i) => `They is line ${i}.`)
    const side = box(...lines)
    side.setEditable(true, false)
    const found: GrammarFinding[] = []
    side.state.doc.forEach((_node, offset, i) =>
      found.push(finding(`f${i}`, offset + 1, 'They is')),
    )
    setGrammarFindings(side, found)
    expect(marks()).toHaveLength(40)
    const created = vi.spyOn(document, 'createRange')
    const highlight = highlights.get(GRAMMAR_HIGHLIGHT)!
    const removed = vi.spyOn(highlight, 'delete')
    for (let pos = 1; pos <= 30; pos++) side.commands.setTextSelection(pos)
    expect(created).toHaveBeenCalledTimes(0)
    expect(removed).toHaveBeenCalledTimes(0)

    // an edit drops the paragraph's finding and redraws that text's marks once, no more than it has
    side.commands.insertContentAt(side.state.doc.content.size - 1, '!')
    expect(created).toHaveBeenCalledTimes(39)
    expect(removed).toHaveBeenCalledTimes(40)
    expect(marks()).toHaveLength(39)

    // an editor without findings does nothing at all
    created.mockClear()
    const plain = body('Nothing wrong here.')
    for (let i = 0; i < 20; i++) plain.commands.insertContentAt(1, 'x')
    expect(created).toHaveBeenCalledTimes(0)
    expect(marks()).toHaveLength(39)
  })
})

describe('Spelling and Grammar with Check grammar on', () => {
  it('goes from the body to a closed header and a text box, and changes each where it is', async () => {
    Element.prototype.scrollIntoView = () => {}
    ;(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true
    Object.assign(window, {
      desktop: {
        onLanguageChanged: () => () => undefined,
        spellIsMisspelled: () => false,
        spellSuggestions: () => [],
        getAiSettings: async () => ({}),
        aiChat: ({ system, user }: { system: string; user: string }) => chat(system, user),
      },
    })
    localStorage.setItem(CHECK_GRAMMAR_KEY, '1')
    const main = body('They is here.')
    const side = box('So It are.')
    let value = header('Report: They is late.')
    let open: HfEditorHandle | null = null
    const log: string[] = []
    const live = () => (open && !open.editor.isDestroyed ? open.editor : null)
    const stories: ProofStory[] = [
      {
        doc: () => live()?.state.doc ?? hfStoryDoc(value),
        editor: live,
        open: async () => {
          log.push('open header')
          open = mount(value, 'h1', (next) => (value = next))
          return open.editor
        },
        leave: () => {
          log.push('close header')
          open?.exit()
        },
        dismissed: () => false,
        grammar: () =>
          live()
            ? grammarState(live()!.state)!.findings
            : keptStoryGrammar('h1', hfStoryDoc(value)),
        setGrammar: (found) => setKeptStoryGrammar('h1', found),
        grammarIgnored: () => keptGrammarIgnored('h1'),
      },
      {
        doc: () => side.state.doc,
        editor: () => side,
        open: async () => {
          log.push('enter box')
          side.setEditable(true, false)
          return side
        },
        leave: () => {
          log.push('leave box')
          side.setEditable(false, false)
        },
        dismissed: () => false,
        grammar: () => grammarState(side.state)!.findings,
        setGrammar: (found) => setGrammarFindings(side, found),
        grammarIgnored: () => grammarState(side.state)!.ignored,
      },
    ]
    const container = document.createElement('div')
    document.body.append(container)
    const root = createRoot(container)
    const onClose = vi.fn()
    await act(async () =>
      root.render(
        createElement(LocaleProvider, {
          initial: 'en',
          children: createElement(SpellingDialog, {
            editor: main,
            stories: () => stories,
            onClose,
          }),
        }),
      ),
    )
    const shown = () => container.querySelector('.spelling-context b')?.textContent ?? null
    const press = async (label: string) => {
      const button = [...container.querySelectorAll('button')].find((b) => b.textContent === label)!
      await act(async () => button.click())
    }
    await vi.waitFor(() => expect(shown()).toBe('They is'))
    expect(marks()).toEqual(['They is'])
    await press('Change')
    expect(main.getText()).toBe('They are here.')

    await vi.waitFor(() => expect(shown()).toBe('They is'))
    expect(log).toEqual(['open header'])
    expect(marks()).toEqual(['They is'])
    expect(container.querySelector('.spelling-problem')?.textContent).toBe('agreement')
    await press('Change')

    await vi.waitFor(() => expect(shown()).toBe('It are'))
    expect(log).toEqual(['open header', 'close header', 'enter box'])
    expect(value.paras?.[0].runs.map((r) => r.text).join('')).toBe('Report: They are late.')
    expect(marks()).toEqual(['It are'])
    await press('Ignore Once')
    expect(side.getText()).toBe('So It are.')
    expect([...grammarState(side.state)!.ignored]).toHaveLength(1)

    await vi.waitFor(() => expect(container.querySelector('.spelling-done')).not.toBeNull())
    expect(log).toEqual(['open header', 'close header', 'enter box', 'leave box'])
    expect(marks()).toEqual([])
    act(() => root.unmount())
  })
})
