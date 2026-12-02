/** Red lines on the page strips of headers and footers that are not open, and in text boxes: what they sit on, and the work a pass costs. */
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { Editor } from '@tiptap/core'
import {
  getActiveSubEditor,
  setActiveSubEditor,
  textModeBoxAt,
  trackTextboxEditor,
} from '../src/renderer/editor/active-editor'
import type { HeaderFooter } from '@genoffice/docx-engine'
import {
  closedStorySpelling,
  type ClosedStoryCopy,
} from '../src/renderer/editor/closed-story-spelling'
import { textboxEditorExtensions } from '../src/renderer/editor/extensions'
import { makeGapHfEl } from '../src/renderer/editor/hf-dom'
import { hfStoryDoc, mountHfEditor } from '../src/renderer/editor/hf-editor'
import {
  SPELL_HIGHLIGHT,
  refreshSpellMarks,
  setBoxSpellMarks,
} from '../src/renderer/editor/spell-marks'
import {
  forgetIgnoredWords,
  forgetKeptIgnoredOnce,
  ignoreSpellingOnce,
  setWordAside,
} from '../src/renderer/editor/spell-menu'
import { spellWords } from '../src/renderer/editor/spell-walk'
import {
  copyTargets,
  storyCopiesRebuilt,
  storyCopyPainter,
} from '../src/renderer/editor/story-copy-marks'

type Globals = { CSS?: unknown; Highlight?: unknown; desktop?: unknown }
const globals = globalThis as Globals
const before = { CSS: globals.CSS, Highlight: globals.Highlight }
const WRONG = new Set(['hedder', 'plmokn', 'teh', 'fotter'])
const PAGE = 1000

const header: HeaderFooter = {
  text: '',
  paras: [
    {
      runs: [
        { text: 'A hedder with ' },
        { text: 'plm', bold: true },
        { text: 'okn in it, page \uE001 of \uE000' },
      ],
    },
    {
      runs: [{ text: 'teh first, ' }, { text: 'teh', noProof: true }, { text: ' kept, teh last' }],
    },
  ],
}
const clean: HeaderFooter = { text: '', paras: [{ runs: [{ text: 'A clean line' }] }] }

describe('lines on the copies of a closed header or footer', () => {
  let lookups: ReturnType<typeof vi.fn>
  let created: ReturnType<typeof vi.spyOn>
  let highlight: Set<Range>
  let marks: ReturnType<typeof closedStorySpelling>
  let strips: { el: HTMLElement; value: HeaderFooter; key: string }[]
  let scrollTop = 0
  let edgeReads = 0

  const strip = (value: HeaderFooter, page: number, key = 'part') => {
    const el = makeGapHfEl({ kind: 'header', value, pageNo: page + 1, pageTotal: 300 })
    el.dataset.page = String(page)
    document.body.append(el)
    return { el, value, key }
  }
  const copies = (): ClosedStoryCopy[] =>
    strips.map(({ el, value, key }) => ({ el, doc: hfStoryDoc(value), key }))
  const edges = (el: HTMLElement) => {
    edgeReads++
    const top = Number(el.dataset.page) * PAGE - scrollTop
    return { top, bottom: top + 40 }
  }
  /** the underlined texts of one strip, in page order */
  const linesOn = (el: HTMLElement) =>
    [...highlight]
      .filter((range) => el.contains(range.startContainer))
      .sort((a, b) => a.compareBoundaryPoints(Range.START_TO_START, b))
      .map((range) => range.toString())
  const reset = () => {
    lookups.mockClear()
    created.mockClear()
    edgeReads = 0
    marks.work.checks = 0
    marks.work.passes = 0
  }

  beforeEach(() => {
    globals.CSS = { highlights: new Map<string, Set<Range>>() }
    globals.Highlight = class extends Set<Range> {}
    lookups = vi.fn((word: string) => WRONG.has(word))
    ;(window as unknown as Globals).desktop = { spellIsMisspelled: lookups }
    refreshSpellMarks()
    strips = []
    scrollTop = 0
    marks = closedStorySpelling({ copies, edges })
    marks.setActive(true)
    marks.flush()
    highlight = (globals.CSS as { highlights: Map<string, Set<Range>> }).highlights.get(
      SPELL_HIGHLIGHT,
    )!
    created = vi.spyOn(document, 'createRange')
    reset()
  })
  afterEach(() => {
    marks.destroy()
    vi.restoreAllMocks()
    forgetIgnoredWords()
    forgetKeptIgnoredOnce()
    document.body.replaceChildren()
    globals.CSS = before.CSS
    globals.Highlight = before.Highlight
    delete (window as unknown as Globals).desktop
  })

  it('underlines the misspelled words of every strip, across runs and past the no-proofing one', () => {
    strips = [strip(header, 0), strip(header, 1)]
    marks.flush()
    for (const { el } of strips) expect(linesOn(el)).toEqual(['hedder', 'plmokn', 'teh', 'teh'])
    const hosts = [...highlight]
      .filter((range) => strips[0].el.contains(range.startContainer) && range.toString() === 'teh')
      .map((range) => range.startContainer.textContent)
    expect(hosts.sort()).toEqual([' kept, teh last', 'teh first, '])
    // nothing was put into the strip
    expect(strips[0].el.innerHTML).toBe(
      makeGapHfEl({ kind: 'header', value: header, pageNo: 1, pageTotal: 300 }).innerHTML,
    )
  })

  it('checks a part once however many pages show it, and gives lines only to the strips near the window', () => {
    strips = Array.from({ length: 300 }, (_, page) => strip(header, page))
    marks.flush()
    expect(marks.work.checks).toBe(1)
    // one question a different word of the part, not one per page
    const words = new Set(spellWords(hfStoryDoc(header)!).map((w) => w.word))
    expect(lookups.mock.calls.length).toBe(words.size)
    const lit = strips.filter(({ el }) => linesOn(el).length > 0)
    expect(lit.map(({ el }) => el.dataset.page)).toEqual(['0', '1'])
    expect(created.mock.calls.length).toBe(2 * 4)
    // halving finds the window, then its strips and the first one past them
    expect(edgeReads).toBeLessThanOrEqual(Math.ceil(Math.log2(300)) + 4)
  })

  it('a pass that finds the same strips changes nothing', () => {
    strips = Array.from({ length: 300 }, (_, page) => strip(header, page))
    marks.flush()
    const ranges = [...highlight]
    reset()
    for (let i = 0; i < 5; i++) {
      storyCopiesRebuilt()
      marks.flush()
    }
    expect(marks.work.passes).toBe(5)
    expect(marks.work.checks).toBe(0)
    expect(lookups).not.toHaveBeenCalled()
    expect(created).not.toHaveBeenCalled()
    expect([...highlight]).toEqual(ranges)
  })

  it('a pass that rebuilt the strips reads only the ones near the window again, without a new check', () => {
    strips = Array.from({ length: 300 }, (_, page) => strip(header, page))
    marks.flush()
    reset()
    for (const { el } of strips) el.remove()
    strips = Array.from({ length: 300 }, (_, page) => strip(header, page))
    storyCopiesRebuilt()
    marks.flush()
    expect(marks.work.checks).toBe(0)
    expect(lookups).not.toHaveBeenCalled()
    expect(created.mock.calls.length).toBe(2 * 4)
    expect(highlight.size).toBe(2 * 4)
    expect(linesOn(strips[1].el)).toEqual(['hedder', 'plmokn', 'teh', 'teh'])
  })

  it('scrolling moves the lines to the strips that came near, and drops the ones left behind', () => {
    strips = Array.from({ length: 300 }, (_, page) => strip(header, page))
    marks.flush()
    reset()
    scrollTop = 150 * PAGE
    document.dispatchEvent(new Event('scroll'))
    marks.flush()
    expect(marks.work.checks).toBe(0)
    const lit = strips.filter(({ el }) => linesOn(el).length > 0)
    expect(lit.map(({ el }) => el.dataset.page)).toEqual(['149', '150', '151'])
    expect(highlight.size).toBe(3 * 4)
  })

  it('does no work on the strips of a document whose parts have no misspelled word', () => {
    strips = Array.from({ length: 300 }, (_, page) => strip(clean, page))
    marks.flush()
    expect(marks.work.checks).toBe(1)
    reset()
    storyCopiesRebuilt()
    marks.flush()
    expect(marks.work.checks).toBe(0)
    expect(lookups).not.toHaveBeenCalled()
    expect(edgeReads).toBe(0)
    expect(created).not.toHaveBeenCalled()
    expect(highlight.size).toBe(0)
    // and scrolling does not even start a pass
    reset()
    const frames = vi.spyOn(window, 'requestAnimationFrame')
    document.dispatchEvent(new Event('scroll'))
    expect(frames).not.toHaveBeenCalled()
  })

  it('follows Ignore All, Ignore Once kept for the part, and the Spelling switch', () => {
    strips = [strip(header, 0), strip(header, 1)]
    marks.flush()
    setWordAside('hedder', 'ignored')
    marks.refresh()
    marks.flush()
    expect(linesOn(strips[1].el)).toEqual(['plmokn', 'teh', 'teh'])

    // Ignore Once said in the open header holds for the part once it closes
    const host = document.createElement('div')
    document.body.append(host)
    const handle = mountHfEditor(host, {
      value: header,
      pageNo: '1',
      pageTotal: '1',
      spellcheck: false,
      storyKey: 'part',
      onCommit: () => {},
      onExit: () => host.remove(),
    })
    const last = spellWords(handle.editor.state.doc)
      .filter((w) => w.word === 'teh')
      .pop()!
    ignoreSpellingOnce(handle.editor, last)
    handle.exit()
    marks.refresh()
    marks.flush()
    for (const { el } of strips) expect(linesOn(el)).toEqual(['plmokn', 'teh'])
    expect(
      [...highlight].some((range) => range.startContainer.textContent === ' kept, teh last'),
    ).toBe(false)

    marks.setActive(false)
    expect(highlight.size).toBe(0)
    marks.setActive(true)
    marks.flush()
    expect(linesOn(strips[0].el)).toEqual(['plmokn', 'teh'])
  })

  it('draws a strip again when its text was put back, as closing its editor does', () => {
    strips = [strip(header, 0)]
    marks.flush()
    const { el } = strips[0]
    const saved = [...el.childNodes]
    el.replaceChildren(document.createElement('div'))
    el.replaceChildren(...saved)
    expect(linesOn(el).filter(Boolean)).toEqual([])
    reset()
    marks.later()
    marks.flush()
    expect(marks.work.checks).toBe(0)
    expect(linesOn(el)).toEqual(['hedder', 'plmokn', 'teh', 'teh'])
    expect(highlight.size).toBe(4)
  })

  it('reads a part wrapped anew over the same paragraphs as the same text', () => {
    expect(hfStoryDoc({ text: '', paras: header.paras })).toBe(hfStoryDoc(header))
  })

  it('a strip that showed none of the words is read again once its text changes', () => {
    strips = [strip(header, 0)]
    const { el } = strips[0]
    const texts = [...el.querySelectorAll('span')].map((span) => span.firstChild as Text)
    const shown = texts.map((text) => text.data)
    for (const text of texts) text.data = ''
    marks.flush()
    expect(highlight.size).toBe(0)
    texts.forEach((text, i) => (text.data = shown[i]))
    marks.later()
    marks.flush()
    expect(linesOn(el)).toEqual(['hedder', 'plmokn', 'teh', 'teh'])
    // and is left alone again while it reads the same
    reset()
    marks.later()
    marks.flush()
    expect(created).not.toHaveBeenCalled()
  })

  it('paints another highlight from another list of ranges on the same strips', () => {
    const { el } = strip(header, 0)
    const doc = hfStoryDoc(header)!
    const from = spellWords(doc).find((w) => w.word === 'with')!.from
    const painter = storyCopyPainter('docs-other')
    painter.paint([
      { el, targets: copyTargets(doc, [{ from, to: from + 'with plmokn in'.length }]) },
    ])
    const other = (globals.CSS as { highlights: Map<string, Set<Range>> }).highlights.get(
      'docs-other',
    )!
    expect([...other].map((range) => range.toString())).toEqual(['with plmokn in'])
    expect(highlight.size).toBe(0)
    painter.clear()
    expect(other.size).toBe(0)
  })
})

describe('lines in a text box', () => {
  let highlight: Set<Range>
  const editors: Editor[] = []
  const frame = () => new Promise((done) => requestAnimationFrame(done))
  const box = (text: string) => {
    const element = document.createElement('div')
    document.body.append(element)
    const editor = new Editor({
      element,
      extensions: textboxEditorExtensions,
      editable: false,
      content: {
        type: 'doc',
        content: [{ type: 'docParagraph', content: [{ type: 'text', text }] }],
      },
    })
    editors.push(editor)
    return editor
  }
  const lines = () => [...highlight].map((range) => range.toString())

  beforeEach(() => {
    globals.CSS = { highlights: new Map<string, Set<Range>>() }
    globals.Highlight = class extends Set<Range> {}
    ;(window as unknown as Globals).desktop = {
      spellIsMisspelled: (word: string) => WRONG.has(word),
    }
    refreshSpellMarks()
    setBoxSpellMarks([], true)
    highlight = new (globals.Highlight as new () => Set<Range>)()
    ;(globals.CSS as { highlights: Map<string, Set<Range>> }).highlights.set(
      SPELL_HIGHLIGHT,
      highlight,
    )
  })
  afterEach(() => {
    for (const editor of editors.splice(0)) editor.destroy()
    setBoxSpellMarks([], false)
    vi.restoreAllMocks()
    document.body.replaceChildren()
    globals.CSS = before.CSS
    globals.Highlight = before.Highlight
    delete (window as unknown as Globals).desktop
  })

  it('a box that is not in text mode shows its misspelled word, and follows the switch and an edit', async () => {
    const editor = box('Box teh text')
    expect(editor.isEditable).toBe(false)
    await frame()
    expect(lines()).toEqual(['teh'])
    setBoxSpellMarks(editors, false)
    expect(lines()).toEqual([])
    setBoxSpellMarks(editors, true)
    await frame()
    expect(lines()).toEqual(['teh'])
    editor.commands.insertContentAt({ from: 5, to: 8 }, 'the')
    expect(lines()).toEqual([])
    expect(editor.getText()).toBe('Box the text')
  })

  it('a right-click in a box in text mode makes it the box the spelling commands act on', () => {
    const first = box('Box teh text')
    const second = box('Other teh text')
    const drops = [first, second].map((editor) =>
      trackTextboxEditor({ editor, commit: () => {}, setEditing: () => {} }),
    )
    first.setEditable(true, false)
    setActiveSubEditor(first)
    // not in text mode: the press is not the box's
    expect(textModeBoxAt(document.body, second.view.dom.firstChild!)).toBeNull()
    expect(getActiveSubEditor()).toBe(first)
    second.setEditable(true, false)
    expect(textModeBoxAt(document.body, second.view.dom.firstChild!)).toBe(second)
    expect(getActiveSubEditor()).toBe(second)
    setActiveSubEditor(null)
    for (const drop of drops) drop()
  })

  it('a box away from the window is not read until it comes near', async () => {
    const rect = vi.spyOn(Element.prototype, 'getBoundingClientRect')
    rect.mockReturnValue({ top: 9000, bottom: 9060 } as DOMRect)
    box('Box teh text')
    await frame()
    expect(lines()).toEqual([])
    rect.mockReturnValue({ top: 300, bottom: 360 } as DOMRect)
    document.dispatchEvent(new Event('scroll'))
    await frame()
    expect(lines()).toEqual(['teh'])
    rect.mockReturnValue({ top: -9000, bottom: -8940 } as DOMRect)
    document.dispatchEvent(new Event('scroll'))
    await frame()
    expect(lines()).toEqual([])
  })

  it('a box that left the window while Spelling was hidden is not read when it is shown again', async () => {
    const rect = vi.spyOn(Element.prototype, 'getBoundingClientRect')
    rect.mockReturnValue({ top: 300, bottom: 360 } as DOMRect)
    box('Box teh text')
    await frame()
    expect(lines()).toEqual(['teh'])
    setBoxSpellMarks(editors, false)
    rect.mockReturnValue({ top: 9000, bottom: 9060 } as DOMRect)
    setBoxSpellMarks(editors, true)
    expect(lines()).toEqual([])
    await frame()
    expect(lines()).toEqual([])
    rect.mockReturnValue({ top: 300, bottom: 360 } as DOMRect)
    document.dispatchEvent(new Event('scroll'))
    await frame()
    expect(lines()).toEqual(['teh'])
  })

  it('a box without a misspelled word reads no layout when the page scrolls', async () => {
    box('Box clean text')
    await frame()
    const rect = vi.spyOn(Element.prototype, 'getBoundingClientRect')
    for (let i = 0; i < 20; i++) document.dispatchEvent(new Event('scroll'))
    await frame()
    expect(rect).not.toHaveBeenCalled()
    expect(lines()).toEqual([])
  })
})
