import { describe, expect, it, vi } from 'vitest'
import {
  breakOpportunity,
  decideLineShrinks,
  isShrinkCandidate,
  sameLine,
  type ShrinkGap,
  type ShrinkLine,
} from '../src/renderer/editor/justify-shrink'

/**
 * Fixtures mirror the Word for Mac probe matrix (2026-08-27): TNR 14pt,
 * column 468pt, uniform 3.5pt spaces. A line of n words with the candidate
 * word overflowing the column by delta.
 */

const SP = 3.5
const COL = 468

function gap(width = SP, chars = 1, from = 0, to = 1): ShrinkGap {
  return { width, chars, from, to }
}

/** a justified line of `words` words whose pull candidate overflows by delta */
function line(words: number, delta: number, nextWordWidth: number, spaceW = SP): ShrinkLine {
  const gaps = Array.from({ length: words - 1 }, (_, i) => gap(spaceW, 1, i * 2, i * 2 + 1))
  const boundary = gap(spaceW, 1, 100, 101)
  // words sum so that: sum + interior + boundary + nextWord = COL + delta
  const sum = COL + delta - spaceW * words - nextWordWidth
  return {
    wordWidths: Array.from({ length: words }, () => sum / words),
    gaps,
    boundary,
    avail: COL,
    nextWordWidth,
  }
}

describe('decideLineShrinks — Word compat15 pull rule', () => {
  it('pulls within the tradeoff threshold (S=10, short word "de")', () => {
    // probe: w=13.21 pulls at delta=5.89, refuses at 6.27
    const [pull] = decideLineShrinks([line(10, 5.89, 13.21)])
    expect(pull).not.toBeNull()
    expect(pull!.gaps).toHaveLength(10)
    expect(pull!.perChar).toBeCloseTo((5.89 + 0.5) / 10, 5)
    const [no] = decideLineShrinks([line(10, 6.27, 13.21)])
    expect(no).toBeNull()
  })

  it('caps total shrink at 25% of the space width (S=10, "pour")', () => {
    // probe: w=25.66 pulls at 8.62 (cap 8.75), refuses at 9.00
    expect(decideLineShrinks([line(10, 8.62, 25.66)])[0]).not.toBeNull()
    expect(decideLineShrinks([line(10, 9.0, 25.66)])[0]).toBeNull()
  })

  it('cap scales with the space count (S=5 / S=15)', () => {
    // probe: S=5 pulls at 4.11 (cap 4.375), refuses at 4.44
    expect(decideLineShrinks([line(5, 4.11, 35)])[0]).not.toBeNull()
    expect(decideLineShrinks([line(5, 4.44, 35)])[0]).toBeNull()
    // probe: S=15 pulls at 12.89 (cap 13.125), refuses at 13.27
    expect(decideLineShrinks([line(15, 12.89, 35)])[0]).not.toBeNull()
    expect(decideLineShrinks([line(15, 13.27, 35)])[0]).toBeNull()
  })

  it('thresholds scale with the font size (28pt: space 7pt)', () => {
    // probe: 28pt "de" (26.43pt) pulls at 11.83, refuses at 12.59
    expect(decideLineShrinks([line(10, 11.83, 26.43, 7)])[0]).not.toBeNull()
    expect(decideLineShrinks([line(10, 12.59, 26.43, 7)])[0]).toBeNull()
  })

  it('keeps the compression of an already-pulled line', () => {
    const l = line(10, 5, 13.21)
    // simulate the pulled state: the word joined the line, natural > avail by 5
    l.wordWidths = [...l.wordWidths, 13.21]
    l.gaps = [...l.gaps, l.boundary!]
    l.boundary = null
    l.nextWordWidth = null
    const [keep] = decideLineShrinks([l])
    expect(keep).not.toBeNull()
    expect(keep!.perChar).toBeCloseTo((5 + 0.5) / 10, 3)
  })

  it('never pulls across a hard break or without a boundary space', () => {
    const l = line(10, 3, 13.21)
    l.boundary = null
    expect(decideLineShrinks([l])[0]).toBeNull()
  })

  it('stretches a break-ended line to the column when expandBreaks is on', () => {
    // 10 words, natural width 300 of a 468 column: 168 of slack over 9 spaces
    const l = line(10, 0, 0)
    l.boundary = null
    l.hardBreak = true
    l.wordWidths = Array.from({ length: 10 }, () => (300 - 9 * SP) / 10)
    expect(decideLineShrinks([l])[0]).toBeNull()
    const d = decideLineShrinks([l], { expandBreaks: true })[0]
    expect(d).not.toBeNull()
    expect(d!.gaps).toHaveLength(9)
    expect(d!.perChar).toBeLessThan(0)
    expect(-d!.perChar * 9).toBeCloseTo(167.75, 3)
  })

  it('leaves a break-ended line alone when it has no spaces or already fills the column', () => {
    const full = line(10, 0, 0)
    full.boundary = null
    full.hardBreak = true
    full.wordWidths = Array.from({ length: 10 }, () => (COL - 9 * SP) / 10)
    expect(decideLineShrinks([full], { expandBreaks: true })[0]).toBeNull()
    const single: ShrinkLine = {
      wordWidths: [100],
      gaps: [],
      boundary: null,
      avail: COL,
      nextWordWidth: null,
      hardBreak: true,
    }
    expect(decideLineShrinks([single], { expandBreaks: true })[0]).toBeNull()
  })

  it('expandBreaks without the compat15 rule never shrinks', () => {
    expect(
      decideLineShrinks([line(10, 3, 13.21)], { shrink: false, expandBreaks: true })[0],
    ).toBeNull()
  })

  it('pulls a word that overflows by a single LayoutUnit (Word fits it by twip rounding)', () => {
    // Cyrillic Times 14pt line whose natural width equals the column to the twip:
    // Chromium wraps the last word by ~1/64px, Word keeps it
    const [pull] = decideLineShrinks([line(10, 1 / 64, 40)])
    expect(pull).not.toBeNull()
    expect(pull!.perChar).toBeCloseTo((1 / 64 + 0.5) / 10, 4)
  })

  it('keeps the pull when the joined line overflows by a single LayoutUnit', () => {
    const l = line(10, 1 / 64, 40)
    l.wordWidths = [...l.wordWidths, 40]
    l.gaps = [...l.gaps, l.boundary!]
    l.boundary = null
    l.nextWordWidth = null
    const [keep] = decideLineShrinks([l])
    expect(keep).not.toBeNull()
  })

  it('leaves naturally fitting lines alone', () => {
    const l = line(10, -2, 13.21)
    expect(decideLineShrinks([l])[0]).toBeNull()
  })

  it('falls back to the hyphen fragment when the whole word overshoots the cap', () => {
    // whole word: delta 12 > cap 8.75; fragment (5pt shorter than the word by
    // 5): delta 7 passes both rules and sizes the compression
    const l = line(10, 12, 60)
    l.nextFragmentWidth = 55
    const [pull] = decideLineShrinks([l])
    expect(pull).not.toBeNull()
    expect(pull!.perChar).toBeCloseTo((7 + 0.5) / 10, 5)
  })

  it('prefers the whole word when both candidates pass', () => {
    const l = line(10, 5, 13.21)
    l.nextFragmentWidth = 10
    const [pull] = decideLineShrinks([l])
    expect(pull!.perChar).toBeCloseTo((5 + 0.5) / 10, 5)
  })

  it("pulls across a hyphen break with the line's own spaces (zero-char boundary)", () => {
    const l = line(10, 5, 30)
    l.boundary = { width: 0, chars: 0, from: 0, to: 0 }
    // re-balance: the helper priced a 3.5pt boundary space into the words
    l.wordWidths[0] += SP
    const [pull] = decideLineShrinks([l])
    expect(pull).not.toBeNull()
    expect(pull!.gaps).toHaveLength(10)
    expect(pull!.perChar).toBeCloseTo((5 + 0.5) / 9, 5)
  })

  it('tolerates a cap overshoot below one LayoutUnit', () => {
    expect(decideLineShrinks([line(10, 8.75 + 1 / 100, 25.66)])[0]).not.toBeNull()
    expect(decideLineShrinks([line(10, 8.75 + 1 / 32, 25.66)])[0]).toBeNull()
  })

  it('never divides by zero on a single-gap line', () => {
    const l: ShrinkLine = {
      wordWidths: [400],
      gaps: [],
      boundary: gap(),
      avail: COL,
      nextWordWidth: 60,
    }
    expect(decideLineShrinks([l])[0]).toBeNull()
  })

  it('skips lines with a mid-line tab while still shrinking tab-free lines in the same paragraph', () => {
    const tabFree = line(10, 5.89, 13.21)
    const tabbed: ShrinkLine = { ...line(10, 5.89, 13.21), hasMidTab: true }
    const [d1, d2] = decideLineShrinks([tabFree, tabbed])
    expect(d1).not.toBeNull()
    expect(d2).toBeNull()
  })
})

describe('sameLine — rendered-line grouping of word boxes', () => {
  // glyph boxes are ascent+descent tall regardless of line-height, so under
  // tight leading consecutive lines overlap by a few px; chaining them into one
  // "line" makes decideLineShrinks compress the whole paragraph (word-spacing
  // of minus hundreds of px, words overprinting in a narrow column)
  const box = (top: number, height: number) => ({ top, bottom: top + height, left: 0, right: 10 })

  it('keeps consecutive lines apart under w:line=204 auto (Arial 9pt: 14px box, 11.7px pitch)', () => {
    const l1 = box(100, 14)
    const l2 = box(100 + 11.73, 14)
    expect(sameLine(l1, l2)).toBe(false)
  })

  it('keeps consecutive lines apart at a 1.0 face factor (Helvetica 11pt: 16px box, 14.67px pitch)', () => {
    expect(sameLine(box(50, 16), box(50 + 14.67, 16))).toBe(false)
  })

  it('joins words on one baseline with different font sizes and a superscript', () => {
    const big = { top: 100, bottom: 100 + 29, left: 0, right: 10 } // 22pt
    const small = { top: 100 + 29 - 4 - 13, bottom: 100 + 29 - 4, left: 0, right: 10 } // 9pt, shared baseline
    const sup = { top: 100 + 29 - 4 - 13 - 5, bottom: 100 + 29 - 4 - 5, left: 0, right: 10 } // raised 5px
    expect(sameLine(big, small)).toBe(true)
    expect(sameLine(small, big)).toBe(true)
    expect(sameLine(small, sup)).toBe(true)
  })

  it('still separates lines that merely touch', () => {
    expect(sameLine(box(0, 14), box(14, 14))).toBe(false)
    expect(sameLine(box(0, 14), box(13.5, 14))).toBe(false)
  })
})

describe('shrink meta survives plugin state application', () => {
  it("keeps the meta array intact for 'transaction' listeners", async () => {
    const { Editor } = await import('@tiptap/core')
    const { Decoration } = await import('@tiptap/pm/view')
    const { editorExtensions } = await import('../src/renderer/editor/extensions')
    const { justifyShrinkPluginKey } = await import('../src/renderer/editor/justify-shrink')
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: {
        type: 'doc',
        content: [
          {
            type: 'docParagraph',
            attrs: { align: 'justify' },
            content: [{ type: 'text', text: 'un paragraphe justifié avec des espaces' }],
          },
        ],
      },
    })
    try {
      const decos = [
        Decoration.inline(1, 3, { class: 'doc-jshrink', style: 'word-spacing:-0.1px' }),
        Decoration.inline(4, 8, { class: 'doc-jshrink', style: 'word-spacing:-0.2px' }),
      ]
      // DecorationSet.create (run by the plugin's apply) nulls out consumed
      // entries of the array it is handed; the App-level listener then read
      // null.from and broke Enter, paste and save on shrink-active documents.
      const seen: Array<unknown | null> = []
      editor.on('transaction', ({ transaction }) => {
        const meta = transaction.getMeta(justifyShrinkPluginKey) as Array<{ from: number } | null>
        if (meta) seen.push(...meta)
      })
      editor.view.dispatch(
        editor.state.tr.setMeta(justifyShrinkPluginKey, decos).setMeta('addToHistory', false),
      )
      expect(seen).toHaveLength(2)
      expect(seen.every((d) => d !== null)).toBe(true)
      expect(seen.map((d) => (d as { from: number }).from)).toEqual([1, 4])
      // the original array must not have been consumed either
      expect(decos.every((d) => d !== null)).toBe(true)
    } finally {
      editor.destroy()
    }
  })
})

describe('measuring a long document', () => {
  it('finds each word in its own paragraph, not from the document start', async () => {
    const { Editor } = await import('@tiptap/core')
    const { editorExtensions } = await import('../src/renderer/editor/extensions')
    const { PHASED_CONTENT_SETTLED_EVENT } = await import('../src/renderer/phased-content')
    const editor = new Editor({
      element: document.body.appendChild(document.createElement('div')),
      extensions: editorExtensions,
      content: {
        type: 'doc',
        content: ['one two three', 'four five six'].map((text) => ({
          type: 'docParagraph',
          attrs: { align: 'justify' },
          content: [{ type: 'text', text }],
        })),
      },
    })
    // jsdom lays nothing out: give every box a size and every word no rects
    const box = { width: 400, height: 20, top: 0, bottom: 20, left: 0, right: 400 }
    const stubs = [
      vi.spyOn(HTMLElement.prototype, 'offsetWidth', 'get').mockReturnValue(400),
      vi.spyOn(HTMLElement.prototype, 'offsetHeight', 'get').mockReturnValue(20),
      vi.spyOn(Element.prototype, 'getBoundingClientRect').mockReturnValue(box as DOMRect),
    ]
    const realRects = Range.prototype.getClientRects
    Range.prototype.getClientRects = () => [] as unknown as DOMRectList
    const starts = vi.spyOn(Range.prototype, 'setStart')
    const fromRoot = vi.spyOn(editor.view, 'domAtPos')
    try {
      ;(editor.storage as { justifyShrink: { enabled: boolean } }).justifyShrink.enabled = true
      document.dispatchEvent(new Event(PHASED_CONTENT_SETTLED_EVENT))
      // the settled measure is deferred out of the synchronous dispatch: it
      // lands on its timer (a pass would flush it before slicing)
      await new Promise((resolve) => setTimeout(resolve, 80))
      expect(starts.mock.calls.length).toBeGreaterThanOrEqual(6)
      expect(fromRoot).not.toHaveBeenCalled()
    } finally {
      Range.prototype.getClientRects = realRects
      for (const stub of [...stubs, starts, fromRoot]) stub.mockRestore()
      editor.view.dom.parentElement?.remove()
      editor.destroy()
    }
  })
})

describe('measuring while a long document streams in', () => {
  /** a justified paragraph in the editor, and a tail of `chunks` chunks that each land one more */
  async function stream(chunks: number) {
    const { Editor } = await import('@tiptap/core')
    const { Plugin } = await import('@tiptap/pm/state')
    const { editorExtensions } = await import('../src/renderer/editor/extensions')
    const { PHASE1_BLOCKS, PHASE_CHUNK_BLOCKS, setContentPhased } =
      await import('../src/renderer/phased-content')
    const { PHASED_APPEND } = await import('../src/renderer/editor/streaming-tail-guard')
    const para = (text: string) => ({
      type: 'docParagraph',
      attrs: { align: 'justify' },
      content: [{ type: 'text', text }],
    })
    const editor = new Editor({
      element: document.body.appendChild(document.createElement('div')),
      extensions: editorExtensions,
      content: { type: 'doc', content: [para('one two three')] },
    })
    const box = { width: 400, height: 20, top: 0, bottom: 20, left: 0, right: 400 }
    const stubs = [
      vi.spyOn(HTMLElement.prototype, 'offsetWidth', 'get').mockReturnValue(400),
      vi.spyOn(HTMLElement.prototype, 'offsetHeight', 'get').mockReturnValue(20),
      vi.spyOn(Element.prototype, 'getBoundingClientRect').mockReturnValue(box as DOMRect),
    ]
    const realRects = Range.prototype.getClientRects
    Range.prototype.getClientRects = () => [] as unknown as DOMRectList
    const starts = vi.spyOn(Range.prototype, 'setStart')
    const queue: Array<() => void> = []
    let clock = 0
    ;(editor.storage as { justifyShrink: { enabled: boolean } }).justifyShrink.enabled = true
    setContentPhased(
      {
        setContent: () => {},
        appendNodes: () => {
          const { state, view } = editor
          const node = state.schema.nodeFromJSON(para('four five six'))
          view.dispatch(state.tr.insert(state.doc.content.size, node).setMeta(PHASED_APPEND, true))
        },
        isDestroyed: () => false,
        resetHistory: () => editor.registerPlugin(new Plugin({})),
        setLoading: () => {},
        getDirty: () => false,
        setDirty: () => {},
      },
      { type: 'doc', content: Array(PHASE1_BLOCKS + PHASE_CHUNK_BLOCKS * chunks).fill(para('x')) },
      (cb) => queue.push(cb),
      () => clock,
    )
    return {
      /** range starts so far: three for each paragraph measured */
      measured: () => starts.mock.calls.length,
      /** the next chunk lands, `ms` after the one before */
      land: (ms: number) => {
        clock += ms
        queue.shift()!()
      },
      pending: () => queue.length,
      cleanup: () => {
        Range.prototype.getClientRects = realRects
        for (const stub of [...stubs, starts]) stub.mockRestore()
        editor.view.dom.parentElement?.remove()
        editor.destroy()
      },
    }
  }

  it('measures what has landed when asked, and each paragraph once', async () => {
    const { DOC_CSS_COMMITTED_EVENT } = await import('../src/renderer/editor/cjk-punct-shrink')
    const tail = await stream(3)
    try {
      // a layout input while the tail streams waits for the next pass
      document.dispatchEvent(new Event(DOC_CSS_COMMITTED_EVENT))
      expect(tail.measured()).toBe(0)
      tail.land(1000)
      expect(tail.measured()).toBe(6)
      tail.land(1)
      expect(tail.measured()).toBe(6)
      // the last chunk settles the tail: the two paragraphs landed since are
      // measured, the first two are not measured again, nor after the plugin
      // views were re-created
      tail.land(1)
      expect(tail.pending()).toBe(0)
      // the settled measure is deferred out of the synchronous dispatch: it
      // lands on its timer (a pass would flush it before slicing)
      await new Promise((resolve) => setTimeout(resolve, 80))
      expect(tail.measured()).toBe(12)
    } finally {
      tail.cleanup()
    }
  })

  it('leaves the rest to the settled tail once layout inputs keep moving under it', async () => {
    const { DOC_CSS_COMMITTED_EVENT } = await import('../src/renderer/editor/cjk-punct-shrink')
    const tail = await stream(4)
    try {
      tail.land(1000)
      expect(tail.measured()).toBe(6)
      document.dispatchEvent(new Event(DOC_CSS_COMMITTED_EVENT))
      tail.land(1000)
      expect(tail.measured()).toBe(6 + 9)
      document.dispatchEvent(new Event(DOC_CSS_COMMITTED_EVENT))
      tail.land(1000)
      expect(tail.measured()).toBe(6 + 9)
      tail.land(1000)
      expect(tail.pending()).toBe(0)
      // the settled measure is deferred out of the synchronous dispatch: it
      // lands on its timer (a pass would flush it before slicing)
      await new Promise((resolve) => setTimeout(resolve, 80))
      expect(tail.measured()).toBe(6 + 9 + 15)
    } finally {
      tail.cleanup()
    }
  })
})

describe('isShrinkCandidate', () => {
  const para = (textContent: string, align?: string | null) => ({
    attrs: { align: align ?? null },
    textContent,
  })

  it('keeps paragraphs whose justification is inherited from the style (no align attr)', () => {
    expect(isShrinkCandidate(para('two words'))).toBe(true)
    expect(isShrinkCandidate(para('two words', 'justify'))).toBe(true)
  })

  it('drops explicit non-justified alignments', () => {
    expect(isShrinkCandidate(para('two words', 'left'))).toBe(false)
    expect(isShrinkCandidate(para('two words', 'center'))).toBe(false)
  })

  it('drops single-word and CJK paragraphs while keeping tabbed paragraphs for per-line gating', () => {
    expect(isShrinkCandidate(para('word'))).toBe(false)
    expect(isShrinkCandidate(para('a b\tc'))).toBe(true)
    expect(isShrinkCandidate(para('line one words.\t'))).toBe(true)
    expect(isShrinkCandidate(para('\tfirst line indent'))).toBe(true)
    expect(isShrinkCandidate(para('\u4e2d\u6587 text'))).toBe(false)
  })
})

describe('breakOpportunity', () => {
  it('finds the head through the first hyphen Chromium breaks after', () => {
    expect(breakOpportunity('temir(II,III)-oksid,')).toBe(14)
    expect(breakOpportunity("o'z-o'zini")).toBe(4)
    expect(breakOpportunity('x\u2013y')).toBe(2)
  })

  it('breaks after a hyphen between digits like Chromium (a digit-hyphen word wrapped there bailed the whole paragraph)', () => {
    expect(breakOpportunity('53:4-12),')).toBe(5)
    expect(breakOpportunity('2020-2021')).toBe(5)
    expect(breakOpportunity('re-1')).toBe(3)
  })

  it('ignores hyphens at the ends, before another hyphen, and words without one', () => {
    expect(breakOpportunity('-abc')).toBe(0)
    expect(breakOpportunity('a--b')).toBe(3)
    expect(breakOpportunity('abc-')).toBe(0)
    expect(breakOpportunity('plain')).toBe(0)
  })
})
