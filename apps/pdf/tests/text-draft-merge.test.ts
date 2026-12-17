import { beforeAll, describe, expect, it, vi } from 'vitest'
import { encodeStyle } from '../src/renderer/color-runs'
import { mergeTextDraft } from '../src/renderer/text-edit-preview'
import type { LocalTextEdit, TextDraft } from '../src/renderer/text-edit-preview'
import type { TextBlock } from '../src/renderer/text-block'
import {
  blockParagraphGaps,
  blockParagraphs,
  blockText,
  paragraphGapsFromCommit,
  paragraphsFromCommit,
} from '../src/renderer/text-wrap'

const ctx = { pageBlocks: new Map<number, TextBlock[]>(), newId: () => 'd-test' }

const draft = (over: Partial<TextDraft> = {}): TextDraft => ({
  origIdx: 3,
  rect: [10, 20, 200, 40],
  oldText: 'Scanned words',
  fontSize: 12,
  value: 'Scanned words',
  ...over,
})

const edit = (inputOver: Partial<LocalTextEdit['input']> = {}, id = 'e1'): LocalTextEdit => ({
  id,
  input: {
    pageIndex: 3,
    rect: [10, 20, 200, 40],
    oldText: 'Scanned words',
    newText: 'Scanned words',
    fontSize: 12,
    ...inputOver,
  },
})

// A paragraph-sized block draft: one line at the block's first baseline (the
// jsdom text measure returns 0 width, so the rewrap keeps the text on one line)
const paraBlock = {
  leftPt: 10,
  firstBaseline: 30,
  widthPt: 190,
  lineHeight: 14,
  align: 'left' as const,
  bottomPt: 20,
}

const editsOf = (m: ReturnType<typeof mergeTextDraft>): LocalTextEdit[] =>
  Array.isArray(m) ? m : []

describe('mergeTextDraft: the reveal toggle on the OCR bake layer', () => {
  it('a pure reveal on a fresh draft commits — the eye toggle is itself a change', () => {
    const merged = editsOf(mergeTextDraft([], draft({ reveal: true, invisible: true }), ctx))
    expect(merged).toHaveLength(1)
    expect(merged[0]!.input.reveal).toBe(true)
  })

  it('an untouched fresh draft still merges nothing', () => {
    expect(mergeTextDraft([], draft(), ctx)).toBeNull()
  })

  it('reopening a reveal edit keeps the reveal through a later edit', () => {
    const e = edit({ newText: 'Scanned wordz', reveal: true })
    const d = draft({
      value: 'Scanned wordz2',
      reveal: true,
      invisible: true,
      editId: 'e1',
    })
    const merged = editsOf(mergeTextDraft([e], d, ctx))
    expect(merged[0]!.input.reveal).toBe(true)
    expect(merged[0]!.input.newText).toBe('Scanned wordz2')
  })

  it('reopening a reveal edit and committing it untouched still merges nothing', () => {
    // The reopen restores reveal from the pending edit; with no other change the
    // commit is a no-op (the edit already carries the reveal)
    const e = edit({ newText: 'Scanned words!', reveal: true })
    const d = draft({ value: 'Scanned words!', reveal: true, invisible: true, editId: 'e1' })
    expect(mergeTextDraft([e], d, ctx)).toBeNull()
  })

  it('reopening a reveal-only edit and toggling the eye off reverts the edit', () => {
    const e = edit({ reveal: true })
    const d = draft({ invisible: true, editId: 'e1' })
    expect(mergeTextDraft([e], d, ctx)).toEqual([])
  })

  it('toggling the eye on a pure move keeps the move and takes the new eye state', () => {
    // a moved run reopened with its text untouched: only the eye changes
    const moved = edit({ translate: [12, -4] })
    const on = editsOf(
      mergeTextDraft([moved], draft({ reveal: true, invisible: true, editId: 'e1' }), ctx),
    )
    expect(on).toHaveLength(1)
    expect(on[0]!.input.translate).toEqual([12, -4])
    expect(on[0]!.input.reveal).toBe(true)
    // and off again: the move is still there, the reveal is not
    const off = editsOf(mergeTextDraft(on, draft({ invisible: true, editId: 'e1' }), ctx))
    expect(off).toHaveLength(1)
    expect(off[0]!.input.translate).toEqual([12, -4])
    expect(off[0]!.input.reveal).toBeUndefined()
    // untouched, eye as it was: nothing to merge
    expect(mergeTextDraft([moved], draft({ invisible: true, editId: 'e1' }), ctx)).toBeNull()
  })

  it('a reopened edit without the eye keeps the text change invisible', () => {
    const e = edit({ newText: 'Scanned wordz' })
    const d = draft({ value: 'Scanned wordz3', editId: 'e1' })
    const merged = editsOf(mergeTextDraft([e], d, ctx))
    expect(merged[0]!.input.reveal).toBeUndefined()
    expect(merged[0]!.input.newText).toBe('Scanned wordz3')
  })

  it('a pending edit committed with the eye offered keeps the eye offered on reopen', () => {
    const e = edit({ newText: 'Scanned wordz' })
    const d = draft({ value: 'Scanned wordz2', invisible: true, editId: 'e1' })
    const merged = editsOf(mergeTextDraft([e], d, ctx))
    expect(merged[0]!.invisible).toBe(true)
  })

  it('a folded paragraph draft with the eye toggled on commits — a pure reveal is not "untouched"', () => {
    // The folded line edit stays unrevealed; the user opens the eye on the
    // paragraph draft and commits with the text untouched: the reveal must
    // reach the engine instead of reading as an untouched fold (null)
    const e1 = edit({ newText: 'Scanned wordz' })
    const e2 = edit({ oldText: 'more', newText: 'more' }, 'e2')
    const d = draft({
      value: 'Scanned wordz',
      reveal: true,
      invisible: true,
      editId: 'e1',
      foldedIds: ['e2'],
      foldBase: 'Scanned wordz',
      block: paraBlock,
    })
    const merged = editsOf(mergeTextDraft([e1, e2], d, ctx))
    expect(merged).toHaveLength(1)
    expect(merged[0]!.id).toBe('e1')
    expect(merged[0]!.input.reveal).toBe(true)
    expect(merged[0]!.invisible).toBe(true)
  })

  it('a folded paragraph draft whose eye the fold seeded commits untouched — the folded edits stay', () => {
    // The fold seeded the eye (a revealed line edit folded in): an untouched
    // commit still keeps the folded edits instead of rebuilding the paragraph
    const e1 = edit({ newText: 'Scanned wordz', reveal: true })
    const d = draft({
      value: 'Scanned wordz',
      reveal: true,
      foldReveal: true,
      invisible: true,
      editId: 'e1',
      foldBase: 'Scanned wordz',
      block: paraBlock,
    })
    expect(mergeTextDraft([e1], d, ctx)).toBeNull()
  })

  it('a revealed line edit folded into a paragraph draft keeps the reveal through a later text edit', () => {
    const e1 = edit({ newText: 'Scanned wordz', reveal: true })
    const e2 = edit({ oldText: 'more', newText: 'more' }, 'e2')
    const d = draft({
      value: 'Scanned wordz now',
      reveal: true,
      foldReveal: true,
      invisible: true,
      editId: 'e1',
      foldedIds: ['e2'],
      foldBase: 'Scanned wordz',
      block: paraBlock,
    })
    const merged = editsOf(mergeTextDraft([e1, e2], d, ctx))
    expect(merged).toHaveLength(1)
    expect(merged[0]!.input.reveal).toBe(true)
    expect(merged[0]!.input.newText).toBe('Scanned wordz now')
  })
})

describe('mergeTextDraft: a box of several paragraphs', () => {
  // Fixed per-char width (0.5 × font size for ASCII) so the rewrap is predictable:
  // at 12pt a 100pt-wide box fits 16 characters per line
  beforeAll(() => {
    vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue({
      font: '',
      measureText: (t: string) => ({ width: [...t].length * 50 }),
    } as unknown as CanvasRenderingContext2D)
  })

  const address = 'Jane Doe\n12 Long Street\nSpringfield'
  const boxDraft = (value: string, over: Partial<TextDraft> = {}): TextDraft =>
    draft({
      rect: [50, 668, 150, 710],
      oldText: address,
      value,
      block: {
        leftPt: 50,
        firstBaseline: 700,
        widthPt: 100,
        lineHeight: 14,
        align: 'left',
        bottomPt: 668,
        paraGaps: [14, 14],
      },
      ...over,
    })
  // The page holds nothing else, so the box may grow into the space below it
  const open = { pageBlocks: new Map<number, TextBlock[]>([[3, []]]), newId: () => 'd-box' }

  it('an untouched box commits nothing', () => {
    expect(mergeTextDraft([], boxDraft(address), open)).toBeNull()
  })

  it('a paragraph that wraps to a second line pushes the ones below down one leading', () => {
    const merged = editsOf(
      mergeTextDraft([], boxDraft('Jane Doe and family\n12 Long Street\nSpringfield'), open),
    )
    expect(merged).toHaveLength(1)
    const input = merged[0]!.input
    expect(input.newText).toBe('Jane Doe and\nfamily\n12 Long Street\nSpringfield')
    expect(input.origin).toEqual([50, 700])
    expect(input.lineLeading).toBe(14)
    expect(input.lineBaselines).toEqual([700, 686, 672, 658])
    expect(input.lineBaselines![0]).toBe(input.origin![1])
    expect(input.oldText).toBe(address)
    expect(input.blockSource).toBe('Jane Doe and family\n12 Long Street\nSpringfield')
  })

  it('keeps a wider paragraph spacing and scales it with the font size', () => {
    const d = boxDraft('Jane Doe\n12 Long Street\nSpringfield!', {
      block: { ...boxDraft('').block!, paraGaps: [14, 28] },
    })
    expect(editsOf(mergeTextDraft([], d, open))[0]!.input.lineBaselines).toEqual([700, 686, 658])
    const big = boxDraft(address, { size: 6, block: { ...d.block!, widthPt: 1000 } })
    expect(editsOf(mergeTextDraft([], big, open))[0]!.input.lineBaselines).toEqual([700, 693, 679])
  })

  it('refuses a grown box that would run onto the block below its last paragraph', () => {
    const below = {
      rect: [50, 640, 150, 662],
      fontSize: 12,
      lineHeight: 14,
      align: 'left',
      lines: [],
    } satisfies TextBlock
    const crowded = { pageBlocks: new Map([[3, [below]]]), newId: () => 'd-box' }
    const d = boxDraft('Jane Doe and family\n12 Long Street\nSpringfield')
    expect(mergeTextDraft([], d, crowded)).toBe('overflow')
  })

  it('keeps a grown box over the block below when the caller takes the overlap', () => {
    const below = {
      rect: [50, 640, 150, 662],
      fontSize: 12,
      lineHeight: 14,
      align: 'left',
      lines: [],
    } satisfies TextBlock
    let told = 0
    const crowded = {
      pageBlocks: new Map([[3, [below]]]),
      newId: () => 'd-box',
      onOverflow: () => told++,
    }
    const d = boxDraft('Jane Doe and family\n12 Long Street\nSpringfield')
    const merged = editsOf(mergeTextDraft([], d, crowded))
    expect(told).toBe(1)
    expect(merged).toHaveLength(1)
    // the same edit an open page would commit: four lines, the last over the block below
    expect(merged[0]!.input.newText).toBe('Jane Doe and\nfamily\n12 Long Street\nSpringfield')
    expect(merged[0]!.input.lineBaselines).toEqual([700, 686, 672, 658])
  })

  it('does not report an overlap while the page has no boxes read', () => {
    let told = 0
    const unread = { pageBlocks: new Map<number, TextBlock[]>(), newId: () => 'd-box' }
    const d = boxDraft('Jane Doe and family\n12 Long Street\nSpringfield')
    const merged = editsOf(mergeTextDraft([], d, { ...unread, onOverflow: () => told++ }))
    expect(merged).toHaveLength(1)
    expect(told).toBe(0)
  })

  it('does not report an overlap when the box still fits', () => {
    let told = 0
    const d = boxDraft('Jane Doe and family\n12 Long Street\nSpringfield')
    mergeTextDraft([], d, { ...open, onOverflow: () => told++ })
    expect(told).toBe(0)
  })

  it('a box without breaks commits no per-line baselines', () => {
    const d = boxDraft('Jane Doe and family 12 Long Street', {
      oldText: 'Jane Doe 12 Long Street',
      block: { ...boxDraft('').block!, paraGaps: undefined },
    })
    const input = editsOf(mergeTextDraft([], d, open))[0]!.input
    expect(input.newText.split('\n').length).toBeGreaterThan(1)
    expect(input.lineBaselines).toBeUndefined()
    expect('lineBaselines' in input).toBe(false)
  })

  describe('paragraphs matched by content', () => {
    const wide = (value: string) =>
      boxDraft(value, { block: { ...boxDraft('').block!, paraGaps: [14, 40] } })
    const baselinesOf = (d: TextDraft) => {
      const input = editsOf(mergeTextDraft([], d, open))[0]!.input
      expect(input.lineBaselines![0]).toBe(input.origin![1])
      return input.lineBaselines
    }

    it('closes a deleted paragraph: the one below keeps the gap that stood above it', () => {
      // gaps [14, 40]: deleting paragraph 1 puts Springfield 40 below Jane Doe
      expect(baselinesOf(wide('Jane Doe\nSpringfield'))).toEqual([700, 660])
    })

    it('a paragraph split by Enter steps one leading; the ones below keep their gaps', () => {
      expect(baselinesOf(wide('Jane\nDoe\n12 Long Street\nSpringfield'))).toEqual([
        700, 686, 672, 632,
      ])
    })

    it('a paragraph inserted at the top takes the first baseline', () => {
      expect(baselinesOf(wide('Dr.\nJane Doe\n12 Long Street\nSpringfield'))).toEqual([
        700, 686, 672, 632,
      ])
    })
  })

  describe('untouched paragraphs keep their own lines', () => {
    /** A bullet item over two lines (continuation indented 12pt), then a second
        item 20pt below it; 120pt measure (20 characters at 12pt) */
    const list: TextBlock = {
      rect: [50, 660, 170, 710],
      fontSize: 12,
      lineHeight: 13,
      align: 'left',
      lines: [
        { text: '• Apples are', y: 700, rect: [50, 698, 122, 709], fontSize: 12 },
        { text: 'red and sweet', y: 687, rect: [62, 685, 140, 696], fontSize: 12 },
        { text: '• Pears', y: 667, rect: [50, 665, 92, 676], fontSize: 12 },
      ],
      breaks: [2],
    }
    const listDraft = (value: string, block: TextBlock = list): TextDraft =>
      draft({
        rect: [...block.rect],
        oldText: blockText(block),
        value,
        block: {
          leftPt: block.rect[0],
          firstBaseline: block.lines[0]!.y,
          widthPt: block.rect[2] - block.rect[0],
          lineHeight: block.lineHeight,
          align: block.align,
          bottomPt: block.rect[1],
          paraGaps: blockParagraphGaps(block),
          paras: blockParagraphs(block),
        },
      })

    it('an untouched box still commits nothing', () => {
      expect(mergeTextDraft([], listDraft(blockText(list)), open)).toBeNull()
    })

    it('editing the second item leaves the first one as drawn', () => {
      const input = editsOf(
        mergeTextDraft([], listDraft('• Apples are red and sweet\n• Pears are ripe'), open),
      )[0]!.input
      // re-wrapped, the first item would read "• Apples are red and" / "sweet" at x 0
      expect(input.newText).toBe('• Apples are\nred and sweet\n• Pears are ripe')
      expect(input.lineXOffsets).toEqual([0, 12, 0])
      expect(input.lineBaselines).toEqual([700, 687, 667])
      expect(input.lineBaselines![0]).toBe(input.origin![1])
      expect(input.origin).toEqual([50, 700])
    })

    it('an edited paragraph above shifts an untouched one by what it grew, spacing intact', () => {
      // Unevenly spaced lines (13 then 15) under a one-line heading 20pt above
      const uneven: TextBlock = {
        ...list,
        lines: [
          { text: 'Notes', y: 700, rect: [50, 698, 80, 709], fontSize: 12 },
          { text: 'one line', y: 680, rect: [50, 678, 98, 689], fontSize: 12 },
          { text: 'two line', y: 667, rect: [56, 665, 104, 676], fontSize: 12 },
          { text: 'three line', y: 652, rect: [50, 650, 110, 661], fontSize: 12 },
        ],
        breaks: [1],
      }
      const input = editsOf(
        mergeTextDraft(
          [],
          listDraft('Notes on the fruit of the season\none line two line three line', uneven),
          { pageBlocks: new Map([[3, []]]), newId: () => 'd' },
        ),
      )[0]!.input
      expect(input.newText).toBe(
        'Notes on the fruit\nof the season\none line\ntwo line\nthree line',
      )
      // the heading gained one 13pt line: the notes move down 13, their own steps kept
      expect(input.lineBaselines).toEqual([700, 687, 667, 654, 639])
      expect(input.lineXOffsets).toEqual([0, 0, 0, 6, 0])
    })

    it('a new font size re-wraps every paragraph', () => {
      const input = editsOf(
        mergeTextDraft([], { ...listDraft(blockText(list)), size: 6 }, open),
      )[0]!.input
      expect(input.newText).toBe('• Apples are red and sweet\n• Pears')
      expect(input.lineXOffsets).toBeUndefined()
      expect(input.lineBaselines).toEqual([700, 690])
    })

    it('a new face or weight for the whole box re-wraps every paragraph too', () => {
      // A wider face would push a kept line past the box edge: no line is kept
      for (const restyle of [{ bold: true }, { italic: true }, { font: 'times' }]) {
        const input = editsOf(
          mergeTextDraft([], { ...listDraft(blockText(list)), ...restyle }, open),
        )[0]!.input
        expect(input.lineXOffsets).toBeUndefined()
      }
    })

    it('a selection set in another size re-wraps every paragraph as well', () => {
      const value = blockText(list)
      const charStyles = Array.from(value, (_, i) => (i === 0 ? encodeStyle({ size: 20 }) : ''))
      const input = editsOf(mergeTextDraft([], { ...listDraft(value), charStyles }, open))[0]!.input
      expect(input.lineXOffsets).toBeUndefined()
    })

    it('a reopened commit keeps its lines: untouched it merges nothing, edited it keeps the rest', () => {
      const first = editsOf(
        mergeTextDraft([], listDraft('• Apples are red and sweet\n• Pears are ripe'), open),
      )
      const input = first[0]!.input
      // what pendingDraft rebuilds from the committed edit
      const source = input.blockSource!
      const reopened: TextDraft = {
        ...listDraft(source),
        oldText: input.oldText,
        editId: first[0]!.id,
        block: {
          ...listDraft(source).block!,
          paraGaps: paragraphGapsFromCommit(
            source,
            input.newText,
            input.lineBaselines,
            input.lineLeading!,
          ),
          paras: paragraphsFromCommit(
            source,
            input.newText,
            input.lineBaselines,
            input.lineXOffsets,
          ),
        },
      }
      expect(mergeTextDraft(first, reopened, open)).toBeNull()
      const again = editsOf(
        mergeTextDraft(first, { ...reopened, value: '• Apples are red and sweet\n• Plums' }, open),
      )[0]!.input
      expect(again.newText).toBe('• Apples are\nred and sweet\n• Plums')
      expect(again.lineXOffsets).toEqual([0, 12, 0])
      expect(again.lineBaselines).toEqual([700, 687, 667])
    })
  })
})
