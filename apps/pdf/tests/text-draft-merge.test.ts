import { beforeAll, describe, expect, it, vi } from 'vitest'
import { mergeTextDraft } from '../src/renderer/text-edit-preview'
import type { LocalTextEdit, TextDraft } from '../src/renderer/text-edit-preview'
import type { TextBlock } from '../src/renderer/text-block'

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
})
