import { beforeAll, describe, expect, it, vi } from 'vitest'
import {
  blockMoveInput,
  editDrawRect,
  mergeTextDraft,
  resizedEditRect,
} from '../src/renderer/text-edit-preview'
import type { LocalTextEdit, TextDraft } from '../src/renderer/text-edit-preview'
import type { TextBlock } from '../src/renderer/text-block'
import { blockParagraphGaps, blockParagraphs, blockText } from '../src/renderer/text-wrap'

// Fixed per-char width, as in text-draft-merge: a 100pt box fits 16 characters at 12pt
beforeAll(() => {
  vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue({
    font: '',
    measureText: (t: string) => ({ width: [...t].length * 50 }),
  } as unknown as CanvasRenderingContext2D)
})

const words = (s: string) => s.split(/\s+/).filter(Boolean)

/** Three full lines at 14pt leading in a 100pt measure */
const para: TextBlock = {
  rect: [50, 668, 150, 710],
  fontSize: 12,
  lineHeight: 14,
  align: 'left',
  lines: [
    { text: 'aaaa bbbb cccc', y: 700, rect: [50, 698, 134, 709], fontSize: 12 },
    { text: 'dddd eeee ffff', y: 686, rect: [50, 684, 134, 695], fontSize: 12 },
    { text: 'gggg hhhh iiii', y: 672, rect: [50, 670, 134, 681], fontSize: 12 },
  ],
}
const source = blockText(para)

/** The box's fresh draft (what blockDraftOf builds), at a given width */
const freshDraft = (block: TextBlock, widthPt: number, leftPt = block.rect[0]): TextDraft => ({
  origIdx: 0,
  rect: [...block.rect],
  oldText: blockText(block),
  fontSize: block.fontSize,
  value: blockText(block),
  block: {
    leftPt,
    firstBaseline: block.lines[0]!.y,
    widthPt,
    lineHeight: block.lineHeight,
    align: block.align,
    bottomPt: block.rect[1],
    ...(block.breaks?.length
      ? { paraGaps: blockParagraphGaps(block), paras: blockParagraphs(block) }
      : {}),
  },
})

/** What pendingDraft rebuilds from a one-paragraph pending edit, at a given width */
const reopened = (te: LocalTextEdit, widthPt: number): TextDraft => ({
  origIdx: 0,
  rect: te.input.rect,
  oldText: te.input.oldText,
  fontSize: te.input.fontSize,
  value: te.input.blockSource ?? te.input.oldText,
  editId: te.id,
  moveBy: te.moveBy,
  block: {
    leftPt: te.input.origin![0],
    firstBaseline: te.input.origin![1],
    widthPt,
    lineHeight: te.input.lineLeading!,
    align: 'left',
    bottomPt: te.input.rect[1] + (te.moveBy?.[1] ?? 0),
  },
})

const open = { pageBlocks: new Map<number, TextBlock[]>([[0, [para]]]), newId: () => 'r1' }
const editsOf = (m: ReturnType<typeof mergeTextDraft>): LocalTextEdit[] =>
  Array.isArray(m) ? m : []

describe('a box resized by its handles', () => {
  it('re-wraps the unchanged text at the new width, lines stepping the leading', () => {
    const merged = editsOf(mergeTextDraft([], freshDraft(para, 60), open))
    expect(merged).toHaveLength(1)
    const te = merged[0]!
    expect(te.input.newText).toBe('aaaa bbbb\ncccc dddd\neeee ffff\ngggg hhhh\niiii')
    expect(words(te.input.newText)).toEqual(words(source))
    expect(te.input.oldText).toBe(source)
    expect(te.input.blockSource).toBe(source)
    expect(te.input.origin).toEqual([50, 700])
    expect(te.input.lineLeading).toBe(14)
    // one paragraph: uniform leading from the origin, no per-line baselines
    expect(te.input.lineBaselines).toBeUndefined()
    // the match key keeps the original rect; the width rides beside it
    expect(te.input.rect).toEqual(para.rect)
    expect(te.boxWidth).toBe(60)
  })

  it('a width the box already has is no change', () => {
    expect(mergeTextDraft([], freshDraft(para, 100), open)).toBeNull()
  })

  it('refuses a narrower box whose extra lines would run onto the box below', () => {
    const below: TextBlock = {
      rect: [50, 630, 150, 645],
      fontSize: 12,
      lineHeight: 14,
      align: 'left',
      lines: [],
    }
    const crowded = { pageBlocks: new Map([[0, [para, below]]]), newId: () => 'r1' }
    expect(mergeTextDraft([], freshDraft(para, 60), crowded)).toBe('overflow')
    // a wider box only loses lines: nothing to spill
    expect(editsOf(mergeTextDraft([], freshDraft(para, 200), crowded))[0]!.input.newText).toBe(
      'aaaa bbbb cccc dddd eeee ffff\ngggg hhhh iiii',
    )
  })

  it('a reopened resized edit keeps its width; a second drag adjusts the same edit', () => {
    const first = editsOf(mergeTextDraft([], freshDraft(para, 60), open))
    expect(mergeTextDraft(first, reopened(first[0]!, 60), open)).toBeNull()
    const again = editsOf(mergeTextDraft(first, reopened(first[0]!, 90), open))
    expect(again).toHaveLength(1)
    expect(again[0]!.id).toBe(first[0]!.id)
    expect(again[0]!.boxWidth).toBe(90)
    expect(again[0]!.input.newText).toBe('aaaa bbbb cccc\ndddd eeee ffff\ngggg hhhh iiii')
    // a text edit of the resized box wraps at its width and keeps it
    const typed = editsOf(
      mergeTextDraft(first, { ...reopened(first[0]!, 60), value: `${source} jjjj` }, open),
    )
    expect(typed[0]!.boxWidth).toBe(60)
    expect(typed[0]!.input.newText.split('\n').at(-1)).toBe('iiii jjjj')
  })

  it('sized back to its own width, an unmoved box drops its edit', () => {
    const first = editsOf(mergeTextDraft([], freshDraft(para, 60), open))
    expect(mergeTextDraft(first, reopened(first[0]!, 100), open)).toEqual([])
  })

  it('a moved box resized becomes a rebuild at its moved place, and keeps it sized back', () => {
    const moved: LocalTextEdit = {
      id: 'm1',
      input: blockMoveInput(0, para, [10, 0]),
      moveBy: [10, 0],
    }
    const resized = editsOf(mergeTextDraft([moved], reopened(moved, 60), open))
    expect(resized).toHaveLength(1)
    const input = resized[0]!.input
    expect(input.translate).toBeUndefined()
    expect(input.origin).toEqual([60, 700])
    expect(input.newText.split('\n')).toHaveLength(5)
    expect(resized[0]!.moveBy).toEqual([10, 0])
    expect(resized[0]!.boxWidth).toBe(60)
    const back = editsOf(mergeTextDraft(resized, reopened(resized[0]!, 100), open))
    expect(back).toHaveLength(1)
    expect(back[0]!.boxWidth).toBeUndefined()
    expect(back[0]!.input.origin).toEqual([60, 700])
    expect(back[0]!.moveBy).toEqual([10, 0])
  })

  it('re-wraps every paragraph of a box; the ones below follow the lines gained or lost', () => {
    // A bullet item over two lines (continuation indented), a second item 20 below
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
    const roomy = { pageBlocks: new Map([[0, [list]]]), newId: () => 'r1' }
    const wide = editsOf(mergeTextDraft([], freshDraft(list, 200), roomy))[0]!.input
    expect(wide.newText).toBe('• Apples are red and sweet\n• Pears')
    expect(wide.lineBaselines).toEqual([700, 680])
    expect(wide.lineBaselines![0]).toBe(wide.origin![1])
    const narrow = editsOf(mergeTextDraft([], freshDraft(list, 60), roomy))[0]!.input
    expect(narrow.newText).toBe('• Apples\nare red\nand sweet\n• Pears')
    expect(narrow.lineBaselines).toEqual([700, 687, 674, 654])
  })
})

describe('where a resized edit draws', () => {
  const te: LocalTextEdit = {
    id: 'e',
    input: {
      pageIndex: 0,
      rect: [50, 650, 150, 710],
      oldText: 'x',
      newText: 'a\nb\nc\nd\ne',
      fontSize: 12,
      origin: [60, 695],
      lineLeading: 14,
      blockSource: 'x',
    },
    moveBy: [10, -5],
    boxWidth: 60,
  }

  it('at its moved left edge, as wide as its box, down to its last line', () => {
    expect(editDrawRect(te)).toEqual([60, 645, 120, 705])
    const r = resizedEditRect(te)!
    expect(r[0]).toBe(60)
    expect(r[2]).toBe(120)
    expect(r[3]).toBe(705)
    // last baseline 695 - 4 × 14, its line bottom 0.2 font sizes under it
    expect(r[1]).toBeCloseTo(639 - 2.4)
  })

  it('an edit never resized keeps its own rect', () => {
    const plain = { ...te, boxWidth: undefined }
    expect(editDrawRect(plain)).toEqual([60, 645, 160, 705])
    expect(resizedEditRect(plain)).toBeUndefined()
  })
})
