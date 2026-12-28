// @vitest-environment jsdom
import { act, createElement } from 'react'
import { createRoot } from 'react-dom/client'
import { describe, expect, it } from 'vitest'
import { NoteContent } from '../src/renderer/components/NoteContent'
import { appendNoteRuns, noteParagraphs, noteRowBox } from '../src/renderer/editor/note-dom'
import { squeezedPieces } from '../src/renderer/editor/note-squeeze'
import { FOOTNOTE_SEPARATOR_H } from '../src/renderer/line-metrics'
import { noteCutOf } from '../src/renderer/note-columns'
import { fillLineBoxes } from '../src/renderer/pagination-lines'
import { computeSectionedSlicesF2, noteCarryAt } from '../src/renderer/pagination-slices'
import type { BlockBox, NoteCut, PageNoteItem } from '../src/renderer/pagination-types'

const LINE = 20
/** a paragraph of 20px lines from `top` down, the notes on the lines given */
function lines(
  top: number,
  count: number,
  notes: Array<{ line: number; height: number; cut?: NoteCut; id?: string }> = [],
  extra: Partial<BlockBox> = {},
): BlockBox {
  const room = notes.reduce((sum, n) => sum + n.height, 0)
  return {
    top,
    height: count * LINE + room,
    lineBoxes: Array.from({ length: count }, (_, i) => ({ offsetInBlock: i * LINE, height: LINE })),
    ...(room > 0
      ? {
          footnoteExtraPx: room,
          noteBands: notes.map((n) => ({
            ...(n.id ? { id: n.id } : {}),
            offset: n.line * LINE + 5,
            height: n.height,
            ...(n.cut ? { cut: n.cut } : {}),
          })),
        }
      : {}),
    ...extra,
  }
}
const slicesOf = (blocks: BlockBox[], contentHeight: number) => {
  const last = blocks[blocks.length - 1]
  const total = last.top + last.lineBoxes!.length * LINE
  return computeSectionedSlicesF2(blocks, [{ contentHeight, forceBreak: false }], total)
}
const cut = (count: number, keep = 2): NoteCut => ({ linePx: 10, count, keep })

describe('footnote areas and the lines of a page', () => {
  it('a page gives up room for the separator only when one of its own lines has a note', () => {
    // ten lines fill page 1; the note is on the last line, on page 2
    const slices = slicesOf([lines(0, 13, [{ line: 12, height: 30 }])], 10 * LINE)
    expect(slices.map((s) => s.start)).toEqual([0, 10 * LINE])
  })

  it('a note that does not fit goes on on the next page, at least two lines on either', () => {
    // eight lines, the separator and 24px: two of the six note lines fit under the noted one
    const content = 8 * LINE + FOOTNOTE_SEPARATOR_H + 24
    const note = { id: '2', line: 7, height: 60, cut: cut(6) }
    const blocks = [lines(0, 8, [note]), lines(8 * LINE, 12)]
    const slices = slicesOf(blocks, content)
    expect(slices[1].start).toBe(8 * LINE)
    expect(slices[1].noteCarry).toEqual({
      id: '2',
      refY: 7 * LINE + 5,
      headPx: 20,
      restPx: 40,
    })
    expect(noteCarryAt(slices, '2', 7 * LINE + 5)).toMatchObject({
      page: 1,
      headPx: 20,
      restPx: 40,
    })
    expect(noteCarryAt(slices, '2', 5)).toBeNull()
    // the rest and its separator leave page 2 seven lines
    const room = content - FOOTNOTE_SEPARATOR_H - 40
    expect(slices[2].start).toBe(8 * LINE + Math.floor(room / LINE) * LINE)
  })

  it('divides only the last of two notes on one line', () => {
    // under the line: the separator, the first note's 30px and two lines of the second
    const content = 8 * LINE + FOOTNOTE_SEPARATOR_H + 30 + 24
    const pair = (line: number) => [
      { id: '2', line, height: 30, cut: cut(3) },
      { id: '3', line, height: 60, cut: cut(6) },
    ]
    const check = (blocks: BlockBox[], refY: number, page: number) => {
      const slices = slicesOf(blocks, content)
      expect(slices[page].noteCarry).toEqual({ id: '3', refY, headPx: 20, restPx: 40 })
      expect(noteCarryAt(slices, '2', refY)).toBeNull()
      expect(noteCarryAt(slices, '3', refY)).toMatchObject({ page, headPx: 20, restPx: 40 })
    }
    check([lines(0, 8, pair(7)), lines(8 * LINE, 4)], 7 * LINE + 5, 1)
    // a page break inside the paragraph: a note of its first part stands before them
    const broken = lines(0, 12, [{ id: '1', line: 1, height: 20 }, ...pair(11)], {
      innerBreaks: [4 * LINE],
    })
    check([broken, lines(12 * LINE, 4)], 11 * LINE + 5, 2)
  })

  it('gives a paragraph of one line its line when the note may be divided', () => {
    const oneLine = (noteCut?: NoteCut) => {
      const el = document.createElement('p')
      el.textContent = 'One line'
      const { lineBoxes: _, ...block } = lines(8 * LINE, 1, [
        { id: '2', line: 0, height: 60, cut: noteCut },
      ])
      return { ...block, el }
    }
    const content = 9 * LINE + FOOTNOTE_SEPARATOR_H + 24
    const slicesWith = (noteCut?: NoteCut) => {
      const noted = oneLine(noteCut)
      const geoms = [{ contentHeight: content, forceBreak: false }]
      fillLineBoxes([noted], geoms, 1, undefined, undefined, new Set([noted]))
      return slicesOf([lines(0, 8), noted, lines(9 * LINE, 2)], content)
    }
    expect(slicesWith(cut(6))[1]).toMatchObject({
      start: 9 * LINE,
      noteCarry: { id: '2', headPx: 20, restPx: 40 },
    })
    // in one piece the note takes the paragraph along
    expect(slicesWith()[1].start).toBe(8 * LINE)
  })

  it('keeps the leading of the last line out of the notes, not out of the bottom margin', () => {
    // the page is 4px short of its tenth line, whose leading is 6px
    const firstPage = (notes: Parameters<typeof lines>[2], notesPx: number) => {
      const extra = { lineLeadPx: 6, widowControl: false }
      const blocks = [lines(0, 1, notes, extra), lines(LINE, 12, [], extra)]
      return slicesOf(blocks, 10 * LINE - 4 + notesPx)[1].start / LINE
    }
    expect(firstPage([], 0)).toBe(10)
    expect(firstPage([{ line: 0, height: 30 }], FOOTNOTE_SEPARATOR_H + 30)).toBe(9)
  })

  it('without widow control one line of the note is enough', () => {
    const content = 8 * LINE + FOOTNOTE_SEPARATOR_H + 14
    const blocks = (keep: number) => [
      lines(0, 8, [{ line: 7, height: 30, cut: cut(3, keep) }]),
      lines(8 * LINE, 4),
    ]
    expect(slicesOf(blocks(1), content)[1].noteCarry).toMatchObject({ headPx: 10, restPx: 20 })
    expect(slicesOf(blocks(2), content)[1].noteCarry).toBeUndefined()
  })

  it('a note in one piece takes its line along to the next page', () => {
    const content = 8 * LINE + FOOTNOTE_SEPARATOR_H + 24
    const blocks = [lines(0, 4), lines(4 * LINE, 4, [{ line: 3, height: 60 }]), lines(8 * LINE, 2)]
    const slices = slicesOf(blocks, content)
    // widow control brings the line above along
    expect(slices[1].start).toBe(6 * LINE)
    expect(slices[1].noteCarry).toBeUndefined()
  })
})

describe('noteCutOf', () => {
  it('divides between lines, two on either side unless widow control is off', () => {
    expect(noteCutOf(undefined, 60, 15)).toEqual({ linePx: 15, count: 4, keep: 2 })
    expect(noteCutOf([{ widowControl: false }], 30, 15)).toEqual({ linePx: 15, count: 2, keep: 1 })
    expect(noteCutOf(undefined, 45, 15)).toBeUndefined()
    expect(noteCutOf([{ widowControl: false, keepLines: true }], 60, 15)).toBeUndefined()
    // lines of different heights stay in one piece
    expect(noteCutOf(undefined, 67, 15)).toBeUndefined()
  })
})

describe('a note entry', () => {
  const item: PageNoteItem = {
    id: '1',
    no: 4,
    text: 'plain words here\nsecond',
    richParas: [
      [{ text: 'plain ' }, { text: 'words', italic: true, color: 'C00000' }, { text: ' here' }],
      [{ text: 'second' }],
    ],
    paraFormats: [{ align: 'justify', indentFirstLineTwips: 720 }, { indentLeftTwips: 360 }],
    height: 60,
    lineHeightPx: 20,
  }

  it('leads with the number and the space the file has after it', () => {
    const lead = (extra: Partial<PageNoteItem>) =>
      noteParagraphs({ ...item, ...extra })[0]
        .runs.map((r) => (r.refMark ? '#' : r.text))
        .join('')
    expect(lead({})).toBe('# plain words here')
    expect(lead({ markGap: '' })).toBe('#plain words here')
    expect(lead({ markGap: '\t' })).toBe('# plain words here')
    expect(lead({ noRefMark: true })).toBe('plain words here')
  })

  it('drops the paragraph formats when paragraphs were added since', () => {
    expect(noteParagraphs(item).map((p) => p.style.textAlign)).toEqual(['justify', undefined])
    const edited = { ...item, richParas: [...item.richParas!, [{ text: 'third' }]] }
    expect(noteParagraphs(edited).every((p) => Object.keys(p.style).length === 0)).toBe(true)
  })

  it('shows the part of a divided note its page holds', () => {
    const rest = { ...item, height: 20, part: { fromPx: 40 } }
    expect(noteRowBox(rest).style).toMatchObject({ height: '20px', overflow: 'hidden' })
    expect(noteParagraphs(rest)[0].style.marginTop).toBe('-40px')
    expect(noteRowBox(item).style.overflow).toBeUndefined()
  })

  it('is drawn alike in the page gaps and by React', () => {
    const squeezes = [
      [
        { from: 0, to: 1, px: 0.5 },
        { from: 6, to: 7, px: 0.5 },
      ],
      [],
    ]
    for (const it of [item, { ...item, squeezes }]) {
      const row = document.createElement('div')
      appendNoteRuns(row, it, 'footnote')
      const host = document.createElement('div')
      const root = createRoot(host)
      act(() => root.render(createElement(NoteContent, { item: it, kind: 'footnote' })))
      const shape = (el: Element): unknown => [
        el.tagName,
        el.textContent,
        (el as HTMLElement).style.wordSpacing,
        (el as HTMLElement).style.textAlign,
        Array.from(el.children, shape),
      ]
      expect(Array.from(row.children, shape)).toEqual(Array.from(host.children, shape))
      act(() => root.unmount())
    }
  })

  it('cuts a run around its squeezed spaces', () => {
    expect(squeezedPieces('one two three', 10, [{ from: 13, to: 14, px: 0.4 }])).toEqual([
      { text: 'one' },
      { text: ' ', px: 0.4 },
      { text: 'two three' },
    ])
    expect(squeezedPieces('one two', 10, [{ from: 3, to: 4, px: 0.4 }])).toBeNull()
  })
})
