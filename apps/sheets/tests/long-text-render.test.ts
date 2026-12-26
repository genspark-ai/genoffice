/**
 * Long plain-text cells must reach `fillText` as the slice that can touch the
 * clip box, anchored on the aligned edge, so scrolling a grid of paragraph
 * cells no longer shapes megabytes of text per frame.
 */
import { HorizontalAlign } from '@univerjs/core'
import { describe, expect, it } from 'vitest'

import {
  LONG_TEXT_MIN_CHARS,
  WRAP_DOC_MIN_CHARS,
  initialWrapCap,
  linesCoverBox,
  prefixDocForLayout,
  truncateDocForLayout,
  visibleSlice,
  wrapPrefixEnd,
} from '../src/renderer/long-text-render'

const long = Array.from({ length: 10_000 }, (_, i) => String.fromCharCode(97 + (i % 26))).join('')
// 6 px per character, so 10k chars measure 60k px.
const width = long.length * 6

describe('visibleSlice', () => {
  it('keeps short or unmeasured text intact', () => {
    const short = 'x'.repeat(LONG_TEXT_MIN_CHARS)
    expect(visibleSlice(short, short.length * 6, 100, HorizontalAlign.LEFT)).toBe(short)
    expect(visibleSlice(long, 0, 100, HorizontalAlign.LEFT)).toBe(long)
    expect(visibleSlice(long, width, 0, HorizontalAlign.LEFT)).toBe(long)
  })

  it('keeps the head for left/unspecified alignment with slack', () => {
    const slice = visibleSlice(long, width, 600, HorizontalAlign.UNSPECIFIED)
    expect(long.startsWith(slice)).toBe(true)
    // 100 chars fit; 1.5× slack + 32 spare = 182.
    expect(slice.length).toBe(182)
    expect(visibleSlice(long, width, 600, HorizontalAlign.LEFT)).toBe(slice)
  })

  it('keeps the tail for right alignment and the middle for center', () => {
    const tail = visibleSlice(long, width, 600, HorizontalAlign.RIGHT)
    expect(long.endsWith(tail)).toBe(true)
    expect(tail.length).toBe(182)
    const mid = visibleSlice(long, width, 600, HorizontalAlign.CENTER)
    expect(mid.length).toBe(182)
    const start = Math.floor((long.length - mid.length) / 2)
    expect(mid).toBe(long.slice(start, start + mid.length))
  })

  it('returns the whole string when the clip box can show all of it', () => {
    expect(visibleSlice(long, width, width, HorizontalAlign.LEFT)).toBe(long)
  })
})

describe('truncateDocForLayout', () => {
  const text = Array.from({ length: 2000 }, (_, i) => String.fromCharCode(97 + (i % 26))).join('')
  const doc = {
    id: 'rich-cell',
    body: {
      dataStream: `${text}\r\n`,
      textRuns: [
        { st: 0, ed: 1000, ts: { bl: 1 } },
        { st: 1000, ed: 2000, ts: { it: 1 } },
      ],
      paragraphs: [{ startIndex: 2000 }],
      sectionBreaks: [{ startIndex: 2001 }],
    },
    documentStyle: {},
  }

  it('leaves short or multi-paragraph documents alone', () => {
    expect(truncateDocForLayout(doc, HorizontalAlign.LEFT, 2000)).toBe(doc)
    const multi = {
      ...doc,
      body: { ...doc.body, paragraphs: [{ startIndex: 5 }, { startIndex: 2000 }] },
    }
    expect(truncateDocForLayout(multi, HorizontalAlign.LEFT, 100)).toBe(multi)
  })

  it('keeps the head with runs clipped and terminators rebuilt', () => {
    const out = truncateDocForLayout(doc, HorizontalAlign.LEFT, 300)
    expect(out.body?.dataStream).toBe(`${text.slice(0, 300)}\r\n`)
    expect(out.body?.textRuns).toEqual([{ st: 0, ed: 300, ts: { bl: 1 } }])
    expect(out.body?.paragraphs).toEqual([{ startIndex: 300 }])
    expect(out.body?.sectionBreaks).toEqual([{ startIndex: 301 }])
  })

  it('keeps the tail for right alignment and shifts run offsets', () => {
    const out = truncateDocForLayout(doc, HorizontalAlign.RIGHT, 300)
    expect(out.body?.dataStream).toBe(`${text.slice(1700)}\r\n`)
    expect(out.body?.textRuns).toEqual([{ st: 0, ed: 300, ts: { it: 1 } }])
  })

  it('keeps the middle for center alignment across a run boundary', () => {
    const out = truncateDocForLayout(doc, HorizontalAlign.CENTER, 300)
    expect(out.body?.dataStream).toBe(`${text.slice(850, 1150)}\r\n`)
    expect(out.body?.textRuns).toEqual([
      { st: 0, ed: 150, ts: { bl: 1 } },
      { st: 150, ed: 300, ts: { it: 1 } },
    ])
  })
})

describe('right-to-left paragraphs', () => {
  const arabic = Array.from({ length: 2000 }, (_, i) =>
    String.fromCharCode(0x0627 + (i % 20)),
  ).join('')

  it('keeps the logical head at a right-aligned edge and the tail at a left one', () => {
    const width = arabic.length * 6
    const right = visibleSlice(arabic, width, 600, HorizontalAlign.RIGHT)
    expect(arabic.startsWith(right)).toBe(true)
    const left = visibleSlice(arabic, width, 600, HorizontalAlign.LEFT)
    expect(arabic.endsWith(left)).toBe(true)
    const general = visibleSlice(arabic, width, 600, HorizontalAlign.UNSPECIFIED)
    expect(arabic.startsWith(general)).toBe(true)
  })

  it('applies the same rule to layout documents', () => {
    const doc = {
      id: 'rich-cell',
      body: {
        dataStream: `${arabic}\r\n`,
        textRuns: [],
        paragraphs: [{ startIndex: 2000 }],
        sectionBreaks: [{ startIndex: 2001 }],
      },
      documentStyle: {},
    }
    expect(truncateDocForLayout(doc, HorizontalAlign.RIGHT, 300).body?.dataStream).toBe(
      `${arabic.slice(0, 300)}\r\n`,
    )
  })
})

describe('wrapped documents keep only the head', () => {
  const lines = Array.from({ length: 300 }, (_, i) => `line ${String(i).padStart(3, '0')} of text`)
  const stream = `${lines.join('\r')}\r\n`
  const paragraphs: { startIndex: number; paragraphStyle?: { spaceAbove: { v: number } } }[] = []
  for (let i = 0; i < stream.length - 1; i += 1) {
    if (stream[i] === '\r') paragraphs.push({ startIndex: i })
  }
  const doc = {
    id: 'rich-cell',
    body: {
      dataStream: stream,
      textRuns: [
        { st: 0, ed: 30, ts: { bl: 1 } },
        { st: 30, ed: stream.length - 2, ts: { it: 1 } },
      ],
      paragraphs,
      sectionBreaks: [{ startIndex: stream.length - 1 }],
      customRanges: [
        { startIndex: 2, endIndex: 9, rangeId: 'a', rangeType: 0 },
        { startIndex: 30, endIndex: 400, rangeId: 'b', rangeType: 0 },
      ],
    },
    documentStyle: {},
  }

  it('cuts at the paragraph break that follows the cap', () => {
    // each line is 16 characters plus its break
    expect(wrapPrefixEnd(stream, 20)).toBe(33)
    expect(wrapPrefixEnd(stream, 16)).toBe(16)
    expect(wrapPrefixEnd(stream, stream.length)).toBe(stream.length - 2)
  })

  it('cuts inside a paragraph when no break is near, never inside a surrogate pair', () => {
    const single = `${'ab'.repeat(500)}\r\n`
    expect(wrapPrefixEnd(single, 100)).toBe(100)
    const emoji = `${'\u{1F600}'.repeat(400)}\r\n`
    expect(wrapPrefixEnd(emoji, 101)).toBe(102)
  })

  it('keeps whole leading paragraphs with their offsets, runs and ranges', () => {
    const out = prefixDocForLayout(doc, 40)
    expect(out.body?.dataStream).toBe(`${lines.slice(0, 3).join('\r')}\r\n`)
    expect(out.body?.paragraphs).toEqual([
      { startIndex: 16 },
      { startIndex: 33 },
      { startIndex: 50 },
    ])
    expect(out.body?.sectionBreaks).toEqual([{ startIndex: 51 }])
    expect(out.body?.textRuns).toEqual([
      { st: 0, ed: 30, ts: { bl: 1 } },
      { st: 30, ed: 50, ts: { it: 1 } },
    ])
    expect(out.body?.customRanges?.map((range) => range.rangeId)).toEqual(['a'])
    expect(doc.body.dataStream).toBe(stream)
    expect(doc.body.paragraphs).toHaveLength(300)
  })

  it('ends a paragraph cut mid-way with its own style', () => {
    const single = {
      ...doc,
      body: {
        dataStream: `${'x'.repeat(1000)}\r\n`,
        paragraphs: [{ startIndex: 1000, paragraphStyle: { spaceAbove: { v: 4 } } }],
        sectionBreaks: [{ startIndex: 1001 }],
      },
    }
    const out = prefixDocForLayout(single, 200)
    expect(out.body?.dataStream).toHaveLength(202)
    expect(out.body?.paragraphs).toEqual([
      { startIndex: 200, paragraphStyle: { spaceAbove: { v: 4 } } },
    ])
  })

  it('returns the document itself when the cap reaches its end or it embeds blocks', () => {
    expect(prefixDocForLayout(doc, stream.length)).toBe(doc)
    const withBlock = {
      ...doc,
      body: { ...doc.body, customBlocks: [{ startIndex: 5, blockId: 'img' }] },
    }
    expect(prefixDocForLayout(withBlock, 40)).toBe(withBlock)
  })

  const laidOut = (tops: number[]) => ({
    pages: [{ sections: [{ columns: [{ lines: tops.map((top) => ({ top })) }] }] }],
  })

  it('accepts a layout only when its last two lines start below the box', () => {
    expect(linesCoverBox(laidOut([0, 15, 30, 45]), 20)).toBe(true)
    expect(linesCoverBox(laidOut([0, 15, 30]), 20)).toBe(false)
    expect(linesCoverBox(laidOut([0, 15, 30]), 15)).toBe(true)
    expect(linesCoverBox(laidOut([0]), 0)).toBe(false)
    expect(linesCoverBox(undefined, 20)).toBe(false)
    expect(
      linesCoverBox({ pages: [...laidOut([0, 15, 30, 45]).pages, { sections: [] }] }, 20),
    ).toBe(false)
  })

  it('guesses more characters for bigger boxes and smaller fonts', () => {
    expect(initialWrapCap(64, 20, 11)).toBe(WRAP_DOC_MIN_CHARS)
    const big = initialWrapCap(600, 400, 11)
    expect(big).toBeGreaterThan(2000)
    expect(initialWrapCap(600, 400, 22)).toBeLessThan(big)
    expect(initialWrapCap(600, 400, 0)).toBeGreaterThan(big)
  })
})
