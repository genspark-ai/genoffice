/**
 * The local backend's clustering and char↔quad mapping: a paragraph split or a
 * highlight quad that spills a line is where a real document would show up,
 * so the synthetic pages here mirror the pdfjs index's conventions (baseline y,
 * y-up boxes, '\n' from hasEOL).
 */
import { describe, expect, it } from 'vitest'

import { parsePageLocal, parsePagesLocal, quadsForRange } from '../src/local'
import { PdfParseError, parsePdfDocument } from '../src/index'
import type { PdfPageTextInput, PdfTextSpanItem } from '../src/index'

/** one line of text at a baseline y, glyphs 11pt tall */
function line(text: string, x0: number, yBaseline: number, size = 11): PdfTextSpanItem {
  return {
    start: 0,
    end: 0, // fixed up by page()
    x0,
    x1: x0 + text.length * size * 0.5,
    yTop: yBaseline + size * 0.8,
    yBottom: yBaseline - size * 0.2,
    size,
  }
}

/** Build a page input whose items and concatenated text agree (with '\n' line
 *  breaks, the way hasEOL lands them). */
function page(
  textLines: { text: string; x0: number; y: number; size?: number }[],
): PdfPageTextInput {
  let text = ''
  const items: PdfTextSpanItem[] = []
  for (const l of textLines) {
    const it = line(l.text, l.x0, l.y, l.size ?? 11)
    if (text.length > 0) text += '\n'
    // offsets land AFTER the newline the way hasEOL interleaves them
    it.start = text.length
    it.end = it.start + l.text.length
    items.push(it)
    text += l.text
  }
  return { page: 1, widthPt: 595, heightPt: 842, text, items }
}

describe('parsePageLocal', () => {
  it('clusters same-baseline runs into one paragraph block', () => {
    const p = page([
      { text: '第一段的第一行。', x0: 50, y: 800 },
      { text: '第一段的第二行。', x0: 50, y: 787 },
    ])
    const out = parsePageLocal(p)
    expect(out.blocks).toHaveLength(1)
    expect(out.blocks[0].kind).toBe('paragraph')
    expect(out.blocks[0].text).toBe('第一段的第一行。\n第一段的第二行。')
    // one quad per x-contiguous line run, 8 numbers, y-up, yTop > yBottom
    expect(out.blocks[0].quads).toHaveLength(2)
    for (const q of out.blocks[0].quads) {
      expect(q).toHaveLength(8)
      expect(q[1]).toBeGreaterThan(q[5])
    }
  })

  it('splits paragraphs on a vertical gap, and keeps a wrapped line together', () => {
    const p = page([
      { text: '第一段。', x0: 50, y: 800 },
      { text: '紧接的同段行。', x0: 50, y: 789 }, // 11pt leading: same paragraph
      { text: '第二段。', x0: 50, y: 760 }, // 29pt gap: new paragraph
    ])
    const out = parsePageLocal(p)
    expect(out.blocks.map((b) => b.text)).toEqual(['第一段。\n紧接的同段行。', '第二段。'])
  })

  it('splits on a blank line even without a big gap', () => {
    const p = {
      page: 1,
      text: '甲段。\n\n乙段。',
      items: [
        { start: 0, end: 3, x0: 50, x1: 90, yTop: 809, yBottom: 798, size: 11 },
        { start: 5, end: 8, x0: 50, x1: 90, yTop: 787, yBottom: 776, size: 11 },
      ],
    }
    const out = parsePageLocal(p)
    expect(out.blocks.map((b) => b.text)).toEqual(['甲段。', '乙段。'])
  })

  it('marks a big short run above the page median as a heading', () => {
    const p = page([
      { text: '报告标题', x0: 200, y: 800, size: 18 },
      { text: '正文第一段。', x0: 50, y: 760 },
      { text: '正文第二段。', x0: 50, y: 747 },
    ])
    const out = parsePageLocal(p)
    expect(out.blocks[0].kind).toBe('heading')
    expect(out.blocks.slice(1).every((b) => b.kind === 'paragraph')).toBe(true)
  })

  it('reports a scanned-looking page without a text layer', () => {
    const scanned: PdfPageTextInput = { page: 2, text: '   \n', items: [] }
    expect(parsePageLocal(scanned).hasTextLayer).toBe(false)
    const born = page([{ text: '有文字的页面存在。', x0: 50, y: 800 }])
    expect(parsePageLocal(born).hasTextLayer).toBe(true)
  })

  it('keeps blocks inside the page text ranges they claim', () => {
    const p = page([
      { text: '第一段。', x0: 50, y: 800 },
      { text: '第二段。', x0: 50, y: 760 },
    ])
    const out = parsePageLocal(p)
    for (const b of out.blocks) {
      expect(p.text.slice(b.range[0], b.range[1])).toBe(b.text)
    }
  })
})

describe('quadsForRange', () => {
  it("clips a span inside one item to that item's box, proportional in x", () => {
    const p = page([{ text: '各部门要重视。', x0: 100, y: 800 }])
    const range: [number, number] = [0, p.text.length]
    const quads = quadsForRange(p, range, 3, 5) // clip the span's 2 chars
    expect(quads).toHaveLength(1)
    const q = quads[0]!
    const it = p.items[0]!
    expect(q[0]).toBeGreaterThan(it.x0) // clipped from the left, not line-wide
    expect(q[2]).toBeLessThan(it.x1)
    expect(q[1]).toBeCloseTo(it.yTop)
    expect(q[5]).toBeCloseTo(it.yBottom)
  })

  it('merges adjacent clipped items on one baseline, breaks at a newline', () => {
    const p = page([
      { text: '第一段。', x0: 50, y: 800 },
      { text: '第二行。', x0: 50, y: 787 },
    ])
    const range: [number, number] = [0, p.text.length]
    const quads = quadsForRange(p, range, 0, p.text.length)
    expect(quads).toHaveLength(2)
  })

  it('returns nothing for an empty span or a pure insertion', () => {
    const p = page([{ text: '甲乙', x0: 50, y: 800 }])
    expect(quadsForRange(p, [0, 2], 1, 1)).toEqual([])
  })
})

describe('parsePdfDocument', () => {
  it('defaults to the local backend and parses provided pages', async () => {
    const p = page([{ text: '有文字的页面存在。', x0: 50, y: 800 }])
    const out = await parsePdfDocument({ pages: [p] })
    expect(out.pages).toHaveLength(1)
    expect(out.pages[0].blocks).toHaveLength(1)
  })

  it('reports the mineru slot as not configured without a baseUrl', async () => {
    await expect(parsePdfDocument({ backend: 'mineru', pages: [] })).rejects.toMatchObject({
      name: 'PdfParseError',
      code: 'mineru-not-configured',
    } as Partial<PdfParseError>)
  })

  it('falls back to local when mineru is not ready but pages exist', async () => {
    const p = page([{ text: '有文字的页面存在。', x0: 50, y: 800 }])
    const out = await parsePdfDocument({
      backend: 'mineru',
      pages: [p],
      bytes: new Uint8Array([1, 2]),
      mineru: { baseUrl: 'http://127.0.0.1:9000', token: 't' },
    })
    expect(out.pages[0].blocks).toHaveLength(1)
  })

  it('throws local-needs-pages when the local backend gets nothing', async () => {
    await expect(parsePdfDocument({ pages: [] })).rejects.toBeInstanceOf(PdfParseError)
  })

  it('parsePagesLocal keeps page order', () => {
    const a = page([{ text: '第一页。', x0: 50, y: 800 }])
    const b = page([{ text: '第二页。', x0: 50, y: 800 }])
    b.page = 2
    const out = parsePagesLocal([a, b])
    expect(out.pages.map((p) => p.page)).toEqual([1, 2])
  })
})
