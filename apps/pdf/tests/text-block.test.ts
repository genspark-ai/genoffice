import { describe, expect, it } from 'vitest'
import type { PageEntry } from '../src/renderer/search'
import { groupPageBlocks, reflowOverflows } from '../src/renderer/text-block'

interface Frag {
  t: string
  x: number
  y: number
  w: number
  h: number
  rot?: boolean
  font?: string
}

const page = (frags: Frag[]): PageEntry => {
  let text = ''
  const items = frags.map((f) => {
    const start = text.length
    text += f.t
    return {
      start,
      end: text.length,
      x: f.x,
      y: f.y,
      w: f.w,
      h: f.h,
      ...(f.rot ? { rot: true as const } : {}),
      ...(f.font ? { font: f.font } : {}),
    }
  })
  return { text, lower: text.toLowerCase(), items }
}

/** One 200pt-wide body line at the given baseline */
const bodyLine = (t: string, y: number, x = 50): Frag => ({ t, x, y, w: 200, h: 12 })

describe('groupPageBlocks', () => {
  it('returns nothing for empty or whitespace-only pages', () => {
    expect(groupPageBlocks(page([]))).toEqual([])
    expect(groupPageBlocks(page([{ t: '   ', x: 50, y: 700, w: 20, h: 12 }]))).toEqual([])
  })

  it('merges consecutive lines into one paragraph', () => {
    const blocks = groupPageBlocks(
      page([
        bodyLine('First line', 700),
        bodyLine('second line', 686),
        { t: 'third.', x: 50, y: 672, w: 40, h: 12 },
      ]),
    )
    expect(blocks).toHaveLength(1)
    const b = blocks[0]!
    expect(b.align).toBe('left')
    expect(b.lines.map((l) => l.text)).toEqual(['First line', 'second line', 'third.'])
    expect(b.breaks).toBeUndefined()
    expect(b.lineHeight).toBe(14)
    expect(b.fontSize).toBe(12)
    expect(b.rect[0]).toBe(50)
    expect(b.rect[1]).toBeCloseTo(669.6) // last baseline 672 minus 0.2× descent allowance
    expect(b.rect[2]).toBe(250)
    expect(b.rect[3]).toBe(712)
  })

  it('breaks paragraphs at vertical gaps beyond 1.5× the leading inside one box', () => {
    const blocks = groupPageBlocks(
      page([
        bodyLine('para one a', 700),
        { t: 'para one b', x: 50, y: 686, w: 120, h: 12 },
        bodyLine('para two a', 640),
        { t: 'para two b', x: 50, y: 626, w: 150, h: 12 },
      ]),
    )
    expect(blocks.map((b) => b.lines.length)).toEqual([4])
    expect(blocks[0]!.breaks).toEqual([2])
    expect(blocks[0]!.lineHeight).toBe(14)
  })

  it('keeps a heading out of the body paragraph (font-size mismatch)', () => {
    const blocks = groupPageBlocks(
      page([
        { t: 'Heading', x: 50, y: 716, w: 120, h: 18 },
        bodyLine('body one', 700),
        { t: 'body two', x: 50, y: 686, w: 120, h: 12 },
      ]),
    )
    expect(blocks).toHaveLength(2)
    expect(blocks.find((b) => b.lines.length === 1)!.lines[0]!.text).toBe('Heading')
  })

  it('keeps interleaved columns apart (gutter split + per-column attachment)', () => {
    const blocks = groupPageBlocks(
      page([
        { t: 'left one', x: 50, y: 700, w: 200, h: 12 },
        { t: 'right one', x: 300, y: 700, w: 200, h: 12 },
        { t: 'left two', x: 50, y: 686, w: 180, h: 12 },
        { t: 'right two', x: 300, y: 686, w: 170, h: 12 },
      ]),
    )
    expect(blocks).toHaveLength(2)
    const texts = blocks.map((b) => b.lines.map((l) => l.text))
    expect(texts).toContainEqual(['left one', 'left two'])
    expect(texts).toContainEqual(['right one', 'right two'])
  })

  it('merges CJK body text with generous (2×) leading', () => {
    const blocks = groupPageBlocks(
      page([
        {
          t: '\u7531\u4e00\u767e\u591a\u5ea7\u5c0f\u5c9b\u4e0e\u6865\u6881\u7f16\u7ec7\u800c\u6210',
          x: 50,
          y: 700,
          w: 140,
          h: 10,
        },
        {
          t: '\u6ca1\u6709\u8f66\u9a6c\u53ea\u6709\u8d21\u591a\u62c9\u60a0\u60a0\u5212\u8fc7',
          x: 50,
          y: 680,
          w: 130,
          h: 10,
        },
        {
          t: '\u5a01\u5c3c\u65af\u628a\u6162\u5199\u8fdb\u4e86\u5b83\u7684\u5730\u56fe\u91cc',
          x: 50,
          y: 660,
          w: 130,
          h: 10,
        },
      ]),
    )
    expect(blocks).toHaveLength(1)
    expect(blocks[0]!.lineHeight).toBe(20)
  })

  it('breaks off a stray same-size line glued by the generous bootstrap', () => {
    // A standalone line 22pt above a paragraph whose own leading is 12pt:
    // bootstrap merges it, the outlier pass must make it its own paragraph
    const blocks = groupPageBlocks(
      page([
        { t: 'standalone lead-in', x: 50, y: 700, w: 200, h: 10 },
        { t: 'body line one here', x: 50, y: 678, w: 200, h: 10 },
        { t: 'body line two here', x: 50, y: 666, w: 200, h: 10 },
        { t: 'body line three xx', x: 50, y: 654, w: 150, h: 10 },
      ]),
    )
    expect(blocks.map((b) => b.lines.length)).toEqual([4])
    expect(blocks[0]!.breaks).toEqual([1])
    expect(blocks[0]!.lineHeight).toBe(12)
  })

  it('breaks off a stray line glued onto a two-line paragraph (two leads)', () => {
    // Leads are [22, 12]: a plain median would pick the stray 22 itself and approve
    // it — the lower median (12) must expose it as an outlier
    const blocks = groupPageBlocks(
      page([
        { t: 'standalone lead-in', x: 50, y: 700, w: 200, h: 10 },
        { t: 'body line one here', x: 50, y: 678, w: 200, h: 10 },
        { t: 'body line two here', x: 50, y: 666, w: 150, h: 10 },
      ]),
    )
    expect(blocks.map((b) => b.lines.length)).toEqual([3])
    expect(blocks[0]!.breaks).toEqual([1])
  })

  it('breaks a two-line group whose lone gap exceeds any designed leading', () => {
    // Gap 24pt on a 10pt face: within the 2.5× bootstrap but beyond the ~2× cap of
    // real body leading, so this is two paragraphs of one box, not one paragraph
    const blocks = groupPageBlocks(
      page([
        { t: 'stray title line', x: 50, y: 700, w: 200, h: 10 },
        { t: 'first body line', x: 50, y: 676, w: 150, h: 10 },
      ]),
    )
    expect(blocks.map((b) => b.lines.length)).toEqual([2])
    expect(blocks[0]!.breaks).toEqual([1])
  })

  it('keeps a two-line CJK paragraph with designed 2× leading together', () => {
    const blocks = groupPageBlocks(
      page([
        {
          t: '\u7531\u4e00\u767e\u591a\u5ea7\u5c0f\u5c9b\u4e0e\u6865\u6881\u7f16\u7ec7\u800c\u6210',
          x: 50,
          y: 700,
          w: 140,
          h: 10,
        },
        {
          t: '\u6ca1\u6709\u8f66\u9a6c\u53ea\u6709\u8d21\u591a\u62c9\u60a0\u60a0\u5212\u8fc7',
          x: 50,
          y: 680,
          w: 130,
          h: 10,
        },
      ]),
    )
    expect(blocks).toHaveLength(1)
    expect(blocks[0]!.lines).toHaveLength(2)
    expect(blocks[0]!.breaks).toBeUndefined()
  })

  it('breaks adjacent labeled paragraphs at a paragraph-final short line', () => {
    // Footer-box style: two labeled paragraphs, same leading and font size; the
    // first ends in a line far shorter than the shared extent, so the next line
    // starts a new paragraph even though leading alone cannot tell them apart
    const blocks = groupPageBlocks(
      page([
        {
          t: '\u6570\u636e\u6765\u6e90\uff1a\u5e74\u62a5\u53ca\u5b63\u5ea6\u4e1a\u7ee9\u516c\u544a\u62ab\u9732\u6587\u4ef6',
          x: 50,
          y: 700,
          w: 400,
          h: 10,
        },
        {
          t: '\u516c\u5f00\u5e02\u573a\u884c\u60c5\u6570\u636e\u3002',
          x: 50,
          y: 681,
          w: 90,
          h: 10,
        },
        {
          t: '\u514d\u8d23\u58f0\u660e\uff1a\u672c\u62a5\u544a\u4ec5\u4f9b\u7814\u7a76\u53c2\u8003\u4e0d\u6784\u6210\u6295\u8d44\u5efa\u8bae',
          x: 50,
          y: 662,
          w: 400,
          h: 10,
        },
      ]),
    )
    expect(blocks.map((b) => b.lines.length)).toEqual([3])
    expect(blocks[0]!.breaks).toEqual([2])
  })

  it('keeps a ragged wrap that the next word explains (no paragraph-end split)', () => {
    // Line 1 ends 60pt short, but the next line starts with a 10-char word
    // (~72pt at 12pt): the wrap is forced, not a paragraph boundary
    const blocks = groupPageBlocks(
      page([
        { t: 'ragged text before a', x: 50, y: 700, w: 160, h: 12 },
        { t: 'wideworddd continues here', x: 50, y: 686, w: 220, h: 12 },
        { t: 'and ends.', x: 50, y: 672, w: 70, h: 12 },
      ]),
    )
    expect(blocks).toHaveLength(1)
  })

  it('tolerates a first-line indent', () => {
    const blocks = groupPageBlocks(
      page([{ t: 'indented', x: 62, y: 700, w: 188, h: 12 }, bodyLine('flush left line', 686)]),
    )
    expect(blocks).toHaveLength(1)
  })

  it('merges per-glyph CJK runs into one line without synthesized spaces', () => {
    const glyphs: Frag[] = Array.from({ length: 6 }, (_, i) => ({
      t: String.fromCharCode(0x4e00 + i),
      x: 50 + i * 12,
      y: 700,
      w: 12,
      h: 12,
    }))
    const blocks = groupPageBlocks(
      page([...glyphs, { t: '\u7b2c\u4e8c\u884c\u7b2c', x: 50, y: 686, w: 48, h: 12 }]),
    )
    expect(blocks).toHaveLength(1)
    expect(blocks[0]!.lines[0]!.text).toBe('\u4e00\u4e01\u4e02\u4e03\u4e04\u4e05')
  })

  it('synthesizes a space at visible gaps between runs on one baseline', () => {
    const blocks = groupPageBlocks(
      page([
        { t: 'Hello', x: 50, y: 700, w: 40, h: 12 },
        { t: 'world', x: 95, y: 700, w: 40, h: 12 },
      ]),
    )
    expect(blocks[0]!.lines[0]!.text).toBe('Hello world')
  })

  it('ignores rotated runs', () => {
    const blocks = groupPageBlocks(
      page([bodyLine('normal', 700), { t: 'rotated', x: 400, y: 400, w: 60, h: 12, rot: true }]),
    )
    expect(blocks).toHaveLength(1)
    expect(blocks[0]!.lines[0]!.text).toBe('normal')
  })

  it('detects centered blocks by their common midline', () => {
    const blocks = groupPageBlocks(
      page([
        { t: 'a centered heading', x: 100, y: 700, w: 100, h: 12 },
        { t: 'short', x: 125, y: 686, w: 50, h: 12 },
        { t: 'medium line here', x: 110, y: 672, w: 80, h: 12 },
      ]),
    )
    expect(blocks).toHaveLength(1)
    expect(blocks[0]!.align).toBe('center')
  })

  it('detects right-aligned blocks by their common right edge', () => {
    const blocks = groupPageBlocks(
      page([
        { t: 'flush to the right edge', x: 150, y: 700, w: 100, h: 12 },
        { t: 'short one', x: 200, y: 686, w: 50, h: 12 },
        { t: 'medium right', x: 170, y: 672, w: 80, h: 12 },
      ]),
    )
    expect(blocks).toHaveLength(1)
    expect(blocks[0]!.align).toBe('right')
  })

  it('detects centered lines of similar width (shared left edge must not win)', () => {
    // All left edges agree within the tolerance, but the centers agree better:
    // a common multi-line centered heading, not a left-aligned paragraph
    const blocks = groupPageBlocks(
      page([
        { t: 'centered heading one', x: 100, y: 700, w: 100, h: 12 },
        { t: 'centered heading 2', x: 104, y: 686, w: 92, h: 12 },
        { t: 'centered heading iii', x: 102, y: 672, w: 96, h: 12 },
      ]),
    )
    expect(blocks).toHaveLength(1)
    expect(blocks[0]!.align).toBe('center')
  })

  it('detects right-aligned lines of similar width (shared left edge must not win)', () => {
    const blocks = groupPageBlocks(
      page([
        { t: 'right aligned line', x: 150, y: 700, w: 100, h: 12 },
        { t: 'right aligned 2', x: 154, y: 686, w: 96, h: 12 },
        { t: 'right aligned iii', x: 152, y: 672, w: 98, h: 12 },
      ]),
    )
    expect(blocks).toHaveLength(1)
    expect(blocks[0]!.align).toBe('right')
  })

  it('detects a two-line centered block whose last line is longest', () => {
    const blocks = groupPageBlocks(
      page([
        { t: 'short title', x: 125, y: 700, w: 50, h: 12 },
        { t: 'a longer centered second line', x: 100, y: 686, w: 100, h: 12 },
      ]),
    )
    expect(blocks).toHaveLength(1)
    expect(blocks[0]!.align).toBe('center')
  })

  it('detects a two-line right-aligned block', () => {
    const blocks = groupPageBlocks(
      page([
        { t: 'flush right longer', x: 150, y: 700, w: 100, h: 12 },
        { t: 'short', x: 200, y: 686, w: 50, h: 12 },
      ]),
    )
    expect(blocks).toHaveLength(1)
    expect(blocks[0]!.align).toBe('right')
  })

  it('keeps a two-line indented paragraph left-aligned', () => {
    const blocks = groupPageBlocks(
      page([
        { t: 'indented first line xx', x: 62, y: 700, w: 188, h: 12 },
        { t: 'flush second line yyyy', x: 50, y: 686, w: 200, h: 12 },
      ]),
    )
    expect(blocks).toHaveLength(1)
    expect(blocks[0]!.align).toBe('left')
  })

  it('keeps a hanging-indent paragraph left-aligned', () => {
    // First line flush, body lines inset one em, right edges flush: bibliography style
    const blocks = groupPageBlocks(
      page([
        { t: 'Author, A. (2026). The', x: 50, y: 700, w: 200, h: 12 },
        { t: 'title of the work meq', x: 62, y: 686, w: 188, h: 12 },
        { t: 'publisher, place.', x: 62, y: 672, w: 140, h: 12 },
      ]),
    )
    expect(blocks).toHaveLength(1)
    expect(blocks[0]!.align).toBe('left')
  })

  it('keeps a two-line hanging indent left-aligned', () => {
    const blocks = groupPageBlocks(
      page([
        { t: 'Author, B. (2026). Any', x: 50, y: 700, w: 200, h: 12 },
        { t: 'inset second line meq', x: 62, y: 686, w: 188, h: 12 },
      ]),
    )
    expect(blocks).toHaveLength(1)
    expect(blocks[0]!.align).toBe('left')
  })

  it('single-line blocks carry no alignment evidence', () => {
    const blocks = groupPageBlocks(page([bodyLine('just one line', 700)]))
    expect(blocks[0]!.align).toBe('left')
  })

  it('does not bridge blocks whose font sizes drift within one line (dominant size wins)', () => {
    const blocks = groupPageBlocks(
      page([
        { t: 'mostly twelve ', x: 50, y: 700, w: 180, h: 12 },
        { t: 'X', x: 232, y: 700, w: 18, h: 18 },
        { t: 'next line of the para', x: 50, y: 686, w: 150, h: 12 },
      ]),
    )
    expect(blocks).toHaveLength(1)
    expect(blocks[0]!.fontSize).toBe(12)
  })
})

describe('groupPageBlocks: lines a wrap cannot explain', () => {
  const lineCounts = (frags: Frag[]) => groupPageBlocks(page(frags)).map((b) => b.lines.length)
  const breaks = (frags: Frag[]) => groupPageBlocks(page(frags)).map((b) => b.breaks ?? [])

  it('starts a new paragraph at an indented line after a nearly full one', () => {
    expect(
      breaks([
        { t: 'first paragraph opens here', x: 50, y: 700, w: 300, h: 12 },
        { t: 'and ends close to the margin.', x: 50, y: 686, w: 290, h: 12 },
        { t: 'Second paragraph, indented', x: 70, y: 672, w: 280, h: 12 },
        { t: 'continues flush left', x: 50, y: 658, w: 300, h: 12 },
      ]),
    ).toEqual([[2]])
  })

  it('breaks list items apart even when their widths nearly match', () => {
    expect(
      breaks([
        { t: '• Install the package first', x: 50, y: 700, w: 160, h: 12 },
        { t: '• Run the setup script', x: 50, y: 686, w: 140, h: 12 },
        { t: '• Done', x: 50, y: 672, w: 40, h: 12 },
      ]),
    ).toEqual([[1, 2]])
    expect(
      breaks([
        { t: '1. Install the package first', x: 50, y: 700, w: 160, h: 12 },
        { t: '2. Run the setup script now', x: 50, y: 686, w: 150, h: 12 },
      ]),
    ).toEqual([[1]])
    expect(
      breaks([
        {
          t: '1\u3001\u5b89\u88c5\u8f6f\u4ef6\u5305\u5e76\u68c0\u67e5\u7248\u672c',
          x: 50,
          y: 700,
          w: 160,
          h: 12,
        },
        {
          t: '2\u3001\u8fd0\u884c\u5b89\u88c5\u811a\u672c\u5b8c\u6210\u914d\u7f6e',
          x: 50,
          y: 686,
          w: 150,
          h: 12,
        },
      ]),
    ).toEqual([[1]])
  })

  it('keeps a wrapped list item together with its hanging continuation', () => {
    expect(
      breaks([
        { t: '• First item that wraps onto', x: 50, y: 700, w: 200, h: 12 },
        { t: 'a second line here', x: 62, y: 686, w: 190, h: 12 },
        { t: '• Second item that also wraps', x: 50, y: 672, w: 200, h: 12 },
        { t: 'onto another line', x: 62, y: 658, w: 120, h: 12 },
      ]),
    ).toEqual([[2]])
  })

  it('breaks a same-size heading in another font off the line below', () => {
    expect(
      breaks([
        { t: 'Results and discussion', x: 50, y: 700, w: 150, h: 12, font: 'bold' },
        {
          t: 'The measured values confirm the model',
          x: 50,
          y: 686,
          w: 250,
          h: 12,
          font: 'regular',
        },
        { t: 'across every run.', x: 50, y: 672, w: 110, h: 12, font: 'regular' },
      ]),
    ).toEqual([[1]])
  })

  it('keeps a paragraph whole when its full first line is mostly a bold lead-in', () => {
    expect(
      lineCounts([
        {
          t: 'Important notice regarding your account – the',
          x: 50,
          y: 700,
          w: 250,
          h: 12,
          font: 'bold',
        },
        {
          t: 'terms change on 1 March for every customer',
          x: 50,
          y: 686,
          w: 248,
          h: 12,
          font: 'regular',
        },
        { t: 'who signed before 2024.', x: 50, y: 672, w: 140, h: 12, font: 'regular' },
      ]),
    ).toEqual([3])
  })

  it('breaks at paragraph spacing of a third of the leading', () => {
    expect(
      breaks([
        bodyLine('Results and discussion of the study', 700),
        bodyLine('body one', 680),
        bodyLine('body two', 666),
        { t: 'body three', x: 50, y: 652, w: 150, h: 12 },
      ]),
    ).toEqual([[1]])
    expect(
      breaks([
        bodyLine('para one a', 700),
        { t: 'para one b', x: 50, y: 686, w: 195, h: 12 },
        bodyLine('para two a', 666),
        { t: 'para two b', x: 50, y: 652, w: 150, h: 12 },
      ]),
    ).toEqual([[2]])
  })

  it('keeps lines that start at unrelated offsets apart', () => {
    expect(
      lineCounts([
        { t: 'Name: John Smith', x: 50, y: 700, w: 120, h: 12 },
        { t: 'Department of Physics', x: 90, y: 686, w: 130, h: 12 },
        { t: 'University', x: 130, y: 672, w: 70, h: 12 },
      ]),
    ).toEqual([1, 1, 1])
  })

  it('still reads an indented, unevenly led paragraph with a year at a line start as one', () => {
    expect(
      lineCounts([
        { t: 'Indented opening line of a', x: 62, y: 700, w: 238, h: 12, font: 'regular' },
        { t: 'paragraph whose figures date from', x: 50, y: 686, w: 250, h: 12, font: 'regular' },
        {
          t: '2019. A tall inline formula pushes',
          x: 50,
          y: 671.5,
          w: 248,
          h: 12,
          font: 'regular',
        },
        { t: 'this line a little lower.', x: 50, y: 657.5, w: 140, h: 12, font: 'regular' },
      ]),
    ).toEqual([4])
  })
})

describe('groupPageBlocks: boxes of stacked paragraphs', () => {
  const boxes = (frags: Frag[], rules?: [number, number, number, number][]) =>
    groupPageBlocks(page(frags), rules).map((b) => ({
      texts: b.lines.map((l) => l.text),
      breaks: b.breaks ?? [],
    }))
  /** One 10pt line at x 50 */
  const line10 = (t: string, y: number, w: number): Frag => ({ t, x: 50, y, w, h: 10 })

  it('stacks lines of varied widths on one left edge into one box', () => {
    const got = boxes([
      line10('Short', 700, 30),
      line10('A somewhat longer line', 686, 120),
      line10('Mid line', 672, 50),
      line10('Tail', 658, 25),
    ])
    expect(got).toHaveLength(1)
    expect(got[0]!.texts).toHaveLength(4)
  })

  it('reads a stack whose lines all share one width as a table column', () => {
    expect(
      boxes([line10('10.00', 700, 30), line10('20.00', 686, 30.4), line10('30.00', 672, 29.8)]),
    ).toHaveLength(3)
  })

  it('keeps a paragraph wrapped full to its measure as one box (justified, CJK)', () => {
    // Every line spans the column, the last one too: equal widths, but prose-wide
    const got = boxes([
      line10('The quick brown fox jumps over the lazy dog and', 700, 250),
      line10('then keeps running across the wide green field', 686, 250),
      line10('until the evening comes and the sun goes down.', 672, 250),
    ])
    expect(got).toHaveLength(1)
    expect(got[0]!.texts).toHaveLength(3)
  })

  it('keeps a wrapped list item whole among one-line items', () => {
    // Items: [200 + 80], [120], [200 + 90], [110] — most lines end short, yet a
    // full-measure line still wraps onto its continuation
    const got = boxes([
      line10('First item runs the full measure and', 700, 200),
      line10('wraps here', 686, 80),
      line10('Second item short', 672, 120),
      line10('Third item also runs the full measure', 658, 200),
      line10('and wraps', 644, 90),
      line10('Fourth item', 630, 110),
    ])
    expect(got).toEqual([
      {
        texts: [
          'First item runs the full measure and',
          'wraps here',
          'Second item short',
          'Third item also runs the full measure',
          'and wraps',
          'Fourth item',
        ],
        breaks: [2, 3, 5],
      },
    ])
  })

  it('keeps two cell columns one above the other apart, cell by cell', () => {
    // Each run shares one width, the two runs differ: still cells, never one box
    const got = boxes([
      line10('K value 1', 700, 40.6),
      line10('K value 2', 686, 40.6),
      line10('K value 3', 672, 40.6),
      line10('L value 1', 627, 38.9),
      line10('L value 2', 613, 38.9),
      line10('L value 3', 599, 38.9),
    ])
    expect(got).toHaveLength(6)
  })

  it('keeps a stack where only some widths match as one box', () => {
    const got = boxes([
      line10('Subtotal', 700, 71.7),
      line10('Discount', 686, 68.9),
      line10('Shipping', 672, 68.9),
    ])
    expect(got).toHaveLength(1)
    expect(got[0]!.texts).toHaveLength(3)
  })

  it('joins stacked lines up to 5 font sizes apart and splits beyond', () => {
    expect(boxes([line10('Upper line', 700, 60), line10('Lower', 650, 30)])).toEqual([
      { texts: ['Upper line', 'Lower'], breaks: [1] },
    ])
    expect(boxes([line10('Upper line', 700, 60), line10('Lower', 648, 30)])).toHaveLength(2)
    expect(boxes([line10('Upper line', 700, 60), line10('Lower', 640, 30)])).toHaveLength(2)
  })

  it('splits at a horizontal rule between two lines, not at one beside them', () => {
    const frags = [line10('Above the rule', 700, 80), line10('Below', 670, 30)]
    expect(boxes(frags, [[40, 689, 300, 689]])).toHaveLength(2)
    expect(boxes(frags, [[400, 689, 500, 689]])).toHaveLength(1)
    // A vertical rule is no separator
    expect(boxes(frags, [[100, 660, 100, 720]])).toHaveLength(1)
  })

  it('gives label and value columns on shared baselines a box each, in any order', () => {
    const labels = [
      line10('Invoice number', 700, 70),
      line10('Date of issue', 686, 60),
      line10('Date due', 672, 40),
    ]
    const values: Frag[] = [
      { t: 'INV-0042', x: 160, y: 700, w: 45, h: 10 },
      { t: 'May 1, 2026', x: 160, y: 686, w: 55, h: 10 },
      { t: 'June 1, 2026', x: 160, y: 672, w: 58, h: 10 },
    ]
    const expected = [
      { texts: ['Invoice number', 'Date of issue', 'Date due'] },
      { texts: ['INV-0042', 'May 1, 2026', 'June 1, 2026'] },
    ]
    const byColumn = boxes([...labels, ...values])
    const interleaved = boxes(labels.flatMap((l, i) => [l, values[i]!]))
    for (const got of [byColumn, interleaved]) {
      expect(got.map((b) => ({ texts: b.texts }))).toEqual(expect.arrayContaining(expected))
      expect(got).toHaveLength(2)
    }
  })

  it('reads an address block as one box with a break before every line', () => {
    // 9pt Helvetica widths at 13.5pt leading; the email alone sets the right edge
    const rows: [string, number][] = [
      ['Bill to', 22],
      ['Fulan', 22.5],
      ['Bandung', 36],
      ['Jl. Bandung', 47.5],
      ['West Java 40286', 69.5],
      ['Indonesia', 39],
      ['mail@example.co.id', 104.7],
    ]
    const blocks = groupPageBlocks(
      page(rows.map(([t, w], i) => ({ t, x: 50, y: 700 - i * 13.5, w, h: 9 }))),
    )
    expect(blocks).toHaveLength(1)
    expect(blocks[0]!.lines).toHaveLength(7)
    expect(blocks[0]!.breaks).toEqual([1, 2, 3, 4, 5, 6])
    expect(blocks[0]!.lineHeight).toBe(13.5)
    expect(blocks[0]!.align).toBe('left')
  })

  it('reads three lines of prose as one paragraph', () => {
    expect(
      boxes([
        bodyLine('The quick brown fox jumps over', 700),
        { t: 'the lazy dog and keeps running', x: 50, y: 686, w: 198, h: 12 },
        { t: 'into the woods.', x: 50, y: 672, w: 90, h: 12 },
      ]),
    ).toEqual([
      {
        texts: [
          'The quick brown fox jumps over',
          'the lazy dog and keeps running',
          'into the woods.',
        ],
        breaks: [],
      },
    ])
  })

  it('keeps lines of different font sizes in separate boxes', () => {
    const got = boxes([
      { t: 'Heading', x: 50, y: 730, w: 90, h: 18 },
      line10('Body text under the heading', 708, 140),
      line10('and its second line', 694, 100),
    ])
    expect(got).toEqual([
      { texts: ['Heading'], breaks: [] },
      { texts: ['Body text under the heading', 'and its second line'], breaks: [] },
    ])
  })

  it('does not stack a paragraph over a line of another box between them', () => {
    // A 14pt line between two 10pt paragraphs keeps them apart even though
    // they share a left edge and sit within the stacking gap
    expect(
      boxes([
        line10('First paragraph', 700, 80),
        { t: 'Sub heading', x: 50, y: 680, w: 90, h: 14 },
        line10('Second paragraph', 660, 85),
      ]),
    ).toHaveLength(3)
  })
})

describe('reflowOverflows', () => {
  // Two-line block: baselines 700 and 686 (leading 14, font 12), bottom edge at
  // 686 - 12*0.2 = 683.6 — matches how buildLine derives block rects
  const blk = { leftPt: 50, firstBaseline: 700, widthPt: 200, bottomPt: 683.6 }
  const self: [number, number, number, number] = [50, 683.6, 250, 712]
  const below = { rect: [50, 655.6, 250, 684] as [number, number, number, number] }

  it('accepts a reflow that keeps or shrinks the original line count', () => {
    expect(reflowOverflows(blk, 2, 14, 12, [below], self)).toBe(false)
    expect(reflowOverflows(blk, 1, 14, 12, [below], self)).toBe(false)
  })

  it('rejects an extra line when another block sits below', () => {
    expect(reflowOverflows(blk, 3, 14, 12, [below], self)).toBe(true)
  })

  it('allows an extra line over empty space', () => {
    const farBelow = { rect: [50, 500, 250, 530] as [number, number, number, number] }
    expect(reflowOverflows(blk, 3, 14, 12, [farBelow], self)).toBe(false)
  })

  it('ignores the edited block itself when scanning the overflow band', () => {
    expect(reflowOverflows(blk, 3, 14, 12, [{ rect: self }], self)).toBe(false)
  })

  it('fails closed when the page geometry is unknown', () => {
    expect(reflowOverflows(blk, 3, 14, 12, undefined, self)).toBe(true)
  })

  it('rejects a font-size increase that pushes the last line onto content below', () => {
    // Same 2 lines but size 18 → leading 21: last baseline 679 < bottom 683.6
    expect(reflowOverflows(blk, 2, 21, 18, [below], self)).toBe(true)
  })

  it('measures from the last per-line baseline when the reflow carries them', () => {
    // 2 lines, but the second paragraph opens 30pt down: its baseline 670 is the bottom
    expect(reflowOverflows(blk, 2, 14, 12, [below], self, [700, 670])).toBe(true)
    // paragraphs pulled together stay inside the block
    expect(reflowOverflows(blk, 3, 14, 12, [below], self, [700, 692, 684])).toBe(false)
  })

  it('does not read a side-by-side column as occupied space', () => {
    const rightColumn = { rect: [300, 600, 500, 712] as [number, number, number, number] }
    expect(reflowOverflows(blk, 3, 14, 12, [rightColumn], self)).toBe(false)
  })
})
