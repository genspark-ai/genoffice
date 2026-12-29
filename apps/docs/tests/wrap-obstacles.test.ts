import { describe, expect, it } from 'vitest'
import {
  anchoredInside,
  bandGapRows,
  bandSpans,
  blockBefore,
  blockedRows,
  columnSpanRect,
  contentSig,
  firstWord,
  floatStacks,
  measureAtFullWidth,
  pageBoxObstacles,
  pageBoxObstaclesSig,
  pictureFromTop,
  placeLine,
  reachLines,
  reachSpan,
  strayFullHeight,
  strayPlacement,
  strayWrite,
  type FloatBox,
  type ObstacleRect,
} from '../src/renderer/editor/wrap-obstacles'
import { computeSectionedSlicesF2, type BlockBox } from '../src/renderer/pagination'

// column 0..624 px (468pt), 200pt picture = 266.7 px, 9pt clearance = 12 px
const COL = 624
const LINE = 17.9
const box = (left: number, width: number, top: number, height: number): ObstacleRect => ({
  left: left - 12,
  right: left + width + 12,
  top,
  bottom: top + height,
})

describe('placeLine (Word probe 2026-10-13)', () => {
  it('keeps a line that crosses no rectangle at full width', () => {
    expect(placeLine([box(0, 266.7, 100, 133)], 0, LINE, 0, COL, 120)).toEqual({
      top: 0,
      left: 0,
      right: COL,
    })
  })

  it('takes the widest gap that holds the first word; any overlap counts', () => {
    // picture at the column left, line overlapping it by 2 px: text goes right of it
    const p = placeLine([box(0, 266.7, 50, 133)], 50 - LINE + 2, LINE, 0, COL, 120)
    expect(p.top).toBeCloseTo(50 - LINE + 2)
    expect(p.left).toBeCloseTo(266.7 + 12)
    expect(p.right).toBe(COL)
  })

  it('a 40pt gap holds a 25pt word but not a 90pt one', () => {
    const rects = [box(COL - 53.3 - 266.7 - 12, 266.7, 20, 133)]
    const short = placeLine(rects, 20, LINE, 0, COL, 33)
    expect(short.top).toBe(20)
    expect(short.left).toBe(0)
    const long = placeLine(rects, 20, LINE, 0, COL, 120)
    expect(long.top).toBe(20)
    expect(long.left).toBe(0)
    expect(long.right).toBeCloseTo(COL - 53.3 - 266.7 - 24)
  })

  it('a blocked line lands at the blocking rectangle bottom, not on the line grid', () => {
    const wide = { left: -12, right: COL + 12, top: 272, bottom: 332 }
    const p = placeLine([wide], 260, LINE, 0, COL, 60)
    expect(p).toEqual({ top: 332, left: 0, right: COL })
  })

  it('steps past a second row when the first row bottom is still blocked', () => {
    const rects = [
      box(0, 200, 0, 300),
      box(230, 200, 0, 300),
      box(460, 200, 0, 280),
      box(0, 200, 310, 300),
      box(230, 200, 330, 300),
    ]
    // first row leaves 6 px slivers: the heading drops to the end of the
    // shortest first-row box (280) and finds the 150 px gap right of the second row
    const p = placeLine(rects, 10, LINE, 0, COL, 140)
    expect(p.top).toBe(280)
    expect(p.left).toBeCloseTo(430 + 12)
    expect(p.right).toBe(COL)
  })

  it('no line, empty or not, goes into a side gap under 0.25in (probe 2026-11-26)', () => {
    // 17.7pt left of the column end: Word refused "is" and pushed empty paragraphs below
    const sliver = [{ left: -12, right: COL - 23.6, top: 0, bottom: 100 }]
    expect(placeLine(sliver, 0, LINE, 0, COL, 10)).toEqual({ top: 100, left: 0, right: COL })
    expect(placeLine(sliver, 0, LINE, 0, COL, 0)).toEqual({ top: 100, left: 0, right: COL })
    // 24pt: taken
    const gap = [{ left: -12, right: COL - 32, top: 0, bottom: 100 }]
    expect(placeLine(gap, 0, LINE, 0, COL, 10)).toEqual({ top: 0, left: COL - 32, right: COL })
    expect(placeLine(gap, 0, LINE, 0, COL, 0)).toEqual({ top: 0, left: COL - 32, right: COL })
  })

  it('an empty line fits any gap wider than a pixel', () => {
    const rects = [box(0, 300, 0, 100), box(360, 264, 0, 100)]
    const p = placeLine(rects, 0, LINE, 0, COL, 0)
    expect(p.top).toBe(0)
    expect(p.left).toBeCloseTo(312)
    expect(p.right).toBeCloseTo(348)
  })
})

describe('anchor paragraph page turn (Word probe 2026-10-13)', () => {
  const cap = 900
  const geoms = [{ contentHeight: cap, forceBreak: false }]
  const anchor = (top: number, bottom: number, maxH: number): BlockBox => ({
    top,
    height: 20,
    floatKeepWhole: true,
    floatBottom: top + bottom,
    floatMaxH: maxH,
    modernFloatTurn: true,
  })

  it('turns the page when the tallest drawing cannot end at the body bottom', () => {
    const blocks: BlockBox[] = [
      { top: 0, height: 800 },
      anchor(800, 400, 250),
      { top: 820, height: 20 },
    ]
    const slices = computeSectionedSlicesF2(blocks, geoms, 840)
    expect(slices.map((s) => s.start)).toEqual([0, 800])
  })

  it('stays when the drawing fits once pulled up to the body bottom', () => {
    const blocks: BlockBox[] = [
      { top: 0, height: 800 },
      anchor(800, 150, 90),
      { top: 820, height: 20 },
    ]
    expect(computeSectionedSlicesF2(blocks, geoms, 840)).toHaveLength(1)
  })

  it('stays when the drawings end above the body bottom', () => {
    const blocks: BlockBox[] = [
      { top: 0, height: 500 },
      anchor(500, 300, 300),
      { top: 520, height: 20 },
    ]
    expect(computeSectionedSlicesF2(blocks, geoms, 540)).toHaveLength(1)
  })

  it('never turns a page it opens', () => {
    const blocks: BlockBox[] = [anchor(0, 1200, 1200), { top: 20, height: 20 }]
    expect(computeSectionedSlicesF2(blocks, geoms, 40)[0].start).toBe(0)
  })
})

describe('bandGapRows (prod corpus 20261020 sample 026, stat tiles above a title bar)', () => {
  // anchor line 6 px; hairline at 8, five tiles 18..84, title bar 94..127
  const bands: Array<[number, number]> = [
    [8, 9],
    [18, 84],
    [18, 84],
    [18, 84],
    [18, 84],
    [18, 84],
    [94, 127],
  ]

  it('merges overlapping tiles and keeps the rows between the bands', () => {
    expect(bandGapRows(bands, 6)).toEqual([
      [8, 9],
      [18, 84],
      [94, 127],
    ])
  })

  it('a single band hugging the anchor line keeps the union-band route', () => {
    expect(bandGapRows([[0, 60]], 20)).toBeNull()
    expect(bandGapRows([[22, 60]], 20)).toBeNull()
  })

  it('a band starting well below the anchor line leaves a usable row', () => {
    expect(bandGapRows([[40, 60]], 20)).toEqual([[40, 60]])
  })

  it('ignores degenerate intervals', () => {
    expect(
      bandGapRows(
        [
          [10, 10],
          [Number.NaN, 5],
        ],
        6,
      ),
    ).toBeNull()
  })
})

describe('floatStacks (Word probe 2026-11-02, D1-D3)', () => {
  const right = (top: number, bottom: number): FloatBox => ({
    side: 'right',
    left: 390 - 12,
    right: 666 + 12,
    top,
    bottom,
  })
  const left = (top: number, bottom: number): FloatBox => ({
    side: 'left',
    left: -12,
    right: 276 + 12,
    top,
    bottom,
  })

  it('a same-side float overlapping the picture vertically displaces it', () => {
    expect(floatStacks(right(120, 300), [right(0, 172)])).toBe(true)
  })

  it('a same-side float that ended above the picture leaves it alone', () => {
    expect(floatStacks(right(172, 344), [right(0, 172)])).toBe(false)
  })

  it('an opposite float displaces only when the margin boxes meet horizontally', () => {
    expect(floatStacks(right(120, 300), [left(0, 172)])).toBe(false)
    const wide = { ...left(0, 172), right: 400 }
    expect(floatStacks(right(120, 300), [wide])).toBe(true)
  })

  it('no earlier floats: never', () => {
    expect(floatStacks(right(0, 172), [])).toBe(false)
  })
})

describe('firstWord', () => {
  const para = (html: string): HTMLElement => {
    const p = document.createElement('p')
    p.innerHTML = html
    return p
  }
  const text = (p: HTMLElement) =>
    firstWord(p)
      .map((r) => r.toString())
      .join('|')

  it('joins the fragments an inline page gap splits the word into', () => {
    const p = para(
      '<span>Th<div class="page-gap page-gap-inline"><span>37</span></div>ere is</span>',
    )
    expect(text(p)).toBe('Th|ere')
  })

  it('runs across adjacent runs up to the first space and skips text box content', () => {
    expect(
      text(para('<span class="doc-textbox">Box</span> <span>3.</span><span>1  Data</span>')),
    ).toBe('3.|1')
    expect(text(para('<span>One </span><span>two</span>'))).toBe('One')
    expect(firstWord(para('<span> </span>'))).toEqual([])
  })
})

describe('pageBoxObstacles (genoffice#3029, frames placed on the page)', () => {
  const rectOf = (left: number, width: number) => () =>
    ({ left, width, top: 0, height: 0, right: left + width, bottom: 0 }) as DOMRect
  const pm = document.createElement('div')
  pm.style.paddingLeft = '120px'
  pm.style.paddingRight = '120px'
  pm.getBoundingClientRect = rectOf(40, 794)
  document.body.appendChild(pm)
  const boxEl = (data: Record<string, string>, left: number, width: number): HTMLElement => {
    const el = document.createElement('div')
    Object.assign(el.dataset, data)
    el.getBoundingClientRect = rectOf(left, width)
    pm.appendChild(el)
    return el
  }
  const float = (el: HTMLElement, top: number, extra: object = {}) => ({
    el,
    top,
    height: 150,
    anchorTop: 400,
    pinned: false,
    pageRelV: true,
    ...extra,
  })
  type Cuts = Parameters<typeof pageBoxObstacles>[2]
  const cuts = (...boxes: number[][]) => boxes.map((b) => ({ boxes: b })) as unknown as Cuts

  it('a wrapTopAndBottom frame takes the column width at its page rows', () => {
    const el = boxEl({ pageBand: '1' }, 170, 264)
    const out = pageBoxObstacles(pm, 1, cuts([], [0]), [float(el, 778)], 0)
    expect(Array.from(out)).toEqual([
      [1, [{ left: 120, right: 674, top: 378, bottom: 528, band: true, perLine: true }]],
    ])
  })

  it('a side-wrapped frame keeps its own rectangle plus the wrap distances', () => {
    const el = boxEl({ wrapSide: '1', wrapDist: '12 12 4 6' }, 170, 264)
    const out = pageBoxObstacles(pm, 1, cuts([0]), [float(el, 778)], 0)
    expect(out.get(0)).toEqual([{ left: 118, right: 406, top: 374, bottom: 534, perLine: true }])
  })

  it('a page-edge offset comes down by the header push of its page', () => {
    const el = boxEl({ pageBand: '1' }, 170, 264)
    const out = pageBoxObstacles(pm, 1, cuts([0]), [float(el, 778, { pageRelFromPage: true })], 30)
    expect(out.get(0)?.[0].top).toBe(348)
  })

  it('skips boxes in front of text, anchor-relative boxes and columned pages', () => {
    const front = boxEl({ noSpill: '1' }, 170, 264)
    const flow = boxEl({ wrapSide: '1' }, 170, 264)
    const band = boxEl({ pageBand: '1' }, 170, 264)
    const floats = [float(front, 778), float(flow, 778, { pageRelV: false }), float(band, 778)]
    expect(pageBoxObstacles(pm, 1, cuts([0, 1]), floats, 0).size).toBe(0)
    const columned = [{ boxes: [2], regions: [{}] }] as unknown as Cuts
    expect(pageBoxObstacles(pm, 1, columned, floats, 0).size).toBe(0)
  })

  it('the signature changes when a frame moves to another page', () => {
    const el = boxEl({ pageBand: '1' }, 170, 264)
    const sig = (c: Cuts) => pageBoxObstaclesSig(pageBoxObstacles(pm, 1, c, [float(el, 778)], 0))
    expect(sig(cuts([0]))).toBe(sig(cuts([0])))
    expect(sig(cuts([0]))).not.toBe(sig(cuts([], [0])))
    expect(pageBoxObstaclesSig(new Map())).toBe('')
  })
})

describe('bandSpans (a paragraph running into page-placed bands)', () => {
  const band = (top: number, bottom: number): ObstacleRect => ({
    left: 0,
    right: COL,
    top,
    bottom,
    band: true,
  })

  it('takes the bands between the first line and the last', () => {
    expect(bandSpans([band(100, 250)], 20, 180, 18)).toEqual([[100, 250]])
    // above the paragraph, inside its first line, at or below its end
    expect(bandSpans([band(-50, 0), band(10, 60), band(180, 300)], 20, 180, 18)).toEqual([])
  })

  it('merges two rows of frames when no line fits between them', () => {
    expect(bandSpans([band(260, 400), band(100, 250)], 20, 300, 18)).toEqual([[100, 400]])
    expect(bandSpans([band(100, 250), band(270, 400)], 20, 300, 18)).toEqual([
      [100, 250],
      [270, 400],
    ])
  })
})

describe('blockedRows (frames that leave a line no place beside them)', () => {
  const frame = (left: number, right: number, top: number, bottom: number): ObstacleRect => ({
    left,
    right,
    top,
    bottom,
  })

  it('two frames covering the column between them block their row', () => {
    const row = [frame(0, 300, 100, 250), frame(310, COL, 100, 250)]
    expect(blockedRows(row, 0, COL, LINE)).toEqual([{ left: 0, right: COL, top: 100, bottom: 250 }])
  })

  it('a frame that leaves a gap of 0.25in or more blocks nothing', () => {
    expect(blockedRows([frame(0, 300, 100, 250)], 0, COL, LINE)).toEqual([])
  })

  it('a band over the top of a side frame blocks only down to the gap beside the frame', () => {
    const rects = [frame(0, COL, 100, 130), frame(0, 300, 110, 400)]
    expect(blockedRows(rects, 0, COL, LINE)).toEqual([
      { left: 0, right: COL, top: 100, bottom: 130 },
    ])
  })

  it('two rows of frames with a line of room between them are two rows', () => {
    const rects = [frame(0, COL, 100, 250), frame(0, COL, 300, 400)]
    expect(blockedRows(rects, 0, COL, LINE)).toEqual([
      { left: 0, right: COL, top: 100, bottom: 250 },
      { left: 0, right: COL, top: 300, bottom: 400 },
    ])
  })
})

describe('columnSpanRect (genoffice#3320, two tables side by side in one wrapped group)', () => {
  // the left table is 1 px taller than the right one
  const own: ObstacleRect[] = [
    { left: -14, right: 300, top: 150, bottom: 291.6 },
    { left: 306, right: 620, top: 150, bottom: 290.6 },
  ]

  it('covers the column down to the tallest shape', () => {
    expect(columnSpanRect(own, 0, COL)).toEqual([
      { left: -14, right: COL, top: 150, bottom: 291.6 },
    ])
  })

  it('leaves the next line no gap beside the shorter shape', () => {
    const separate = placeLine(own, 291, LINE, 0, COL, 120)
    expect(separate.left).toBeCloseTo(300)
    const joined = placeLine(columnSpanRect(own, 0, COL), 291, LINE, 0, COL, 120)
    expect(joined).toEqual({ top: 291.6, left: 0, right: COL })
  })

  it('keeps a narrow drawing of the same anchor that sits in rows of its own', () => {
    const narrow: ObstacleRect = { left: 400, right: 520, top: 320, bottom: 400 }
    expect(columnSpanRect([...own, narrow], 0, COL)).toEqual([
      { left: -14, right: COL, top: 150, bottom: 291.6 },
      narrow,
    ])
  })

  it('keeps shapes side by side that leave a usable gap', () => {
    const pair: ObstacleRect[] = [
      { left: 0, right: 200, top: 0, bottom: 80 },
      { left: 260, right: COL, top: 0, bottom: 60 },
    ]
    expect(columnSpanRect(pair, 0, COL)).toEqual(pair)
  })

  it('adds nothing for a wrapper with no placed shape', () => {
    expect(columnSpanRect([], 0, COL)).toEqual([])
  })
})

describe('strayPlacement (genoffice#3320, the anchor paragraph wraps around its own drawing)', () => {
  // a picture at the column right, starting one line below the paragraph top
  const pic = box(424, 200, LINE, 80)

  it('narrows the whole paragraph when a later line would run under the drawing', () => {
    expect(strayPlacement([pic], 0, LINE, 3 * LINE, 0, COL, 60)).toEqual({
      top: 0,
      left: 0,
      right: 412,
    })
  })

  it('keeps a paragraph that ends above the drawing at full width', () => {
    expect(strayPlacement([pic], 0, LINE, LINE, 0, COL, 60)).toEqual({
      top: 0,
      left: 0,
      right: COL,
    })
  })

  it('lets the first line decide when no gap holds the whole paragraph', () => {
    const band: ObstacleRect = { left: 0, right: COL, top: 2 * LINE, bottom: 200 }
    expect(strayPlacement([band], 0, LINE, 5 * LINE, 0, COL, 60)).toEqual({
      top: 0,
      left: 0,
      right: COL,
    })
  })

  it('starts below a drawing that leaves the first word no room', () => {
    const wide: ObstacleRect = { left: 0, right: COL - 20, top: 0, bottom: 90 }
    expect(strayPlacement([wide], 0, LINE, 2 * LINE, 0, COL, 60).top).toBe(90)
  })
})

describe('strayWrite (the anchor text shares its top pad with the band layout)', () => {
  it('leaves a top pad it did not write alone when it only narrows the text', () => {
    const w = strayWrite(0, [0, 212], [0, 0], false, false)!
    expect(w.style).toEqual({ 'padding-left': '0.0px', 'padding-right': '212.0px' })
    expect(w.data).toEqual({ obsDrop: undefined, obsSide: '0 0 0 0' })
  })

  it('writes its own drop and takes it back', () => {
    expect(strayWrite(90, [0, 0], [0, 0], false, false)!.style).toEqual({ 'padding-top': '90.0px' })
    expect(strayWrite(0, [0, 0], [0, 0], true, false)!.style).toEqual({ 'padding-top': '' })
  })

  it('puts the side pads back to what the text had', () => {
    expect(strayWrite(0, [0, 0], [28, 0], false, true)!.style).toEqual({
      'padding-left': '28.0px',
      'padding-right': '',
    })
  })

  it('remembers the height the text had at full width, so the narrowed text decides the same', () => {
    const pic = box(424, 200, LINE, 80)
    const low: ObstacleRect = { left: 0, right: 400, top: 4 * LINE, bottom: 200 }
    // three lines at full width; narrowed, the text runs to six and meets the lower drawing
    const first = strayPlacement([pic, low], 0, LINE, 3 * LINE, 0, COL, 60)
    expect(first.right).toBe(412)
    const stored = strayWrite(0, [0, COL - first.right], [0, 0], false, false, [3 * LINE, COL])!
    const [, , fullH, width] = stored.data.obsSide!.split(' ').map(Number)
    expect(width).toBe(COL)
    expect(strayPlacement([pic, low], 0, LINE, fullH, 0, COL, 60)).toEqual(first)
    expect(strayPlacement([pic, low], 0, LINE, 6 * LINE, 0, COL, 60).right).toBe(COL)
  })

  it('only puts the side pads back when asked to reset, never the top pad', () => {
    expect(strayWrite(0, [0, 0], [0, 0], false, true)!.style).toEqual({
      'padding-left': '',
      'padding-right': '',
    })
  })

  it('writes nothing for text nothing touches', () => {
    expect(strayWrite(0, [0, 0], [28, 0], false, false)).toBeNull()
  })
})

describe('strayFullHeight (the wrap is decided in the pass that finds the width changed)', () => {
  const pic = box(424, 200, LINE, 80)
  const never = () => {
    throw new Error('measured')
  }

  it('takes the measured height of text that is not narrowed', () => {
    expect(strayFullHeight(false, [], COL, 2 * LINE, never)).toBe(2 * LINE)
  })

  it('keeps the stored full-width height while the width it was measured at holds', () => {
    expect(strayFullHeight(true, [0, 0, 3 * LINE, COL], COL + 0.4, 6 * LINE, never)).toBe(3 * LINE)
  })

  it('measures at full width again when the width changed, and the same pass wraps the text', () => {
    // narrowed in a wider column; the column is now COL and the text is six narrowed lines
    const stored = [0, 0, 2 * LINE, 800]
    const fullH = strayFullHeight(true, stored, COL, 6 * LINE, () => 3 * LINE)
    expect(fullH).toBe(3 * LINE)
    expect(strayPlacement([pic], 0, LINE, fullH, 0, COL, 60)).toEqual({
      top: 0,
      left: 0,
      right: 412,
    })
  })
})

describe('measureAtFullWidth', () => {
  it('measures with the base side pads and puts the inline pads back', () => {
    const el = document.createElement('div')
    el.style.paddingLeft = '0px'
    el.style.paddingRight = '212px'
    el.style.paddingTop = '10px'
    const seen: string[] = []
    el.getBoundingClientRect = () => {
      seen.push(`${el.style.paddingLeft} ${el.style.paddingRight}`)
      return { height: 70 } as DOMRect
    }
    expect(measureAtFullWidth(el, [28, 0], 2)).toBe(25)
    expect(seen).toEqual(['28px 0px'])
    expect(el.style.paddingLeft).toBe('0px')
    expect(el.style.paddingRight).toBe('212px')
  })
})

describe('reachSpan (a picture drawn above its own paragraph: the lines before it give way)', () => {
  // 11pt single lines; a 150 x 90 px picture stood on end reaches 30 px above its paragraph
  const full = COL / (COL - 325.7)

  it('leaves a paragraph alone that the picture does not come up into', () => {
    expect(reachSpan(0, LINE, 3, full)).toBeNull()
    // a pixel of two measured edges is not a line under the picture
    expect(reachSpan(1, LINE, 3, full)).toBeNull()
    expect(reachSpan(-12, LINE, 3, full)).toBeNull()
  })

  it('counts the lines the picture meets from the last line up', () => {
    expect(reachSpan(30, LINE, 3, full)).toMatchObject({ first: 1, covered: 2 })
    // half a line in counts as that line
    expect(reachSpan(9, LINE, 3, full)).toMatchObject({ first: 2, covered: 1 })
    expect(reachSpan(LINE + 1, LINE, 3, full)).toMatchObject({ first: 2, covered: 1 })
    expect(reachSpan(LINE + 2, LINE, 3, full)).toMatchObject({ first: 1, covered: 2 })
  })

  it('never takes more lines than the paragraph has', () => {
    expect(reachSpan(200, LINE, 3, full)).toMatchObject({ first: 0, covered: 3 })
  })

  it('caps the float at what the covered lines can come to at the width left', () => {
    // two lines at a little under half the width: five lines at most
    expect(reachSpan(30, LINE, 3, full)?.most).toBe(Math.ceil(2 * full) + 1)
    // a stretch under one (no narrowing) still leaves a line of slack
    expect(reachSpan(30, LINE, 3, 0.5)?.most).toBe(3)
  })

  it('skips paragraphs without a line height or lines', () => {
    expect(reachSpan(30, 0, 3, full)).toBeNull()
    expect(reachSpan(30, LINE, 0, full)).toBeNull()
  })
})

describe('reachLines (the float runs to the end of the paragraph it narrows)', () => {
  const span = { first: 1, covered: 2, most: 6 }

  it('keeps the covered lines when the narrowed text still ends beside the float', () => {
    // three lines before, three lines with the float over the last two
    expect(reachLines(span, () => 3)).toBe(2)
  })

  it('grows over the lines the narrowing adds until none runs under the picture', () => {
    // over 2 lines: the text spills to a 4th line; over 3: to a 5th; over 4: it ends there
    const total = (lines: number) => (lines === 2 ? 4 : 5)
    const asked: number[] = []
    expect(
      reachLines(span, (lines) => {
        asked.push(lines)
        return total(lines)
      }),
    ).toBe(4)
    expect(asked).toEqual([2, 3, 4])
  })

  it('stops at the cap when a word too long for the gap keeps dropping below the float', () => {
    // every line more of float pushes the word one line further down
    expect(reachLines(span, (lines) => 1 + lines + 1)).toBe(6)
  })

  it('a float over every line of the paragraph starts at its first line', () => {
    expect(reachLines({ first: 0, covered: 3, most: 7 }, (lines) => Math.max(5, lines))).toBe(5)
  })
})

describe('anchoredInside (a picture whose anchor sits inside the text of its paragraph)', () => {
  const paragraph = (html: string) => {
    const p = document.createElement('p')
    p.innerHTML = html
    return { p, img: p.querySelector<HTMLElement>('img.pic')! }
  }
  const PIC = '<img class="pic doc-inline-img doc-inline-img--wrap-square-right">'

  it('is false for a picture that opens its paragraph', () => {
    const { p, img } = paragraph(`${PIC}<span>Text after the picture</span>`)
    expect(anchoredInside(p, img)).toBe(false)
  })

  it('is true once text stands before it, also inside a run', () => {
    const plain = paragraph(`Two lines of text ${PIC} and more`)
    expect(anchoredInside(plain.p, plain.img)).toBe(true)
    const run = paragraph(`<span><b>Two lines</b> of text </span>${PIC}<span>and more</span>`)
    expect(anchoredInside(run.p, run.img)).toBe(true)
  })

  it('does not count blanks, the caret separator or another wrapped picture', () => {
    const blank = paragraph(`<span>  </span><img class="ProseMirror-separator">${PIC}text`)
    expect(anchoredInside(blank.p, blank.img)).toBe(false)
    const two = paragraph(
      `<img class="doc-inline-img doc-inline-img--wrap-square-left">${PIC}<span>text</span>`,
    )
    expect(anchoredInside(two.p, two.img)).toBe(false)
  })

  it('counts a picture in the line of text before it', () => {
    const { p, img } = paragraph(`<img class="doc-inline-img">${PIC}<span>text</span>`)
    expect(anchoredInside(p, img)).toBe(true)
  })

  it('does not count what a pass put in front: a page turn with its header text, a float', () => {
    const { p, img } = paragraph(
      '<span class="doc-hf-wrap-float ProseMirror-widget"></span>' +
        '<div class="page-gap page-gap-inline ProseMirror-widget"><span>Header text</span></div>' +
        `${PIC}<span>text</span>`,
    )
    expect(anchoredInside(p, img)).toBe(false)
  })

  it('counts a line break before it, but not a break that turns the page or the column', () => {
    const line = paragraph(`<br>${PIC}<span>text</span>`)
    expect(anchoredInside(line.p, line.img)).toBe(true)
    const wrap = paragraph(`<br class="doc-wrap-br">${PIC}<span>text</span>`)
    expect(anchoredInside(wrap.p, wrap.img)).toBe(true)
    // past such a break the paragraph goes on in another page or column
    const page = paragraph(`<br class="doc-page-br">${PIC}<span>text</span>`)
    expect(anchoredInside(page.p, page.img)).toBe(false)
    const column = paragraph(`<br class="doc-col-br">${PIC}<span>text</span>`)
    expect(anchoredInside(column.p, column.img)).toBe(false)
  })
})

describe('pictureFromTop (the one wrapped picture of a paragraph, anchored inside its text)', () => {
  const PIC =
    '<img class="pic doc-inline-img doc-inline-img--wrap-square-right" data-para-y="1" data-obs-y="0.0">'
  const block = (tag: string, html: string) => {
    const el = document.createElement(tag)
    el.innerHTML = html
    return { el, imgs: Array.from(el.querySelectorAll<HTMLElement>('img.doc-inline-img')) }
  }

  it('is the picture when text stands before it', () => {
    const { el, imgs } = block('p', `Two lines of text ${PIC} and more`)
    expect(pictureFromTop(el, imgs)).toBe(imgs[0])
    const heading = block('h2', `A heading ${PIC}`)
    expect(pictureFromTop(heading.el, heading.imgs)).toBe(heading.imgs[0])
  })

  it('is none for a picture that opens its paragraph or is placed on the page', () => {
    const opens = block('p', `${PIC}Text after the picture`)
    expect(pictureFromTop(opens.el, opens.imgs)).toBeNull()
    const onPage = block('p', `Text ${PIC.replace(' data-para-y="1"', '')} and more`)
    expect(pictureFromTop(onPage.el, onPage.imgs)).toBeNull()
  })

  it('is none in a list item', () => {
    const { el, imgs } = block('div', `Two lines of text ${PIC} and more`)
    el.className = 'doc-li'
    expect(pictureFromTop(el, imgs)).toBeNull()
  })

  it('is none when the paragraph holds a second wrapped picture: their rooms would stack', () => {
    // two floats at the top of one paragraph meet: the second leaves the place of its picture
    const sameSide = block('p', `Text ${PIC} more text ${PIC} and more`)
    expect(sameSide.imgs).toHaveLength(2)
    expect(pictureFromTop(sameSide.el, sameSide.imgs)).toBeNull()
    const other = '<img class="doc-inline-img doc-inline-img--wrap-square-left" data-para-y="1">'
    const bothSides = block('p', `${other}Text ${PIC} and more`)
    expect(pictureFromTop(bothSides.el, bothSides.imgs)).toBeNull()
  })
})

describe('blockBefore (the block a picture reaches up into)', () => {
  it('tells a page turn between the two from a float-carry spacer', () => {
    const host = document.createElement('div')
    host.innerHTML =
      '<p id="a"></p><div class="page-gap page-gap-carry"></div><p id="b"></p>' +
      '<div class="page-gap"></div><p id="c"></p>' +
      '<div class="page-gap page-gap-carry"></div><div class="page-gap"></div><p id="d"></p>'
    const at = (id: string) => host.querySelector(`#${id}`)!
    expect(blockBefore(at('a'))).toEqual({ above: null, turn: false })
    // the spacer is flow space on the page: the paragraph above it still gives way
    expect(blockBefore(at('b'))).toEqual({ above: at('a'), turn: false })
    expect(blockBefore(at('c'))).toEqual({ above: at('b'), turn: true })
    expect(blockBefore(at('d'))).toEqual({ above: at('c'), turn: true })
  })
})

describe('contentSig (what the float of a paragraph was fitted to)', () => {
  const paragraph = (html: string) => {
    const p = document.createElement('p')
    p.innerHTML = html
    return p
  }

  it('changes with a word of the same length and with the formatting of a run', () => {
    const base = contentSig(paragraph('<span>Every group agreed the plan</span>'))
    expect(contentSig(paragraph('<span>Every group agreed the plan</span>'))).toBe(base)
    expect(contentSig(paragraph('<span>Every group agreed the wide</span>'))).not.toBe(base)
    expect(contentSig(paragraph('<span>Every group <b>agreed</b> the plan</span>'))).not.toBe(base)
    const styled = paragraph('<span>Every group agreed the plan</span>')
    styled.setAttribute('data-style', 'Quote')
    expect(contentSig(styled)).not.toBe(base)
  })

  it('does not change with what a pass puts into the paragraph', () => {
    const base = contentSig(paragraph('<span>Every group agreed the plan</span>'))
    const withFloat = paragraph(
      '<span class="doc-hf-wrap-float doc-reach-float ProseMirror-widget" style="float:right;width:120.0px;height:53.0px"></span>' +
        '<span>Every group agreed the plan</span>',
    )
    expect(contentSig(withFloat)).toBe(base)
    withFloat.querySelector<HTMLElement>('.doc-reach-float')!.style.height = '35px'
    expect(contentSig(withFloat)).toBe(base)
  })
})
