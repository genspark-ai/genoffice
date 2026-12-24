import { describe, expect, it } from 'vitest'
import {
  canvasWrapWidth,
  cloneChildGeom,
  cloneTableOf,
  cloneWindowCount,
  prunedCloneHtml,
  regionsSpillInk,
  regionWindowOwn,
  windowInkSpill,
  windowTakesInk,
  prunedTableHtml,
  shouldPruneClones,
  type CloneChild,
} from '../src/renderer/components/PaginationPreview'

const kid = (partial: Partial<CloneChild> & Pick<CloneChild, 'html' | 'vTop' | 'vBottom'>) => ({
  mt: 0,
  mb: 0,
  zero: false,
  ...partial,
})

/** spacer heights in document order, parsed from the pruned HTML */
const spacerHeights = (html: string): number[] =>
  [...html.matchAll(/pv-prune-spacer" style="[^"]*height:([\d.]+)px/g)].map((m) => Number(m[1]))

// window pad is 1000px (CLONE_PRUNE_PAD): from=10000/to=11000 keeps [9000, 12000]
const FROM = 10000
const TO = 11000

describe('prunedCloneHtml', () => {
  it('keeps in-window blocks verbatim without spacers', () => {
    const kids = [
      kid({ html: '<p id="a"></p>', vTop: 9100, vBottom: 9200 }),
      kid({ html: '<p id="b"></p>', vTop: 9300, vBottom: 9400 }),
    ]
    const out = prunedCloneHtml(kids, FROM, TO)
    expect(out).toBe('<p id="a"></p><p id="b"></p>')
  })

  it('replaces a leading pruned run with a spacer that restores the next block top', () => {
    const kids = [
      kid({ html: '<p id="p"></p>', vTop: 0, vBottom: 500, mb: 5 }),
      kid({ html: '<p id="a"></p>', vTop: 9000, vBottom: 9200, mt: 10 }),
    ]
    const out = prunedCloneHtml(kids, FROM, TO)
    expect(out).not.toContain('id="p"')
    // spacer height re-derives A's border top from flow start: vTop - mt - 0
    expect(spacerHeights(out)).toEqual([8990])
  })

  it('spacer after a mid-run kept block excludes the space before it', () => {
    const kids = [
      kid({ html: '<p id="a"></p>', vTop: 9100, vBottom: 9200, mb: 10 }),
      kid({ html: '<p id="p1"></p>', vTop: 13500, vBottom: 14000 }),
      kid({ html: '<p id="b"></p>', vTop: 9500, vBottom: 9600, mt: 20 }),
    ]
    // contrived order aside: any kept block after a pruned run gets a spacer
    // based on the previous kept block's margin edge (9200 + 10)
    const out = prunedCloneHtml(kids, FROM, TO)
    expect(spacerHeights(out)).toEqual([9500 - 20 - (9200 + 10)])
  })

  it('advances the flow base across zero-height markers (regression: stale spacer base)', () => {
    const kids = [
      kid({ html: '<p id="p1"></p>', vTop: 1000, vBottom: 2000 }),
      kid({ html: '<span id="z"></span>', vTop: 3000, vBottom: 3000, zero: true }),
      kid({ html: '<p id="p2"></p>', vTop: 4000, vBottom: 5000 }),
      kid({ html: '<p id="b"></p>', vTop: 9000, vBottom: 9500, mt: 20 }),
    ]
    const out = prunedCloneHtml(kids, FROM, TO)
    // marker is always kept even though it sits outside the window
    expect(out).toContain('id="z"')
    expect(out).not.toContain('id="p1"')
    expect(out).not.toContain('id="p2"')
    // spacer1 places the marker at 3000; spacer2 must start from the marker's
    // flow position (3000), not from the pre-marker base — the buggy stale
    // base would re-add the 3000px already consumed and shift B a page down
    expect(spacerHeights(out)).toEqual([3000, 9000 - 20 - 3000])
  })

  it('an out-of-flow marker stays in the clone without anchoring the spacer', () => {
    const kids = [
      kid({ html: '<i id="cursor"></i>', vTop: -96, vBottom: -96, zero: true, outOfFlow: true }),
      kid({ html: '<p id="p"></p>', vTop: 0, vBottom: 500 }),
      kid({ html: '<p id="a"></p>', vTop: 9500, vBottom: 9700 }),
    ]
    const out = prunedCloneHtml(kids, FROM, TO)
    expect(out).toContain('id="cursor"')
    expect(spacerHeights(out)).toEqual([9500])
  })

  it('keeps the float a kept block wraps around, and spaces from its static position', () => {
    const kids = [
      kid({ html: '<p id="p"></p>', vTop: 0, vBottom: 8590 }),
      kid({ html: '<table id="f"></table>', vTop: 8600, vBottom: 8950, mt: 4, float: true }),
      kid({ html: '<p id="beside"></p>', vTop: 8610, vBottom: 8700 }),
      kid({ html: '<p id="a"></p>', vTop: 8800, vBottom: 9300, mt: 6 }),
    ]
    const out = prunedCloneHtml(kids, FROM, TO)
    expect(out).toContain('id="f"')
    expect(out).not.toContain('id="beside"')
    expect(out.indexOf('id="f"')).toBeLessThan(out.indexOf('id="a"'))
    expect(spacerHeights(out)).toEqual([8600 - 4, 8800 - 6 - (8600 - 4)])
  })

  it('keeps a block whose own float hangs beside a kept block', () => {
    const kids = [
      kid({ html: '<p id="p"></p>', vTop: 0, vBottom: 8500 }),
      kid({ html: '<p id="host"></p>', vTop: 8500, vBottom: 8600, reach: 8900 }),
      kid({ html: '<p id="beside"></p>', vTop: 8600, vBottom: 8700 }),
      kid({ html: '<p id="a"></p>', vTop: 8700, vBottom: 9300 }),
    ]
    const out = prunedCloneHtml(kids, FROM, TO)
    expect(out).toContain('id="host"')
    expect(out).not.toContain('id="beside"')
    expect(spacerHeights(out)).toEqual([8500, 8700 - 8600])
  })

  it('drops a float that ends above every kept block', () => {
    const kids = [
      kid({ html: '<table id="f"></table>', vTop: 8000, vBottom: 8400, float: true }),
      kid({ html: '<p id="a"></p>', vTop: 8800, vBottom: 9300 }),
    ]
    expect(prunedCloneHtml(kids, FROM, TO)).not.toContain('id="f"')
  })

  it('keeps a block whose drawing paints into the window', () => {
    const kids = [
      kid({ html: '<p id="up"></p>', vTop: 12500, vBottom: 12600, inkTop: 11800 }),
      kid({ html: '<p id="down"></p>', vTop: 8000, vBottom: 8100, inkBottom: 9400 }),
      kid({ html: '<p id="far"></p>', vTop: 7000, vBottom: 7100, inkBottom: 8900 }),
    ]
    const out = prunedCloneHtml(kids, FROM, TO)
    expect(out).toContain('id="up"')
    expect(out).toContain('id="down"')
    expect(out).not.toContain('id="far"')
  })
})

describe('cloneWindowCount', () => {
  it('counts one clone per page, column window and repeated header', () => {
    const col = {}
    const headed = { repeatHeader: { top: 0, height: 20 } }
    expect(cloneWindowCount([{}, {}, headed])).toBe(4)
    expect(
      cloneWindowCount([
        {},
        { regions: [{ columns: [col] }, { columns: [col, col, headed] }, { columns: [col] }] },
        // a page-level header is not mounted on a page of regions
        { ...headed, regions: [{ columns: [col, col] }] },
      ]),
    ).toBe(1 + 6 + 2)
  })
})

describe('shouldPruneClones', () => {
  it('keeps full clones for a document that fits both budgets', () => {
    expect(shouldPruneClones(22, 200, 7_000)).toBe(false)
  })

  it('prunes a short document whose column windows multiply a heavy DOM', () => {
    // 20 pages stay under the element budget; the 59 clones they mount do not
    expect(shouldPruneClones(20, 505, 9_500)).toBe(false)
    expect(shouldPruneClones(59, 505, 9_500)).toBe(true)
  })

  it('prunes once clones x blocks passes the block budget', () => {
    expect(shouldPruneClones(300, 500, 1_000)).toBe(true)
  })

  it('prunes a page-heavy document whose few blocks carry a huge DOM', () => {
    // under the block budget (112 x 869), 9.7 M elements over the element one
    expect(shouldPruneClones(112, 869, 87_039)).toBe(true)
  })

  it('prunes a 1.7 M-element preview that sits under both former budgets', () => {
    expect(shouldPruneClones(107, 859, 15_919)).toBe(true)
  })
})

describe('canvasWrapWidth', () => {
  // A4 with 1134-twip margins: 642.5333px nominal, Blink lays the canvas out at 642.5390625
  const NOMINAL = 642.5333333333333

  it('returns the snapped width of a full-width canvas block', () => {
    expect(canvasWrapWidth([22.5, 642.5390625, 701, 642.5390625], NOMINAL)).toBe(642.5390625)
  })

  it('ignores indented blocks, over-wide tables and empty canvases', () => {
    expect(canvasWrapWidth([600.2, 701, 0], NOMINAL)).toBeNull()
    expect(canvasWrapWidth([], NOMINAL)).toBeNull()
  })

  it('prefers the block closest to the nominal width', () => {
    expect(canvasWrapWidth([642.5, 642.546875, 642.5390625], NOMINAL)).toBe(642.5390625)
  })
})

describe('cloneChildGeom', () => {
  it('positions a block-backed child on the pass geometry, a block-less one on its rect', () => {
    const raw = { vTop: 100, h: 40 }
    expect(cloneChildGeom(undefined, raw)).toEqual(raw)
    // the lead fold moved the first block's space before out of its top
    expect(cloneChildGeom({ top: 0, height: 120, domHeight: 40, leadFoldPx: 100 }, raw)).toEqual({
      vTop: 100,
      h: 40,
    })
    // a page-relative V float: the applied shift was taken out of the slicer top,
    // the clone paints the shifted box
    expect(
      cloneChildGeom({ top: 300, height: 50, domHeight: 50, shiftAppliedPx: 80 }, raw),
    ).toEqual({ vTop: 380, h: 50 })
    // a joined paragraph tail extended the head's DOM box; footnote extras never do
    expect(
      cloneChildGeom({ top: 100, height: 160, domHeight: 60, footnoteExtraPx: 100 }, raw),
    ).toEqual({ vTop: 100, h: 60 })
  })
})

describe('row pruning of a long table', () => {
  const ROW_H = 100
  /** rows of 100px; `spans` maps a row to the rowspan of its first cell */
  const tableOf = (n: number, spans: Record<number, number> = {}) => {
    const table = document.createElement('table')
    table.className = 'doc-table'
    const rows = Array.from({ length: n }, (_, i) => {
      const first = spans[i] ? `<td rowspan="${spans[i]}">m${i}</td>` : `<td>a${i}</td>`
      return `<tr id="r${i}">${first}<td>b${i}</td></tr>`
    })
    table.innerHTML = `<colgroup><col><col></colgroup><tbody>${rows.join('')}</tbody>`
    const tops = Array.from({ length: n }, (_, i) => i * ROW_H)
    return cloneTableOf(table, tops, n * ROW_H, 1)!
  }
  const keptRows = (html: string) => [...html.matchAll(/<tr id="r(\d+)"/g)].map((m) => Number(m[1]))
  const fillerHeights = (html: string) =>
    [...html.matchAll(/pv-prune-row"><td colspan="(\d+)" style="height:([\d.]+)px/g)].map((m) => [
      Number(m[1]),
      Number(m[2]),
    ])

  it('keeps the rows of the window and both end rows; each run left out is one row of its height', () => {
    const html = prunedTableHtml(tableOf(100), 4000, 4300)
    expect(keptRows(html)).toEqual([0, 40, 41, 42, 99])
    // 39 rows left out: one filler; 56: two, so the rows after keep their nth-child parity
    expect(fillerHeights(html)).toEqual([
      [2, 39 * ROW_H],
      [2, 28 * ROW_H],
      [2, 28 * ROW_H],
    ])
    expect(html.startsWith('<table class="doc-table"><colgroup>')).toBe(true)
    expect(html.endsWith('</tbody></table>')).toBe(true)
  })

  it('keeps every row of a vertical merge that reaches the window', () => {
    const html = prunedTableHtml(tableOf(100, { 37: 5 }), 4000, 4300)
    expect(keptRows(html)).toEqual([0, 37, 38, 39, 40, 41, 42, 99])
    expect(fillerHeights(html).slice(0, 2)).toEqual([
      [2, 18 * ROW_H],
      [2, 18 * ROW_H],
    ])
  })

  it('keeps a row whose content paints into the window from outside it', () => {
    const t = tableOf(100)
    t.rows[20].inkBottom = 4050
    expect(keptRows(prunedTableHtml(t, 4000, 4300))).toEqual([0, 20, 40, 41, 42, 99])
  })

  it('the window clone of a block list prunes inside the table', () => {
    const table = tableOf(100)
    const kids = [kid({ html: '<table>whole</table>', vTop: 0, vBottom: 10000, table })]
    const out = prunedCloneHtml(kids, 5000, 5100)
    expect(out).not.toContain('whole')
    // the block window pad applies to the rows: [4000, 6100]
    expect(keptRows(out)).toEqual([0, ...Array.from({ length: 21 }, (_, i) => 40 + i), 99])
  })

  it('every kept row keeps the parity of its position in the table', () => {
    for (const [lo, hi] of [
      [4000, 4300],
      [4100, 4300],
      [300, 500],
      [9500, 9700],
    ]) {
      const html = prunedTableHtml(tableOf(100, { 37: 5 }), lo, hi)
      const order = [...html.matchAll(/<tr (?:id="r(\d+)"|class="pv-prune-row")/g)]
      order.forEach((m, at) => {
        if (m[1] !== undefined) expect(at % 2).toBe(Number(m[1]) % 2)
      })
    }
  })

  it('leaves a table alone when its rows are not one plain body', () => {
    const table = document.createElement('table')
    table.innerHTML =
      '<tbody><tr><td>a</td></tr><tr><td>b</td></tr></tbody><tbody><tr><td>c</td></tr></tbody>'
    expect(cloneTableOf(table, [0, 100, 200], 300, 1)).toBeUndefined()
  })

  it('drops canvas page-gap rows and restores the spans they stretched', () => {
    const table = document.createElement('table')
    table.innerHTML =
      '<tbody><tr><td rowspan="3" data-base-rowspan="2">m</td><td>a</td></tr>' +
      '<tr class="page-gap"><td>gap</td></tr><tr><td>b</td></tr><tr><td>c</td><td>d</td></tr></tbody>'
    const t = cloneTableOf(table, [0, 100, 200], 300, 1)!
    expect(t.rows.map((r) => r.group)).toEqual([0, 0, 1])
    expect(t.rows[0].html).toContain('rowspan="2"')
    expect(t.rows.some((r) => r.html.includes('gap'))).toBe(false)
  })
})

// genoffice#3319: a fraction whose denominator is a lowered run on the last
// line of a column. Its ink hangs below the paragraph, into what the flow
// holds next: the first paragraph of the following column.
describe('region windows of one page', () => {
  const kids = [
    kid({ html: '<p id="a"></p>', vTop: 100, vBottom: 120 }),
    kid({ html: '<p id="b"></p>', vTop: 120, vBottom: 135, inkBottom: 145 }),
    kid({ html: '<p id="c"></p>', vTop: 135, vBottom: 160, inkTop: 128 }),
    kid({ html: '<p id="d"></p>', vTop: 160, vBottom: 180 }),
  ]

  it('own the sides where the flow goes on in the same page', () => {
    expect(regionWindowOwn(0, 2, 0, 2)).toEqual({ before: false, after: true })
    expect(regionWindowOwn(0, 2, 1, 2)).toEqual({ before: true, after: true })
    expect(regionWindowOwn(1, 2, 0, 1)).toEqual({ before: true, after: false })
    expect(regionWindowOwn(0, 1, 0, 1)).toEqual({ before: false, after: false })
  })

  it('leave the blocks of a neighbouring window out', () => {
    const first = prunedCloneHtml(kids, 100, 135, { after: true })
    expect(first).toContain('id="b"')
    expect(first).not.toContain('id="c"')
    const second = prunedCloneHtml(kids, 135, 160, { before: true, after: true })
    expect(second).toContain('id="c"')
    expect(second).not.toContain('id="b"')
    expect(second).not.toContain('id="d"')
    // the paragraph keeps its place in the flow
    expect(spacerHeights(second)).toEqual([135])
  })

  it('keep them on a side the page does not continue on', () => {
    const out = prunedCloneHtml(kids, 135, 160, {})
    expect(out).toContain('id="b"')
    expect(out).toContain('id="d"')
  })

  it('open as far as the ink of their own blocks runs', () => {
    expect(windowInkSpill(kids, 100, 135, { after: true })).toEqual({ above: 0, below: 10 })
    expect(windowInkSpill(kids, 135, 160, { before: true, after: true })).toEqual({
      above: 7,
      below: 0,
    })
    expect(windowInkSpill(kids, 135, 160, {})).toEqual({ above: 0, below: 0 })
    // a block that crosses the window edge is cut there, as before
    expect(windowInkSpill(kids, 100, 130, { after: true })).toEqual({ above: 0, below: 0 })
    // one that ends in the window after starting in the one before still hangs below it
    expect(windowInkSpill(kids, 125, 135, { before: true, after: true })).toEqual({
      above: 0,
      below: 10,
    })
  })

  // a cover whose background is anchored in a later paragraph of the page
  describe('with a drawing far larger than its paragraph', () => {
    const cover = [
      kid({ html: '<p id="a"></p>', vTop: 0, vBottom: 800, inkBottom: 803 }),
      kid({ html: '<p id="bg"></p>', vTop: 800, vBottom: 820, inkTop: 0, inkBottom: 1000 }),
      kid({ html: '<p id="c"></p>', vTop: 820, vBottom: 840 }),
    ]

    it('do not open for it', () => {
      expect(windowInkSpill(cover, 800, 820, { before: true, after: true })).toEqual({
        above: 0,
        below: 0,
      })
    })

    it('keep the paragraph it is anchored in, and stay shut beside it', () => {
      expect(windowInkSpill(cover, 0, 800, { after: true })).toEqual({ above: 0, below: 0 })
      expect(prunedCloneHtml(cover, 0, 800, { after: true })).toContain('id="bg"')
      expect(prunedCloneHtml(cover, 820, 840, { before: true })).toContain('id="bg"')
      expect(windowTakesInk(cover, 0, 800, { after: true })).toBe(false)
    })
  })

  it('leave a neighbour out once its ink runs into them', () => {
    expect(windowTakesInk(kids, 135, 160, { before: true })).toBe(true)
    expect(windowTakesInk(kids, 100, 135, { after: true })).toBe(true)
    expect(windowTakesInk(kids, 160, 180, { before: true })).toBe(false)
    expect(windowTakesInk(kids, 135, 160, {})).toBe(false)
  })

  it('lay a neighbour float out for the paragraph that wraps around it, unpainted', () => {
    const wrapped = [
      kid({
        html: '<table id="f" style="float:left"></table>',
        vTop: 80,
        vBottom: 100,
        float: true,
        reach: 150,
        inkBottom: 150,
      }),
      kid({ html: '<p id="p"></p>', vTop: 80, vBottom: 140 }),
      kid({ html: '<p id="q"></p>', vTop: 140, vBottom: 160 }),
    ]
    const next = prunedCloneHtml(wrapped, 100, 160, { before: true })
    expect(next).toContain('id="p"')
    expect(next).toMatch(/<table id="f" style="float: ?left; ?visibility: ?hidden;?">/)
    // in the window it belongs to, it paints
    expect(prunedCloneHtml(wrapped, 0, 100, { after: true })).toContain(
      '<table id="f" style="float:left">',
    )
  })

  it('are cloned block by block once ink crosses between them', () => {
    const columns = [
      { start: 100, end: 135 },
      { start: 135, end: 180 },
    ]
    expect(regionsSpillInk([{ regions: [{ columns }] }], kids)).toBe(true)
    expect(regionsSpillInk([{ regions: [{ columns }] }], [kids[0], kids[3]])).toBe(false)
    expect(regionsSpillInk([{}], kids)).toBe(false)
    // one window: nothing of the page lies past its sides
    expect(regionsSpillInk([{ regions: [{ columns: [{ start: 100, end: 135 }] }] }], kids)).toBe(
      false,
    )
  })
})
