import { readFileSync } from 'node:fs'
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { describe, expect, it } from 'vitest'
import {
  GAP_BAND,
  gapLedgerOf,
  alignGapHfStrips,
  canvasZoomOf,
  alignTableGapFills,
  makeGapEl,
  PAGE_TURN_SEL,
  setPageGaps,
  pageFramesFromGaps,
  syncCutOverlays,
  syncPageSheets,
  syncPhantomRowspans,
  cutSpanPlacement,
  stampCutSpansAt,
  clampCellBoxTops,
  pinCellBoxesToPage,
  clampCellImageTops,
  pageBorderArtStripStyle,
  pageBorderStyleOf,
  rowFillAttrs,
  rowGapPx,
  syncPageBorders,
  syncFloatShifts,
} from '../src/renderer/editor/pagination-gaps'
import { leadDropsSpaceBefore } from '../src/renderer/pagination-cuts'
import { measureBlocks } from '../src/renderer/pagination-measure'
import {
  createLineRectsCache,
  rowCellCutsAt,
  singleCutCell,
  splitRowAnchors,
  splitRowEdges,
} from '../src/renderer/pagination'
import { Editor } from '@tiptap/core'
import { NodeSelection } from '@tiptap/pm/state'
import { buildShapeParagraphXml, parseDocx } from '@genoffice/docx-engine'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { blocksToPmDoc } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { setFloatingWrap } from '../src/renderer/editor/floating-z-order'

const rowOf = (cells: number): HTMLTableRowElement => {
  const tr = document.createElement('tr')
  for (let i = 0; i < cells; i++) tr.appendChild(document.createElement('td'))
  return tr
}

const m = { marginTop: 96, marginBottom: 96, marginLeft: 90, marginRight: 90 }

describe('gap ledger', () => {
  it('records the header push even when zero so a later page clears an earlier one', () => {
    const [a, b, c] = gapLedgerOf(
      [
        { pos: 1, kind: 'cell', page: 1, metrics: { ...m, sectionMarginTop: 70 } },
        { pos: 2, kind: 'cell', page: 2, metrics: { ...m, sectionMarginTop: 96 } },
        { pos: 3, kind: 'cell', page: 3, metrics: m },
      ],
      [],
    )
    expect([a.topPushPx, b.topPushPx, c.topPushPx]).toEqual([26, 0, undefined])
    expect(a.heightPx).toBe(96 + GAP_BAND + 96)
  })

  it('cut markers and overlay anchors are zero-height boundaries; carry spacers have no page', () => {
    const el = document.createElement('p')
    const entries = gapLedgerOf(
      [
        { pos: 1, kind: 'cut', page: 1, metrics: m },
        {
          el,
          carryPx: 120,
          metrics: { marginTop: 0, marginBottom: 0, marginLeft: 0, marginRight: 0 },
        },
        {
          pos: 9,
          kind: 'table',
          page: 3,
          metrics: m,
          floatGap: true,
          repeatHeaderPx: 18,
          pullUp: 40,
        },
      ],
      [2],
    )
    expect(entries.map((e) => [e.page, e.kind, e.heightPx])).toEqual([
      [1, 'cut', 0],
      [3, 'table', 96 + GAP_BAND + 96],
      [2, 'cut', 0],
    ])
    expect(entries[1]).toMatchObject({ floatGap: true, repeatHeaderPx: 18, pullUpPx: 0 })
  })
})

describe('gap paper box (every gap kind)', () => {
  const m = {
    marginTop: 96,
    marginBottom: 130,
    bodyMarginBottom: 96,
    marginLeft: 90,
    marginRight: 90,
  }
  const kinds = ['block', 'inline', 'cell', 'table'] as const
  it('every page-turning gap kind owns a .page-gap-paper box carrying the body margin', () => {
    for (const kind of kinds) {
      const el = makeGapEl(m, kind, 3)
      const paper = el.classList.contains('page-gap-paper')
        ? el
        : el.querySelector('.page-gap-paper')
      expect(paper, kind).not.toBeNull()
      expect(el.style.getPropertyValue('--gap-body-mb'), kind).toBe('96px')
      expect(el.style.getPropertyValue('--gap-mb'), kind).toBe('130px')
    }
  })
  it('a cut marker has no paper box (zero-height, hosts nothing)', () => {
    const el = makeGapEl(m, 'cut')
    expect(el.classList.contains('page-gap-paper')).toBe(false)
    expect(el.querySelector('.page-gap-paper')).toBeNull()
  })
  it('the crop-mark rule targets the paper box only, not individual gap kinds', () => {
    const css = readFileSync(
      join(dirname(fileURLToPath(import.meta.url)), '../src/renderer/styles.css'),
      'utf8',
    )
    const marks = css.match(/^[^{}]*page-gap[^{}]*::after[^{]*\{[^}]*--cm-len[^}]*\}/gm) ?? []
    expect(marks.length).toBeGreaterThan(0)
    for (const rule of marks) expect(rule).not.toMatch(/page-gap-(block|inline|cell|table|cut)/)
  })
})

describe('in-row table cut decorations', () => {
  it('single-cell row: real inline gap band, not a zero-height cut marker', () => {
    const tr = rowOf(1)
    expect(singleCutCell(tr)).toBe(tr.firstElementChild)
    const el = makeGapEl(m, 'cell')
    // page-gap-inline is what the measurement gap-subtraction keys on
    expect(el.classList.contains('page-gap')).toBe(true)
    expect(el.classList.contains('page-gap-inline')).toBe(true)
    expect(el.classList.contains('page-gap-cut')).toBe(false)
    expect(el.style.height).toBe(`${96 + GAP_BAND + 96}px`)
    expect(el.style.getPropertyValue('--gap-mb')).toBe('96px')
    expect(el.style.width).toBe('calc(100% + 180px)')
  })

  it('multi-cell rows without an anchor / missing rows keep the zero-height cut marker', () => {
    expect(singleCutCell(rowOf(2))).toBeNull()
    expect(singleCutCell(null)).toBeNull()
    expect(makeGapEl(m, 'cut').className).toBe('page-gap-cut')
  })

  it('table gap row spans exactly the host grid: phantom columns collapse colgroup-less fixed-layout tables', () => {
    const gap = makeGapEl(m, 'table', 3)
    expect(gap.tagName).toBe('TR')
    const cell = gap.firstElementChild as HTMLTableCellElement
    expect(cell.tagName).toBe('TD')
    expect(cell.colSpan).toBe(3)
    // no count supplied: never widen the grid
    const bare = makeGapEl(m, 'table').firstElementChild as HTMLTableCellElement
    expect(bare.colSpan).toBe(1)
  })

  const rectOf = (top: number, height: number) =>
    ({ top, bottom: top + height, height, width: 100 }) as DOMRect
  const cellAnchorRow = (siblingBottom: number) => {
    // host cell: article content with the cut anchor at y=500; sibling: spacer content
    const tr = rowOf(2)
    const host = tr.children[0] as HTMLElement
    const p = document.createElement('p')
    const text = document.createTextNode('article body')
    p.appendChild(text)
    p.getBoundingClientRect = () => rectOf(500, 20)
    host.appendChild(p)
    const sibling = tr.children[1] as HTMLElement
    const sp = document.createElement('p')
    sp.getBoundingClientRect = () => rectOf(0, siblingBottom)
    sibling.appendChild(sp)
    return { tr, anchor: { node: text, charOffset: 0 } }
  }

  it('multi-cell row hosts a real band when sibling content ends above the cut', () => {
    const { tr, anchor } = cellAnchorRow(4) // 1px-spacer-gif sliver cell, no text
    expect(singleCutCell(tr, anchor)).toBe(tr.children[0])
  })

  it('multi-cell row still hosts a band when the sliver sibling is middle-aligned (no text to misplace)', () => {
    const { tr, anchor } = cellAnchorRow(4)
    ;(tr.children[1] as HTMLElement).style.verticalAlign = 'middle'
    expect(singleCutCell(tr, anchor)).toBe(tr.children[0])
  })

  it('multi-cell row keeps the cut marker when a sibling has content below the cut', () => {
    const { tr, anchor } = cellAnchorRow(900)
    expect(singleCutCell(tr, anchor)).toBeNull()
  })

  it('a sibling block holding only a spacer strut below the cut still hosts a band', () => {
    const { tr, anchor } = cellAnchorRow(900)
    const sp = tr.children[1].firstElementChild as HTMLElement
    const strut = document.createElement('img')
    // 1px-wide vertical strut gif reaching below the cut (the sample-72 spacer)
    strut.getBoundingClientRect = () => ({ top: 0, bottom: 900, height: 900, width: 1 }) as DOMRect
    sp.appendChild(strut)
    expect(singleCutCell(tr, anchor)).toBe(tr.children[0])
  })

  it('a middle-aligned sliver sibling with a spacer strut still hosts a band', () => {
    const { tr, anchor } = cellAnchorRow(900)
    ;(tr.children[1] as HTMLElement).style.verticalAlign = 'middle'
    const sp = tr.children[1].firstElementChild as HTMLElement
    const strut = document.createElement('img')
    strut.getBoundingClientRect = () => ({ top: 0, bottom: 900, height: 900, width: 1 }) as DOMRect
    sp.appendChild(strut)
    expect(singleCutCell(tr, anchor)).toBe(tr.children[0])
  })

  // genoffice#2114's "long chin" without a rowspan: Word's most common table
  // shape is a narrow, vertically centred LABEL column (with text) next to a
  // long text cell. The band grows the host, and the centred label (positioned
  // against the whole row height) lands in the new blank. A sliver sibiling has
  // no text, so it is not affected — only a text-bearing middle/bottom sibling
  // triggers the guard.
  it.each(['middle', 'bottom'] as const)(
    'a %s-aligned TEXT sibling keeps the zero-height cut marker instead of a band',
    (align) => {
      const { tr, anchor } = cellAnchorRow(4)
      const sibling = tr.children[1] as HTMLElement
      sibling.style.verticalAlign = align
      sibling.appendChild(document.createTextNode('Label'))
      expect(singleCutCell(tr, anchor)).toBeNull()
    },
  )

  it('a middle-aligned host cell still hosts a band (only a height-coupled sibling is the problem)', () => {
    const { tr, anchor } = cellAnchorRow(4)
    ;(tr.children[0] as HTMLElement).style.verticalAlign = 'middle'
    expect(singleCutCell(tr, anchor)).toBe(tr.children[0])
  })

  it('top-aligned cells still host a real band when the sibling ends above the cut', () => {
    const { tr, anchor } = cellAnchorRow(4)
    ;(tr.children[0] as HTMLElement).style.verticalAlign = 'top'
    ;(tr.children[1] as HTMLElement).style.verticalAlign = 'top'
    expect(singleCutCell(tr, anchor)).toBe(tr.children[0])
  })

  it('a single-cell row still hosts a band even when it is middle-aligned', () => {
    const tr = rowOf(1)
    ;(tr.firstElementChild as HTMLElement).style.verticalAlign = 'middle'
    expect(singleCutCell(tr)).toBe(tr.firstElementChild)
  })
})

describe('a multi-cell row split over a page turn', () => {
  const cut = (from: number, cell: number, lineY = 0) => ({
    from,
    cell,
    lineY,
    liftPx: 0,
    beforePx: 0,
  })
  const lineRow = () => {
    const tr = rowOf(2)
    const texts = Array.from(tr.children).map((td) => {
      const p = document.createElement('p')
      const text = document.createTextNode('line')
      p.appendChild(text)
      p.getBoundingClientRect = () => ({ top: 100, bottom: 120, height: 20, width: 100 }) as DOMRect
      td.appendChild(p)
      return text
    })
    const rectsOf = (el: HTMLElement) => [
      { node: el.querySelector('p')!.firstChild as Text, offset: 100, bottom: 120, top: 100 },
    ]
    return { tr, texts, rectsOf: rectsOf as never }
  }

  it("the turn is the gap of a cell that reaches the row's last page", () => {
    // cell 2 ends on the second page, cells 0 and 1 run on to the third
    const splits = [
      {
        blockTop: 40,
        row: 3,
        rules: [],
        cuts: [cut(500, 0), cut(500, 1), cut(500, 2), cut(1400, 0), cut(1400, 1)],
      },
    ]
    expect(rowCellCutsAt(splits, 40, 3, 500)).toMatchObject({
      cuts: [{ cell: 0 }, { cell: 1 }, { cell: 2 }],
      turnCell: 0,
    })
    expect(rowCellCutsAt(splits, 40, 3, 1400).cuts.map((c) => c.cell)).toEqual([0, 1])
    expect(rowCellCutsAt(splits, 40, 2, 500).cuts).toEqual([])
    expect(rowCellCutsAt(splits, 0, 3, 500).cuts).toEqual([])
  })

  it('every cell that carries on is anchored at its own line', () => {
    const { tr, texts, rectsOf } = lineRow()
    const got = splitRowAnchors(tr, [cut(500, 0, 100), cut(500, 1, 100)], 1, rectsOf)
    expect(got?.map((g) => g.anchor.node)).toEqual(texts)
    expect(got?.map((g) => g.block)).toEqual(texts.map((t) => t.parentElement))
  })

  it('keeps the marker when the planned line is not where the DOM has it', () => {
    const { tr, rectsOf } = lineRow()
    expect(splitRowAnchors(tr, [cut(500, 0, 60)], 1, rectsOf)).toBeNull()
    expect(splitRowAnchors(tr, [cut(500, 5, 100)], 1, rectsOf)).toBeNull()
    expect(splitRowAnchors(tr, [], 1, rectsOf)).toBeNull()
  })

  it('keeps the marker in a vertical merge and beside a middle-aligned text cell', () => {
    const merged = lineRow()
    const table = document.createElement('table')
    table.appendChild(merged.tr)
    ;(merged.tr.children[0] as HTMLTableCellElement).rowSpan = 2
    expect(splitRowAnchors(merged.tr, [cut(500, 1, 100)], 1, merged.rectsOf)).toBeNull()
    const middle = lineRow()
    ;(middle.tr.children[1] as HTMLElement).style.verticalAlign = 'middle'
    expect(splitRowAnchors(middle.tr, [cut(500, 0, 100)], 1, middle.rectsOf)).toBeNull()
  })

  it('keeps the marker when a cell resumes inside a nested table', () => {
    const { tr, rectsOf } = lineRow()
    const view = document.createElement('div')
    view.className = 'doc-nested-table'
    const cell = tr.children[1]
    view.appendChild(cell.firstElementChild!)
    cell.appendChild(view)
    expect(splitRowAnchors(tr, [cut(500, 0, 100)], 1, rectsOf)).toHaveLength(1)
    expect(splitRowAnchors(tr, [cut(500, 0, 100), cut(500, 1, 100)], 1, rectsOf)).toBeNull()
  })

  it("one page in the ledger, and only the turn's gap is a page turn", () => {
    const turn = { pos: 1, kind: 'cell' as const, page: 1, liftPx: 4, beforePx: 0, metrics: m }
    const peer = { ...turn, pos: 2, liftPx: 12.5, beforePx: 3, peer: true as const }
    expect(gapLedgerOf([turn, peer], [])).toHaveLength(1)
    expect(gapLedgerOf([turn, peer], [])[0].heightPx).toBe(96 + GAP_BAND + 96)

    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: blocksToPmDoc([
        { type: 'paragraph', runs: [{ text: 'one' }] },
        { type: 'paragraph', runs: [{ text: 'two' }] },
      ] as never) as never,
    })
    setPageGaps(editor.view, [turn, { ...peer, pos: 6 }])
    const els = Array.from(editor.view.dom.querySelectorAll<HTMLElement>('.page-gap-split'))
    expect(els).toHaveLength(2)
    expect(editor.view.dom.querySelectorAll(PAGE_TURN_SEL)).toHaveLength(1)
    const peerEl = els.find((el) => el.classList.contains('page-gap-peer'))!
    // still an in-block gap: it leaves the flow with the others while measuring
    expect(peerEl.classList.contains('page-gap-inline')).toBe(true)
    expect(peerEl.classList.contains('page-gap')).toBe(false)
    expect(peerEl.style.height).toBe(`${96 + GAP_BAND + 96}px`)
    expect(peerEl.style.getPropertyValue('--gap-lift')).toBe('12.5px')
    expect(peerEl.style.getPropertyValue('--gap-before')).toBe('3.0px')
    editor.destroy()
  })

  it('draws the repeated header rows once, below the turn, and keeps their room in every cell', () => {
    const header = rowOf(2)
    header.className = 'page-repeat-header'
    const cols = document.createElement('colgroup')
    const edge = { left: -4, width: 400, foot: '1px solid red', head: '1px solid red' }
    const turn = {
      pos: 1,
      kind: 'cell' as const,
      page: 1,
      liftPx: 4,
      beforePx: 6,
      metrics: m,
      rowEdge: edge,
      repeatPx: 22,
      repeatHeaderPx: 22,
      repeatHeaderEls: [header],
      repeatHeaderKey: 'h',
      repeatCols: cols,
    }
    const peer = { ...turn, pos: 6, peer: true as const, repeatHeaderEls: undefined }
    expect(gapLedgerOf([turn, peer], [])).toMatchObject([{ page: 1, repeatHeaderPx: 22 }])

    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: blocksToPmDoc([
        { type: 'paragraph', runs: [{ text: 'one' }] },
        { type: 'paragraph', runs: [{ text: 'two' }] },
      ] as never) as never,
    })
    setPageGaps(editor.view, [turn, peer])
    const dom = editor.view.dom
    const grids = dom.querySelectorAll('.page-repeat-grid')
    expect(grids).toHaveLength(1)
    const turnEl = dom.querySelector<HTMLElement>(PAGE_TURN_SEL)!
    expect(grids[0].parentElement).toBe(turnEl)
    expect(grids[0].querySelector('colgroup')).not.toBeNull()
    // every row of the grid is a clone: none reads as a row of the document
    expect(grids[0].querySelectorAll('tr:not(.page-repeat-header)')).toHaveLength(0)
    // the header opens the page with its own border, and the text's space
    // before sits below it
    expect(turnEl.querySelector('.page-gap-row-foot')).not.toBeNull()
    expect(turnEl.querySelector('.page-gap-row-head')).toBeNull()
    expect(turnEl.style.getPropertyValue('--gap-before')).toBe('0.0px')
    const spacers = Array.from(dom.querySelectorAll<HTMLElement>('.page-repeat-spacer'))
    expect(spacers.map((el) => [el.style.height, el.style.marginBottom])).toEqual([
      ['22px', '6px'],
      ['22px', '6px'],
    ])
    expect(spacers.map((el) => el.classList.contains('page-gap-peer'))).toEqual([false, true])
    expect(spacers.every((el) => el.classList.contains('page-gap-inline'))).toBe(true)
    expect(spacers[0].previousElementSibling).toBe(turnEl)
    editor.destroy()
  })

  it("closes the row with its own borders, or the neighbouring row's", () => {
    const table = document.createElement('table')
    const [above, row] = [rowOf(1), rowOf(2)]
    table.append(above, row)
    ;(row.children[1] as HTMLElement).style.borderBottom = '2px solid rgb(1, 2, 3)'
    ;(above.children[0] as HTMLElement).style.borderBottom = '1px dashed rgb(9, 9, 9)'
    expect(splitRowEdges(row)).toEqual({
      foot: '2px solid rgb(1, 2, 3)',
      head: '1px dashed rgb(9, 9, 9)',
    })
  })
})

describe('phantom-row rowspan bridging', () => {
  const rootOf = (rows: string): HTMLElement => {
    const root = document.createElement('div')
    root.innerHTML = `<table><tbody>${rows}</tbody></table>`
    return root
  }
  const cell = (root: HTMLElement, id: string) =>
    root.querySelector(`#${id}`) as HTMLTableCellElement
  const over = (root: HTMLElement, id: string) => cell(root, id).hidden
  const copies = (root: HTMLElement) =>
    Array.from(root.querySelectorAll<HTMLElement>('.page-rh-over'), (c) => c.dataset.rhCols)

  it('grows a rowspan crossing the insertion point and records the base', () => {
    const root = rootOf(`
      <tr><td id="a" rowspan="3"></td><td></td></tr>
      <tr><td></td></tr>
      <tr class="page-gap"><td colspan="1000"></td></tr>
      <tr><td></td></tr>
      <tr><td id="b" rowspan="2"></td><td></td></tr>
      <tr><td></td></tr>`)
    syncPhantomRowspans(root)
    expect(cell(root, 'a').rowSpan).toBe(4)
    expect(cell(root, 'a').getAttribute('data-base-rowspan')).toBe('3')
    // span entirely below the gap is untouched
    expect(cell(root, 'b').rowSpan).toBe(2)
    expect(cell(root, 'b').hasAttribute('data-base-rowspan')).toBe(false)
  })

  it('accumulates per insertion point, ignores spans ending at the boundary, restores on removal', () => {
    const root = rootOf(`
      <tr><td id="a" rowspan="5"></td><td id="c" rowspan="2"></td><td></td></tr>
      <tr><td></td></tr>
      <tr class="page-gap"><td></td></tr>
      <tr class="page-repeat-header"><td></td><td></td><td></td></tr>
      <tr><td></td><td></td></tr>
      <tr><td></td><td></td></tr>
      <tr class="page-gap"><td></td></tr>
      <tr><td></td><td></td></tr>`)
    syncPhantomRowspans(root)
    // gap + header clone before real row 2, gap before real row 4: +3
    expect(cell(root, 'a').rowSpan).toBe(8)
    expect(cell(root, 'a').getAttribute('data-base-rowspan')).toBe('5')
    // c spans real rows 0-1: ends exactly at the first insertion point
    expect(cell(root, 'c').rowSpan).toBe(2)
    expect(cell(root, 'c').hasAttribute('data-base-rowspan')).toBe(false)
    // idempotent
    syncPhantomRowspans(root)
    expect(cell(root, 'a').rowSpan).toBe(8)
    for (const tr of root.querySelectorAll('tr.page-gap, tr.page-repeat-header')) tr.remove()
    syncPhantomRowspans(root)
    expect(cell(root, 'a').rowSpan).toBe(5)
    expect(cell(root, 'a').hasAttribute('data-base-rowspan')).toBe(false)
  })

  it('leaves tables without phantom rows alone', () => {
    const root = rootOf(`
      <tr><td id="a" rowspan="2"></td><td></td></tr>
      <tr><td></td></tr>`)
    syncPhantomRowspans(root)
    expect(cell(root, 'a').rowSpan).toBe(2)
    expect(cell(root, 'a').hasAttribute('data-base-rowspan')).toBe(false)
  })

  it('keeps a phantom row inside a crossing span to the free columns', () => {
    const root = rootOf(`
      <tr><td></td><td></td><td></td></tr>
      <tr><td id="a" rowspan="3"></td><td></td><td id="c" rowspan="3"></td></tr>
      <tr><td></td></tr>
      <tr class="page-gap"><td id="g" colspan="3"></td></tr>
      <tr class="page-repeat-header"><td id="h0"></td><td id="h1"></td><td id="h2"></td></tr>
      <tr><td></td></tr>
      <tr><td></td><td></td><td></td></tr>`)
    syncPhantomRowspans(root)
    expect(cell(root, 'a').rowSpan).toBe(5)
    // columns 0 and 2 are taken by the crossing cells: one free column in between
    expect(cell(root, 'g').colSpan).toBe(1)
    // the header cells of the taken columns leave the grid and paint over the crossing cells
    expect(['h0', 'h1', 'h2'].map((id) => over(root, id))).toEqual([true, false, true])
    expect(copies(root)).toEqual(['0-1', '2-3'])
    expect(cell(root, 'h1').classList.contains('page-rh-host')).toBe(true)
    expect(root.querySelectorAll('#h0').length).toBe(1)
    // no row reaches past the table's three columns
    for (const tr of root.querySelectorAll('tr')) {
      const own = Array.from(tr.cells)
        .filter((td) => !td.hidden)
        .reduce((n, td) => n + td.colSpan, 0)
      expect(own).toBeLessThanOrEqual(3)
    }
    syncPhantomRowspans(root)
    expect(cell(root, 'g').colSpan).toBe(1)
    expect(copies(root)).toEqual(['0-1', '2-3'])
    // the span no longer crosses: the phantom row takes the whole grid again
    cell(root, 'a').setAttribute('data-base-rowspan', '1')
    cell(root, 'c').setAttribute('data-base-rowspan', '1')
    syncPhantomRowspans(root)
    expect(cell(root, 'g').colSpan).toBe(3)
    expect(cell(root, 'g').hasAttribute('data-base-colspan')).toBe(false)
    expect([over(root, 'h0'), over(root, 'h2')]).toEqual([false, false])
    expect(copies(root)).toEqual([])
    expect(cell(root, 'h1').classList.contains('page-rh-host')).toBe(false)
  })

  it('places a later header clone row past the merges of the clone itself', () => {
    const root = rootOf(`
      <tr><td></td><td></td><td id="c" rowspan="3"></td></tr>
      <tr><td></td><td></td></tr>
      <tr class="page-gap"><td id="g" colspan="3"></td></tr>
      <tr class="page-repeat-header"><td id="p" rowspan="2"></td><td id="q"></td><td id="r"></td></tr>
      <tr class="page-repeat-header"><td id="s"></td><td id="t"></td></tr>
      <tr><td></td><td></td></tr>`)
    syncPhantomRowspans(root)
    expect(cell(root, 'g').colSpan).toBe(2)
    // column 2 is the crossing cell's; the second clone row starts at column 1
    expect(['p', 'q', 'r', 's', 't'].map((id) => over(root, id))).toEqual([
      false,
      false,
      true,
      false,
      true,
    ])
  })

  it('leaves a phantom row outside every span untouched', () => {
    const root = rootOf(`
      <tr><td id="a" rowspan="2"></td><td></td></tr>
      <tr><td></td></tr>
      <tr class="page-gap"><td id="g" colspan="2"></td></tr>
      <tr class="page-repeat-header"><td id="h0"></td><td id="h1"></td></tr>
      <tr><td></td><td></td></tr>`)
    syncPhantomRowspans(root)
    expect(cell(root, 'g').colSpan).toBe(2)
    expect(cell(root, 'g').hasAttribute('data-base-colspan')).toBe(false)
    expect([over(root, 'h0'), over(root, 'h1')]).toEqual([false, false])
  })
})

describe('overlay cut markers (read-only nested-table anchors)', () => {
  const rectOf = (top: number) => ({ top, height: 10 }) as DOMRect
  const wrapAt = (top: number): HTMLElement => {
    const wrap = document.createElement('div')
    wrap.getBoundingClientRect = () => rectOf(top)
    document.body.appendChild(wrap)
    return wrap
  }
  const anchorAt = (top: number): { node: Text; charOffset: number } => {
    const p = document.createElement('p')
    // empty text node: anchorTop falls back to the parent element's rect (jsdom has no Range rects)
    const node = document.createTextNode('')
    p.appendChild(node)
    p.getBoundingClientRect = () => rectOf(top)
    document.body.appendChild(p)
    return { node, charOffset: 0 }
  }

  it('creates one marker per anchor at the zoom-normalized offset', () => {
    const wrap = wrapAt(100)
    syncCutOverlays(wrap, [anchorAt(300), anchorAt(500)], 2)
    const layer = wrap.querySelector(':scope > .page-cut-overlays') as HTMLElement
    expect(layer).not.toBeNull()
    const marks = layer.querySelectorAll('.page-gap-cut.page-cut-overlay')
    expect(marks.length).toBe(2)
    expect((marks[0] as HTMLElement).style.top).toBe('100px')
    expect((marks[1] as HTMLElement).style.top).toBe('200px')
  })

  it('rebuild replaces markers; empty anchors remove the layer', () => {
    const wrap = wrapAt(0)
    syncCutOverlays(wrap, [anchorAt(50), anchorAt(60), anchorAt(70)], 1)
    syncCutOverlays(wrap, [anchorAt(80)], 1)
    const layer = wrap.querySelector('.page-cut-overlays') as HTMLElement
    expect(layer.children.length).toBe(1)
    expect((layer.children[0] as HTMLElement).style.top).toBe('80px')
    syncCutOverlays(wrap, [], 1)
    expect(wrap.querySelector('.page-cut-overlays')).toBeNull()
  })
})

describe('createLineRectsCache', () => {
  it('memoizes per element within one pass', () => {
    const rectsOf = createLineRectsCache()
    const el = document.createElement('p')
    const a = rectsOf(el, 1)
    expect(rectsOf(el, 1)).toBe(a)
    const other = document.createElement('p')
    expect(rectsOf(other, 1)).not.toBe(a)
  })
})

describe('clampCellBoxTops', () => {
  const boxAt = (pm: HTMLElement, top: number, height = 45): HTMLElement => {
    const cell = document.createElement('div')
    cell.className = 'doc-cell-boxes'
    const box = document.createElement('div')
    box.className = 'doc-textbox'
    box.getBoundingClientRect = () => ({ top, bottom: top + height, height, width: 100 }) as DOMRect
    cell.appendChild(box)
    pm.appendChild(cell)
    return box
  }

  it('pushes a box lifted above the paper top back to the edge; leaves on-page boxes alone', () => {
    const pm = document.createElement('div')
    const above = boxAt(pm, -62)
    const inside = boxAt(pm, 30)
    clampCellBoxTops(pm, 0, 1)
    expect(above.style.getPropertyValue('--page-float-dy')).toBe('62.0px')
    expect(inside.style.getPropertyValue('--page-float-dy')).toBe('')
  })

  it('is idempotent: a re-run against the already-shifted rect keeps the same dy', () => {
    const pm = document.createElement('div')
    const box = boxAt(pm, -62)
    clampCellBoxTops(pm, 0, 1)
    // after the translate the live rect reads at the paper top
    box.getBoundingClientRect = () => ({ top: 0, bottom: 45, height: 45, width: 100 }) as DOMRect
    clampCellBoxTops(pm, 0, 1)
    expect(box.style.getPropertyValue('--page-float-dy')).toBe('62.0px')
  })
})

describe('pinCellBoxesToPage', () => {
  const rect = (top: number, left: number, height: number, width: number) =>
    ({ top, left, bottom: top + height, right: left + width, height, width }) as DOMRect
  const pageBox = (
    pm: HTMLElement,
    top: number,
    left: number,
    data: Record<string, string>,
  ): HTMLElement => {
    const strut = document.createElement('div')
    strut.className = 'doc-cell-boxes doc-cell-boxes-page'
    const box = document.createElement('div')
    box.className = 'doc-textbox'
    Object.assign(box.dataset, { cellPage: '1', pageRelV: '1', ...data })
    box.getBoundingClientRect = () => rect(top, left, 108, 88)
    strut.appendChild(box)
    pm.appendChild(strut)
    return box
  }
  const paper = (): HTMLElement => {
    const pm = document.createElement('div')
    pm.style.paddingTop = '94px'
    pm.style.paddingLeft = '113px'
    pm.getBoundingClientRect = () => rect(0, 0, 3000, 794)
    return pm
  }

  it('moves a page-relative box from its cell origin to the page position and stamps the page', () => {
    const pm = paper()
    // first page: cell at y=172 hosts the avatar (page Y 67.7) and a full-width bar (page X 0.1)
    const avatar = pageBox(pm, 172 + 67.7, 113 + 22.3, {
      cellPageX: '22.3',
      cellPageY: '67.7',
      pageRelFrom: 'page',
    })
    const bar = pageBox(pm, 172 + 1.3, 113 + 0.1, {
      cellPageX: '0.1',
      cellPageY: '1.3',
      pageRelFrom: 'page',
      pageRelX: '1',
      pageRelXFrom: 'page',
    })
    // margin-relative X keeps the column origin (only a paper-edge X skips the margin)
    const marginX = pageBox(pm, 172 + 1.3, 113 + 40, {
      cellPageX: '30',
      cellPageY: '1.3',
      pageRelFrom: 'page',
      pageRelX: '1',
    })
    pinCellBoxesToPage(pm, 1)
    expect(avatar.style.getPropertyValue('--cell-page-dy')).toBe('-172.0px')
    expect(avatar.style.getPropertyValue('--cell-page-dx')).toBe('0.0px')
    expect(avatar.dataset.pinPage).toBe('0')
    expect(bar.style.getPropertyValue('--cell-page-dy')).toBe('-172.0px')
    expect(bar.style.getPropertyValue('--cell-page-dx')).toBe('-113.0px')
    expect(marginX.style.getPropertyValue('--cell-page-dx')).toBe('-10.0px')
  })

  it('adds the centered page offset (--page-cx) of the owning block', () => {
    const pm = paper()
    const box = pageBox(pm, 172 + 1.3, 60 + 113 + 0.1, {
      cellPageX: '0.1',
      cellPageY: '1.3',
      pageRelFrom: 'page',
      pageRelX: '1',
      pageRelXFrom: 'page',
    })
    box.parentElement!.style.setProperty('--page-cx', '60px')
    pinCellBoxesToPage(pm, 1)
    expect(box.style.getPropertyValue('--cell-page-dx')).toBe('-113.0px')
  })

  it('resolves against the paper of the page the box sits on; margin-relative Y adds that page top margin', () => {
    const pm = paper()
    const gap = makeGapEl({ ...m, marginTop: 80, marginLeft: 100 }, 'block')
    // gap bottom at 1300: the second paper starts at 1300 - 80
    gap.getBoundingClientRect = () => rect(1300 - 80 - GAP_BAND - 96, 0, 80 + GAP_BAND + 96, 794)
    pm.appendChild(gap)
    const box = pageBox(pm, 1500, 300, { cellPageX: '10', cellPageY: '20', pageRelFrom: 'margin' })
    pinCellBoxesToPage(pm, 1)
    // target top = 1220 + 80 + 20 = 1320; target left = 100 + 10
    expect(box.style.getPropertyValue('--cell-page-dy')).toBe('-180.0px')
    expect(box.style.getPropertyValue('--cell-page-dx')).toBe('-190.0px')
    expect(box.dataset.pinPage).toBe('1')
  })

  it('is idempotent: a re-run against the shifted rect keeps the shift', () => {
    const pm = paper()
    const box = pageBox(pm, 239.7, 135.3, {
      cellPageX: '22.3',
      cellPageY: '67.7',
      pageRelFrom: 'page',
    })
    pinCellBoxesToPage(pm, 1)
    box.getBoundingClientRect = () => rect(67.7, 135.3, 108, 88)
    pinCellBoxesToPage(pm, 1)
    expect(box.style.getPropertyValue('--cell-page-dy')).toBe('-172.0px')
  })

  it('clampCellBoxTops leaves page-positioned boxes alone', () => {
    const pm = paper()
    const box = pageBox(pm, -20, 0, { cellPageX: '0', cellPageY: '0', pageRelFrom: 'page' })
    clampCellBoxTops(pm, 0, 1)
    expect(box.style.getPropertyValue('--page-float-dy')).toBe('')
  })
})

describe('clampCellImageTops', () => {
  const cellImage = (pm: HTMLElement, imgTop: number, cellTop: number): HTMLElement => {
    const table = document.createElement('table')
    const cell = document.createElement('td')
    cell.style.border = '0'
    cell.style.padding = '0'
    cell.getBoundingClientRect = () => ({ top: cellTop, height: 80, width: 200 }) as DOMRect
    const img = document.createElement('img')
    img.dataset.cellLift = '1'
    img.style.marginTop = 'calc(-243.0px + var(--cell-lift,0px))'
    let lifted = 0
    // the live rect follows the applied lift, like the real layout
    img.getBoundingClientRect = () =>
      ({ top: imgTop + lifted, bottom: imgTop + lifted + 71, height: 71, width: 201 }) as DOMRect
    Object.defineProperty(img, 'lift', { set: (v: number) => (lifted = v) })
    cell.appendChild(img)
    table.appendChild(cell)
    pm.appendChild(table)
    return img
  }

  // mounted: jsdom computes the cell insets only for elements in the document
  const mounted = () => document.body.appendChild(document.createElement('div'))

  it('pushes a picture lifted above its cell top back to the edge; in-cell pictures stay', () => {
    const pm = mounted()
    const above = cellImage(pm, 440, 660)
    const inside = cellImage(pm, 700, 660)
    clampCellImageTops(pm, 1)
    expect(above.style.getPropertyValue('--cell-lift')).toBe('220.0px')
    expect(above.dataset.cellLiftDy).toBe('220')
    expect(inside.style.getPropertyValue('--cell-lift')).toBe('')
    pm.remove()
  })

  it('is idempotent against the already-lifted rect and scales by the zoom factor', () => {
    const pm = mounted()
    const img = cellImage(pm, 440, 660)
    clampCellImageTops(pm, 2)
    expect(img.style.getPropertyValue('--cell-lift')).toBe('110.0px')
    ;(img as unknown as { lift: number }).lift = 220
    clampCellImageTops(pm, 2)
    expect(img.style.getPropertyValue('--cell-lift')).toBe('110.0px')
    pm.remove()
  })
})

describe('alignTableGapFills', () => {
  /** paper at x=0, 816 wide; the gap cell follows its table's box */
  const pmWithFill = (cellLeft: number, cellWidth: number) => {
    const pm = document.createElement('div')
    pm.getBoundingClientRect = () => ({ left: 0, width: 816 }) as DOMRect
    const gap = makeGapEl(m, 'table', 2)
    const cell = gap.firstElementChild as HTMLElement
    cell.getBoundingClientRect = () => ({ left: cellLeft, width: cellWidth }) as DOMRect
    const fill = cell.firstElementChild as HTMLElement
    pm.appendChild(gap)
    return { pm, fill }
  }

  it('re-anchors the fill to the paper box (issue #174: indented full-width table)', () => {
    // table starts 32px right of the paper edge and spills past the right margin
    const { pm, fill } = pmWithFill(32, 794)
    alignTableGapFills(pm, 1)
    expect(fill.style.left).toBe('-32px')
    expect(fill.style.width).toBe('816px')
    expect(fill.style.right).toBe('auto')
  })

  it('widens a narrower-than-paper table band to the full paper width', () => {
    const { pm, fill } = pmWithFill(196, 424) // centered half-width table
    alignTableGapFills(pm, 1)
    expect(fill.style.left).toBe('-196px')
    expect(fill.style.width).toBe('816px')
  })

  it('divides zoomed rect deltas by the zoom factor', () => {
    const { pm, fill } = pmWithFill(64, 1588)
    pm.getBoundingClientRect = () => ({ left: 0, width: 1632 }) as DOMRect
    alignTableGapFills(pm, 2)
    expect(fill.style.left).toBe('-32px')
    expect(fill.style.width).toBe('816px')
  })

  it('is idempotent: the cell rect does not move with the fill styles', () => {
    const { pm, fill } = pmWithFill(32, 794)
    alignTableGapFills(pm, 1)
    alignTableGapFills(pm, 1)
    expect(fill.style.left).toBe('-32px')
    expect(fill.style.width).toBe('816px')
  })

  it('differing-width documents: the fill covers the table’s own centered page, not the paper', () => {
    // portrait page (816) centered on a landscape paper (1056): gap carries the page box
    const pm = document.createElement('div')
    pm.getBoundingClientRect = () => ({ left: 0, width: 1056 }) as DOMRect
    const gap = makeGapEl({ ...m, pageLeft: 120, pageWidth: 816 }, 'table', 2)
    const cell = gap.firstElementChild as HTMLElement
    cell.getBoundingClientRect = () => ({ left: 120 + 96, width: 624 }) as DOMRect
    pm.appendChild(gap)
    const fill = cell.firstElementChild as HTMLElement
    alignTableGapFills(pm, 1)
    expect(fill.style.left).toBe('-96px')
    expect(fill.style.width).toBe('816px')
  })
})

describe('page frames and sheets (differing-width documents, genoffice#246)', () => {
  const rect = (top: number, height: number, left = 0, width = 1056) =>
    ({ top, height, left, width, bottom: top + height, right: left + width }) as DOMRect
  /** wrap holding a paper and two gaps: page 0 (portrait) → page 1 (landscape) → page 2 (portrait) */
  const wrapEl = () => {
    const wrap = document.createElement('div')
    wrap.getBoundingClientRect = () => rect(0, 3000)
    const paper = document.createElement('div')
    paper.className = 'doc-page'
    paper.getBoundingClientRect = () => rect(0, 3000, 0, 1056)
    wrap.appendChild(paper)
    const g1 = makeGapEl({ ...m, pageLeft: 0, pageWidth: 1056 }, 'block')
    g1.getBoundingClientRect = () => rect(1000, 96 + GAP_BAND + 96)
    const g2 = makeGapEl({ ...m, pageLeft: 120, pageWidth: 816 }, 'block')
    g2.getBoundingClientRect = () => rect(2000, 96 + GAP_BAND + 96)
    paper.append(g1, g2)
    return wrap
  }

  it('derives each page’s box from the first page and the gaps’ next-page geometry', () => {
    const frames = pageFramesFromGaps(wrapEl(), 1, { left: 120, width: 816 })
    expect(frames).toHaveLength(3)
    expect(frames[0]).toEqual({ top: 0, bottom: 1096, left: 120, width: 816 })
    expect(frames[1]).toEqual({
      top: 1000 + 96 + GAP_BAND + 96 - 96,
      bottom: 2096,
      left: 0,
      width: 1056,
    })
    expect(frames[2]).toEqual({ top: 2000 + 96 + GAP_BAND, bottom: 3000, left: 120, width: 816 })
  })

  it('a boundary without page geometry (cut marker) keeps the page above it', () => {
    const wrap = wrapEl()
    const cut = makeGapEl(m, 'cut')
    cut.getBoundingClientRect = () => rect(1500, 0)
    wrap.firstElementChild!.appendChild(cut)
    const frames = pageFramesFromGaps(wrap, 1, { left: 120, width: 816 })
    expect(frames.map((f) => f.left)).toEqual([120, 0, 0, 120])
  })

  it('without a first frame the whole paper is the page', () => {
    const wrap = document.createElement('div')
    wrap.getBoundingClientRect = () => rect(0, 1056)
    const paper = document.createElement('div')
    paper.className = 'doc-page'
    paper.getBoundingClientRect = () => rect(0, 1056, 0, 816)
    wrap.appendChild(paper)
    expect(pageFramesFromGaps(wrap, 1)).toEqual([{ top: 0, bottom: 1056, left: 0, width: 816 }])
  })

  it('paints one sheet per page and clears the layer when the paper is uniform again', () => {
    const wrap = wrapEl()
    syncPageSheets(wrap, 1, { left: 120, width: 816 })
    const sheets = Array.from(wrap.querySelectorAll<HTMLElement>('.page-sheets > .page-sheet'))
    expect(sheets.map((s) => [s.style.left, s.style.width])).toEqual([
      ['120px', '816px'],
      ['0px', '1056px'],
      ['120px', '816px'],
    ])
    expect(sheets[0].style.top).toBe('0px')
    expect(sheets[0].style.height).toBe('1096px')
    syncPageSheets(wrap, 1, null)
    expect(wrap.querySelector('.page-sheets')).toBeNull()
  })
})

describe('alignGapHfStrips', () => {
  const STRIP_W = 600
  /** emulates layout: stylesheet centering (left:50% of a 786px gap + translateX(-50%))
   *  until inline left/transform pin the strip */
  const stripEl = (pm: HTMLElement): HTMLElement => {
    const el = document.createElement('div')
    el.className = 'page-gap-hf'
    el.getBoundingClientRect = () => {
      const left = el.style.left ? parseFloat(el.style.left) : 393
      const tx = el.style.transform === 'none' ? 0 : -STRIP_W / 2
      return { left: left + tx, width: STRIP_W } as DOMRect
    }
    pm.appendChild(el)
    return el
  }
  const pmEl = (): HTMLElement => {
    const pm = document.createElement('div')
    pm.getBoundingClientRect = () => ({ left: 0, width: 816 }) as DOMRect
    return pm
  }

  it('pins reused stylesheet-centered strips (left:50% + translateX(-50%)) before aligning', () => {
    const pm = pmEl()
    const strip = stripEl(pm)
    alignGapHfStrips(pm, 96, 1)
    expect(strip.style.transform).toBe('none')
    expect(strip.getBoundingClientRect().left).toBeCloseTo(96, 1)
  })

  it('is idempotent across widget reuse: a second pass leaves the pinned strip alone', () => {
    const pm = pmEl()
    const strip = stripEl(pm)
    alignGapHfStrips(pm, 96, 1)
    const left = strip.style.left
    alignGapHfStrips(pm, 96, 1)
    expect(strip.style.left).toBe(left)
    expect(strip.getBoundingClientRect().left).toBeCloseTo(96, 1)
  })

  it('re-anchors footnote areas and floating images from their gap’s origin (data-paper-x)', () => {
    // block gap starting 20px right of the paper edge (next section's narrower margin)
    const pm = pmEl()
    const gap = makeGapEl(
      { marginTop: 96, marginBottom: 96, marginLeft: 76, marginRight: 96 },
      'block',
    )
    gap.getBoundingClientRect = () => ({ left: 20, width: 796 }) as DOMRect
    pm.appendChild(gap)
    const notes = document.createElement('div')
    notes.className = 'page-gap-notes'
    notes.dataset.paperX = '216.0'
    notes.style.left = '216px'
    Object.defineProperty(notes, 'offsetParent', { get: () => gap })
    gap.appendChild(notes)
    alignGapHfStrips(pm, 96, 1)
    expect(notes.style.left).toBe('196px')
    alignGapHfStrips(pm, 96, 1)
    expect(notes.style.left).toBe('196px')
  })

  // A full-bleed cover section (w:pgMar left="0") ahead of body sections with real
  // margins: the canvas pads by the cover, so the body pages' strips must follow
  // their own section inset (--gap-ml), not the canvas target
  const COVER_ML = 0
  const BODY_ML = 113.4 // 1701 twips
  const INDENT = 48 // 720 twips
  const gapWithStrip = (
    pm: HTMLElement,
    metrics: Parameters<typeof makeGapEl>[0],
    kind: 'block' | 'inline',
  ) => {
    const gap = makeGapEl(metrics, kind)
    pm.appendChild(gap)
    const strip = stripEl(gap)
    return { gap, strip }
  }

  it('block gaps place the strips on the next section’s own left margin', () => {
    const pm = pmEl()
    const { strip } = gapWithStrip(
      pm,
      { marginTop: 96, marginBottom: 96, marginLeft: BODY_ML, marginRight: 94.5 },
      'block',
    )
    alignGapHfStrips(pm, COVER_ML, 1)
    expect(strip.getBoundingClientRect().left).toBeCloseTo(BODY_ML, 1)
  })

  it('mid-paragraph gaps in an indented paragraph keep the strips on the section margin, not the indent', () => {
    // inline gaps fold the host paragraph's paper offset (margin + indent) into
    // marginLeft so the gray band spans the paper; the strip must not inherit that
    const pm = pmEl()
    const { gap, strip } = gapWithStrip(
      pm,
      {
        marginTop: 96,
        marginBottom: 96,
        marginLeft: BODY_ML + INDENT,
        marginRight: 94.5,
        sectionMarginLeft: BODY_ML,
        sectionMarginRight: 94.5,
      },
      'inline',
    )
    expect(gap.style.marginLeft).toBe(`-${BODY_ML + INDENT}px`) // bleed unchanged
    expect(gap.style.getPropertyValue('--gap-ml')).toBe(`${BODY_ML}px`)
    alignGapHfStrips(pm, COVER_ML, 1)
    expect(strip.getBoundingClientRect().left).toBeCloseTo(BODY_ML, 1)
  })

  it('equal-margin landscape sections: the indent never leaks into the strip position', () => {
    // the pre-existing differing-width case (portrait + landscape, 1in margins):
    // strips at block and mid-paragraph gaps must agree
    const pm = pmEl()
    const ML = 96
    const block = gapWithStrip(
      pm,
      { marginTop: 96, marginBottom: 96, marginLeft: ML, marginRight: ML },
      'block',
    )
    const inline = gapWithStrip(
      pm,
      {
        marginTop: 96,
        marginBottom: 96,
        marginLeft: ML + INDENT,
        marginRight: ML,
        sectionMarginLeft: ML,
        sectionMarginRight: ML,
      },
      'inline',
    )
    alignGapHfStrips(pm, ML, 1)
    expect(block.strip.getBoundingClientRect().left).toBeCloseTo(ML, 1)
    expect(inline.strip.getBoundingClientRect().left).toBeCloseTo(ML, 1)
  })

  it('scales the section inset by the zoom factor', () => {
    // zoomed canvas: inline left is CSS px, the measured rect is screen px (×2)
    const pm = pmEl()
    const gap = makeGapEl(
      { marginTop: 96, marginBottom: 96, marginLeft: BODY_ML, marginRight: 94.5 },
      'block',
    )
    pm.appendChild(gap)
    const strip = document.createElement('div')
    strip.className = 'page-gap-hf'
    strip.getBoundingClientRect = () =>
      ({ left: (parseFloat(strip.style.left) || 0) * 2, width: STRIP_W * 2 }) as DOMRect
    strip.style.left = '0px'
    strip.style.transform = 'none'
    gap.appendChild(strip)
    alignGapHfStrips(pm, COVER_ML, 2)
    expect(parseFloat(strip.style.left)).toBeCloseTo(BODY_ML, 1)
    expect(strip.getBoundingClientRect().left).toBeCloseTo(BODY_ML * 2, 1)
  })

  it('section-break gaps: the outgoing footer keeps the previous section’s margin, the incoming header takes the next one’s', () => {
    // the gap between a full-bleed cover and the body hosts the cover's footer and
    // the body's header; only the header belongs on the body column
    const pm = pmEl()
    const gap = makeGapEl(
      { marginTop: 96, marginBottom: 96, marginLeft: BODY_ML, marginRight: 94.5 },
      'block',
    )
    pm.appendChild(gap)
    const footer = stripEl(gap)
    footer.style.setProperty('--hf-ml', `${COVER_ML}px`)
    const header = stripEl(gap)
    header.style.setProperty('--hf-ml', `${BODY_ML}px`)
    const legacy = stripEl(gap) // no --hf-ml: falls back to the gap's inset
    alignGapHfStrips(pm, COVER_ML, 1)
    expect(footer.getBoundingClientRect().left).toBeCloseTo(COVER_ML, 1)
    expect(header.getBoundingClientRect().left).toBeCloseTo(BODY_ML, 1)
    expect(legacy.getBoundingClientRect().left).toBeCloseTo(BODY_ML, 1)
  })

  it('table gap rows carry the section inset as well', () => {
    const tr = makeGapEl(
      {
        marginTop: 96,
        marginBottom: 96,
        marginLeft: BODY_ML,
        marginRight: 94.5,
        sectionMarginLeft: BODY_ML,
        sectionMarginRight: 94.5,
      },
      'table',
    )
    expect(tr.classList.contains('page-gap')).toBe(true)
    expect(tr.style.getPropertyValue('--gap-ml')).toBe(`${BODY_ML}px`)
    expect(tr.style.getPropertyValue('--gap-mr')).toBe('94.5px')
  })
})

describe('pageBorderStyleOf', () => {
  const margins = { marginTop: 1440, marginRight: 1080, marginBottom: 1440, marginLeft: 1080 }

  it('maps single lines to solid with the document color and page-edge inset', () => {
    const style = pageBorderStyleOf({
      ...margins,
      pageBorder: true,
      pageBorderProps: {
        offsetFrom: 'page',
        spacePt: 24,
        widthPt: 0.5,
        color: '80340D',
        sides: {
          top: { val: 'single', widthPt: 0.5, spacePt: 24, color: '80340D' },
          left: { val: 'single', widthPt: 0.5, spacePt: 24, color: '80340D' },
        },
      },
    })
    expect(style).not.toBeNull()
    expect(style!.sides.top).toEqual({ css: '1px solid #80340D', insetPx: 32 })
    expect(style!.sides.left).toEqual({ css: '1px solid #80340D', insetPx: 32 })
    expect(style!.sides.right).toBeUndefined()
    expect(style!.sides.bottom).toBeUndefined()
  })

  it('maps compound thin/thick lines to CSS double; an unflagged art val stays a solid line', () => {
    const style = pageBorderStyleOf({
      ...margins,
      pageBorder: true,
      pageBorderProps: {
        offsetFrom: 'page',
        spacePt: 24,
        widthPt: 3,
        sides: {
          top: { val: 'thinThickSmallGap', widthPt: 3, spacePt: 24 },
          bottom: { val: 'twistedLines1', widthPt: 2.25, spacePt: 24 },
        },
      },
    })
    expect(style!.sides.top!.css).toBe('8px double #000000')
    expect(style!.sides.bottom!.css).toBe('3px solid #000000')
  })

  describe('art borders', () => {
    const artSide = (val: string, color?: string) => ({
      val,
      widthPt: 16,
      spacePt: 24,
      art: true as const,
      ...(color ? { color } : {}),
    })
    const styleOf = (
      sides: NonNullable<Parameters<typeof pageBorderStyleOf>[0]['pageBorderProps']>['sides'],
    ) =>
      pageBorderStyleOf({
        ...margins,
        pageBorder: true,
        pageBorderProps: { offsetFrom: 'page', spacePt: 24, widthPt: 16, sides },
      })!

    it('stitch family: a 16pt-tall zigzag strip in the bitmap grey, tiled along the side', () => {
      const side = styleOf({ bottom: artSide('zigZagStitch') }).sides.bottom!
      expect(side.css).toBeUndefined()
      expect(side.insetPx).toBe(32)
      expect(side.art!.sizePx).toBe(21)
      expect(side.art!.backgroundRepeat).toBe('repeat-x')
      expect(side.art!.backgroundSize).toBe('21px 21px')
      const svg = decodeURIComponent(side.art!.backgroundImage)
      expect(svg).toContain('<polyline')
      expect(svg).toContain('stroke="#E2E2E2"')
      const strip = pageBorderArtStripStyle('bottom', side.art!)
      expect(strip).toMatchObject({ bottom: '0', left: '0', right: '0', height: '21px' })
      expect(strip.top).toBeUndefined()
    })

    it('pictogram families: dot rows in the main colour with the outline ink, vertical sides repeat-y', () => {
      const gems = styleOf({ left: artSide('gems') }).sides.left!
      expect(gems.art!.backgroundRepeat).toBe('repeat-y')
      const svg = decodeURIComponent(gems.art!.backgroundImage)
      expect(svg).toContain('<circle')
      expect(svg).toContain('fill="#BFBFBF"')
      expect(svg).toContain('stroke="#000000"')
      expect(pageBorderArtStripStyle('left', gems.art!)).toMatchObject({
        left: '0',
        top: '0',
        bottom: '0',
        width: '21px',
      })
      const cake = styleOf({ right: artSide('cakeSlice') }).sides.right!
      expect(decodeURIComponent(cake.art!.backgroundImage)).toContain('fill="#FEEDC9"')
      // an unknown pictogram name defaults to black dots
      const apples = styleOf({ top: artSide('apples') }).sides.top!
      expect(decodeURIComponent(apples.art!.backgroundImage)).toContain('fill="#000000"')
    })

    it('line-work families reuse CSS borders sized from the pattern height', () => {
      const sides = styleOf({
        top: artSide('handmade2'),
        right: artSide('whiteFlowers'),
        bottom: artSide('basicBlackDashes'),
        left: artSide('weavingAngles'),
      }).sides
      expect(sides.top).toEqual({ css: '11px double #000000', insetPx: 32 })
      expect(sides.right).toEqual({ css: '3px solid #000000', insetPx: 32 })
      expect(sides.bottom).toEqual({ css: '21px dashed #000000', insetPx: 32 })
      expect(sides.left).toEqual({ css: '11px double #000000', insetPx: 32 })
    })

    it('an explicit w:color recolours the pattern and drops the bitmap ink', () => {
      const side = styleOf({ top: artSide('gems', 'FF0000') }).sides.top!
      const svg = decodeURIComponent(side.art!.backgroundImage)
      expect(svg).toContain('fill="#FF0000"')
      expect(svg).not.toContain('stroke=')
      expect(styleOf({ top: artSide('handmade1', '1F497D') }).sides.top!.css).toBe(
        '11px double #1F497D',
      )
    })

    it('syncPageBorders draws the strip inside the box and keeps back borders out of the editor root', () => {
      const wrap = document.createElement('div')
      wrap.className = 'page-wrap'
      const paper = document.createElement('div')
      paper.className = 'doc-page'
      wrap.appendChild(paper)
      const rect = { top: 0, left: 0, width: 816, height: 1056, right: 816, bottom: 1056 }
      wrap.getBoundingClientRect = () => ({ ...rect, x: 0, y: 0, toJSON: () => rect })
      paper.getBoundingClientRect = wrap.getBoundingClientRect
      const style = styleOf({
        top: artSide('gems'),
        left: { val: 'single', widthPt: 1, spacePt: 24 },
      })
      syncPageBorders(wrap, style, 1)
      const box = wrap.querySelector('.page-border-overlays > .page-border-overlay') as HTMLElement
      expect(box.style.borderLeft).toBe('1px solid rgb(0, 0, 0)')
      expect(box.style.borderTop).toBe('')
      const strip = box.querySelector('.page-border-art') as HTMLElement
      expect(strip.style.height).toBe('21px')
      expect(strip.style.backgroundRepeat).toBe('repeat-x')
      syncPageBorders(wrap, { ...style, zOrder: 'back' }, 1)
      const layer = wrap.querySelector('.page-border-overlays') as HTMLElement
      expect(layer.parentElement).toBe(wrap)
      expect(paper.querySelector('.page-border-overlays')).toBeNull()
      expect(layer.classList.contains('page-border-overlays-back')).toBe(true)
      syncPageBorders(wrap, style, 1)
      expect(layer.classList.contains('page-border-overlays-back')).toBe(false)
      expect(wrap.querySelectorAll('.page-border-overlays').length).toBe(1)
      syncPageBorders(wrap, null, 1)
      expect(wrap.querySelector('.page-border-overlays')).toBeNull()
    })

    it('zOrder=back carries through to the style', () => {
      const style = pageBorderStyleOf({
        ...margins,
        pageBorder: true,
        pageBorderProps: {
          zOrder: 'back',
          spacePt: 24,
          widthPt: 16,
          sides: { top: artSide('stars') },
        },
      })
      expect(style!.zOrder).toBe('back')
      expect(styleOf({ top: artSide('stars') }).zOrder).toBeUndefined()
    })
  })

  it('offsetFrom=text measures the inset back from the margin edge', () => {
    const style = pageBorderStyleOf({
      ...margins,
      pageBorder: true,
      pageBorderProps: {
        offsetFrom: 'text',
        spacePt: 10,
        widthPt: 0.75,
        sides: { left: { val: 'single', widthPt: 0.75, spacePt: 10 } },
      },
    })
    // 1080 twips = 72px margin, minus 10pt (13.33px) space
    expect(style!.sides.left!.insetPx).toBeCloseTo(72 - (10 * 96) / 72, 5)
  })

  it('pageBorder without parse-side details falls back to a plain box', () => {
    const style = pageBorderStyleOf({ ...margins, pageBorder: true })
    for (const side of ['top', 'right', 'bottom', 'left'] as const) {
      expect(style!.sides[side]).toEqual({ css: '1px solid #000000', insetPx: 32 })
    }
  })

  it('display carries through and no border yields null', () => {
    const style = pageBorderStyleOf({
      ...margins,
      pageBorder: true,
      pageBorderProps: {
        display: 'firstPage',
        spacePt: 24,
        widthPt: 0.75,
        sides: { top: { val: 'single', widthPt: 0.75, spacePt: 24 } },
      },
    })
    expect(style!.display).toBe('firstPage')
    expect(pageBorderStyleOf({ ...margins, pageBorder: false })).toBeNull()
  })
  it('an auto-colored side stays black, never a sibling side color', () => {
    const style = pageBorderStyleOf({
      ...margins,
      pageBorder: true,
      pageBorderProps: {
        offsetFrom: 'page',
        spacePt: 24,
        widthPt: 0.75,
        color: 'FF0000',
        sides: {
          top: { val: 'single', widthPt: 0.75, spacePt: 24, color: 'FF0000' },
          bottom: { val: 'single', widthPt: 0.75, spacePt: 24 },
        },
      },
    })
    expect(style!.sides.top!.css).toBe('1px solid #FF0000')
    expect(style!.sides.bottom!.css).toBe('1px solid #000000')
  })
})

describe('rowFillAttrs', () => {
  it('measures the stored split extra against the rounded CSS height', () => {
    const fill = { 'data-row-fill': '1' }
    expect(rowFillAttrs(310.4, 10.4)).toEqual({
      style: 'height:310px',
      ...fill,
      'data-split-extra': '10.0',
    })
    expect(rowFillAttrs(309.6, 9.6)).toEqual({
      style: 'height:310px',
      ...fill,
      'data-split-extra': '10.0',
    })
    expect(rowFillAttrs(310.4)).toEqual({ style: 'height:310px', ...fill })
  })

  it('stamps the pad below the content with the extra it belongs to', () => {
    expect(rowFillAttrs(310.4, 10.4, 0, 7.26)).toMatchObject({
      'data-split-extra': '10.0',
      'data-split-pad': '7.3',
    })
    expect(rowFillAttrs(310.4, 10.4, 0, 0)['data-split-pad']).toBe('0.0')
    expect(rowFillAttrs(310.4, 0, 0, 7)['data-split-pad']).toBeUndefined()
    expect(rowFillAttrs(310.4, 10.4)['data-split-pad']).toBeUndefined()
  })

  // border-spacing 2px: the measured pitch is tr height + 2, so the tr gets the
  // pitch less the gap and the extra is measured against the pitch it renders
  it('takes the border-spacing gap out of a separate-borders row height', () => {
    expect(rowFillAttrs(310.4, 10.4, 2)).toEqual({
      style: 'height:308px',
      'data-row-fill': '1',
      'data-split-extra': '10.0',
    })
    expect(rowFillAttrs(310.4, 0, 2)).toEqual({ style: 'height:308px', 'data-row-fill': '1' })
  })
})

describe('split-row fill alignment', () => {
  it('top-aligns a filled row so the fill lands below the content', () => {
    // Word aligns per fragment; a centered tr would push every fragment down
    const css = readFileSync(
      join(dirname(fileURLToPath(import.meta.url)), '../src/renderer/styles.css'),
      'utf8',
    )
    const at = css.indexOf('.doc-table tr[data-row-fill] > td,')
    expect(at).toBeGreaterThan(-1)
    expect(css.slice(at, css.indexOf('}', at))).toMatch(/vertical-align: top !important;/)
  })
})

describe('rowGapPx', () => {
  const rect = (top: number, bottom: number) => () => ({ top, bottom }) as DOMRect
  const table = (collapse: string) => {
    const t = document.createElement('table')
    t.style.borderCollapse = collapse
    t.innerHTML =
      '<tbody><tr><td></td></tr><tr class="page-gap"><td></td></tr><tr><td></td></tr><tr><td></td></tr></tbody>'
    document.body.appendChild(t)
    t.getBoundingClientRect = rect(100, 401)
    const rows = Array.from(t.querySelectorAll('tr'))
    rows[0].getBoundingClientRect = rect(100.5, 150.5)
    rows[2].getBoundingClientRect = rect(150.5, 200.5)
    rows[3].getBoundingClientRect = rect(200.5, 400.5)
    return rows
  }

  it('gives an edge row of a collapsed table the outer half border', () => {
    const rows = table('collapse')
    expect(rowGapPx(rows[0])).toBe(0.5)
    expect(rowGapPx(rows[2])).toBe(0)
    expect(rowGapPx(rows[3])).toBe(0.5)
    expect(rowGapPx(rows[3], 2)).toBe(0.25)
  })

  it('keeps a last-row fill at the same height on every pass', () => {
    const natural = 97.73
    const want = 31.77
    let measured = natural
    let extra = 0
    const seen: string[] = []
    for (let pass = 0; pass < 4; pass++) {
      const target = measured - extra + want
      const attrs = rowFillAttrs(target, want, 0.5)
      seen.push(attrs.style)
      measured = parseFloat(attrs.style.slice('height:'.length)) + 0.5
      extra = parseFloat(attrs['data-split-extra']!)
    }
    expect(new Set(seen)).toEqual(new Set(['height:129px']))
  })
})

describe('leadDropsSpaceBefore', () => {
  const blocks = [{ section: 0 }, { section: 0 }, { section: 1 }, {}]
  it('drops the space-before of a page-leading block after a natural break', () => {
    expect(leadDropsSpaceBefore(blocks, 1)).toBe(true)
  })
  it('keeps it on the first block of a new section and of the document', () => {
    expect(leadDropsSpaceBefore(blocks, 2)).toBe(false)
    expect(leadDropsSpaceBefore(blocks, 0)).toBe(false)
  })
  it('treats an unset section as section 0', () => {
    expect(leadDropsSpaceBefore(blocks, 3)).toBe(false)
  })
})

describe('page-break-lead margin drop', () => {
  const css = readFileSync(
    join(dirname(fileURLToPath(import.meta.url)), '../src/renderer/styles.css'),
    'utf8',
  )
  it('is display-only: the measuring pass still sees the declared space-before', () => {
    expect(css).toMatch(
      /:where\(\.doc-page\):not\(\.measuring-natural\) \.page-break-lead,\s*\.page-break-lead:not\(\.doc-page \*\)\s*\{\s*margin-top: 0 !important;/,
    )
    expect(css).not.toMatch(/\n\.page-break-lead\s*\{/)
  })
})

describe('canvasZoomOf', () => {
  it('reads the zoom the host applies, not the caller fallback', () => {
    expect(canvasZoomOf({ style: { zoom: '0.84' } }, 1)).toBe(0.84)
    expect(canvasZoomOf({ style: { zoom: '1' } }, 0.84)).toBe(1)
  })
  it('an unset or unusable inline zoom is the unzoomed canvas', () => {
    expect(canvasZoomOf({ style: { zoom: '' } }, 0.84)).toBe(1)
    expect(canvasZoomOf({ style: { zoom: 'abc' } }, 0.84)).toBe(1)
  })
  it('without a host the fallback stands', () => {
    expect(canvasZoomOf(null, 0.84)).toBe(0.84)
  })
})

describe('a single shape rides the chrome rotator layer', () => {
  const rect = (top: number, height: number): DOMRect =>
    ({ top, height, bottom: top + height, left: 0, right: 100, width: 100 }) as DOMRect

  it('syncFloatShifts parks the canvas display shift on the rotator', () => {
    const pm = document.createElement('div')
    const wrapper = document.createElement('div')
    wrapper.className = 'doc-protected-floating'
    const rotator = document.createElement('div')
    rotator.className = 'box-rotator'
    const box = document.createElement('div')
    box.className = 'doc-textbox'
    rotator.append(box)
    wrapper.append(rotator)
    pm.append(wrapper)
    box.getBoundingClientRect = () => rect(50, 113)

    // virtual top 100 under origin 0: the box paints 50 px too high
    syncFloatShifts(pm, [{ el: box, top: 100 }], 0, 1)
    expect(rotator.style.getPropertyValue('--page-float-dy')).toBe('50.0px')
    // the box itself must stay unshifted inside the turning layer
    expect(box.style.getPropertyValue('--page-float-dy')).toBe('')
    expect(box.dataset.pageFloatDy).toBe('50')

    // idempotent: with the shift applied the rect already includes it
    box.getBoundingClientRect = () => rect(100, 113)
    syncFloatShifts(pm, [{ el: box, top: 100 }], 0, 1)
    expect(rotator.style.getPropertyValue('--page-float-dy')).toBe('50.0px')
  })

  it('measureBlocks finds the floating box nested under the rotator', async () => {
    const shapeXml = buildShapeParagraphXml({ prst: 'rect', withTextbox: true, id: 42 }).replace(
      '<wp:positionH relativeFrom="column"><wp:align>center</wp:align></wp:positionH>',
      '<wp:positionH relativeFrom="column"><wp:posOffset>500000</wp:posOffset></wp:positionH>',
    )
    const parsed = await parseDocx(await buildDocx({ bodyXml: shapeXml }))
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: blocksToPmDoc(parsed.blocks) as never,
    })
    let pos = -1
    editor.state.doc.descendants((node, at) => {
      if (pos === -1 && node.type.name === 'docProtected' && node.attrs.textboxes) pos = at
      return true
    })
    editor.view.dispatch(editor.state.tr.setSelection(NodeSelection.create(editor.state.doc, pos)))
    setFloatingWrap(editor, 'front')
    const wrapper = editor.view.nodeDOM(pos) as HTMLElement
    const boxEl = wrapper.querySelector('.doc-textbox') as HTMLElement
    expect(wrapper.classList.contains('doc-protected-floating')).toBe(true)
    wrapper.getBoundingClientRect = () => rect(0, 0)
    boxEl.getBoundingClientRect = () => rect(120, 113)

    const measured = measureBlocks(editor.view.dom as HTMLElement, 0, 1)
    const found = measured.floats.filter((f) => f.el === boxEl)
    expect(found).toHaveLength(1)
    expect(found[0].top).toBe(120)
    expect(found[0].height).toBe(113)
    editor.destroy()
  })
})

// Word probe 2026-11-26: six 40.5pt rows, columns merged over all six with one
// 12pt line (or nine), the page turning after row 1 to 5
describe('vertically merged cell across a page cut', () => {
  const lines = (n: number) =>
    Array.from({ length: n }, (_, i) => ({ top: i * 12, bottom: i * 12 + 12 }))

  it('aligns inside the part above the cut, not over the whole merge', () => {
    // cut after row 3 of 6: Word centres the line 54.7pt down the 121.4pt part
    expect(cutSpanPlacement('middle', 121.4, lines(1))).toEqual({ fit: 1, lead: 54.7 })
    expect(cutSpanPlacement('bottom', 121.4, lines(1))).toEqual({ fit: 1, lead: 121.4 - 12 })
    expect(cutSpanPlacement('top', 121.4, lines(1))).toEqual({ fit: 1, lead: 0 })
  })

  it('keeps the blocks that fit above the cut and aligns those', () => {
    // nine lines over an 80.9pt part: six stay (4.45pt lead when centred), three move on
    const placed = cutSpanPlacement('middle', 80.9, lines(9))
    expect(placed.fit).toBe(6)
    expect(placed.lead).toBeCloseTo(4.45, 2)
    expect(cutSpanPlacement('bottom', 80.9, lines(9)).lead).toBeCloseTo(8.9, 2)
    expect(cutSpanPlacement('top', 80.9, lines(9))).toEqual({ fit: 6, lead: 0 })
  })

  it('moves everything on when not even the first block fits', () => {
    expect(cutSpanPlacement('middle', 10, lines(2))).toEqual({ fit: 0, lead: 5 })
  })

  const box = (el: Element, top: number, height: number, offsetTop = top) => {
    Object.defineProperty(el, 'offsetHeight', { configurable: true, value: height })
    Object.defineProperty(el, 'offsetTop', { configurable: true, value: offsetTop })
    el.getBoundingClientRect = () =>
      ({ top, bottom: top + height, height, left: 0, right: 0, width: 0, x: 0, y: top }) as DOMRect
  }
  const build = (align: string, paras: number) => {
    const root = document.createElement('div')
    root.innerHTML =
      '<table><tbody>' +
      `<tr><td>a</td><td rowspan="4" style="padding: 0; vertical-align: ${align}">` +
      '<p>x</p>'.repeat(paras) +
      '</td></tr><tr><td>b</td></tr><tr><td>c</td></tr><tr><td>d</td></tr></tbody></table>'
    document.body.appendChild(root)
    const rows = Array.from(root.querySelectorAll('tr'))
    rows.forEach((tr, i) => box(tr, 100 + i * 40, 40))
    const td = root.querySelector<HTMLElement>('td[rowspan]')!
    box(td, 100, 160)
    Array.from(td.children).forEach((p, i) => box(p, 0, 12, i * 12))
    return { root, td }
  }

  it('stamps a merged cell the page turns inside, between two of its rows', () => {
    const { root, td } = build('middle', 1)
    stampCutSpansAt(root, [180], (y) => y)
    expect(td.hasAttribute('data-vm-cut')).toBe(true)
    expect(td.style.getPropertyValue('--vm-lead')).toBe('34.0px')
    expect(td.style.getPropertyValue('--vm-gap')).toBe('0.0px')
    expect(td.children[0].getAttribute('data-vm-part')).toBe('fit')
    // the turn moved away: the stamp goes
    stampCutSpansAt(root, [400], (y) => y)
    expect(td.hasAttribute('data-vm-cut')).toBe(false)
    expect(td.style.getPropertyValue('--vm-lead')).toBe('')
    expect(td.children[0].hasAttribute('data-vm-part')).toBe(false)
    root.remove()
  })

  it('stamps the live editor with its DOM observer stopped', () => {
    const { root, td } = build('middle', 1)
    const calls: string[] = []
    const domObserver = {
      stop: () => calls.push('stop'),
      start: () => calls.push(td.hasAttribute('data-vm-cut') ? 'start after stamp' : 'start'),
    }
    Object.assign(root, { editor: { view: { domObserver } } })
    stampCutSpansAt(root, [180], (y) => y)
    expect(calls).toEqual(['stop', 'start after stamp'])
    root.remove()
  })

  it('marks the blocks that open the next page and how far they move', () => {
    const { root, td } = build('top', 5)
    stampCutSpansAt(root, [140], (y) => y)
    expect(Array.from(td.children).map((p) => p.getAttribute('data-vm-part'))).toEqual([
      'fit',
      'fit',
      'fit',
      'over',
      'over',
    ])
    // the fourth block sits 36px down the cell and the next part starts at 40px
    expect(td.style.getPropertyValue('--vm-over')).toBe('4.0px')
    root.remove()
  })

  it('leaves a cell alone when the turn falls inside a row or the cell is top-aligned and fits', () => {
    const inside = build('middle', 1)
    stampCutSpansAt(inside.root, [150], (y) => y)
    expect(inside.td.hasAttribute('data-vm-cut')).toBe(false)
    inside.root.remove()
    const top = build('top', 1)
    stampCutSpansAt(top.root, [180], (y) => y)
    expect(top.td.hasAttribute('data-vm-cut')).toBe(false)
    top.root.remove()
  })

  it('applies the shifts outside the measuring state and drops the gap in the preview clone', () => {
    const css = readFileSync(
      join(dirname(fileURLToPath(import.meta.url)), '../src/renderer/styles.css'),
      'utf8',
    )
    expect(css).toMatch(
      /:where\(\.doc-page\):not\(\.measuring-natural\) \[data-vm-cut\] > \[data-vm-part='over'\],\s*\[data-vm-cut\]:not\(\.doc-page \*\) > \[data-vm-part='over'\] \{\s*translate: 0 calc\(var\(--vm-over, 0px\) \+ var\(--vm-gap, 0px\)\);/,
    )
    expect(css).toMatch(/\.pv-clip \[data-vm-cut\] \{\s*--vm-gap: 0px !important;/)
  })
})
