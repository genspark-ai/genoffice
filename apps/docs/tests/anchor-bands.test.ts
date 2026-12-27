import { describe, expect, it } from 'vitest'
import {
  droppedLeadSpacePx,
  gapLedgerOf,
  syncAnchorBands,
  syncFloatShifts,
} from '../src/renderer/editor/pagination-gaps'
import type { PageCut } from '../src/renderer/pagination-cuts'

const rectOf = (top: number, height: number) =>
  ({ top, bottom: top + height, height, width: 100, left: 0, right: 100 }) as DOMRect

/** floating anchor wrapper with a line strut and wrapTopAndBottom band data */
const wrapperOf = (bands: string, lineH = 20): HTMLElement => {
  const el = document.createElement('div')
  el.className = 'doc-protected doc-protected-textboxes doc-protected-floating'
  if (bands) {
    const bottoms = bands.split(' ').map((s) => parseInt(s.split(':')[1], 10))
    el.dataset.band = String(Math.max(...bottoms))
    el.dataset.bands = bands
    el.style.minHeight = `${el.dataset.band}px`
  }
  const strut = document.createElement('div')
  strut.className = 'doc-anchor-strut'
  strut.getBoundingClientRect = () => rectOf(0, lineH)
  el.appendChild(strut)
  return el
}

describe('syncAnchorBands', () => {
  it('collapses a run onto anchor lines + the band union (photo wall)', () => {
    const pm = document.createElement('div')
    // side-by-side photos overlap vertically: coverage counts their union, so
    // the second anchor's line still slips in above the first photo row
    const w1 = wrapperOf('32:150 33:152 477:508')
    const w2 = wrapperOf('0:126 353:448')
    pm.append(w1, w2)
    syncAnchorBands(pm, 1)
    // w2's line [20,40) only grazes w1's band at 32 (8px < half a line): it
    // stays one line below w1, and w2 extends to the union bottom 508
    expect(w1.style.minHeight).toBe('20px')
    expect(w2.style.minHeight).toBe('488px')
  })

  it('pushes an anchor line below bands that cover it (Word band exclusion)', () => {
    const pm = document.createElement('div')
    const w1 = wrapperOf('10:327')
    const w2 = wrapperOf('0:100')
    pm.append(w1, w2)
    syncAnchorBands(pm, 1)
    // w2's line [20,40) is fully inside w1's band: its origin moves to 327
    expect(w1.style.minHeight).toBe('327px')
    expect(w2.style.minHeight).toBe('100px')
  })

  it('drops a pushed anchor line below every band, not into a row gap', () => {
    const pm = document.createElement('div')
    // one paragraph holding a whole page of photo rows: the gaps between the
    // rows are not slots for the next paragraph (Word resumes below them all)
    const w1 = wrapperOf('28:163 185:735 754:907')
    const w2 = wrapperOf('0:100')
    pm.append(w1, w2)
    syncAnchorBands(pm, 1)
    expect(w1.style.minHeight).toBe('907px')
    expect(w2.style.minHeight).toBe('100px')
  })

  it('gives an anchor line holding an inline drawing the height of the drawing', () => {
    const pm = document.createElement('div')
    const w1 = wrapperOf('')
    w1.dataset.inlineH = '120'
    const w2 = wrapperOf('0:50')
    pm.append(w1, w2)
    syncAnchorBands(pm, 1)
    expect(w1.style.minHeight).toBe('120px')
    expect(w2.style.minHeight).toBe('50px')
  })

  it('gives a wrapper its inline drawing height back once the run dissolves', () => {
    const pm = document.createElement('div')
    const w1 = wrapperOf('')
    w1.dataset.inlineH = '120'
    w1.style.minHeight = '120px'
    const w2 = wrapperOf('100:130')
    pm.append(w1, w2)
    syncAnchorBands(pm, 1)
    expect(w1.style.minHeight).toBe('120px')
    expect(w1.dataset.bandAdj).toBe('120')
    w2.remove()
    syncAnchorBands(pm, 1)
    expect(w1.dataset.bandAdj).toBeUndefined()
    expect(w1.style.minHeight).toBe('120px')
  })

  it('takes over a top pad the wrap pass had marked as its own', () => {
    const pm = document.createElement('div')
    const w1 = wrapperOf('0:100')
    const strut = w1.querySelector<HTMLElement>('.doc-anchor-strut')!
    strut.style.paddingTop = '100px'
    strut.getBoundingClientRect = () => rectOf(0, 120)
    strut.dataset.obsDrop = '100.0px'
    pm.append(w1)
    syncAnchorBands(pm, 1)
    expect(strut.style.paddingTop).toBe('100px')
    expect(strut.dataset.obsDrop).toBeUndefined()
  })

  it("clears a lone wrapper's own drop once it joins a run", () => {
    const pm = document.createElement('div')
    const w1 = wrapperOf('0:100')
    pm.append(w1)
    syncAnchorBands(pm, 1)
    const strut = w1.querySelector<HTMLElement>('.doc-anchor-strut')!
    expect(strut.style.paddingTop).toBe('100px')
    pm.append(wrapperOf('0:50'))
    syncAnchorBands(pm, 1)
    expect(strut.style.paddingTop).toBe('')
  })

  it('drops the anchor line below its own band when the band cuts into it', () => {
    const pm = document.createElement('div')
    // a 1.5pt rule 8pt into a 20px line (converter divider paragraphs)
    const w1 = wrapperOf('11:13')
    pm.append(w1)
    syncAnchorBands(pm, 1)
    expect(w1.style.minHeight).toBe('13px')
    expect(w1.querySelector<HTMLElement>('.doc-anchor-strut')!.style.paddingTop).toBe('13px')
    // idempotent: the padding is not part of the line on the next pass
    const strut = w1.querySelector<HTMLElement>('.doc-anchor-strut')!
    strut.getBoundingClientRect = () => rectOf(0, 33)
    syncAnchorBands(pm, 1)
    expect(strut.style.paddingTop).toBe('13px')
  })

  it('keeps the anchor line above a band that starts below it', () => {
    const pm = document.createElement('div')
    const w1 = wrapperOf('25:27')
    const w2 = wrapperOf('-5:-3')
    pm.append(w1)
    syncAnchorBands(pm, 1)
    expect(w1.querySelector<HTMLElement>('.doc-anchor-strut')!.style.paddingTop).toBe('')
    pm.append(w2)
    syncAnchorBands(pm, 1)
    expect(w2.querySelector<HTMLElement>('.doc-anchor-strut')!.style.paddingTop).toBe('')
  })

  it('tests the band against the text box only in Word 2013+ layout', () => {
    // 1.5x line: the text box is the top two thirds; a band in the extra
    // leading below it pushes in Word 2010 layout but not in Word 2013+
    const w1 = wrapperOf('22:24', 30)
    w1.querySelector<HTMLElement>('.doc-anchor-strut')!.style.setProperty('--doc-line-mult', '1.5')
    const pm = document.createElement('div')
    pm.append(w1)
    syncAnchorBands(pm, 1, true)
    expect(w1.querySelector<HTMLElement>('.doc-anchor-strut')!.style.paddingTop).toBe('')
    syncAnchorBands(pm, 1, false)
    expect(w1.querySelector<HTMLElement>('.doc-anchor-strut')!.style.paddingTop).toBe('24px')
  })

  it('reads a style-level line multiple through the computed style', () => {
    const sheet = document.createElement('style')
    sheet.textContent = '[data-style="Divider"] { --doc-line-mult: 1.5 }'
    const w1 = wrapperOf('22:24', 30)
    const strut = w1.querySelector<HTMLElement>('.doc-anchor-strut')!
    strut.dataset.style = 'Divider'
    const pm = document.createElement('div')
    pm.append(w1)
    document.head.append(sheet)
    document.body.append(pm)
    try {
      syncAnchorBands(pm, 1, true)
      expect(strut.style.paddingTop).toBe('')
      syncAnchorBands(pm, 1, false)
      expect(strut.style.paddingTop).toBe('24px')
    } finally {
      sheet.remove()
      pm.remove()
    }
  })

  it('leaves side-room bands alone', () => {
    const pm = document.createElement('div')
    const w1 = wrapperOf('0:100')
    w1.dataset.bandBeside = '1'
    pm.append(w1)
    syncAnchorBands(pm, 1)
    expect(w1.querySelector<HTMLElement>('.doc-anchor-strut')!.style.paddingTop).toBe('')
  })

  it('restores a single wrapper to its own band after a run dissolves', () => {
    const pm = document.createElement('div')
    const w1 = wrapperOf('0:300')
    w1.dataset.bandAdj = '0'
    w1.style.minHeight = '0px'
    pm.append(w1)
    syncAnchorBands(pm, 1)
    expect(w1.style.minHeight).toBe('300px')
    expect(w1.dataset.bandAdj).toBeUndefined()
  })
})

describe('syncFloatShifts with in-table gaps', () => {
  it('counts gap rows inside tables when shifting floats below them', () => {
    const pm = document.createElement('div')
    pm.getBoundingClientRect = () => rectOf(0, 1000)
    const table = document.createElement('table')
    const gapRow = document.createElement('tr')
    gapRow.className = 'page-gap page-gap-inline page-gap-table'
    gapRow.getBoundingClientRect = () => rectOf(200, 100)
    table.appendChild(gapRow)
    const wrap = document.createElement('div')
    wrap.className = 'doc-protected doc-protected-floating'
    const box = document.createElement('div')
    box.className = 'doc-textbox'
    box.getBoundingClientRect = () => rectOf(250, 50)
    wrap.appendChild(box)
    pm.append(table, wrap)
    // virtual top 250 lies below the gap cut at v=200: the box shifts down by
    // the in-table gap height so it does not resolve one page too high
    syncFloatShifts(pm, [{ el: box, top: 250 }], 0, 1)
    expect(box.style.getPropertyValue('--page-float-dy')).toBe('100.0px')
  })
})

describe('syncAnchorBands lifts the next anchor picture into the band', () => {
  const rect = (left: number, top: number, width: number, height: number) =>
    ({ left, top, width, height, right: left + width, bottom: top + height }) as DOMRect
  /** wrapper of three behind-text photos: a side-by-side pair from 4px and a third at 402px on the left */
  const gridWrapper = (): HTMLElement => {
    const el = document.createElement('div')
    el.className = 'doc-protected doc-protected-textboxes doc-protected-floating'
    el.dataset.band = '777'
    el.dataset.bands = '402:777 4:378 4:378'
    el.style.minHeight = '777px'
    el.getBoundingClientRect = () => rect(0, 0, 717, 777)
    const strut = document.createElement('div')
    strut.className = 'doc-anchor-strut'
    strut.getBoundingClientRect = () => rect(0, 0, 717, 15)
    el.appendChild(strut)
    for (const [x, y, h] of [
      [0, 402, 375],
      [369, 4, 374],
      [0, 4, 374],
    ]) {
      const box = document.createElement('div')
      box.className = 'doc-textbox'
      box.getBoundingClientRect = () => rect(x, y, 350, h)
      el.appendChild(box)
    }
    return el
  }
  const floatImage = (): HTMLElement => {
    const el = document.createElement('div')
    el.className = 'doc-protected img-wrap-tight-right'
    el.style.marginTop = '3.3px'
    return el
  }

  it('hangs the picture one line below where the previous anchor line lands', () => {
    const pm = document.createElement('div')
    const w = gridWrapper()
    const f = floatImage()
    pm.append(w, f)
    syncAnchorBands(pm, 1)
    // the wrapper's line is blocked on both sides until 378, lands at 390 (26 x 15);
    // the next paragraph starts at 405: margin 3.3 - (777 - 405)
    expect(f.style.marginTop).toBe('-368.7px')
    expect(f.dataset.anchorLiftBase).toBe('3.3')
    syncAnchorBands(pm, 1)
    expect(f.style.marginTop).toBe('-368.7px')
  })

  it('leaves a picture whose anchor line falls below the band alone', () => {
    const pm = document.createElement('div')
    const w = gridWrapper()
    w.dataset.band = '380'
    w.style.minHeight = '380px'
    const f = floatImage()
    pm.append(w, f)
    syncAnchorBands(pm, 1)
    expect(f.style.marginTop).toBe('3.3px')
  })
})

describe('syncFloatShifts keeps a flow box on its anchor page', () => {
  const rectOf2 = (top: number, height: number) =>
    ({ top, height, bottom: top + height, left: 0, right: 100, width: 100 }) as DOMRect
  const gap = {
    kind: 'page' as const,
    heightPx: 400,
    marginBottomPx: 0,
    marginTopPx: 0,
    marginLeftPx: 0,
    pullUpPx: 0,
    repeatHeaderPx: 0,
    flowTopPx: 30,
  }
  // cover paragraph (0..30) ends in a section break: page 1 keeps 770 px of
  // blank body below it, page 2 starts at virtual 30
  const cuts = [
    { start: 0, end: 30, padPx: 770, gapOffsetPx: 0, flowOffsetPx: 0 },
    { start: 30, end: 830, padPx: 0, gap, gapOffsetPx: 400, flowOffsetPx: 400 },
  ] as unknown as PageCut[]
  const setup = (boxTop: number) => {
    const pm = document.createElement('div')
    pm.getBoundingClientRect = () => rectOf2(0, 2000)
    const wrap = document.createElement('div')
    wrap.className = 'doc-protected doc-protected-floating'
    const box = document.createElement('div')
    box.className = 'doc-textbox'
    box.getBoundingClientRect = () => rectOf2(boxTop, 100)
    wrap.appendChild(box)
    pm.append(wrap)
    return { pm, box }
  }

  it('a title box offset past the section break stays on the cover page', () => {
    const { pm, box } = setup(458)
    syncFloatShifts(pm, [{ el: box, top: 458, height: 100, anchorTop: 0 }], 0, 1, 0, {
      cuts,
      carries: [],
    })
    expect(box.style.getPropertyValue('--page-float-dy')).toBe('')
  })

  it('a box the anchor page cannot hold still walks to its virtual page', () => {
    const { pm, box } = setup(900)
    syncFloatShifts(pm, [{ el: box, top: 900, height: 100, anchorTop: 0 }], 0, 1, 0, {
      cuts,
      carries: [],
    })
    expect(box.style.getPropertyValue('--page-float-dy')).toBe('400.0px')
  })

  it('a wrapNone box never leaves its anchor page', () => {
    const { pm, box } = setup(900)
    syncFloatShifts(
      pm,
      [{ el: box, top: 900, height: 100, anchorTop: 0, noSpill: true }],
      0,
      1,
      0,
      { cuts, carries: [] },
    )
    expect(box.style.getPropertyValue('--page-float-dy')).toBe('')
  })
})

describe('a page lead that drops its space before (genoffice#3320)', () => {
  const rectOf3 = (top: number, height: number) =>
    ({ top, height, bottom: top + height, left: 0, right: 100, width: 100 }) as DOMRect
  it('drops the part of the margin the previous space after does not cover', () => {
    const prev = document.createElement('p')
    prev.style.marginBottom = '6px'
    const lead = document.createElement('p')
    lead.style.marginTop = '20px'
    document.body.append(prev, lead)
    // margins collapsed to the larger one in the measured flow
    expect(droppedLeadSpacePx(lead, prev, 20)).toBe(14)
    // the boxes' screen positions play no part (columns, display shifts)
    expect(droppedLeadSpacePx(lead, undefined, 20)).toBe(0)
    // no measured space (the block before is page-anchored): margins alone
    expect(droppedLeadSpacePx(lead, prev, undefined)).toBe(14)
    lead.style.marginTop = '4px'
    expect(droppedLeadSpacePx(lead, prev, 6)).toBe(0)
    expect(droppedLeadSpacePx(lead, prev, undefined)).toBe(0)
    prev.remove()
    lead.remove()
  })

  it('reaches the ledger for a block gap', () => {
    const metrics = { marginTop: 96, marginBottom: 96, marginLeft: 90, marginRight: 90 }
    const el = document.createElement('p')
    const [fact] = gapLedgerOf([{ el, page: 1, metrics, suppressLeadMt: true, leadDropPx: 14 }], [])
    expect(fact.leadDropPx).toBe(14)
  })

  it('a text box on a later page stays on its anchor', () => {
    const gap = {
      kind: 'block' as const,
      heightPx: 200,
      marginBottomPx: 0,
      marginTopPx: 0,
      marginLeftPx: 0,
      pullUpPx: 0,
      repeatHeaderPx: 0,
      leadDropPx: 20,
      flowTopPx: 780,
    }
    const cuts = [
      { start: 0, end: 800, padPx: 0, gapOffsetPx: 0, flowOffsetPx: 0 },
      { start: 800, end: 1600, padPx: 0, gap, gapOffsetPx: 180, flowOffsetPx: 180 },
    ] as unknown as PageCut[]
    const pm = document.createElement('div')
    pm.getBoundingClientRect = () => rectOf3(0, 3000)
    const widget = document.createElement('div')
    widget.className = 'page-gap'
    widget.dataset.leadDrop = '20.0'
    widget.getBoundingClientRect = () => rectOf3(780, 200)
    const wrap = document.createElement('div')
    wrap.className = 'doc-protected doc-protected-floating'
    const box = document.createElement('div')
    box.className = 'doc-textbox'
    // measured at 1000 with the lead's margin in the flow; drawn 20 px higher
    box.getBoundingClientRect = () => rectOf3(1000 - 20 + 200, 100)
    wrap.appendChild(box)
    pm.append(widget, wrap)
    const floats = [{ el: box, top: 1000, height: 100, anchorTop: 900 }]
    syncFloatShifts(pm, floats, 0, 1, 0, { cuts, carries: [] })
    expect(box.style.getPropertyValue('--page-float-dy')).toBe('')
    // the DOM walk agrees
    syncFloatShifts(pm, floats, 0, 1)
    expect(box.style.getPropertyValue('--page-float-dy')).toBe('')
  })
})
