// @vitest-environment jsdom
import { describe, expect, it } from 'vitest'
import type { EditorView } from '@tiptap/pm/view'
import {
  recordColumnFlowHeights,
  settleColumnFlowHeights,
  syncColumnTableFlow,
} from '../src/renderer/editor/column-layout'

/** a table painted through columns: `rows` real rows, a row of `seamPx` between
 *  its two parts and a page gap row over the paper */
function columnTable(rows: number, seamPx: number) {
  const pm = document.createElement('div')
  const table = document.createElement('table')
  table.className = 'doc-col-block doc-col-table'
  const tbody = document.createElement('tbody')
  const heights = new Map<HTMLElement, number>()
  const row = (cls = '') => {
    const tr = document.createElement('tr')
    tr.className = cls
    tr.appendChild(document.createElement('td'))
    tr.getBoundingClientRect = () => ({ height: heights.get(tr) ?? 0 }) as DOMRect
    tbody.appendChild(tr)
    return tr
  }
  const real = Array.from({ length: rows }, () => row())
  const seam = row('doc-col-seam doc-col-seam-open')
  ;(seam.firstElementChild as HTMLElement).style.height = `${seamPx}px`
  // cut by its track, a seam row's box says nothing: its given height counts
  heights.set(seam, 9999)
  const gap = row('page-gap page-gap-table page-gap-coltable')
  heights.set(gap, 124)
  table.appendChild(tbody)
  pm.appendChild(table)
  document.body.appendChild(pm)
  const paint = (rowPx: number) => real.forEach((tr) => heights.set(tr, rowPx))
  // where the last row ends on screen, from the top of the table
  let bottom = 560
  const end = (px: number) => (bottom = px)
  table.getBoundingClientRect = () => ({ top: 0, width: 0 }) as DOMRect
  const last = real[real.length - 1]
  last.getBoundingClientRect = () =>
    ({ height: heights.get(last) ?? 0, top: bottom - 28, bottom, left: 0, right: 100 }) as DOMRect
  return { view: { dom: pm } as unknown as EditorView, pm, table, paint, end }
}

const held = (table: HTMLElement) => table.style.getPropertyValue('--ct-rows-h')

describe('a table painted through columns keeps its rows at their zoom-1 height under the canvas zoom', () => {
  it('holds the rows that lay out shorter under the zoom, the rows between the parts included', () => {
    const { view, table, paint } = columnTable(20, 40)
    paint(28)
    recordColumnFlowHeights(view)
    expect(held(table)).toBe('')
    // 1px borders snapped to one device pixel at 70% on a 2x display: 0.3px a row
    paint(27.7 * 0.7)
    settleColumnFlowHeights(view, 0.7)
    expect(held(table)).toBe('600px')
    // any zoom, not one constant
    paint(27.8 * 1.3)
    settleColumnFlowHeights(view, 1.3)
    expect(held(table)).toBe('600px')
  })

  it('leaves rows alone that the zoom keeps or makes taller, and at zoom 1', () => {
    const { view, table, paint, end } = columnTable(20, 40)
    paint(28)
    recordColumnFlowHeights(view)
    paint(28 * 0.5)
    settleColumnFlowHeights(view, 0.5)
    expect(held(table)).toBe('')
    // nothing makes a row shorter: the table takes the difference out of the flow below it
    paint(28.4 * 0.7)
    end(568 * 0.7)
    settleColumnFlowHeights(view, 0.7)
    expect(held(table)).toBe('')
    expect(table.style.getPropertyValue('--col-zoom-grow')).toBe('8px')
    end(560)
    paint(27)
    settleColumnFlowHeights(view, 1)
    expect(held(table)).toBe('')
  })

  it('takes the held height off before the next layout pass reads the rows', () => {
    const { view, pm, table, paint } = columnTable(20, 40)
    paint(28)
    recordColumnFlowHeights(view)
    paint(27.7 * 0.7)
    settleColumnFlowHeights(view, 0.7)
    expect(held(table)).toBe('600px')
    // the pass measures the table's own rows, then records them anew
    syncColumnTableFlow(pm)
    expect(held(table)).toBe('')
    table.style.setProperty('--ct-rows-h', '600px')
    paint(30)
    recordColumnFlowHeights(view)
    expect(held(table)).toBe('')
    paint(29.7 * 0.7)
    settleColumnFlowHeights(view, 0.7)
    expect(held(table)).toBe('640px')
  })
})
