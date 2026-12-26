// @vitest-environment jsdom
import { describe, expect, it } from 'vitest'
import { zoomShifts } from '../src/renderer/editor/column-layout'

/**
 * Blocks of one page in two columns, as the page view places them: the first
 * column at dx 0 / dy 0, the second at dx 336 / dy -800. `spec` lists the
 * blocks in flow order: "a" a paragraph of the first column, "b" one of the
 * second, "A"/"B" a table there, "c" a paragraph that runs on from the first
 * column into the second, "g" a page turn, "s" a block of a section below the
 * columns, "S" one whose lift equals the second column's (the second column
 * is the tallest), "t" a paragraph of the second column that turns the page
 * (its box stands at the next page's first column). `rtl` fills the columns
 * right to left. Every block carries its region and column (--col-at).
 */
function page(spec: string, rtl = false) {
  const pm = document.createElement('div')
  const els: HTMLElement[] = []
  for (const ch of spec) {
    if (ch === 'g') {
      const gap = document.createElement('div')
      gap.className = 'page-gap'
      pm.appendChild(gap)
      els.push(gap)
      continue
    }
    const table = ch === 'A' || ch === 'B'
    const el = document.createElement(table ? 'table' : 'p')
    el.className =
      ch === 'c'
        ? 'doc-col-block doc-col-cut'
        : ch === 't'
          ? 'doc-col-block doc-col-turn'
          : 'doc-col-block'
    const below = ch === 's' || ch === 'S'
    const second = ch === 'b' || ch === 'B' || ch === 't'
    const right = rtl ? !second : second && ch !== 't'
    el.style.setProperty('--col-dx', !below && right ? '336px' : '0px')
    el.style.setProperty('--col-dy', ch === 's' ? '-1600px' : second || below ? '-800px' : '0px')
    el.style.setProperty('--col-at', below ? '1.0' : second ? '0.1' : '0.0')
    pm.appendChild(el)
    els.push(el)
  }
  document.body.appendChild(pm)
  const shifts = (taller: Array<[number, number]>) =>
    zoomShifts(pm, new Map(taller.map(([i, px]) => [els[i], px]))).map(
      ([el, name, px]) => `${els.indexOf(el)} ${name.replace('--col-zoom-', '')} ${px}`,
    )
  const strip = () => els.forEach((el) => el.style.removeProperty('--col-at'))
  return { shifts, strip }
}

type Placed = { at: string; dx: number; dy: number; top: number; left: number; right: number }

/** a table painted through three columns whose last row ends in the second
 *  (336-636 across, 300-328 down) and came out 6px lower, and the blocks after it */
function afterColumnTable(blocks: Placed[], keyed = true) {
  const pm = document.createElement('div')
  const table = document.createElement('table')
  table.className = 'doc-col-block doc-col-table'
  const row = table
    .appendChild(document.createElement('tbody'))
    .appendChild(document.createElement('tr'))
  row.getBoundingClientRect = () =>
    ({ top: 300, bottom: 328, left: 336, right: 636, width: 300 }) as DOMRect
  const els: HTMLElement[] = [table, ...blocks.map(() => document.createElement('p'))]
  const all = [{ at: '0.0', dx: 0, dy: 0, top: 0, left: 0, right: 300 }, ...blocks]
  els.forEach((el, i) => {
    const b = all[i]
    el.classList.add('doc-col-block')
    el.style.setProperty('--col-dx', `${b.dx}px`)
    el.style.setProperty('--col-dy', `${b.dy}px`)
    if (keyed) el.style.setProperty('--col-at', b.at)
    if (i > 0)
      el.getBoundingClientRect = () =>
        ({ top: b.top, left: b.left, right: b.right, width: b.right - b.left }) as DOMRect
    pm.appendChild(el)
  })
  document.body.appendChild(pm)
  return zoomShifts(pm, new Map([[table, 6]])).map(
    ([el, name, px]) => `${els.indexOf(el)} ${name.replace('--col-zoom-', '')} ${px}`,
  )
}

describe('zoomShifts: the blocks after a table painted through columns', () => {
  const under = { at: '0.1', dx: 336, dy: -500, top: 328, left: 336, right: 636 }
  const third = { at: '0.2', dx: 672, dy: -900, top: 0, left: 672, right: 972 }

  it('leaves the paragraph under its last rows to the flow and takes the next column back', () => {
    expect(afterColumnTable([under, third])).toEqual(['2 dy -6'])
    expect(afterColumnTable([under, third], false)).toEqual(['2 dy -6'])
  })

  it('starts every column of a section below under the table, also where the section starts right under its last rows', () => {
    const below = { at: '1.0', dx: 0, dy: -600, top: 328, left: 0, right: 636 }
    const belowNext = { at: '1.1', dx: 336, dy: -700, top: 328, left: 336, right: 636 }
    expect(afterColumnTable([below, belowNext])).toEqual([])
  })
})

describe('zoomShifts: a table that came out taller under the zoom moves only the blocks below it in its column', () => {
  it('takes the next column back to its slot, and leaves the blocks below the table to the flow', () => {
    // a table of the first column 8px taller: the two paragraphs below it move with the flow
    expect(page('aAaabbb').shifts([[1, 8]])).toEqual(['4 dy -8', '5 dy -8', '6 dy -8'])
  })

  it('adds up the tables of one column, and each column takes back what stands before it', () => {
    const { shifts } = page('aAaAabBb')
    expect(
      shifts([
        [1, 8],
        [3, 5],
        [6, 4],
      ]),
    ).toEqual(['5 dy -13', '6 dy -13', '7 dy -13'])
  })

  it('lifts the tail of a paragraph that runs on into the next column by what stands above its head', () => {
    // the paragraph itself goes with the flow; its tail stays at the top of the next column
    expect(page('aAcbb').shifts([[1, 8]])).toEqual(['2 lift 8', '3 dy -8', '4 dy -8'])
  })

  it('ends at a page turn: the pages after it moved as a whole', () => {
    expect(page('aAabgab').shifts([[1, 8]])).toEqual(['3 dy -8'])
  })

  it('starts a section below the columns under the lowest of them', () => {
    // the first column ends 8px lower, the second 3px: the section below stands 8px lower,
    // which the flow, 11px on, overshoots by 3
    expect(
      page('aAabBbss').shifts([
        [1, 8],
        [4, 3],
      ]),
    ).toEqual(['3 dy -8', '4 dy -8', '5 dy -8', '6 dy -3', '7 dy -3'])
  })

  it('starts a section below the columns under the lowest of them when the last column is the tallest', () => {
    // the section's lift is then the last column's: it is still no part of that column
    expect(page('aAabbSS').shifts([[1, 8]])).toEqual(['3 dy -8', '4 dy -8'])
  })

  it('takes the next column back to its slot where the columns fill right to left', () => {
    expect(page('aAaabbb', true).shifts([[1, 8]])).toEqual(['4 dy -8', '5 dy -8', '6 dy -8'])
    expect(page('aAabss', true).shifts([[1, 8]])).toEqual(['3 dy -8'])
  })

  it('takes a last column that starts with a paragraph turning the page back to its slot', () => {
    expect(page('aAatgab').shifts([[1, 8]])).toEqual(['3 dy -8'])
  })

  it('reads a column from the lift of its blocks where they carry no region and column', () => {
    const { shifts, strip } = page('aAaabbss')
    strip()
    expect(shifts([[1, 8]])).toEqual(['4 dy -8', '5 dy -8'])
  })

  it('has nothing to do without a taller table', () => {
    expect(page('aaabbb').shifts([])).toEqual([])
  })
})
