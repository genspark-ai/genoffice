import { expect, it } from 'vitest'
import { fillLineBoxes, type BlockBox } from '../src/renderer/pagination'

it('follows row boundaries through a width trade and restoration at constant table size', () => {
  const el = document.createElement('table')
  el.innerHTML =
    '<colgroup><col><col></colgroup><tbody><tr><td></td></tr><tr><td></td></tr></tbody>'
  el.getBoundingClientRect = () => new DOMRect(0, 0, 100, 100)
  let firstHeight = 40
  el.rows[0].getBoundingClientRect = () => new DOMRect(0, 0, 100, firstHeight)
  el.rows[1].getBoundingClientRect = () => new DOMRect(0, firstHeight, 100, 100 - firstHeight)
  const read = (width: number) => {
    el.querySelector('col')!.style.width = width + '%'
    const b: BlockBox = { top: 0, height: 100, el }
    fillLineBoxes([b], [{ contentHeight: 50, forceBreak: false }], 1)
    return b.tableRows?.map((r) => r.height)
  }
  expect(read(40)).toEqual([40, 60])
  firstHeight = 70
  expect(read(30)).toEqual([70, 30])
  firstHeight = 40
  expect(read(40)).toEqual([40, 60])
})
