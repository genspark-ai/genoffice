/** Merging a rectangle of table cells: the attributes PowerPoint writes, and split back. */
import { describe, it, expect } from 'vitest'
import { readFileSync } from 'node:fs'
import { fileURLToPath } from 'node:url'
import { dirname, join } from 'node:path'
import JSZip from 'jszip'
import { addTable, editTableCellText, mergeTableCells, openPptx, savePptx } from '../src/index'
import type { TableElement } from '../src/types'

const here = dirname(fileURLToPath(import.meta.url))
const fx = (name: string) => readFileSync(join(here, 'fixtures', name))

async function makeTable() {
  const opened = await openPptx(fx('01_standard_business.pptx'))
  const r = addTable(opened, 0, {
    rows: 3,
    cols: 3,
    offset: { x: 914400, y: 914400, cx: 4572000, cy: 1828800 },
  })!
  editTableCellText(r.slide, r.elementId, 0, 0, [{ runs: [{ text: 'A1' }] }])
  editTableCellText(r.slide, r.elementId, 1, 1, [{ runs: [{ text: 'B2' }] }])
  return { opened, tblId: r.elementId }
}

const tableOf = (opened: Awaited<ReturnType<typeof makeTable>>['opened'], id: string) =>
  opened.deck.slides[0]!.elements.find((e) => e.id === id) as TableElement

const tcOpens = async (pptx: Uint8Array) => {
  const zip = await JSZip.loadAsync(pptx)
  const xml = await zip.file('ppt/slides/slide1.xml')!.async('string')
  const tbl = /<a:tbl>[\s\S]*<\/a:tbl>/.exec(xml)![0]
  return (tbl.match(/<a:tr[\s>][\s\S]*?<\/a:tr>/g) ?? []).map((tr) =>
    (tr.match(/<a:tc(\s[^>]*)?>/g) ?? []).map((o) => o.replace(/^<a:tc\s*|>$/g, '')),
  )
}

describe('mergeTableCells: a rectangle', () => {
  it('writes the anchor, row, column and inner cells the way PowerPoint does', async () => {
    const { opened, tblId } = await makeTable()
    const r = mergeTableCells(opened, 0, tblId, {
      kind: 'merge-range',
      row: 0,
      col: 0,
      row2: 1,
      col2: 1,
    })!
    const opens = await tcOpens(await savePptx(opened))
    expect(opens[0]![0]).toMatch(/gridSpan="2"/)
    expect(opens[0]![0]).toMatch(/rowSpan="2"/)
    expect(opens[0]![1]).toMatch(/hMerge="1"/)
    expect(opens[0]![1]).toMatch(/rowSpan="2"/)
    expect(opens[1]![0]).toMatch(/vMerge="1"/)
    expect(opens[1]![0]).toMatch(/gridSpan="2"/)
    expect(opens[1]![1]).toMatch(/hMerge="1"/)
    expect(opens[1]![1]).toMatch(/vMerge="1"/)
    expect(opens[0]![2]).toBe('')
    expect(opens[2]![0]).toBe('')

    const tbl = tableOf(opened, r.elementId)
    expect(tbl.rows[0]![0]!.gridSpan).toBe(2)
    expect(tbl.rows[0]![0]!.rowSpan).toBe(2)
    expect(tbl.rows[0]![1]!.merged).toBe(true)
    expect(tbl.rows[1]![0]!.merged).toBe(true)
    expect(tbl.rows[1]![1]!.merged).toBe(true)
    const text = tbl.rows[0]![0]!.text!.paragraphs.map((p) => p.runs.map((x) => x.text).join(''))
    expect(text.join('|')).toContain('A1')
    expect(text.join('|')).toContain('B2')
  })

  it('takes the corners in any order and survives save and reopen', async () => {
    const { opened, tblId } = await makeTable()
    mergeTableCells(opened, 0, tblId, { kind: 'merge-range', row: 2, col: 2, row2: 1, col2: 0 })
    const reopened = await openPptx(await savePptx(opened))
    const tbl = reopened.deck.slides[0]!.elements.find((e) => e.type === 'table') as TableElement
    expect(tbl.rows[1]![0]!.gridSpan).toBe(3)
    expect(tbl.rows[1]![0]!.rowSpan).toBe(2)
    expect(tbl.rows[2]![2]!.merged).toBe(true)
  })

  it('absorbs a merge that lies inside the rectangle', async () => {
    const { opened, tblId } = await makeTable()
    const a = mergeTableCells(opened, 0, tblId, { kind: 'merge-right', row: 0, col: 0 })!
    const b = mergeTableCells(opened, 0, a.elementId, {
      kind: 'merge-range',
      row: 0,
      col: 0,
      row2: 1,
      col2: 2,
    })!
    const tbl = tableOf(opened, b.elementId)
    expect(tbl.rows[0]![0]!.gridSpan).toBe(3)
    expect(tbl.rows[0]![0]!.rowSpan).toBe(2)
  })

  it('refuses a rectangle that cuts through a merge, and a single cell', async () => {
    const { opened, tblId } = await makeTable()
    const a = mergeTableCells(opened, 0, tblId, { kind: 'merge-right', row: 0, col: 0 })!
    expect(
      mergeTableCells(opened, 0, a.elementId, {
        kind: 'merge-range',
        row: 0,
        col: 1,
        row2: 1,
        col2: 2,
      }),
    ).toBeNull()
    expect(
      mergeTableCells(opened, 0, a.elementId, {
        kind: 'merge-range',
        row: 2,
        col: 2,
        row2: 2,
        col2: 2,
      }),
    ).toBeNull()
  })

  it('split puts every cell of the rectangle back to a plain cell', async () => {
    const { opened, tblId } = await makeTable()
    const a = mergeTableCells(opened, 0, tblId, {
      kind: 'merge-range',
      row: 0,
      col: 0,
      row2: 1,
      col2: 1,
    })!
    mergeTableCells(opened, 0, a.elementId, { kind: 'split', row: 0, col: 0 })
    const opens = await tcOpens(await savePptx(opened))
    expect(opens.flat().every((o) => o === '')).toBe(true)
  })
})
