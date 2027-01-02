import { writeFileSync } from 'node:fs'
import { join } from 'node:path'
import { describe, expect, it } from 'vitest'
import { refreshChartCaches, type ChartGrid } from '../src/formats/xlsx-chart-caches'
import { xlsxSidecarPath } from '../src/resources'
import { run, tempDir } from './helpers'
import { book, part } from './xlsx-helpers'

const values = (xml: string, tag: 'cat' | 'val') =>
  [...xml.matchAll(new RegExp(`<c:${tag}>[\\s\\S]*?</c:${tag}>`, 'g'))].map((m) =>
    [...m[0].matchAll(/<c:v>([^<]*)</g)].map((v) => v[1]),
  )

describe.skipIf(!xlsxSidecarPath())('charts of an edited workbook', () => {
  it('draw the new values, those of recalculated formulas included', async () => {
    const dir = tempDir()
    const file = await book(dir, [
      ['Name', 'Cost', 'Twice'],
      ['A', 1, '=B2*2'],
      ['B', 2, '=B3*2'],
      ['C', 3, '=B4*2'],
    ])
    const ops = join(dir, 'ops.json')
    writeFileSync(
      ops,
      JSON.stringify([
        { op: 'add_chart', sheet: 'table', chartType: 'column', dataRange: 'A1:C4', title: 'T' },
      ]),
    )
    expect((await run(['sheet', 'apply', file, '--ops', ops])).code).toBe(0)
    const edits = join(dir, 'cells.json')
    writeFileSync(
      edits,
      JSON.stringify([
        { cell: 'B2', value: 50 },
        { cell: 'A3', value: 'R&D' },
      ]),
    )
    expect((await run(['sheet', 'apply', file, '--cells', edits])).code).toBe(0)
    const xml = await part(file, 'xl/charts/chart1.xml')
    expect(values(xml, 'val')).toEqual([
      ['50', '2', '3'],
      ['100', '4', '6'],
    ])
    expect(values(xml, 'cat')[0]).toEqual(['A', 'R&amp;D', 'C'])
  })
})

describe('refreshChartCaches', () => {
  const chart = (visibleOnly: 0 | 1) =>
    `<c:ser><c:val><c:numRef><c:f>'My data'!$B$2:$B$5</c:f><c:numCache><c:formatCode>0.0</c:formatCode>` +
    `<c:ptCount val="4"/><c:pt idx="0"><c:v>1</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser>` +
    `<c:plotVisOnly val="${visibleOnly}"/>`
  const cell = (value: string | number) => ({ value, text: String(value) })
  const grid: ChartGrid = {
    rows: [[cell(7)], [undefined], [cell('#N/A')], [cell(9)]],
    hiddenRows: new Set([4]),
    hiddenColumns: new Set(),
    pending: false,
  }
  const touched = (row: number) => new Map([['My data', [{ row, column: 1 }]]])
  const points = (xml: string) =>
    [...xml.matchAll(/idx="(\d)"><c:v>([^<]*)/g)].map((m) => `${m[1]}=${m[2]}`)

  it('keeps blanks as gaps and leaves out hidden rows only when the chart does', async () => {
    const shown = await refreshChartCaches(chart(1), touched(1), async () => grid)
    expect(points(shown)).toEqual(['0=7', '2=#N/A'])
    expect(shown).toContain('<c:formatCode>0.0</c:formatCode><c:ptCount val="3"/>')
    const all = await refreshChartCaches(chart(0), touched(1), async () => grid)
    expect(points(all)).toEqual(['0=7', '2=#N/A', '3=9'])
  })

  it('turns number labels into text labels once one of them is text', async () => {
    const labels =
      `<c:ser><c:cat><c:numRef><c:f>S!$A$1:$A$2</c:f><c:numCache><c:formatCode>0</c:formatCode>` +
      `<c:ptCount val="2"/><c:pt idx="0"><c:v>2025</c:v></c:pt><c:pt idx="1"><c:v>2026</c:v></c:pt>` +
      `</c:numCache></c:numRef></c:cat></c:ser>`
    const years = { ...grid, rows: [[cell(2025)], [cell('FY26')]], hiddenRows: new Set<number>() }
    const edited = new Map([['S', [{ row: 1, column: 0 }]]])
    expect(await refreshChartCaches(labels, edited, async () => years)).toBe(
      `<c:ser><c:cat><c:strRef><c:f>S!$A$1:$A$2</c:f><c:strCache><c:ptCount val="2"/>` +
        `<c:pt idx="0"><c:v>2025</c:v></c:pt><c:pt idx="1"><c:v>FY26</c:v></c:pt>` +
        `</c:strCache></c:strRef></c:cat></c:ser>`,
    )
  })

  it('leaves a chart alone when no cell of it changed or a formula has no result', async () => {
    expect(await refreshChartCaches(chart(1), touched(9), async () => grid)).toBe(chart(1))
    const pending = { ...grid, pending: true }
    expect(await refreshChartCaches(chart(1), touched(1), async () => pending)).toBe(chart(1))
  })
})
