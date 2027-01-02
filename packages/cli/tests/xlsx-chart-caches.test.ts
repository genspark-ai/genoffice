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
  /** a workbook of `rows` with a chart over `range`, its labels and values after `ops` */
  async function charted(rows: unknown[][], range: string, before: object[], ops: object[]) {
    const dir = tempDir()
    const file = await book(dir, rows)
    const sheet = 'table'
    const chart = { op: 'add_chart', chartType: 'column', dataRange: range, title: 'T' }
    for (const batch of [[...before, chart], ops]) {
      const path = join(dir, 'ops.json')
      writeFileSync(path, JSON.stringify(batch.map((op) => ({ sheet, ...op }))))
      expect((await run(['sheet', 'apply', file, '--ops', path])).code).toBe(0)
    }
    expect((await run(['sheet', 'read', file])).code).toBe(0)
    const xml = await part(file, 'xl/charts/chart1.xml')
    return { labels: values(xml, 'cat')[0], values: values(xml, 'val') }
  }
  const set = (start: string, value: unknown) => ({ op: 'set_range', start, values: [[value]] })

  it('draw the new values, those of recalculated formulas included', async () => {
    const rows = [
      ['Name', 'Cost', 'Twice'],
      ['A', 1, '=B2*2'],
      ['B', 2, '=B3*2'],
      ['C', 3, '=B4*2'],
    ]
    expect(await charted(rows, 'A1:C4', [], [set('B2', 50), set('A3', 'R&D')])).toEqual({
      labels: ['A', 'R&amp;D', 'C'],
      values: [
        ['50', '2', '3'],
        ['100', '4', '6'],
      ],
    })
  })

  const plain = [
    ['Name', 'Cost'],
    ['A', 1],
    ['B', 2],
    ['C', 3],
    ['D', 4],
  ]

  it('keep a workbook readable whose label holds a control character', async () => {
    const { labels } = await charted(
      plain,
      'A1:B5',
      [set('A4', 'x\u000by')],
      [set('A2', 'a\u000bb')],
    )
    expect(labels).toEqual(['ab', 'B', 'xy', 'D'])
  })

  it('keep labels and values together when rows are hidden or filtered', async () => {
    const hide = { op: 'set_rows_hidden', row: 3, count: 1, hidden: true }
    const shown = { labels: ['A', 'C', 'D'], values: [['50', '3', '4']] }
    expect(await charted(plain, 'A1:B5', [hide], [set('B2', 50)])).toEqual(shown)
    expect(await charted(plain, 'A1:B5', [], [hide, set('B2', 50)])).toEqual(shown)
  })

  it('follow a range with rows kept free for later', async () => {
    const rows = [
      ['Name', 'Cost'],
      ['A', 1],
    ]
    expect((await charted(rows, 'A1:B9', [], [set('A3', 'B'), set('B3', 7)])).values).toEqual([
      ['1', '7'],
    ])
  })

  it('count the empty text of a formula as 0', async () => {
    const rows = [
      ['Name', 'Cost', 'Base'],
      ['A', '=C2*1', 1],
      ['B', '=IF(C3>0,C3,"")', 0],
      ['C', '=C4*1', 3],
    ]
    expect(await charted(rows, 'A1:B4', [], [set('C2', 9)])).toEqual({
      labels: ['A', 'B', 'C'],
      values: [['9', '0', '3']],
    })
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

  it('writes no error but #N/A among the numbers, which Excel does not open', async () => {
    const rows = ['#DIV/0!', '#VALUE!', '#N/A', 9].map((value) => [cell(value)])
    const broken = { ...grid, rows, hiddenRows: new Set<number>() }
    const shown = await refreshChartCaches(chart(1), touched(1), async () => broken)
    expect(points(shown)).toEqual(['0=0', '1=0', '2=#N/A', '3=9'])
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

  it("keeps a chart's own filter and the numbers of labels with an error among them", async () => {
    const filter =
      `<c:extLst><c:ext uri="{02D57815-91ED-43cb-92C2-25804820EDAC}"><c15:fullRef>` +
      `<c15:sqref>S!$A$1:$A$9</c15:sqref></c15:fullRef></c:ext></c:extLst>`
    const x = (points: string) =>
      `<c:ser><c:xVal><c:numRef>${filter}<c:f>S!$A$1:$A$2</c:f><c:numCache>` +
      `<c:formatCode>0</c:formatCode><c:ptCount val="2"/>${points}</c:numCache></c:numRef></c:xVal></c:ser>`
    const cells = { ...grid, rows: [[cell(1000)], [cell('#N/A')]] }
    const edited = new Map([['S', 'all' as const]])
    expect(await refreshChartCaches(x(''), edited, async () => cells)).toBe(
      x(`<c:pt idx="0"><c:v>1000</c:v></c:pt><c:pt idx="1"><c:v>#N/A</c:v></c:pt>`),
    )
  })

  it('renews data labels from cells, and the series beside one whose cells are gone', async () => {
    const names = (points: string) =>
      `<c:extLst><c:ext><c15:datalabelsRange><c15:f>'My data'!$B$2:$B$5</c15:f><c15:dlblRangeCache>` +
      `${points}</c15:dlblRangeCache></c15:datalabelsRange></c:ext></c:extLst></c:ser>`
    const gone = chart(1).replace(/<c:f>[^<]*/, '<c:f>#REF!')
    const before = chart(1).replace('</c:ser>', names('<c:ptCount val="4"/>')) + gone
    const after = await refreshChartCaches(before, touched(1), async () => grid)
    expect(after).toContain(
      names(
        `<c:ptCount val="3"/><c:pt idx="0"><c:v>7</c:v></c:pt><c:pt idx="2"><c:v>#N/A</c:v></c:pt>`,
      ),
    )
    expect(after.endsWith(gone)).toBe(true)
    // Excel does not open an empty cache of this kind
    const hidden = await refreshChartCaches(before, touched(1), async () => ({
      ...grid,
      hiddenColumns: new Set([1]),
    }))
    expect(hidden).toContain(`<c15:f>'My data'!$B$2:$B$5</c15:f></c15:datalabelsRange>`)
  })

  it('renews every level of labels in two columns', async () => {
    const level = (...names: string[]) =>
      `<c:lvl>${names.map((v, i) => (v ? `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>` : '')).join('')}</c:lvl>`
    const labels = (names: string[][]) =>
      `<c:ser><c:cat><c:multiLvlStrRef><c:f>S!$A$1:$B$2</c:f><c:multiLvlStrCache>` +
      `<c:ptCount val="2"/>${names.map((n) => level(...n)).join('')}</c:multiLvlStrCache>` +
      `</c:multiLvlStrRef></c:cat></c:ser>`
    const two = {
      ...grid,
      rows: [
        [cell('2026'), cell('Q1')],
        [undefined, cell('Q3')],
      ],
    }
    const edited = new Map([['S', 'all' as const]])
    const before = labels([
      ['Q1', 'Q2'],
      ['2026', ''],
    ])
    expect(await refreshChartCaches(before, edited, async () => two)).toBe(
      labels([
        ['Q1', 'Q3'],
        ['2026', ''],
      ]),
    )
  })

  it('leaves a chart alone when no cell of it changed or one of its ranges cannot be read', async () => {
    expect(await refreshChartCaches(chart(1), touched(9), async () => grid)).toBe(chart(1))
    const named = chart(1).replace(
      '<c:val>',
      '<c:cat><c:strRef><c:f>Names</c:f><c:strCache><c:ptCount val="1"/></c:strCache></c:strRef></c:cat><c:val>',
    )
    expect(await refreshChartCaches(named, touched(1), async () => grid)).toBe(named)
    expect(await refreshChartCaches(chart(1), touched(1), async () => undefined)).toBe(chart(1))
    const pivot = `<c:pivotSource><c:name>P</c:name></c:pivotSource>${chart(1)}`
    expect(await refreshChartCaches(pivot, touched(1), async () => grid)).toBe(pivot)
  })
})
