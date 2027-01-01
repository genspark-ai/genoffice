import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { chartPartEdits, decodeEntities, type ChartPatch } from '../src/index'
import { buildDocx } from './helpers/build-docx'

const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const rels = (...items: string[]) =>
  `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${items.join('')}</Relationships>`
const rel = (id: string, type: string, target: string) =>
  `<Relationship Id="${id}" Type="${REL}/${type}" Target="${target}"/>`
const esc = (text: string) => text.replace(/&/g, '&amp;').replace(/</g, '&lt;')

// ---- a sheet, cell by cell ----

/** a number, a text, or the cell's own XML between <c r=".."> and </c> */
type Cell = number | string | { s?: number; xml: string }
type Sheet = Record<string, Cell>
const styled = (s: number, value: number): Cell => ({ s, xml: `<v>${value}</v>` })
const formula = (f: string, value: number, attrs = ''): Cell => ({
  xml: `<f${attrs}>${esc(f)}</f><v>${value}</v>`,
})

function sheetXml(cells: Sheet, rowAttrs: Record<number, string> = {}, tail = ''): string {
  const rows = new Map<number, string>()
  const key = (ref: string) => [Number(ref.replace(/\D/g, '')), ref] as const
  for (const [row, ref] of Object.keys(cells)
    .map(key)
    .sort((a, b) => a[0] - b[0] || a[1].localeCompare(b[1]))) {
    const cell = cells[ref]
    const xml =
      typeof cell === 'number'
        ? `<c r="${ref}" s="1"><v>${cell}</v></c>`
        : typeof cell === 'string'
          ? `<c r="${ref}" s="1" t="inlineStr"><is><t xml:space="preserve">${esc(cell)}</t></is></c>`
          : `<c r="${ref}"${cell.s ? ` s="${cell.s}"` : ''}>${cell.xml}</c>`
    rows.set(row, (rows.get(row) ?? '') + xml)
  }
  const data = [...rows].map(([n, xml]) => `<row r="${n}"${rowAttrs[n] ?? ''}>${xml}</row>`)
  return `<worksheet xmlns="${MAIN}" xmlns:r="${REL}"><sheetData>${data.join('')}</sheetData>${tail}</worksheet>`
}

/** every cell and row of a sheet, as its XML but with texts and numbers read */
function cellsOf(xml: string): Record<string, string> {
  const out: Record<string, string> = {}
  for (const [, attrs, cells = ''] of xml.matchAll(/<row\b([^>]*?)(?:\/>|>(.*?)<\/row>)/gs)) {
    out[`row ${/r="(\d+)"/.exec(attrs)![1]}`] = attrs
    for (const [, own, inner = ''] of cells.matchAll(/<c\b([^>]*?)(?:\/>|>(.*?)<\/c>)/gs)) {
      const text = /<t\b[^>]*>([^<]*)/.exec(inner)?.[1]
      const style = / s="(\d+)"/.exec(own)?.[1] ?? '0'
      out[/ r="([A-Z]+\d+)"/.exec(own)![1]] =
        (text === undefined ? inner : JSON.stringify(decodeEntities(text))) + ` style ${style}`
    }
  }
  return out
}

// ---- a chart over it ----

interface Ser {
  name?: [ref: string, text: string]
  cat?: [ref: string, labels: (string | number)[]]
  val: [ref: string, values: (number | null)[]]
}
const points = (values: (string | number | null)[]) =>
  `<c:ptCount val="${values.length}"/>` +
  values.map((v, i) => (v === null ? '' : `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`)).join('')
const list = (kind: 'str' | 'num', [ref, values]: [string, (string | number | null)[]]) =>
  `<c:${kind}Ref><c:f>${esc(ref)}</c:f><c:${kind}Cache>${kind === 'num' ? '<c:formatCode>General</c:formatCode>' : ''}${points(values)}</c:${kind}Cache></c:${kind}Ref>`
const serXml = ({ name, cat, val }: Ser) =>
  '<c:ser>' +
  (name ? `<c:tx>${list('str', [name[0], [name[1]]])}</c:tx>` : '') +
  (cat ? `<c:cat>${list(typeof cat[1][0] === 'number' ? 'num' : 'str', cat)}</c:cat>` : '') +
  `<c:val>${list('num', val)}</c:val></c:ser>`
const chartXml = (...plots: Ser[][]) =>
  '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea>' +
  plots
    .map((sers, i) => {
      const tag = i === 0 ? 'c:barChart' : 'c:lineChart'
      return `<${tag}>${sers.map(serXml).join('')}</${tag}>`
    })
    .join('') +
  '</c:plotArea></c:chart></c:chartSpace>'

const LABELS = ['a', 'b', 'c']
const COLUMNS = { B: [1, 2, 3], C: [4, 5, 6], D: [7, 8, 9] }
const series = (column: keyof typeof COLUMNS, name: string, first = 2, sheet = 'Sheet1'): Ser => ({
  name: [`${sheet}!$${column}$${first - 1}`, name],
  cat: [`${sheet}!$A$${first}:$A$${first + 2}`, LABELS],
  val: [`${sheet}!$${column}$${first}:$${column}$${first + 2}`, COLUMNS[column]],
})
const ONE = series('B', 'One')
const TWO = series('C', 'Two')
const THREE = series('D', 'Three')
/** the sheet Word makes, its data from row `first` */
const grid = (first = 2): Sheet => {
  const cells: Sheet = {}
  ;[' ', 'One', 'Two', 'Three'].forEach((name, i) => (cells['ABCD'[i] + (first - 1)] = name))
  LABELS.forEach((label, i) => {
    cells[`A${first + i}`] = label
    for (const [column, values] of Object.entries(COLUMNS)) cells[column + (first + i)] = values[i]
  })
  return cells
}

// ---- the workbook in a document ----

interface Book {
  sheets: Record<string, string>
  /** a table part on the first sheet */
  table?: string
  names?: string
  extra?: Record<string, string>
}
const tableXml = (ref: string, columns: string[], name = 'Table1', attrs = '') =>
  `<table xmlns="${MAIN}" id="1" name="${name}" displayName="${name}" ref="${ref}"${attrs}><tableColumns count="${columns.length}">` +
  columns
    .map((c, i) => (c[0] === '<' ? c : `<tableColumn id="${i + 1}" name="${esc(c)}"/>`))
    .join('') +
  '</tableColumns></table>'
const COLUMN_NAMES = [' ', 'One', 'Two', 'Three']

async function workbook({ sheets, table, names = '', extra = {} }: Book): Promise<string> {
  const zip = new JSZip()
  const titles = Object.keys(sheets)
  const list = titles.map(
    (t, i) => `<sheet name="${esc(t)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`,
  )
  zip.file(
    'xl/workbook.xml',
    `<workbook xmlns="${MAIN}" xmlns:r="${REL}"><sheets>${list.join('')}</sheets>${names}<calcPr calcId="1"/></workbook>`,
  )
  const targets = titles.map((_, i) =>
    rel(`rId${i + 1}`, 'worksheet', `worksheets/sheet${i + 1}.xml`),
  )
  zip.file('xl/_rels/workbook.xml.rels', rels(...targets))
  zip.file('[Content_Types].xml', '<Types/>')
  titles.forEach((t, i) => zip.file(`xl/worksheets/sheet${i + 1}.xml`, sheets[t]))
  if (table) {
    zip.file(
      'xl/worksheets/_rels/sheet1.xml.rels',
      rels(rel('rId1', 'table', '../tables/table1.xml')),
    )
    zip.file('xl/tables/table1.xml', table)
  }
  for (const [path, xml] of Object.entries(extra)) zip.file(path, xml)
  return zip.generateAsync({ type: 'base64' })
}

/** the workbook's parts after the edits, each of one chart over it, saved together */
async function saved(book: Book, ...edits: Array<[chart: string, patch: ChartPatch]>) {
  const zip = await JSZip.loadAsync(await buildDocx({ bodyXml: '<w:p/>' }))
  const before = await workbook(book)
  zip.file('word/embeddings/book.xlsx', before, { base64: true })
  const parts: Record<string, string> = {}
  edits.forEach(([chart], i) => {
    parts[`word/charts/chart${i}.xml`] = chart
    zip.file(
      `word/charts/_rels/chart${i}.xml.rels`,
      rels(rel('rId1', 'package', '../embeddings/book.xlsx')),
    )
  })
  const { partBinary } = await chartPartEdits(
    await zip.generateAsync({ type: 'uint8array' }),
    parts,
    edits.map(([, patch], i) => ({ partPath: `word/charts/chart${i}.xml`, patch })),
  )
  const after = await JSZip.loadAsync(partBinary['word/embeddings/book.xlsx'] ?? before, {
    base64: true,
  })
  return async (path: string) => (await after.file(path)?.async('string')) ?? null
}

/** cells of the sheets that are not as before, by sheet and address */
async function changed(
  book: Book,
  ...edits: Parameters<typeof saved> extends [Book, ...infer E] ? E : never
) {
  const read = await saved(book, ...edits)
  const out: Record<string, string | undefined> = {}
  for (const [i, [title, xml]] of Object.entries(book.sheets).entries()) {
    const before = cellsOf(xml)
    const after = cellsOf((await read(`xl/worksheets/sheet${i + 1}.xml`))!)
    for (const key of new Set([...Object.keys(before), ...Object.keys(after)]))
      if (before[key] !== after[key]) out[i === 0 ? key : `${title}!${key}`] = after[key]
  }
  return out
}

const value = (i: number, n = 99, at = 0): ChartPatch => {
  const all: (ChartPatch['series'] & object)[number][] = Array(at).fill(null)
  const values = [null, null, null].map((_, k) => (k === i ? n : null))
  return { series: [...all, { values }] }
}
const rename = (name: string): ChartPatch => ({ series: [{ name }] })
const plain = (cells: Sheet, rowAttrs?: Record<number, string>) => ({
  sheets: { Sheet1: sheetXml(cells, rowAttrs) },
})
const WORD: Book = { ...plain(grid()), table: tableXml('A1:D4', COLUMN_NAMES) }

describe('an edit of chart data reaches the cell the chart names, and no other', () => {
  const all = chartXml([ONE, TWO, THREE])
  const B3 = { B3: '<v>99</v> style 1' }

  it.each<[string, Book, string, ChartPatch, Record<string, string>]>([
    ['a sheet as Word makes it', WORD, all, value(1), B3],
    ['a renamed series', WORD, all, rename('Sales'), { B1: '"Sales" style 1' }],
    ['a label', WORD, all, { categories: [null, 'x < y', null] }, { A3: '"x < y" style 1' }],
    [
      'a number format',
      plain({ ...grid(), B3: styled(3, 2), B4: styled(3, 3) }),
      all,
      value(1),
      { B3: '<v>99</v> style 3' },
    ],
    [
      'a series of formulas beside it',
      plain({ ...grid(), D2: formula('B2*2', 2), D3: formula('B3*2', 4) }),
      all,
      value(1),
      B3,
    ],
    [
      'a totals row',
      {
        ...plain({ ...grid(), A5: 'Total', B5: formula('SUBTOTAL(109,Table1[One])', 6) }),
        table: tableXml('A1:D5', COLUMN_NAMES, 'Table1', ' totalsRowCount="1"'),
      },
      all,
      value(1),
      B3,
    ],
    [
      'a row that is filtered out',
      plain({ ...grid(), A5: 'd', B5: 11, C5: 12, D5: 13 }, { 3: ' hidden="1"' }),
      chartXml([
        {
          name: ONE.name,
          cat: ['Sheet1!$A$2:$A$5', ['a', 'c', 'd']],
          val: ['Sheet1!$B$2:$B$5', [1, 3, 11]],
        },
      ]),
      value(1),
      { B4: '<v>99</v> style 1' },
    ],
    [
      'labels left out with the chart filter',
      plain(grid()),
      chartXml([
        {
          cat: ['(Sheet1!$A$2,Sheet1!$A$4)', ['a', 'c']],
          val: ['(Sheet1!$B$2,Sheet1!$B$4)', [1, 3]],
        },
      ]),
      { categories: [null, 'z'], series: [{ values: [null, 99] }] },
      { A4: '"z" style 1', B4: '<v>99</v> style 1' },
    ],
    [
      'a series that is filtered out',
      WORD,
      chartXml([ONE, THREE]),
      value(1, 99, 1),
      { D3: '<v>99</v> style 1' },
    ],
    ['series in another order', WORD, chartXml([THREE, ONE, TWO]), value(1, 99, 1), B3],
    ['bars with a line from a column between', WORD, chartXml([ONE, THREE], [TWO]), value(1), B3],
    [
      'rows and columns switched',
      WORD,
      chartXml(
        [2, 3, 4].map((row) => ({
          name: [`Sheet1!$A$${row}`, LABELS[row - 2]],
          cat: ['Sheet1!$B$1:$D$1', ['One', 'Two', 'Three']],
          val: [`Sheet1!$B$${row}:$D$${row}`, [row - 1, row + 2, row + 5]],
        })),
      ),
      value(2, 99, 1),
      { D3: '<v>99</v> style 1' },
    ],
    [
      'data lower in the sheet',
      plain({ A1: 'Report 2026', A2: 'made by Ann', B2: 12, ...grid(11) }),
      chartXml([series('B', 'One', 11), series('C', 'Two', 11)]),
      { categories: ['x', null, null], ...value(1) },
      { A11: '"x" style 1', B12: '<v>99</v> style 1' },
    ],
    [
      'data on the second sheet, whose name has a quote',
      {
        sheets: {
          Budget: sheetXml({ A1: 'Budget 2026', A2: 'Rent', B2: 900 }),
          "Ann's data": sheetXml(grid()),
        },
      },
      chartXml([series('B', 'One', 2, "'Ann''s data'")]),
      value(1),
      { "Ann's data!B3": '<v>99</v> style 1' },
    ],
    [
      'text of the person in A1',
      plain({ ...grid(), A1: 'Month', F7: 'a note' }),
      all,
      value(1),
      B3,
    ],
    [
      'an #N/A in the data',
      plain({ ...grid(), C4: { s: 1, xml: '<f>NA()</f><v>#N/A</v>' } }),
      chartXml([ONE, { ...TWO, val: ['Sheet1!$C$2:$C$4', [4, 5, null]] }]),
      value(1),
      B3,
    ],
    [
      'years as labels',
      plain({ ...grid(), A2: 2021, A3: 2022, A4: 2023 }),
      chartXml([{ ...ONE, cat: ['Sheet1!$A$2:$A$4', [2021, 2022, 2023]] }]),
      { categories: [null, '2032', null] },
      { A3: '<v>2032</v> style 1' },
    ],
    [
      'references that name the workbook of the chart',
      WORD,
      chartXml([series('B', 'One', 2, "'[Chart in Microsoft Word]Sheet1'")]),
      value(1),
      B3,
    ],
    [
      'years as labels, with a word over one and a year over another',
      plain({ ...grid(), A2: 2021, A3: 2022, A4: 2023 }),
      chartXml([{ ...ONE, cat: ['Sheet1!$A$2:$A$4', [2021, 2022, 2023]] }]),
      { categories: ['Start', '2032', null] },
      { A2: '"Start" style 1', A3: '"2032" style 1' },
    ],
    ['a tall row', plain(grid(), { 3: ' ht="40" customHeight="1"' }), all, value(1), B3],
    [
      'labels of two levels',
      plain({ ...grid(), E2: 'q' }),
      chartXml([ONE]).replace(
        /<c:cat>.*<\/c:cat>/,
        `<c:cat><c:multiLvlStrRef><c:f>Sheet1!$A$2:$B$4</c:f><c:multiLvlStrCache><c:ptCount val="3"/><c:lvl><c:pt idx="0"><c:v>a</c:v></c:pt></c:lvl></c:multiLvlStrCache></c:multiLvlStrRef></c:cat>`,
      ),
      value(1),
      B3,
    ],
    [
      'the name of a scatter series',
      plain(grid()),
      chartXml([ONE]).replaceAll('c:cat>', 'c:xVal>').replaceAll('c:val>', 'c:yVal>'),
      rename('Sales'),
      { B1: '"Sales" style 1' },
    ],
  ])('%s', async (_, book, chart, patch, expected) => {
    expect(await changed(book, [chart, patch])).toEqual(expected)
  })

  it.each([
    ['a name', 'Sheet1!Numbers'],
    ['another workbook', '[1]Sheet1!$B$2:$B$4'],
    ['another workbook, in quotes', `'[1]Sheet1'!$B$2:$B$4`],
    ['a sheet that is gone', 'Old!$B$2:$B$4'],
    ['more cells than the chart shows', 'Sheet1!$B$2:$B$9'],
  ])('leaves the sheet alone when a reference is %s', async (_, ref) => {
    const chart = chartXml([{ name: ONE.name, val: [ref, [1, 2, 3]] }])
    expect(await changed(WORD, [chart, value(1)])).toEqual({})
  })

  it('writes the edits of two charts on one workbook', async () => {
    expect(
      await changed(WORD, [chartXml([ONE]), value(1)], [chartXml([TWO]), value(2, 77)]),
    ).toEqual({ B3: '<v>99</v> style 1', C4: '<v>77</v> style 1' })
  })

  it('puts a value over a formula, and keeps those that share it', async () => {
    const shared = (ref: string) => formula('A2*2', 2, ` t="shared" ref="${ref}" si="0"`)
    const follower: Cell = { xml: '<f t="shared" si="0"/><v>4</v>' }
    const sheets = {
      Sheet1: sheetXml({ ...grid(), B2: shared('B2:B4'), B3: follower, B4: follower }),
    }
    const extra = { 'xl/calcChain.xml': '<calcChain><c r="B2" i="1"/></calcChain>' }
    const book: Book = { sheets, extra }
    expect(await changed(book, [chartXml([ONE]), value(0)])).toEqual({
      B2: '<v>99</v> style 0',
      B3: '<f>A3*2</f><v>4</v> style 0',
      B4: '<f>A4*2</f><v>4</v> style 0',
    })
    const read = await saved(book, [chartXml([ONE]), value(0)])
    expect(await read('xl/workbook.xml')).toContain('<calcPr fullCalcOnLoad="1" calcId="1"/>')
  })

  it('drops the order of calculation only with a formula', async () => {
    const book: Book = {
      ...plain({ ...grid(), B2: formula('1+0', 1) }),
      extra: {
        'xl/calcChain.xml': '<calcChain><c r="B2" i="1"/></calcChain>',
        'xl/_rels/workbook.xml.rels': rels(
          rel('rId1', 'worksheet', 'worksheets/sheet1.xml'),
          rel('rId9', 'calcChain', 'calcChain.xml'),
        ),
        '[Content_Types].xml':
          '<Types><Override PartName="/xl/calcChain.xml" ContentType="x"/></Types>',
      },
    }
    const over = await saved(book, [chartXml([ONE]), value(0)])
    expect(await over('xl/calcChain.xml')).toBeNull()
    expect(await over('xl/_rels/workbook.xml.rels')).not.toContain('calcChain')
    expect(await over('[Content_Types].xml')).toBe('<Types></Types>')
    const beside = await saved(book, [chartXml([ONE]), value(1)])
    expect(await beside('xl/calcChain.xml')).not.toBeNull()
  })

  it('brings back a cell the sheet has lost', async () => {
    const cells = grid()
    for (const ref of ['C3', 'D3', 'C4']) delete cells[ref]
    const patch = { series: [{ values: [null, 98, 99] }] }
    expect(await changed(plain(cells), [chartXml([TWO]), patch])).toEqual({
      C3: '<v>98</v> style 0',
      C4: '<v>99</v> style 0',
    })
  })

  it('leaves a workbook alone whose cells do not say where they stand', async () => {
    const bare = sheetXml(grid()).replace(/ r="[A-Z]*\d+"/g, '')
    const read = await saved({ ...WORD, sheets: { Sheet1: bare } }, [
      chartXml([ONE]),
      rename('Sales'),
    ])
    expect(await read('xl/worksheets/sheet1.xml')).toBe(bare)
    expect(await read('xl/tables/table1.xml')).toBe(WORD.table)
  })

  it('reads sheets whose tags have a prefix', async () => {
    const xml = sheetXml(grid())
      .replace(/<(\/?)(?=[a-z])/g, '<$1x:')
      .replace('xmlns=', 'xmlns:x=')
    expect(
      cellsOf(
        (await (
          await saved({ sheets: { Sheet1: xml } }, [chartXml([ONE]), value(1)])
        )('xl/worksheets/sheet1.xml'))!,
      ),
    ).toEqual({
      ...cellsOf(sheetXml(grid())),
      ...B3,
    })
  })
})

// Excel refuses a workbook whose table has a column name that differs from its header cell,
// and Word then can't open the data of the chart
describe('the table in a chart workbook keeps the names of its header cells', () => {
  const headers = async (book: Book, chart: string, patch: ChartPatch) => {
    const read = await saved(book, [chart, patch])
    const cells = cellsOf((await read('xl/worksheets/sheet1.xml'))!)
    const table = (await read('xl/tables/table1.xml'))!
    const from = /\sref="([A-Z])(\d+)/.exec(table)!
    const names = [...table.matchAll(/<tableColumn\b[^>]*?\sname="([^"]*)"/g)].map(([, name]) =>
      decodeEntities(name).replace(/_x000a_/g, '\n'),
    )
    names.forEach((name, i) => {
      const ref = String.fromCharCode(from[1].charCodeAt(0) + i) + from[2]
      expect(cells[ref]).toMatch(JSON.stringify(name))
    })
    expect(new Set(names.map((n) => n.toLowerCase())).size).toBe(names.length)
    return names
  }

  it.each([
    ['another name', 'Sales', 'Sales'],
    ['the name of another column', 'two', 'two2'],
    ['no name', '', 'Column2'],
    ['a line break', 'North\r\nSouth', 'North\nSouth'],
    ['quotes and $&', `"A" & 'B' <$&>`, `"A" & 'B' <$&>`],
  ])('with %s', async (_, typed, name) => {
    expect(await headers(WORD, chartXml([ONE]), rename(typed))).toEqual([' ', name, 'Two', 'Three'])
  })

  it('for a table that starts elsewhere', async () => {
    const book = { ...WORD, table: tableXml('B1:D4', ['One', 'Two', 'Three']) }
    expect(await headers(book, chartXml([ONE]), rename('Sales'))).toEqual(['Sales', 'Two', 'Three'])
  })

  it('and gets back a header an earlier version emptied or left out', async () => {
    const cells: Sheet = { ...grid(), A1: '' }
    delete cells.D1
    const book = { ...WORD, ...plain(cells) }
    expect(await headers(book, chartXml([ONE]), value(1))).toEqual(COLUMN_NAMES)
  })

  it('which formulas and names follow, and no others', async () => {
    const own =
      'Table1[One]&"Table1[One]"&Table2[One]&Table1[[#This Row],[One]]&Table1[[One]:[Two]]'
    const now = `Table1['#1]&"Table1[One]"&Table2[One]&Table1[[#This Row],['#1]]&Table1[['#1]:[Two]]`
    const calculated =
      '<tableColumn id="5" name="Double"><calculatedColumnFormula>Table1[One]*2</calculatedColumnFormula></tableColumn>'
    const book: Book = {
      sheets: {
        Sheet1: sheetXml({ ...grid(), E1: 'Double', E2: formula('Table1[One]*2', 2) }),
        Other: sheetXml({ A1: formula(own, 1) }),
      },
      table: tableXml('A1:E4', [...COLUMN_NAMES, calculated]),
      names: '<definedNames><definedName name="Ones">Table1[One]</definedName></definedNames>',
    }
    const chart = chartXml([ONE])
    expect(await changed(book, [chart, rename('#1')])).toEqual({
      B1: '"#1" style 1',
      E2: `<f>Table1['#1]*2</f><v>2</v> style 0`,
      'Other!A1': `<f>${esc(now)}</f><v>1</v> style 0`,
    })
    const read = await saved(book, [chart, rename('#1')])
    expect(await read('xl/tables/table1.xml')).toContain(">Table1['#1]*2</calc")
    expect(await read('xl/workbook.xml')).toContain(">Table1['#1]</definedName>")
  })
})
