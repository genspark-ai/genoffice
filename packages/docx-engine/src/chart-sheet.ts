import JSZip from 'jszip'
import {
  formatAddress,
  parseAddress,
  parseRange,
  rangeAddresses,
  rangeCellCount,
} from '@genoffice/xlsx-gateway/domain/cell-address'
import { splitFormulaForRewrite } from '@genoffice/xlsx-gateway/domain/formula-shift'
import { relsPathFor, resolveRelTarget } from '@genoffice/xlsx-gateway/gateway/xlsx-drawing-add'
import {
  decodeXlsxEscapes,
  decodeXmlText,
  encodeXlsxEscapes,
} from '@genoffice/xlsx-gateway/gateway/xlsx-escapes'
import { normalizeOoxmlPartPrefix } from '@genoffice/xlsx-gateway/gateway/xlsx-namespace'
import {
  parseRelationships,
  parseSheetElements,
  readAttribute,
  removePartOverride,
  removeRelationshipById,
  tableDisplayName,
} from '@genoffice/xlsx-gateway/gateway/xlsx-sheets'
import {
  materializeSharedFormulaGroups,
  sheetNameFromQualifier,
} from '@genoffice/xlsx-gateway/gateway/xlsx-structure'
import { TABLE_REL_TYPE, parseRef } from '@genoffice/xlsx-gateway/gateway/xlsx-table-add'
import { MAX_GRID_ROWS } from '@genoffice/xlsx-gateway/shared/grid-bounds'
import { chartCellEdits, zipToBase64, type ChartPatch } from './chart'
import { escapeXmlAttr, escapeXmlText } from './xml-utils'

const ROW = /<row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/g
const TABLE_COLUMN = /(<tableColumn\b[^>]*?\sname=")([^"]*)/g
const FORMULA = /(<(?:f|calculatedColumnFormula|totalsRowFormula|definedName)\b[^>]*>)([^<]*)/g
const CELL = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g

type CellEdits = Map<string, string | number>

/** the cells of a chart reference, in order; null for anything but areas of one sheet */
function referencedCells(ref: string): { sheet: string; cells: string[] } | null {
  const areas = ref.trim().replace(/^\((.*)\)$/, '$1')
  let cells: string[] = []
  let sheet: string | undefined
  for (const area of areas.split(/,(?=(?:[^']*'[^']*')*[^']*$)/)) {
    const m = /^('(?:[^']|'')+'|[^'!]+)!(\$?[A-Z]+\$?\d+(?::\$?[A-Z]+\$?\d+)?)$/.exec(area.trim())
    if (!m || (sheet ?? m[1]) !== m[1]) return null
    sheet = m[1]
    const range = parseRange(m[2])
    if (rangeCellCount(range) > MAX_GRID_ROWS) return null
    cells = cells.concat(rangeAddresses(range))
  }
  if (sheet === undefined) return null
  // [Chart in Microsoft Word] is the chart's own workbook, a number in brackets another one
  const name = sheetNameFromQualifier(sheet).replace(/^\[(?!\d+\])[^\]]*\]/, '')
  return { sheet: name, cells }
}

/** whether a row or a column hides the cell: a chart leaves such points out */
function hiddenIn(sheetXml: string): (address: string) => boolean {
  const on = (tag: string) => /\shidden="(?:1|true)"/.test(tag)
  const rows = new Set<number>()
  for (const [tag] of sheetXml.matchAll(/<row\b[^>]*>/g))
    if (on(tag)) rows.add(Number(readAttribute(tag, 'r')) - 1)
  const columns = (sheetXml.match(/<col\s[^>]*>/g) ?? [])
    .filter(on)
    .map((tag) => [Number(readAttribute(tag, 'min')) - 1, Number(readAttribute(tag, 'max')) - 1])
  return (address) => {
    const { row, column } = parseAddress(address)
    return rows.has(row) || columns.some(([min, max]) => column >= min && column <= max)
  }
}

/** takes the numbers below `limit` off a sorted list and joins what `make` gives for each */
function takenBelow(sorted: number[], limit: number, make: (n: number) => string): string {
  let out = ''
  while (sorted.length > 0 && sorted[0] < limit) out += make(sorted.shift()!)
  return out
}

/** The sheet with these cells written, in one pass: each keeps its style, no other changes. */
function writeCells(sheetXml: string, edits: CellEdits): { xml: string; formulaGone: boolean } {
  let formulaGone = false
  const rows = new Map<number, Map<number, string | number>>()
  for (const [address, value] of edits) {
    const { row, column } = parseAddress(address)
    rows.set(row, (rows.get(row) ?? new Map()).set(column, value))
  }
  const cellXml = (row: number, column: number, style: string | undefined): string => {
    const value = rows.get(row)!.get(column)!
    const head = `<c r="${formatAddress(row, column)}"${style === undefined ? '' : ` s="${style}"`}`
    return typeof value === 'number'
      ? `${head}><v>${value}</v></c>`
      : `${head} t="inlineStr"><is><t xml:space="preserve">${escapeXmlText(encodeXlsxEscapes(value))}</t></is></c>`
  }
  const rowXml = (row: number, attrs: string, cells: string): string => {
    const pending = [...rows.get(row)!.keys()].sort((a, b) => a - b)
    const added = (before: number) =>
      takenBelow(pending, before, (column) => cellXml(row, column, undefined))
    const written = cells.replace(CELL, (cell, own: string) => {
      const { column } = parseAddress(readAttribute(own, 'r')!)
      const before = added(column)
      if (pending[0] !== column) return before + cell
      pending.shift()
      formulaGone ||= /<f\b/.test(cell)
      return before + cellXml(row, column, readAttribute(own, 's'))
    })
    return `<row${attrs}>${written}${added(Infinity)}</row>`
  }
  const xml = sheetXml.replace(ROW, (xml, attrs: string, cells = '') => {
    const row = Number(readAttribute(attrs, 'r')) - 1
    return rows.has(row) ? rowXml(row, attrs, cells) : xml
  })
  return { xml, formulaGone }
}

/** `formula` with the columns of a table under their new names (Table1[Sales]) */
function renameColumns(formula: string, table: string, names: Map<string, string>): string {
  const renamed = (name: string): string | undefined =>
    names.get(name.replace(/'(.)/gs, '$1'))?.replace(/['[\]#@]/g, "'$&")
  const parts = splitFormulaForRewrite(formula)
  return parts
    .map((part, i) => {
      if (i % 2 === 0 || part[0] !== '[') return part
      const owner = /[\p{L}\p{N}_.\\]+$/u.exec(parts[i - 1])?.[0]
      if (owner?.toLowerCase() !== table.toLowerCase()) return part
      const whole = renamed(part.slice(1, -1))
      if (whole !== undefined) return `[${whole}]`
      return `[${part.slice(1, -1).replace(/\[((?:'.|[^\]['])*)\]/gs, (own, name: string) => `[${renamed(name) ?? own.slice(1, -1)}]`)}]`
    })
    .join('')
}

/** the text of a shared or inline string, without the phonetic hints beside it */
const textOf = (xml: string): string =>
  Array.from(
    xml.replace(/<rPh\b[\s\S]*?<\/rPh>/g, '').matchAll(/<t\b[^>]*>([^<]*)</g),
    ([, text]) => decodeXlsxEscapes(decodeXmlText(text)),
  ).join('')

/** the texts of one row's cells, by address */
function rowTexts(sheetXml: string, row: number, strings: string[]): Map<string, string> {
  const texts = new Map<string, string>()
  for (const [, attrs, cells = ''] of sheetXml.matchAll(ROW)) {
    if (Number(readAttribute(attrs, 'r')) - 1 !== row) continue
    for (const [, own, inner = ''] of cells.matchAll(CELL)) {
      const value = decodeXmlText(/<v>([^<]*)/.exec(inner)?.[1] ?? '')
      const text = readAttribute(own, 't') === 's' ? (strings[Number(value)] ?? '') : value
      texts.set(readAttribute(own, 'r')!, text || textOf(inner))
    }
    break
  }
  return texts
}

/**
 * Excel refuses a workbook whose table has a column name that differs from its header cell.
 * Settles the two together, before the cells are written: a new header becomes a name as
 * Excel makes it on typing (none empty, none twice), and a header an earlier version left
 * out comes back. Adds such cells to `edits` and returns the new name by old name.
 */
function settleHeaders(
  table: string,
  sheetXml: string,
  strings: string[],
  edits: CellEdits,
): Map<string, string> {
  const names = new Map<string, string>()
  const open = /<table\b[^>]*>/.exec(table)?.[0] ?? ''
  if (readAttribute(open, 'headerRowCount') === '0') return names
  const { startRow, startColumn } = parseRef(readAttribute(open, 'ref') ?? '')
  const texts = rowTexts(sheetXml, startRow, strings)
  if (texts.size === 0) return names
  const columns = Array.from(table.matchAll(TABLE_COLUMN), ([, , name], i) => {
    const address = formatAddress(startRow, startColumn + i)
    const old = decodeXlsxEscapes(decodeXmlText(name))
    return { address, old, typed: edits.get(address), now: texts.get(address) || old }
  })
  const used = new Set(columns.filter((c) => c.typed === undefined).map((c) => c.now.toLowerCase()))
  columns.forEach(({ address, old, typed, now }, i) => {
    let name = now
    if (typed !== undefined) {
      const base = String(typed).replace(/\r\n?/g, '\n') || `Column${i + 1}`
      name = base
      for (let n = 2; used.has(name.toLowerCase()); n++) name = base + n
      used.add(name.toLowerCase())
    }
    if (name !== (typed ?? texts.get(address))) edits.set(address, name)
    if (name !== old) names.set(old, name)
  })
  return names
}

const renameTableColumns = (table: string, names: Map<string, string>): string =>
  table.replace(TABLE_COLUMN, (tag, open: string, name: string) => {
    const now = names.get(decodeXlsxEscapes(decodeXmlText(name)))
    if (now === undefined) return tag
    // a raw line break or tab in an attribute reads back as a space
    const text = escapeXmlAttr(encodeXlsxEscapes(now))
      .replace(/\n/g, '_x000a_')
      .replace(/\t/g, '_x0009_')
    return open + text
  })

/**
 * Put the edited points of a chart into its workbook: each into the cell the chart's own
 * reference names, and nothing else. A point whose reference can't be followed (a name,
 * another workbook) is left out. Returns null when nothing was written.
 */
export async function patchChartWorkbook(
  workbook: string,
  /** the chart part before the edit */
  partXml: string,
  patch: ChartPatch,
): Promise<string | null> {
  const zip = await JSZip.loadAsync(workbook, { base64: true })
  const read = async (path: string): Promise<string> =>
    normalizeOoxmlPartPrefix((await zip.file(path)?.async('string')) ?? '')
  const targets = async (part: string) => parseRelationships(await read(relsPathFor(part)))

  const bookXml = await read('xl/workbook.xml')
  const bookRels = await targets('xl/workbook.xml')
  const paths = new Map<string, string>()
  for (const sheet of parseSheetElements(bookXml)) {
    const target = bookRels.find((rel) => rel.id === sheet.relationshipId)?.target
    if (target) paths.set(sheet.name.toLowerCase(), resolveRelTarget('xl/workbook.xml', target))
  }

  const sheets = new Map<string, { xml: string; edits: CellEdits }>()
  for (const { ref, count, points } of chartCellEdits(partXml, patch)) {
    const named = referencedCells(ref)
    const path = named && paths.get(named.sheet.toLowerCase())
    if (!named || !path || !zip.file(path)) continue
    const sheet = sheets.get(path) ?? { xml: await read(path), edits: new Map() }
    let { cells } = named
    if (cells.length !== count) {
      const hidden = hiddenIn(sheet.xml)
      cells = cells.filter((address) => !hidden(address))
      if (cells.length !== count) continue
    }
    for (const [i, value] of points) sheet.edits.set(cells[i], value)
    sheets.set(path, sheet)
  }
  if (sheets.size === 0) return null

  const renames: Array<{ table: string; names: Map<string, string> }> = []
  const parts = new Map<string, string>()
  const strings = (
    (await read('xl/sharedStrings.xml')).match(/<si\b[^>]*>[\s\S]*?<\/si>/g) ?? []
  ).map(textOf)
  for (const [path, { xml, edits }] of sheets) {
    for (const rel of await targets(path)) {
      if (rel.type !== TABLE_REL_TYPE) continue
      const tablePath = resolveRelTarget(path, rel.target)
      const table = await read(tablePath)
      const names = settleHeaders(table, xml, strings, edits)
      if (names.size === 0) continue
      parts.set(tablePath, renameTableColumns(table, names))
      renames.push({ table: tableDisplayName(table) ?? '', names })
    }
  }

  let formulaGone = false
  for (const [path, { xml, edits }] of sheets) {
    const edited = ({ row, column }: { row: number; column: number }) =>
      edits.has(formatAddress(row, column))
    const plain = materializeSharedFormulaGroups(
      xml,
      ({ anchor }) => edited(anchor),
      edited,
      'cached-value',
    )
    const written = writeCells(plain, edits)
    formulaGone ||= written.formulaGone
    parts.set(path, written.xml)
  }
  // formulas that name a renamed column follow it, on every sheet
  if (renames.length > 0) {
    const tables = Object.keys(zip.files).filter((path) => /^xl\/tables\/[^/]+$/.test(path))
    for (const path of new Set(['xl/workbook.xml', ...paths.values(), ...tables])) {
      const before = parts.get(path) ?? (await read(path))
      const after = before.replace(FORMULA, (_, open: string, formula: string) => {
        const text = decodeXmlText(formula)
        const now = renames.reduce((f, { table, names }) => renameColumns(f, table, names), text)
        return open + (now === text ? formula : escapeXmlText(now))
      })
      if (after !== before) parts.set(path, after)
    }
  }
  // the order of calculation, which Excel makes anew: it would name a cell without a formula
  const chain = bookRels.find((rel) => rel.target.endsWith('calcChain.xml'))
  if (formulaGone && chain?.id) {
    const relsPath = relsPathFor('xl/workbook.xml')
    zip.remove('xl/calcChain.xml')
    parts.set(relsPath, removeRelationshipById(await read(relsPath), chain.id))
    parts.set(
      '[Content_Types].xml',
      removePartOverride(await read('[Content_Types].xml'), 'xl/calcChain.xml'),
    )
  }
  // the formulas that stay show results from before the edit until Excel works them out
  if (chain || [...parts.values()].some((xml) => /<f\b/.test(xml))) {
    const book = parts.get('xl/workbook.xml') ?? bookXml
    const calc = /<calcPr\b(?![^>]*\sfullCalcOnLoad=)/
    parts.set('xl/workbook.xml', book.replace(calc, '<calcPr fullCalcOnLoad="1"'))
  }
  for (const [path, xml] of parts) zip.file(path, xml)
  return zipToBase64(zip)
}
