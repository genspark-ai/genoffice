export const MAX_TABLE_ROWS = 1000
export const MAX_TABLE_COLUMNS = 40
const MAX_TABLE_TEXT = 4_000_000
export const MAX_TABLE_BYTES = 8 * 1024 * 1024
export const TABLE_FILE_RE = /\.(?:csv|tsv|tab)$/i
export const TABLE_ACCEPT = '.csv,.tsv,.tab'

export interface Table {
  rows: string[][]
  // rows past the most a diagram is drawn from, left out
  more: number
}

// the cells of delimited text, a quoted cell keeping its separators and line breaks
function cells(source: string, separator: string): string[][] {
  const rows: string[][] = []
  let row: string[] = []
  let cell = ''
  let quoted = false
  let fresh = true
  const end = () => {
    row.push(cell)
    cell = ''
    fresh = true
  }
  for (let at = 0; at < source.length; at++) {
    const char = source[at]
    if (quoted) {
      if (char !== '"') cell += char
      else if (source[at + 1] === '"') {
        cell += '"'
        at++
      } else quoted = false
    } else if (char === '"' && fresh) {
      quoted = true
      fresh = false
    } else if (char === separator) end()
    else if (char === '\n' || char === '\r') {
      if (char === '\r' && source[at + 1] === '\n') at++
      end()
      rows.push(row)
      row = []
    } else {
      cell += char
      fresh = false
    }
  }
  if (cell || row.length) {
    end()
    rows.push(row)
  }
  return rows
}

// Prefer tabs outside quoted cells, then whichever of commas and semicolons gives more cells.
function separatorOf(source: string): string | undefined {
  const first = source.slice(0, source.search(/[\r\n]|$/))
  if (first.includes('\t') && first.replace(/(?:^|[,;])"(?:""|[^"])*"/g, '').includes('\t'))
    return '\t'
  const count = (separator: string) => cells(first, separator)[0]?.length ?? 1
  const [commas, semicolons] = [count(','), count(';')]
  if (Math.max(commas, semicolons) < 2) return source.includes('\t') ? '\t' : undefined
  return semicolons > commas ? ';' : ','
}

/**
 * The table in delimited text (tabs as copied from a spreadsheet, or a CSV's commas or
 * semicolons): at least two rows of at least two columns, every row as wide as the widest,
 * without the rows and columns nothing is written in.
 */
export function tableOf(source: string): Table | undefined {
  if (source.length > MAX_TABLE_TEXT) return
  const text = source.replace(/^\uFEFF/, '')
  const separator = separatorOf(text)
  if (!separator) return
  const filled = cells(text, separator)
    .map((row) => row.map((cell) => cell.trim()))
    .filter((row) => row.some(Boolean))
  const width = Math.min(MAX_TABLE_COLUMNS, Math.max(0, ...filled.map((row) => row.length)))
  const kept = Array.from({ length: width }, (_, column) => column).filter((column) =>
    filled.some((row) => row[column]),
  )
  if (filled.length < 2 || kept.length < 2) return
  return {
    rows: filled.slice(0, MAX_TABLE_ROWS).map((row) => kept.map((column) => row[column] ?? '')),
    more: Math.max(0, filled.length - MAX_TABLE_ROWS),
  }
}

/** Pasted text that is cells copied from a spreadsheet: tabs, the same number in every row. */
export function pastedTable(text: string): Table | undefined {
  if (!text.includes('\t')) return
  const body = text.replace(/^\uFEFF/, '')
  const widths = new Set(
    cells(body, '\t')
      .filter((row) => row.some((cell) => cell.trim()))
      .map((row) => row.length),
  )
  return widths.size === 1 && !widths.has(1) ? tableOf(body) : undefined
}
