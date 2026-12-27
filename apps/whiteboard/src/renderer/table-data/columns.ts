import { HEADER_WORDS } from './strings-headers'

/** Which column of a table holds each part of the diagram drawn from it. */
export interface TableMapping {
  // the first row names the columns
  header: boolean
  name: number
  // what the rows are told apart and pointed at by, where that is not the name
  id?: number
  // the rows a row is joined to, by their id or name
  to?: number
  // what a row's `to` is to it: the one it sits under, or the one that comes after it
  links: 'parent' | 'next'
  label?: number
  lane?: number
  shape?: number
  // written under the name
  details: number[]
  layout: 'auto' | 'tree' | 'layered' | 'mindmap'
  direction: 'down' | 'right'
}

export const MAX_DETAILS = 3
type Role = keyof typeof HEADER_WORDS
const ID_WORD = /[\s_\-.#](?:id|no|nr|code|key|num|number)$/i
const ID_HUMP = /[a-z](?:ID|Id|No)$/

export const folded = (text: string): string =>
  text
    .normalize('NFKC')
    .toLowerCase()
    .replace(/[\s_\-./\\:()[\]#*'"]+/g, '')

// A heading means a part when it is one of the part's words, or holds one that is long enough
// not to be there by chance.
function says(heading: string, role: Role): boolean {
  const word = folded(heading)
  if (!word) return false
  // "Employee ID", "Step no.", "taskId": what a thing is numbered by is the last word of its heading
  const last = heading.replace(/[\s:;.)\]*]+$/, '').trim()
  if (role === 'id' && (ID_WORD.test(last) || ID_HUMP.test(last))) return true
  return HEADER_WORDS[role].some((known) => {
    if (word === known) return true
    const long = /[^\u0020-\u024f]/.test(known) ? known.length >= 2 : known.length >= 4
    return long && word.includes(known)
  })
}

/** The rows a cell names: the whole of it where that is a row, or else its parts. */
export function named(cell: string, known: (name: string) => boolean): string[] {
  const whole = cell.trim()
  if (!whole) return []
  if (known(whole)) return [whole]
  const parts = whole
    .split(/[,;\n\uFF0C\uFF1B\u3001|]/)
    .map((part) => part.trim())
    .filter(Boolean)
  return parts.length ? parts : [whole]
}

interface Column {
  at: number
  heading: string
  values: string[]
  filled: string[]
  distinct: Set<string>
}

function columnsOf(rows: readonly string[][], header: boolean): Column[] {
  const body = header ? rows.slice(1) : rows
  return (rows[0] ?? []).map((heading, at) => {
    const values = body.map((row) => row[at] ?? '')
    const filled = values.filter(Boolean)
    return {
      at,
      heading: header ? heading : '',
      values,
      filled,
      distinct: new Set(filled.map(folded)),
    }
  })
}

// one row to a value, or nearly
const unique = (column: Column) =>
  column.filled.length >= 2 && column.distinct.size >= column.filled.length * 0.9

// how much of what `from` names is a row of `target`, and how often a row other than its own
function reach(from: Column, target: Column) {
  let names = 0
  let found = 0
  let others = 0
  from.values.forEach((cell, row) => {
    for (const name of named(cell, (whole) => target.distinct.has(folded(whole)))) {
      names++
      if (!target.distinct.has(folded(name))) continue
      found++
      if (folded(name) !== folded(target.values[row] ?? '')) others++
    }
  })
  return { names, share: names ? found / names : 0, others }
}

/**
 * Whether the first row names the columns: every cell written, no two alike, and none of them
 * a value the rows below use.
 */
export function hasHeader(rows: readonly string[][]): boolean {
  const [first, ...body] = rows
  if (!first || !body.length || first.some((cell) => !cell)) return false
  if (new Set(first.map(folded)).size !== first.length) return false
  if (first.some((cell) => /^[\d.,\s-]+$/.test(cell))) return false
  const used = new Set(body.flatMap((row) => row.map(folded)))
  return (
    first.some((cell) => (Object.keys(HEADER_WORDS) as Role[]).some((role) => says(cell, role))) ||
    !first.some((cell) => used.has(folded(cell)))
  )
}

// short values with a number in each: what rows are numbered by, not what they are called
const codes = (column: Column) =>
  column.filled.every((value) => /^[\w.#-]{1,16}$/.test(value) && /\d/.test(value))

/**
 * The mapping a table most likely means, read from what its cells hold before what its
 * headings say: the column whose cells name the rows of another column joins the rows, and
 * that other column is what they are told apart by.
 */
export function detectMapping(rows: readonly string[][], header = hasHeader(rows)): TableMapping {
  const columns = columnsOf(rows, header)
  const means = (column: Column, role: Role) => says(column.heading, role)
  let best: { to: Column; key: Column; score: number } | undefined
  for (const to of columns) {
    const told = means(to, 'parent') || means(to, 'next')
    for (const key of columns) {
      if (key === to || !unique(key)) continue
      const { names, share, others } = reach(to, key)
      if (!names || !others || (share < 0.8 && !(told && share >= 0.3))) continue
      // a heading that says so outweighs a better match, and an earlier key column a later one
      const score = share + (told ? 1 : 0) - key.at * 0.001
      if (!best || score > best.score) best = { to, key, score }
    }
  }
  // a list of lines, one to a row: two columns that share their values
  if (!best && columns.length >= 2) {
    const told = columns.find((column) => means(column, 'parent') || means(column, 'next'))
    const [from, to] = told
      ? [columns.find((column) => column !== told)!, told]
      : [columns[0], columns[1]]
    const shared = [...to.distinct].filter((value) => from.distinct.has(value)).length
    if (told || (columns.length === 2 && shared > 0 && !unique(from)))
      best = { to, key: from, score: 0 }
  }
  const free = (column: Column) => column !== best?.to && column !== best?.key
  const wordy = (column: Column) => column.filled.length >= column.values.length / 2
  let name = best?.key
  let id: Column | undefined
  if (best) {
    const other =
      columns.find((column) => free(column) && means(column, 'name') && wordy(column)) ??
      columns.find(
        (column) =>
          free(column) &&
          wordy(column) &&
          !codes(column) &&
          column.distinct.size >= column.filled.length / 2 &&
          !(['shape', 'lane', 'label'] as const).some((role) => means(column, role)),
      )
    // a column headed as the name is the name, however much its values look like numbers
    const called = means(best.key, 'name') && !means(best.key, 'id')
    if (other && !called && (means(best.key, 'id') || codes(best.key))) {
      id = best.key
      name = other
    }
  } else {
    name =
      columns.find((column) => means(column, 'name') && !means(column, 'id')) ??
      columns.find((column) => unique(column) && !codes(column)) ??
      columns[0]
    id = columns.find((column) => column !== name && means(column, 'id') && unique(column))
  }
  const to = best?.to
  const links: TableMapping['links'] = !to
    ? 'next'
    : means(to, 'parent')
      ? 'parent'
      : means(to, 'next')
        ? 'next'
        : under(to, id ?? name!)
          ? 'parent'
          : 'next'
  const taken = new Set([name, id, to])
  const pick = (role: Role, fits: (column: Column) => boolean = () => true) => {
    const column = columns.find((item) => !taken.has(item) && means(item, role) && fits(item))
    if (column) taken.add(column)
    return column
  }
  const label = to && pick('label')
  const shape = pick('shape')
  // who does a step is a lane of a flow; in an organisation it is a line under the name
  const lane =
    links === 'next' && to
      ? pick('lane', (column) => column.distinct.size >= 2 && column.distinct.size <= 12)
      : undefined
  const details =
    links === 'parent'
      ? columns
          .filter((column) => !taken.has(column) && means(column, 'detail') && wordy(column))
          .slice(0, MAX_DETAILS)
      : []
  return {
    header,
    name: name?.at ?? 0,
    ...(id ? { id: id.at } : {}),
    ...(to ? { to: to.at } : {}),
    links,
    ...(label ? { label: label.at } : {}),
    ...(lane ? { lane: lane.at } : {}),
    ...(shape ? { shape: shape.at } : {}),
    details: details.map((column) => column.at),
    layout: 'auto',
    direction: 'down',
  }
}

// Rows that each name one other row, several of them the same one, sit under it; a row that
// names several, or a chain where each is named once, is a flow.
function under(to: Column, key: Column): boolean {
  const known = (whole: string) => key.distinct.has(folded(whole))
  const lists = to.values.map((cell) => named(cell, known))
  if (lists.some((list) => list.length > 1)) return false
  const all = lists.flat().map(folded)
  return new Set(all).size < all.length
}

/** The mapping kept to the columns the table has: a column that is gone is dropped. */
export function fitMapping(mapping: TableMapping, width: number): TableMapping {
  const has = (column?: number) => column !== undefined && column >= 0 && column < width
  const { id, to, label, lane, shape, ...rest } = mapping
  return {
    ...rest,
    name: has(mapping.name) ? mapping.name : 0,
    ...(has(id) ? { id } : {}),
    ...(has(to) ? { to } : {}),
    ...(has(to) && has(label) ? { label } : {}),
    ...(has(lane) ? { lane } : {}),
    ...(has(shape) ? { shape } : {}),
    details: mapping.details.filter(has).slice(0, MAX_DETAILS),
  }
}
