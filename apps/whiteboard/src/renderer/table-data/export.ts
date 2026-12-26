import { MAX_KEY, type ArrowShape, type Shape } from '../../shared/board'
import { connectable } from '../connectors'
import { laneAt } from '../swimlanes'
import { lineKey, same } from './diagram'

// the headings a table of a diagram has in every language, so the table reads back as it was written
export const TABLE_HEADINGS = ['ID', 'Text', 'Next', 'Line label', 'Shape', 'Lane'] as const
const PART = /[,;\n\uFF0C\uFF1B\u3001|]/

export interface DiagramTable {
  rows: string[][]
  // the page's objects, each row's with the key the table knows it by
  shapes: Shape[]
}

const listed = (shape: Shape): shape is Shape & { text: string } =>
  shape.type !== 'arrow' && 'text' in shape && connectable(shape) && shape.type !== 'comment'

/**
 * The diagram on a page as a table: a row for each object with words, what it is joined to
 * and what its lines say. Every row's object gets a key where it had none, so the table
 * pasted back after it was edited changes these objects instead of drawing new ones.
 */
export function diagramTable(shapes: Shape[], id: () => string): DiagramTable | undefined {
  const taken = new Set<string>()
  const keyed = new Map<string, string>()
  const items = shapes.filter(listed)
  if (!items.length) return
  for (const shape of items) {
    if (!shape.key || !shape.table || taken.has(same(shape.key))) continue
    taken.add(same(shape.key))
    keyed.set(shape.id, shape.key)
  }
  let next = 0
  for (const shape of items) {
    if (keyed.has(shape.id)) continue
    let key = `N${++next}`
    while (taken.has(same(key))) key = `N${++next}`
    taken.add(same(key))
    keyed.set(shape.id, key)
  }
  // an object no table drew joins the one drawing the page has, or one of its own
  const drawings = new Set(items.flatMap((shape) => (shape.table ? [shape.table] : [])))
  const fallback = drawings.size === 1 ? [...drawings][0] : id()
  const tableOf = (shape: Shape) => (shape.key && shape.table ? shape.table : fallback)
  const tables = new Map(items.map((shape) => [shape.id, tableOf(shape)]))
  const out = new Map<string, ArrowShape[]>()
  for (const shape of shapes) {
    if (shape.type !== 'arrow' || !shape.from || !shape.to) continue
    if (!keyed.has(shape.from) || !keyed.has(shape.to) || shape.from === shape.to) continue
    out.set(shape.from, [...(out.get(shape.from) ?? []), shape])
  }
  const lanes = items.map((shape) => laneAt(shapes, shape)?.text ?? '')
  const width = lanes.some(Boolean) ? TABLE_HEADINGS.length : TABLE_HEADINGS.length - 1
  const rows: string[][] = [TABLE_HEADINGS.slice(0, width)]
  items.forEach((shape, index) => {
    const lines = out.get(shape.id) ?? []
    const to = lines.map((line) => keyed.get(line.to!)!)
    const labels = lines.map((line) => line.label ?? '')
    const kind = shape.type === 'rectangle' ? (shape.shape ?? 'rectangle') : shape.type
    const row = (next: string, label: string, first = true) =>
      [
        keyed.get(shape.id)!,
        first ? shape.text : '',
        next,
        label,
        first ? kind : '',
        first ? lanes[index] : '',
      ].slice(0, width)
    // one row says all its lines, unless a key or a label would be taken for several
    const plain = lines.length < 2 || ![...to, ...labels].some((part) => PART.test(part))
    if (plain) rows.push(row(to.join(', '), labels.some(Boolean) ? labels.join(', ') : ''))
    else lines.forEach((_, at) => rows.push(row(to[at], labels[at], at === 0)))
  })
  // the lines it lists are the table's from here on: a later copy of it moves or removes them
  const stamp = (shape: Shape): Shape => {
    const listedLine = shape.type === 'arrow' && out.get(shape.from ?? '')?.includes(shape)
    if (shape.type === 'arrow' && !listedLine) return shape
    const key =
      shape.type === 'arrow'
        ? lineKey(keyed.get(shape.from!)!, keyed.get(shape.to!)!)
        : keyed.get(shape.id)
    const table = tables.get(shape.type === 'arrow' ? shape.from! : shape.id)
    if (!key || key.length > MAX_KEY || !table || (shape.key === key && shape.table === table))
      return shape
    return { ...shape, key, table }
  }
  const stamped = shapes.map(stamp)
  return { rows, shapes: stamped.some((shape, at) => shape !== shapes[at]) ? stamped : shapes }
}

/** Rows as delimited text, a cell quoted where it holds the separator, a quote or a line break. */
export function tableText(rows: readonly string[][], separator: '\t' | ','): string {
  const cell = (value: string) =>
    value.includes(separator) || /["\r\n]/.test(value) ? `"${value.replace(/"/g, '""')}"` : value
  return rows.map((row) => row.map(cell).join(separator)).join('\r\n') + '\r\n'
}
