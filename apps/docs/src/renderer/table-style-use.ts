import type { ParsedDoc, TableModel } from '@genoffice/docx-engine'

// The document stylesheet carries rules only for the table styles some table
// names: a file can define a hundred it never uses, and every cell and cell
// paragraph is tried against each style's rules on every style recalculation.

const drawn = new Set<string>()
let served: ReadonlySet<string> | null = null
const listeners = new Set<() => void>()
let queued = false

function collect(table: TableModel, into: Set<string>): void {
  if (table.tblStyleId) into.add(table.tblStyleId)
  for (const row of table.rows)
    for (const cell of row) for (const nested of cell.nestedTables ?? []) collect(nested, into)
}

/** the table styles the file's tables name, plus every one drawn in this window.
 *  The result counts as what the mounted stylesheet has: call it only to build that sheet */
export function tableStylesInUse(parsed: Pick<ParsedDoc, 'blocks'>): ReadonlySet<string> {
  const used = new Set(drawn)
  for (const block of parsed.blocks) if (block.table) collect(block.table, used)
  served = used
  return used
}

function notifySoon(): void {
  if (queued) return
  queued = true
  queueMicrotask(() => {
    queued = false
    // a stylesheet built since (a document being opened draws first) has it
    const current = served
    if (current && [...drawn].every((id) => current.has(id))) return
    for (const listener of [...listeners]) listener()
  })
}

/** a table naming this style is being drawn; a style the stylesheet was built
 *  without (applied, pasted, in a header) asks for a rebuild */
export function noteTableStyleDrawn(styleId: string): void {
  if (drawn.has(styleId)) return
  drawn.add(styleId)
  if (!served?.has(styleId)) notifySoon()
}

export function onTableStyleFirstDrawn(listener: () => void): () => void {
  listeners.add(listener)
  // a style drawn while nobody listened
  notifySoon()
  return () => listeners.delete(listener)
}

export function resetTableStyleUseForTests(): void {
  drawn.clear()
  listeners.clear()
  served = null
  queued = false
}
