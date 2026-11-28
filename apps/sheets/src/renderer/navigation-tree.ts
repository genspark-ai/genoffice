/// Excel's Navigation pane (View ▸ Navigation): every sheet of the workbook,
/// each with the things on it a reader jumps to — tables, named ranges,
/// charts, pictures and shapes. Built from plain data so the pane and its
/// tests share one shape; App supplies the live sheets and names and the
/// file's tables and drawings.

export interface NavCellArea {
  readonly startRow: number
  readonly startColumn: number
  readonly endRow: number
  readonly endColumn: number
}

export type NavItemKind = 'table' | 'name' | 'chart' | 'picture' | 'shape'

export interface NavItem {
  readonly kind: NavItemKind
  /// the item's own name; '' for an unnamed drawing, which the pane calls
  /// by its kind and `ordinal` ("Chart 2"), as Excel does
  readonly label: string
  readonly ordinal?: number
  /// where a click goes: the item's range, or the cell a drawing sits on
  readonly area: NavCellArea
}

export interface NavSheet {
  readonly id: string
  readonly name: string
  readonly hidden: boolean
  readonly items: readonly NavItem[]
}

export interface NavigationInput {
  readonly sheets: readonly { id: string; name: string; hidden: boolean }[]
  readonly tables: readonly { sheetId: string; name?: string | undefined; range: NavCellArea }[]
  /// defined names with the formula they stand for; a name that is not a
  /// plain range on one sheet (a constant, a formula) has nowhere to go
  readonly names: readonly { name: string; formula: string }[]
  readonly visuals: readonly {
    sheetId: string
    kind: string
    name?: string | undefined
    chartTitle?: string | undefined
    fromRow: number
    fromColumn: number
  }[]
}

/** "A1" → 0-based row and column; null when it is not a cell reference */
function parseCell(ref: string): { row: number; column: number } | null {
  const match = /^\$?([A-Za-z]{1,3})\$?(\d{1,7})$/.exec(ref)
  if (!match) return null
  let column = 0
  for (const ch of match[1]!.toUpperCase()) column = column * 26 + (ch.charCodeAt(0) - 64)
  const row = Number(match[2])
  if (column < 1 || column > 16_384 || row < 1 || row > 1_048_576) return null
  return { row: row - 1, column: column - 1 }
}

/**
 * The sheet and range a defined name points at: `Sheet1!$A$1:$B$5`,
 * `'Q1 Data'!$C$3`. Anything else (constants, formulas, several areas,
 * whole rows or columns) is not a place to jump to.
 */
export function nameTarget(formula: string): { sheetName: string; area: NavCellArea } | null {
  const text = formula.trim().replace(/^=/, '')
  const match = /^(?:'((?:[^']|'')+)'|([^'!:\s]+))!([^!:\s]+)(?::([^!:\s]+))?$/.exec(text)
  if (!match) return null
  const sheetName = match[1] !== undefined ? match[1].replace(/''/g, "'") : match[2]!
  const start = parseCell(match[3]!)
  const end = match[4] !== undefined ? parseCell(match[4]) : start
  if (!start || !end) return null
  return {
    sheetName,
    area: {
      startRow: Math.min(start.row, end.row),
      startColumn: Math.min(start.column, end.column),
      endRow: Math.max(start.row, end.row),
      endColumn: Math.max(start.column, end.column),
    },
  }
}

const KIND_ORDER: Record<NavItemKind, number> = {
  table: 0,
  name: 1,
  chart: 2,
  picture: 3,
  shape: 4,
}

/** the sheets in workbook order, each with its items grouped by kind, then by name */
export function navigationTree(input: NavigationInput): NavSheet[] {
  const byId = new Map<string, NavItem[]>()
  const idByName = new Map<string, string>()
  for (const sheet of input.sheets) {
    byId.set(sheet.id, [])
    idByName.set(sheet.name.toLowerCase(), sheet.id)
  }
  const add = (sheetId: string | undefined, item: NavItem) => {
    if (sheetId) byId.get(sheetId)?.push(item)
  }
  for (const table of input.tables) {
    if (table.name) add(table.sheetId, { kind: 'table', label: table.name, area: table.range })
  }
  for (const name of input.names) {
    // Excel lists its own built-ins (print areas, filter ranges) nowhere
    if (name.name.startsWith('_xlnm.') || name.name.startsWith('_')) continue
    const target = nameTarget(name.formula)
    if (!target) continue
    add(idByName.get(target.sheetName.toLowerCase()), {
      kind: 'name',
      label: name.name,
      area: target.area,
    })
  }
  const counters = new Map<string, number>()
  for (const visual of input.visuals) {
    const kind: NavItemKind | null =
      visual.kind === 'chart'
        ? 'chart'
        : visual.kind === 'image'
          ? 'picture'
          : visual.kind === 'shape'
            ? 'shape'
            : null
    if (!kind) continue
    const counterKey = `${visual.sheetId}:${kind}`
    const n = (counters.get(counterKey) ?? 0) + 1
    counters.set(counterKey, n)
    add(visual.sheetId, {
      kind,
      label: visual.name?.trim() || visual.chartTitle?.trim() || '',
      ordinal: n,
      area: {
        startRow: visual.fromRow,
        startColumn: visual.fromColumn,
        endRow: visual.fromRow,
        endColumn: visual.fromColumn,
      },
    })
  }
  return input.sheets.map((sheet) => ({
    id: sheet.id,
    name: sheet.name,
    hidden: sheet.hidden,
    items: (byId.get(sheet.id) ?? []).sort(
      (a, b) =>
        KIND_ORDER[a.kind] - KIND_ORDER[b.kind] ||
        a.label.localeCompare(b.label) ||
        (a.ordinal ?? 0) - (b.ordinal ?? 0),
    ),
  }))
}

/** keeps the sheets and items whose name holds `query` (a matching sheet keeps all its items) */
export function filterNavigation(tree: readonly NavSheet[], query: string): NavSheet[] {
  const q = query.trim().toLowerCase()
  if (!q) return [...tree]
  const out: NavSheet[] = []
  for (const sheet of tree) {
    if (sheet.name.toLowerCase().includes(q)) {
      out.push(sheet)
      continue
    }
    const items = sheet.items.filter((item) => item.label.toLowerCase().includes(q))
    if (items.length > 0) out.push({ ...sheet, items })
  }
  return out
}
