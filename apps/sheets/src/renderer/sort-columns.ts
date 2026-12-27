/// A column the Sort dialog offers: its letter label and the text of its first cell.
export interface SortColumn {
  readonly label: string
  readonly header: string
  readonly colIndex: number
}

/// The header text while the list has headers, the letter otherwise or for an empty header cell.
export function sortColumnLabel(column: SortColumn, hasHeader: boolean): string {
  return hasHeader && column.header !== '' ? column.header : column.label
}

/// The column the Sort dialog's first level starts on: `keyColumn`, a sheet column, when the list
/// has it, else the first of the list; null for an empty list.
export function firstSortColumn(
  columns: readonly SortColumn[],
  keyColumn: number | null,
): number | null {
  const column = columns.find((candidate) => candidate.colIndex === keyColumn) ?? columns[0]
  return column?.colIndex ?? null
}
