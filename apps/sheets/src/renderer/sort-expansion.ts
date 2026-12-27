/// A block of cells by its first and last row and column.
export interface SortBounds {
  readonly startRow: number
  readonly endRow: number
  readonly startColumn: number
  readonly endColumn: number
}

export interface SortExpansion {
  /// The selection with the columns next to it that hold data in its rows.
  readonly range: SortBounds
  /// Where the column sorted by, the first one of the selection, stands in `range`.
  readonly keyOffset: number
}

/**
 * Excel's "expand the selection" for a sort of part of a block of data: the
 * selection grows sideways over every column next to it that holds data in the
 * selected rows, and stops at the first column that holds none. The rows stay
 * the selected ones: a sort here moves the rows that are selected, no others.
 * Null when nothing lies next to the selection, so there is nothing to ask.
 *
 * `last` bounds what is read: nothing lies below its row or to the right of
 * its column. With the last row that holds anything, a selection of whole
 * columns is read down to there, not to the sheet's end. The engine's
 * expandToContinuousRange is not used for this: it also grows up and down,
 * and reads the selection's full height for every step.
 */
export function sortExpansion(
  hasData: (row: number, column: number) => boolean,
  selection: SortBounds,
  last: { readonly row: number; readonly column: number },
): SortExpansion | null {
  const endRow = Math.min(selection.endRow, last.row)
  const columnHasData = (column: number): boolean => {
    for (let row = selection.startRow; row <= endRow; row += 1) {
      if (hasData(row, column)) return true
    }
    return false
  }
  let startColumn = selection.startColumn
  while (startColumn > 0 && columnHasData(startColumn - 1)) startColumn -= 1
  let endColumn = selection.endColumn
  while (endColumn < last.column && columnHasData(endColumn + 1)) endColumn += 1
  if (startColumn === selection.startColumn && endColumn === selection.endColumn) return null
  return {
    range: { ...selection, startColumn, endColumn },
    keyOffset: selection.startColumn - startColumn,
  }
}
