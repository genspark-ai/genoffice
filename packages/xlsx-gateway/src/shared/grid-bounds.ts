/** Excel grid extent: larger addresses are unaddressable (and unopenable) in Excel. */
export const MAX_GRID_ROWS = 1_048_576
export const MAX_GRID_COLUMNS = 16_384

/**
 * The same as regular expressions: rows 1 to 1048576, columns A to XFD. What only
 * looks like a cell because it is beyond them is a name, such as YTD2024.
 */
export const GRID_ROW =
  '0*(?:[1-9][0-9]{0,5}|10(?:[0-3][0-9]{4}|4(?:[0-7][0-9]{3}|8(?:[0-4][0-9]{2}|5(?:[0-6][0-9]|7[0-6])))))'
export const GRID_COLUMN = '(?:[A-Z]{1,2}|[A-W][A-Z]{2}|X[A-E][A-Z]|XF[A-D])'

/**
 * An area as the app sends it, cut off at the end of the sheet: when a row is
 * inserted, the app's model moves the end of A2:A1048576 along.
 */
export function areaOnGrid<T extends { readonly endRow: number; readonly endColumn: number }>(
  area: T,
): T {
  return {
    ...area,
    endRow: Math.min(area.endRow, MAX_GRID_ROWS - 1),
    endColumn: Math.min(area.endColumn, MAX_GRID_COLUMNS - 1),
  }
}

/** The same for a list. An area that was pushed off whole is gone, like its cells. */
export function areasOnGrid<
  T extends {
    readonly startRow: number
    readonly endRow: number
    readonly startColumn: number
    readonly endColumn: number
  },
>(areas: readonly T[]): T[] {
  return areas
    .filter((area) => area.startRow < MAX_GRID_ROWS && area.startColumn < MAX_GRID_COLUMNS)
    .map(areaOnGrid)
}
