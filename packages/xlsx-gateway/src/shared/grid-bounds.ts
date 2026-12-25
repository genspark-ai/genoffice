/** Excel grid extent: larger addresses are unaddressable (and unopenable) in Excel. */
export const MAX_GRID_ROWS = 1_048_576
export const MAX_GRID_COLUMNS = 16_384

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
