/**
 * Excel's Center Across Selection (`horizontal="centerContinuous"`) as the
 * grid stores it. Kept free of render imports: the journal, the echo and the
 * print layout read it too.
 */
import { cellPicture } from './cell-picture'

/// Stored in `IStyleData.ht`; outside Univer's own HorizontalAlign values.
export const CENTER_ACROSS_ALIGN = 7

export function isCenterAcross(style: { ht?: unknown } | null | undefined): boolean {
  return style?.ht === CENTER_ACROSS_ALIGN
}

/// Last column of the run that starts at `column`: the cells after it for
/// which `continues` holds (blank and center-across), up to `lastColumn`.
export function centerAcrossRunEnd(
  column: number,
  lastColumn: number,
  continues: (column: number) => boolean,
): number {
  let end = column
  while (end < lastColumn && continues(end + 1)) end += 1
  return end
}

export function isBlankCell(
  cell:
    { v?: unknown; f?: unknown; si?: unknown; p?: unknown; custom?: unknown } | null | undefined,
): boolean {
  if (!cell) return true
  const empty = (cell.v == null || cell.v === '') && !cell.f && !cell.si && !cell.p
  return empty && cellPicture(cell) === undefined
}
