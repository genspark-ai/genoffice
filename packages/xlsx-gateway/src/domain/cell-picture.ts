/// A picture placed in a cell is the cell's content, but the file keeps only
/// a placeholder error there and names the picture beside it (`vm`). Read as
/// this value instead, the picture goes wherever the cell's value goes; the
/// writer turns it back. Low surrogates without their high half only: no file
/// can hold them as text (XML 1.0 forbids them, the reader never yields them
/// and the writer drops them), so no real text is ever taken for a picture.
const PICTURE = 0xdc00

export function pictureCellValue(vm: number): string {
  return String.fromCharCode(PICTURE, ...[...String(vm)].map((digit) => PICTURE + 1 + +digit))
}

export function cellValuePicture(value: unknown): number | undefined {
  if (typeof value !== 'string' || !/^\udc00[\udc01-\udc0a]+$/.test(value)) return undefined
  return Number(
    [...value.slice(1)].map((digit) => String(digit.charCodeAt(0) - PICTURE - 1)).join(''),
  )
}

/// What a reader finds in the cell: the placeholder, for a picture.
export function visibleCellValue<T>(value: T): T | string {
  return cellValuePicture(value) === undefined ? value : '#VALUE!'
}
