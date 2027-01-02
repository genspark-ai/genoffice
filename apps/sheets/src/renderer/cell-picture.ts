/**
 * A picture placed in a cell is that cell's content, and the grid keeps it
 * there: in `custom`, which Univer moves, clears, copies into undo steps and
 * restores together with the rest of the cell. So a sort, a drag, a cut, a
 * shift and their undo all take the picture along, with nothing here for any
 * of them. The journal reads it from the cell like any other content.
 */
import type { CustomData, ICellData, Nullable } from '@univerjs/core'

import type { UniverWorksheet } from './univer-state'

const CELL_PICTURE_KEY = 'xlsxPicture'
/// What a cell past the display cap shows in place of its picture.
export const PICTURE_PLACEHOLDER = '#VALUE!'

/// The cell's picture: a data URL for one placed this session, otherwise what
/// the file's cell says, which is also its media id (`CellPictures::id` in
/// the engine): Excel's `vm` number, or WPS's DISPIMG formula with its `=`.
export function cellPicture(cell: unknown): string | undefined {
  const custom = (cell as Nullable<ICellData>)?.custom
  const picture: unknown = custom?.[CELL_PICTURE_KEY]
  return typeof picture === 'string' ? picture : undefined
}

/// `custom` also carries a cell's protection flags, which stay.
export function customWithPicture(
  custom: Nullable<CustomData>,
  picture: string | undefined,
): CustomData | null {
  const { [CELL_PICTURE_KEY]: _replaced, ...rest } = custom ?? {}
  if (picture !== undefined) rest[CELL_PICTURE_KEY] = picture
  return Object.keys(rest).length > 0 ? rest : null
}

/// Makes `picture` the whole content of a cell, or empties it; false when the
/// cell did not take the write (a protected one).
export function setCellPicture(
  worksheet: UniverWorksheet,
  row: number,
  column: number,
  picture: string | undefined,
  placeholder: string | null = null,
): boolean {
  const read = (): Nullable<ICellData> => worksheet.getSheet().getCellRaw(row, column)
  worksheet.getRange(row, column).setValues([[{ ...onlyPicture(read(), picture), v: placeholder }]])
  return cellPicture(read()) === picture
}

/// `cell` with `picture` as its whole content, or with none.
export function onlyPicture(cell: Nullable<ICellData>, picture: string | undefined): ICellData {
  return { v: null, f: null, si: null, p: null, custom: customWithPicture(cell?.custom, picture) }
}

/// The media type a picture placed in a cell can have; null for anything else.
export function embeddedImageType(
  dataUrl: string,
): 'image/png' | 'image/jpeg' | 'image/gif' | null {
  const mime = /^data:([^;,]+)[;,]/.exec(dataUrl)?.[1]
  return (['image/png', 'image/jpeg', 'image/gif'] as const).find((type) => type === mime) ?? null
}
