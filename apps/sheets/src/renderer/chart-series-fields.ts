import { columnLabel, type PickedRange } from './function-arguments'

const comparable = (ref: string): string => ref.replace(/\$/g, '').toUpperCase()

/// What a series range field asks the chart to read: null when the field is
/// blank or still shows the series' current reference. Excel shows these
/// fields with a leading `=`, so one is accepted.
export function editedSeriesRef(input: string, current: string | undefined): string | null {
  const text = input.trim().replace(/^=\s*/, '')
  if (text === '') return null
  return current !== undefined && comparable(text) === comparable(current) ? null : text
}

/// A grid pick in the spelling chart references are stored in; null for a
/// header or select-all pick, which a series cannot take (the corners of such
/// a selection span the whole sheet band, blanks included).
export function pickedSeriesRef(range: PickedRange, sheetName: string): string | null {
  if (range.rangeType !== undefined && range.rangeType !== 0) return null
  const from = `$${columnLabel(range.startColumn)}$${range.startRow + 1}`
  const to = `$${columnLabel(range.endColumn)}$${range.endRow + 1}`
  return `'${sheetName.replace(/'/g, "''")}'!${from}:${to}`
}

export type SeriesRefField = 'values' | 'categories'

/// A range field whose reference could not be read; the editor puts the
/// series' current reference back into that field.
export class SeriesRefError extends Error {
  constructor(
    message: string,
    readonly row: number,
    readonly field: SeriesRefField,
  ) {
    super(message)
  }
}

export async function readSeriesRef<T>(
  read: () => Promise<T>,
  row: number,
  field: SeriesRefField,
  fallbackMessage: string,
): Promise<T> {
  try {
    return await read()
  } catch (error: unknown) {
    throw new SeriesRefError(
      error instanceof Error && error.message ? error.message : fallbackMessage,
      row,
      field,
    )
  }
}
