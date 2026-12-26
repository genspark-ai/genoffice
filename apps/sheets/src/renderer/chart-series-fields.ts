import { errorText } from './error-text'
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

/// Why a series' range fields could not be read. The typed text stays in the
/// field until it is changed, and nothing is applied before that.
export type SeriesRefErrors = Readonly<Partial<Record<SeriesRefField, string | undefined>>>

export const hasRefError = (errors: SeriesRefErrors): boolean =>
  errors.values !== undefined || errors.categories !== undefined

/// The errors of one row's fields, for those that still hold the text that was read.
export function refErrorsOf(
  failures: readonly SeriesRefError[],
  row: number,
  unchanged: (field: SeriesRefField) => boolean,
): SeriesRefErrors {
  return Object.fromEntries(
    failures
      .filter((failure) => failure.row === row && unchanged(failure.field))
      .map((failure) => [failure.field, failure.message]),
  )
}

/// A range field whose reference could not be read.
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
    // the address parser speaks English only
    const unparsed = error instanceof Error && /^Invalid (cell address|range):/.test(error.message)
    const message = unparsed ? fallbackMessage : errorText(error, fallbackMessage)
    throw new SeriesRefError(message, row, field)
  }
}
