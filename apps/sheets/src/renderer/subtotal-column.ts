import type { PivotField } from './pivot-field-model'

/// "Add subtotal to" starts on the last numeric column, or on the last column when none is numeric.
/// The first column is the one the dialog groups by, so it is taken only when there is no other.
export function defaultSubtotalColumn(fields: readonly PivotField[]): number {
  const others = fields.slice(1)
  const field = others.filter((other) => other.numeric).at(-1) ?? others.at(-1) ?? fields[0]
  return field?.colIndex ?? 0
}
