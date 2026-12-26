/** Why a dialog does not take what is typed into a field: one short sentence, with the range it takes. */
import type { TFunc } from './i18n/locale'

export interface FieldRange {
  min: number
  /** absent: any number from `min` on */
  max?: number
  whole?: boolean
}

/** The number typed, with a decimal point or comma; null when it is none */
export function typedNumber(text: string): number | null {
  const n = Number(text.trim().replace(',', '.'))
  return text.trim() && Number.isFinite(n) ? n : null
}

const inRange = (n: number, { min, max = Infinity, whole }: FieldRange): boolean =>
  n >= min && n <= max && (!whole || Number.isInteger(n))

/** What is typed is not taken; a field left as it opened always is, also blank for "they differ" */
export function wrongNumber(text: string, opened: string, range: FieldRange): boolean {
  if (text.trim() === opened.trim()) return false
  const n = typedNumber(text)
  return n === null || !inRange(n, range)
}

/** The sentence for a value that is not taken; `n` is null for a blank field or text that is no number */
export function fieldReason(
  t: TFunc,
  n: number | null,
  range: FieldRange,
  show: (n: number) => string = String,
): string {
  const { min, max, whole } = range
  if (max === undefined) return t('ribbonFieldMin', { min: show(min) })
  const limits = { min: show(min), max: show(max) }
  if (n !== null && (n < min || n > max)) return t('ribbonFieldBetween', limits)
  return t(n !== null && whole ? 'ribbonFieldWhole' : 'ribbonFieldRange', limits)
}

/** Every sentence fieldReason can give for the range: a dialog is as wide as the longest */
export const fieldReasons = (
  t: TFunc,
  range: FieldRange,
  show: (n: number) => string = String,
): string[] => {
  const values = [null, range.min - 1, ...(range.whole ? [range.min + 0.5] : [])]
  return [...new Set(values.map((n) => fieldReason(t, n, range, show)))]
}
