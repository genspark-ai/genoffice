import { getSystemShortDate } from '@genoffice/xlsx-gateway/shared/short-date'
import { defaultNumfmtOptions, numfmtPattern, type NumfmtOptions } from './numfmt-dialog'
import { regionalCurrency, SYSTEM_LONG_DATE } from './regional-format'
import { numberFormatLabel } from './selection-format'
import type { StringKey } from './i18n/locale'

// display only — option values keep the English label as the command identity
export const NUMBER_FORMAT_LABEL: Record<string, StringKey> = {
  General: 'dlgFcNumGeneral',
  Number: 'dlgFcNumNumber',
  Currency: 'dlgFcNumCurrency',
  Accounting: 'appNumFmtAccounting',
  'Short Date': 'appNumFmtShortDate',
  'Long Date': 'appNumFmtLongDate',
  Time: 'dlgFcNumTime',
  Percentage: 'dlgFcNumPercent',
  Fraction: 'appNumFmtFraction',
  Scientific: 'dlgFcNumScientific',
  Text: 'dlgFcNumText',
}

const pattern = (overrides: Partial<NumfmtOptions>): string =>
  numfmtPattern({ ...defaultNumfmtOptions(), ...overrides })

/// Excel's Number-group category dropdown: label → representative pattern,
/// built by the same builders as the Format Cells dialog (numfmt-dialog.ts).
/// A function because Short Date follows the workbook's system pattern and
/// the currency follows the region.
export function numberFormatCategories(): ReadonlyArray<{
  readonly label: string
  readonly pattern: string
}> {
  const { decimals } = regionalCurrency()
  return [
    { label: 'General', pattern: pattern({ category: 'general' }) },
    { label: 'Number', pattern: pattern({ category: 'number' }) },
    { label: 'Currency', pattern: pattern({ category: 'currency', decimals }) },
    { label: 'Accounting', pattern: pattern({ category: 'accounting', decimals }) },
    {
      label: 'Short Date',
      pattern: pattern({ category: 'date', datePattern: getSystemShortDate() }),
    },
    { label: 'Long Date', pattern: pattern({ category: 'date', datePattern: SYSTEM_LONG_DATE }) },
    { label: 'Time', pattern: pattern({ category: 'time', timePattern: 'h:mm:ss AM/PM' }) },
    { label: 'Percentage', pattern: pattern({ category: 'percentage' }) },
    { label: 'Fraction', pattern: pattern({ category: 'fraction' }) },
    { label: 'Scientific', pattern: pattern({ category: 'scientific' }) },
    { label: 'Text', pattern: pattern({ category: 'text' }) },
  ]
}

/// The dropdown echo for the current selection. The generic 'Date' category
/// splits into Short/Long by whether the pattern spells out day or month names.
export function categoryOptionForPattern(pattern: string): string {
  const label = numberFormatLabel(pattern)
  if (label !== 'Date') return label
  return /dddd|mmmm/i.test(pattern) ? 'Long Date' : 'Short Date'
}
