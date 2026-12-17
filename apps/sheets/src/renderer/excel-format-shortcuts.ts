/// Excel's Ctrl+Shift+<symbol> number-format and border shortcuts, matched
/// by `event.code` because the shifted digit keys report symbols in `key`.
/// The Home tab's quick buttons share the Excel style codes below.

import { currencyToken, regionalCurrency } from './regional-format'

export const PERCENT_STYLE = '0%'
export const COMMA_STYLE = '_(* #,##0.00_);_(* \\(#,##0.00\\);_(* "-"??_);_(@_)'

const decimalDigits = (decimals: number): string => (decimals > 0 ? `.${'0'.repeat(decimals)}` : '')

export function accountingStyle(symbol: string, decimals = 2): string {
  const s = `"${symbol}"`
  const number = `#,##0${decimalDigits(decimals)}`
  return `_(${s}* ${number}_);_(${s}* \\(${number}\\);_(${s}* "-"${'?'.repeat(decimals)}_);_(@_)`
}

export function currencyStyle(symbol: string, decimals = 2): string {
  const s = currencyToken(symbol)
  const number = `#,##0${decimalDigits(decimals)}`
  return `${s}${number}_);(${s}${number})`
}

/// The Home tab's Accounting button: the region's currency, like Excel.
export function ribbonAccountingStyle(): string {
  const { symbol, decimals } = regionalCurrency()
  return accountingStyle(symbol, decimals)
}

const NUMBER_FORMAT_SHORTCUTS: Readonly<Record<string, () => string>> = {
  Backquote: () => 'General',
  Digit1: () => '#,##0.00',
  Digit2: () => 'h:mm AM/PM',
  Digit3: () => 'd-mmm-yy',
  Digit4: () => {
    const { symbol, decimals } = regionalCurrency()
    return currencyStyle(symbol, decimals)
  },
  Digit5: () => PERCENT_STYLE,
  Digit6: () => '0.00E+00',
}

const BORDER_SHORTCUTS: Readonly<Record<string, string>> = {
  Digit7: 'outer',
  Minus: 'none',
}

/// Excel for Mac additionally binds outline / no border to Cmd+Opt+0 / Cmd+Opt+-.
const MAC_BORDER_SHORTCUTS: Readonly<Record<string, string>> = {
  Digit0: 'outer',
  Minus: 'none',
}

export interface FormatShortcutKey {
  readonly code: string
  readonly metaKey: boolean
  readonly ctrlKey: boolean
  readonly altKey: boolean
  readonly shiftKey: boolean
}

/// Ribbon command for a keydown, or null when it is not a format shortcut.
/// The mac border chords need `isMac`: without the gate the Windows key
/// combined with Alt would trigger borders on Windows and Linux too.
export function formatShortcutCommand(event: FormatShortcutKey, isMac = false): string | null {
  if (isMac && event.metaKey && event.altKey && !event.ctrlKey && !event.shiftKey) {
    const preset = MAC_BORDER_SHORTCUTS[event.code]
    return preset ? `border:${preset}` : null
  }
  if (!(event.metaKey || event.ctrlKey) || !event.shiftKey || event.altKey) return null
  const pattern = NUMBER_FORMAT_SHORTCUTS[event.code]?.()
  if (pattern) return `format:${pattern}`
  const preset = BORDER_SHORTCUTS[event.code]
  return preset ? `border:${preset}` : null
}
