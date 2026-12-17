/**
 * Regional defaults the way Excel takes them from the user's region: the
 * system long date and the currency of the Currency and Accounting formats.
 * The region is the UI language's, refined by the OS region when the OS speaks
 * the same language (an English UI on a British machine gets pounds).
 */
import { numfmt } from '@univerjs/core'

import { isCanonicalDisplay, setDateNamesLocale } from './number-separators'

export interface RegionalCurrency {
  readonly symbol: string
  readonly decimals: number
}

/// What Excel for Mac stores for Home > Number > Long Date; Windows writes the
/// `[$-F800]` twin. Either way the cell shows the reader's own long date.
export const SYSTEM_LONG_DATE = '[$-x-sysdate]dddd, mmmm dd, yyyy'
const SYSTEM_LONG_DATE_TAG = /^\[\$-(?:x-sysdate|F800)\]/i

const DEFAULT_TAG = 'en-US'
const DEFAULT_LONG_DATE = 'dddd, mmmm d, yyyy'
const DEFAULT_CURRENCY: RegionalCurrency = { symbol: '$', decimals: 2 }

const EURO_REGIONS =
  'AT BE CY DE EE ES FI FR GR HR IE IT LT LU LV MT NL PT SI SK AD MC SM VA ME XK'.split(' ')

const REGION_CURRENCIES: Readonly<Record<string, RegionalCurrency>> = {
  ...Object.fromEntries(EURO_REGIONS.map((region) => [region, { symbol: '€', decimals: 2 }])),
  US: DEFAULT_CURRENCY,
  CA: DEFAULT_CURRENCY,
  AU: DEFAULT_CURRENCY,
  NZ: DEFAULT_CURRENCY,
  SG: DEFAULT_CURRENCY,
  MX: DEFAULT_CURRENCY,
  AR: DEFAULT_CURRENCY,
  CO: DEFAULT_CURRENCY,
  CL: { symbol: '$', decimals: 0 },
  GB: { symbol: '£', decimals: 2 },
  KR: { symbol: '₩', decimals: 0 },
  JP: { symbol: '¥', decimals: 0 },
  CN: { symbol: '¥', decimals: 2 },
  TW: { symbol: 'NT$', decimals: 2 },
  HK: { symbol: 'HK$', decimals: 2 },
  IN: { symbol: '₹', decimals: 2 },
  ID: { symbol: 'Rp', decimals: 2 },
  MY: { symbol: 'RM', decimals: 2 },
  TH: { symbol: '฿', decimals: 2 },
  VN: { symbol: '₫', decimals: 0 },
  PH: { symbol: '₱', decimals: 2 },
  TR: { symbol: '₺', decimals: 2 },
  PL: { symbol: 'zł', decimals: 2 },
  CZ: { symbol: 'Kč', decimals: 2 },
  HU: { symbol: 'Ft', decimals: 2 },
  RU: { symbol: '₽', decimals: 2 },
  UA: { symbol: '₴', decimals: 2 },
  IL: { symbol: '₪', decimals: 2 },
  SA: { symbol: 'ر.س', decimals: 2 },
  AE: { symbol: 'د.إ', decimals: 2 },
  EG: { symbol: 'ج.م', decimals: 2 },
  BR: { symbol: 'R$', decimals: 2 },
  CH: { symbol: 'CHF', decimals: 2 },
  SE: { symbol: 'kr', decimals: 2 },
  NO: { symbol: 'kr', decimals: 2 },
  DK: { symbol: 'kr', decimals: 2 },
}

const CURRENCY_WORDS = new Set(
  Object.values(REGION_CURRENCIES)
    .map((currency) => currency.symbol)
    .concat('US$'),
)

/// A quoted literal of a format code that is a currency sign or abbreviation.
export const isCurrencyLiteral = (text: string): boolean =>
  /\p{Sc}/u.test(text) || CURRENCY_WORDS.has(text.trim())

function regionOf(tag: string): string | undefined {
  try {
    return new Intl.Locale(tag).maximize().region
  } catch {
    return undefined
  }
}

/// The UI language's tag, or the OS one when it is the same language and script.
export function regionalTag(uiTag: string, osTag: string | null | undefined): string {
  if (!osTag) return uiTag
  try {
    const ui = new Intl.Locale(uiTag).maximize()
    const os = new Intl.Locale(osTag).maximize()
    return ui.language === os.language && ui.script === os.script
      ? new Intl.Locale(osTag).baseName
      : uiTag
  } catch {
    return uiTag
  }
}

export function currencyForLocale(tag: string): RegionalCurrency {
  return REGION_CURRENCIES[regionOf(tag) ?? ''] ?? DEFAULT_CURRENCY
}

/// The locale's full date as a format code: `yyyy"년 "mmmm d"일 "dddd` for ko-KR.
export function longDatePatternForLocale(tag: string): string {
  try {
    const parts = new Intl.DateTimeFormat(tag, {
      dateStyle: 'full',
      calendar: 'gregory',
      numberingSystem: 'latn',
    }).formatToParts(new Date(2016, 2, 9))
    let pattern = ''
    let afterEra = false
    for (const part of parts) {
      const skipped = afterEra && part.type === 'literal' && part.value.trim() === ''
      afterEra = part.type === 'era'
      if (skipped) continue
      if (part.type === 'weekday') pattern += 'dddd'
      else if (part.type === 'year') pattern += 'yyyy'
      else if (part.type === 'day') pattern += part.value.length > 1 ? 'dd' : 'd'
      else if (part.type === 'month')
        pattern += /^\d+$/.test(part.value) ? (part.value.length > 1 ? 'mm' : 'm') : 'mmmm'
      else if (part.type === 'literal')
        pattern += /^ *$/.test(part.value) ? part.value : `"${part.value.replace(/"/g, '')}"`
    }
    return numfmt.getFormatInfo(pattern).type === 'date' ? pattern : DEFAULT_LONG_DATE
  } catch {
    return DEFAULT_LONG_DATE
  }
}

let longDate = DEFAULT_LONG_DATE
let currency = DEFAULT_CURRENCY

/// `uiTag` is the UI language's BCP 47 tag; null keeps the canonical en-US
/// defaults (a headless export is read by scripts).
export function setRegionalFormat(uiTag: string | null, osTag?: string | null): void {
  const tag = uiTag ? regionalTag(uiTag, osTag) : DEFAULT_TAG
  longDate = longDatePatternForLocale(tag)
  currency = currencyForLocale(tag)
  setDateNamesLocale(uiTag ? tag : null)
}

export const regionalLongDatePattern = (): string => longDate

export const regionalCurrency = (): RegionalCurrency => currency

/// The symbol as a format-code token: only a currency sign may stand bare.
export function currencyToken(symbol: string): string {
  if (!symbol) return ''
  return /^\p{Sc}$/u.test(symbol) ? symbol : `"${symbol}"`
}

/// The code a cell is displayed with: the system long date becomes the
/// region's own. Display only, the cell and the file keep `pattern`.
export function regionalDisplayPattern(pattern: string): string {
  return !isCanonicalDisplay() && SYSTEM_LONG_DATE_TAG.test(pattern) ? longDate : pattern
}
