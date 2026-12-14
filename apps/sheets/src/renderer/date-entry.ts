/**
 * Region day-first date entry, the way Excel follows the OS region: in a
 * dd/mm/yyyy region (Brazil, most of Europe and Latin America) typed dates
 * read day-first — 10/12/2026 is 10 December — and the cell gets the
 * region-ordered date format. Univer's own edit parser is month-first only,
 * so a higher-priority AFTER_CELL_EDIT interceptor resolves date text first
 * (date-entry-runtime.ts); the model keeps plain Excel serials either way.
 */
import { CellValueType, type ICellData, type Nullable, numfmt } from '@univerjs/core'

import { getSystemShortDate } from '@genoffice/xlsx-gateway/shared/short-date'

/** The OS region writes the day before the month (its short date starts d/). */
export const isDayFirstRegion = (): boolean => getSystemShortDate().startsWith('d')

/// numfmt's unnamed default locale is hardwired month-first; this registered
/// twin of `en` only flips the date-parse order (names and separators stay
/// English — the committed text is already canonical at this point).
const DAY_FIRST_NUMFMT_LOCALE = 'zd-ZD'
let localeRegistered = false

function dayFirstLocale(): string {
  if (!localeRegistered) {
    numfmt.addLocale({ ...numfmt.getLocale('en'), preferMDY: false }, DAY_FIRST_NUMFMT_LOCALE)
    localeRegistered = true
  }
  return DAY_FIRST_NUMFMT_LOCALE
}

export interface DayFirstDate {
  /** Excel 1900-system serial. */
  readonly v: number
  /** The pattern the typed text reads back with, day before month. */
  readonly z: string
}

/// day/month with no year: numfmt only applies the locale's date order to
/// forms with a year, so this one is parsed swapped and the pattern mirrored.
const NO_YEAR_DATE_RE = /^(\d{1,2})([./-])(\d{1,2})$/

/// 'm d' is the space-separated accident Univer's own parser rejects
/// ("1 23" is not a date); its day-first twin gets the same treatment.
const SPACED_DAY_MONTH_RE = /^[dm]+ [dm]+$/

/**
 * A typed date in the region's day-first reading, when that reading differs
 * from the builtin month-first one; null lets Univer's own parser decide.
 */
export function parseDayFirstDate(text: string): DayFirstDate | null {
  if (text.length > 64) return null
  const noYear = NO_YEAR_DATE_RE.exec(text.trim())
  if (noYear) {
    const [, day = '', sep = '', month = ''] = noYear
    const swapped = numfmt.parseDate(`${month}${sep}${day}`)
    if (!swapped || typeof swapped.v !== 'number' || !swapped.z) return null
    if (SPACED_DAY_MONTH_RE.test(swapped.z)) return null
    const [monthToken, dayToken] = swapped.z.split(sep)
    if (!monthToken || !dayToken) return null
    return { v: swapped.v, z: `${dayToken}${sep}${monthToken}` }
  }
  const dayFirst = numfmt.parseDate(text, { locale: dayFirstLocale() })
  if (!dayFirst || typeof dayFirst.v !== 'number' || !dayFirst.z) return null
  if (SPACED_DAY_MONTH_RE.test(dayFirst.z)) return null
  // order-insensitive text (2026-12-10, "Dec 10 2026") stays Univer's call
  const monthFirst = numfmt.parseDate(text)
  if (monthFirst && monthFirst.v === dayFirst.v && monthFirst.z === dayFirst.z) return null
  return { v: dayFirst.v, z: dayFirst.z }
}

type Cell = Nullable<ICellData>

const patternType = (pattern: string): string => numfmt.getFormatInfo(pattern).type || 'unknown'

/**
 * The committed edit with its date text resolved day-first: the serial value,
 * plus the region-ordered pattern unless the cell already displays this kind
 * of value (then its own format stays, like Univer's month-first path).
 * `currentPattern` is the cell's existing number format, if any.
 */
export function cellWithDayFirstDate(cell: Cell, currentPattern: string | undefined): Cell {
  if (!isDayFirstRegion() || !cell || typeof cell.v !== 'string') return cell
  if (cell.f || cell.p != null) return cell
  if (cell.t === CellValueType.STRING || cell.t === CellValueType.FORCE_STRING) return cell
  if (currentPattern && numfmt.getFormatInfo(currentPattern).isText) return cell
  const parsed = parseDayFirstDate(cell.v)
  if (!parsed) return cell
  const next: ICellData = { ...cell, v: parsed.v, t: CellValueType.NUMBER }
  const keepPattern = currentPattern && patternType(currentPattern) === patternType(parsed.z)
  if (!keepPattern)
    next.s = {
      ...(typeof cell.s === 'object' && cell.s !== null ? cell.s : null),
      n: { pattern: parsed.z },
    }
  return next
}
