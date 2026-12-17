/**
 * Typed dates in the UI language, the way Excel takes the user's own month,
 * weekday and AM/PM names: the names are swapped for the English ones before
 * Univer's English-only parser reads the text, and only when that turns text
 * that was not a date into one. Anything else is stored exactly as typed.
 */
import {
  CellValueType,
  getNumfmtParseValueFilter,
  type ICellData,
  type Nullable,
  numfmt,
} from '@univerjs/core'

import { getDateNames, getDateNamesLocale } from './number-separators'
import { regionalLongDatePattern, SYSTEM_LONG_DATE } from './regional-format'

type Cell = Nullable<ICellData>
type DateNames = NonNullable<ReturnType<typeof getDateNames>>

// short before long: where a language has one name for both, the short English one stands in
const FIELDS = ['mmm', 'mmmm', 'ddd', 'dddd', 'ampm'] as const
const WORD_CHAR = /[\p{L}\p{M}]/u
const DIGIT = /\d/
const TIME_AFTER_MARKER = /(^|[^\p{L}\d])(AM|PM)\s*(\d{1,2}(?::\d{2}){1,2})(?![\d:])/u

const escaped = (text: string): string => text.replace(/[.*+?^${}()|[\]\\/]/g, '\\$&')
const english = (): DateNames => numfmt.getLocale('en') as DateNames

type Fold = (text: string) => string

/// Case follows the UI language (tr dotted and dotless i); folding may change
/// a string's length, so folded text is only ever compared, never indexed.
function folder(tag: string): Fold {
  try {
    ''.toLocaleLowerCase(tag)
    return (text) => text.toLocaleLowerCase(tag)
  } catch {
    return (text) => text.toLowerCase()
  }
}

interface NameEntry {
  readonly local: string
  readonly english: string
  readonly marker: boolean
}

interface NameTable {
  readonly fold: Fold
  /** Folded local names, longest first. */
  readonly entries: readonly NameEntry[]
  /** Matches folded text. */
  readonly longDate: RegExp | null
  readonly longDateOrder: readonly ('y' | 'm' | 'M' | 'd')[]
  readonly months: readonly string[]
}

let tableFor: DateNames | null = null
let tablePattern = ''
let table: NameTable | null = null

const bare = (name: string): string => name.replace(/\.$/, '')

function nameEntries(names: DateNames, fold: Fold): NameEntry[] {
  const en = english()
  const seen = new Map<string, NameEntry>()
  for (const field of FIELDS)
    (names[field] ?? []).forEach((name, index) => {
      const target = en[field]?.[index]
      // one-character names (ko/ja short weekdays) are also ordinary suffixes
      if ([...bare(name)].length < 2 || !target) return
      // the dotted form swallows its dot (`Dez.` reads as `Dec`)
      for (const local of [fold(name), fold(bare(name))])
        if (!seen.has(local)) seen.set(local, { local, english: target, marker: field === 'ampm' })
    })
  return [...seen.values()].sort((a, b) => b.local.length - a.local.length)
}

function longDateMatcher(
  pattern: string,
  names: DateNames,
  fold: Fold,
): Pick<NameTable, 'longDate' | 'longDateOrder'> {
  const none = { longDate: null, longDateOrder: [] }
  const alternation = (list: string[] | undefined): string | null =>
    list?.length ? `(?:${list.map((name) => escaped(fold(bare(name)))).join('|')})\\.?` : null
  const order: ('y' | 'm' | 'M' | 'd')[] = []
  let source = ''
  for (const [token, quoted] of pattern.matchAll(/"([^"]*)"|dddd|mmmm|yyyy|dd|d|mm|m|[\s\S]/g)) {
    if (token === 'dddd') {
      const days = alternation(names.dddd)
      if (!days) return none
      source += days
    } else if (token === 'mmmm') {
      const months = alternation(names.mmmm)
      if (!months) return none
      source += `(${months})`
      order.push('M')
    } else if (token === 'yyyy' || /^[dm]+$/.test(token)) {
      source += token === 'yyyy' ? '(\\d{4})' : '(\\d{1,2})'
      order.push(token === 'yyyy' ? 'y' : (token[0] as 'm' | 'd'))
    } else {
      source += [...fold(quoted ?? token)]
        .map((ch) => (/\s/.test(ch) ? '\\s*' : escaped(ch)))
        .join('')
    }
  }
  if (!order.includes('y') || !order.includes('d') || !(order.includes('m') || order.includes('M')))
    return none
  try {
    return { longDate: new RegExp(`^\\s*${source}\\s*$`, 'u'), longDateOrder: order }
  } catch {
    return none
  }
}

function currentTable(): NameTable | null {
  const names = getDateNames()
  if (!names) return null
  const pattern = regionalLongDatePattern()
  if (names !== tableFor || pattern !== tablePattern || !table) {
    const fold = folder(getDateNamesLocale())
    tableFor = names
    tablePattern = pattern
    table = {
      fold,
      entries: nameEntries(names, fold),
      ...longDateMatcher(pattern, names, fold),
      months: (names.mmmm ?? []).map((name) => fold(bare(name))),
    }
  }
  return table
}

/** What Univer's edit parser makes of the text when it reads it as a date or time. */
function parsedDateOrTime(text: string): number | null {
  const parsed = getNumfmtParseValueFilter(text)
  return typeof parsed?.v === 'number' && !!parsed.z && /[ymdhs]/i.test(parsed.z) ? parsed.v : null
}

/** The text with the UI language's names in English, or null when it holds none. */
function withEnglishNames(text: string, { entries, fold }: NameTable): string | null {
  const chars = [...text]
  const piece = (from: number, to: number): string => chars.slice(from, to).join('')
  // a name's end in `chars`: the shortest piece from `from` that folds to it
  const endOf = (from: number, local: string): number | null => {
    for (let to = from + 1; to <= chars.length && to - from <= local.length + 2; to += 1)
      if (fold(piece(from, to)) === local) return to
    return null
  }
  let out = ''
  let named = false
  let marker = false
  for (let index = 0; index < chars.length;) {
    const before = chars[index - 1]
    let end: number | null = null
    const found = entries.find(({ local }) => {
      if (
        before !== undefined &&
        (WORD_CHAR.test(before) || (DIGIT.test(before) && DIGIT.test(local[0]!)))
      )
        return false
      end = endOf(index, local)
      if (end === null) return false
      const after = chars[end]
      return (
        after === undefined ||
        !(WORD_CHAR.test(after) || (DIGIT.test(after) && DIGIT.test(local.at(-1)!)))
      )
    })
    if (found && end !== null) {
      out += found.english
      index = end
      named = true
      marker ||= found.marker
    } else {
      out += chars[index]
      index += 1
    }
  }
  if (!named) return null
  // ko, ja and zh write the marker before the time
  return marker ? out.replace(TIME_AFTER_MARKER, '$1$3 $2') : out
}

/** Text written exactly as the region's long date displays, as English text for the edit parser. */
function regionalLongDateText(text: string, found: NameTable): string | null {
  const match = found.longDate?.exec(found.fold(text))
  if (!match) return null
  const part: Partial<Record<'y' | 'm' | 'M' | 'd', string | undefined>> = {}
  found.longDateOrder.forEach((key, index) => (part[key] = match[index + 1]))
  const monthIndex = part.M !== undefined ? found.months.indexOf(bare(part.M)) : Number(part.m) - 1
  const month = english().mmmm?.[monthIndex]
  return month ? `${month} ${Number(part.d)}, ${part.y}` : null
}

export interface LocalDateEntry {
  /** English text for Univer's parser. */
  readonly text?: string
  /** The edit parser's serial for the region's long date; the cell takes the system long date format. */
  readonly serial?: number
}

/** What typed text in the UI language's date notation stands for; null leaves it as typed. */
export function resolveLocalDateText(text: string): LocalDateEntry | null {
  const found = currentTable()
  if (!found || text.length > 64 || !/[^\d\s.,:/-]/.test(text)) return null
  if (getNumfmtParseValueFilter(text) != null) return null
  const longDate = regionalLongDateText(text, found)
  const serial = longDate === null ? null : parsedDateOrTime(longDate)
  if (serial !== null) return { serial }
  const mapped = withEnglishNames(text, found)
  return mapped !== null && parsedDateOrTime(mapped) !== null ? { text: mapped } : null
}

/**
 * The committed edit with a date typed in the UI language made readable for
 * Univer's parser. `currentPattern` is the cell's existing number format.
 */
export function cellWithLocalDateNames(cell: Cell, currentPattern: string | undefined): Cell {
  if (!cell || typeof cell.v !== 'string' || cell.f || cell.p != null) return cell
  if (cell.t === CellValueType.STRING || cell.t === CellValueType.FORCE_STRING) return cell
  if (currentPattern && numfmt.getFormatInfo(currentPattern).isText) return cell
  const entry = resolveLocalDateText(cell.v)
  if (!entry) return cell
  if (entry.text !== undefined) return { ...cell, v: entry.text }
  const next: ICellData = { ...cell, v: entry.serial, t: CellValueType.NUMBER }
  if (!currentPattern || numfmt.getFormatInfo(currentPattern).type !== 'date')
    next.s = {
      ...(typeof cell.s === 'object' && cell.s !== null ? cell.s : null),
      n: { pattern: SYSTEM_LONG_DATE },
    }
  return next
}
