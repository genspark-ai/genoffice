/**
 * What an automatic date field (<a:fld type="datetime1"…"datetime13">) shows:
 * the moment it is looked at, in the field's format. The text stored in the
 * file is only the value PowerPoint last cached.
 */
const MONTHS = [
  'January',
  'February',
  'March',
  'April',
  'May',
  'June',
  'July',
  'August',
  'September',
  'October',
  'November',
  'December',
]
const DAYS = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday']

const two = (n: number): string => String(n).padStart(2, '0')

/** PowerPoint's thirteen formats as it lists them for English (United States) */
const ENGLISH: Array<(d: Date) => string> = [
  (d) => `${d.getMonth() + 1}/${d.getDate()}/${d.getFullYear()}`,
  (d) => `${DAYS[d.getDay()]}, ${MONTHS[d.getMonth()]} ${d.getDate()}, ${d.getFullYear()}`,
  (d) => `${d.getDate()} ${MONTHS[d.getMonth()]} ${d.getFullYear()}`,
  (d) => `${MONTHS[d.getMonth()]} ${d.getDate()}, ${d.getFullYear()}`,
  (d) => `${d.getDate()}-${MONTHS[d.getMonth()]!.slice(0, 3)}-${two(d.getFullYear() % 100)}`,
  (d) => `${MONTHS[d.getMonth()]} ${two(d.getFullYear() % 100)}`,
  (d) => `${MONTHS[d.getMonth()]!.slice(0, 3)}-${two(d.getFullYear() % 100)}`,
  (d) => `${ENGLISH[0]!(d)} ${ENGLISH[11]!(d)}`,
  (d) => `${ENGLISH[0]!(d)} ${ENGLISH[12]!(d)}`,
  (d) => `${d.getHours()}:${two(d.getMinutes())}`,
  (d) => `${d.getHours()}:${two(d.getMinutes())}:${two(d.getSeconds())}`,
  (d) => `${d.getHours() % 12 || 12}:${two(d.getMinutes())} ${d.getHours() < 12 ? 'AM' : 'PM'}`,
  (d) =>
    `${d.getHours() % 12 || 12}:${two(d.getMinutes())}:${two(d.getSeconds())} ${
      d.getHours() < 12 ? 'AM' : 'PM'
    }`,
]

const DATE = { year: 'numeric', month: 'numeric', day: 'numeric' } as const
const HM = { hour: 'numeric', minute: '2-digit' } as const
const HMS = { ...HM, second: '2-digit' } as const

/** The same thirteen for any other language, in that language's own conventions */
const LOCALIZED: Intl.DateTimeFormatOptions[] = [
  DATE,
  { dateStyle: 'full' },
  { dateStyle: 'long' },
  { dateStyle: 'long' },
  { dateStyle: 'medium' },
  { year: '2-digit', month: 'long' },
  { year: '2-digit', month: 'short' },
  { ...DATE, ...HM },
  { ...DATE, ...HMS },
  { ...HM, hourCycle: 'h23' },
  { ...HMS, hourCycle: 'h23' },
  { ...HM, hourCycle: 'h12' },
  { ...HMS, hourCycle: 'h12' },
]

/** 0-based format number of a date field type; datetimeFigureOut is the short date. */
function formatIndex(type: string): number | null {
  if (type === 'datetime' || type === 'datetimeFigureOut') return 0
  const n = /^datetime(\d{1,2})$/.exec(type)
  const index = n ? Number(n[1]) - 1 : -1
  return index >= 0 && index < ENGLISH.length ? index : null
}

export function isDateField(type: string | undefined): boolean {
  return !!type && formatIndex(type) !== null
}

/** `lang` is the run's language tag; absent or US English gives PowerPoint's English formats. */
export function formatDateField(type: string, now: Date, lang?: string): string | null {
  const index = formatIndex(type)
  if (index === null) return null
  if (!lang || /^en(-US)?$/i.test(lang)) return ENGLISH[index]!(now)
  try {
    return new Intl.DateTimeFormat(lang, LOCALIZED[index]).format(now)
  } catch {
    return ENGLISH[index]!(now)
  }
}
