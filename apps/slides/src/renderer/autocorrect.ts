/**
 * Tools > AutoCorrect Options…: the switches, the replace-as-you-type list and
 * the edit a typed character calls for. The list is the one the Docs app's
 * dialog edits (same storage key), so an entry added in either app works in both.
 */
const PREF_KEY = 'slides.autocorrect'
const LISTS_KEY = 'aidocs.autocorrect.lists'

export const AUTOCORRECT_RULES = [
  'replaceText',
  'twoInitialCaps',
  'capitalize',
  'capitalizeDays',
  'hyperlinks',
  'smartQuotes',
] as const
export type AutocorrectRule = (typeof AUTOCORRECT_RULES)[number]
export type AutocorrectPrefs = Record<AutocorrectRule, boolean>

// as the Docs app: capitalizing sentences misfires on CJK-mixed and technical text, so it is opt-in
export const AUTOCORRECT_DEFAULTS: AutocorrectPrefs = {
  replaceText: true,
  twoInitialCaps: true,
  capitalize: false,
  capitalizeDays: true,
  hyperlinks: true,
  smartQuotes: true,
}

/** the switches of the AutoFormat As You Type tab; the rest are on the AutoCorrect tab */
export const AUTOFORMAT_RULES: readonly AutocorrectRule[] = ['hyperlinks', 'smartQuotes']

export type ReplaceEntry = [from: string, to: string]

export const DEFAULT_REPLACE_ENTRIES: ReplaceEntry[] = [
  ['(c)', '\u00a9'],
  ['(r)', '\u00ae'],
  ['(tm)', '\u2122'],
  ['...', '\u2026'],
  ['-->', '\u2192'],
  ['<--', '\u2190'],
  ['==>', '\u21d2'],
  ['<==', '\u21d0'],
  ['<=>', '\u21d4'],
]

export interface AutocorrectExceptions {
  /** abbreviations, their period included: the word after one is not capitalized */
  firstLetter: string[]
  /** words that really start with two capitals */
  initialCaps: string[]
}

// the Docs app's built-in lists, which its Exceptions dialog edits under the same key
export const DEFAULT_EXCEPTIONS: AutocorrectExceptions = {
  firstLetter: (
    'a.m. approx. apr. aug. cf. co. dec. dr. e.g. etc. feb. fig. i.e. inc. jan. jr. jul. jun. ' +
    'ltd. mar. mr. mrs. ms. no. nov. oct. p.m. prof. sep. sept. sr. st. u.k. u.s. vs.'
  ).split(' '),
  initialCaps: ['GHz', 'IDs', 'JQuery', 'MHz', 'OAuth', 'VMware'],
}
const DAYS = new Set(['monday', 'tuesday', 'wednesday', 'thursday', 'friday', 'saturday', 'sunday'])

function readJson(key: string): Record<string, unknown> {
  try {
    const parsed: unknown = JSON.parse(globalThis.localStorage?.getItem(key) ?? 'null')
    return parsed && typeof parsed === 'object' ? (parsed as Record<string, unknown>) : {}
  } catch {
    return {}
  }
}

function writeJson(key: string, value: unknown): void {
  try {
    globalThis.localStorage?.setItem(key, JSON.stringify(value))
  } catch {
    /* storage unavailable: the setting does not persist */
  }
}

export function autocorrectPrefs(): AutocorrectPrefs {
  const stored = readJson(PREF_KEY)
  const out = { ...AUTOCORRECT_DEFAULTS }
  for (const rule of AUTOCORRECT_RULES) {
    if (typeof stored[rule] === 'boolean') out[rule] = stored[rule]
  }
  return out
}

export function setAutocorrectPrefs(prefs: AutocorrectPrefs): void {
  writeJson(PREF_KEY, prefs)
}

const isEntry = (v: unknown): v is string[] =>
  Array.isArray(v) && v.length >= 2 && typeof v[0] === 'string' && typeof v[1] === 'string'

/** the list as edited in either app's dialog; one never edited is the built-in one */
export function replaceEntries(): ReplaceEntry[] {
  const stored = readJson(LISTS_KEY).replace
  return Array.isArray(stored)
    ? stored.filter(isEntry).map((e): ReplaceEntry => [e[0]!, e[1]!])
    : DEFAULT_REPLACE_ENTRIES
}

const words = (v: unknown, fallback: string[]): string[] =>
  Array.isArray(v) ? v.filter((w): w is string => typeof w === 'string') : fallback

export function autocorrectExceptions(): AutocorrectExceptions {
  const stored = readJson(LISTS_KEY)
  return {
    firstLetter: words(stored.firstLetter, DEFAULT_EXCEPTIONS.firstLetter),
    initialCaps: words(stored.initialCaps, DEFAULT_EXCEPTIONS.initialCaps),
  }
}

export function setAutocorrectExceptions(lists: AutocorrectExceptions): void {
  writeJson(LISTS_KEY, { ...readJson(LISTS_KEY), ...lists })
}

/** entries of the stored list this dialog does not show (formatted replacements) keep their extra part */
export function setReplaceEntries(entries: ReplaceEntry[]): void {
  const lists = readJson(LISTS_KEY)
  const before = Array.isArray(lists.replace) ? lists.replace.filter(isEntry) : []
  const kept = (entry: ReplaceEntry) =>
    before.find((b) => b[0] === entry[0] && b[1] === entry[1]) ?? entry
  writeJson(LISTS_KEY, { ...lists, replace: entries.map(kept) })
}

/** add `from`, or change what it is replaced with; sorted as the dialog lists them */
export function upsertEntry(list: ReplaceEntry[], from: string, to: string): ReplaceEntry[] {
  return [...list.filter(([f]) => f !== from), [from, to] as ReplaceEntry].sort((a, b) =>
    a[0].localeCompare(b[0]),
  )
}

export interface AutocorrectEdit {
  /** characters before the caret that go */
  remove: number
  /** what is typed in their place, the typed character included */
  insert: string
  /** the address before the caret that becomes a link to `url`; nothing is removed */
  link?: { length: number; url: string }
}

const QUOTE_OPENS_AFTER = /[\s([{<\u2018\u201c\u00ab\u2013\u2014\u3000]/
const ADDRESS = /(?:^|\s)((?:https?:\/\/|www\.)[^\s<>"]*[^\s<>".,;:!?)\]}'])$/i

/** Replace As You Type of the AutoFormat As You Type tab, as the Docs app does both */
function autoformatEdit(
  before: string,
  typed: string,
  prefs: AutocorrectPrefs,
): AutocorrectEdit | null {
  if (prefs.smartQuotes && (typed === '"' || typed === "'")) {
    const prev = before.slice(-1)
    const opening = prev === '' || QUOTE_OPENS_AFTER.test(prev)
    if (typed === '"') return { remove: 0, insert: opening ? '\u201c' : '\u201d' }
    return { remove: 0, insert: opening ? '\u2018' : '\u2019' }
  }
  if (typed !== ' ') return null
  if (prefs.hyperlinks) {
    const address = ADDRESS.exec(before)?.[1]
    if (address) {
      const url = /^www\./i.test(address) ? `http://${address}` : address
      return { remove: 0, insert: typed, link: { length: address.length, url } }
    }
  }
  return null
}

const WORD_CHAR = /[\p{L}\p{N}]/u
const lastWord = (text: string): string => /[\p{L}\p{N}']+$/u.exec(text)?.[0] ?? ''

/**
 * The correction typing `typed` after `before` (the paragraph up to the caret)
 * calls for, or null. An entry that ends in a letter or digit waits for the
 * character that ends the word; one that ends in a symbol fires as it is completed.
 */
export function autocorrectEdit(
  before: string,
  typed: string,
  prefs: AutocorrectPrefs,
  entries: readonly ReplaceEntry[],
  exceptions: AutocorrectExceptions = DEFAULT_EXCEPTIONS,
): AutocorrectEdit | null {
  if (typed.length !== 1) return null
  const endsWord = !WORD_CHAR.test(typed) && typed !== "'"
  if (prefs.replaceText) {
    const done = before + typed
    for (const [from, to] of entries) {
      if (!from || WORD_CHAR.test(from[from.length - 1]!)) continue
      if (done.endsWith(from)) return { remove: from.length - 1, insert: to }
    }
    if (endsWord) {
      for (const [from, to] of entries) {
        if (!from || !WORD_CHAR.test(from[from.length - 1]!) || !before.endsWith(from)) continue
        const lead = before[before.length - from.length - 1]
        if (lead === undefined || !WORD_CHAR.test(lead) || !WORD_CHAR.test(from[0]!))
          return { remove: from.length, insert: to + typed }
      }
    }
  }
  const word = endsWord ? lastWord(before) : ''
  if (word && prefs.twoInitialCaps && /^\p{Lu}{2}\p{Ll}+$/u.test(word)) {
    if (!exceptions.initialCaps.includes(word))
      return { remove: word.length, insert: word[0]! + word.slice(1).toLowerCase() + typed }
  }
  if (word && prefs.capitalizeDays && DAYS.has(word)) {
    return { remove: word.length, insert: word[0]!.toUpperCase() + word.slice(1) + typed }
  }
  if (prefs.capitalize && /^\p{Ll}$/u.test(typed) && typed.toUpperCase() !== typed) {
    const opens = before.trim() === '' || /[.!?]["')\]]?\s+$/.test(before)
    const token = /(?:^|\s)["'([]*(\S+\.)\s+$/.exec(before)?.[1]?.toLowerCase()
    const abbreviation =
      !!token && exceptions.firstLetter.some((entry) => entry.toLowerCase() === token)
    if (opens && !abbreviation) return { remove: 0, insert: typed.toUpperCase() }
  }
  return autoformatEdit(before, typed, prefs)
}
