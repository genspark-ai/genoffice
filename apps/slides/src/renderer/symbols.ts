import type { StringKey } from './i18n/locale'

const range = (from: number, to: number, skip: readonly number[] = []): string[] =>
  Array.from({ length: to - from + 1 }, (_, i) => from + i)
    .filter((code) => !skip.includes(code))
    .map((code) => String.fromCodePoint(code))

/** The Symbol dialog's subsets, in the order they are offered. */
export const SYMBOL_SUBSETS: ReadonlyArray<{ key: StringKey; chars: readonly string[] }> = [
  // the soft hyphen draws nothing
  { key: 'ribbonSymLatin', chars: range(0x00a1, 0x00ff, [0x00ad]) },
  // U+03A2 is unassigned
  { key: 'ribbonSymGreek', chars: [...range(0x0391, 0x03a9, [0x03a2]), ...range(0x03b1, 0x03c9)] },
  { key: 'ribbonSymPunctuation', chars: [...range(0x2010, 0x2027), ...range(0x2030, 0x203e)] },
  { key: 'ribbonSymCurrency', chars: range(0x20a0, 0x20bf) },
  { key: 'ribbonShapeGroupArrows', chars: range(0x2190, 0x21d4) },
  { key: 'ribbonSymMath', chars: [...range(0x2150, 0x215e), ...range(0x2200, 0x226f)] },
  {
    key: 'appMasterInsertShape',
    chars: [...range(0x25a0, 0x25cf), ...range(0x2600, 0x2606), ...range(0x2660, 0x266f)],
  },
]

const KEY = 'slides:recent-symbols'
const MAX = 16

export function getRecentSymbols(): string[] {
  try {
    const raw: unknown = JSON.parse(localStorage.getItem(KEY) ?? '[]')
    if (!Array.isArray(raw)) return []
    const symbols = raw.filter((s): s is string => typeof s === 'string' && s.length > 0)
    return [...new Set(symbols)].slice(0, MAX)
  } catch {
    return []
  }
}

export function pushRecentSymbol(symbol: string): string[] {
  const next = [symbol, ...getRecentSymbols().filter((s) => s !== symbol)].slice(0, MAX)
  try {
    localStorage.setItem(KEY, JSON.stringify(next))
  } catch {
    // recents are a convenience: a full or unavailable store is not an error
  }
  return next
}
