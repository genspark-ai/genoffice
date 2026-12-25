/** system: what Windows says, null when none of its languages writes the word; others: a downloaded dictionary has a say too */
export interface SystemVerdict {
  system: boolean | null
  others: boolean
}

/** what the page's lookup returns once Windows and the downloaded dictionaries have both answered */
export function mergedVerdict(
  verdict: SystemVerdict | null,
  downloadedSaysWrong: () => boolean,
): boolean {
  if (!verdict) return downloadedSaysWrong()
  if (verdict.system === false) return false
  if (verdict.others) return downloadedSaysWrong()
  return verdict.system === true
}

/**
 * The dictionaries to turn on for languages newly added in Windows' settings:
 * a language is offered once, so one the user switched off stays off.
 */
export function languagesToAdd(
  preferred: string[],
  available: string[],
  active: string[],
  offered: string[],
): { add: string[]; offered: string[] } {
  const add: string[] = []
  const seen = new Set(offered)
  for (const tag of preferred) {
    if (seen.has(tag)) continue
    seen.add(tag)
    const match = available.includes(tag) ? tag : available.find((a) => a === tag.split('-')[0])
    if (match && !active.includes(match) && !add.includes(match)) add.push(match)
  }
  return { add, offered: [...seen] }
}

/** Windows' suggestions first, then the downloaded dictionaries', each once */
export function mergedSuggestions(system: string[] | null, downloaded: string[]): string[] {
  return [...new Set([...(system ?? []), ...downloaded])]
}

const scriptTests = new Map<string, RegExp | null>()

/** whether a language is written in the script of any letter of the word: English has no say on a Cyrillic word */
export function languageWrites(tag: string, word: string): boolean {
  let test = scriptTests.get(tag)
  if (test === undefined) {
    try {
      test = new RegExp(`\\p{Script=${new Intl.Locale(tag).maximize().script}}`, 'u')
    } catch {
      test = null
    }
    scriptTests.set(tag, test)
  }
  return !test || test.test(word)
}

/** a word the user added or set aside is right whatever Windows' own word list holds */
export function withLearnedWords(
  verdicts: (SystemVerdict | null)[] | null,
  words: string[],
  learned: string[],
): (SystemVerdict | null)[] | null {
  if (!verdicts || !learned.length) return verdicts
  const known = new Set(learned)
  return verdicts.map((verdict, i) =>
    known.has(words[i]) ? { system: false, others: false } : verdict,
  )
}
