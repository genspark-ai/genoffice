/**
 * Tools > Thesaurus…: synonyms from a word list on this machine (English;
 * WordNet's synonym sets, see LICENSE-WORDNET.txt). Nothing is sent anywhere.
 */
export type PartOfSpeech = 'n' | 'v' | 'a' | 'r'

export interface ThesaurusSense {
  pos: PartOfSpeech
  /** the other words of the set, the looked-up one left out */
  words: string[]
}

export interface Thesaurus {
  sets: Array<{ pos: PartOfSpeech; words: string[] }>
  byWord: Map<string, number[]>
}

/** one set per line: the part of speech, a space, the words separated by commas; `#` lines are notes */
export function parseThesaurus(text: string): Thesaurus {
  const sets: Thesaurus['sets'] = []
  const byWord = new Map<string, number[]>()
  for (const line of text.split('\n')) {
    if (!line || line.startsWith('#')) continue
    const pos = line[0] as PartOfSpeech
    const words = line.slice(2).split(',')
    const at = sets.push({ pos, words }) - 1
    for (const word of words) {
      const list = byWord.get(word)
      if (list) list.push(at)
      else byWord.set(word, [at])
    }
  }
  return { sets, byWord }
}

/** the word as typed, then the base forms English endings usually stand for */
export function baseForms(word: string): string[] {
  const w = word.trim().toLowerCase().replace(/’/g, "'")
  const forms = [w]
  const add = (form: string) => {
    if (form.length > 1 && !forms.includes(form)) forms.push(form)
  }
  if (w.endsWith('ies')) add(w.slice(0, -3) + 'y')
  if (w.endsWith('es')) add(w.slice(0, -2))
  if (w.endsWith('s')) add(w.slice(0, -1))
  for (const ending of ['ed', 'ing', 'er', 'est']) {
    if (!w.endsWith(ending)) continue
    const stem = w.slice(0, -ending.length)
    add(stem)
    add(stem + 'e')
    if (stem.length > 2 && stem[stem.length - 1] === stem[stem.length - 2]) add(stem.slice(0, -1))
    if (stem.endsWith('i')) add(stem.slice(0, -1) + 'y')
  }
  if (w.endsWith('ly')) add(w.slice(0, -2))
  return forms
}

const POS_ORDER: PartOfSpeech[] = ['n', 'v', 'a', 'r']

export function lookupIn(thesaurus: Thesaurus, word: string): ThesaurusSense[] {
  for (const form of baseForms(word)) {
    const ids = thesaurus.byWord.get(form)
    if (!ids) continue
    return ids
      .map((id) => thesaurus.sets[id]!)
      .map((set) => ({ pos: set.pos, words: set.words.filter((w) => w !== form) }))
      .filter((sense) => sense.words.length > 0)
      .sort((a, b) => POS_ORDER.indexOf(a.pos) - POS_ORDER.indexOf(b.pos))
  }
  return []
}

let loaded: Promise<Thesaurus> | null = null

export function lookupSynonyms(word: string): Promise<ThesaurusSense[]> {
  loaded ??= import('./assets/thesaurus-en.txt?raw').then((m) => parseThesaurus(m.default))
  return loaded.then((thesaurus) => lookupIn(thesaurus, word))
}

/** the replacement in the casing of the word it replaces */
export function matchCase(original: string, synonym: string): string {
  if (original.length > 1 && original === original.toUpperCase()) return synonym.toUpperCase()
  if (original[0] && original[0] !== original[0].toLowerCase())
    return synonym[0]!.toUpperCase() + synonym.slice(1)
  return synonym
}
