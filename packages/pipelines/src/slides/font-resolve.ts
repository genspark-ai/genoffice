import type { FontScript } from './prompts'

/** Font names as a model writes them, mapped onto the families a machine has: shared by the app and the CLI. */
export interface FamilyOption {
  family: string
  script: FontScript
}

export function familyKey(name: string): string {
  return name.trim().toLowerCase().replace(/\s+/g, ' ')
}

const WEIGHT_SUFFIX =
  /\s+(thin|hairline|extra ?light|ultra ?light|light|regular|normal|book|medium|semi ?bold|demi ?bold|bold|extra ?bold|ultra ?bold|heavy|black|italic|oblique|w\d)$/i

const han = (...codes: number[]) => String.fromCharCode(...codes)
/** Names models reach for that the catalog carries under another name. */
const ALIASES: Record<string, string> = {
  'source han sans': 'Noto Sans SC',
  'source han sans sc': 'Noto Sans SC',
  'source han sans cn': 'Noto Sans SC',
  'noto sans cjk sc': 'Noto Sans SC',
  [han(0x601d, 0x6e90, 0x9ed1, 0x4f53)]: 'Noto Sans SC',
  'source han serif': 'Noto Serif SC',
  'source han serif sc': 'Noto Serif SC',
  'source han serif cn': 'Noto Serif SC',
  'noto serif cjk sc': 'Noto Serif SC',
  [han(0x601d, 0x6e90, 0x5b8b, 0x4f53)]: 'Noto Serif SC',
  'source han sans tc': 'Noto Sans TC',
  'noto sans cjk tc': 'Noto Sans TC',
  'source han serif tc': 'Noto Serif TC',
  'source han sans jp': 'Noto Sans JP',
  'noto sans cjk jp': 'Noto Sans JP',
  'source han serif jp': 'Noto Serif JP',
  'source han sans kr': 'Noto Sans KR',
  'noto sans cjk kr': 'Noto Sans KR',
  'source han serif kr': 'Noto Serif KR',
  'source sans pro': 'Source Sans 3',
}

/** The name as written, then with each trailing weight word taken off ("Inter Semi Bold Italic"). */
export function familySpellings(name: string): string[] {
  const out = [name.trim()]
  for (let i = 0; i < 3; i++) {
    const shorter = out[out.length - 1]!.replace(WEIGHT_SUFFIX, '')
    if (shorter === out[out.length - 1]) break
    out.push(shorter)
  }
  return out
}

/** The menu family a written name means: itself, itself without a weight, or what it is an alias of. */
export function resolveFamily(name: string, menu: readonly FamilyOption[]): string | undefined {
  const find = (n: string) => menu.find((o) => familyKey(o.family) === familyKey(n))?.family
  for (const bare of familySpellings(name)) {
    const hit = find(bare) ?? find(ALIASES[familyKey(bare)] ?? '')
    if (hit) return hit
  }
  return undefined
}

const KANA = /[\u3040-\u30ff]/
const HANGUL = /[\uac00-\ud7af]/
const HAN = /[\u3400-\u9fff]/

/** Common characters only Traditional text writes this way: Simplified and Japanese each have another form, or none. */
const TRADITIONAL = new Set(
  [
    0x5011, 0x9019, 0x4f86, 0x8aaa, 0x5c0d, 0x6703, 0x5b78, 0x570b, 0x8207, 0x767c, 0x95dc, 0x9ad4,
    0x9ede, 0x9ebc, 0x7522, 0x7d93, 0x6fdf, 0x5c08, 0x5be6,
  ].map((code) => String.fromCharCode(code)),
)

/**
 * The script a deck's fonts have to cover, read off its own text. Han text
 * alone does not say which: a Japanese app language decides for `ja`,
 * Traditional-only forms for `tc`, and the app language again for the rest.
 */
export function scriptOfText(text: string, lang?: string): FontScript {
  if (KANA.test(text)) return 'ja'
  if (HANGUL.test(text)) return 'ko'
  if (!HAN.test(text)) return 'latin'
  if (lang === 'ja') return 'ja'
  if ([...text].some((ch) => TRADITIONAL.has(ch))) return 'tc'
  return lang === 'zh-TW' ? 'tc' : 'sc'
}

const FONT_FIELD = /"font"(\s*:\s*)"((?:[^"\\]|\\.)*)"/g

/** Every `"font"` a page spec names passed through `map`; one it returns nothing for, and a name of the style's font table, stays as written. */
export function mapSpecFonts(
  specText: string,
  map: (name: string) => string | undefined,
  slots: readonly string[] = [],
): string {
  return specText.replace(FONT_FIELD, (whole, sep: string, raw: string) => {
    let name = raw
    try {
      name = JSON.parse(`"${raw}"`) as string
    } catch {
      // keep the raw text: it still compares against the menu
    }
    // a name from the style's font table is not a family: the style resolves it
    if (slots.includes(name)) return whole
    const family = map(name)
    return family ? `"font"${sep}${JSON.stringify(family)}` : whole
  })
}

/** Every `"font"` a page spec names, mapped onto the menu; an unknown one takes `fallback`. */
export function rewriteSpecFonts(
  specText: string,
  menu: readonly FamilyOption[],
  fallback?: string,
  slots: readonly string[] = [],
): string {
  if (menu.length === 0) return specText
  return mapSpecFonts(specText, (name) => resolveFamily(name, menu) ?? fallback, slots)
}
