/**
 * Fonts a generated deck may name. The style stage picks from a menu of
 * families this machine has or can download, and whatever a model writes
 * anyway (a weight in the name, a family nobody has) is mapped back onto that
 * menu, so the page is measured and drawn in the face it will keep.
 */
import {
  JAPANESE_FAMILIES,
  KOREAN_FAMILIES,
  SIMPLIFIED_CJK_FAMILIES,
  TRADITIONAL_CJK_FAMILIES,
} from '@genoffice/i18n'
import { BUILTIN_FONT_FAMILIES, partitionFontFamilies } from '@genoffice/ui'
import type { FontScript } from '@genoffice/pipelines/slides/prompts'
import {
  familyKey as key,
  resolveFamily,
  scriptOfText,
} from '@genoffice/pipelines/slides/font-resolve'
import {
  deckStyleFamilies,
  formatDeckStyle,
  mapDeckStyleFamilies,
  parseDeckStyle,
} from '@genoffice/pipelines/slides/deck-style'

export type { FontScript }
export {
  resolveFamily,
  rewriteSpecFonts,
  scriptOfText,
} from '@genoffice/pipelines/slides/font-resolve'

export interface FontOption {
  family: string
  script: FontScript
  installed: boolean
  /** In the download catalog: fetched before the pages are built when not installed */
  catalog: boolean
}

export interface CatalogFont {
  family: string
  script: FontScript
  installed: boolean
}

function scriptOfFamily(family: string): FontScript {
  if (SIMPLIFIED_CJK_FAMILIES.includes(family)) return 'sc'
  if (TRADITIONAL_CJK_FAMILIES.includes(family)) return 'tc'
  if (JAPANESE_FAMILIES.includes(family)) return 'ja'
  if (KOREAN_FAMILIES.includes(family)) return 'ko'
  return 'latin'
}

/** Catalog families first (the design fonts), then the picker's families this machine proves it has. */
export function buildFontMenu(
  catalog: readonly CatalogFont[],
  systemFamilies: readonly string[],
): FontOption[] {
  const menu: FontOption[] = catalog.map((c) => ({
    family: c.family,
    script: c.script,
    installed: c.installed,
    catalog: true,
  }))
  if (systemFamilies.length === 0) return menu
  const known = new Set(menu.map((o) => key(o.family)))
  for (const family of partitionFontFamilies(BUILTIN_FONT_FAMILIES, systemFamilies, []).builtin) {
    if (known.has(key(family))) continue
    menu.push({ family, script: scriptOfFamily(family), installed: true, catalog: false })
  }
  return menu
}

const CJK = '\\p{sc=Han}\\p{sc=Hiragana}\\p{sc=Katakana}\\p{sc=Hangul}'
const CJK_CHAR = new RegExp(`[${CJK}]`, 'u')
// CJK text runs on without spaces, so only a letter or digit of a spaced script continues a name
const WORD_CHAR = `(?![${CJK}])[\\p{L}\\p{N}]`

/**
 * The menu with the families the request names added, when this machine has them: a font the
 * user asked for is one of the choices, not one the menu rules out.
 */
export function withNamedFamilies(
  menu: readonly FontOption[],
  systemFamilies: readonly string[],
  said: string,
  lang?: string,
): FontOption[] {
  const known = new Set(menu.map((o) => key(o.family)))
  const named = systemFamilies.filter((family) => {
    const shortest = CJK_CHAR.test(family) ? 2 : 4
    if (family.length < shortest || family.startsWith('.') || known.has(key(family))) return false
    const name = family.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
    return new RegExp(`(?<!${WORD_CHAR})${name}(?!${WORD_CHAR})`, 'u').test(said)
  })
  return [
    ...menu,
    ...named.map((family) => ({
      family,
      script: scriptOfNamedFamily(family, said, lang),
      installed: true,
      catalog: false,
    })),
  ]
}

/** A family outside the built-in lists is read off its name; Han alone takes the script the request reads as, the way the deck's does. */
function scriptOfNamedFamily(family: string, said: string, lang?: string): FontScript {
  const listed = scriptOfFamily(family)
  if (listed !== 'latin' || !CJK_CHAR.test(family)) return listed
  const own = scriptOfText(family)
  if (own !== 'sc') return own
  const around = scriptOfText(said, lang)
  return around === 'latin' ? scriptOfText(family, lang) : around
}

const FONT_LINE = /^([ \t]*(CJK title font|Latin title font|Body font)[ \t]*:[ \t]*)(.*)$/gim
const NO_FONT = /^(none|n\/a|-|\u2014)?$/i

function firstOf(menu: readonly FontOption[], script: FontScript): string | undefined {
  const pool = menu.filter((o) => o.script === script)
  return (pool.find((o) => o.catalog) ?? pool[0])?.family
}

export interface StyleFonts {
  /** The Style Skill with every font line naming a menu family */
  style: string
  /** The families it names, in order of first use */
  families: string[]
  /** What a page run naming an unknown font falls back to */
  body?: string
  /** The font table's names: a page may write one as a font, and it is resolved with the style */
  slots?: string[]
}

/**
 * Rewrites the Style Skill's three font lines onto the menu. A name that
 * resolves to nothing takes the first family of the line's script; a CJK line
 * in a deck without CJK text is left as written.
 */
export function normalizeStyleFonts(
  style: string,
  menu: readonly FontOption[],
  script: FontScript,
): StyleFonts {
  const data = parseDeckStyle(style)
  if (data.ok) {
    // A style object: its font table is mapped family by family, and it is written back canonical.
    // The "latin" slot is for Latin text beside CJK: its stand-in is a Latin family, not the deck's script.
    const fallback = (name: string, slot?: string) =>
      resolveFamily(name, menu) ??
      firstOf(menu, slot === 'latin' ? 'latin' : script) ??
      firstOf(menu, 'latin') ??
      name
    const mapped = menu.length ? mapDeckStyleFamilies(data.style, fallback) : data.style
    return {
      style: formatDeckStyle(mapped),
      families: menu.length ? deckStyleFamilies(mapped) : [],
      ...(mapped.fonts.body ? { body: mapped.fonts.body } : {}),
      slots: Object.keys(mapped.fonts),
    }
  }
  if (menu.length === 0) return { style, families: [] }
  const families: string[] = []
  let body: string | undefined
  const out = style.replace(FONT_LINE, (whole, head: string, label: string, value: string) => {
    const written = value.trim().replace(/^\[|\]$/g, '')
    const cjkLine = /^cjk/i.test(label)
    if (cjkLine && (script === 'latin' || NO_FONT.test(written))) return whole
    const wanted = /^latin/i.test(label) ? 'latin' : script
    const family = resolveFamily(written, menu) ?? firstOf(menu, wanted) ?? firstOf(menu, 'latin')
    if (!family) return whole
    if (!families.includes(family)) families.push(family)
    if (/^body/i.test(label)) body = family
    return head + family
  })
  return { style: out, families, ...(body ? { body } : {}) }
}

/** Swaps one family for another on the font lines (a download that failed). */
export function replaceStyleFamily(style: string, from: string, to: string): string {
  const data = parseDeckStyle(style)
  if (data.ok) {
    return formatDeckStyle(mapDeckStyleFamilies(data.style, (f) => (key(f) === key(from) ? to : f)))
  }
  return style.replace(FONT_LINE, (whole, head: string, _label: string, value: string) =>
    key(value) === key(from) ? head + to : whole,
  )
}

/**
 * The Style Skill settled onto fonts the pages can be measured in: names
 * mapped to the menu, catalog families fetched, and a family that could not be
 * fetched swapped for an installed one of its script.
 */
export async function prepareStyleFonts(
  style: string,
  menu: FontOption[],
  script: FontScript,
  download: (family: string) => Promise<boolean>,
): Promise<StyleFonts> {
  let result = normalizeStyleFonts(style, menu, script)
  for (const family of [...result.families]) {
    const option = menu.find((o) => o.family === family)
    if (!option || option.installed) continue
    if (await download(family).catch(() => false)) {
      option.installed = true
      continue
    }
    const stand = menu.find((o) => o.installed && o.script === option.script)?.family
    if (!stand) continue
    result = normalizeStyleFonts(replaceStyleFamily(result.style, family, stand), menu, script)
  }
  return result
}
