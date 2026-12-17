import { FONT_CATALOG } from '@genoffice/electron-utils/font-catalog'
import { isFamilyInstalled } from '@genoffice/font-metrics'
import {
  JAPANESE_FAMILIES,
  KOREAN_FAMILIES,
  SIMPLIFIED_CJK_FAMILIES,
  TRADITIONAL_CJK_FAMILIES,
} from '@genoffice/i18n'
import {
  familySpellings,
  fontMenuGroups,
  mapDeckStyleFamilies,
  resolveFamily,
  type DeckStyle,
  type FontChoice,
  type FontScript,
  type FontSettling,
} from '@genoffice/pipelines/slides'
import { BUILTIN_FONT_FAMILIES } from '@genoffice/ui/font-list'

function scriptOf(family: string): FontScript {
  if (SIMPLIFIED_CJK_FAMILIES.includes(family)) return 'sc'
  if (TRADITIONAL_CJK_FAMILIES.includes(family)) return 'tc'
  if (JAPANESE_FAMILIES.includes(family)) return 'ja'
  if (KOREAN_FAMILIES.includes(family)) return 'ko'
  return 'latin'
}

/**
 * The families a deck style may name: the app's menu (its design fonts, then
 * the picker's families) cut down to what this machine has, since the CLI
 * downloads no font and measures only the ones installed.
 */
export function installedFamilies(): FontChoice[] {
  const menu: FontChoice[] = FONT_CATALOG.filter((f) => f.published !== false).map((f) => ({
    family: f.family,
    script: f.script,
  }))
  const known = new Set(menu.map((o) => o.family.toLowerCase()))
  for (const family of BUILTIN_FONT_FAMILIES) {
    if (!known.has(family.toLowerCase())) menu.push({ family, script: scriptOf(family) })
  }
  try {
    return menu.filter((o) => isFamilyInstalled(o.family))
  } catch {
    return []
  }
}

/** The same families by script, as `capabilities` lists them. */
export function installedFontMenu(): Record<string, string[]> {
  return Object.fromEntries(fontMenuGroups(installedFamilies()))
}

export interface FontSwap {
  written: string
  used: string
}

/**
 * Font names settled onto this machine's families, as the app settles what a
 * model wrote before a page is measured: a weight in the name or another name
 * for a family is that family, and one the machine lacks takes a stand-in. A
 * family outside the menu that is installed (a brand font) stays.
 */
export class FontSettler implements FontSettling {
  readonly swaps: FontSwap[] = []

  constructor(
    private menu?: FontChoice[],
    private readonly installed: (family: string) => boolean = isFamilyInstalled,
  ) {}

  private families(): FontChoice[] {
    return (this.menu ??= installedFamilies())
  }

  private note(written: string, used: string): string {
    if (used !== written && !this.swaps.some((s) => s.written === written && s.used === used)) {
      this.swaps.push({ written, used })
    }
    return used
  }

  private known(name: string): string | undefined {
    const hit = resolveFamily(name, this.families())
    if (hit) return hit
    try {
      return familySpellings(name).find((bare) => this.installed(bare))
    } catch {
      return undefined
    }
  }

  /** What the deck says: its script picks the stand-in for a family nobody has. */
  script: FontScript = 'latin'

  style(style: DeckStyle): DeckStyle {
    const menu = this.families()
    if (menu.length === 0) return style
    const first = (s: FontScript) => menu.find((o) => o.script === s)?.family
    return mapDeckStyleFamilies(style, (name, slot) =>
      this.note(
        name,
        this.known(name) ??
          first(slot === 'latin' ? 'latin' : this.script) ??
          first('latin') ??
          name,
      ),
    )
  }

  /** A family a page writes; one the machine lacks takes the body font of the page's style. */
  family(name: string, body?: string): string {
    if (this.families().length === 0) return name
    return this.note(name, this.known(name) ?? body ?? name)
  }
}

/** `detail.fonts` of a check or a build: absent when every font was used as written. */
export function fontsDetail(swaps: readonly FontSwap[]): { fonts?: object } {
  if (swaps.length === 0) return {}
  return {
    fonts: {
      replaced: swaps,
      note: 'these names are not families this machine has under that name: the deck is measured and built in `used`; name families from `genoffice capabilities` (detail.fonts)',
    },
  }
}
