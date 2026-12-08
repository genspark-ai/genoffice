import { FONT_CATALOG } from '@genoffice/electron-utils/font-catalog'
import { isFamilyInstalled } from '@genoffice/font-metrics'
import {
  JAPANESE_FAMILIES,
  KOREAN_FAMILIES,
  SIMPLIFIED_CJK_FAMILIES,
  TRADITIONAL_CJK_FAMILIES,
} from '@genoffice/i18n'
import { fontMenuGroups, type FontChoice, type FontScript } from '@genoffice/pipelines/slides'
import { BUILTIN_FONT_FAMILIES } from '@genoffice/ui/font-list'

function scriptOf(family: string): FontScript {
  if (SIMPLIFIED_CJK_FAMILIES.includes(family)) return 'sc'
  if (TRADITIONAL_CJK_FAMILIES.includes(family)) return 'tc'
  if (JAPANESE_FAMILIES.includes(family)) return 'ja'
  if (KOREAN_FAMILIES.includes(family)) return 'ko'
  return 'latin'
}

/**
 * The families a deck style may name, by script: the app's menu (its design
 * fonts, then the picker's families) cut down to what this machine has, since
 * the CLI downloads no font and measures only the ones installed.
 */
export function installedFontMenu(): Record<string, string[]> {
  const menu: FontChoice[] = FONT_CATALOG.filter((f) => f.published !== false).map((f) => ({
    family: f.family,
    script: f.script,
  }))
  const known = new Set(menu.map((o) => o.family.toLowerCase()))
  for (const family of BUILTIN_FONT_FAMILIES) {
    if (!known.has(family.toLowerCase())) menu.push({ family, script: scriptOf(family) })
  }
  let installed: FontChoice[]
  try {
    installed = menu.filter((o) => isFamilyInstalled(o.family))
  } catch {
    installed = []
  }
  return Object.fromEntries(fontMenuGroups(installed))
}
