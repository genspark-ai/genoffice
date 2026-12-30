import type { Lang } from '@genoffice/i18n'
import { fontFamiliesFor, partitionFontFamilies } from '@genoffice/ui'
import { useEffect, useState } from 'react'
import { fontName } from '../shared/board'

let asked: Promise<readonly string[]> | undefined

async function installed(): Promise<readonly string[]> {
  const query = (window as { queryLocalFonts?: () => Promise<{ family: string }[]> })
    .queryLocalFonts
  if (!query) return []
  try {
    const families = new Set((await query.call(window)).map((font) => font.family))
    return [...families].filter(Boolean).sort((a, b) => a.localeCompare(b))
  } catch {
    // refused this time: the next menu asks again
    asked = undefined
    return []
  }
}

/** The families this machine has, once it has said: none where it does not say. */
export function useSystemFonts(): readonly string[] {
  const [families, setFamilies] = useState<readonly string[]>([])
  useEffect(() => {
    let live = true
    void (asked ??= installed()).then((found) => {
      if (live) setFamilies(found)
    })
    return () => {
      live = false
    }
  }, [])
  return families
}

/**
 * The families a font menu offers: the usual ones for the language that this machine has, then
 * the rest it has that a board can name, and the one in use even where it has none of that name.
 */
export function fontChoices(lang: Lang, system: readonly string[], now?: string): string[] {
  const { builtin, system: rest } = partitionFontFamilies(fontFamiliesFor(lang), system)
  // a name the board cannot keep is not offered
  const listed = [...builtin, ...rest].filter((family) => fontName.safeParse(family).success)
  return now && !listed.includes(now) ? [now, ...listed] : listed
}
