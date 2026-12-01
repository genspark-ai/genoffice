import { useCallback, useState } from 'react'

import type { Lang } from '@genoffice/i18n'
import { fontFamiliesFor, systemFamiliesBesidesCandidates } from '@genoffice/ui'

let cached: readonly string[] | null = null
let pending: Promise<readonly string[]> | null = null

async function queryFamilies(): Promise<readonly string[]> {
  const query = (window as { queryLocalFonts?: () => Promise<{ readonly family: string }[]> })
    .queryLocalFonts
  if (!query) return []
  try {
    const fonts = await query.call(window)
    const families = new Set<string>()
    for (const font of fonts) if (font.family) families.add(font.family)
    return [...families].sort((a, b) => a.localeCompare(b))
  } catch {
    return []
  }
}

function loadSystemFontFamilies(): Promise<readonly string[]> {
  if (cached) return Promise.resolve(cached)
  pending ??= queryFamilies().then((families) => {
    cached = families
    return families
  })
  return pending
}

/// Empty until load() runs — call it from the picker's open click so the
/// Local Font Access API sees user activation; cached for the page lifetime,
/// and on failure the pickers just keep the candidate list.
export function useSystemFontFamilies(): {
  readonly families: readonly string[]
  readonly load: () => void
} {
  const [families, setFamilies] = useState<readonly string[]>(cached ?? [])
  const load = useCallback(() => {
    void loadSystemFontFamilies().then(setFamilies)
  }, [])
  return { families, load }
}

/// Every candidate from fontFamiliesFor(lang) stays listed, matching the docs
/// pickers: the render layer falls back per name (see cell-font-fallback.ts),
/// so hiding a candidate the machine lacks would only shrink the choices.
/// The system section is the enumeration minus the candidates, so nothing is
/// listed twice; the echoed value stays listed even when uninstalled (document
/// echo).
export function fontFamilyGroups(
  lang: Lang,
  systemFamilies: readonly string[],
  echoFamily: string | null | undefined,
): { readonly common: readonly string[]; readonly system: readonly string[] } {
  const candidates = fontFamiliesFor(lang)
  const known =
    !echoFamily || candidates.includes(echoFamily) || systemFamilies.includes(echoFamily)
  return {
    common: known ? candidates : [echoFamily, ...candidates],
    system: systemFamiliesBesidesCandidates(candidates, systemFamilies),
  }
}
