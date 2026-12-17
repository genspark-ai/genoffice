/** Other results of the same search to try, per picture, when that picture does not download. */
export type PictureAlternates = Record<string, string[]>

export const MAX_PICTURE_ALTERNATES = 4

/**
 * The other results of its search each pick may fall back to. A result is offered to one pick
 * only, a round at a time, so two refused pictures never land on the same stand-in.
 */
export function pictureAlternates(
  picks: readonly { url: string; from: readonly string[] }[],
  usedInDeck: ReadonlySet<string>,
): string[][] {
  const taken = new Set(usedInDeck)
  const out: string[][] = picks.map(() => [])
  for (let round = 0; round < MAX_PICTURE_ALTERNATES; round++) {
    picks.forEach(({ from }, i) => {
      const next = from.find((u) => !taken.has(u))
      if (!next) return
      taken.add(next)
      out[i]!.push(next)
    })
  }
  return out
}

export function readPictureAlternates(raw: unknown): PictureAlternates {
  const out: PictureAlternates = {}
  if (!raw || typeof raw !== 'object' || Array.isArray(raw)) return out
  for (const [url, list] of Object.entries(raw)) {
    if (!Array.isArray(list)) continue
    const urls = list
      .filter((u): u is string => typeof u === 'string' && /^https?:\/\//.test(u))
      .slice(0, MAX_PICTURE_ALTERNATES)
    if (urls.length) out[url] = urls
  }
  return out
}

export async function loadWithAlternates<T>(
  url: string,
  alternates: PictureAlternates,
  load: (url: string) => Promise<T | null>,
): Promise<T | null> {
  for (const u of [url, ...(alternates[url] ?? [])]) {
    const got = await load(u).catch(() => null)
    if (got) return got
  }
  return null
}
