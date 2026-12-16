/**
 * The pages the windows show come from the `genoffice:` scheme, not file:
 * each editor is its own origin (genoffice://docs, genoffice://sheets,
 * genoffice://slides, genoffice://home), so the pages' CSP 'self' means
 * exactly their own bundle, and preferences and drafts stay per editor as
 * they are in the browser.
 */
import { join, normalize, sep } from 'node:path'

export const SCHEME = 'genoffice'

export type Site = 'docs' | 'sheets' | 'slides' | 'home'
const SITES: readonly Site[] = ['docs', 'sheets', 'slides', 'home']

export function isSite(value: string): value is Site {
  return (SITES as readonly string[]).includes(value)
}

/** the entry page of a site */
export function siteUrl(site: Site, query?: Record<string, string>): string {
  const url = new URL(`${SCHEME}://${site}/index.html`)
  for (const [key, value] of Object.entries(query ?? {})) url.searchParams.set(key, value)
  return url.href
}

/** the site a page URL belongs to, or null for anything outside the app */
export function siteOf(url: string): Site | null {
  try {
    const parsed = new URL(url)
    return parsed.protocol === `${SCHEME}:` && isSite(parsed.hostname) ? parsed.hostname : null
  } catch {
    return null
  }
}

/**
 * The file a request maps to under the site's root, or null when the path
 * would leave it (`..`, encoded separators) or names no file.
 */
export function assetPath(root: string, url: string): string | null {
  let pathname: string
  try {
    pathname = decodeURIComponent(new URL(url).pathname)
  } catch {
    return null
  }
  if (pathname.includes('\0') || pathname.includes('\\')) return null
  const relative = pathname.replace(/^\/+/, '') || 'index.html'
  const file = normalize(join(root, relative))
  const base = normalize(root.endsWith(sep) ? root : root + sep)
  return file.startsWith(base) ? file : null
}
