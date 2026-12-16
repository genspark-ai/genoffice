import type { MarkdownNav } from './Markdown'

/**
 * filenav links: the shared way for AI answers to cite source files as
 * [name](filenav:///abs/path). Any app's panel can render them by spreading
 * createFileNav() into its Markdown navs; clicking one opens the file in the
 * app that owns its extension (a new tab under the shell), whatever the
 * current app is.
 */

export const FILE_NAV_SCHEME = 'filenav://'

const PAGE_FRAGMENT_RE = /#page=([1-9]\d*)$/

export interface FileNavTarget {
  path: string
  /** Optional 1-based PDF page number parsed from a `#page=N` fragment */
  page?: number
}

/**
 * filenav href for an absolute path, readable as filenav:///abs/path (or
 * filenav:///abs/path.pdf#page=3 when a positive 1-based page is supplied).
 * encodeURIComponent encodes everything the inline-link href grammar rejects
 * (spaces, %, #, CJK); it leaves '(' and ')' raw, so those are encoded on top —
 * the parser only accepts one level of balanced parens in an href. Slashes
 * are restored last; safe because '%' from the path is itself encoded.
 */
export function fileNavHref(path: string, page?: number): string {
  const encoded = encodeURIComponent(path)
    .replace(/%2F/g, '/')
    .replace(/\(/g, '%28')
    .replace(/\)/g, '%29')
  const fragment =
    typeof page === 'number' && Number.isInteger(page) && page >= 1 ? `#page=${page}` : ''
  return FILE_NAV_SCHEME + encoded + fragment
}

/**
 * filenav:///abs/path[#page=N] → { path, page? } (decoded); null when the href
 * carries no path. The `#page=N` fragment is matched before percent-decoding so
 * filenames containing a literal `#` (encoded as `%23`) round-trip untouched.
 */
export function parseFileNavHref(href: string): FileNavTarget | null {
  if (!href.startsWith(FILE_NAV_SCHEME)) return null
  const raw = href.slice(FILE_NAV_SCHEME.length)
  let encodedPath = raw
  let page: number | undefined
  const fragMatch = PAGE_FRAGMENT_RE.exec(raw)
  if (fragMatch) {
    const parsedPage = Number.parseInt(fragMatch[1]!, 10)
    if (Number.isSafeInteger(parsedPage) && parsedPage >= 1) {
      page = parsedPage
      encodedPath = raw.slice(0, fragMatch.index)
    }
  }
  if (!encodedPath) return null
  let path: string
  try {
    path = decodeURIComponent(encodedPath)
  } catch {
    // hand-written hrefs may carry raw (unencoded) text — pass it through
    path = encodedPath
  }
  return page !== undefined ? { path, page } : { path }
}

/** nav entry that opens cited files through the host app's open-channel */
export function createFileNav(openPath: (path: string, page?: number) => void): MarkdownNav {
  return {
    scheme: FILE_NAV_SCHEME,
    onNavigate: (href) => {
      const target = parseFileNavHref(href)
      if (target !== null) {
        if (target.page !== undefined) openPath(target.path, target.page)
        else openPath(target.path)
      }
    },
  }
}
