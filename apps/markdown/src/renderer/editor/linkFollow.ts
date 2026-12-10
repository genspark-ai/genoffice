import { Extension } from '@tiptap/core'
import type { Node as PmNode } from '@tiptap/pm/model'
import { Plugin, TextSelection } from '@tiptap/pm/state'
import { dirOf } from './localImage'
import { wikiFragmentPosition } from './wikilink'

export type LinkTarget =
  | { kind: 'external'; url: string }
  | { kind: 'fragment'; fragment: string }
  | { kind: 'file'; path: string; fragment: string }
  | { kind: 'unsaved' }

function decode(text: string): string {
  try {
    return decodeURIComponent(text)
  } catch {
    return text
  }
}

function normalizePath(path: string): string {
  const sep = path.includes('\\') ? '\\' : '/'
  const parts = path.split(/[\\/]/)
  const rooted = parts[0] === '' || /^[a-zA-Z]:$/.test(parts[0])
  const out: string[] = []
  for (const seg of rooted ? parts.slice(1) : parts) {
    if (!seg || seg === '.') continue
    if (seg === '..') out.pop()
    else out.push(seg)
  }
  if (!rooted) return out.join(sep)
  const unc = /^[\\/]{2}/.test(path) ? sep : ''
  return `${unc}${parts[0]}${sep}${out.join(sep)}`
}

/** What a link's href points at: a web address, a place in this document, or a file beside it
 *  (`unsaved` when the document has no folder yet to be beside). */
export function resolveLinkTarget(href: string, documentPath: string): LinkTarget | null {
  const raw = href.trim()
  if (!raw || raw.startsWith('//')) return null
  if (raw.startsWith('#')) return { kind: 'fragment', fragment: decode(raw.slice(1)) }
  // a Windows drive path would also match the URL-scheme test
  const drive = /^[a-zA-Z]:[\\/]/.test(raw)
  if (!drive && /^[a-z][a-z0-9+.-]*:/i.test(raw)) {
    return /^(https?|mailto):/i.test(raw) ? { kind: 'external', url: raw } : null
  }
  const hash = raw.indexOf('#')
  const pathPart = decode((hash < 0 ? raw : raw.slice(0, hash)).replace(/\?.*$/, ''))
  const fragment = hash < 0 ? '' : decode(raw.slice(hash + 1))
  if (!pathPart) return null
  const absolute = drive || pathPart.startsWith('/')
  if (!absolute && !documentPath) return { kind: 'unsaved' }
  const path = normalizePath(absolute ? pathPart : `${dirOf(documentPath)}/${pathPart}`)
  return { kind: 'file', path, fragment }
}

function headingSlug(text: string): string {
  return text
    .trim()
    .toLowerCase()
    .replace(/[^\p{L}\p{M}\p{N}\p{Pc} -]/gu, '')
    .replace(/ /g, '-')
}

function htmlIdPosition(doc: PmNode, id: string): number | null {
  let found: number | null = null
  doc.descendants((node, pos) => {
    if (found !== null) return false
    if (node.type.name === 'htmlAnchor' && node.attrs.id === id) found = pos
    else if (node.type.name === 'heading' && node.attrs.htmlId === id) found = pos + 1
    return found === null
  })
  return found
}

/** Where `#fragment` lands: the heading with that text, else an explicit HTML id, else the heading whose GitHub-style anchor it is. */
export function linkFragmentPosition(doc: PmNode, fragment: string): number | null {
  const direct = wikiFragmentPosition(doc, fragment)
  if (direct !== null) return direct
  const explicit = htmlIdPosition(doc, fragment.trim())
  if (explicit !== null) return explicit
  const want = fragment.trim().toLowerCase()
  if (!want) return null
  const seen = new Map<string, number>()
  let found: number | null = null
  doc.descendants((node, pos) => {
    if (found !== null) return false
    if (node.type.name !== 'heading') return true
    const base = headingSlug(node.textContent)
    const count = seen.get(base) ?? 0
    seen.set(base, count + 1)
    if ((count ? `${base}-${count}` : base) === want) found = pos + 1
    return false
  })
  return found
}

export interface LinkFollowOptions {
  getDocumentPath: () => string
  /** opens the file; answers why when it did not open */
  onOpen: (path: string, fragment: string) => unknown
  openExternal: (url: string) => void
  /**
   * a click that led nowhere: no such place in this document, a relative link
   * before the first save, a file that does not exist or one that cannot be opened from here
   */
  onUnfollowed: (reason: 'fragment' | 'unsaved' | 'missing' | 'refused', href: string) => void
}

/** Ctrl/Cmd+click follows a link; a plain click keeps editing its text. */
export const LinkFollow = Extension.create<LinkFollowOptions>({
  name: 'linkFollow',

  addOptions() {
    return {
      getDocumentPath: () => '',
      onOpen: () => {},
      openExternal: (url) => void window.open(url),
      onUnfollowed: () => {},
    }
  },

  addProseMirrorPlugins() {
    const options = this.options
    return [
      new Plugin({
        props: {
          handleClick: (view, _pos, event) => {
            if (!event.metaKey && !event.ctrlKey) return false
            const anchor = (event.target as HTMLElement | null)?.closest<HTMLElement>('a[href]')
            if (!anchor || anchor.closest('[data-wiki-target]')) return false
            const href = anchor.getAttribute('href') ?? ''
            const target = resolveLinkTarget(href, options.getDocumentPath())
            if (!target) return false
            if (target.kind === 'unsaved') options.onUnfollowed('unsaved', href)
            else if (target.kind === 'external') options.openExternal(target.url)
            else if (target.kind === 'file')
              void Promise.resolve(options.onOpen(target.path, target.fragment)).then((why) => {
                if (why === 'missing' || why === 'refused') options.onUnfollowed(why, href)
              })
            else {
              const pos = linkFragmentPosition(view.state.doc, target.fragment)
              if (pos !== null) {
                const selection = TextSelection.near(view.state.doc.resolve(pos))
                view.dispatch(view.state.tr.setSelection(selection).scrollIntoView())
              } else options.onUnfollowed('fragment', href)
            }
            return true
          },
        },
      }),
    ]
  },
})
