import type { Node as PmNode } from '@tiptap/pm/model'
import type { Transaction } from '@tiptap/pm/state'

import type { HeadingRef } from './headings'

/** transaction meta of the TOC page refresh (applyTocPageDisplays): the
 *  docProtected node view patches the page span in place, and the pagination
 *  fast path re-checks the touched TOC lines instead of paying a whole-document
 *  pass for the refresh itself */
export const TOC_PAGE_REFRESH_META = 'genoffice:tocPageRefresh'

/**
 * Backfill tocLine fieldDisplay pages from freshly measured heading pages.
 *
 * `displays` is aligned with `headings` (document order): one formatted page
 * string per heading, or undefined when the heading was not measured
 * (unmeasured entries keep their tocLine untouched instead of shifting later
 * pages up). The caller formats via the owning section's pgNumType, so
 * Roman/letter/dashed numbers survive the refresh. Duplicate titles keep
 * their own entries — the Nth tocLine with a title takes the Nth same-titled
 * heading's page (extras reuse the last one, matching a stale TOC with more
 * lines than headings).
 *
 * Returns true when `tr` gained at least one node update.
 */
export function applyTocPageDisplays(
  doc: PmNode,
  tr: Transaction,
  headings: HeadingRef[],
  displays: Array<string | undefined>,
  /** where the lines of locked tables stand: they keep the page they show */
  locked?: ReadonlySet<number>,
): boolean {
  const pagesOfTitle = new Map<string, Array<string | undefined>>()
  headings.forEach((h, i) => {
    const key = h.text.trim()
    const list = pagesOfTitle.get(key)
    if (list) list.push(displays[i])
    else pagesOfTitle.set(key, [displays[i]])
  })
  if (pagesOfTitle.size === 0) return false
  let changed = false
  const seen = new Map<string, number>()
  doc.forEach((node, offset) => {
    if (node.type.name !== 'docProtected') return
    const field = node.attrs.fieldDisplay as {
      kind?: string
      left?: string
      right?: string
      noPage?: boolean
    } | null
    if (field?.kind !== 'tocLine' || field.noPage) return
    // a generated index, table of figures or authorities line is not a heading's entry
    const genXml = node.attrs.genXml as string | null
    if (genXml && !/<w:pStyle w:val="TOC\d"/.test(genXml)) return
    const key = (field.left ?? '').trim()
    const list = pagesOfTitle.get(key)
    if (!list) return
    const nth = seen.get(key) ?? 0
    seen.set(key, nth + 1)
    const right = list[Math.min(nth, list.length - 1)]
    if (right === undefined || (field.right ?? '') === right || locked?.has(offset)) return
    // an attribute step, not setNodeMarkup: the node type is unchanged and the
    // ReplaceAroundStep's slice / open boundaries cost the view update and
    // every mapped decoration for nothing (211 lines rewritten in one pass)
    tr.setNodeAttribute(offset, 'fieldDisplay', { ...field, right })
    changed = true
  })
  return changed
}

/**
 * DOM-only TOC page refresh from the live layout. Until the document is edited
 * (`dirty`) a stored field result stays, as in Word; empty ones take the live page.
 */
export function backfillTocPageDom(
  tocLines: Iterable<HTMLElement>,
  pageTextOf: (anchor: string) => string | undefined,
  dirty: boolean,
): number {
  let n = 0
  for (const el of tocLines) {
    const pageEl = el.querySelector('.doc-toc-page')
    if (!pageEl) continue
    const live = el.hasAttribute('data-toc-live')
    if (!dirty && !live && (pageEl.textContent ?? '').trim() !== '') continue
    const text = pageTextOf(el.getAttribute('data-toc-anchor') ?? '')
    if (text === undefined) continue
    // a page we filled ourselves keeps following the layout on later passes
    if (!dirty && !live) el.setAttribute('data-toc-live', '')
    if (pageEl.textContent === text) continue
    pageEl.textContent = text
    n++
  }
  return n
}
