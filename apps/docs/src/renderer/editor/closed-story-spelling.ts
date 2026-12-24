import type { Node as PmNode } from '@tiptap/pm/model'
import { learnVerdicts, SPELL_HIGHLIGHT, spellVerdict } from './spell-marks'
import { keptIgnoredOnce, wordSetAside } from './spell-menu'
import { spellWords, type SpellWord } from './spell-walk'
import {
  copyTargets,
  onStoryCopiesRebuilt,
  storyCopyPainter,
  type CopyTargets,
  type StoryCopy,
} from './story-copy-marks'

/** a header or footer standing on a page without an editor: the element and the part's text */
export interface ClosedStoryCopy {
  el: HTMLElement
  doc: PmNode | null
  /** the part, for the words Ignore Once set aside in it */
  key?: string
}

type Read = { epoch: number; words: SpellWord[]; targets: CopyTargets }

/** how far outside the window a strip still gets its lines, in pixels */
const AROUND = 1200

type Edges = { top: number; bottom: number }

/** the copies near the window: they stand in page order, so the first is found by halving */
function nearWindow<T extends { el: HTMLElement }>(copies: T[], edges: (el: HTMLElement) => Edges) {
  const above = -AROUND
  const below = window.innerHeight + AROUND
  let lo = 0
  let hi = copies.length
  while (lo < hi) {
    const mid = (lo + hi) >> 1
    if (edges(copies[mid].el).bottom < above) lo = mid + 1
    else hi = mid
  }
  const out: T[] = []
  for (let i = lo; i < copies.length; i++) {
    const box = edges(copies[i].el)
    if (box.top > below) break
    if (box.bottom >= above) out.push(copies[i])
  }
  return out
}

const sameWords = (a: SpellWord[], b: SpellWord[]): boolean =>
  a.length === b.length && a.every((w, i) => w.from === b[i].from && w.to === b[i].to)

/**
 * The red lines of the headers and footers that are not open. A part is checked once per
 * content and dictionary state, whatever the number of pages showing it; a pass that finds the
 * same strips with the same words changes nothing, and one over a document without a
 * misspelled word in these parts reads no layout. Only strips near the window carry ranges.
 */
export function closedStorySpelling(host: {
  /** in page order */
  copies(): ClosedStoryCopy[]
  edges?: (el: HTMLElement) => Edges
}) {
  const painter = storyCopyPainter(SPELL_HIGHLIGHT)
  const edges = host.edges ?? ((el: HTMLElement) => el.getBoundingClientRect())
  const reads = new WeakMap<PmNode, Map<string, Read>>()
  let active = false
  let epoch = 0
  let frame = 0
  /** the last pass found no misspelled word in any part: scrolling has nothing to bring in */
  let quiet = true
  const work = { checks: 0, passes: 0 }

  const targetsOf = (doc: PmNode, key: string | undefined): CopyTargets => {
    let byKey = reads.get(doc)
    if (!byKey) reads.set(doc, (byKey = new Map()))
    const had = byKey.get(key ?? '')
    if (had?.epoch === epoch) return had.targets
    work.checks++
    const all = spellWords(doc)
    learnVerdicts(all.map((w) => w.word))
    const words = all.filter(
      (w) =>
        spellVerdict(w.word) &&
        !wordSetAside(w.word) &&
        !(key !== undefined && keptIgnoredOnce(key, w)),
    )
    // the same words keep their targets, so the strips that carry them are left alone
    const read =
      had && sameWords(had.words, words)
        ? { ...had, epoch }
        : { epoch, words, targets: copyTargets(doc, words) }
    byKey.set(key ?? '', read)
    return read.targets
  }

  const pass = () => {
    frame = 0
    if (!active) return
    work.passes++
    const wanted: StoryCopy[] = []
    for (const copy of host.copies()) {
      if (!copy.doc) continue
      const targets = targetsOf(copy.doc, copy.key)
      if (targets.length > 0) wanted.push({ el: copy.el, targets })
    }
    quiet = wanted.length === 0
    painter.paint(nearWindow(wanted, edges))
  }
  const later = () => {
    if (active && !frame) frame = requestAnimationFrame(pass)
  }
  const scrolled = () => {
    if (!quiet) later()
  }
  const stopRebuilt = onStoryCopiesRebuilt(later)
  document.addEventListener('scroll', scrolled, true)
  window.addEventListener('resize', scrolled)

  return {
    /** Review > Spelling, and whether the strips are on the page at all */
    setActive(on: boolean): void {
      if (active === on) return
      active = on
      if (on) later()
      else {
        painter.clear()
        quiet = true
      }
    },
    /** the strips, their parts or the page changed */
    later,
    /** the dictionary or the ignored words changed: every part is checked again */
    refresh(): void {
      epoch++
      later()
    },
    /** the pass now, for tests */
    flush(): void {
      if (frame) cancelAnimationFrame(frame)
      pass()
    },
    work,
    destroy(): void {
      if (frame) cancelAnimationFrame(frame)
      frame = 0
      stopRebuilt()
      document.removeEventListener('scroll', scrolled, true)
      window.removeEventListener('resize', scrolled)
      painter.clear()
    },
  }
}
