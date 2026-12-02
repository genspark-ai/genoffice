/**
 * Lines under text of a story that is not open in an editor: a header or footer stands on
 * every page as a static copy, rebuilt by pagination. The ranges are positions in the story's
 * document; each copy is matched to them by its text and gets CSS highlight ranges, so the
 * page's DOM, the saved file and the layout are left alone.
 */
import type { Node as PmNode } from '@tiptap/pm/model'
import { pageHighlight } from './page-highlight'

export interface StoryRange {
  from: number
  to: number
}

/** a text of the story and which of its occurrences, counted from the story's start, get the line */
interface CopyTarget {
  text: string
  total: number
  picks: readonly number[]
}
export type CopyTargets = readonly CopyTarget[]

export interface StoryCopy {
  el: HTMLElement
  targets: CopyTargets
}

/** elements of a strip whose text does not run on into the next one's */
export const COPY_BLOCKS =
  '.page-hf-para, .page-hf-cell-para, .page-hf-tabbed, .page-hf-tabseg, .page-hf-textbox'
const MOST_PER_COPY = 400
const LETTER = /[\p{L}\p{M}]/u
const HOLE = '\ufffc'
const NONE: CopyTargets = Object.freeze([])

/** where `text` stands in `flat` as a whole: not as the middle of a longer word */
function occurrences(flat: string, text: string): number[] {
  const out: number[] = []
  const head = LETTER.test(text[0])
  const tail = LETTER.test(text[text.length - 1])
  for (let at = flat.indexOf(text); at !== -1; at = flat.indexOf(text, at + 1)) {
    if (head && at > 0 && LETTER.test(flat[at - 1])) continue
    const end = at + text.length
    if (tail && end < flat.length && LETTER.test(flat[end])) continue
    out.push(at)
  }
  return out
}

/** the story's text, a line per paragraph, and where a position of the document is in it */
function storyFlat(doc: PmNode): { flat: string; at: (pos: number) => number | undefined } {
  const blocks: { pos: number; size: number; flat: number }[] = []
  let flat = ''
  doc.descendants((node, pos) => {
    if (!node.isTextblock) return true
    if (blocks.length > 0) flat += '\n'
    blocks.push({ pos: pos + 1, size: node.content.size, flat: flat.length })
    node.forEach((child) => {
      flat += child.isText ? child.text : HOLE.repeat(child.nodeSize)
    })
    return false
  })
  const at = (pos: number) => {
    let lo = 0
    let hi = blocks.length - 1
    while (lo <= hi) {
      const mid = (lo + hi) >> 1
      const block = blocks[mid]
      if (pos < block.pos) hi = mid - 1
      else if (pos > block.pos + block.size) lo = mid + 1
      else return block.flat + pos - block.pos
    }
    return undefined
  }
  return { flat, at }
}

/** what to look for in a copy of the story so that `ranges` get their lines; read once per story content */
export function copyTargets(doc: PmNode, ranges: readonly StoryRange[]): CopyTargets {
  if (ranges.length === 0) return NONE
  const { flat, at } = storyFlat(doc)
  const starts = new Map<string, number[]>()
  for (const range of ranges) {
    const from = at(range.from)
    const to = at(range.to)
    if (from === undefined || to === undefined || to <= from) continue
    const text = flat.slice(from, to)
    if (text.includes('\n') || text.includes(HOLE)) continue
    const list = starts.get(text)
    if (list) list.push(from)
    else starts.set(text, [from])
  }
  const out: CopyTarget[] = []
  for (const [text, list] of starts) {
    const all = occurrences(flat, text)
    const picks = list.map((from) => all.indexOf(from)).filter((i) => i !== -1)
    if (picks.length > 0) out.push({ text, total: all.length, picks })
  }
  return out.length > 0 ? out : NONE
}

type Piece = { node: Text; at: number }

/** the copy's text, a line per block of it, and the text nodes it is made of */
function copyFlat(root: HTMLElement, blocks: string): { flat: string; pieces: Piece[] } {
  const pieces: Piece[] = []
  let flat = ''
  let block: Element | null | undefined
  const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT)
  for (let node = walker.nextNode(); node; node = walker.nextNode()) {
    if (node.nodeType !== Node.TEXT_NODE) {
      if ((node as Element).tagName === 'IMG') flat += HOLE
      continue
    }
    const own = node.parentElement?.closest(blocks) ?? null
    if (own !== block) {
      if (pieces.length > 0) flat += '\n'
      block = own
    }
    pieces.push({ node: node as Text, at: flat.length })
    flat += (node as Text).data
  }
  return { flat, pieces }
}

/** the text node holding offset `at` of the flat text; an end sits in the node the text ends in */
function pieceAt(pieces: Piece[], at: number, end: boolean): Piece | undefined {
  const want = end ? at - 1 : at
  let lo = 0
  let hi = pieces.length - 1
  while (lo <= hi) {
    const mid = (lo + hi) >> 1
    const piece = pieces[mid]
    if (want < piece.at) hi = mid - 1
    else if (want >= piece.at + piece.node.data.length) lo = mid + 1
    else return piece
  }
  return undefined
}

/** a line on a copy; the boundaries it was given tell whether the copy's text was put there again since */
type Drawn = { range: Range; sn: Node; so: number; en: Node; eo: number }
/** `text`: what a copy that got no line read as, to tell when it reads otherwise */
type Entry = { targets: CopyTargets; drawn: Drawn[]; text?: string }

const intact = (d: Drawn): boolean =>
  d.range.startContainer === d.sn &&
  d.range.startOffset === d.so &&
  d.range.endContainer === d.en &&
  d.range.endOffset === d.eo

/**
 * Keeps one named highlight on the copies it is given. A copy that still has the same targets
 * and whose lines still sit on its text costs a comparison; one that was rebuilt is read once.
 */
export function storyCopyPainter(highlightName: string, blocks: string = COPY_BLOCKS) {
  let entries = new Map<HTMLElement, Entry>()

  const drop = (entry: Entry) => {
    const highlight = pageHighlight(highlightName)
    for (const d of entry.drawn) highlight?.delete(d.range)
  }

  const draw = (el: HTMLElement, targets: CopyTargets, highlight: Set<AbstractRange>): Drawn[] => {
    const { flat, pieces } = copyFlat(el, blocks)
    const drawn: Drawn[] = []
    for (const target of targets) {
      const found = occurrences(flat, target.text)
      // the copy shows the story's text in another order or leaves some out: only a text flagged everywhere is safe
      const picks =
        found.length === target.total
          ? target.picks
          : target.picks.length === target.total
            ? found.map((_, i) => i)
            : []
      for (const pick of picks) {
        if (drawn.length >= MOST_PER_COPY) return drawn
        const from = found[pick]
        const start = pieceAt(pieces, from, false)
        const end = pieceAt(pieces, from + target.text.length, true)
        if (!start || !end) continue
        const range = document.createRange()
        range.setStart(start.node, from - start.at)
        range.setEnd(end.node, from + target.text.length - end.at)
        highlight.add(range)
        drawn.push({
          range,
          sn: range.startContainer,
          so: range.startOffset,
          en: range.endContainer,
          eo: range.endOffset,
        })
      }
    }
    return drawn
  }

  return {
    /** after this the lines stand on exactly these copies */
    paint(copies: readonly StoryCopy[]): void {
      const highlight = pageHighlight(highlightName)
      if (!highlight) return
      const next = new Map<HTMLElement, Entry>()
      for (const { el, targets } of copies) {
        if (targets.length === 0 || next.has(el)) continue
        const had = entries.get(el)
        const stands =
          had?.targets === targets &&
          (had.drawn.length > 0 ? had.drawn.every(intact) : had.text === el.textContent)
        if (had && stands) {
          entries.delete(el)
          next.set(el, had)
        } else {
          const drawn = draw(el, targets, highlight)
          next.set(
            el,
            drawn.length > 0 ? { targets, drawn } : { targets, drawn, text: el.textContent ?? '' },
          )
        }
      }
      for (const entry of entries.values()) drop(entry)
      entries = next
    },
    clear(): void {
      for (const entry of entries.values()) drop(entry)
      entries = new Map()
    },
    /** how many copies carry lines */
    count: (): number => entries.size,
  }
}

const rebuiltListeners = new Set<() => void>()

/** a pagination pass put the page strips on the page again */
export function storyCopiesRebuilt(): void {
  for (const fn of rebuiltListeners) fn()
}

export function onStoryCopiesRebuilt(fn: () => void): () => void {
  rebuiltListeners.add(fn)
  return () => {
    rebuiltListeners.delete(fn)
  }
}
