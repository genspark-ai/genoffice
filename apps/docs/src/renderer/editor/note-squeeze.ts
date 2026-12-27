import type { NoteSqueeze, PageNoteItem } from '../pagination-types'
import { isShrinkCandidate, measureLineShrinks, textTokens, type Token } from './justify-shrink'

/**
 * The justified lines of a note squeeze their spaces like the body's (justify-shrink), but
 * a note entry is drawn without an editor: the hidden row that measures its height decides
 * once, and every place that draws the entry repeats the result.
 */

/** one run's text cut around its squeezed spaces; null = it holds none */
export function squeezedPieces(
  text: string,
  /** where the run starts in its paragraph's text */
  start: number,
  squeezes: readonly NoteSqueeze[] | undefined,
): Array<{ text: string; px?: number }> | null {
  const own = squeezes?.filter((s) => s.from < start + text.length && s.to > start)
  if (!own?.length) return null
  const out: Array<{ text: string; px?: number }> = []
  let at = 0
  for (const s of own) {
    const from = Math.max(s.from - start, 0)
    const to = Math.min(s.to - start, text.length)
    if (from > at) out.push({ text: text.slice(at, from) })
    out.push({ text: text.slice(from, to), px: s.px })
    at = to
  }
  if (at < text.length) out.push({ text: text.slice(at) })
  return out
}

/** the squeezes the lines of one drawn paragraph ask for */
function paragraphSqueezes(
  el: HTMLElement,
  runs: NonNullable<PageNoteItem['richParas']>[number],
): NoteSqueeze[] {
  const text = runs.map((run) => (run.refMark ? '' : run.text)).join('')
  const cs = getComputedStyle(el)
  if (cs.direction === 'rtl' || cs.textAlign !== 'justify') return []
  if (!isShrinkCandidate({ textContent: text })) return []

  // the number stands in the line without being part of the text
  const mark = Array.from(el.children).find((child) => child.tagName === 'SUP')
  const nodes: Array<{ node: Text; start: number }> = []
  const walker = document.createTreeWalker(el, NodeFilter.SHOW_TEXT)
  let length = 0
  let markAt = 0
  for (let node = walker.nextNode() as Text | null; node; node = walker.nextNode() as Text | null) {
    if (mark?.contains(node)) markAt = length
    else {
      nodes.push({ node, start: length })
      length += node.data.length
    }
  }
  if (length !== text.length || nodes.length === 0) return []

  const tokens: Token[] = []
  if (mark && markAt === 0) tokens.push({ kind: 'word', from: 0, to: 0, atom: true })
  for (const { node, start } of nodes) {
    if (mark && markAt > 0 && start === markAt)
      tokens.push({ kind: 'word', from: start, to: start, atom: true })
    tokens.push(...textTokens(node.data, start))
  }

  const domAt = (pos: number) => {
    let at = nodes[0]
    for (const n of nodes) if (n.start <= pos) at = n
    return { node: at.node, offset: Math.min(pos - at.start, at.node.data.length) }
  }
  const atomRect = () => mark?.getBoundingClientRect() ?? null
  return measureLineShrinks(el, tokens, { domAt, atomRect }, { shrink: true }).map((s) => ({
    from: s.from,
    to: s.to,
    px: s.perChar,
  }))
}

/** passes a note may take: squeezing a line moves the words of the lines below it */
const ROUNDS = 10

/**
 * Draws a note entry again until its lines ask for no other squeezes; undefined = none.
 * The result is always what was drawn last, so the row the caller measures is the row
 * every renderer draws, also when the rounds run out before the lines settle.
 */
export function settleNoteSqueezes(
  paragraphs: ReadonlyArray<{ runs: NonNullable<PageNoteItem['richParas']>[number] }>,
  /** draws the entry with these squeezes and returns its paragraph elements */
  draw: (squeezes: NoteSqueeze[][] | undefined) => ArrayLike<HTMLElement>,
): NoteSqueeze[][] | undefined {
  let squeezes: NoteSqueeze[][] | undefined
  let sig = ''
  for (let round = 1; ; round++) {
    const els = draw(squeezes)
    const next = paragraphs.map(({ runs }, i) => (els[i] ? paragraphSqueezes(els[i], runs) : []))
    const nextSig = next.some((list) => list.length > 0) ? JSON.stringify(next) : ''
    if (nextSig === sig || round === ROUNDS) return squeezes
    sig = nextSig
    squeezes = nextSig ? next : undefined
  }
}
