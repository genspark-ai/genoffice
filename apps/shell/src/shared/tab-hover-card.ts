/**
 * The card a tab shows once the pointer has rested on it: the file's whole
 * name, and nothing else unless another open tab has the same name — then the
 * folder that tells the two apart (shared/tab-names.ts). With the strip
 * narrowed to two characters or to icons, the name is nowhere else to be read.
 * Every document tab has a card, whether or not its name is cut.
 *
 * The strip's page cannot draw it — the editors are views painted over
 * everything below the strip — so the main process shows it in a small window
 * of its own (main/tab-hover-card.ts). What the two sides and the card's page
 * agree on is here, free of Electron and the DOM so it can be unit-tested.
 */
import type { Rect } from './tab-drag-geometry'

/** how long the pointer rests on a tab before its card appears */
export const HOVER_CARD_DELAY_MS = 500
/** on a tab that is its icon alone the card is the only name there is: it comes sooner */
export const HOVER_CARD_ICON_DELAY_MS = 200
/** leaving a tab takes the card down after this long: time to cross the gap to the next tab */
export const HOVER_CARD_LEAVE_MS = 120
/** space between the strip's lower edge and the card */
export const HOVER_CARD_GAP = 4
/** the card keeps this far from the window's side edges */
export const HOVER_CARD_EDGE = 8
/** the name takes at most this many lines; a longer one is cut in the middle */
export const HOVER_CARD_NAME_LINES = 3
/** a name cut in the middle keeps its extension and this many characters ahead of it */
const NAME_TAIL = 6
/** an extension longer than this is part of the name, not an extension */
const EXTENSION_MAX = 10

/** the strip asking for a tab's card */
export interface HoverCardRequest {
  id: string
  /** the tab's left and right edges, in the window's CSS px */
  left: number
  right: number
}

/** what the card says */
export interface HoverCardContent {
  title: string
  /** the folder that tells this file from an open namesake; absent for a name of its own */
  folder?: string
  /** the interface language, as an HTML lang tag */
  lang?: string
}

/** what the card's page answers once it has laid the content out */
export interface HoverCardSize {
  /** the whole page: the card and the room its shadow needs */
  width: number
  height: number
  /** from the page's edges in to the card's own */
  insetLeft: number
  insetTop: number
  insetRight: number
}

const finite = (value: unknown): value is number =>
  typeof value === 'number' && Number.isFinite(value)

/** The request as the strip sent it, or null for anything else (including "take it down"). */
export function parseHoverCardRequest(payload: unknown): HoverCardRequest | null {
  if (!payload || typeof payload !== 'object') return null
  const { id, left, right } = payload as Record<string, unknown>
  if (typeof id !== 'string' || !id || !finite(left) || !finite(right) || right < left) return null
  return { id, left, right }
}

/** The page's answer, or null when it is not a usable size. */
export function parseHoverCardSize(answer: unknown): HoverCardSize | null {
  if (!answer || typeof answer !== 'object') return null
  const { width, height, insetLeft, insetTop, insetRight } = answer as Record<string, unknown>
  if (!finite(width) || !finite(height) || width <= 0 || height <= 0) return null
  if (!finite(insetLeft) || !finite(insetTop) || !finite(insetRight)) return null
  if (insetLeft < 0 || insetTop < 0 || insetRight < 0 || insetLeft + insetRight >= width)
    return null
  return { width, height, insetLeft, insetTop, insetRight }
}

const graphemes = (text: string): string[] =>
  Array.from(
    new Intl.Segmenter(undefined, { granularity: 'grapheme' }).segment(text),
    (piece) => piece.segment,
  )

/**
 * The end of a name that a cut in the middle must keep: the extension and the
 * few characters ahead of it, where versions and dates tend to be ("…v3.docx",
 * "…(final).pdf").
 */
export function cardNameTail(name: string): string {
  const dot = name.lastIndexOf('.')
  const extension =
    dot > 0 && name.length - dot - 1 <= EXTENSION_MAX && !/\s/.test(name.slice(dot))
      ? name.slice(dot)
      : ''
  const stem = graphemes(name.slice(0, name.length - extension.length))
  return stem.slice(-NAME_TAIL).join('') + extension
}

/**
 * The name as the card shows it: whole when it fits, otherwise cut in the
 * middle — as much of the start as fits, "…", and the end with the extension.
 *
 * @param fits whether a text fits the card's lines (the page lays it out to see)
 */
export function fitCardName(name: string, fits: (text: string) => boolean): string {
  if (fits(name)) return name
  const tail = cardNameTail(name)
  const head = graphemes(name.slice(0, name.length - tail.length))
  const cut = (count: number): string => `${head.slice(0, count).join('').trimEnd()}…${tail}`
  // the longest start that still fits; one character at the least
  let low = 1
  let high = Math.max(1, head.length - 1)
  while (low < high) {
    const middle = Math.ceil((low + high) / 2)
    if (fits(cut(middle))) low = middle
    else high = middle - 1
  }
  return cut(low)
}

/**
 * Where the card's window goes, in screen coordinates: the card's own left edge
 * under the tab's, just below the strip, and pulled back inside the window when
 * the tab is near its right edge.
 *
 * @param content     the shell window's content rectangle on screen
 * @param stripHeight the strip's rendered height (it follows the interface scale)
 */
export function hoverCardBounds(
  content: Rect,
  stripHeight: number,
  anchor: Pick<HoverCardRequest, 'left' | 'right'>,
  size: HoverCardSize,
): Rect {
  const cardWidth = size.width - size.insetLeft - size.insetRight
  const first = content.x + HOVER_CARD_EDGE
  const last = content.x + content.width - HOVER_CARD_EDGE - cardWidth
  // a card wider than the window starts at its left edge rather than off it
  const cardX = Math.max(first, Math.min(content.x + anchor.left, last))
  return {
    x: Math.round(cardX - size.insetLeft),
    y: Math.round(content.y + stripHeight + HOVER_CARD_GAP - size.insetTop),
    width: Math.ceil(size.width),
    height: Math.ceil(size.height),
  }
}
