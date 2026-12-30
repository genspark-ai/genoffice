/**
 * How an AI panel's conversation scrolls.
 *
 * A newly sent query glides to the top of the stream and rests there, with
 * blank room under it for the reply. The room shrinks by exactly what the
 * reply grows, so nothing moves until the reply fills the panel; from then on
 * the stream follows its bottom edge, unless the reader has scrolled away.
 *
 * The scroller is the element holding the messages; a query is a
 * `.ai-msg-user` in it that is not `.ai-msg-historic`.
 */
import {
  useCallback,
  useEffect,
  useLayoutEffect,
  useRef,
  type DependencyList,
  type MutableRefObject,
  type RefObject,
} from 'react'

const SENT_QUERY = '.ai-msg-user:not(.ai-msg-historic)'
/** closer to the bottom than this counts as following the stream */
const FOLLOW_WITHIN_PX = 48
/** the query stays put for a beat, so it is seen where it was typed, then glides */
const GLIDE_DELAY_MS = 50
const GLIDE_MS = 280

/**
 * Blank room to leave under the newest turn so its query can rest at the top:
 * what the turn (query to last block) is short of filling the scroller, less
 * the gap kept above the query (`lead`) and the scroller's bottom padding.
 * With earlier turns above (`scrolled`) it rounds up, so the
 * resting place stays in reach; a conversation's first turn rounds down, so
 * the room never makes a stream that fits start to scroll.
 */
export function streamTailRoom(
  viewport: number,
  lead: number,
  padBottom: number,
  turnHeight: number,
  scrolled: boolean,
): number {
  const room = viewport - lead - padBottom - turnHeight
  return Math.max(0, scrolled ? Math.ceil(room) : Math.floor(room))
}

/** The end of the list of sent queries: how many, the newest, and the text of the newest two. */
export interface QueryTail {
  count: number
  last: unknown
  lastText?: string
  /** text of the query before the newest; null when there is none */
  prevText?: string | null
}

/**
 * A send adds exactly one query to the end; a loaded or switched conversation
 * does not. A transcript kept to a fixed length drops its oldest entries as it
 * takes the new one, so the count may not rise (and, where entries are drawn
 * by position, the newest query may sit in the element the last one had):
 * there a send shows as the query that was newest now standing right before
 * a newest one that reads differently. A query sent twice running is let go
 * unseen there (the stream then simply follows its bottom edge): the same
 * queries redrawn under a streaming reply look no different, and taking those
 * for a send would pull the reader back to the query.
 */
export function isNewQuery(before: QueryTail, now: QueryTail): boolean {
  if (now.last === null) return false
  if (now.last !== before.last && now.count === before.count + 1) return true
  return (
    before.count > 0 &&
    now.count <= before.count &&
    before.lastText !== undefined &&
    now.prevText != null &&
    now.prevText === before.lastText &&
    now.lastText !== before.lastText
  )
}

/** Where the glide is after `elapsed` ms: cubic ease-out from `from` to `to`. */
export function glidePosition(from: number, to: number, elapsed: number): number {
  const p = Math.min(1, Math.max(0, elapsed / GLIDE_MS))
  return from + (to - from) * (1 - Math.pow(1 - p, 3))
}

/**
 * Where `query` rests: the scroll position, and the gap (`lead`) kept above
 * it. A conversation's first query keeps the scroller's top padding. A later
 * one rests one block gap down, so the block before it ends exactly at the
 * top edge and none of it shows.
 */
function restingPlace(el: HTMLElement, query: HTMLElement): { top: number; lead: number } {
  const padTop = parseFloat(getComputedStyle(el).paddingTop) || 0
  let block: Element = query
  while (block.parentElement && block.parentElement !== el) block = block.parentElement
  const queryTop = query.getBoundingClientRect().top
  const before = block.previousElementSibling
  const lead = before
    ? Math.min(padTop, Math.max(0, queryTop - before.getBoundingClientRect().bottom))
    : padTop
  const offset = queryTop - el.getBoundingClientRect().top - el.clientTop + el.scrollTop
  return { top: Math.max(0, offset - lead), lead }
}

interface StreamScrollState {
  scroller: HTMLElement | null
  /** false until the first look at the scroller: what is already there was not just sent */
  seen: boolean
  count: number
  last: HTMLElement | null
  lastText: string
  /** the query resting at the top, while it is still the newest one */
  pinned: HTMLElement | null
  /** its text: a transcript that drops old entries may redraw it in another element */
  pinnedText: string
  /** the scroller's own bottom padding, read while no room is added to it */
  padBottom: number
  room: number
  gliding: boolean
  timer: number
  frame: number
  /** what the resize observer watches, to re-observe only when it changes */
  watchedFrom: Element | null
  watchedCount: number
}

/**
 * Drives the scroller in `scrollerRef`; `deps` are what the conversation is
 * drawn from. `followRef` holds whether the stream follows its bottom edge:
 * the panel sets it when it sends, this hook keeps it while the reader
 * scrolls. Returns the scroller's `onScroll` handler.
 */
export function useAiStreamScroll(
  scrollerRef: RefObject<HTMLElement | null>,
  followRef: MutableRefObject<boolean>,
  deps: DependencyList,
): () => void {
  const state = useRef<StreamScrollState>({
    scroller: null,
    seen: false,
    count: 0,
    last: null,
    lastText: '',
    pinned: null,
    pinnedText: '',
    padBottom: 0,
    room: 0,
    gliding: false,
    timer: 0,
    frame: 0,
    watchedFrom: null,
    watchedCount: 0,
  }).current
  const observerRef = useRef<ResizeObserver | null>(null)

  /** size the blank room under the pinned query's turn */
  const syncRoom = useCallback(() => {
    const el = state.scroller
    if (!el) return
    let room = 0
    let scrollTop: number | null = null
    const query = state.pinned
    const lastBlock = el.lastElementChild
    if (query?.isConnected && lastBlock && el.clientHeight > 0) {
      if (state.room === 0) {
        state.padBottom = parseFloat(getComputedStyle(el).paddingBottom) || 0
      }
      // The room is padding, and padding does not shrink: when what is below the
      // scroller grows (a question card in the composer's place), the old room
      // would hold the scroller open and push that card out of the window. With
      // nothing but padding left, take the room out to see the height there really is.
      const padTop = parseFloat(getComputedStyle(el).paddingTop) || 0
      if (state.room > 0 && el.clientHeight <= padTop + state.padBottom + state.room + 1) {
        scrollTop = el.scrollTop
        el.style.paddingBottom = ''
        state.room = 0
      }
      const { top, lead } = restingPlace(el, query)
      const turnHeight =
        lastBlock.getBoundingClientRect().bottom - query.getBoundingClientRect().top
      room = streamTailRoom(el.clientHeight, lead, state.padBottom, turnHeight, top >= 1)
    }
    if (room === state.room) return
    state.room = room
    el.style.paddingBottom = room > 0 ? `${state.padBottom + room}px` : ''
    // measuring without the room may have clamped the scroll position
    if (scrollTop !== null) el.scrollTop = scrollTop
  }, [state])

  /** watch the scroller and the pinned turn's blocks: any of them resizing changes the room */
  const watchTurn = useCallback(() => {
    const el = state.scroller
    if (!el || typeof ResizeObserver === 'undefined') return
    let from: Element | null = state.pinned
    while (from && from.parentElement !== el) from = from.parentElement
    if (
      observerRef.current &&
      from === state.watchedFrom &&
      el.childElementCount === state.watchedCount
    ) {
      return
    }
    state.watchedFrom = from
    state.watchedCount = el.childElementCount
    const observer = (observerRef.current ??= new ResizeObserver(syncRoom))
    observer.disconnect()
    observer.observe(el)
    for (let block = from; block; block = block.nextElementSibling) observer.observe(block)
  }, [state, syncRoom])

  const stopGlide = useCallback(() => {
    window.clearTimeout(state.timer)
    cancelAnimationFrame(state.frame)
    state.gliding = false
  }, [state])

  /**
   * End the glide a frame after its last write. That write's scroll event is
   * delivered at the start of the next frame, ahead of the frame's callbacks;
   * with the flag already down it would be read as the reader scrolling away,
   * and a query resting far from the bottom would stop the reply being followed.
   */
  const settleGlide = useCallback(() => {
    state.frame = requestAnimationFrame(() => {
      state.gliding = false
    })
  }, [state])

  /** glide the newly sent query to its resting place */
  const glideToQuery = useCallback(
    (el: HTMLElement, query: HTMLElement) => {
      stopGlide()
      const from = el.scrollTop
      const to = Math.min(restingPlace(el, query).top, el.scrollHeight - el.clientHeight)
      if (Math.abs(to - from) < 1) return
      if (window.matchMedia?.('(prefers-reduced-motion: reduce)').matches) {
        state.gliding = true
        el.scrollTop = to
        settleGlide()
        return
      }
      state.gliding = true
      state.timer = window.setTimeout(() => {
        const start = performance.now()
        const step = (now: number): void => {
          const elapsed = now - start
          el.scrollTop = glidePosition(from, to, elapsed)
          if (elapsed < GLIDE_MS) state.frame = requestAnimationFrame(step)
          else settleGlide()
        }
        state.frame = requestAnimationFrame(step)
      }, GLIDE_DELAY_MS)
    },
    [state, stopGlide, settleGlide],
  )

  useLayoutEffect(() => {
    const el = scrollerRef.current
    if (el !== state.scroller) {
      // a new scroller element starts clean: no room, nothing pinned or seen
      stopGlide()
      observerRef.current?.disconnect()
      observerRef.current = null
      Object.assign(state, { scroller: el, seen: false, pinned: null, room: 0 })
    }
    if (!el) return
    const queries = el.querySelectorAll<HTMLElement>(SENT_QUERY)
    const last = queries[queries.length - 1] ?? null
    const now = {
      count: queries.length,
      last,
      lastText: last?.textContent ?? '',
      prevText: queries.length > 1 ? (queries[queries.length - 2]!.textContent ?? '') : null,
    }
    const sent = state.seen && isNewQuery(state, now)
    state.seen = true
    state.count = now.count
    state.last = now.last
    state.lastText = now.lastText
    if (sent) {
      state.pinned = now.last
      state.pinnedText = now.lastText
    } else if (state.pinned !== now.last) {
      // still the newest query, drawn in another element since the transcript dropped an entry
      state.pinned = state.pinned && last && now.lastText === state.pinnedText ? last : null
    }
    watchTurn()
    syncRoom()
    if (sent && now.last) {
      followRef.current = true
      glideToQuery(el, now.last)
    } else if (followRef.current && !state.gliding) {
      // while there is room under the turn, following means holding the query still
      el.scrollTop =
        state.room > 0 && state.pinned ? restingPlace(el, state.pinned).top : el.scrollHeight
    }
    // the caller's deps are the conversation; everything else here is stable
  }, deps)

  useEffect(
    () => () => {
      stopGlide()
      observerRef.current?.disconnect()
      observerRef.current = null
    },
    [stopGlide],
  )

  return useCallback(() => {
    const el = scrollerRef.current
    // the glide's own scrolling says nothing about where the reader wants to be
    if (!el || state.gliding) return
    followRef.current = el.scrollHeight - el.scrollTop - el.clientHeight < FOLLOW_WITHIN_PX
  }, [scrollerRef, followRef, state])
}
