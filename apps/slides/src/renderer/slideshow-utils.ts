/**
 * Pure logic for slide shows: playback sequence computation + rehearsal timing accumulation.
 * Extracted from SlideShowView for unit testing (no React/DOM dependency).
 */

/** Custom show: subset of slides in user-specified order (original indexes). App persists it per document to localStorage. */
export interface CustomShow {
  id: string
  name: string
  slideIndices: number[]
}

export interface StoredShow {
  id: number
  name: string
  slideIndexes: number[]
}

export function fromStoredShows(stored: readonly StoredShow[]): CustomShow[] {
  return stored.map((s) => ({ id: String(s.id), name: s.name, slideIndices: [...s.slideIndexes] }))
}

/**
 * The shows as the file lists them: a show the file already has keeps its
 * number, one made in the dialog takes the next free one, and a blanked name
 * gets `fallbackName`.
 */
export function toStoredShows(
  shows: readonly CustomShow[],
  slideCount: number,
  fallbackName: (n: number) => string,
): StoredShow[] {
  const numbered = (id: string) => /^\d+$/.test(id)
  const taken = new Set(shows.filter((s) => numbered(s.id)).map((s) => Number(s.id)))
  let next = 0
  const stored = shows.map((show, i) => {
    let id = Number(show.id)
    if (!numbered(show.id)) {
      while (taken.has(next)) next++
      id = next
      taken.add(id)
    }
    return {
      id,
      name: show.name.trim() || fallbackName(i + 1),
      slideIndexes: show.slideIndices.filter(
        (index) => Number.isInteger(index) && index >= 0 && index < slideCount,
      ),
    }
  })
  // a show with no slides is not kept
  return stored.filter((show) => show.slideIndexes.length > 0)
}

/**
 * Compute the playback sequence (array of original indexes).
 * - Default: all slides in order, skipping hidden ones (starting from a hidden slide still plays it)
 * - Non-empty customOrder: play in its order (out-of-range slides filtered; hidden slides still skipped, except the start slide)
 * - Fallback: when the result is empty, play the start slide; an out-of-range start yields []
 */
export function computePlayOrder(
  slides: ReadonlyArray<{ hidden?: boolean }>,
  startAt: number,
  customOrder?: readonly number[],
  revealed?: ReadonlySet<number>,
): number[] {
  // A stale startAt (e.g. after slide deletions) must not emit an
  // out-of-range slide: nothing is playable from an invalid start.
  if (!Number.isInteger(startAt) || startAt < 0 || startAt >= slides.length) return []
  const playable = (i: number) =>
    slides[i] != null && (!slides[i]!.hidden || i === startAt || !!revealed?.has(i))
  const o =
    customOrder && customOrder.length > 0
      ? customOrder.filter(playable)
      : slides.map((_, i) => i).filter(playable)
  return o.length > 0 ? [...o] : [startAt]
}

/** H in a show: the slide right after `current` in the show's sequence, when it is hidden and not played yet */
export function hiddenSlideAfter(
  slides: ReadonlyArray<{ hidden?: boolean }>,
  current: number,
  order: readonly number[],
  customOrder?: readonly number[],
): number | null {
  const seq = customOrder && customOrder.length > 0 ? customOrder : slides.map((_, i) => i)
  const at = seq.indexOf(current)
  const next = at < 0 ? undefined : seq[at + 1]
  return next != null && slides[next]?.hidden && !order.includes(next) ? next : null
}

/**
 * Where a show starts under Set Up Show's slide range or custom show, and the
 * slides it plays. "From Current Slide" outside them plays the whole deck from there.
 */
export function showStart(
  slides: ReadonlyArray<{ hidden?: boolean }>,
  current: number,
  fromStart: boolean,
  range: { start: number; end: number } | null | undefined,
  customShow?: readonly number[],
): { startAt: number; customOrder?: number[] } {
  const shown = customShow?.filter((i) => i >= 0 && i < slides.length) ?? []
  if (shown.length > 0) {
    if (!fromStart) {
      return shown.includes(current)
        ? { startAt: current, customOrder: shown }
        : { startAt: current }
    }
    return { startAt: shown.find((i) => !slides[i]!.hidden) ?? shown[0]!, customOrder: shown }
  }
  const first = Math.max(0, range ? range.start - 1 : 0)
  const last = Math.min(slides.length - 1, range ? range.end - 1 : slides.length - 1)
  const inRange: number[] = []
  for (let i = first; i <= last; i++) inRange.push(i)
  const covers = inRange.length === slides.length
  if (!fromStart) {
    return range && !covers && inRange.includes(current)
      ? { startAt: current, customOrder: inRange }
      : { startAt: current }
  }
  // the first unhidden slide; when all are hidden, the first one
  const startAt = inRange.find((i) => !slides[i]!.hidden) ?? inRange[0] ?? 0
  return range && !covers && inRange.length > 0 ? { startAt, customOrder: inRange } : { startAt }
}

/** The slides a show is playing: where it began and, for a custom show or a range, which ones */
export interface ShowSeq {
  startAt: number
  customOrder?: readonly number[]
}

/** The sequence left for a custom show an action linked to, kept to come back to */
export interface ShowFrame {
  seq: ShowSeq
  /** where the link was: the play-order position and the slide there */
  pos: number
  slide: number
  /** Last Slide Viewed history at the link, as slides: positions shift when H reveals a slide */
  visited: number[]
  /** Show and return: the end of the custom show comes back here */
  back: boolean
}

/** The sequence a link to a custom show plays, from its first slide; null when it has no slide left. */
export function customShowSeq(
  slides: ReadonlyArray<{ hidden?: boolean }>,
  show: readonly number[] | undefined,
): ShowSeq | null {
  const shown = show?.filter((i) => Number.isInteger(i) && i >= 0 && i < slides.length) ?? []
  if (shown.length === 0) return null
  return { startAt: shown.find((i) => !slides[i]!.hidden) ?? shown[0]!, customOrder: shown }
}

/** What the show is playing, over the sequences it left for linked custom shows (innermost last) */
export interface ShowSeqState {
  seq: ShowSeq
  frames: ShowFrame[]
  /** on a hand-over to another view: the hidden slides H brought into the show */
  revealed?: readonly number[]
}

/**
 * The sequence a view starts with: the one handed over by the view that was playing,
 * from the slide it was on, else the show's own.
 */
export function resumeShowSeq(
  resumed: ShowSeqState | undefined,
  startAt: number,
  customOrder: readonly number[] | undefined,
): ShowSeqState {
  return resumed
    ? { seq: { ...resumed.seq, startAt }, frames: resumed.frames }
    : { seq: { startAt, customOrder }, frames: [] }
}

/** Into a custom show from a link at `pos`; null when the show is gone or has no slide left. */
export function enterCustomShow(
  state: ShowSeqState,
  slides: ReadonlyArray<{ hidden?: boolean }>,
  show: readonly number[] | undefined,
  from: Omit<ShowFrame, 'seq'>,
): ShowSeqState | null {
  const seq = customShowSeq(slides, show)
  if (!seq) return null
  // a link that leads back into its own show over and over does not grow without end
  return { seq, frames: [...state.frames.slice(-49), { ...from, seq: state.seq }] }
}

/** Out of the linked custom show, back to the sequence it was entered from. */
export function leaveCustomShow(
  state: ShowSeqState,
): { state: ShowSeqState; frame: ShowFrame } | null {
  const frame = state.frames[state.frames.length - 1]
  return frame ? { state: { seq: frame.seq, frames: state.frames.slice(0, -1) }, frame } : null
}

/** Where a kept frame's slide sits in the order its sequence plays now (a revealed hidden slide shifts it). */
export function framePos(
  order: readonly number[],
  frame: Pick<ShowFrame, 'pos' | 'slide'>,
): number {
  return order[frame.pos] === frame.slide ? frame.pos : Math.max(0, order.indexOf(frame.slide))
}

/** A kept frame's Last Slide Viewed history as positions in the order its sequence plays now. */
export function frameVisited(
  order: readonly number[],
  frame: Pick<ShowFrame, 'visited'>,
): number[] {
  return frame.visited.map((slide) => order.indexOf(slide)).filter((p) => p >= 0)
}

/**
 * Where the show goes past position `pos`: the next slide, back to the first
 * when looping (`restart` when that is the slide already shown), or the end.
 */
export function showStepAfter(
  pos: number,
  count: number,
  loop: boolean,
): { pos: number; restart: boolean } | null {
  if (pos < count - 1) return { pos: pos + 1, restart: false }
  return loop ? { pos: 0, restart: pos === 0 } : null
}

/** The wait before a timed slide moves on; none while the transition into it is still playing. */
export function showAdvanceDelay(advanceMs: number | null, entering: boolean): number | null {
  return entering ? null : advanceMs
}

/** Presenter View loops as the full-screen show does: a kiosk show always, whatever the file's loop flag. */
export function presenterLoops(
  setup: { type?: 'speaker' | 'window' | 'kiosk'; loop?: boolean } | null | undefined,
): boolean {
  return showTypeRules(setup, true).loop
}

/** The slide the presenter's Next preview shows: a looping show comes round to its first slide. */
export function nextPreviewPos(
  pos: number,
  count: number,
  loop: boolean,
  ended: boolean,
): number | null {
  return ended ? null : (showStepAfter(pos, count, loop)?.pos ?? null)
}

/** "Show without animation" still plays a slide's media: its narration and its videos. */
export function showAnimations<A extends { effect: string }>(
  anims: readonly A[],
  setup: { showAnimation: boolean } | null | undefined,
): A[] {
  return setup?.showAnimation === false
    ? anims.filter((a) => a.effect.startsWith('media'))
    : [...anims]
}

/**
 * How the show type in Set Up Show runs. A recording or a rehearsal (plain =
 * false) is always the speaker's full-screen show.
 */
export function showTypeRules(
  setup: { type?: 'speaker' | 'window' | 'kiosk'; loop?: boolean } | null | undefined,
  plain: boolean,
): { kiosk: boolean; windowed: boolean; loop: boolean } {
  const kiosk = plain && setup?.type === 'kiosk'
  return {
    kiosk,
    windowed: plain && setup?.type === 'window',
    loop: plain && (!!setup?.loop || kiosk),
  }
}

/**
 * Whether the show's right-click menu has Use Presenter View, as PowerPoint's: in a
 * full-screen show, the calling presentation's or a linked one's, also inside a custom
 * show a link led to; not in a window. A kiosk opens no menu; a rehearsal and a recording
 * here have no Presenter View to go to.
 */
export function showOffersPresenterView(show: {
  windowed: boolean
  kiosk: boolean
  recordMode?: boolean
  rehearseMode?: boolean
}): boolean {
  return !show.windowed && !show.kiosk && !show.recordMode && !show.rehearseMode
}

/**
 * What entering a slide does to the transition sound: a slide come to by
 * moving on plays its own or stops the one playing; a slide gone back or
 * jumped to shows without its transition, and leaves the sound as it is.
 */
export function transitionSoundAction(
  sound: { kind: 'none' | 'stop' | 'file' } | undefined,
  entered: 'fresh' | 'all',
): 'play' | 'stop' | 'keep' {
  if (!sound || sound.kind === 'none' || entered !== 'fresh') return 'keep'
  return sound.kind === 'file' ? 'play' : 'stop'
}

/** A kiosk show answers Esc alone: no key or click moves it on. */
export function kioskTakesKey(action: string): boolean {
  return action === 'exit'
}

/**
 * The one click a kiosk show takes: on the end screen of a presentation it linked to,
 * which stays up until that click goes back to the link's slide.
 */
export function kioskTakesClick(linkedDeck: boolean, ended: boolean): boolean {
  return linkedDeck && ended
}

// ── Rehearsal timing ─────────────────────────────────────────────────────────────

/** Rehearsal timing state: perPageMs accumulates dwell milliseconds by original slide index. */
export interface RehearseTiming {
  perPageMs: number[]
  /** Slide currently dwelt on (original index; -1 = finished) */
  currentIndex: number
  /** Timestamp of entering the current slide (ms) */
  enteredAt: number
  /** The transition into the current slide is still playing: none of its time counts yet */
  entering?: boolean
}

/** Start rehearsal: begin timing from startIndex. */
export function startRehearse(slideCount: number, startIndex: number, now: number): RehearseTiming {
  return {
    perPageMs: new Array(Math.max(0, slideCount)).fill(0),
    currentIndex: startIndex,
    enteredAt: now,
  }
}

/** Page turn: accumulate the current slide's dwell into perPageMs, then switch to nextIndex and restart timing (revisiting a slide keeps accumulating). */
export function switchRehearsePage(
  t: RehearseTiming,
  nextIndex: number,
  now: number,
  entering = false,
): RehearseTiming {
  const perPageMs = t.perPageMs.slice()
  if (t.currentIndex >= 0 && t.currentIndex < perPageMs.length) {
    // 1 ms keeps a slide left mid-transition a visited one
    perPageMs[t.currentIndex]! += t.entering ? 1 : Math.max(0, now - t.enteredAt)
  }
  return { perPageMs, currentIndex: nextIndex, enteredAt: now, entering }
}

/** The transition into the slide has ended: its time is counted from here, as a timed show plays it back. */
export function rehearseAfterTransition(t: RehearseTiming, now: number): RehearseTiming {
  return t.entering ? { ...t, enteredAt: now, entering: false } : t
}

/** End rehearsal: accumulate the last slide's dwell, then convert to seconds per slide (rounded; visited slides count at least 1 second). */
export function finishRehearse(t: RehearseTiming, now: number): number[] {
  const final = switchRehearsePage(t, -1, now)
  return final.perPageMs.map((ms) => (ms > 0 ? Math.max(1, Math.round(ms / 1000)) : 0))
}

/** m:ss clock display (rehearsal timer bar / save confirmation dialog). */
export function formatClock(ms: number): string {
  const sec = Math.max(0, Math.floor(ms / 1000))
  return `${Math.floor(sec / 60)}:${String(sec % 60).padStart(2, '0')}`
}

/**
 * What a click on the slide does. With "On Mouse Click" off it still plays the slide's click
 * animations, a last one playing included, but never turns the page.
 */
export function showClickAction(
  advanceOnClick: boolean | undefined,
  ended: boolean,
): 'next' | 'steps' {
  return advanceOnClick === false && !ended ? 'steps' : 'next'
}
