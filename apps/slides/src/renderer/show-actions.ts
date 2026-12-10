import type { RenderSlide } from '@genoffice/pptx-render'
import type { AddInkToSlidesOp, ShowSetup } from '../shared/ipc'
import { mergeSlideUpdate } from '../shared/slide-update'
/**
 * Slide-show tab actions extracted from App.tsx: starting shows,
 * presenter view, custom shows, rehearsal timings, and hiding slides.
 * Functions take the ActionCtx built fresh per call.
 */
import type { ActionCtx, SlideShowState } from './action-context'
import {
  caretOffset,
  editCommitted,
  flushActiveEdit,
  hasOpenEdit,
  restoreCaret,
  restoreSmartArtCaret,
  smartArtItemEdit,
} from './active-edit'
import { recordedSlides } from './narration/encode'
import type { NarrationTake } from './narration/use-recording'
import {
  fromStoredShows,
  showStart,
  toStoredShows,
  type CustomShow,
  type ShowSeqState,
} from './slideshow-utils'
import { t } from './i18n/locale'
import { inkmlPart } from './ink'
import type { LinkedShow } from './linked-show'
import { editorStrokes, inkObjectsOf, type ShowInk } from './show-ink'

/** Instant black curtain under the upcoming show (body::after overlay): painted on the
 *  very next frame after the click, it hides the React mount + window-snap latency.
 *  SlideShowView lifts it once the show is revealed (and on unmount, for early exits). */
export function dropShowCurtain(): void {
  document.body.classList.add('show-curtain')
}
export function liftShowCurtain(): void {
  document.body.classList.remove('show-curtain')
}

/** A show is waiting for the deck's setup to be read: no second one starts meanwhile */
let awaitingSetup = false

/**
 * Starts the show `state` describes. With the deck's setup in hand that is at
 * once; right after a deck opened it waits for the read under way, and gives
 * up if another deck's read has replaced it or another mode started meanwhile.
 */
function beginShow<S extends SlideShowState>(
  ctx: ActionCtx,
  state: (setup: ShowSetup | null) => S,
  // the presenter view keeps its own state; every other show is the slide show's
  setSlideShow: (set: S | ((running: S | null) => S | null)) => void = ctx.setSlideShow as never,
): void {
  if (awaitingSetup) return
  dropShowCurtain()
  ctx.setEditing(null)
  ctx.setCtxMenu(null)
  if (ctx.showSetup) {
    setSlideShow(state(ctx.showSetup))
    return
  }
  const { showSetupLoadRef } = ctx
  const load = showSetupLoadRef.current
  awaitingSetup = true
  void Promise.resolve(load).then((setup) => {
    awaitingSetup = false
    if (showSetupLoadRef.current !== load) {
      liftShowCurtain()
      return
    }
    setSlideShow((running) => running ?? state(setup))
  })
}

/** A start is waiting for an open text edit to be committed: no second one starts meanwhile */
let awaitingEdit = false

/**
 * The text edit the running show was started from, in a shape, a table cell or a SmartArt
 * item: PowerPoint is back in it when the show ends
 */
type Resume = { sourceId: string; slide: number } & (
  | { caret?: number; cell?: { row: number; col: number } }
  | { item: number[]; picked: [number, number] }
)
let resume: Resume | null = null

/** The edit open now, as what `resumeEdit` goes back into */
function openEdit(ctx: ActionCtx): Resume | null {
  const slide = ctx.current
  if (ctx.editing) return { sourceId: ctx.editing.sourceId, slide, caret: caretOffset() }
  if (ctx.editingCell) {
    const { sourceId, row, col } = ctx.editingCell
    return { sourceId, slide, caret: caretOffset(), cell: { row, col } }
  }
  const item = smartArtItemEdit()
  return item ? { sourceId: item.sourceId, slide, item: item.path, picked: item.caret } : null
}

/** Back into the text edit the show was started from, when it ends on that slide and the object is still there. */
async function resumeEdit(
  ctx: ActionCtx,
  lastIndex: number,
  settled?: Promise<void>,
): Promise<void> {
  const from = resume
  resume = null
  if (!from || from.slide !== lastIndex) return
  await settled
  // the show's own state is cleared on a later render
  let now = ctx.latest()
  for (let i = 0; i < 20 && (now.slideShow || now.presenter); i++) {
    await new Promise((r) => setTimeout(r, 25))
    now = ctx.latest()
  }
  if (now.slideShow || now.presenter || now.current !== from.slide) return
  if (now.editing || now.editingCell) return
  const found = now.findNodeCtx(from.sourceId)
  if (!found) return
  if ('item' in from) {
    now.openSmartArtText(from.sourceId, from.item)
    return restoreSmartArtCaret(from.item, from.picked)
  }
  const { cell } = from
  if (cell) {
    const { node } = found
    const there =
      node.type === 'table' && node.cells.some((c) => c.row === cell.row && c.col === cell.col)
    if (!there) return
    now.setEditing(null)
    now.setEditingCell({ sourceId: from.sourceId, ...cell })
  } else now.startEdit(from.sourceId)
  if (from.caret !== undefined) await restoreCaret(from.caret)
}

/**
 * Runs `start` once the text being typed is on its slide: the show plays what
 * was typed, and the commit is its own undo step, as when the edit is left.
 */
function afterOpenEdit(ctx: ActionCtx, start: (ctx: ActionCtx) => void): void {
  if (awaitingEdit) return
  resume = null
  if (!hasOpenEdit(ctx)) return start(ctx)
  resume = openEdit(ctx)
  awaitingEdit = true
  void flushActiveEdit(ctx)
    .then(() => editCommitted(ctx))
    // a commit that fails does not hold the show back
    .catch(() => undefined)
    .then(() => {
      awaitingEdit = false
      // the slide the caller named stays the one to start from
      const now = { ...ctx.latest(), current: ctx.current }
      if (now.slides.length === 0 || now.slideShow || now.presenter) {
        // not this start's show: its end is not the way back into the edit
        resume = null
        return
      }
      start(now)
    })
}

export function startSlideShow(ctx: ActionCtx, fromStart: boolean): void {
  if (ctx.slides.length === 0 || ctx.slideShow || ctx.presenter) return
  afterOpenEdit(ctx, (ctx) => beginShow(ctx, showPlan(ctx, fromStart)))
}

/** Where a show starts and which slides it plays, by Set Up Show: its range or the custom show it names. */
function showPlan(
  ctx: ActionCtx,
  fromStart: boolean,
): (setup: ShowSetup | null) => { startAt: number; customOrder?: number[]; setup?: ShowSetup } {
  const { slides, current, customShows } = ctx
  return (setup) => {
    const named =
      setup?.customShow == null
        ? undefined
        : customShows.find((s) => s.id === String(setup.customShow))?.slideIndices
    return {
      ...showStart(slides, current, fromStart, setup?.range, named),
      ...(setup ? { setup } : {}),
    }
  }
}

export function exitSlideShow(ctx: ActionCtx, lastIndex: number, ink?: ShowInk): void {
  ctx.setSlideShow(null)
  ctx.setCurrent(lastIndex)
  void resumeEdit(ctx, lastIndex, ink && keepShowInk(ctx, ink))
}

/** The strokes of a show as what Keep writes: an ink object per tool for each slide drawn on; null when there are none. */
export function showInkOp(slides: readonly RenderSlide[], ink: ShowInk): AddInkToSlidesOp | null {
  const width = slides[0]?.widthPx
  if (!width) return null
  const drawn = Object.entries(ink).flatMap(([index, strokes]) => {
    const slide = slides[Number(index)]
    if (!slide) return []
    return inkObjectsOf(strokes).map((kept) => ({
      slideIndex: Number(index),
      ink: inkmlPart(
        editorStrokes(kept, slide.widthPx, slide.heightPx),
        kept.map((s) => s.at),
      ),
    }))
  })
  return drawn.length ? { fitWidthPx: width, slides: drawn } : null
}

/**
 * Keep at the end of a show: the strokes of each slide go onto it as ink
 * objects, the way PowerPoint stores them, all in one undo step.
 */
export async function keepShowInk(ctx: ActionCtx, ink: ShowInk): Promise<void> {
  const op = showInkOp(ctx.slides, ink)
  if (!op) return
  const updated = await window.slidesApi.addInkToSlides(op)
  if (!updated) return
  ctx.setSlides(updated)
  ctx.setDirty(true)
}

/**
 * Writes the Custom Shows dialog's list into the file when it differs from
 * what the file has: one undo step for everything done in the dialog.
 */
export async function commitCustomShows(
  ctx: ActionCtx,
  fileShows: { current: string },
): Promise<void> {
  const stored = toStoredShows(ctx.customShows, ctx.slides.length, (n) =>
    t('paneCsdDefaultName', { n }),
  )
  const json = JSON.stringify(stored)
  if (json === fileShows.current) {
    // a show left without slides was not stored: it leaves the list too
    if (stored.length !== ctx.customShows.length) ctx.setCustomShows(fromStoredShows(stored))
    return
  }
  if (!(await window.slidesApi.setCustomShows(stored))) return
  fileShows.current = json
  ctx.setCustomShows(fromStoredShows(stored))
  ctx.setDirty(true)
  // shows made before they were kept in the file lived here
  if (ctx.path) localStorage.removeItem(`ai-slides-custom-shows:${ctx.path}`)
  // a removed show is no longer the one Set Up Show names
  void window.slidesApi.getShowSetup().then(ctx.setShowSetup)
}

/** Play a custom show: only its included slides (filtering out-of-range indexes stale after deletions) */
export function playCustomShow(ctx: ActionCtx, show: CustomShow): void {
  if (ctx.slideShow || ctx.presenter) return
  const order = show.slideIndices.filter((i) => i >= 0 && i < ctx.slides.length)
  if (order.length === 0) {
    ctx.setStatus(t('appStatusCustomShowEmpty'))
    return
  }
  ctx.setCustomShowDlgOpen(false)
  afterOpenEdit(ctx, (ctx) =>
    beginShow(ctx, (setup) => ({
      startAt: order[0]!,
      customOrder: order,
      ...(setup ? { setup } : {}),
    })),
  )
}

/** Rehearsal timing: show from the start and record each slide's dwell time */
export function startRehearseShow(ctx: ActionCtx): void {
  if (ctx.slides.length === 0 || ctx.slideShow || ctx.presenter) return
  afterOpenEdit(ctx, (ctx) => {
    const plan = showPlan(ctx, true)
    beginShow(ctx, (setup) => ({ ...plan(setup), rehearse: true }))
  })
}

/** Rehearsal ended: stash per-slide seconds; after exiting the show, prompt "save?" */
export function onRehearseDone(ctx: ActionCtx, perPageSec: number[]): void {
  if (perPageSec.some((s) => s > 0)) ctx.setPendingRehearse(perPageSec)
}

/** Save rehearsal timings: write each slide's dwell seconds as auto-advance times (<p:transition advTm>, milliseconds) */
export async function saveRehearseTimings(ctx: ActionCtx): Promise<void> {
  if (!ctx.pendingRehearse) return
  const times = ctx.pendingRehearse
    .map((sec, i) => ({ slideIndex: i, ms: sec * 1000 }))
    .filter((t) => t.ms > 0)
  ctx.setPendingRehearse(null)
  const ok = await window.slidesApi.setAdvanceTimes({ times })
  if (ok) {
    ctx.setDirty(true)
    ctx.setStatus(t('appStatusRehearseSaved', { count: times.length }))
  }
}

export function startRecordShow(ctx: ActionCtx, fromStart: boolean): void {
  if (ctx.slides.length === 0 || ctx.slideShow || ctx.presenter) return
  afterOpenEdit(ctx, (ctx) => {
    const plan = showPlan(ctx, fromStart)
    beginShow(ctx, (setup) => ({ ...plan(setup), record: true }))
  })
}

/** Recording ended: once the microphone stops, prompt "keep the recording?" */
export function onRecordDone(ctx: ActionCtx, take: Promise<NarrationTake | null>): void {
  void take.then((recorded) => {
    if (recorded && recorded.endMs > 0) ctx.setPendingRecording(recorded)
  })
}

/** Keep the recording: each recorded slide gets its narration and its time as advance time */
export async function saveRecording(ctx: ActionCtx): Promise<void> {
  const take = ctx.pendingRecording
  if (!take) return
  ctx.setPendingRecording(null)
  try {
    const slides = await recordedSlides(take.audio, take.marks, take.endMs)
    const all = slides.length > 0 ? await window.slidesApi.saveRecording({ slides }) : null
    if (!all) throw new Error('the recording was not saved')
    ctx.setSlides(all)
    ctx.setDirty(true)
    ctx.setStatus(t('appStatusRecordSaved', { count: slides.length }))
    // keeping a recording turns narration and timings on in the deck's show setup
    void window.slidesApi.getShowSetup().then(ctx.setShowSetup)
  } catch {
    ctx.setStatus(t('appStatusRecordFailed'))
  }
}

export async function clearNarration(ctx: ActionCtx, all: boolean): Promise<void> {
  const indexes = all ? ctx.slides.map((_, i) => i) : [ctx.current]
  const updated = await window.slidesApi.clearNarration(indexes)
  if (!updated) return
  ctx.setSlides(updated)
  ctx.setDirty(true)
  ctx.setStatus(t('appStatusNarrationCleared'))
}

/** Presenter view (single-window version, entry aligned with the show) */
export function startPresenterView(ctx: ActionCtx, fromStart: boolean): void {
  if (ctx.slides.length === 0 || ctx.slideShow || ctx.presenter) return
  afterOpenEdit(ctx, (ctx) => beginShow(ctx, showPlan(ctx, fromStart), ctx.setPresenter))
}

export function exitPresenterView(ctx: ActionCtx, lastIndex: number, ink?: ShowInk): void {
  ctx.setPresenter(null)
  ctx.setCurrent(lastIndex)
  void resumeEdit(ctx, lastIndex, ink && keepShowInk(ctx, ink))
}

/**
 * Whether the order the show began with goes on in the other view: when the slide on screen is
 * part of it, or is in a custom show a link led to, whose end comes back to that order.
 */
const baseOrder = (
  customOrder: number[] | undefined,
  lastIndex: number,
  sequence: ShowSeqState | undefined,
): boolean => !!customOrder && (!!sequence || customOrder.includes(lastIndex))

/** "Switch to normal show" inside presenter view: seamlessly turns into a full-screen show in this window */
export function switchPresenterToShow(
  ctx: ActionCtx,
  lastIndex: number,
  sequence?: ShowSeqState,
): void {
  // the show goes on with the slides and the setup the presenter view was playing
  const { customOrder, setup } = ctx.presenter ?? {}
  ctx.setPresenter(null)
  ctx.setCurrent(lastIndex)
  ctx.setSlideShow({
    startAt: lastIndex,
    ...(baseOrder(customOrder, lastIndex, sequence) ? { customOrder } : {}),
    ...(setup ? { setup } : {}),
    ...(sequence ? { sequence } : {}),
  })
}

/**
 * "Use Presenter View" in the full-screen show: Presenter View goes on from the slide on
 * screen, and with the presentation the show linked to when it was picked there.
 */
export function switchShowToPresenter(
  ctx: ActionCtx,
  lastIndex: number,
  ink?: ShowInk,
  linked?: LinkedShow,
  sequence?: ShowSeqState,
): void {
  const { customOrder, setup } = ctx.slideShow ?? {}
  ctx.setSlideShow(null)
  ctx.setCurrent(lastIndex)
  ctx.setPresenter({
    startAt: lastIndex,
    ...(baseOrder(customOrder, lastIndex, sequence) ? { customOrder } : {}),
    ...(setup ? { setup } : {}),
    ...(linked ? { linked } : {}),
    ...(sequence ? { sequence } : {}),
  })
  if (ink) void keepShowInk(ctx, ink)
}

/** Hide/unhide a thumbnail selection as one undo step; the selection stays put */
export async function setSlidesHidden(
  ctx: ActionCtx,
  indexes: number[],
  hidden: boolean,
): Promise<void> {
  const sel = [...new Set(indexes)].filter((i) => ctx.slides[i])
  if (!sel.length) return
  const r = await window.slidesApi.setSlidesHidden({ slideIndexes: sel, hidden })
  if (!r) return
  ctx.setSlides((current) => mergeSlideUpdate(current, r))
  ctx.setDirty(true)
  if (sel.length === 1) {
    const page = sel[0]! + 1
    ctx.setStatus(
      hidden ? t('appStatusSlideHidden', { page }) : t('appStatusSlideUnhidden', { page }),
    )
  } else {
    const count = sel.length
    ctx.setStatus(
      hidden ? t('appStatusSlidesHidden', { count }) : t('appStatusSlidesUnhidden', { count }),
    )
  }
}
