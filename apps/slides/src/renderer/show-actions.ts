import type { ShowSetup } from '../shared/ipc'
import { mergeSlideUpdate } from '../shared/slide-update'
/**
 * Slide-show tab actions extracted from App.tsx: starting shows,
 * presenter view, custom shows, rehearsal timings, and hiding slides.
 * Functions take the ActionCtx built fresh per call.
 */
import type { ActionCtx, SlideShowState } from './action-context'
import { recordedSlides } from './narration/encode'
import type { NarrationTake } from './narration/use-recording'
import { fromStoredShows, showStart, toStoredShows, type CustomShow } from './slideshow-utils'
import { t } from './i18n/locale'
import { rasterizeStroke } from './ink'
import { editorStrokes, type ShowInk } from './show-ink'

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

export function startSlideShow(ctx: ActionCtx, fromStart: boolean): void {
  if (ctx.slides.length === 0 || ctx.slideShow || ctx.presenter) return
  beginShow(ctx, showPlan(ctx, fromStart))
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
  if (ink) void keepShowInk(ctx, ink)
}

/**
 * Keep at the end of a show: the strokes go onto their slides as the Draw
 * tab's ink, all in one undo step.
 */
export async function keepShowInk(ctx: ActionCtx, ink: ShowInk): Promise<void> {
  const width = ctx.slides[0]?.widthPx
  if (!width) return
  const slides = Object.entries(ink).flatMap(([index, strokes]) => {
    const slide = ctx.slides[Number(index)]
    if (!slide) return []
    const add = editorStrokes(strokes, slide.widthPx, slide.heightPx).map((stroke) => {
      const { base64, xPx, yPx, wPx, hPx, payload } = rasterizeStroke(stroke)
      return { base64, xPx, yPx, wPx, hPx, payload }
    })
    return add.length ? [{ slideIndex: Number(index), add }] : []
  })
  if (!slides.length) return
  const updated = await window.slidesApi.addInkToSlides({ fitWidthPx: width, slides })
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
  beginShow(ctx, (setup) => ({
    startAt: order[0]!,
    customOrder: order,
    ...(setup ? { setup } : {}),
  }))
}

/** Rehearsal timing: show from the start and record each slide's dwell time */
export function startRehearseShow(ctx: ActionCtx): void {
  if (ctx.slides.length === 0 || ctx.slideShow || ctx.presenter) return
  const plan = showPlan(ctx, true)
  beginShow(ctx, (setup) => ({ ...plan(setup), rehearse: true }))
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
  const plan = showPlan(ctx, fromStart)
  beginShow(ctx, (setup) => ({ ...plan(setup), record: true }))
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
  beginShow(ctx, showPlan(ctx, fromStart), ctx.setPresenter)
}

export function exitPresenterView(ctx: ActionCtx, lastIndex: number, ink?: ShowInk): void {
  ctx.setPresenter(null)
  ctx.setCurrent(lastIndex)
  if (ink) void keepShowInk(ctx, ink)
}

/** "Switch to normal show" inside presenter view: seamlessly turns into a full-screen show in this window */
export function switchPresenterToShow(ctx: ActionCtx, lastIndex: number): void {
  // the show goes on with the slides and the setup the presenter view was playing
  const { customOrder, setup } = ctx.presenter ?? {}
  ctx.setPresenter(null)
  ctx.setCurrent(lastIndex)
  ctx.setSlideShow({
    startAt: lastIndex,
    ...(customOrder?.includes(lastIndex) ? { customOrder } : {}),
    ...(setup ? { setup } : {}),
  })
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
