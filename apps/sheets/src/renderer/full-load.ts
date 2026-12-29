import {
  formulaClosureStatus,
  preloadEntireWorkbook,
  preloadSheetNext,
  sheetFullyLoaded,
} from './univer-sync'
import { AUTO_FULL_LOAD_DELAY_MS } from './app-constants'
import type { LazyWorkbookState, UniverRuntime } from './univer-state'
import { progressiveFullLoadMode } from './load-budget'
import { t } from './i18n/locale'

/// The preloads in flight, one per workbook: `preloadEntireWorkbook` has no
/// guard of its own, and a second concurrent run would re-read and re-install
/// every block while the first is still filling the model.
const inFlight = new WeakMap<LazyWorkbookState, Promise<void>>()

/// The one way to fully load the open workbook. Every trigger (the Load-all
/// prompt, formula-mode open, headless export, Print / PDF export) goes
/// through here, so a second request while a load runs joins the running one
/// instead of starting another. Progress messages go to the caller that
/// started the load. Resolves without a load when the workbook is already
/// fully loaded or none is open.
export function startFullLoad(
  runtime: UniverRuntime,
  lazyWorkbookRef: { current: LazyWorkbookState | null },
  setMessage: (message: string) => void,
): Promise<void> {
  const state = lazyWorkbookRef.current
  if (!state || state.flags.preloadComplete) return Promise.resolve()
  const running = inFlight.get(state)
  if (running) return running
  // a one-sheet load fills the same model: wait for it
  const sheetLoad = sheetLoads.get(state)
  const whole = sheetLoad
    ? sheetLoad.then(() =>
        lazyWorkbookRef.current === state
          ? preloadEntireWorkbook(runtime, lazyWorkbookRef, setMessage)
          : undefined,
      )
    : preloadEntireWorkbook(runtime, lazyWorkbookRef, setMessage)
  const load = whole.finally(() => {
    if (inFlight.get(state) === load) inFlight.delete(state)
  })
  inFlight.set(state, load)
  return load
}

/// Whether a load of the whole workbook is running or queued.
export function fullLoadInFlight(state: LazyWorkbookState): boolean {
  return inFlight.has(state)
}

/// One-sheet loads in flight or queued, per workbook, as one chain.
const sheetLoads = new WeakMap<LazyWorkbookState, Promise<void>>()

/// Loads one sheet in full and leaves the rest of the workbook streamed:
/// what Print and PDF export of the active sheet need. A streamed sheet
/// shows cached values, so it prints the same with or without the others.
/// While the whole workbook is loading, the sheet is moved to the front of
/// that load instead. A workbook with live formulas loads whole: its sheets
/// calculate from each other.
export function startSheetLoad(
  runtime: UniverRuntime,
  lazyWorkbookRef: { current: LazyWorkbookState | null },
  sheetId: string,
  setMessage: (message: string) => void,
): Promise<void> {
  const state = lazyWorkbookRef.current
  if (!state || sheetFullyLoaded(state, sheetId)) return Promise.resolve()
  if (state.formulaMode) return startFullLoad(runtime, lazyWorkbookRef, setMessage)
  const whole = inFlight.get(state)
  if (whole) return Promise.race([preloadSheetNext(state, sheetId), whole])
  const run = (): Promise<void> =>
    lazyWorkbookRef.current !== state || sheetFullyLoaded(state, sheetId)
      ? Promise.resolve()
      : preloadEntireWorkbook(runtime, lazyWorkbookRef, setMessage, sheetId)
  // started at once when nothing runs, so the caller's next check sees it running
  const queued = sheetLoads.get(state)
  const load: Promise<void> = (queued ? queued.then(run) : run())
    .catch(() => undefined)
    .finally(() => {
      if (sheetLoads.get(state) === load) sheetLoads.delete(state)
    })
  sheetLoads.set(state, load)
  return load
}

// As on eager open, a stale-cache flag only widens the formula budget
// when the workbook fits the recalculation limits. The EOF counts may
// have brought a sheet with an oversized declared dimension back under them.
function progressiveLoadMode(state: LazyWorkbookState) {
  return progressiveFullLoadMode(
    state.file.sheets,
    state.file.fullCalcOnLoad === true && !state.recalc.engineOverBudget,
  )
}

// Called after the first viewport, when final counts arrive and when formula
// activation finishes. Whichever comes last can release the same pending load.
export function createProgressiveLoadScheduler(
  runtimeRef: { readonly current: UniverRuntime | null },
  lazyWorkbookRef: { current: LazyWorkbookState | null },
  state: LazyWorkbookState,
  setMessage: (message: string) => void,
  isCellEditing: () => boolean,
): () => void {
  let timer: ReturnType<typeof setTimeout> | undefined
  const load = (): void => {
    timer = undefined
    const runtime = runtimeRef.current
    if (!runtime || lazyWorkbookRef.current !== state || state.flags.preloadComplete) return
    if (isCellEditing()) {
      timer = setTimeout(load, AUTO_FULL_LOAD_DELAY_MS)
      return
    }
    void startProgressiveFullLoad(runtime, lazyWorkbookRef, state, setMessage)
  }
  return () => {
    if (lazyWorkbookRef.current !== state || state.flags.preloadComplete || fullLoadInFlight(state))
      return
    const mode = progressiveLoadMode(state)
    if (!mode) return
    // The delay gives viewport and formula reads priority. Once the closure
    // is active, a value preload can fill the remaining cells for filtering.
    const activeId = runtimeRef.current?.univerAPI
      .getActiveWorkbook()
      ?.getActiveSheet()
      ?.getSheetId()
    if (mode === 'values' && formulaClosureStatus(state, activeId) === 'active') {
      clearTimeout(timer)
      load()
    } else if (timer === undefined) {
      timer = setTimeout(load, AUTO_FULL_LOAD_DELAY_MS)
    }
  }
}

export async function startProgressiveFullLoad(
  runtime: UniverRuntime,
  lazyWorkbookRef: { current: LazyWorkbookState | null },
  state: LazyWorkbookState,
  setMessage: (message: string) => void,
): Promise<void> {
  // a one-sheet load reads the mode block by block: let it end before the mode can change
  // (and any queued behind it meanwhile: nothing is awaited from here to the start)
  for (let sheetLoad = sheetLoads.get(state); sheetLoad; sheetLoad = sheetLoads.get(state)) {
    await sheetLoad
  }
  if (lazyWorkbookRef.current !== state || state.flags.preloadComplete || inFlight.has(state))
    return
  const mode = progressiveLoadMode(state)
  if (!mode) return

  // The preload chooses how to materialize each block from formulaMode. A
  // load that stops part-way keeps the mode: its installed blocks already
  // hold live formulas, as after a failed formula-mode open.
  state.formulaMode = mode === 'formulas'
  setMessage(t('appFullLoadRunning'))
  try {
    await startFullLoad(runtime, lazyWorkbookRef, setMessage)
    if (lazyWorkbookRef.current === state && !state.flags.preloadComplete) {
      setMessage(t('appLoadRangeFailed'))
    }
  } catch (error: unknown) {
    if (lazyWorkbookRef.current === state) {
      setMessage(error instanceof Error ? error.message : t('appLoadRangeFailed'))
    }
  }
}
