/**
 * Univer's TriggerCalculationController turns every set-range-values mutation
 * into a formula calculation cycle after a 100 ms debounce, and a cycle that
 * is still running when the next one arrives is stopped and restarted. Each
 * cycle rebuilds the dependency tree of every formula in the workbook (the
 * AST cache holds 5,000 entries), so a streamed load or a scroll through an
 * unloaded area of a workbook with thousands of formulas spends seconds per
 * chunk in the engine and never finishes a cycle (conditional formats that
 * depend on it stay unpainted). File data carries its cached values and needs
 * no recalculation per chunk: hold the engine's kick-off while chunks are
 * landing and release the accumulated dirty ranges as one cycle afterwards.
 */
import { CustomCommandExecutionError, ICommandService } from '@univerjs/core'
import { FormulaDataModel } from '@univerjs/engine-formula'
import { TriggerCalculationController } from '@univerjs/sheets-formula'

import { journalSuppression, type UniverRuntime } from './univer-state'

const START_MUTATION = 'formula.mutation.set-formula-calculation-start'
const STOP_MUTATION = 'formula.mutation.set-formula-calculation-stop'
const NOTIFICATION_MUTATION = 'formula.mutation.set-formula-calculation-notification'
const SET_RANGE_VALUES_MUTATION = 'sheet.mutation.set-range-values'

/** Chunks arrive tens of milliseconds apart; a scroll burst ends within this, so the merged cycle lands in the pause after it. */
export const FORMULA_STREAM_HOLD_MS = 1000

interface TriggerControllerInternals {
  _waitingCommandQueue?: unknown[]
  _executingDirtyData?: Record<string, unknown>
  _executionInProgressParams?: unknown
  _restartCalculation?: boolean
}

interface HoldState {
  lastChunkAt: number
  vetoed: boolean
  inProgress: boolean
  timer: ReturnType<typeof setTimeout> | null
  fullRecalc: boolean
  uncachedRecalc: boolean
  schedule: (() => void) | null
}

const states = new WeakMap<UniverRuntime, HoldState>()
let current: HoldState | null = null

export function hasDirtyData(dirty: Record<string, unknown> | undefined): boolean {
  if (!dirty) return false
  return Object.values(dirty).some((value) =>
    Array.isArray(value)
      ? value.length > 0
      : value && typeof value === 'object'
        ? Object.keys(value).length > 0
        : Boolean(value),
  )
}

/** Called by the importer after every file-data chunk lands in the grid. */
export function noteFormulaStreamChunk(): void {
  if (!current) return
  current.lastChunkAt = Date.now()
}

/**
 * Once the whole workbook is in, calculates what its file did not: the formula
 * cells that arrived without a cached value (volatile functions such as NOW
 * recalculate on every pass by themselves). Excel trusts a file's cached
 * values the same way. `full` recalculates everything instead, for a file that
 * asks for it (calcPr fullCalcOnLoad, which this app's own saves set).
 *
 * The file's own cells never start a cycle while they stream in (see
 * `trustFileValues`): a cycle over a half-loaded workbook would publish partial
 * results, a dependent evaluated while its precedent still read an unloaded
 * sheet (SUMIFS keyed on a cross-sheet lookup stuck at 0).
 */
export function requestRecalcAfterStream(full: boolean): void {
  if (!current) return
  if (full) current.fullRecalc = true
  else current.uncachedRecalc = true
  current.schedule?.()
}

/**
 * Whether every formula value on screen is final: no calculation running, none
 * waiting in the engine's debounce or in this hold, no restart pending. A save
 * made right after an edit can come before the engine has even started.
 */
export function formulaEngineSettled(runtime: UniverRuntime): boolean {
  const hold = states.get(runtime)
  if (hold && (hold.timer !== null || hold.inProgress || hold.fullRecalc || hold.uncachedRecalc))
    return false
  try {
    const controller = runtime.univer
      .__getInjector()
      .get(TriggerCalculationController) as unknown as TriggerControllerInternals
    if (!Array.isArray(controller._waitingCommandQueue)) return false
    return (
      controller._waitingCommandQueue.length === 0 &&
      controller._executionInProgressParams == null &&
      controller._restartCalculation !== true
    )
  } catch {
    return false
  }
}

/**
 * `trustFileValues` says whether file data is landing now (a workbook loading
 * in formula mode): its cells carry their cached values, so the value writes
 * made while `journalSuppression` is on (file installs, never the user's
 * edits) mark nothing dirty.
 */
export function installFormulaStreamHold(
  runtime: UniverRuntime,
  trustFileValues: () => boolean = () => false,
): void {
  if (states.has(runtime)) {
    current = states.get(runtime) ?? null
    return
  }
  const state: HoldState = {
    lastChunkAt: 0,
    vetoed: false,
    inProgress: false,
    timer: null,
    fullRecalc: false,
    uncachedRecalc: false,
    schedule: null,
  }
  states.set(runtime, state)
  current = state
  const injector = runtime.univer.__getInjector()
  const commandService = injector.get(ICommandService)
  const holding = () => Date.now() - state.lastChunkAt < FORMULA_STREAM_HOLD_MS

  const flush = () => {
    state.timer = null
    if (holding() || state.inProgress) {
      schedule()
      return
    }
    state.vetoed = false
    const controller = injector.get(TriggerCalculationController) as unknown as
      TriggerControllerInternals | undefined
    if (!controller) return
    // A restart the controller dispatched while held was vetoed, leaving its
    // "in progress" bookkeeping stale; clear it before the merged cycle.
    controller._executionInProgressParams = null
    controller._restartCalculation = false
    const fullRecalc = state.fullRecalc
    state.fullRecalc = false
    if (state.uncachedRecalc && !fullRecalc && controller._executingDirtyData) {
      // Into the controller's own pending set: a cycle the user's next edit
      // interrupts restarts from it, and must still cover these cells.
      const uncached = injector.get(FormulaDataModel).getFormulaDirtyRanges()
      const dirtyRanges =
        (controller._executingDirtyData.dirtyRanges as unknown[] | undefined) ?? []
      controller._executingDirtyData = {
        ...controller._executingDirtyData,
        dirtyRanges: [...dirtyRanges, ...uncached],
      }
    }
    state.uncachedRecalc = false
    if (fullRecalc && controller._executingDirtyData) {
      controller._executingDirtyData = { ...controller._executingDirtyData, forceCalculation: true }
    }
    const dirty = controller._executingDirtyData
    if (!fullRecalc && !hasDirtyData(dirty)) return
    void commandService.executeCommand(
      START_MUTATION,
      { ...dirty, ...(fullRecalc ? { forceCalculation: true } : {}) },
      {
        onlyLocal: true,
      },
    )
  }
  const schedule = () => {
    if (state.timer) clearTimeout(state.timer)
    state.timer = setTimeout(flush, FORMULA_STREAM_HOLD_MS + 20)
  }
  state.schedule = schedule

  // The controller turns each value write into dirty ranges when it builds a
  // cycle; drop the file's own writes from that list while they are trusted.
  // The controller exists once the workbook does: patch it at the first
  // trusted write.
  const fileWrites = new WeakSet<object>()
  let filtering = false
  const filterFileWrites = () => {
    filtering = true
    const controller = injector.get(TriggerCalculationController) as unknown as
      { _generateDirty?: (commands: object[]) => unknown } | undefined
    const generateDirty = controller?._generateDirty
    if (!controller || !generateDirty) return
    controller._generateDirty = (commands) =>
      generateDirty.call(
        controller,
        commands.filter((command) => !fileWrites.has(command)),
      )
  }
  commandService.beforeCommandExecuted((command) => {
    if (command.id !== SET_RANGE_VALUES_MUTATION || !journalSuppression.active) return
    if (!trustFileValues()) return
    if (!filtering) filterFileWrites()
    fileWrites.add(command)
  })

  commandService.beforeCommandExecuted((command) => {
    if (command.id !== START_MUTATION || !holding()) return
    const params = command.params as { forceCalculation?: boolean } | undefined
    if (params?.forceCalculation) return
    // Same stack hygiene as the manual-calculation veto in calc-options.ts.
    const stack = (commandService as unknown as { _commandExecutionStack?: unknown[] })
      ._commandExecutionStack
    const index = stack?.indexOf(command) ?? -1
    if (index >= 0) stack?.splice(index, 1)
    state.vetoed = true
    schedule()
    throw new CustomCommandExecutionError('formula calculation held while file data streams in')
  })
  commandService.onCommandExecuted((command) => {
    if (command.id === STOP_MUTATION) state.inProgress = false
    if (command.id !== NOTIFICATION_MUTATION) return
    const params = command.params as { stageInfo?: unknown } | undefined
    state.inProgress = params?.stageInfo != null
  })
}
