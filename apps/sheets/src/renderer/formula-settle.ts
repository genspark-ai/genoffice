import { FormulaCalculationSessionService } from '@univerjs/sheets-formula'

import { isCalculationHeld } from './formula-stream-hold'
import type { UniverRuntime } from './univer-state'

/// A cold load reaches preloadComplete before the formula engine's first pass
/// lands in the model (the full recalculation the stream hold releases comes
/// a second later), so an export right after it writes formula cells empty.
/// Force one calculation pass, wait for its end (bounded) and then let the
/// model absorb the results (also bounded) — calculationEnd alone was not
/// enough on a cold start.
export const FORMULA_SETTLE_TIMEOUT_MS = 30_000

export async function settleFormulas(runtime: UniverRuntime | null): Promise<void> {
  const workbook = runtime?.univerAPI.getActiveWorkbook()
  // a workbook facade without a snapshot (test doubles) has nothing to settle
  if (!runtime || !workbook || typeof workbook.getSnapshot !== 'function') return
  /** formula cells of the whole workbook whose computed value has not landed */
  const pendingFormulas = (): number => {
    const snapshot = workbook.getSnapshot() as unknown as {
      sheets?: Record<
        string,
        {
          cellData?: Record<string, Record<string, { f?: unknown; v?: unknown }> | undefined>
        }
      >
    } | null
    let pending = 0
    for (const sheet of Object.values(snapshot?.sheets ?? {})) {
      for (const row of Object.values(sheet?.cellData ?? {})) {
        for (const cell of Object.values(row ?? {})) {
          if (cell?.f && (cell.v === undefined || cell.v === null)) pending += 1
        }
      }
    }
    return pending
  }
  await lastEditsCalculated(runtime)
  if (pendingFormulas() === 0) return
  const formula = runtime.univerAPI.getFormula()
  const ended = new Promise<void>((resolve) => {
    const disposable = formula.calculationEnd(() => {
      disposable?.dispose()
      resolve()
    })
  })
  formula.executeCalculation()
  await Promise.race([
    ended,
    new Promise<void>((resolve) => setTimeout(resolve, FORMULA_SETTLE_TIMEOUT_MS)),
  ])
  const deadline = Date.now() + FORMULA_SETTLE_TIMEOUT_MS
  while (Date.now() < deadline && pendingFormulas() > 0) {
    await new Promise((resolve) => setTimeout(resolve, 100))
  }
}

/// The engine starts to calculate 100 ms after an edit.
const CALCULATION_START_MS = 150

/// Waits until the results of the last edits are in the model (bounded), or returns
/// when no calculation starts.
export async function lastEditsCalculated(runtime: UniverRuntime | null): Promise<void> {
  // test doubles have no injector
  const session = runtime?.univer?.__getInjector?.().get(FormulaCalculationSessionService)
  if (!session) return
  const deadline = Date.now() + FORMULA_SETTLE_TIMEOUT_MS
  do {
    await session
      .waitForLatestApplied(deadline - Date.now(), CALCULATION_START_MS)
      .catch(() => undefined)
    // After a row is inserted, cells are loaded again, and that holds it back for a second.
    // The hold ends and the calculation starts in one task, so the wait sees one or the other.
  } while (isCalculationHeld() && Date.now() < deadline)
}
