import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'

import { AUTO_FULL_LOAD_DELAY_MS } from '../src/renderer/app-constants'
import {
  createProgressiveLoadScheduler,
  startFullLoad,
  startProgressiveFullLoad,
} from '../src/renderer/full-load'
import type { LazyWorkbookState, UniverRuntime } from '../src/renderer/univer-state'
import { formulaClosureStatus, preloadEntireWorkbook } from '../src/renderer/univer-sync'

vi.mock('../src/renderer/univer-sync', () => ({
  preloadEntireWorkbook: vi.fn(),
  formulaClosureStatus: vi.fn(),
}))

const runtime = {} as UniverRuntime

function lazyState(preloadComplete = false): LazyWorkbookState {
  return { flags: { preloadComplete, preloadRunning: false } } as LazyWorkbookState
}

/// A preload the test finishes by hand, flagged the way the real one is.
function manualPreload(state: LazyWorkbookState) {
  let finish!: () => void
  let fail!: (reason: unknown) => void
  vi.mocked(preloadEntireWorkbook).mockImplementationOnce(() => {
    state.flags.preloadRunning = true
    return new Promise<void>((resolve, reject) => {
      finish = () => {
        state.flags.preloadRunning = false
        state.flags.preloadComplete = true
        resolve()
      }
      fail = (reason) => {
        state.flags.preloadRunning = false
        reject(reason)
      }
    })
  })
  return { finish: () => finish(), fail: (reason: unknown) => fail(reason) }
}

describe('startFullLoad', () => {
  beforeEach(() => {
    vi.mocked(preloadEntireWorkbook).mockReset()
  })

  it('runs one preload for concurrent requests and hands every caller the same load', async () => {
    const state = lazyState()
    const ref = { current: state }
    const preload = manualPreload(state)

    const first = startFullLoad(runtime, ref, () => undefined)
    const second = startFullLoad(runtime, ref, () => undefined)

    expect(second).toBe(first)
    expect(preloadEntireWorkbook).toHaveBeenCalledTimes(1)
    preload.finish()
    await Promise.all([first, second])
    expect(state.flags.preloadComplete).toBe(true)
  })

  it('does nothing when the workbook is already fully loaded or none is open', async () => {
    await startFullLoad(runtime, { current: lazyState(true) }, () => undefined)
    await startFullLoad(runtime, { current: null }, () => undefined)
    expect(preloadEntireWorkbook).not.toHaveBeenCalled()
  })

  it('lets a new load start after a failed one', async () => {
    const state = lazyState()
    const ref = { current: state }
    const failing = manualPreload(state)
    const first = startFullLoad(runtime, ref, () => undefined)
    failing.fail(new Error('disk'))
    await expect(first).rejects.toThrow('disk')

    const retry = manualPreload(state)
    const second = startFullLoad(runtime, ref, () => undefined)
    expect(preloadEntireWorkbook).toHaveBeenCalledTimes(2)
    retry.finish()
    await second
  })

  it('keeps loads of different workbooks apart', async () => {
    const stateA = lazyState()
    const stateB = lazyState()
    const preloadA = manualPreload(stateA)
    const loadA = startFullLoad(runtime, { current: stateA }, () => undefined)
    const preloadB = manualPreload(stateB)
    const loadB = startFullLoad(runtime, { current: stateB }, () => undefined)

    expect(loadB).not.toBe(loadA)
    expect(preloadEntireWorkbook).toHaveBeenCalledTimes(2)
    preloadA.finish()
    preloadB.finish()
    await Promise.all([loadA, loadB])
  })
})

describe('startProgressiveFullLoad', () => {
  const sheet = { progressive: true, rowCount: 10_000, columnCount: 20 }

  function progressiveState(...sheets: (typeof sheet & { storedCellCount?: number })[]) {
    return {
      ...lazyState(),
      file: { sheets },
      recalc: { engineOverBudget: false },
      formulaMode: false,
    } as LazyWorkbookState
  }

  beforeEach(() => {
    vi.mocked(preloadEntireWorkbook).mockReset()
  })

  it('waits for counts from every progressive sheet', async () => {
    const state = progressiveState({ ...sheet, storedCellCount: 20_000 }, sheet)
    await startProgressiveFullLoad(runtime, { current: state }, state, vi.fn())
    expect(preloadEntireWorkbook).not.toHaveBeenCalled()
  })

  describe('background load timing', () => {
    function scheduler(isEditing = () => false) {
      const state = progressiveState({ ...sheet, storedCellCount: 100_000 })
      const ref = { current: state }
      const workbook = { getActiveSheet: () => ({ getSheetId: () => 'sheet-1' }) }
      const current = {
        univerAPI: { getActiveWorkbook: () => workbook },
      } as unknown as UniverRuntime
      const schedule = createProgressiveLoadScheduler({ current }, ref, state, vi.fn(), isEditing)
      return { state, ref, schedule }
    }
    beforeEach(() => {
      vi.useFakeTimers()
      vi.mocked(formulaClosureStatus).mockReturnValue('pending')
    })
    afterEach(() => {
      vi.useRealTimers()
    })

    it('starts a value preload once the closure is active and cancels the fallback timer', async () => {
      const { state, schedule } = scheduler()
      const preload = manualPreload(state)
      schedule()
      schedule()
      expect(vi.getTimerCount()).toBe(1)
      expect(formulaClosureStatus).toHaveBeenCalledWith(state, 'sheet-1')
      expect(preloadEntireWorkbook).not.toHaveBeenCalled()
      vi.mocked(formulaClosureStatus).mockReturnValue('active')
      schedule()
      schedule()
      expect(vi.getTimerCount()).toBe(0)
      expect(preloadEntireWorkbook).toHaveBeenCalledTimes(1)
      preload.finish()
      await vi.runAllTimersAsync()
    })

    it('waits for edits and drops a deferred load when the workbook changes', async () => {
      let editing = true
      const { ref, schedule } = scheduler(() => editing)
      vi.mocked(formulaClosureStatus).mockReturnValue('active')
      schedule()
      await vi.advanceTimersByTimeAsync(AUTO_FULL_LOAD_DELAY_MS)
      expect(preloadEntireWorkbook).not.toHaveBeenCalled()
      editing = false
      ref.current = lazyState()
      await vi.advanceTimersByTimeAsync(AUTO_FULL_LOAD_DELAY_MS)
      expect(preloadEntireWorkbook).not.toHaveBeenCalled()
      expect(vi.getTimerCount()).toBe(0)
    })

    it('keeps the fallback deadline when the closure is still pending', async () => {
      const { state, schedule } = scheduler()
      const preload = manualPreload(state)
      schedule()
      vi.advanceTimersByTime(AUTO_FULL_LOAD_DELAY_MS - 1)
      schedule()
      expect(preloadEntireWorkbook).not.toHaveBeenCalled()
      vi.advanceTimersByTime(1)
      expect(preloadEntireWorkbook).toHaveBeenCalledTimes(1)
      preload.finish()
      await vi.runAllTimersAsync()
    })
  })

  it.each([
    [50_000, true],
    [500_000, false],
  ])('sets the mode before preloading %i cells', async (storedCellCount, formulaMode) => {
    const state = progressiveState({ ...sheet, storedCellCount })
    const preload = manualPreload(state)
    const run = startProgressiveFullLoad(runtime, { current: state }, state, vi.fn())

    expect(state.formulaMode).toBe(formulaMode)
    expect(preloadEntireWorkbook).toHaveBeenCalledTimes(1)
    preload.finish()
    await run
    expect(state.formulaMode).toBe(formulaMode)
  })

  it('keeps large and replaced workbooks streamed', async () => {
    const state = progressiveState({ ...sheet, storedCellCount: 500_001 })
    const small = progressiveState({ ...sheet, storedCellCount: 20_000 })
    await startProgressiveFullLoad(runtime, { current: state }, state, vi.fn())
    await startProgressiveFullLoad(runtime, { current: state }, small, vi.fn())
    expect(preloadEntireWorkbook).not.toHaveBeenCalled()
  })

  it.each([true, false])(
    'checks the final recalculation budget before widening formula mode (over budget: %s)',
    async (engineOverBudget) => {
      const state = progressiveState({ ...sheet, storedCellCount: 100_000 })
      state.file = { ...state.file, fullCalcOnLoad: true }
      state.recalc.engineOverBudget = engineOverBudget
      const preload = manualPreload(state)
      const run = startProgressiveFullLoad(runtime, { current: state }, state, vi.fn())
      expect(state.formulaMode).toBe(!engineOverBudget)
      preload.finish()
      await run
      expect(state.flags.preloadComplete).toBe(true)
    },
  )

  it('leaves an in-flight manual load in its original mode', async () => {
    const state = progressiveState({ ...sheet, storedCellCount: 20_000 })
    const ref = { current: state }
    const preload = manualPreload(state)
    const manual = startFullLoad(runtime, ref, vi.fn())

    await startProgressiveFullLoad(runtime, ref, state, vi.fn())
    expect(preloadEntireWorkbook).toHaveBeenCalledTimes(1)
    expect(state.formulaMode).toBe(false)
    preload.finish()
    await manual
  })

  it('keeps formula mode when the promoted load fails part-way', async () => {
    const state = progressiveState({ ...sheet, storedCellCount: 20_000 })
    const installedAs: boolean[] = []
    let fail!: (reason: unknown) => void
    vi.mocked(preloadEntireWorkbook).mockImplementationOnce(() => {
      // the first block lands in the mode the promotion chose, then the read fails
      installedAs.push(state.formulaMode)
      return new Promise<void>((_resolve, reject) => {
        fail = reject
      })
    })
    const setMessage = vi.fn()
    const run = startProgressiveFullLoad(runtime, { current: state }, state, setMessage)

    fail(new Error('disk'))
    await run
    expect(installedAs).toEqual([true])
    expect(state.formulaMode).toBe(true)
    expect(state.flags.preloadComplete).toBe(false)
    expect(setMessage).toHaveBeenLastCalledWith('disk')
  })

  it('keeps formula mode when the promoted load stops without an error', async () => {
    const state = progressiveState({ ...sheet, storedCellCount: 20_000 })
    vi.mocked(preloadEntireWorkbook).mockResolvedValueOnce(undefined)
    const setMessage = vi.fn()

    await startProgressiveFullLoad(runtime, { current: state }, state, setMessage)
    expect(state.formulaMode).toBe(true)
    expect(setMessage).toHaveBeenLastCalledWith(expect.any(String))
    expect(setMessage).toHaveBeenCalledTimes(2)
  })

  it('retries the promoted load after a failure', async () => {
    const state = progressiveState({ ...sheet, storedCellCount: 20_000 })
    const ref = { current: state }
    vi.mocked(preloadEntireWorkbook).mockRejectedValueOnce(new Error('disk'))
    await startProgressiveFullLoad(runtime, ref, state, vi.fn())

    const retry = manualPreload(state)
    const run = startProgressiveFullLoad(runtime, ref, state, vi.fn())
    retry.finish()
    await run
    expect(preloadEntireWorkbook).toHaveBeenCalledTimes(2)
    expect(state.flags.preloadComplete).toBe(true)
    expect(state.formulaMode).toBe(true)
  })
})
