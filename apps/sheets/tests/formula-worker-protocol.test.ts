import { afterEach, describe, expect, it, vi } from 'vitest'
import { isFormulaWorkerUpdate, startFormulaWorker } from '../src/renderer/formula-worker-protocol'

class FakeWorker {
  static last: FakeWorker | null = null
  posted: unknown[] = []
  constructor(
    readonly url: URL,
    readonly options: WorkerOptions,
  ) {
    FakeWorker.last = this
  }
  postMessage(message: unknown): void {
    this.posted.push(message)
  }
}

afterEach(() => {
  vi.unstubAllGlobals()
})

describe('formula worker protocol', () => {
  it('recognises only its own update messages', () => {
    expect(isFormulaWorkerUpdate({ type: 'genoffice-formula-worker-update', lang: 'en' })).toBe(
      true,
    )
    // Univer's RPC messages carry numeric types
    expect(isFormulaWorkerUpdate({ type: 50, seq: 1 })).toBe(false)
    expect(isFormulaWorkerUpdate(null)).toBe(false)
    expect(isFormulaWorkerUpdate('genoffice-formula-worker-update')).toBe(false)
  })

  it('starts a module worker, sends the first state, then only changes', () => {
    vi.stubGlobal('Worker', FakeWorker)
    const formulaWorker = startFormulaWorker('en', null)
    const worker = FakeWorker.last!
    expect(formulaWorker.worker).toBe(worker)
    expect(worker.options).toEqual({ type: 'module' })
    expect(worker.url.pathname).toMatch(/formula-worker\.ts$/)
    expect(worker.posted).toEqual([
      { type: 'genoffice-formula-worker-update', lang: 'en', path: null },
    ])

    formulaWorker.sync('en', null)
    expect(worker.posted).toHaveLength(1)
    formulaWorker.sync('en', '/books/Budget.xlsx')
    formulaWorker.sync('en', '/books/Budget.xlsx')
    formulaWorker.sync('de', '/books/Budget.xlsx')
    expect(worker.posted).toEqual([
      { type: 'genoffice-formula-worker-update', lang: 'en', path: null },
      { type: 'genoffice-formula-worker-update', lang: 'en', path: '/books/Budget.xlsx' },
      { type: 'genoffice-formula-worker-update', lang: 'de', path: '/books/Budget.xlsx' },
    ])
  })
})
