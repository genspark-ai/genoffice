import { beforeEach, describe, expect, it, vi } from 'vitest'

/**
 * startRendererWatchdog (src/main/renderer-watchdog.ts): a big-but-stable
 * document used to redraw the warning dialog on every cooldown forever
 * (field report: a ~1.9 GB CSV re-prompted every quarter hour). After the
 * first prompt a memory-triggered report must repeat only when the renderer
 * grew ~25% past the memory at the previous prompt, a CPU-triggered report
 * keeps repeating (an actively burning core), and the new third button
 * silences the renderer for the session.
 */

const showMessageBox = vi.fn<(...args: unknown[]) => Promise<{ response: number }>>()
let metrics: unknown[] = []
let allWebContents: unknown[] = []

vi.mock('electron', () => ({
  app: {
    getAppMetrics: () => metrics,
    getPath: () => '/tmp',
  },
  dialog: { showMessageBox: (...args: unknown[]) => showMessageBox(...args) },
  webContents: { getAllWebContents: () => allWebContents },
}))
let footprintMB: number | undefined
const processFootprintMB = vi.fn(async () => footprintMB)
vi.mock('../src/main/process-footprint', () => ({ processFootprintMB }))
vi.mock('node:fs/promises', () => ({ writeFile: vi.fn(async () => {}) }))

let startRendererWatchdog: typeof import('../src/main/renderer-watchdog').startRendererWatchdog

function fakeWc(id: number, pid: number) {
  return {
    id,
    isDestroyed: () => false,
    getOSProcessId: () => pid,
    getURL: () => 'genoffice-app://sheets/index.html',
    debugger: { isAttached: () => true },
  }
}

function tabMetric(pid: number, memMB: number, cpuSeconds: number) {
  return {
    type: 'Tab',
    pid,
    memory: { workingSetSize: memMB * 1024 },
    cpu: { cumulativeCPUUsage: cpuSeconds },
  }
}

function startWatchdog(closeDocument = vi.fn()) {
  return startRendererWatchdog({
    describe: () => ({ kind: 'sheets', title: 'big.csv' }),
    parentWindow: () => null,
    closeDocument,
    t: (key) => key,
    sampleMs: 1_000,
    memoryLimitMB: 1_000,
    cpuLimitPercent: 90,
    hotSamplesBeforeReport: 2,
    reportCooldownMs: 5_000,
    profileMs: 0,
  })
}

beforeEach(async () => {
  vi.useFakeTimers()
  showMessageBox.mockReset()
  showMessageBox.mockResolvedValue({ response: 0 })
  footprintMB = undefined
  processFootprintMB.mockReset()
  processFootprintMB.mockImplementation(async () => footprintMB)
  allWebContents = [fakeWc(1, 10)]
  metrics = [tabMetric(10, 2_000, 0)]
  ;({ startRendererWatchdog } = await import('../src/main/renderer-watchdog'))
})

describe('renderer watchdog re-prompt policy', () => {
  it('prompts once a renderer stays over the memory limit, with the ignore button', async () => {
    const stop = startWatchdog()
    await vi.advanceTimersByTimeAsync(2_100)
    expect(showMessageBox).toHaveBeenCalledTimes(1)
    const options = showMessageBox.mock.calls[0]![0] as { buttons: string[] }
    expect(options.buttons).toEqual(['watchdogWait', 'watchdogClose', 'watchdogIgnore'])
    stop()
  })

  it('does not re-prompt on flat memory, re-prompts after ~25% growth', async () => {
    const stop = startWatchdog()
    await vi.advanceTimersByTimeAsync(20_000)
    expect(showMessageBox).toHaveBeenCalledTimes(1)
    metrics = [tabMetric(10, 2_600, 0)]
    await vi.advanceTimersByTimeAsync(3_000)
    expect(showMessageBox).toHaveBeenCalledTimes(2)
    stop()
  })

  it('the third button silences the renderer for the session', async () => {
    showMessageBox.mockResolvedValue({ response: 2 })
    const stop = startWatchdog()
    await vi.advanceTimersByTimeAsync(2_100)
    expect(showMessageBox).toHaveBeenCalledTimes(1)
    metrics = [tabMetric(10, 8_000, 0)]
    await vi.advanceTimersByTimeAsync(30_000)
    expect(showMessageBox).toHaveBeenCalledTimes(1)
    stop()
  })

  it('a CPU-hot renderer keeps re-prompting on every cooldown', async () => {
    // cumulative CPU grows one second per one-second sample: a pinned core
    let cpuSeconds = 0
    metrics = [tabMetric(10, 100, cpuSeconds)]
    const stop = startWatchdog()
    for (let tick = 0; tick < 12; tick += 1) {
      cpuSeconds += 1
      metrics = [tabMetric(10, 100, cpuSeconds)]
      await vi.advanceTimersByTimeAsync(1_000)
    }
    expect(showMessageBox.mock.calls.length).toBeGreaterThanOrEqual(2)
    stop()
  })

  it('judges by what the renderer really holds, not by its resident size', async () => {
    footprintMB = 700
    const stop = startWatchdog()
    await vi.advanceTimersByTimeAsync(20_000)
    expect(showMessageBox).not.toHaveBeenCalled()
    footprintMB = 1_400
    await vi.advanceTimersByTimeAsync(2_100)
    expect(showMessageBox).toHaveBeenCalledTimes(1)
    const options = showMessageBox.mock.calls[0]![0] as { detail: string }
    expect(options.detail).toBe('watchdogBody')
    stop()
  })

  it('does not ask for the exact figure while the resident size is under the limit', async () => {
    metrics = [tabMetric(10, 900, 0)]
    const stop = startWatchdog()
    await vi.advanceTimersByTimeAsync(5_000)
    expect(processFootprintMB).not.toHaveBeenCalled()
    stop()
  })

  it('the wait for the exact figure does not dilute the CPU reading', async () => {
    // under the memory limit by footprint, so only the pinned core can make it hot
    processFootprintMB.mockImplementation(
      () => new Promise((resolve) => setTimeout(() => resolve(500), 600)),
    )
    let cpuSeconds = 0
    const stop = startWatchdog()
    for (let tick = 0; tick < 6; tick += 1) {
      cpuSeconds += 0.95
      // over the resident limit every other sample: only those wait for the figure
      metrics = [tabMetric(10, tick % 2 ? 2_000 : 900, cpuSeconds)]
      await vi.advanceTimersByTimeAsync(1_000)
    }
    expect(showMessageBox).toHaveBeenCalledTimes(1)
    stop()
  })

  it('close button routes through closeDocument', async () => {
    showMessageBox.mockResolvedValue({ response: 1 })
    const closeDocument = vi.fn()
    const stop = startWatchdog(closeDocument)
    await vi.advanceTimersByTimeAsync(2_100)
    expect(closeDocument).toHaveBeenCalledTimes(1)
    stop()
  })
})

describe('renderer watchdog when one renderer hosts several documents', () => {
  const titles = new Map<number, string>()
  const tCalls: Array<{ key: string; params?: Record<string, string | number> }> = []

  /** documents is [webContents id, title]; they all live in the renderer with pid 10 */
  function startHosting(documents: Array<[number, string]>, closeDocument = vi.fn()) {
    titles.clear()
    tCalls.length = 0
    for (const [id, title] of documents) titles.set(id, title)
    allWebContents = documents.map(([id]) => fakeWc(id, 10))
    return startRendererWatchdog({
      describe: (wc) => {
        const title = titles.get(wc.id)
        return title === undefined ? null : { kind: 'sheets', title }
      },
      parentWindow: () => null,
      closeDocument,
      t: (key, params) => {
        tCalls.push({ key, params })
        return key
      },
      sampleMs: 1_000,
      memoryLimitMB: 1_000,
      cpuLimitPercent: 90,
      hotSamplesBeforeReport: 2,
      reportCooldownMs: 5_000,
      profileMs: 0,
    })
  }

  it('keeps the CPU test on the renderer: one pinned core is hot however many documents share it', async () => {
    // four workbooks on one renderer, one of them spinning in a loop: the
    // process burns a full core and every document on it is frozen. Split
    // across four documents that would read 25% and never reach the 90% limit.
    let cpuSeconds = 0
    const stop = startHosting([
      [1, 'budget.xlsx'],
      [2, 'plan.xlsx'],
      [3, 'notes.xlsx'],
      [4, 'data.xlsx'],
    ])
    metrics = [tabMetric(10, 100, cpuSeconds)]
    for (let tick = 0; tick < 5; tick += 1) {
      cpuSeconds += 1
      metrics = [tabMetric(10, 100, cpuSeconds)]
      await vi.advanceTimersByTimeAsync(1_000)
    }
    expect(showMessageBox).toHaveBeenCalledTimes(1)
    const options = showMessageBox.mock.calls[0]![0] as { message: string; detail: string }
    expect(options.message).toBe('watchdogSharedTitle')
    expect(options.detail).toBe('watchdogSharedBody')
    const params = tCalls.find((c) => c.key === 'watchdogSharedBody')?.params
    expect(params).toMatchObject({ count: 4, memory: 100, cpu: 100 })
    stop()
  })

  it('keeps the memory test on the renderer: the total is over the limit even when an even share would not be', async () => {
    // six workbooks on one renderer, one of them growing without bound: the
    // process reaches 1.6 GB. An even share would say ~266 MB each and stay
    // quiet until the process was past 9 GB, long after the renderer was in
    // trouble.
    const stop = startHosting([
      [1, 'budget.xlsx'],
      [2, 'plan.xlsx'],
      [3, 'notes.xlsx'],
      [4, 'data.xlsx'],
      [5, 'minutes.xlsx'],
      [6, 'tracker.xlsx'],
    ])
    metrics = [tabMetric(10, 1_600, 0)]
    await vi.advanceTimersByTimeAsync(2_100)
    expect(showMessageBox).toHaveBeenCalledTimes(1)
    const options = showMessageBox.mock.calls[0]![0] as { buttons: string[]; detail: string }
    expect(options.detail).toBe('watchdogSharedBody')
    const params = tCalls.find((c) => c.key === 'watchdogSharedBody')?.params
    expect(params).toMatchObject({ count: 6, memory: 1_600 })
    // the figures are the renderer's, so the prompt names every document that
    // shares it rather than blaming the first one
    expect(options.buttons).toEqual([
      'watchdogWait',
      ...Array<string>(6).fill('watchdogCloseNamed'),
      'watchdogIgnore',
    ])
    expect(
      tCalls.filter((c) => c.key === 'watchdogCloseNamed').map((c) => c.params?.title),
    ).toEqual([
      'budget.xlsx',
      'plan.xlsx',
      'notes.xlsx',
      'data.xlsx',
      'minutes.xlsx',
      'tracker.xlsx',
    ])
    stop()
  })

  it('closes the document whose button the user picks', async () => {
    const closeDocument = vi.fn()
    showMessageBox.mockResolvedValue({ response: 2 })
    const stop = startHosting(
      [
        [1, 'budget.xlsx'],
        [2, 'plan.xlsx'],
        [3, 'notes.xlsx'],
      ],
      closeDocument,
    )
    metrics = [tabMetric(10, 1_600, 0)]
    await vi.advanceTimersByTimeAsync(2_100)
    expect(showMessageBox).toHaveBeenCalledTimes(1)
    expect(closeDocument).toHaveBeenCalledTimes(1)
    // button 0 waits, button 1 is the first document, button 2 the second
    expect((closeDocument.mock.calls[0]![0] as unknown as { id: number }).id).toBe(2)
    stop()
  })

  it('offers a button for the first six documents only, and the last button still silences', async () => {
    const closeDocument = vi.fn()
    showMessageBox.mockResolvedValue({ response: 7 })
    const stop = startHosting(
      Array.from({ length: 9 }, (_, i): [number, string] => [i + 1, `book${i + 1}.xlsx`]),
      closeDocument,
    )
    metrics = [tabMetric(10, 1_600, 0)]
    await vi.advanceTimersByTimeAsync(2_100)
    const options = showMessageBox.mock.calls[0]!.at(-1) as { buttons: string[] }
    expect(options.buttons).toHaveLength(8)
    expect(closeDocument).not.toHaveBeenCalled()
    await vi.advanceTimersByTimeAsync(20_000)
    expect(showMessageBox).toHaveBeenCalledTimes(1)
    stop()
  })

  it('the wait button closes nothing', async () => {
    const closeDocument = vi.fn()
    showMessageBox.mockResolvedValue({ response: 0 })
    const stop = startHosting(
      [
        [1, 'budget.xlsx'],
        [2, 'plan.xlsx'],
      ],
      closeDocument,
    )
    metrics = [tabMetric(10, 1_600, 0)]
    await vi.advanceTimersByTimeAsync(2_100)
    expect(showMessageBox).toHaveBeenCalledTimes(1)
    expect(closeDocument).not.toHaveBeenCalled()
    stop()
  })

  it('the last button silences the renderer even after its first document is gone', async () => {
    const closeDocument = vi.fn()
    showMessageBox.mockResolvedValue({ response: 4 })
    const stop = startHosting(
      [
        [1, 'budget.xlsx'],
        [2, 'plan.xlsx'],
        [3, 'notes.xlsx'],
      ],
      closeDocument,
    )
    metrics = [tabMetric(10, 1_600, 0)]
    await vi.advanceTimersByTimeAsync(2_100)
    expect(showMessageBox).toHaveBeenCalledTimes(1)
    expect(closeDocument).not.toHaveBeenCalled()
    // the first document leaves; the renderer is still the same one
    allWebContents = [fakeWc(2, 10), fakeWc(3, 10)]
    metrics = [tabMetric(10, 8_000, 0)]
    await vi.advanceTimersByTimeAsync(30_000)
    expect(showMessageBox).toHaveBeenCalledTimes(1)
    stop()
  })
})
