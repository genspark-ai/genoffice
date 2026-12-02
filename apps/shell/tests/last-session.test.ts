import { describe, expect, it, vi } from 'vitest'
import {
  consumeLastSessionPlan,
  launchPathsWithLastSession,
  readLastSessionDocuments,
  scheduleRestoreRelease,
  watchRestoreLoadSignals,
  type RestoreRelease,
} from '../src/main/last-session'

const all = () => true

describe('readLastSessionDocuments', () => {
  it('keeps absolute string paths once, in order', () => {
    expect(
      readLastSessionDocuments({
        lastSessionDocuments: ['/a.docx', 'relative.docx', 7, null, '/b.xlsx', '/a.docx'],
      }),
    ).toEqual(['/a.docx', '/b.xlsx'])
  })

  it('treats a missing or malformed value as no documents', () => {
    expect(readLastSessionDocuments({})).toEqual([])
    expect(readLastSessionDocuments({ lastSessionDocuments: '/a.docx' })).toEqual([])
  })

  it('caps a hand-edited list', () => {
    const many = Array.from({ length: 500 }, (_, i) => `/doc-${i}.md`)
    expect(readLastSessionDocuments({ lastSessionDocuments: many })).toHaveLength(50)
  })
})

describe('launchPathsWithLastSession', () => {
  const saved = { lastSessionDocuments: ['/a.docx', '/gone.pptx', '/b.xlsx'] }

  it('opens only the launch paths once switched off', () => {
    const settings = { ...saved, restoreLastSession: false }
    expect(launchPathsWithLastSession(settings, ['/c.pdf'], all)).toEqual(['/c.pdf'])
  })

  it('restores by default: existing documents first, then the launch paths, without duplicates', () => {
    const settings = saved
    const exists = (p: string) => p !== '/gone.pptx'
    expect(launchPathsWithLastSession(settings, ['/b.xlsx', '/c.pdf'], exists)).toEqual([
      '/a.docx',
      '/b.xlsx',
      '/c.pdf',
    ])
  })
})

describe('consumeLastSessionPlan — the restore survives the launch (#2891)', () => {
  const saved = { lastSessionDocuments: ['/a.docx', '/gone.pptx', '/b.xlsx'] }
  const exists = (p: string) => p !== '/gone.pptx'

  it('a fresh launch restores and arms the restore, then disarms once opened', () => {
    const plan = consumeLastSessionPlan(saved, [], exists)
    expect(plan.paths).toEqual(['/a.docx', '/b.xlsx'])
    expect(plan.writes).toEqual([
      { lastSessionRestoreInFlight: true, lastSessionRestoreFailures: 0 },
    ])
    expect(plan.completedWrite).toEqual({
      lastSessionRestoreInFlight: false,
      lastSessionRestoreFailures: 0,
    })
    expect(plan.dropped).toBe(false)
    // nothing to restore: no writes at all, not even the arm
    const empty = consumeLastSessionPlan({ lastSessionDocuments: [] }, [], exists)
    expect(empty.writes).toEqual([])
    expect(empty.completedWrite).toBeNull()
  })

  it('the first crashed attempt retries once and counts the failure', () => {
    const crashed = { ...saved, lastSessionRestoreInFlight: true, lastSessionRestoreFailures: 0 }
    const plan = consumeLastSessionPlan(crashed, [], exists)
    // the session gets its second chance: same paths, failure recorded up front
    expect(plan.paths).toEqual(['/a.docx', '/b.xlsx'])
    expect(plan.writes).toEqual([{ lastSessionRestoreFailures: 1 }])
    expect(plan.dropped).toBe(false)
  })

  it('the second crashed attempt drops the list — the crash-loop guard', () => {
    const crashedTwice = {
      ...saved,
      lastSessionRestoreInFlight: true,
      lastSessionRestoreFailures: 1,
    }
    const plan = consumeLastSessionPlan(crashedTwice, [], exists)
    expect(plan.paths).toEqual([])
    expect(plan.dropped).toBe(true)
    expect(plan.writes).toEqual([
      {
        lastSessionDocuments: undefined,
        lastSessionRestoreInFlight: undefined,
        lastSessionRestoreFailures: 0,
      },
    ])
    expect(plan.completedWrite).toBeNull()
  })

  it('a crash after the documents opened costs nothing — the flag was already disarmed', () => {
    // the launch completed (flag cleared), then the app crashed an hour later:
    // the next launch restores the last clean close's set again
    const later = { ...saved, lastSessionRestoreInFlight: false, lastSessionRestoreFailures: 0 }
    const plan = consumeLastSessionPlan(later, [], exists)
    expect(plan.paths).toEqual(['/a.docx', '/b.xlsx'])
    expect(plan.dropped).toBe(false)
  })

  it('a retry with nothing left to restore clears the failed state without dropping', () => {
    const crashed = {
      lastSessionDocuments: ['/gone.pptx'],
      lastSessionRestoreInFlight: true,
      lastSessionRestoreFailures: 0,
    }
    const plan = consumeLastSessionPlan(crashed, [], exists)
    expect(plan.paths).toEqual([])
    expect(plan.writes).toEqual([
      { lastSessionRestoreInFlight: undefined, lastSessionRestoreFailures: 0 },
    ])
    expect(plan.dropped).toBe(false)
  })

  it('switched off, the restore stays off — even mid-failed-attempt', () => {
    const off = {
      ...saved,
      restoreLastSession: false,
      lastSessionRestoreInFlight: true,
      lastSessionRestoreFailures: 0,
    }
    const plan = consumeLastSessionPlan(off, ['/new.md'], exists)
    expect(plan.paths).toEqual(['/new.md'])
    expect(plan.dropped).toBe(false)
    expect(plan.writes).toEqual([
      {
        lastSessionDocuments: undefined,
        lastSessionRestoreInFlight: undefined,
        lastSessionRestoreFailures: 0,
      },
    ])
  })
})

describe('scheduleRestoreRelease — when the protection is released (review of #2905)', () => {
  // the timers are injected, so every case runs without real time passing
  function makeRelease(
    expected: number,
    graceMs = 30_000,
    settleMs?: number,
  ): {
    release: RestoreRelease
    write: ReturnType<typeof vi.fn>
    firePending: () => void
    pendingMs: () => number | undefined
  } {
    const write = vi.fn()
    let pending: (() => void) | undefined
    let ms: number | undefined
    const release = scheduleRestoreRelease({
      write,
      expected,
      graceMs,
      ...(settleMs !== undefined ? { settleMs } : {}),
      schedule: (fn, delay) => {
        pending = fn
        ms = delay
        return 'timer'
      },
      cancel: () => {
        pending = undefined
        ms = undefined
      },
    })
    return { release, write, firePending: () => pending?.(), pendingMs: () => ms }
  }

  it('nothing left to load — the release write happens at once', () => {
    // the restored documents landed in already-open tabs: no fresh load, no
    // arm held while it waits — today's immediate release is safe
    const { release, write, firePending } = makeRelease(0)
    expect(release.released()).toBe(true)
    expect(write).toHaveBeenCalledTimes(1)
    firePending()
    expect(write).toHaveBeenCalledTimes(1)
  })

  it('every document reports loaded — the arm holds through the settle window', () => {
    // did-finish-load is the page, not the document: the renderer opens the
    // documents after it, so the release waits the settle hold out
    const { release, write, firePending, pendingMs } = makeRelease(2, 30_000, 5_000)
    expect(release.released()).toBe(false)
    expect(write).not.toHaveBeenCalled()
    release.loaded()
    expect(release.released()).toBe(false)
    release.loaded()
    expect(release.released()).toBe(false)
    expect(write).not.toHaveBeenCalled()
    // the grace timer was replaced by the settle timer, measured from the
    // last loaded report
    expect(pendingMs()).toBe(5_000)
    firePending()
    expect(release.released()).toBe(true)
    expect(write).toHaveBeenCalledTimes(1)
    // the old timer is cancelled: firing it must not write again
    firePending()
    expect(write).toHaveBeenCalledTimes(1)
  })

  it('a clean close inside the settle window flushes at once', () => {
    const { release, write, firePending } = makeRelease(1, 30_000, 5_000)
    release.loaded()
    release.flush()
    expect(release.released()).toBe(true)
    expect(write).toHaveBeenCalledTimes(1)
    firePending()
    expect(write).toHaveBeenCalledTimes(1)
  })

  it('documents that never finish — the grace timer releases the protection', () => {
    // the crash-loop scenario: a document hangs or dies mid-load, no signal
    // arrives; surviving the grace period still disarms the restore
    const { release, write, firePending } = makeRelease(1)
    expect(release.released()).toBe(false)
    expect(write).not.toHaveBeenCalled()
    firePending()
    expect(release.released()).toBe(true)
    expect(write).toHaveBeenCalledTimes(1)
  })

  it('a loaded report after the release is a no-op — exactly one write', () => {
    const { release, write, firePending } = makeRelease(1)
    firePending()
    release.loaded()
    release.loaded()
    firePending()
    expect(write).toHaveBeenCalledTimes(1)
  })

  it('a clean close flushes the release — the quit must not count as a crash', () => {
    const { release, write, firePending } = makeRelease(2)
    release.flush()
    expect(release.released()).toBe(true)
    expect(write).toHaveBeenCalledTimes(1)
    // stragglers and the grace timer stay silent after the flush
    release.loaded()
    firePending()
    expect(write).toHaveBeenCalledTimes(1)
  })
})

describe('watchRestoreLoadSignals — the wiring of the per-tab signals (review of #2905)', () => {
  /** a webContents double that records the once() listeners by channel */
  function fakeWc(destroyed = false): {
    isDestroyed: () => boolean
    once: (channel: string, listener: () => void) => void
    fire: (channel: string) => void
  } {
    const listeners = new Map<string, () => void>()
    return {
      isDestroyed: () => destroyed,
      once: (channel, listener) => {
        listeners.set(channel, listener)
      },
      fire: (channel) => listeners.get(channel)?.(),
    }
  }

  it('a destroyed webContents answers at once — the wait cannot hang on it', () => {
    const loaded = vi.fn()
    watchRestoreLoadSignals(undefined, { loaded })
    expect(loaded).toHaveBeenCalledTimes(1)
    const gone = fakeWc(true)
    watchRestoreLoadSignals(gone, { loaded })
    expect(loaded).toHaveBeenCalledTimes(2)
    expect(gone.fire('did-finish-load')).toBeUndefined()
  })

  it('a tab that emits several signals still reports once', () => {
    const loaded = vi.fn()
    const wc = fakeWc()
    watchRestoreLoadSignals(wc, { loaded })
    wc.fire('did-fail-load')
    wc.fire('did-finish-load')
    wc.fire('render-process-gone')
    expect(loaded).toHaveBeenCalledTimes(1)
  })

  it('finish, fail and renderer-gone each answer — one report per tab', () => {
    for (const channel of ['did-finish-load', 'did-fail-load', 'render-process-gone']) {
      const loaded = vi.fn()
      const wc = fakeWc()
      watchRestoreLoadSignals(wc, { loaded })
      expect(loaded).not.toHaveBeenCalled()
      wc.fire(channel)
      expect(loaded).toHaveBeenCalledTimes(1)
    }
  })
})
