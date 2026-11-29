import { describe, expect, it, vi } from 'vitest'
import {
  consumeLastSessionPlan,
  launchPathsWithLastSession,
  readLastSessionDocuments,
  scheduleRestoreRelease,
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
  ): { release: RestoreRelease; write: ReturnType<typeof vi.fn>; fireGrace: () => void } {
    const write = vi.fn()
    let grace: (() => void) | undefined
    const release = scheduleRestoreRelease({
      write,
      expected,
      graceMs,
      schedule: (fn) => {
        grace = fn
        return 'timer'
      },
      cancel: () => {
        grace = undefined
      },
    })
    return { release, write, fireGrace: () => grace?.() }
  }

  it('nothing left to load — the release write happens at once', () => {
    // the restored documents landed in already-open tabs: no fresh load, no
    // arm held while it waits — today's immediate release is safe
    const { release, write, fireGrace } = makeRelease(0)
    expect(release.released()).toBe(true)
    expect(write).toHaveBeenCalledTimes(1)
    fireGrace()
    expect(write).toHaveBeenCalledTimes(1)
  })

  it('each document that finishes loading releases early — before the grace period', () => {
    const { release, write, fireGrace } = makeRelease(2)
    expect(release.released()).toBe(false)
    expect(write).not.toHaveBeenCalled()
    release.loaded()
    expect(release.released()).toBe(false)
    release.loaded()
    expect(release.released()).toBe(true)
    expect(write).toHaveBeenCalledTimes(1)
    // the grace timer was cancelled: firing it must not write again
    fireGrace()
    expect(write).toHaveBeenCalledTimes(1)
  })

  it('documents that never finish — the grace timer releases the protection', () => {
    // the crash-loop scenario: a document hangs or dies mid-load, no signal
    // arrives; surviving the grace period still disarms the restore
    const { release, write, fireGrace } = makeRelease(1)
    expect(release.released()).toBe(false)
    expect(write).not.toHaveBeenCalled()
    fireGrace()
    expect(release.released()).toBe(true)
    expect(write).toHaveBeenCalledTimes(1)
  })

  it('a loaded report after the release is a no-op — exactly one write', () => {
    const { release, write, fireGrace } = makeRelease(1)
    fireGrace()
    release.loaded()
    release.loaded()
    fireGrace()
    expect(write).toHaveBeenCalledTimes(1)
  })

  it('a clean close flushes the release — the quit must not count as a crash', () => {
    const { release, write, fireGrace } = makeRelease(2)
    release.flush()
    expect(release.released()).toBe(true)
    expect(write).toHaveBeenCalledTimes(1)
    // stragglers and the grace timer stay silent after the flush
    release.loaded()
    fireGrace()
    expect(write).toHaveBeenCalledTimes(1)
  })
})
