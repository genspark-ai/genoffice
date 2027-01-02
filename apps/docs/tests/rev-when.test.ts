import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { revWhen } from '../src/renderer/editor/margin-annotations'
import { getLang, setModuleLang } from '../src/renderer/i18n/locale'

const NOW = Date.parse('2027-01-02T12:00:00Z')
const minutesAgo = (min: number) => new Date(NOW - min * 60_000).toISOString()

describe('revWhen', () => {
  const lang = getLang()
  beforeEach(() => {
    setModuleLang('en')
    vi.useFakeTimers()
    vi.setSystemTime(NOW)
  })
  afterEach(() => {
    vi.useRealTimers()
    setModuleLang(lang)
  })

  it('says minutes, hours and days away from the unit boundaries', () => {
    expect(revWhen(minutesAgo(0))).toBe('this minute')
    expect(revWhen(minutesAgo(5))).toBe('5 minutes ago')
    expect(revWhen(minutesAgo(100))).toBe('2 hours ago')
    expect(revWhen(minutesAgo(3 * 24 * 60))).toBe('3 days ago')
  })

  it('moves to days when the hours round up to 24', () => {
    expect(revWhen(minutesAgo(1410))).toBe('23 hours ago')
    expect(revWhen(minutesAgo(1411))).toBe('yesterday')
    expect(revWhen(minutesAgo(1439))).toBe('yesterday')
    expect(revWhen(new Date(NOW + 1430 * 60_000).toISOString())).toBe('tomorrow')
  })
})
