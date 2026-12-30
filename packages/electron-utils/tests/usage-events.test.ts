import { afterEach, describe, expect, it, vi } from 'vitest'
import { reportUsage, setUsageReporter } from '../src/usage-events'

afterEach(() => setUsageReporter(null))

describe('usage events', () => {
  it('hands the event name to the registered reporter', () => {
    const report = vi.fn()
    setUsageReporter(report)
    reportUsage('narrated_video_generate')
    expect(report).toHaveBeenCalledExactlyOnceWith('narrated_video_generate')
  })

  it('sends nothing when no reporter is registered', () => {
    expect(() => reportUsage('short_film_generate')).not.toThrow()
  })
})
