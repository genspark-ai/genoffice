import { describe, expect, it } from 'vitest'
import { addTokenUsage, cacheHitPercent, formatTokenCount, usageTipLines } from '../src/AiUsageChip'
import { AI_USAGE_LABELS } from '../src/strings-ai-usage'

describe('formatTokenCount', () => {
  it('keeps small counts verbatim', () => {
    expect(formatTokenCount(0)).toBe('0')
    expect(formatTokenCount(999)).toBe('999')
  })

  it('abbreviates thousands and millions', () => {
    expect(formatTokenCount(1000)).toBe('1k')
    expect(formatTokenCount(1234)).toBe('1.2k')
    expect(formatTokenCount(1234567)).toBe('1.2M')
    expect(formatTokenCount(2_000_000)).toBe('2M')
  })
})

describe('addTokenUsage', () => {
  it('sums both sides across turns', () => {
    expect(
      addTokenUsage(addTokenUsage(undefined, { inputTokens: 100, outputTokens: 10 }), {
        inputTokens: 250,
        outputTokens: 35,
      }),
    ).toEqual({ inputTokens: 350, outputTokens: 45 })
  })

  it('keeps sides the provider never reported absent instead of zeroing them', () => {
    expect(addTokenUsage(undefined, { inputTokens: 5 })).toEqual({ inputTokens: 5 })
    expect(addTokenUsage({ inputTokens: 5 }, { outputTokens: 7 })).toEqual({
      inputTokens: 5,
      outputTokens: 7,
    })
  })

  it('does not mutate the accumulator', () => {
    const prev = { inputTokens: 1, outputTokens: 1 }
    addTokenUsage(prev, { inputTokens: 2, outputTokens: 2 })
    expect(prev).toEqual({ inputTokens: 1, outputTokens: 1 })
  })
})

describe('AI_USAGE_LABELS', () => {
  it('covers every ui language', () => {
    expect(Object.keys(AI_USAGE_LABELS).length).toBeGreaterThanOrEqual(21)
    for (const [lang, labels] of Object.entries(AI_USAGE_LABELS)) {
      expect(labels.runTitle.length, lang).toBeGreaterThan(0)
      expect(labels.sessionTitle.length, lang).toBeGreaterThan(0)
      expect(labels.cacheHit, lang).toContain('{pct}')
    }
  })
})

describe('cacheHitPercent', () => {
  it('is the cached share of the input', () => {
    expect(cacheHitPercent({ inputTokens: 1000, cacheReadTokens: 820 })).toBe(82)
    expect(cacheHitPercent({ inputTokens: 1000, cacheReadTokens: 0 })).toBe(0)
  })

  it('is unknown when the provider reports no cache figure', () => {
    expect(cacheHitPercent({ inputTokens: 1000 })).toBeNull()
    expect(cacheHitPercent({ cacheReadTokens: 5 })).toBeNull()
  })

  it('sums cache figures across turns', () => {
    expect(
      addTokenUsage(
        { inputTokens: 100, cacheReadTokens: 0, cacheWriteTokens: 90 },
        { inputTokens: 120, cacheReadTokens: 90 },
      ),
    ).toEqual({ inputTokens: 220, cacheReadTokens: 90, cacheWriteTokens: 90 })
  })
})

describe('usageTipLines', () => {
  const labels = AI_USAGE_LABELS.en

  it('explains the request and adds nothing while the conversation is that one request', () => {
    const usage = { inputTokens: 50_100, outputTokens: 504 }
    expect(usageTipLines(usage, usage, labels)).toEqual({
      request: 'This request: 50.1k input · 504 output tokens',
      detail: undefined,
    })
  })

  it('adds the conversation total from the second request on', () => {
    const tip = usageTipLines(
      { inputTokens: 12_000, outputTokens: 300 },
      { inputTokens: 62_100, outputTokens: 804 },
      labels,
    )
    expect(tip.detail).toBe('This conversation so far: 62.1k input · 804 output tokens')
  })

  it('puts the cache share on its own line above the conversation total', () => {
    const tip = usageTipLines(
      { inputTokens: 1000, outputTokens: 20, cacheReadTokens: 250 },
      { inputTokens: 3000, outputTokens: 60 },
      labels,
    )
    expect(tip.request).toBe('This request: 1k input · 20 output tokens')
    expect(tip.detail).toBe('25% from cache\nThis conversation so far: 3k input · 60 output tokens')
  })

  it('marks a side the provider never reported', () => {
    expect(usageTipLines({ inputTokens: 1000 }, undefined, labels).request).toBe(
      'This request: 1k input · — output tokens',
    )
  })

  it('has both lines, with both counts, in every language', () => {
    for (const l of Object.values(AI_USAGE_LABELS)) {
      for (const line of [l.requestTip, l.conversationTip]) {
        expect(line).toContain('{in}')
        expect(line).toContain('{out}')
      }
    }
  })
})
