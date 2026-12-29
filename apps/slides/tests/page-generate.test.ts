import { DEFAULT_MAX_OUTPUT_TOKENS } from '@genoffice/ai-provider/browser'
import { describe, expect, it, vi } from 'vitest'
import {
  generatePage,
  PAGE_MAX_OUTPUT_TOKENS,
  pageOutputCap,
  pagePromptVariant,
  pageRequestsWithCap,
  type PageGenDeps,
} from '../src/renderer/ai/page-generate'
import type { LocalPageResult } from '../src/shared/ipc'

/** an answer the output cap cut off: nothing written, or the head of a spec */
const cut = (text = '') => ({ cut: text })

function run(
  outputs: Array<string | null | { cut: string }>,
  builds: Record<string, LocalPageResult>,
) {
  const asked: string[] = []
  const deps: PageGenDeps = {
    llm: async (user) => {
      asked.push(user)
      const text = outputs[asked.length - 1]
      if (text && typeof text === 'object')
        return text.cut
          ? { ok: true, text: text.cut, truncated: true }
          : { ok: false, error: 'empty', truncated: true }
      return text ? { ok: true, text } : { ok: false, error: 'stream closed' }
    },
    build: async (spec) => builds[spec] ?? { ok: false, error: 'no JSON object found' },
    emptyOutputError: 'empty',
    unknownError: 'unknown',
  }
  return generatePage('PAGE', deps).then((result) => ({ result, asked }))
}

const overlap = 'Overlap: element 1"A" and element 2"B" intersect by 40×30px'

describe('generatePage', () => {
  it('asks once when the page builds clean', async () => {
    const { result, asked } = await run(['v1'], { v1: { ok: true, marker: 'm1' } })
    expect(result.marker).toBe('m1')
    expect(asked).toEqual(['PAGE'])
  })

  it('sends the defects, the measured heights and the spec back once, and keeps the better page', async () => {
    const { result, asked } = await run(['v1', 'v2'], {
      v1: {
        ok: true,
        marker: 'm1',
        issues: [overlap],
        notes: ['element 1: its text needs 96px of height at 300px wide, the spec gave 40px'],
      },
      v2: { ok: true, marker: 'm2' },
    })
    expect(result.marker).toBe('m2')
    expect(asked).toHaveLength(2)
    expect(asked[1]).toContain(`- ${overlap}`)
    expect(asked[1]).toContain('needs 96px of height')
    expect(asked[1]).toContain('Previous spec:\nv1\n')
  })

  describe('a few measured defects', () => {
    const v1 = '{"elements":[{"type":"text","h":40}]}'
    const patch = '{"changes":[{"element":0,"set":{"h":96}}]}'
    const patched = '{"elements":[{"type":"text","h":96}]}'
    const first = { ok: true, marker: 'm1', issues: [overlap], notes: ['n'], patchFirst: true }

    it('are answered with a patch, applied to the first spec and built', async () => {
      const { result, asked } = await run([v1, patch], {
        [v1]: first,
        [patched]: { ok: true, marker: 'm2' },
      })
      expect(result.marker).toBe('m2')
      expect(asked).toHaveLength(2)
      expect(asked[1]).toContain('Do not write the spec again')
      expect(asked[1]).toContain(`Previous spec:\n${v1}\n`)
    })

    it('get the spec written again when the patch does not clear them, from the better page', async () => {
      const left = 'Text overflow: element 0 exceeds the box height by 8px'
      const { result, asked } = await run([v1, patch, 'v3'], {
        [v1]: { ...first, issues: [overlap, left] },
        [patched]: { ok: true, marker: 'm2', issues: [left] },
        v3: { ok: true, marker: 'm3' },
      })
      expect(result.marker).toBe('m3')
      expect(asked[2]).toContain('Return the whole corrected spec JSON')
      expect(asked[2]).toContain(`Previous spec:\n${patched}\n`)
      expect(asked[2]).not.toContain(overlap)
    })

    it('get the spec written again when the patch cannot be used', async () => {
      for (const answer of [
        'not a patch',
        '{"changes":[{"element":9,"set":{"h":1}}]}',
        null,
        cut(),
      ]) {
        const { result, asked } = await run([v1, answer, 'v3'], {
          [v1]: first,
          v3: { ok: true, marker: 'm3' },
        })
        expect(result.marker).toBe('m3')
        expect(asked[2]).toContain(`Previous spec:\n${v1}\n`)
      }
    })

    it('keep the first page when neither round does better', async () => {
      const { result, asked } = await run([v1, patch, 'v3'], {
        [v1]: first,
        [patched]: { ok: true, marker: 'm2', issues: [overlap, overlap] },
        v3: { ok: true, marker: 'm3', issues: [overlap] },
      })
      expect(result.marker).toBe('m1')
      expect(asked).toHaveLength(3)
      expect(asked[2]).toContain(`Previous spec:\n${v1}\n`)
    })
  })

  it('keeps the first page when the corrected one is no better or does not build', async () => {
    const first = { ok: true, marker: 'm1', issues: [overlap] }
    const same = await run(['v1', 'v2'], {
      v1: first,
      v2: {
        ok: true,
        marker: 'm2',
        issues: ['Out of bounds: element 3"C" 20px past the right edge'],
      },
    })
    expect(same.result.marker).toBe('m1')
    const broken = await run(['v1', 'not json'], { v1: first })
    expect(broken.result.marker).toBe('m1')
    expect(broken.asked).toHaveLength(2)
    const silent = await run(['v1', null], { v1: first })
    expect(silent.result.marker).toBe('m1')
  })

  it('still repairs a rejected spec once, then the defects of the one that built', async () => {
    const { result, asked } = await run(['bad', 'v1', 'v2'], {
      v1: { ok: true, marker: 'm1', issues: [overlap] },
      v2: { ok: true, marker: 'm2' },
    })
    expect(asked[1]).toContain('Your previous output was rejected: no JSON object found.')
    expect(result.marker).toBe('m2')
    expect(asked).toHaveLength(3)
  })

  it('gives up after two rejected specs', async () => {
    const { result, asked } = await run(['bad', 'worse', 'v1'], { v1: { ok: true, marker: 'm1' } })
    expect(result).toEqual({ ok: false, error: 'no JSON object found' })
    expect(asked).toHaveLength(2)
  })

  it('asks again for an answer the output cap cut off, as that and not as a rejected spec', async () => {
    const { result, asked } = await run([cut(), 'v2'], { v2: { ok: true, marker: 'm2' } })
    expect(result.marker).toBe('m2')
    expect(asked[1]).toContain('reached the output limit before the spec was complete')
    expect(asked[1]).not.toContain('was rejected')
  })

  it('never builds the head of a spec the cap cut off', async () => {
    const built: string[] = []
    const deps: PageGenDeps = {
      llm: async () => ({ ok: true, text: '{"elements":[', truncated: true }),
      build: async (spec) => {
        built.push(spec)
        return { ok: false, error: 'invalid JSON' }
      },
      emptyOutputError: 'empty',
      unknownError: 'unknown',
    }
    const result = await generatePage('PAGE', deps)
    expect(built).toEqual([])
    expect(result).toEqual({
      ok: false,
      error: 'the answer reached the output limit before the spec was complete',
    })
  })

  it('keeps the page it has when the corrected spec is cut off', async () => {
    const { result, asked } = await run(['v1', cut('{"elements":[')], {
      v1: { ok: true, marker: 'm1', issues: [overlap] },
    })
    expect(result.marker).toBe('m1')
    expect(asked).toHaveLength(2)
  })

  it('spends three requests on a page at the most: the spec, one in its place, one repair', async () => {
    const { result, asked } = await run([null, 'v2', 'v3', 'v4'], {
      v2: { ok: true, marker: 'm2', issues: [overlap] },
      v3: { ok: true, marker: 'm3', issues: [overlap] },
      v4: { ok: true, marker: 'm4' },
    })
    expect(asked).toHaveLength(3)
    expect(result.marker).toBe('m2')
  })

  it('gives a page up after two answers that could not be used', async () => {
    const { result, asked } = await run([null, null, 'v3'], { v3: { ok: true, marker: 'm3' } })
    expect(asked).toHaveLength(2)
    expect(result.ok).toBe(false)
  })

  it('does not wait out the pause after a failed request when the run was stopped', async () => {
    let stopped = false
    const started = Date.now()
    const result = await generatePage('PAGE', {
      llm: async () => {
        stopped = true
        return { ok: false, error: 'network' }
      },
      build: async () => ({ ok: true, marker: 'm' }),
      aborted: () => stopped,
      failedRequestDelayMs: 5000,
      emptyOutputError: 'empty',
      unknownError: 'unknown',
    })
    expect(result.ok).toBe(false)
    expect(Date.now() - started).toBeLessThan(1000)
  })

  it('pauses after a patch request that failed, before the spec is asked for again', async () => {
    const times: number[] = []
    const answers = [
      { ok: true, text: 'v1' },
      { ok: false, error: 'overloaded' },
      { ok: true, text: 'v3' },
    ]
    const builds: Record<string, LocalPageResult> = {
      v1: { ok: true, marker: 'm1', issues: [overlap], patchFirst: true },
      v3: { ok: true, marker: 'm3' },
    }
    const result = await generatePage('PAGE', {
      llm: async () => {
        times.push(Date.now())
        return answers[times.length - 1]!
      },
      build: async (spec) => builds[spec]!,
      failedRequestDelayMs: 60,
      emptyOutputError: 'empty',
      unknownError: 'unknown',
    })
    expect(result.marker).toBe('m3')
    expect(times[2]! - times[1]!).toBeGreaterThanOrEqual(50)
  })

  it('the repair speaks of the kind of spec the page was asked for', async () => {
    const builds = {
      v1: { ok: true, marker: 'm1', issues: [overlap] },
      v2: { ok: true, marker: 'm2' },
    }
    const ask = async (variant?: 'full' | 'flat') => {
      const asked: string[] = []
      await generatePage('PAGE', {
        llm: async (user) => {
          asked.push(user)
          return { ok: true, text: asked.length === 1 ? 'v1' : 'v2' }
        },
        build: async (spec) => builds[spec as 'v1' | 'v2'],
        ...(variant ? { variant } : {}),
        emptyOutputError: 'empty',
        unknownError: 'unknown',
      })
      return asked[1]!
    }
    // a flat page has no containers, so its repair does not explain nested element numbers
    expect(await ask()).toContain('"element 3.1" is children[1]')
    expect(await ask('flat')).not.toContain('"element 3.1" is children[1]')
  })

  it('asks for the full page prompt unless the flat one is switched on', () => {
    const store = new Map<string, string>()
    vi.stubGlobal('localStorage', {
      getItem: (k: string) => store.get(k) ?? null,
      setItem: (k: string, v: string) => void store.set(k, v),
    })
    expect(pagePromptVariant()).toBe('full')
    store.set('ai-slides-page-variant', 'flat')
    expect(pagePromptVariant()).toBe('flat')
    store.set('ai-slides-page-variant', 'something else')
    expect(pagePromptVariant()).toBe('full')
    vi.unstubAllGlobals()
  })

  it('asks for more output than the default unless the user set a cap', () => {
    expect(PAGE_MAX_OUTPUT_TOKENS).toBeGreaterThan(DEFAULT_MAX_OUTPUT_TOKENS)
    expect(pageOutputCap({})).toBe(PAGE_MAX_OUTPUT_TOKENS)
    expect(pageOutputCap(null)).toBe(PAGE_MAX_OUTPUT_TOKENS)
    // undefined leaves the request to the settings' own cap
    expect(pageOutputCap({ maxOutputTokens: 8192 })).toBeUndefined()
    expect(pageOutputCap({ maxOutputTokens: 131072 })).toBeUndefined()
  })

  it('asks at the settings cap once a request of the page failed outright', async () => {
    const answers = [{ ok: false, truncated: true }, { ok: false }, { ok: true }]
    const caps: Array<number | undefined> = []
    const ask = pageRequestsWithCap({}, async (_user, cap) => {
      caps.push(cap)
      return answers[caps.length - 1]!
    })
    for (const _ of answers) await ask('PAGE')
    // an answer cut off at the page cap is no reason to lower it; a failed request is
    expect(caps).toEqual([PAGE_MAX_OUTPUT_TOKENS, PAGE_MAX_OUTPUT_TOKENS, undefined])
  })
})
