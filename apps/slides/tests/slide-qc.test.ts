/**
 * Post-generation layout QC helpers:
 *  - generatedPageRange / mergeQcPages: which pages a landing marks for QC (incl. insert_at shifting)
 *  - createSlideFixSkill: tool allowlist wraps the full slides skill without losing the executor
 */
import { describe, it, expect } from 'vitest'
import type { AgentStreamRequest, AgentTransport } from '@genoffice/agent-core'
import {
  generatedPageRange,
  mergeQcPages,
  createSlideFixSkill,
  isUnsupportedImageInputError,
  lookIsClean,
  boundedFix,
  QC_FIX_REFUSAL,
  QC_LAST_FIX_NOTE,
  isQcEnabled,
  qcGaveNoVerdict,
  qcSlidePage,
  settingsSupportVision,
} from '../src/renderer/ai/slide-qc'
import { defaultAiSettings, type AiProviderId } from '@genoffice/ai-provider'
import type { DeckAccess } from '../src/renderer/ai/slides-skill'

const access: DeckAccess = {
  getSlides: () => [],
  getCurrent: () => 0,
  getSelectedIds: () => [],
  applySlide: () => {},
  applyDeck: () => {},
  fitWidthPx: 1280,
}

describe('generatedPageRange', () => {
  it('replace covers the whole deck', () => {
    expect(generatedPageRange('replace', { pages: 3 })).toEqual([0, 1, 2])
  })

  it('append covers only the new tail', () => {
    expect(generatedPageRange('append', { pages: 5, appendedFrom: 3 })).toEqual([3, 4])
  })

  it('replace_at / insert_at cover the single touched page', () => {
    expect(generatedPageRange('replace_at', { pages: 5, insertedIndex: 2 })).toEqual([2])
    expect(generatedPageRange('insert_at', { pages: 5, insertedIndex: 0 })).toEqual([0])
  })

  it('missing insertedIndex yields nothing', () => {
    expect(generatedPageRange('insert_at', { pages: 5 })).toEqual([])
  })
})

describe('mergeQcPages', () => {
  it('replace discards earlier pendings', () => {
    expect(mergeQcPages([7, 8], 'replace', { pages: 2 })).toEqual([0, 1])
  })

  it('append unions and dedupes', () => {
    expect(mergeQcPages([1, 3], 'append', { pages: 5, appendedFrom: 3 })).toEqual([1, 3, 4])
  })

  it('insert_at shifts pendings at/after the insertion point', () => {
    expect(mergeQcPages([1, 3], 'insert_at', { pages: 5, insertedIndex: 2 })).toEqual([1, 2, 4])
  })

  it('replace_at adds the page without shifting', () => {
    expect(mergeQcPages([1], 'replace_at', { pages: 5, insertedIndex: 3 })).toEqual([1, 3])
  })
})

describe('createSlideFixSkill', () => {
  it('exposes only execute_slide_script', () => {
    const skill = createSlideFixSkill(access)
    expect(skill.tools.map((t) => t.name)).toEqual(['execute_slide_script'])
  })

  it('delegates execution to the slides executor', async () => {
    const one: DeckAccess = {
      ...access,
      getSlides: () => [
        {
          widthPx: 1280,
          heightPx: 720,
          nodes: [],
        } as never,
      ],
    }
    const skill = createSlideFixSkill(one)
    const r = await skill.executeTool({ id: 't1', name: 'read_slide', input: { slideIndex: 0 } })
    expect(r.isError).toBeFalsy()
    expect(r.output).toContain('Canvas 1280×720px')
  })

  it('uses a geometry-only prompt when no screenshot can be sent', () => {
    const skill = createSlideFixSkill(access, false)
    expect(skill.systemPrompt).toContain('NO rendered screenshot is attached')
    expect(skill.systemPrompt).toContain('DO NOT judge or change contrast')
  })
})

describe('isQcEnabled', () => {
  it("localStorage 'ai-slides-qc'='0' is the kill switch", () => {
    localStorage.removeItem('ai-slides-qc')
    expect(isQcEnabled()).toBe(true)
    localStorage.setItem('ai-slides-qc', '0')
    expect(isQcEnabled()).toBe(false)
    localStorage.removeItem('ai-slides-qc')
  })
})

describe('vision capability fallback', () => {
  it('sends MiniMax-M3 screenshots while keeping MiniMax-M2.7 text-only', () => {
    const settings = { ...defaultAiSettings(), provider: 'minimax' as const }
    settings.providers.minimax.model = 'MiniMax-M3'
    expect(settingsSupportVision(settings)).toBe(true)
    settings.providers.minimax.model = 'MiniMax-M2.7'
    expect(settingsSupportVision(settings)).toBe(false)
  })

  it('uses the selected model when a provider mixes text and vision models', () => {
    const withProvider = (provider: AiProviderId) => ({ ...defaultAiSettings(), provider })
    const deepseek = withProvider('deepseek')
    expect(settingsSupportVision(deepseek)).toBe(false)
    deepseek.providers.deepseek.model = 'deepseek-flash'
    expect(settingsSupportVision(deepseek)).toBe(true)
    expect(settingsSupportVision(withProvider('glm'))).toBe(false)
    expect(settingsSupportVision(withProvider('gemini'))).toBe(true)
  })

  it('does not send screenshots to text-only models under a vision-capable provider', () => {
    const settings = defaultAiSettings()
    settings.providers.genspark.model = 'deep-seek-v4-flash'
    expect(settingsSupportVision(settings)).toBe(false)
    settings.providers.genspark.model = 'claude-opus-4-7'
    expect(settingsSupportVision(settings)).toBe(true)
  })

  it('recognizes image-capability errors from optimistic custom endpoints', () => {
    expect(isUnsupportedImageInputError('This model does not support image')).toBe(true)
    expect(isUnsupportedImageInputError('Vision input is not supported by this model')).toBe(true)
    expect(isUnsupportedImageInputError('HTTP 500: temporary provider failure')).toBe(false)
  })

  it('skips the model entirely when a geometry-only page passes the deterministic audit', async () => {
    let streamed = false
    const transport: AgentTransport = {
      stream: () => {
        streamed = true
        return { cancel: () => {} }
      },
    }
    const one: DeckAccess = {
      ...access,
      getSlides: () => [
        {
          widthPx: 1280,
          heightPx: 720,
          scale: 1,
          nodes: [],
        } as never,
      ],
    }
    const result = await qcSlidePage({
      access: one,
      transport,
      pageIndex: 0,
      screenshot: null,
    })
    expect(result).toMatchObject({ ok: true, edited: false, reply: 'OK' })
    expect(streamed).toBe(false)
  })

  const blank: DeckAccess = {
    ...access,
    getSlides: () => [{ widthPx: 1280, heightPx: 720, scale: 1, nodes: [] } as never],
  }
  const shot = { mediaType: 'image/png', data: 'AAAA' } as never
  /** a transport that answers each request with the next reply and keeps what it was asked */
  const scripted = (replies: string[]) => {
    const asked: AgentStreamRequest[] = []
    const transport: AgentTransport = {
      stream: (next, callbacks) => {
        asked.push(next)
        queueMicrotask(() => {
          callbacks.onDelta(replies[asked.length - 1] ?? 'OK')
          callbacks.onDone()
        })
        return { cancel: () => {} }
      },
    }
    return { transport, asked }
  }
  const textOf = (r: AgentStreamRequest | undefined) => {
    const message = r?.messages[0]
    return message?.role === 'user' ? message.text : ''
  }

  it('a page the audit measured nothing on is only looked at: the picture, no inventory, no tools', async () => {
    const { transport, asked } = scripted(['"OK".'])
    const result = await qcSlidePage({ access: blank, transport, pageIndex: 0, screenshot: shot })
    expect(result).toMatchObject({ ok: true, edited: false, reply: 'OK' })
    expect(asked).toHaveLength(1)
    expect(asked[0]!.tools ?? []).toEqual([])
    expect(asked[0]!.system).toContain('What you are unsure of is not a defect')
    expect(asked[0]!.system).toContain('- unreadable contrast')
    expect(textOf(asked[0])).not.toContain('Element inventory')
  })

  it('what the look found is what the fix is asked to fix, with the design left as it is', async () => {
    const { transport, asked } = scripted([
      'The caption runs over the photo at the bottom right',
      'OK',
    ])
    await qcSlidePage({ access: blank, transport, pageIndex: 0, screenshot: shot })
    expect(asked).toHaveLength(2)
    const fix = asked[1]!
    expect((fix.tools ?? []).map((t) => t.name)).toEqual(['execute_slide_script'])
    expect(fix.system).toContain('The design is not yours to change')
    expect(fix.system).not.toMatch(/professional polish|visual hierarchy|rebalance/)
    expect(textOf(fix)).toContain('- The caption runs over the photo at the bottom right')
    expect(textOf(fix)).toContain('Fix these and only these')
    expect(textOf(fix)).toContain('Element inventory')
    expect(textOf(fix)).not.toContain('Deck style')
  })

  const scriptCall = (name = 'execute_slide_script') => ({ id: 'c', name, input: {} }) as never
  const measured =
    'applied\n<layout-audit>⚠️ Found 1 issue(s):\n- Overlap: a and b\n→ Immediately write another execute_slide_script to fix these issues. At most 2 fix rounds.\n</layout-audit>'
  const clean =
    'applied\n<layout-audit>✅ Passed: no overlap/out-of-bounds/text overflow.</layout-audit>'

  it('a page takes one fix: a second script after one that left the audit clean is refused', async () => {
    const ran: string[] = []
    // the first script fails and changes nothing, the second changes the page
    const outcomes = [
      { output: 'script error', isError: true, mutated: false, summary: '' },
      { output: clean, mutated: true, summary: '' },
    ]
    const guarded = boundedFix(async (c) => {
      ran.push(c.name)
      return outcomes[Math.min(ran.length - 1, outcomes.length - 1)]!
    })
    expect((await guarded(scriptCall())).isError).toBe(true)
    expect((await guarded(scriptCall())).mutated).toBe(true)
    const third = await guarded(scriptCall())
    expect(third).toMatchObject({ output: QC_FIX_REFUSAL, isError: true, mutated: false })
    expect(ran).toHaveLength(2)
    // reading the page is still allowed
    await guarded(scriptCall('read_slide'))
    expect(ran).toHaveLength(3)
  })

  it('a fix the audit still measures a defect after takes one more script, and is not asked for a third', async () => {
    let ran = 0
    const guarded = boundedFix(async () => {
      ran += 1
      return { output: measured, mutated: true, summary: '' }
    })
    const first = await guarded(scriptCall())
    expect(first.output).toContain('Immediately write another execute_slide_script')
    const second = await guarded(scriptCall())
    expect(second.mutated).toBe(true)
    expect(second.output).toContain('- Overlap: a and b')
    expect(second.output).toContain(QC_LAST_FIX_NOTE)
    expect(second.output).not.toContain('Immediately write another')
    expect(await guarded(scriptCall())).toMatchObject({ output: QC_FIX_REFUSAL, isError: true })
    expect(ran).toBe(2)
  })

  it('a script that failed has spent a turn: the one after it is the last and is told so', async () => {
    const outcomes = [
      { output: 'script error', isError: true, mutated: false, summary: '' },
      { output: measured, mutated: true, summary: '' },
    ]
    let ran = 0
    const guarded = boundedFix(async () => outcomes[Math.min(ran++, 1)]!)
    expect((await guarded(scriptCall())).isError).toBe(true)
    const second = await guarded(scriptCall())
    expect(second.output).toContain(QC_LAST_FIX_NOTE)
    expect(second.output).not.toContain('Immediately write another')
    expect(await guarded(scriptCall())).toMatchObject({ output: QC_FIX_REFUSAL, isError: true })
    expect(ran).toBe(2)
  })

  it('a look stopped by the user fixes nothing, whatever it had said so far', async () => {
    const stop = new AbortController()
    const asked: AgentStreamRequest[] = []
    const transport: AgentTransport = {
      stream: (next, callbacks) => {
        asked.push(next)
        queueMicrotask(() => {
          callbacks.onDelta('The caption runs over the photo')
          stop.abort()
          callbacks.onDone()
        })
        return { cancel: () => {} }
      },
    }
    const result = await qcSlidePage({
      access: blank,
      transport,
      pageIndex: 0,
      screenshot: shot,
      signal: stop.signal,
    })
    expect(asked).toHaveLength(1)
    expect(result).toMatchObject({ edited: false, reply: '' })
  })

  it('reads OK however it is dressed, and nothing else as OK', () => {
    for (const ok of ['OK', 'ok.', ' "OK" ', 'Ok!']) expect(lookIsClean(ok)).toBe(true)
    for (const no of ['OK, but the title is clipped', 'The title is clipped', ''])
      expect(lookIsClean(no)).toBe(false)
  })

  it('a look that ends at the output cap with nothing said is taken once more, and its answer is the verdict', async () => {
    let asked = 0
    const transport: AgentTransport = {
      stream: (_next, callbacks) => {
        asked++
        queueMicrotask(() => {
          if (asked === 1) callbacks.onStopReason?.('max_tokens')
          else callbacks.onDelta('OK')
          callbacks.onDone()
        })
        return { cancel: () => {} }
      },
    }
    const result = await qcSlidePage({ access: blank, transport, pageIndex: 0, screenshot: shot })
    expect(asked).toBe(2)
    expect(result).toMatchObject({ edited: false, reply: 'OK' })
    expect(qcGaveNoVerdict(result)).toBe(false)
  })

  it('a check that ends at the output cap twice with nothing said is no verdict on the page', async () => {
    let asked = 0
    const transport: AgentTransport = {
      stream: (_next, callbacks) => {
        asked++
        queueMicrotask(() => {
          callbacks.onStopReason?.('max_tokens')
          callbacks.onDone()
        })
        return { cancel: () => {} }
      },
    }
    const one: DeckAccess = {
      ...access,
      getSlides: () => [{ widthPx: 1280, heightPx: 720, scale: 1, nodes: [] } as never],
    }
    const result = await qcSlidePage({
      access: one,
      transport,
      pageIndex: 0,
      screenshot: { mediaType: 'image/png', data: 'AAAA' } as never,
    })
    expect(asked).toBe(2)
    expect(result).toMatchObject({ edited: false, reply: '', truncated: true })
    expect(qcGaveNoVerdict(result)).toBe(true)
    // a page it did change before the cap keeps its edits and is reported as fixed
    expect(qcGaveNoVerdict({ truncated: true, edited: true })).toBe(false)
    expect(qcGaveNoVerdict({ edited: false })).toBe(false)
  })

  it('runs an audited geometry issue without attaching an image', async () => {
    let request: AgentStreamRequest | undefined
    const transport: AgentTransport = {
      stream: (next, callbacks) => {
        request = next
        queueMicrotask(() => {
          callbacks.onDelta('OK')
          callbacks.onDone()
        })
        return { cancel: () => {} }
      },
    }
    const one: DeckAccess = {
      ...access,
      getSlides: () => [
        {
          widthPx: 1280,
          heightPx: 720,
          scale: 1,
          nodes: [
            {
              type: 'picture',
              sourceId: 'picture-1',
              // off the slide entirely: a picture merely crossing an edge is a bleed, not an issue
              box: { x: 1300, y: 20, w: 100, h: 100, rotationDeg: 0 },
            },
          ],
        } as never,
      ],
    }
    const result = await qcSlidePage({
      access: one,
      transport,
      pageIndex: 0,
      screenshot: null,
    })
    expect(result.error).toBeUndefined()
    const message = request?.messages[0]
    expect(message).toMatchObject({ role: 'user' })
    expect(message).not.toHaveProperty('images')
    expect(request?.system).toContain('NO rendered screenshot is attached')
    expect(message?.role === 'user' ? message.text : '').toContain('No image is attached')
  })
})
