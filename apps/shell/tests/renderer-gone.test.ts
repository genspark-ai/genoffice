import { describe, expect, it, vi } from 'vitest'
import { handleRendererGone, isUnexpectedGone } from '../src/main/renderer-gone'
import type { RendererGoneDeps } from '../src/main/renderer-gone'

const deps = (over: Partial<RendererGoneDeps> = {}) => {
  const calls = {
    recorded: [] as { name: string; data: unknown }[],
    asked: [] as { message: string; detail: string; buttons: string[] }[],
    closed: [] as number[],
    reopened: [] as string[],
  }
  const d: RendererGoneDeps = {
    describe: () => ({ kind: 'docs', title: 'Report.docx', filePath: '/tmp/Report.docx' }),
    record: async (name, data) => {
      calls.recorded.push({ name, data })
    },
    ask: async (options) => {
      calls.asked.push(options)
      return 0
    },
    closeTab: (id) => {
      calls.closed.push(id)
    },
    reopen: (path) => {
      calls.reopened.push(path)
    },
    t: (key, params) => (params ? `${key} ${JSON.stringify(params)}` : key),
    now: () => 1_700_000_000_000,
    ...over,
  }
  return { d, calls }
}

describe('a document renderer that is gone', () => {
  it('ignores a renderer ended on purpose', async () => {
    expect(isUnexpectedGone('clean-exit')).toBe(false)
    const { d, calls } = deps()
    expect(await handleRendererGone(7, { reason: 'clean-exit', exitCode: 0 }, d)).toBe('ignored')
    expect(calls.asked).toHaveLength(0)
    expect(calls.closed).toHaveLength(0)
  })

  it('ignores a renderer that shows no document tab (Home, a tab already closed)', async () => {
    const { d, calls } = deps({ describe: () => null })
    expect(await handleRendererGone(7, { reason: 'oom', exitCode: -1 }, d)).toBe('ignored')
    expect(calls.recorded).toHaveLength(0)
    expect(calls.asked).toHaveLength(0)
  })

  it('records the loss, says why, and reopens the file through the open path', async () => {
    const { d, calls } = deps()
    expect(await handleRendererGone(7, { reason: 'oom', exitCode: -536870904 }, d)).toBe('reopened')
    expect(calls.recorded).toHaveLength(1)
    expect(calls.recorded[0]!.name).toBe('renderer-gone-1700000000000.json')
    expect(calls.recorded[0]!.data).toMatchObject({
      reason: 'oom',
      exitCode: -536870904,
      document: { kind: 'docs', title: 'Report.docx', filePath: '/tmp/Report.docx' },
    })
    expect(calls.asked[0]!.detail).toContain('"title":"Report.docx"')
    expect(calls.asked[0]!.detail).toContain('"reason":"oom"')
    expect(calls.asked[0]!.buttons).toEqual(['rendererGoneReopen', 'watchdogClose'])
    // the blank tab goes before the fresh one opens
    expect(calls.closed).toEqual([7])
    expect(calls.reopened).toEqual(['/tmp/Report.docx'])
  })

  it('only closes the tab when the user picks Close', async () => {
    const { d, calls } = deps({ ask: async () => 1 })
    expect(await handleRendererGone(7, { reason: 'crashed', exitCode: 11 }, d)).toBe('closed')
    expect(calls.closed).toEqual([7])
    expect(calls.reopened).toHaveLength(0)
  })

  it('offers only Close for a document without a file', async () => {
    const { d, calls } = deps({ describe: () => ({ kind: 'docs', title: 'Untitled' }) })
    expect(await handleRendererGone(7, { reason: 'killed', exitCode: 9 }, d)).toBe('closed')
    expect(calls.asked[0]!.buttons).toEqual(['watchdogClose'])
    expect(calls.reopened).toHaveLength(0)
  })

  it('still prompts when the record cannot be written, and still clears the tab when the prompt fails', async () => {
    const record = vi.fn(async () => {
      throw new Error('disk full')
    })
    const ask = vi.fn(async (): Promise<number> => {
      throw new Error('no window')
    })
    const { d, calls } = deps({ record, ask })
    expect(await handleRendererGone(7, { reason: 'oom', exitCode: -1 }, d)).toBe('closed')
    expect(ask).toHaveBeenCalledOnce()
    expect(calls.closed).toEqual([7])
    expect(calls.reopened).toHaveLength(0)
  })
  it('names the task limit instead of memory and stops defaulting to Reopen (genoffice#3215)', async () => {
    const asked: { detail: string; defaultId: number }[] = []
    const { d, calls } = deps({
      taskLimit: () => ({ limit: 128 }),
      ask: async (options) => {
        asked.push(options)
        return 1
      },
    })
    expect(await handleRendererGone(7, { reason: 'launch-failed', exitCode: 1002 }, d)).toBe(
      'closed',
    )
    expect(asked[0]!.detail).toContain('rendererGoneTaskLimit')
    expect(asked[0]!.detail).toContain('"limit":128')
    expect(asked[0]!.defaultId).toBe(1)
    expect(calls.recorded[0]!.data).toMatchObject({ taskLimit: { limit: 128 } })
    expect(calls.reopened).toHaveLength(0)
  })

  it('keeps the memory wording when no limit is hit or Electron reports memory', async () => {
    const quiet = deps({ taskLimit: () => null })
    await handleRendererGone(7, { reason: 'crashed', exitCode: 5 }, quiet.d)
    expect(quiet.calls.asked[0]!.detail).toContain('rendererGoneBody')
    const oom = deps({ taskLimit: () => ({ limit: 128 }) })
    await handleRendererGone(7, { reason: 'oom', exitCode: -1 }, oom.d)
    expect(oom.calls.asked[0]!.detail).toContain('rendererGoneBody')
  })

  it('checks the limit for a lost renderer that shows no document, so the log has it', async () => {
    let checks = 0
    const { d } = deps({
      describe: () => null,
      taskLimit: () => {
        checks++
        return null
      },
    })
    await handleRendererGone(7, { reason: 'crashed', exitCode: 5 }, d)
    expect(checks).toBe(1)
  })
})
