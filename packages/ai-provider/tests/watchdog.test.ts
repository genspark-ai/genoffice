import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { IPC_STREAM_SILENCE_TIMEOUT_MS, type AgentToolCall } from '@genoffice/agent-core'
import { streamForProvider } from '../src/stream'
import {
  AI_CHAT_RESPONSE_TIMEOUT_MS,
  AI_CONNECT_TIMEOUT_MS,
  AI_IDLE_TIMEOUT_MS,
  AI_WATCHDOG_HEARTBEAT_MS,
  AI_WATCHDOG_MAX_TIMEOUT_MS,
  AiTimeoutError,
  createEndpointWatchdog,
  createStreamWatchdog,
} from '../src/watchdog'

beforeEach(() => {
  vi.useFakeTimers()
})

afterEach(() => {
  vi.useRealTimers()
  vi.unstubAllGlobals()
})

/** promise that rejects when the given signal aborts (models a fetch/body read) */
function abortable(signal: AbortSignal): Promise<never> {
  return new Promise((_, reject) => {
    if (signal.aborted) reject(new Error('aborted'))
    signal.addEventListener('abort', () => reject(new Error('aborted')), { once: true })
  })
}

describe('createStreamWatchdog', () => {
  it('aborts and reports AiTimeoutError when nothing arrives within the connect timeout', async () => {
    const wd = createStreamWatchdog(undefined, 1_000, 5_000)
    const run = wd.guard(() => abortable(wd.signal))
    const result = expect(run).rejects.toBeInstanceOf(AiTimeoutError)
    await vi.advanceTimersByTimeAsync(1_000)
    await result
  })

  it('touch() switches to the idle timeout and re-arms it on every call', async () => {
    const wd = createStreamWatchdog(undefined, 1_000, 2_000)
    const run = wd.guard(() => abortable(wd.signal))
    const result = expect(run).rejects.toBeInstanceOf(AiTimeoutError)
    await vi.advanceTimersByTimeAsync(900)
    wd.touch() // data arrived: idle timeout from now on
    await vi.advanceTimersByTimeAsync(1_900)
    expect(wd.signal.aborted).toBe(false)
    wd.touch()
    await vi.advanceTimersByTimeAsync(1_900)
    expect(wd.signal.aborted).toBe(false)
    await vi.advanceTimersByTimeAsync(100)
    expect(wd.signal.aborted).toBe(true)
    await result
  })

  it('a caller abort propagates and keeps the original error (not AiTimeoutError)', async () => {
    const parent = new AbortController()
    const wd = createStreamWatchdog(parent.signal, 1_000, 1_000)
    const run = wd.guard(() => abortable(wd.signal))
    parent.abort()
    await expect(run).rejects.toThrow('aborted')
  })

  it('an already-aborted caller signal aborts immediately', () => {
    const parent = new AbortController()
    parent.abort()
    const wd = createStreamWatchdog(parent.signal)
    expect(wd.signal.aborted).toBe(true)
  })

  it('success resolves and disposes the timer (no abort after completion)', async () => {
    const wd = createStreamWatchdog(undefined, 1_000, 1_000)
    await expect(wd.guard(() => Promise.resolve('ok'))).resolves.toBe('ok')
    await vi.advanceTimersByTimeAsync(10_000)
    expect(wd.signal.aborted).toBe(false)
  })

  it('non-timeout errors pass through unchanged', async () => {
    const wd = createStreamWatchdog(undefined, 1_000, 1_000)
    await expect(wd.guard(() => Promise.reject(new Error('boom')))).rejects.toThrow('boom')
  })
})

describe('createEndpointWatchdog', () => {
  const pending = (wd: { signal: AbortSignal; guard<T>(run: () => Promise<T>): Promise<T> }) => {
    const run = wd.guard(() => abortable(wd.signal))
    run.catch(() => {})
    return run
  }

  it('keeps the default connect budget when the endpoint sets no idle timeout', async () => {
    const wd = createEndpointWatchdog(undefined, undefined)
    const run = pending(wd)
    await vi.advanceTimersByTimeAsync(AI_CONNECT_TIMEOUT_MS - 1)
    expect(wd.signal.aborted).toBe(false)
    await vi.advanceTimersByTimeAsync(1)
    await expect(run).rejects.toBeInstanceOf(AiTimeoutError)
  })

  it('waits for the response headers as long as the configured idle timeout', async () => {
    const wd = createEndpointWatchdog(undefined, 900_000)
    const run = pending(wd)
    await vi.advanceTimersByTimeAsync(900_000 - 1)
    expect(wd.signal.aborted).toBe(false)
    await vi.advanceTimersByTimeAsync(1)
    await expect(run).rejects.toThrow('900s')
  })

  it('a configured idle timeout below the connect default does not shorten the connect budget', async () => {
    const wd = createEndpointWatchdog(undefined, 5_000)
    const run = pending(wd)
    await vi.advanceTimersByTimeAsync(AI_CONNECT_TIMEOUT_MS - 1)
    expect(wd.signal.aborted).toBe(false)
    wd.touch()
    await vi.advanceTimersByTimeAsync(5_000)
    await expect(run).rejects.toBeInstanceOf(AiTimeoutError)
  })

  it('an explicit connect budget is only ever raised', async () => {
    const short = createEndpointWatchdog(undefined, 5_000, undefined, AI_CHAT_RESPONSE_TIMEOUT_MS)
    const shortRun = pending(short)
    await vi.advanceTimersByTimeAsync(AI_CHAT_RESPONSE_TIMEOUT_MS - 1)
    expect(short.signal.aborted).toBe(false)
    await vi.advanceTimersByTimeAsync(1)
    await expect(shortRun).rejects.toBeInstanceOf(AiTimeoutError)

    const long = createEndpointWatchdog(undefined, 400_000, undefined, AI_CHAT_RESPONSE_TIMEOUT_MS)
    const longRun = pending(long)
    await vi.advanceTimersByTimeAsync(400_000 - 1)
    expect(long.signal.aborted).toBe(false)
    await vi.advanceTimersByTimeAsync(1)
    await expect(longRun).rejects.toBeInstanceOf(AiTimeoutError)
  })

  it('accepts an hour and caps anything longer', async () => {
    expect(AI_WATCHDOG_MAX_TIMEOUT_MS).toBe(3_600_000)
    const wd = createEndpointWatchdog(undefined, 7_200_000)
    const run = pending(wd)
    await vi.advanceTimersByTimeAsync(AI_WATCHDOG_MAX_TIMEOUT_MS - 1)
    expect(wd.signal.aborted).toBe(false)
    await vi.advanceTimersByTimeAsync(1)
    await expect(run).rejects.toBeInstanceOf(AiTimeoutError)
  })
})

describe('watchdog heartbeat', () => {
  it('fits inside the renderer silence limit, and the default budgets need none', () => {
    expect(AI_WATCHDOG_HEARTBEAT_MS).toBeLessThan(IPC_STREAM_SILENCE_TIMEOUT_MS / 2)
    expect(AI_IDLE_TIMEOUT_MS).toBeLessThan(IPC_STREAM_SILENCE_TIMEOUT_MS)
    expect(AI_CONNECT_TIMEOUT_MS).toBeLessThan(IPC_STREAM_SILENCE_TIMEOUT_MS)
  })

  it('stays quiet under the default budgets', async () => {
    const beat = vi.fn()
    const wd = createEndpointWatchdog(undefined, undefined, beat)
    const run = wd.guard(() => abortable(wd.signal))
    run.catch(() => {})
    await vi.advanceTimersByTimeAsync(AI_CONNECT_TIMEOUT_MS - 1)
    wd.touch()
    await vi.advanceTimersByTimeAsync(AI_IDLE_TIMEOUT_MS)
    await expect(run).rejects.toBeInstanceOf(AiTimeoutError)
    expect(beat).not.toHaveBeenCalled()
  })

  it('beats through a long configured wait and stops once the budget is spent', async () => {
    const beat = vi.fn()
    const wd = createEndpointWatchdog(undefined, 600_000, beat)
    // models a request that never settles after the abort
    void wd.guard(() => new Promise<never>(() => {}))
    await vi.advanceTimersByTimeAsync(IPC_STREAM_SILENCE_TIMEOUT_MS)
    expect(beat).toHaveBeenCalledTimes(IPC_STREAM_SILENCE_TIMEOUT_MS / AI_WATCHDOG_HEARTBEAT_MS)
    wd.touch()
    beat.mockClear()
    await vi.advanceTimersByTimeAsync(600_000)
    expect(wd.signal.aborted).toBe(true)
    const spent = beat.mock.calls.length
    expect(spent).toBeGreaterThanOrEqual(600_000 / AI_WATCHDOG_HEARTBEAT_MS - 1)
    await vi.advanceTimersByTimeAsync(600_000)
    expect(beat).toHaveBeenCalledTimes(spent)
  })

  it('stops when the request settles or the caller aborts', async () => {
    const beat = vi.fn()
    const done = createEndpointWatchdog(undefined, 600_000, beat)
    await done.guard(() => Promise.resolve('ok'))
    const parent = new AbortController()
    const cancelled = createEndpointWatchdog(parent.signal, 600_000, beat)
    void cancelled.guard(() => new Promise<never>(() => {}))
    parent.abort()
    cancelled.touch()
    await vi.advanceTimersByTimeAsync(600_000)
    expect(beat).not.toHaveBeenCalled()
  })

  it('a custom endpoint with a long idle timeout reports activity while its server is silent', async () => {
    vi.stubGlobal(
      'fetch',
      vi.fn().mockImplementation((_url: string, init: RequestInit) => abortable(init.signal!)),
    )
    const onActivity = vi.fn()
    const run = streamForProvider(
      'custom',
      {
        apiKey: 'k',
        model: 'local-model',
        baseUrl: 'http://127.0.0.1:8080/v1',
        profile: { idleTimeoutMs: 900_000 },
      },
      'system',
      [{ role: 'user', text: 'hi' }],
      [],
      100,
      {
        signal: new AbortController().signal,
        onDelta: () => {},
        onToolCall: () => {},
        onActivity,
      },
    )
    const result = expect(run).rejects.toBeInstanceOf(AiTimeoutError)
    await vi.advanceTimersByTimeAsync(900_000 - 1)
    expect(onActivity.mock.calls.length).toBeGreaterThanOrEqual(29)
    await vi.advanceTimersByTimeAsync(1)
    await result
  })
})

describe('stream timeouts end to end', () => {
  const collector = () => {
    const deltas: string[] = []
    return {
      deltas,
      cb: {
        signal: new AbortController().signal,
        onDelta: (text: string) => deltas.push(text),
        onToolCall: (_call: AgentToolCall) => {},
      },
    }
  }

  it('rejects with AiTimeoutError when the connection never yields a response', async () => {
    vi.stubGlobal(
      'fetch',
      vi.fn().mockImplementation((_url: string, init: RequestInit) => abortable(init.signal!)),
    )
    const { cb } = collector()
    const run = streamForProvider(
      'anthropic',
      { apiKey: 'k', model: 'claude-sonnet-5' },
      'system',
      [{ role: 'user', text: 'hi' }],
      [],
      100,
      cb,
    )
    const result = expect(run).rejects.toBeInstanceOf(AiTimeoutError)
    await vi.advanceTimersByTimeAsync(AI_CONNECT_TIMEOUT_MS)
    await result
  })

  it('rejects with AiTimeoutError when an open stream goes silent', async () => {
    const encoder = new TextEncoder()
    vi.stubGlobal(
      'fetch',
      vi.fn().mockImplementation((_url: string, init: RequestInit) => {
        const signal = init.signal!
        const body = new ReadableStream<Uint8Array>({
          start(controller) {
            controller.enqueue(
              encoder.encode(
                'data: {"type":"content_block_delta","index":0,"delta":{"type":"text_delta","text":"hi"}}\n',
              ),
            )
            // stays open forever; reads reject once the watchdog aborts
            signal.addEventListener('abort', () => controller.error(new Error('aborted')))
          },
        })
        return Promise.resolve(new Response(body, { status: 200 }))
      }),
    )
    const { deltas, cb } = collector()
    const run = streamForProvider(
      'anthropic',
      { apiKey: 'k', model: 'claude-sonnet-5' },
      'system',
      [{ role: 'user', text: 'hi' }],
      [],
      100,
      cb,
    )
    const result = expect(run).rejects.toBeInstanceOf(AiTimeoutError)
    await vi.advanceTimersByTimeAsync(AI_IDLE_TIMEOUT_MS + 1_000)
    await result
    expect(deltas).toEqual(['hi'])
  })

  it('reports wire activity through onActivity', async () => {
    const encoder = new TextEncoder()
    vi.stubGlobal(
      'fetch',
      vi.fn().mockImplementation(() => {
        const body = new ReadableStream<Uint8Array>({
          start(controller) {
            controller.enqueue(encoder.encode('data: {"type":"ping"}\n'))
            controller.close()
          },
        })
        return Promise.resolve(new Response(body, { status: 200 }))
      }),
    )
    const onActivity = vi.fn()
    const run = streamForProvider(
      'anthropic',
      { apiKey: 'k', model: 'claude-sonnet-5' },
      'system',
      [{ role: 'user', text: 'hi' }],
      [],
      100,
      { ...collector().cb, onActivity },
    )
    // a ping-only stream carries no content, so the turn itself rejects
    await expect(run).rejects.toThrow(/returned no content/)
    expect(onActivity).toHaveBeenCalled()
  })
})
