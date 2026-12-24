import { afterEach, describe, expect, it, vi } from 'vitest'
import type { AgentMessage, AgentToolCall } from '@genoffice/agent-core'
import { AiCreditsError, sseLines, streamForProvider } from '../src/stream'
import {
  MAX_RESPONSE_BODY_BYTES,
  jsonBodyInsteadOfSse,
  parseToolInput,
  sseDataEvents,
} from '../src/protocols/shared'
import { jsonResponse, okResponse, sseStream } from './test-utils'

afterEach(() => {
  vi.unstubAllGlobals()
})

function collector() {
  const deltas: string[] = []
  const toolCalls: AgentToolCall[] = []
  const stopReasons: string[] = []
  return {
    deltas,
    toolCalls,
    stopReasons,
    cb: {
      signal: new AbortController().signal,
      onDelta: (text: string) => deltas.push(text),
      onToolCall: (call: AgentToolCall) => toolCalls.push(call),
      onStopReason: (reason: string) => stopReasons.push(reason),
    },
  }
}

function streamingToolArguments(
  fragmentLength: number,
  maxFragments: number,
  makeLine: (fragment: string) => string,
  firstLines: string[] = [],
) {
  let fragments = 0
  const encoder = new TextEncoder()
  const enqueue = (controller: ReadableStreamDefaultController<Uint8Array>) => {
    if (fragments >= maxFragments) return
    const fragment = 'x'.repeat(fragmentLength)
    controller.enqueue(encoder.encode(`${makeLine(fragment)}\n`))
    fragments += 1
  }
  return {
    body: new ReadableStream<Uint8Array>({
      start(controller) {
        for (const line of firstLines) controller.enqueue(encoder.encode(line))
        enqueue(controller)
      },
      pull(controller) {
        while ((controller.desiredSize ?? 0) > 0 && fragments < maxFragments) enqueue(controller)
        if (fragments >= maxFragments) controller.close()
      },
    }),
    get fragments() {
      return fragments
    },
  }
}

describe('sseLines', () => {
  it('splits a stream into lines, including a trailing line with no newline', async () => {
    const encoder = new TextEncoder()
    const body = new ReadableStream<Uint8Array>({
      start(controller) {
        controller.enqueue(encoder.encode('data: a\ndata: b\n'))
        controller.enqueue(encoder.encode('data: c')) // no trailing newline
        controller.close()
      },
    })
    const lines: string[] = []
    for await (const line of sseLines(body)) lines.push(line)
    expect(lines).toEqual(['data: a', 'data: b', 'data: c'])
  })
})

describe('sseDataEvents', () => {
  const collect = async (text: string): Promise<string[]> => {
    const body = new ReadableStream<Uint8Array>({
      start(controller) {
        controller.enqueue(new TextEncoder().encode(text))
        controller.close()
      },
    })
    const payloads: string[] = []
    for await (const ev of sseDataEvents(body)) payloads.push(ev.raw)
    return payloads
  }

  it('dispatches every event when the server separates them with a single newline', async () => {
    expect(await collect('data: {"a":1}\ndata: {"b":2}\ndata: [DONE]\n')).toEqual([
      '{"a":1}',
      '{"b":2}',
      '[DONE]',
    ])
  })

  it('dispatches every event when the server separates them with a blank line', async () => {
    expect(await collect('data: {"a":1}\n\ndata: {"b":2}\n\n')).toEqual(['{"a":1}', '{"b":2}'])
  })

  it('joins a JSON body that one event split across data: lines', async () => {
    const [payload] = await collect('data: {"a":\ndata: 1}\n\n')
    expect(payload).toBe('{"a":\n1}')
    expect(JSON.parse(payload ?? '')).toEqual({ a: 1 })
  })

  it('emits a keep-alive after a split body on its own, on a newline-only stream', async () => {
    expect(await collect('data: {"a":\ndata: 1}\ndata: ping\ndata: {"b":2}\n')).toEqual([
      '{"a":\n1}',
      'ping',
      '{"b":2}',
    ])
  })

  it('carries the parsed body and leaves it undefined for non-JSON payloads', async () => {
    const body = new ReadableStream<Uint8Array>({
      start(controller) {
        controller.enqueue(
          new TextEncoder().encode('data: {"a":\ndata: 1}\n\ndata: ping\ndata: [DONE]\n'),
        )
        controller.close()
      },
    })
    const events = []
    for await (const ev of sseDataEvents(body)) events.push(ev)
    expect(events).toEqual([
      { raw: '{"a":\n1}', json: { a: 1 } },
      { raw: 'ping', json: undefined },
      { raw: '[DONE]', json: undefined },
    ])
  })

  it('joins a split body even when the stream has no blank line at all', async () => {
    expect(await collect('data: {"a":\ndata: 1}')).toEqual(['{"a":\n1}'])
  })

  it('delivers a terminator that never gets a trailing blank line', async () => {
    expect(await collect('data: {"a":1}\ndata: [DONE]')).toEqual(['{"a":1}', '[DONE]'])
  })

  // Server keeps the socket open after [DONE]; the consumer must be able to break out.
  it('hands [DONE] to a consumer that breaks on it, on an open stream', async () => {
    const body = new ReadableStream<Uint8Array>({
      start(controller) {
        controller.enqueue(new TextEncoder().encode('data: {"a":1}\ndata: [DONE]\n'))
      },
    })
    const seen: string[] = []
    for await (const ev of sseDataEvents(body)) {
      seen.push(ev.raw)
      if (ev.raw === '[DONE]') break
    }
    expect(seen).toEqual(['{"a":1}', '[DONE]'])
  })

  it('does not glue a non-JSON keep-alive onto the terminator', async () => {
    expect(await collect('data: ping\ndata: [DONE]\n')).toEqual(['ping', '[DONE]'])
  })
})

describe('non-SSE response body cap', () => {
  it.each([
    ['anthropic', { apiKey: 'k', model: 'm' }],
    ['gemini', { apiKey: 'k', model: 'm' }],
    ['openai', { apiKey: 'k', model: 'm' }],
  ] as const)('caps oversized JSON for %s', async (provider, config) => {
    let cancelled = false
    const body = new ReadableStream<Uint8Array>({
      start(controller) {
        controller.enqueue(new Uint8Array(MAX_RESPONSE_BODY_BYTES + 1))
      },
      cancel() {
        cancelled = true
      },
    })
    vi.stubGlobal(
      'fetch',
      vi
        .fn()
        .mockResolvedValue(new Response(body, { headers: { 'content-type': 'application/json' } })),
    )
    const { cb } = collector()
    await expect(streamForProvider(provider, config, 'sys', [], [], 100, cb)).rejects.toThrow(
      /Response body exceeded/,
    )
    expect(cancelled).toBe(true)
  })
})

describe('streamForProvider: temperature policy', () => {
  const okTurn = () =>
    okResponse(sseStream(['data: {"choices":[{"delta":{"content":"hi"},"finish_reason":"stop"}]}']))

  it('deepseek: sends the listed V4.1 Flash name under the vendor wire id', async () => {
    const fetchMock = vi.fn().mockImplementation(() => Promise.resolve(okTurn()))
    vi.stubGlobal('fetch', fetchMock)
    await streamForProvider(
      'deepseek',
      { apiKey: 'k', model: 'deep-seek-v4.1-flash' },
      'sys',
      [],
      [],
      100,
      collector().cb,
    )
    const body = JSON.parse(fetchMock.mock.calls[0][1].body as string)
    expect(body.model).toBe('deepseek-flash')
  })

  it('omits temperature for fixed-sampling endpoints (Kimi) and keeps 0.3 elsewhere', async () => {
    const fetchMock = vi.fn().mockImplementation(() => Promise.resolve(okTurn()))
    vi.stubGlobal('fetch', fetchMock)
    await streamForProvider(
      'kimi',
      { apiKey: 'k', model: 'kimi-k3' },
      'sys',
      [],
      [],
      100,
      collector().cb,
    )
    await streamForProvider(
      'openai',
      { apiKey: 'k', model: 'gpt-4.1-mini' },
      'sys',
      [],
      [],
      100,
      collector().cb,
    )
    const bodies = fetchMock.mock.calls.map((call) =>
      JSON.parse((call[1] as RequestInit).body as string),
    )
    expect('temperature' in bodies[0]).toBe(false)
    expect(bodies[1].temperature).toBe(0.3)
  })

  // issue genspark-ai/genoffice#147: every model in the OpenAI BYOK dropdown is GPT-5.x,
  // and api.openai.com 400s `max_tokens` for that family
  it('caps OpenAI via max_completion_tokens and other vendors via max_tokens', async () => {
    const fetchMock = vi.fn().mockImplementation(() => Promise.resolve(okTurn()))
    vi.stubGlobal('fetch', fetchMock)
    await streamForProvider(
      'openai',
      { apiKey: 'k', model: 'gpt-5.2' },
      'sys',
      [],
      [],
      100,
      collector().cb,
    )
    await streamForProvider(
      'kimi',
      { apiKey: 'k', model: 'kimi-k3' },
      'sys',
      [],
      [],
      100,
      collector().cb,
    )
    const bodies = fetchMock.mock.calls.map((call) =>
      JSON.parse((call[1] as RequestInit).body as string),
    )
    expect(bodies[0].max_completion_tokens).toBe(100)
    expect('max_tokens' in bodies[0]).toBe(false)
    expect(bodies[1].max_tokens).toBe(100)
    expect('max_completion_tokens' in bodies[1]).toBe(false)
  })
})

describe('streamForProvider: empty SSE streams surface as errors', () => {
  // A 200 SSE stream with zero text and zero tool calls previously dissolved
  // into an empty "successful" turn; the UI then showed a generic "no content"
  // message with no diagnostics
  it.each([
    ['anthropic', 'claude-sonnet-5', /Claude returned no content/],
    ['gemini', 'gemini-2.5-flash', /Gemini returned no content/],
    ['openai', 'gpt-4.1-mini', /The model returned no content/],
  ] as const)('%s: rejects on an empty stream', async (provider, model, message) => {
    vi.stubGlobal('fetch', vi.fn().mockResolvedValue(okResponse(sseStream([]))))
    const { cb } = collector()
    await expect(
      streamForProvider(provider, { apiKey: 'k', model }, 'sys', [], [], 100, cb),
    ).rejects.toThrow(message)
  })

  it('a genuine empty closing turn (normal stop framing) still succeeds', async () => {
    // common after tool-heavy runs: the model ends with end_turn and no content;
    // this must NOT be treated as a gateway failure
    const anthropicBody = sseStream([
      'data: {"type":"message_delta","delta":{"stop_reason":"end_turn"}}',
    ])
    vi.stubGlobal('fetch', vi.fn().mockResolvedValue(okResponse(anthropicBody)))
    await expect(
      streamForProvider(
        'anthropic',
        { apiKey: 'k', model: 'claude-sonnet-5' },
        'sys',
        [],
        [],
        100,
        collector().cb,
      ),
    ).resolves.toBeUndefined()

    const openAiBody = sseStream([
      'data: {"choices":[{"delta":{},"finish_reason":"stop"}]}',
      'data: [DONE]',
    ])
    vi.stubGlobal('fetch', vi.fn().mockResolvedValue(okResponse(openAiBody)))
    await expect(
      streamForProvider(
        'openai',
        { apiKey: 'k', model: 'gpt-4.1-mini' },
        'sys',
        [],
        [],
        100,
        collector().cb,
      ),
    ).resolves.toBeUndefined()
  })

  it('a tool-call-only stream still succeeds (no false empty error)', async () => {
    const body = sseStream([
      'data: {"type":"content_block_start","index":0,"content_block":{"type":"tool_use","id":"t1","name":"do_thing"}}',
      'data: {"type":"content_block_delta","index":0,"delta":{"type":"input_json_delta","partial_json":"{}"}}',
      'data: {"type":"content_block_stop","index":0}',
      'data: {"type":"message_delta","delta":{"stop_reason":"tool_use"}}',
    ])
    vi.stubGlobal('fetch', vi.fn().mockResolvedValue(okResponse(body)))
    const { toolCalls, cb } = collector()
    await streamForProvider(
      'anthropic',
      { apiKey: 'k', model: 'claude-sonnet-5' },
      'sys',
      [],
      [],
      100,
      cb,
    )
    expect(toolCalls).toHaveLength(1)
  })
})

describe('streamForProvider: terminal framing', () => {
  it.each([
    [
      'anthropic',
      'claude-sonnet-5',
      'data: {"type":"content_block_delta","index":0,"delta":{"type":"text_delta","text":"partial"}}',
      /Claude stream ended before a stop_reason/,
    ],
    [
      'gemini',
      'gemini-2.5-flash',
      'data: {"candidates":[{"content":{"parts":[{"text":"partial"}]}}]}',
      /Gemini stream ended before a finishReason/,
    ],
    [
      'openai',
      'gpt-4.1-mini',
      'data: {"choices":[{"delta":{"content":"partial"}}]}',
      /model stream ended before a finish_reason or \[DONE\] marker/,
    ],
  ] as const)(
    '%s rejects partial text without terminal framing',
    async (provider, model, line, error) => {
      vi.stubGlobal('fetch', vi.fn().mockResolvedValue(okResponse(sseStream([line]))))
      await expect(
        streamForProvider(provider, { apiKey: 'k', model }, 'sys', [], [], 100, collector().cb),
      ).rejects.toThrow(error)
    },
  )

  it('treats reasoning-only output as emitted when checking terminal framing', async () => {
    const body = sseStream(['data: {"choices":[{"delta":{"reasoning_content":"thinking"}}]}'])
    vi.stubGlobal('fetch', vi.fn().mockResolvedValue(okResponse(body)))
    await expect(
      streamForProvider(
        'openai',
        { apiKey: 'k', model: 'gpt-4.1-mini' },
        'sys',
        [],
        [],
        100,
        collector().cb,
      ),
    ).rejects.toThrow(/model stream ended before a finish_reason or \[DONE\] marker/)
  })
})

describe('streamForProvider: anthropic', () => {
  it('emits text deltas and a completed tool call', async () => {
    const body = sseStream([
      'data: {"type":"content_block_delta","index":0,"delta":{"type":"text_delta","text":"hello "}}',
      'data: {"type":"content_block_start","index":1,"content_block":{"type":"tool_use","id":"t1","name":"do_thing"}}',
      'data: {"type":"content_block_delta","index":1,"delta":{"type":"input_json_delta","partial_json":"{\\"a\\":"}}',
      'data: {"type":"content_block_delta","index":1,"delta":{"type":"input_json_delta","partial_json":"1}"}}',
      'data: {"type":"content_block_stop","index":1}',
      'data: {"type":"content_block_delta","index":0,"delta":{"type":"text_delta","text":"world"}}',
      'data: {"type":"message_delta","delta":{"stop_reason":"tool_use"}}',
    ])
    vi.stubGlobal('fetch', vi.fn().mockResolvedValue(okResponse(body)))
    const { deltas, toolCalls, cb } = collector()
    await streamForProvider(
      'anthropic',
      { apiKey: 'k', model: 'claude-sonnet-5' },
      'system',
      [{ role: 'user', text: 'hi' }],
      [],
      100,
      cb,
    )
    expect(deltas.join('')).toBe('hello world')
    expect(toolCalls).toEqual([{ id: 't1', name: 'do_thing', input: { a: 1 } }])
  })

  it('aborts when streamed tool arguments exceed the per-tool buffer limit', async () => {
    const { body, fragments } = streamingToolArguments(
      1024,
      10_000,
      (fragment) =>
        `data: ${JSON.stringify({
          type: 'content_block_delta',
          index: 0,
          delta: { type: 'input_json_delta', partial_json: fragment },
        })}`,
      [
        `data: ${JSON.stringify({
          type: 'content_block_start',
          index: 0,
          content_block: { type: 'tool_use', id: 't1', name: 'do_thing' },
        })}\n`,
      ],
    )
    vi.stubGlobal('fetch', vi.fn().mockResolvedValue(okResponse(body)))
    const onDelta = vi.fn()
    const onToolCall = vi.fn()
    const { cb } = collector()
    const run = streamForProvider(
      'anthropic',
      { apiKey: 'k', model: 'claude-sonnet-5' },
      'sys',
      [],
      [],
      100,
      { ...cb, onDelta, onToolCall },
    )

    await expect(run).rejects.toThrow(/Tool call arguments exceeded the .* buffer limit/)
    expect(fragments).toBeLessThan(10_000)
    expect(onDelta).not.toHaveBeenCalled()
    expect(onToolCall).not.toHaveBeenCalled()
  })

  it('aborts when a turn starts more tool calls than the count cap', async () => {
    const starts = Array.from(
      { length: 150 },
      (_, i) =>
        `data: ${JSON.stringify({
          type: 'content_block_start',
          index: i,
          content_block: { type: 'tool_use', id: `t${i}`, name: 'do_thing' },
        })}`,
    )
    vi.stubGlobal('fetch', vi.fn().mockResolvedValue(okResponse(sseStream(starts))))
    const { cb } = collector()
    await expect(
      streamForProvider(
        'anthropic',
        { apiKey: 'k', model: 'claude-sonnet-5' },
        'sys',
        [],
        [],
        100,
        cb,
      ),
    ).rejects.toThrow(/Too many streamed tool calls/)
  })

  it('repairs unescaped quotes inside tool input string values', async () => {
    const partial = JSON.stringify({
      type: 'content_block_delta',
      index: 1,
      delta: { type: 'input_json_delta', partial_json: '{"topic": "from "future" to "present""}' },
    })
    const body = sseStream([
      'data: {"type":"content_block_start","index":1,"content_block":{"type":"tool_use","id":"t1","name":"gen"}}',
      `data: ${partial}`,
      'data: {"type":"content_block_stop","index":1}',
      'data: {"type":"message_delta","delta":{"stop_reason":"tool_use"}}',
    ])
    vi.stubGlobal('fetch', vi.fn().mockResolvedValue(okResponse(body)))
    const { toolCalls, cb } = collector()
    await streamForProvider('anthropic', { apiKey: 'k', model: 'm' }, 'sys', [], [], 100, cb)
    expect(toolCalls).toEqual([
      { id: 't1', name: 'gen', input: { topic: 'from "future" to "present"' } },
    ])
  })

  it('unparseable tool input becomes inputError instead of killing the stream', async () => {
    const partial = JSON.stringify({
      type: 'content_block_delta',
      index: 1,
      delta: { type: 'input_json_delta', partial_json: '{"a": 1,' }, // truncated JSON, unrepairable
    })
    const body = sseStream([
      'data: {"type":"content_block_start","index":1,"content_block":{"type":"tool_use","id":"t1","name":"gen"}}',
      `data: ${partial}`,
      'data: {"type":"content_block_stop","index":1}',
      'data: {"type":"content_block_delta","index":0,"delta":{"type":"text_delta","text":"after"}}',
      'data: {"type":"message_delta","delta":{"stop_reason":"end_turn"}}',
    ])
    vi.stubGlobal('fetch', vi.fn().mockResolvedValue(okResponse(body)))
    const { deltas, toolCalls, cb } = collector()
    await streamForProvider('anthropic', { apiKey: 'k', model: 'm' }, 'sys', [], [], 100, cb)
    expect(toolCalls).toHaveLength(1)
    expect(toolCalls[0]!.input).toEqual({})
    expect(toolCalls[0]!.inputError).toContain('raw: {"a": 1,')
    expect(deltas.join('')).toBe('after') // the stream was not interrupted
  })

  it('surfaces message_delta stop_reason and does not flag complete tool calls', async () => {
    const body = sseStream([
      'data: {"type":"content_block_start","index":1,"content_block":{"type":"tool_use","id":"t1","name":"gen"}}',
      'data: {"type":"content_block_delta","index":1,"delta":{"type":"input_json_delta","partial_json":"{\\"a\\":1}"}}',
      'data: {"type":"content_block_stop","index":1}',
      'data: {"type":"message_delta","delta":{"stop_reason":"end_turn"}}',
    ])
    vi.stubGlobal('fetch', vi.fn().mockResolvedValue(okResponse(body)))
    const { toolCalls, stopReasons, cb } = collector()
    await streamForProvider('anthropic', { apiKey: 'k', model: 'm' }, 'sys', [], [], 100, cb)
    expect(stopReasons).toEqual(['end_turn'])
    expect(toolCalls[0]!.truncated).toBeUndefined()
  })

  it('max_tokens marks the cut-off tool call as truncated and reports the stop reason', async () => {
    const body = sseStream([
      'data: {"type":"content_block_start","index":1,"content_block":{"type":"tool_use","id":"t1","name":"gen"}}',
      'data: {"type":"content_block_delta","index":1,"delta":{"type":"input_json_delta","partial_json":"{\\"html\\": \\"<p>very lo"}}',
      'data: {"type":"content_block_stop","index":1}',
      'data: {"type":"message_delta","delta":{"stop_reason":"max_tokens"}}',
    ])
    vi.stubGlobal('fetch', vi.fn().mockResolvedValue(okResponse(body)))
    const { toolCalls, stopReasons, cb } = collector()
    await streamForProvider('anthropic', { apiKey: 'k', model: 'm' }, 'sys', [], [], 100, cb)
    expect(stopReasons).toEqual(['max_tokens'])
    expect(toolCalls).toHaveLength(1)
    expect(toolCalls[0]!.truncated).toBe(true)
    expect(toolCalls[0]!.inputError).toBeDefined()
  })

  it('emits a tool call the stream cut off before content_block_stop (max_tokens)', async () => {
    // no content_block_stop for the tool block: the token limit hit mid-arguments,
    // so the call used to be dropped and the turn reported as an empty success
    const body = sseStream([
      'data: {"type":"content_block_start","index":1,"content_block":{"type":"tool_use","id":"t1","name":"gen"}}',
      'data: {"type":"content_block_delta","index":1,"delta":{"type":"input_json_delta","partial_json":"{\\"html\\": \\"<p>very lo"}}',
      'data: {"type":"message_delta","delta":{"stop_reason":"max_tokens"}}',
    ])
    vi.stubGlobal('fetch', vi.fn().mockResolvedValue(okResponse(body)))
    const { toolCalls, stopReasons, cb } = collector()
    await streamForProvider('anthropic', { apiKey: 'k', model: 'm' }, 'sys', [], [], 100, cb)
    expect(stopReasons).toEqual(['max_tokens'])
    expect(toolCalls).toHaveLength(1)
    expect(toolCalls[0]).toMatchObject({ id: 't1', name: 'gen', truncated: true })
  })

  it('throws on a non-ok HTTP response', async () => {
    vi.stubGlobal('fetch', vi.fn().mockResolvedValue(new Response('bad key', { status: 401 })))
    const { cb } = collector()
    await expect(
      streamForProvider('anthropic', { apiKey: 'k', model: 'm' }, 'sys', [], [], 100, cb),
    ).rejects.toThrow(/Claude HTTP 401/)
  })

  it('throws on an Anthropic-protocol error event', async () => {
    const body = sseStream(['data: {"type":"error","error":{"message":"Overloaded"}}'])
    vi.stubGlobal('fetch', vi.fn().mockResolvedValue(okResponse(body)))
    const { cb } = collector()
    await expect(
      streamForProvider('anthropic', { apiKey: 'k', model: 'm' }, 'sys', [], [], 100, cb),
    ).rejects.toThrow('Overloaded')
  })

  it('throws on a gateway error event that does not follow the Anthropic protocol', async () => {
    // e.g. a proxy reporting quota exhaustion in OpenAI shape on the Anthropic route:
    // previously this was silently ignored and surfaced as an empty "successful" turn
    const body = sseStream(['data: {"error":{"message":"Insufficient credits"}}'])
    vi.stubGlobal('fetch', vi.fn().mockResolvedValue(okResponse(body)))
    const { cb } = collector()
    await expect(
      streamForProvider('anthropic', { apiKey: 'k', model: 'm' }, 'sys', [], [], 100, cb),
    ).rejects.toThrow('Insufficient credits')
  })

  it('emits the text of a complete JSON message sent instead of an SSE stream', async () => {
    // Gateways can answer stream:true with a complete JSON message; it must not
    // dissolve into an empty "successful" turn (credits notices throw instead — see below)
    vi.stubGlobal(
      'fetch',
      vi.fn().mockResolvedValue(
        jsonResponse({
          type: 'message',
          role: 'assistant',
          content: [{ type: 'text', text: 'Scheduled maintenance at 06:00 UTC.' }],
          stop_reason: 'end_turn',
        }),
      ),
    )
    const { deltas, stopReasons, cb } = collector()
    await streamForProvider('anthropic', { apiKey: 'k', model: 'm' }, 'sys', [], [], 100, cb)
    expect(deltas.join('')).toBe('Scheduled maintenance at 06:00 UTC.')
    expect(stopReasons).toEqual(['end_turn'])
  })

  it('emits tool calls from a complete JSON message sent instead of an SSE stream', async () => {
    vi.stubGlobal(
      'fetch',
      vi.fn().mockResolvedValue(
        jsonResponse({
          content: [{ type: 'tool_use', id: 't1', name: 'do_thing', input: { a: 1 } }],
        }),
      ),
    )
    const { toolCalls, cb } = collector()
    await streamForProvider('anthropic', { apiKey: 'k', model: 'm' }, 'sys', [], [], 100, cb)
    expect(toolCalls).toEqual([{ id: 't1', name: 'do_thing', input: { a: 1 } }])
  })

  it('flags the last tool call of a max_tokens JSON body as truncated', async () => {
    vi.stubGlobal(
      'fetch',
      vi.fn().mockResolvedValue(
        jsonResponse({
          content: [{ type: 'tool_use', id: 't1', name: 'do_thing', input: { a: 1 } }],
          stop_reason: 'max_tokens',
        }),
      ),
    )
    const { toolCalls, stopReasons, cb } = collector()
    await streamForProvider('anthropic', { apiKey: 'k', model: 'm' }, 'sys', [], [], 100, cb)
    expect(toolCalls[0]!.truncated).toBe(true)
    expect(stopReasons).toEqual(['max_tokens'])
  })

  it('throws on an empty or error-bearing JSON body sent instead of an SSE stream', async () => {
    vi.stubGlobal(
      'fetch',
      vi.fn().mockResolvedValue(jsonResponse({ error: { message: 'Insufficient credits' } })),
    )
    const { cb } = collector()
    await expect(
      streamForProvider('anthropic', { apiKey: 'k', model: 'm' }, 'sys', [], [], 100, cb),
    ).rejects.toThrow('Insufficient credits')

    vi.stubGlobal('fetch', vi.fn().mockResolvedValue(jsonResponse({ content: [] })))
    await expect(
      streamForProvider('anthropic', { apiKey: 'k', model: 'm' }, 'sys', [], [], 100, cb),
    ).rejects.toThrow(/Claude returned no content/)
  })

  it('never sends an empty assistant content array when history has edits-only replies', async () => {
    // Prior empty terminal turns would map to content:[] and break follow-ups
    // on Anthropic (genoffice#12 / #22 class of multi-turn failures).
    const fetchMock = vi
      .fn()
      .mockResolvedValue(
        okResponse(
          sseStream([
            'data: {"type":"content_block_delta","index":0,"delta":{"type":"text_delta","text":"ok"}}',
            'data: {"type":"message_delta","delta":{"stop_reason":"end_turn"}}',
          ]),
        ),
      )
    vi.stubGlobal('fetch', fetchMock)
    const { cb } = collector()
    await streamForProvider(
      'anthropic',
      { apiKey: 'k', model: 'm' },
      'sys',
      [
        { role: 'user', text: 'first' },
        { role: 'assistant', text: '' },
        { role: 'user', text: 'second' },
      ],
      [],
      100,
      cb,
    )
    const body = JSON.parse(fetchMock.mock.calls[0]![1].body as string) as {
      messages: Array<{ role: string; content: unknown }>
    }
    for (const msg of body.messages) {
      if (msg.role !== 'assistant') continue
      expect(Array.isArray(msg.content)).toBe(true)
      expect((msg.content as unknown[]).length).toBeGreaterThan(0)
    }
  })

  it('replaces an HTML error body (e.g. a gateway block page) with a readable note', async () => {
    const html =
      '<!doctype html>\n<html>\n<head><title>Genspark</title></head><body>app shell</body></html>'
    vi.stubGlobal('fetch', vi.fn().mockResolvedValue(new Response(html, { status: 403 })))
    const { cb } = collector()
    await expect(
      streamForProvider('anthropic', { apiKey: 'k', model: 'm' }, 'sys', [], [], 100, cb),
    ).rejects.toThrow(/Claude HTTP 403: .*web page.*instead of an API response/)
  })
})

describe('streamForProvider: gemini', () => {
  it('emits text and a whole (non-partial) function call', async () => {
    const body = sseStream([
      'data: {"candidates":[{"content":{"parts":[{"text":"hi there"}]}}]}',
      'data: {"candidates":[{"content":{"parts":[{"functionCall":{"name":"set_cell","args":{"a1":"42"}}}]},"finishReason":"STOP"}]}',
    ])
    vi.stubGlobal('fetch', vi.fn().mockResolvedValue(okResponse(body)))
    const { deltas, toolCalls, cb } = collector()
    await streamForProvider(
      'gemini',
      { apiKey: 'k', model: 'gemini-2.5-flash' },
      'sys',
      [],
      [],
      100,
      cb,
    )
    expect(deltas.join('')).toBe('hi there')
    expect(toolCalls).toHaveLength(1)
    expect(toolCalls[0]).toMatchObject({ name: 'set_cell', input: { a1: '42' } })
  })

  it('flags array functionCall args as inputError (genoffice#1106)', async () => {
    const body = sseStream([
      'data: {"candidates":[{"content":{"parts":[{"functionCall":{"name":"set_cell","args":[1,2]}}]},"finishReason":"STOP"}]}',
    ])
    vi.stubGlobal('fetch', vi.fn().mockResolvedValue(okResponse(body)))
    const { toolCalls, cb } = collector()
    await streamForProvider(
      'gemini',
      { apiKey: 'k', model: 'gemini-2.5-flash' },
      'sys',
      [],
      [],
      100,
      cb,
    )
    expect(toolCalls).toHaveLength(1)
    expect(toolCalls[0]!.input).toEqual({})
    expect(toolCalls[0]!.inputError).toMatch(/must be a JSON object/)
  })

  it('captures the thoughtSignature issued with a function call (SSE and JSON body)', async () => {
    const part = '{"functionCall":{"name":"write_document","args":{}},"thoughtSignature":"c2ln"}'
    vi.stubGlobal(
      'fetch',
      vi
        .fn()
        .mockResolvedValue(
          okResponse(
            sseStream([
              `data: {"candidates":[{"content":{"parts":[${part}]},"finishReason":"STOP"}]}`,
            ]),
          ),
        ),
    )
    const sse = collector()
    await streamForProvider('gemini', { apiKey: 'k', model: 'm' }, 'sys', [], [], 100, sse.cb)
    expect(sse.toolCalls[0]).toMatchObject({ name: 'write_document', signature: 'c2ln' })

    vi.stubGlobal(
      'fetch',
      vi.fn().mockResolvedValue(
        jsonResponse({
          candidates: [
            {
              content: {
                parts: [{ functionCall: { name: 'f', args: {} }, thought_signature: 'c25ha2U=' }],
              },
              finishReason: 'STOP',
            },
          ],
        }),
      ),
    )
    const json = collector()
    await streamForProvider('gemini', { apiKey: 'k', model: 'm' }, 'sys', [], [], 100, json.cb)
    expect(json.toolCalls[0]).toMatchObject({ name: 'f', signature: 'c25ha2U=' })
  })

  it('echoes signatures back on history function calls; an unsigned first call gets the bypass sentinel', async () => {
    const fetchMock = vi
      .fn()
      .mockResolvedValue(
        okResponse(
          sseStream([
            'data: {"candidates":[{"content":{"parts":[{"text":"ok"}]},"finishReason":"STOP"}]}',
          ]),
        ),
      )
    vi.stubGlobal('fetch', fetchMock)
    const history: AgentMessage[] = [
      { role: 'user', text: 'go' },
      {
        role: 'assistant',
        text: '',
        toolCalls: [
          { id: 'a', name: 'signed', input: {}, signature: 'c2ln' },
          { id: 'b', name: 'parallel', input: {} },
        ],
      },
      {
        role: 'tool',
        results: [
          { id: 'a', name: 'signed', output: '1' },
          { id: 'b', name: 'parallel', output: '2' },
        ],
      },
      { role: 'assistant', text: '', toolCalls: [{ id: 'c', name: 'legacy', input: {} }] },
      { role: 'tool', results: [{ id: 'c', name: 'legacy', output: '3' }] },
    ]
    const { cb } = collector()
    await streamForProvider('gemini', { apiKey: 'k', model: 'm' }, 'sys', history, [], 100, cb)
    const body = JSON.parse(fetchMock.mock.calls[0][1].body as string)
    expect(body.contents[1].parts).toEqual([
      { functionCall: { name: 'signed', args: {} }, thoughtSignature: 'c2ln' },
      { functionCall: { name: 'parallel', args: {} } },
    ])
    expect(body.contents[3].parts).toEqual([
      {
        functionCall: { name: 'legacy', args: {} },
        thoughtSignature: 'skip_thought_signature_validator',
      },
    ])
  })

  it('ignores OpenAI Responses signatures on history function calls instead of forwarding them as thoughtSignature', async () => {
    const fetchMock = vi
      .fn()
      .mockResolvedValue(
        okResponse(
          sseStream([
            'data: {"candidates":[{"content":{"parts":[{"text":"ok"}]},"finishReason":"STOP"}]}',
          ]),
        ),
      )
    vi.stubGlobal('fetch', fetchMock)
    const history: AgentMessage[] = [
      { role: 'user', text: 'weather' },
      {
        role: 'assistant',
        text: '',
        toolCalls: [
          {
            id: 'call_1',
            name: 'get_weather',
            input: { city: 'Paris' },
            signature: 'oai-rs:{"id":"rs_1","encrypted":"ENC"}',
          },
          {
            id: 'call_2',
            name: 'get_weather',
            input: { city: 'Lyon' },
            signature: 'oai-rs:{"id":"rs_2","encrypted":"ENC2"}',
          },
        ],
      },
      {
        role: 'tool',
        results: [
          { id: 'call_1', name: 'get_weather', output: 'Sunny' },
          { id: 'call_2', name: 'get_weather', output: 'Rainy' },
        ],
      },
      {
        role: 'assistant',
        text: '',
        toolCalls: [{ id: 'call_3', name: 'write_document', input: {}, signature: 'c2ln' }],
      },
      { role: 'tool', results: [{ id: 'call_3', name: 'write_document', output: 'ok' }] },
    ]
    const { cb } = collector()
    await streamForProvider('gemini', { apiKey: 'k', model: 'm' }, 'sys', history, [], 100, cb)
    const body = JSON.parse(fetchMock.mock.calls[0][1].body as string)
    expect(body.contents[1].parts).toEqual([
      {
        functionCall: { name: 'get_weather', args: { city: 'Paris' } },
        thoughtSignature: 'skip_thought_signature_validator',
      },
      { functionCall: { name: 'get_weather', args: { city: 'Lyon' } } },
    ])
    expect(body.contents[3].parts).toEqual([
      { functionCall: { name: 'write_document', args: {} }, thoughtSignature: 'c2ln' },
    ])
  })

  it('aborts when a turn starts more tool calls than the count cap', async () => {
    const calls = Array.from(
      { length: 101 },
      (_, index) =>
        `data: ${JSON.stringify({
          candidates: [
            { content: { parts: [{ functionCall: { name: 'do_thing', args: { index } } }] } },
          ],
        })}`,
    )
    vi.stubGlobal('fetch', vi.fn().mockResolvedValue(okResponse(sseStream(calls))))
    const { toolCalls, cb } = collector()
    await expect(
      streamForProvider('gemini', { apiKey: 'k', model: 'm' }, 'sys', [], [], 100, cb),
    ).rejects.toThrow(/Too many streamed tool calls/)
    expect(toolCalls).toHaveLength(100)
  })

  it('throws when the prompt is blocked instead of finishing an empty turn', async () => {
    const body = sseStream(['data: {"promptFeedback":{"blockReason":"SAFETY"}}'])
    vi.stubGlobal('fetch', vi.fn().mockResolvedValue(okResponse(body)))
    const { cb } = collector()
    await expect(
      streamForProvider('gemini', { apiKey: 'k', model: 'm' }, 'sys', [], [], 100, cb),
    ).rejects.toThrow(/blocked the prompt \(SAFETY\)/)
  })

  it('throws on an abnormal finishReason that produced no content', async () => {
    const body = sseStream(['data: {"candidates":[{"finishReason":"RECITATION"}]}'])
    vi.stubGlobal('fetch', vi.fn().mockResolvedValue(okResponse(body)))
    const { cb } = collector()
    await expect(
      streamForProvider('gemini', { apiKey: 'k', model: 'm' }, 'sys', [], [], 100, cb),
    ).rejects.toThrow(/no content \(finishReason=RECITATION\)/)
  })

  it('keeps partial content when an abnormal finishReason arrives after text', async () => {
    const body = sseStream([
      'data: {"candidates":[{"content":{"parts":[{"text":"partial answer"}]}}]}',
      'data: {"candidates":[{"finishReason":"SAFETY"}]}',
    ])
    vi.stubGlobal('fetch', vi.fn().mockResolvedValue(okResponse(body)))
    const { deltas, cb } = collector()
    await streamForProvider('gemini', { apiKey: 'k', model: 'm' }, 'sys', [], [], 100, cb)
    expect(deltas.join('')).toBe('partial answer')
  })

  it('throws on a gateway error event', async () => {
    const body = sseStream(['data: {"error":{"message":"quota exceeded"}}'])
    vi.stubGlobal('fetch', vi.fn().mockResolvedValue(okResponse(body)))
    const { cb } = collector()
    await expect(
      streamForProvider('gemini', { apiKey: 'k', model: 'm' }, 'sys', [], [], 100, cb),
    ).rejects.toThrow('quota exceeded')
  })

  it('emits content from a complete JSON body (object or chunk array) sent instead of SSE', async () => {
    vi.stubGlobal(
      'fetch',
      vi
        .fn()
        .mockResolvedValue(
          jsonResponse([
            { candidates: [{ content: { parts: [{ text: 'chunk one ' }] } }] },
            { candidates: [{ content: { parts: [{ text: 'chunk two' }] }, finishReason: 'STOP' }] },
          ]),
        ),
    )
    const { deltas, cb } = collector()
    await streamForProvider('gemini', { apiKey: 'k', model: 'm' }, 'sys', [], [], 100, cb)
    expect(deltas.join('')).toBe('chunk one chunk two')
  })

  it('throws on an empty JSON body sent instead of SSE', async () => {
    vi.stubGlobal('fetch', vi.fn().mockResolvedValue(jsonResponse({ candidates: [] })))
    const { cb } = collector()
    await expect(
      streamForProvider('gemini', { apiKey: 'k', model: 'm' }, 'sys', [], [], 100, cb),
    ).rejects.toThrow(/Gemini returned no content/)
  })

  it('surfaces MAX_TOKENS and abnormal finishReason from a JSON body sent instead of SSE', async () => {
    vi.stubGlobal(
      'fetch',
      vi.fn().mockResolvedValue(
        jsonResponse({
          candidates: [{ content: { parts: [{ text: 'cut off' }] }, finishReason: 'MAX_TOKENS' }],
        }),
      ),
    )
    const { deltas, stopReasons, cb } = collector()
    await streamForProvider('gemini', { apiKey: 'k', model: 'm' }, 'sys', [], [], 100, cb)
    expect(deltas.join('')).toBe('cut off')
    expect(stopReasons).toEqual(['max_tokens'])

    vi.stubGlobal(
      'fetch',
      vi.fn().mockResolvedValue(jsonResponse({ candidates: [{ finishReason: 'SAFETY' }] })),
    )
    await expect(
      streamForProvider('gemini', { apiKey: 'k', model: 'm' }, 'sys', [], [], 100, cb),
    ).rejects.toThrow(/no content \(finishReason=SAFETY\)/)
  })
})

describe('streamForProvider: openai-compatible', () => {
  it('flattens a content array into text (streamed and JSON body)', async () => {
    const parts = [
      { type: 'text', text: 'Here is ' },
      { type: 'text', text: 'the change.' },
    ]
    const body = sseStream([
      `data: {"choices":[{"delta":{"content":${JSON.stringify(parts)}}}]}`,
      'data: {"choices":[{"delta":{},"finish_reason":"stop"}]}',
      'data: [DONE]',
    ])
    vi.stubGlobal('fetch', vi.fn().mockResolvedValue(okResponse(body)))
    const streamed = collector()
    await streamForProvider('openai', { apiKey: 'k', model: 'm' }, 'sys', [], [], 100, streamed.cb)
    expect(streamed.deltas.join('')).toBe('Here is the change.')

    vi.stubGlobal(
      'fetch',
      vi.fn().mockResolvedValue(
        jsonResponse({
          choices: [{ message: { content: parts }, finish_reason: 'stop' }],
        }),
      ),
    )
    const complete = collector()
    await streamForProvider('openai', { apiKey: 'k', model: 'm' }, 'sys', [], [], 100, complete.cb)
    expect(complete.deltas.join('')).toBe('Here is the change.')
  })

  it('reassembles fragmented tool call arguments and flushes on finish_reason', async () => {
    const body = sseStream([
      'data: {"choices":[{"delta":{"content":"partial "}}]}',
      'data: {"choices":[{"delta":{"tool_calls":[{"index":0,"id":"c1","function":{"name":"replace"}}]}}]}',
      'data: {"choices":[{"delta":{"tool_calls":[{"index":0,"function":{"arguments":"{\\"x\\":1}"}}]}}]}',
      'data: {"choices":[{"delta":{},"finish_reason":"tool_calls"}]}',
      'data: [DONE]',
    ])
    vi.stubGlobal('fetch', vi.fn().mockResolvedValue(okResponse(body)))
    const { deltas, toolCalls, cb } = collector()
    await streamForProvider(
      'openai',
      { apiKey: 'k', model: 'gpt-4.1-mini' },
      'sys',
      [],
      [],
      100,
      cb,
    )
    expect(deltas.join('')).toBe('partial ')
    expect(toolCalls).toEqual([{ id: 'c1', name: 'replace', input: { x: 1 } }])
  })

  it('turns non-object tool arguments into inputError instead of executing them (genoffice#1106)', async () => {
    const body = sseStream([
      'data: {"choices":[{"delta":{"tool_calls":[{"index":0,"id":"c1","function":{"name":"replace","arguments":"null"}}]}}]}',
      'data: {"choices":[{"delta":{},"finish_reason":"tool_calls"}]}',
      'data: [DONE]',
    ])
    vi.stubGlobal('fetch', vi.fn().mockResolvedValue(okResponse(body)))
    const { toolCalls, cb } = collector()
    await streamForProvider(
      'openai',
      { apiKey: 'k', model: 'gpt-4.1-mini' },
      'sys',
      [],
      [],
      100,
      cb,
    )
    expect(toolCalls).toHaveLength(1)
    expect(toolCalls[0]!.input).toEqual({})
    expect(toolCalls[0]!.inputError).toMatch(/must be a JSON object/)
  })

  it('aborts when streamed tool arguments exceed the per-tool buffer limit', async () => {
    const { body, fragments } = streamingToolArguments(
      1024,
      10_000,
      (fragment) =>
        `data: ${JSON.stringify({
          choices: [
            {
              delta: {
                tool_calls: [
                  { index: 0, id: 'c1', function: { name: 'do_thing', arguments: fragment } },
                ],
              },
            },
          ],
        })}`,
    )
    vi.stubGlobal('fetch', vi.fn().mockResolvedValue(okResponse(body)))
    const onDelta = vi.fn()
    const onToolCall = vi.fn()
    const { cb } = collector()
    const run = streamForProvider(
      'openai',
      { apiKey: 'k', model: 'gpt-4.1-mini' },
      'sys',
      [],
      [],
      100,
      { ...cb, onDelta, onToolCall },
    )

    await expect(run).rejects.toThrow(/Tool call arguments exceeded the .* buffer limit/)
    expect(fragments).toBeLessThan(10_000)
    expect(onDelta).not.toHaveBeenCalled()
    expect(onToolCall).not.toHaveBeenCalled()
  })

  it('aborts when a turn starts more tool calls than the count cap', async () => {
    const starts = Array.from(
      { length: 150 },
      (_, i) =>
        `data: ${JSON.stringify({
          choices: [
            { delta: { tool_calls: [{ index: i, id: `c${i}`, function: { name: 'do_thing' } }] } },
          ],
        })}`,
    )
    vi.stubGlobal('fetch', vi.fn().mockResolvedValue(okResponse(sseStream(starts))))
    const { cb } = collector()
    await expect(
      streamForProvider('openai', { apiKey: 'k', model: 'gpt-4.1-mini' }, 'sys', [], [], 100, cb),
    ).rejects.toThrow(/Too many streamed tool calls/)
  })

  it('tolerates servers that resend the full tool name on every delta', async () => {
    const body = sseStream([
      'data: {"choices":[{"delta":{"tool_calls":[{"index":0,"id":"c1","function":{"name":"replace","arguments":"{\\"x\\":"}}]}}]}',
      'data: {"choices":[{"delta":{"tool_calls":[{"index":0,"function":{"name":"replace","arguments":"1}"}}]}}]}',
      'data: {"choices":[{"delta":{},"finish_reason":"tool_calls"}]}',
      'data: [DONE]',
    ])
    vi.stubGlobal('fetch', vi.fn().mockResolvedValue(okResponse(body)))
    const { toolCalls, cb } = collector()
    await streamForProvider(
      'openai',
      { apiKey: 'k', model: 'gpt-4.1-mini' },
      'sys',
      [],
      [],
      100,
      cb,
    )
    expect(toolCalls).toEqual([{ id: 'c1', name: 'replace', input: { x: 1 } }])
  })

  it('still assembles a tool name streamed in fragments', async () => {
    const body = sseStream([
      'data: {"choices":[{"delta":{"tool_calls":[{"index":0,"id":"c1","function":{"name":"rep"}}]}}]}',
      'data: {"choices":[{"delta":{"tool_calls":[{"index":0,"function":{"name":"lace","arguments":"{\\"x\\":1}"}}]}}]}',
      'data: {"choices":[{"delta":{},"finish_reason":"tool_calls"}]}',
      'data: [DONE]',
    ])
    vi.stubGlobal('fetch', vi.fn().mockResolvedValue(okResponse(body)))
    const { toolCalls, cb } = collector()
    await streamForProvider(
      'openai',
      { apiKey: 'k', model: 'gpt-4.1-mini' },
      'sys',
      [],
      [],
      100,
      cb,
    )
    expect(toolCalls).toEqual([{ id: 'c1', name: 'replace', input: { x: 1 } }])
  })

  it("finish_reason 'length' normalizes to max_tokens and flags the cut-off tool call", async () => {
    const body = sseStream([
      'data: {"choices":[{"delta":{"tool_calls":[{"index":0,"id":"c1","function":{"name":"replace","arguments":"{\\"x\\": \\"trunc"}}]}}]}',
      'data: {"choices":[{"delta":{},"finish_reason":"length"}]}',
      'data: [DONE]',
    ])
    vi.stubGlobal('fetch', vi.fn().mockResolvedValue(okResponse(body)))
    const { toolCalls, stopReasons, cb } = collector()
    await streamForProvider('openai', { apiKey: 'k', model: 'm' }, 'sys', [], [], 100, cb)
    expect(stopReasons).toEqual(['max_tokens'])
    expect(toolCalls).toHaveLength(1)
    expect(toolCalls[0]!.truncated).toBe(true)
    expect(toolCalls[0]!.inputError).toBeDefined()
  })

  it('throws on a gateway error event instead of finishing an empty turn', async () => {
    const body = sseStream([
      'data: {"error":{"message":"You exceeded your current quota"}}',
      'data: [DONE]',
    ])
    vi.stubGlobal('fetch', vi.fn().mockResolvedValue(okResponse(body)))
    const { cb } = collector()
    await expect(
      streamForProvider('openai', { apiKey: 'k', model: 'm' }, 'sys', [], [], 100, cb),
    ).rejects.toThrow('You exceeded your current quota')
  })

  it('throws when a content_filter finish produced no content', async () => {
    const body = sseStream([
      'data: {"choices":[{"delta":{},"finish_reason":"content_filter"}]}',
      'data: [DONE]',
    ])
    vi.stubGlobal('fetch', vi.fn().mockResolvedValue(okResponse(body)))
    const { cb } = collector()
    await expect(
      streamForProvider('openai', { apiKey: 'k', model: 'm' }, 'sys', [], [], 100, cb),
    ).rejects.toThrow(/no content \(finish_reason=content_filter\)/)
  })

  it('keeps partial content when content_filter cuts off after some text', async () => {
    const body = sseStream([
      'data: {"choices":[{"delta":{"content":"partial "}}]}',
      'data: {"choices":[{"delta":{},"finish_reason":"content_filter"}]}',
      'data: [DONE]',
    ])
    vi.stubGlobal('fetch', vi.fn().mockResolvedValue(okResponse(body)))
    const { deltas, cb } = collector()
    await streamForProvider('openai', { apiKey: 'k', model: 'm' }, 'sys', [], [], 100, cb)
    expect(deltas.join('')).toBe('partial ')
  })

  it('emits content and tool calls from a complete JSON body sent instead of SSE', async () => {
    vi.stubGlobal(
      'fetch',
      vi.fn().mockResolvedValue(
        jsonResponse({
          choices: [
            {
              message: {
                content: 'Here is the change.',
                tool_calls: [{ id: 'c1', function: { name: 'replace', arguments: '{"x":1}' } }],
              },
              finish_reason: 'stop',
            },
          ],
        }),
      ),
    )
    const { deltas, toolCalls, cb } = collector()
    await streamForProvider('openai', { apiKey: 'k', model: 'm' }, 'sys', [], [], 100, cb)
    expect(deltas.join('')).toBe('Here is the change.')
    expect(toolCalls).toEqual([
      { id: 'c1', name: 'replace', input: { x: 1 }, inputError: undefined },
    ])
  })

  it("flags the last tool call of a JSON body with finish_reason 'length' as truncated", async () => {
    vi.stubGlobal(
      'fetch',
      vi.fn().mockResolvedValue(
        jsonResponse({
          choices: [
            {
              message: {
                tool_calls: [{ id: 'c1', function: { name: 'replace', arguments: '{"x": "tru' } }],
              },
              finish_reason: 'length',
            },
          ],
        }),
      ),
    )
    const { toolCalls, stopReasons, cb } = collector()
    await streamForProvider('openai', { apiKey: 'k', model: 'm' }, 'sys', [], [], 100, cb)
    expect(toolCalls[0]!.truncated).toBe(true)
    expect(toolCalls[0]!.inputError).toBeDefined()
    expect(stopReasons).toEqual(['max_tokens'])
  })

  it('throws on an empty JSON body sent instead of SSE', async () => {
    vi.stubGlobal('fetch', vi.fn().mockResolvedValue(jsonResponse({ choices: [{ message: {} }] })))
    const { cb } = collector()
    await expect(
      streamForProvider('openai', { apiKey: 'k', model: 'm' }, 'sys', [], [], 100, cb),
    ).rejects.toThrow(/The model returned no content/)
  })

  it('never sends content:null for an assistant turn with neither text nor tools', async () => {
    const fetchMock = vi
      .fn()
      .mockResolvedValue(
        okResponse(
          sseStream([
            'data: {"choices":[{"delta":{"content":"ok"}}]}',
            'data: {"choices":[{"delta":{},"finish_reason":"stop"}]}',
            'data: [DONE]',
          ]),
        ),
      )
    vi.stubGlobal('fetch', fetchMock)
    const { cb } = collector()
    await streamForProvider(
      'openai',
      { apiKey: 'k', model: 'm' },
      'sys',
      [
        { role: 'user', text: 'first' },
        { role: 'assistant', text: '' },
        { role: 'user', text: 'second' },
      ],
      [],
      100,
      cb,
    )
    const body = JSON.parse(fetchMock.mock.calls[0]![1].body as string) as {
      messages: Array<{ role: string; content: unknown; tool_calls?: unknown }>
    }
    for (const msg of body.messages) {
      if (msg.role !== 'assistant') continue
      expect(msg.content === null && !msg.tool_calls).toBe(false)
      if (msg.content !== null) expect(String(msg.content).length).toBeGreaterThan(0)
    }
  })

  it('routes deepseek and openai to their fixed base URLs', async () => {
    const fetchMock = vi.fn().mockResolvedValue(okResponse(sseStream(['data: [DONE]'])))
    vi.stubGlobal('fetch', fetchMock)
    const { cb } = collector()
    // empty fixture streams reject with "returned no content"; only the request URL matters here
    await streamForProvider(
      'deepseek',
      { apiKey: 'k', model: 'deepseek-v4-pro' },
      'sys',
      [],
      [],
      100,
      cb,
    ).catch(() => {})
    expect(fetchMock).toHaveBeenCalledWith(
      'https://api.deepseek.com/v1/chat/completions',
      expect.anything(),
    )
  })

  it('lets deepseek think: no override, and tool turns echo stored reasoning', async () => {
    const fetchMock = vi.fn().mockResolvedValue(okResponse(sseStream(['data: [DONE]'])))
    vi.stubGlobal('fetch', fetchMock)
    const { cb } = collector()
    await streamForProvider(
      'deepseek',
      { apiKey: 'k', model: 'deepseek-v4-pro' },
      'sys',
      [
        { role: 'user', text: 'hi' },
        {
          role: 'assistant',
          text: '',
          reasoning: 'the user greeted me',
          toolCalls: [{ id: 't1', name: 'edit', input: {} }],
        },
        { role: 'user', text: 'go on' },
      ],
      [{ name: 'edit', description: 'edit', inputSchema: { type: 'object' } }],
      100,
      cb,
    ).catch(() => {})
    const body = JSON.parse(fetchMock.mock.calls[0]![1].body as string) as {
      thinking?: { type?: string }
      messages?: Array<{ role: string; reasoning_content?: string }>
    }
    // thinking is the vendor default; the request must not pin it off
    expect(body.thinking).toBeUndefined()
    // deepseek sits on the echo list: stored reasoning rides back on the
    // assistant message
    const assistant = body.messages?.find((m) => m.role === 'assistant')
    expect(assistant?.reasoning_content).toBe('the user greeted me')
  })

  it('uses the configured base URL for the custom provider', async () => {
    const fetchMock = vi.fn().mockResolvedValue(okResponse(sseStream(['data: [DONE]'])))
    vi.stubGlobal('fetch', fetchMock)
    const { cb } = collector()
    await streamForProvider(
      'custom',
      { apiKey: 'k', model: 'm', baseUrl: 'https://my-endpoint.example.com/v1' },
      'sys',
      [],
      [],
      100,
      cb,
    ).catch(() => {})
    expect(fetchMock).toHaveBeenCalledWith(
      'https://my-endpoint.example.com/v1/chat/completions',
      expect.anything(),
    )
  })

  it('rejects the custom provider without a base URL, without ever calling fetch', async () => {
    const fetchMock = vi.fn()
    vi.stubGlobal('fetch', fetchMock)
    const { cb } = collector()
    await expect(
      streamForProvider('custom', { apiKey: 'k', model: 'm' }, 'sys', [], [], 100, cb),
    ).rejects.toThrow(/Base URL/)
    expect(fetchMock).not.toHaveBeenCalled()
  })

  it('omits Authorization for keyless custom endpoints', async () => {
    const fetchMock = vi.fn().mockResolvedValue(okResponse(sseStream(['data: [DONE]'])))
    vi.stubGlobal('fetch', fetchMock)
    const { cb } = collector()
    await streamForProvider(
      'custom',
      { apiKey: '', model: 'llama3', baseUrl: 'http://localhost:11434/v1' },
      'sys',
      [],
      [],
      100,
      cb,
    ).catch(() => {})
    const headers = fetchMock.mock.calls[0]![1].headers as Record<string, string>
    expect(headers.Authorization).toBeUndefined()
  })
})

describe('streamForProvider: genspark', () => {
  it('routes claude models to the Anthropic-compatible proxy endpoint', async () => {
    const fetchMock = vi.fn().mockResolvedValue(okResponse(sseStream([])))
    vi.stubGlobal('fetch', fetchMock)
    const { cb } = collector()
    await streamForProvider(
      'genspark',
      { apiKey: 'gsk-k', model: 'claude-opus-4-7' },
      'sys',
      [],
      [],
      100,
      cb,
    ).catch(() => {})
    expect(fetchMock).toHaveBeenCalledWith(
      'https://www.genspark.ai/api/anthropic/v1/messages',
      expect.objectContaining({ headers: expect.objectContaining({ 'x-api-key': 'gsk-k' }) }),
    )
  })

  it('routes other models to the OpenAI-compatible proxy', async () => {
    const fetchMock = vi.fn().mockResolvedValue(okResponse(sseStream(['data: [DONE]'])))
    vi.stubGlobal('fetch', fetchMock)
    const { cb } = collector()
    await streamForProvider(
      'genspark',
      { apiKey: 'gsk-k', model: 'gpt-5.2' },
      'sys',
      [],
      [],
      100,
      cb,
    ).catch(() => {})
    expect(fetchMock).toHaveBeenCalledWith(
      'https://www.genspark.ai/api/llm_proxy/v1/chat/completions',
      expect.anything(),
    )
  })

  it('stamps X-Agent-Type on both proxy routes for billing attribution', async () => {
    for (const model of ['claude-opus-4-7', 'gpt-5.2']) {
      const fetchMock = vi.fn().mockResolvedValue(okResponse(sseStream([])))
      vi.stubGlobal('fetch', fetchMock)
      const { cb } = collector()
      await streamForProvider('genspark', { apiKey: 'gsk-k', model }, 'sys', [], [], 100, cb).catch(
        () => {},
      )
      expect(fetchMock).toHaveBeenCalledWith(
        expect.anything(),
        expect.objectContaining({
          headers: expect.objectContaining({ 'X-Agent-Type': 'genoffice' }),
        }),
      )
    }
  })

  it('never sends X-Agent-Type to direct vendor APIs', async () => {
    for (const [provider, model] of [
      ['anthropic', 'claude-opus-4-7'],
      ['gemini', 'gemini-2.5-flash'],
      ['openai', 'gpt-4.1-mini'],
    ] as const) {
      const fetchMock = vi.fn().mockResolvedValue(okResponse(sseStream([])))
      vi.stubGlobal('fetch', fetchMock)
      const { cb } = collector()
      await streamForProvider(provider, { apiKey: 'k', model }, 'sys', [], [], 100, cb).catch(
        () => {},
      )
      const headers = fetchMock.mock.calls[0]![1].headers as Record<string, string>
      expect(headers['X-Agent-Type']).toBeUndefined()
    }
  })

  it('opencode: sends the renderer session id as x-opencode-session on every route', async () => {
    for (const [provider, model] of [
      ['opencode-go', 'kimi-k2.7-code'],
      ['opencode-go', 'minimax-m3'],
      ['opencode-zen', 'claude-sonnet-5'],
      ['opencode-zen', 'gemini-3.7-flash'],
    ] as const) {
      const fetchMock = vi.fn().mockResolvedValue(okResponse(sseStream([])))
      vi.stubGlobal('fetch', fetchMock)
      const { cb } = collector()
      await streamForProvider(provider, { apiKey: 'k', model }, 'sys', [], [], 100, {
        ...cb,
        sessionId: 'tab-42',
      }).catch(() => {})
      const headers = fetchMock.mock.calls[0]![1].headers as Record<string, string>
      expect(headers['x-opencode-session']).toBe('tab-42')
    }
  })

  it('opencode: a turn without a renderer session id still carries a session header', async () => {
    const fetchMock = vi.fn().mockResolvedValue(okResponse(sseStream([])))
    vi.stubGlobal('fetch', fetchMock)
    await streamForProvider(
      'opencode-go',
      { apiKey: 'k', model: 'kimi-k2.7-code' },
      'sys',
      [],
      [],
      100,
      collector().cb,
    ).catch(() => {})
    const headers = fetchMock.mock.calls[0]![1].headers as Record<string, string>
    expect(headers['x-opencode-session']).toMatch(/^[0-9a-f-]{36}$/)
  })

  it('never sends x-opencode-session to other gateways', async () => {
    const fetchMock = vi.fn().mockResolvedValue(okResponse(sseStream([])))
    vi.stubGlobal('fetch', fetchMock)
    await streamForProvider('kimi', { apiKey: 'k', model: 'kimi-k3' }, 'sys', [], [], 100, {
      ...collector().cb,
      sessionId: 'tab-42',
    }).catch(() => {})
    const headers = fetchMock.mock.calls[0]![1].headers as Record<string, string>
    expect(headers['x-opencode-session']).toBeUndefined()
  })
})

describe('streamForProvider: 200 + non-stream JSON instead of SSE', () => {
  const creditsNotice =
    'Your Genspark credits have been exhausted. Please visit https://www.genspark.ai/pricing to purchase more credits.'
  const json = (value: unknown) =>
    new Response(JSON.stringify(value), {
      status: 200,
      headers: { 'Content-Type': 'application/json' },
    })

  it('anthropic route: a credits-exhausted notice becomes AiCreditsError with the notice text', async () => {
    vi.stubGlobal(
      'fetch',
      vi.fn().mockResolvedValue(
        json({
          type: 'message',
          role: 'assistant',
          content: [{ type: 'text', text: creditsNotice }],
          stop_reason: 'end_turn',
          usage: { input_tokens: 0, output_tokens: 0 },
        }),
      ),
    )
    const { deltas, cb } = collector()
    const run = streamForProvider('anthropic', { apiKey: 'k', model: 'm' }, 'sys', [], [], 100, cb)
    await expect(run).rejects.toBeInstanceOf(AiCreditsError)
    await expect(run).rejects.toThrow(/credits have been exhausted/)
    expect(deltas).toEqual([])
  })

  it('gemini route: zero usage + a pricing link counts as a credits notice', async () => {
    vi.stubGlobal(
      'fetch',
      vi.fn().mockResolvedValue(
        json({
          candidates: [
            {
              content: {
                parts: [{ text: 'Out of quota, visit https://www.genspark.ai/pricing to top up.' }],
              },
            },
          ],
          usageMetadata: { promptTokenCount: 0, candidatesTokenCount: 0, totalTokenCount: 0 },
        }),
      ),
    )
    const { cb } = collector()
    await expect(
      streamForProvider('gemini', { apiKey: 'k', model: 'm' }, 'sys', [], [], 100, cb),
    ).rejects.toBeInstanceOf(AiCreditsError)
  })

  it('openai route: an insufficient-credits message becomes AiCreditsError', async () => {
    vi.stubGlobal(
      'fetch',
      vi.fn().mockResolvedValue(
        json({
          choices: [{ message: { role: 'assistant', content: 'Insufficient credits remaining.' } }],
          usage: { prompt_tokens: 0, completion_tokens: 0 },
        }),
      ),
    )
    const { cb } = collector()
    await expect(
      streamForProvider('openai', { apiKey: 'k', model: 'm' }, 'sys', [], [], 100, cb),
    ).rejects.toBeInstanceOf(AiCreditsError)
  })

  it('a non-credits notice is emitted as the reply text instead of an empty turn', async () => {
    vi.stubGlobal(
      'fetch',
      vi.fn().mockResolvedValue(
        json({
          type: 'message',
          content: [{ type: 'text', text: 'The service is under maintenance until 06:00 UTC.' }],
          usage: { input_tokens: 3, output_tokens: 12 },
        }),
      ),
    )
    const { deltas, cb } = collector()
    await streamForProvider('anthropic', { apiKey: 'k', model: 'm' }, 'sys', [], [], 100, cb)
    expect(deltas.join('')).toBe('The service is under maintenance until 06:00 UTC.')
  })

  it('anthropic route: a JSON body over the per-turn tool-call budget stops at the same cap as SSE', async () => {
    vi.stubGlobal(
      'fetch',
      vi.fn().mockResolvedValue(
        json({
          type: 'message',
          content: Array.from({ length: 150 }, (_, i) => ({
            type: 'tool_use',
            id: `t${i}`,
            name: 'do_thing',
            input: { index: i },
          })),
          stop_reason: 'tool_use',
        }),
      ),
    )
    const { toolCalls, cb } = collector()
    await expect(
      streamForProvider('anthropic', { apiKey: 'k', model: 'm' }, 'sys', [], [], 100, cb),
    ).rejects.toThrow(/Too many streamed tool calls/)
    expect(toolCalls).toHaveLength(0)
  })

  it('gemini route: a JSON body over the per-turn tool-call budget stops at the same cap as SSE', async () => {
    vi.stubGlobal(
      'fetch',
      vi.fn().mockResolvedValue(
        json(
          Array.from({ length: 150 }, (_, i) => ({
            candidates: [
              { content: { parts: [{ functionCall: { name: 'do_thing', args: { index: i } } }] } },
            ],
          })),
        ),
      ),
    )
    const { toolCalls, cb } = collector()
    await expect(
      streamForProvider('gemini', { apiKey: 'k', model: 'm' }, 'sys', [], [], 100, cb),
    ).rejects.toThrow(/Too many streamed tool calls/)
    expect(toolCalls).toHaveLength(100)
  })

  it('openai route: a JSON body over the per-turn tool-call budget stops at the same cap as SSE', async () => {
    vi.stubGlobal(
      'fetch',
      vi.fn().mockResolvedValue(
        json({
          choices: [
            {
              message: {
                tool_calls: Array.from({ length: 150 }, (_, i) => ({
                  id: `c${i}`,
                  function: { name: 'do_thing', arguments: `{"index":${i}}` },
                })),
              },
              finish_reason: 'tool_calls',
            },
          ],
        }),
      ),
    )
    const { toolCalls, cb } = collector()
    await expect(
      streamForProvider('openai', { apiKey: 'k', model: 'm' }, 'sys', [], [], 100, cb),
    ).rejects.toThrow(/Too many streamed tool calls/)
    expect(toolCalls).toHaveLength(0)
  })

  it('an unextractable body throws with a body summary', async () => {
    vi.stubGlobal(
      'fetch',
      vi.fn().mockResolvedValue(
        new Response('not json at all', {
          status: 200,
          headers: { 'Content-Type': 'application/json' },
        }),
      ),
    )
    const { cb } = collector()
    await expect(
      streamForProvider('anthropic', { apiKey: 'k', model: 'm' }, 'sys', [], [], 100, cb),
    ).rejects.toThrow(/Claude returned an unparseable JSON body: not json at all/)
  })

  it('JSON without a message text also falls back to the body summary', async () => {
    vi.stubGlobal('fetch', vi.fn().mockResolvedValue(json({ choices: [] })))
    const { cb } = collector()
    await expect(
      streamForProvider('openai', { apiKey: 'k', model: 'm' }, 'sys', [], [], 100, cb),
    ).rejects.toThrow(/The model returned no content: \{"choices":\[\]\}/)
  })

  it('a missing Content-Type is still treated as a stream', async () => {
    const body = sseStream([
      'data: {"type":"content_block_delta","index":0,"delta":{"type":"text_delta","text":"ok"}}',
      'data: {"type":"message_delta","delta":{"stop_reason":"end_turn"}}',
    ])
    vi.stubGlobal('fetch', vi.fn().mockResolvedValue(okResponse(body)))
    const { deltas, cb } = collector()
    await streamForProvider('anthropic', { apiKey: 'k', model: 'm' }, 'sys', [], [], 100, cb)
    expect(deltas.join('')).toBe('ok')
  })
})

it('rejects an unknown provider id', async () => {
  const { cb } = collector()
  await expect(
    streamForProvider('unknown' as never, { apiKey: 'k', model: 'm' }, 'sys', [], [], 100, cb),
  ).rejects.toThrow(/Unknown provider/)
})

describe('streamForProvider: interleaved-thinking reasoning', () => {
  const reasoningTurn = () =>
    okResponse(
      sseStream([
        'data: {"choices":[{"delta":{"reasoning_content":"hmm "}}]}',
        'data: {"choices":[{"delta":{"reasoning_content":"ok"}}]}',
        'data: {"choices":[{"delta":{"content":"hi"},"finish_reason":"stop"}]}',
      ]),
    )
  const toolLoopMessages = [
    { role: 'user' as const, text: 'q' },
    {
      role: 'assistant' as const,
      text: '',
      toolCalls: [{ id: 't1', name: 'f', input: {} }],
      reasoning: 'earlier thoughts',
    },
    { role: 'tool' as const, results: [{ id: 't1', name: 'f', output: '42' }] },
  ]

  it('surfaces reasoning deltas and echoes stored reasoning for thinking families', async () => {
    const fetchMock = vi.fn().mockImplementation(() => Promise.resolve(reasoningTurn()))
    vi.stubGlobal('fetch', fetchMock)
    const reasoning: string[] = []
    const { deltas, cb } = collector()
    await streamForProvider(
      'genspark',
      { apiKey: 'k', model: 'deep-seek-v4-flash' },
      'sys',
      toolLoopMessages,
      [],
      100,
      { ...cb, onReasoningDelta: (t) => reasoning.push(t) },
    )
    expect(reasoning.join('')).toBe('hmm ok')
    expect(deltas.join('')).toBe('hi')
    const body = JSON.parse((fetchMock.mock.calls[0]![1] as RequestInit).body as string)
    const assistant = body.messages.find((m: { role: string }) => m.role === 'assistant')
    expect(assistant.reasoning_content).toBe('earlier thoughts')
  })

  it('does not echo reasoning to families that never emitted it over this protocol', async () => {
    const fetchMock = vi.fn().mockImplementation(() => Promise.resolve(reasoningTurn()))
    vi.stubGlobal('fetch', fetchMock)
    await streamForProvider(
      'genspark',
      { apiKey: 'k', model: 'gpt-5.6-luna' },
      'sys',
      toolLoopMessages,
      [],
      100,
      collector().cb,
    )
    const body = JSON.parse((fetchMock.mock.calls[0]![1] as RequestInit).body as string)
    const assistant = body.messages.find((m: { role: string }) => m.role === 'assistant')
    expect('reasoning_content' in assistant).toBe(false)
  })
})

describe('streamForProvider: a connection dropped mid tool arguments is not an empty stream', () => {
  // Tool arguments are buffered upstream; the Genspark gateway closes the SSE
  // after ~125s of that silence. The turn was billed and in progress, so it
  // must not match the "(empty stream)" contract that agent-core replays.
  it('anthropic: open tool_use block with no stop_reason rejects as a dropped connection', async () => {
    const body = sseStream([
      'data: {"type":"message_start","message":{}}',
      'data: {"type":"content_block_start","index":0,"content_block":{"type":"tool_use","id":"t1","name":"write_html"}}',
      'data: {"type":"content_block_delta","index":0,"delta":{"type":"input_json_delta","partial_json":""}}',
      'data: {"type":"content_block_delta","index":0,"delta":{"type":"input_json_delta","partial_json":"{\\"html\\":\\"<!doc"}}',
    ])
    vi.stubGlobal('fetch', vi.fn().mockResolvedValue(okResponse(body)))
    const { cb, toolCalls } = collector()
    const run = streamForProvider(
      'anthropic',
      { apiKey: 'k', model: 'claude-sonnet-5' },
      'sys',
      [],
      [],
      100,
      cb,
    )
    await expect(run).rejects.toThrow(/connection was dropped/)
    await expect(run).rejects.not.toThrow(/empty stream/)
    expect(toolCalls).toEqual([])
  })

  it('openai-compatible: half-received tool arguments with no finish reject as a dropped connection', async () => {
    const body = sseStream([
      'data: {"choices":[{"delta":{"tool_calls":[{"index":0,"id":"c1","function":{"name":"write_html","arguments":"{\\"html\\":"}}]}}]}',
      'data: {"choices":[{"delta":{"tool_calls":[{"index":0,"function":{"arguments":"\\"<!doctype"}}]}}]}',
    ])
    vi.stubGlobal('fetch', vi.fn().mockResolvedValue(okResponse(body)))
    const { cb, toolCalls } = collector()
    const run = streamForProvider(
      'openai',
      { apiKey: 'k', model: 'gpt-4.1-mini' },
      'sys',
      [],
      [],
      100,
      cb,
    )
    await expect(run).rejects.toThrow(/connection was dropped/)
    await expect(run).rejects.not.toThrow(/empty stream/)
    expect(toolCalls).toEqual([])
  })

  it('openai-compatible: complete arguments with [DONE] still flush as a tool call', async () => {
    const body = sseStream([
      'data: {"choices":[{"delta":{"tool_calls":[{"index":0,"id":"c1","function":{"name":"ping","arguments":"{\\"a\\":1}"}}]}}]}',
      'data: [DONE]',
    ])
    vi.stubGlobal('fetch', vi.fn().mockResolvedValue(okResponse(body)))
    const { cb, toolCalls } = collector()
    await streamForProvider(
      'openai',
      { apiKey: 'k', model: 'gpt-4.1-mini' },
      'sys',
      [],
      [],
      100,
      cb,
    )
    expect(toolCalls.map((c) => [c.name, c.input])).toEqual([['ping', { a: 1 }]])
  })
})

describe('jsonBodyInsteadOfSse', () => {
  it('detects JSON bodies regardless of Content-Type casing', async () => {
    const payload = JSON.stringify({ choices: [] })
    for (const contentType of [
      'application/json',
      'Application/JSON',
      'APPLICATION/JSON; charset=utf-8',
      'Application/Json; charset=utf-8',
    ]) {
      const res = new Response(payload, { status: 200, headers: { 'content-type': contentType } })
      await expect(jsonBodyInsteadOfSse(res)).resolves.toBe(payload)
    }
    const sse = new Response('data: hi\n', {
      status: 200,
      headers: { 'content-type': 'text/event-stream' },
    })
    await expect(jsonBodyInsteadOfSse(sse)).resolves.toBeNull()
  })
})

describe('parseToolInput', () => {
  it('rejects non-object JSON through the inputError channel (genoffice#1106)', () => {
    for (const raw of ['null', '[]', '42', '"x"', 'true']) {
      const r = parseToolInput(raw)
      expect(r.input).toEqual({})
      expect(r.error).toMatch(/must be a JSON object/)
    }
    expect(parseToolInput('{"a":1}')).toEqual({ input: { a: 1 } })
    expect(parseToolInput('')).toEqual({ input: {} })
  })
  it('fails instead of returning merged members when a quote repair is ambiguous', () => {
    // A repair that swallows `", "k1":` into a value would be wrong data; an error lets the model retry
    const raw = '{"k0":"y"z",","k1":"„Minta", aalma"}'
    const r = parseToolInput(raw)
    expect(r.error).toBeDefined()
    expect(r.input).toEqual({})
  })
  it('keeps a plain-quoted value intact after a low-9 quote closed in the previous member', () => {
    expect(parseToolInput('{"a":"„x","b":"y "q" z"}')).toEqual({ input: { a: '„x', b: 'y "q" z' } })
  })
  it('repairs a low-9 opening quote closed with a plain " before a comma or colon', () => {
    // Shape measured from glm-5.3-flash writing Hungarian copy: „…" with an ASCII closer
    const raw =
      '{"title":"Az „Minta Papír Kft", a piacvezető","brief":"Kiemelt doboz: a „hónap terméke": füzet"}'
    expect(() => JSON.parse(raw)).toThrow()
    const r = parseToolInput(raw)
    expect(r.error).toBeUndefined()
    expect(r.input).toEqual({
      title: 'Az „Minta Papír Kft", a piacvezető',
      brief: 'Kiemelt doboz: a „hónap terméke": füzet',
    })
  })

  it('still repairs a value whose low-9 quote never closes', () => {
    const r = parseToolInput('{"a":"„nyitva","b":"x "y" z"}')
    expect(r.error).toBeUndefined()
    expect(r.input).toEqual({ a: '„nyitva', b: 'x "y" z' })
  })
})
