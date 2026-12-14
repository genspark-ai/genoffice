import { describe, expect, it, vi } from 'vitest'
import {
  AgentLoop,
  COMPLETED_VIA_TOOLS_TEXT,
  CONTEXT_OMITTED_NOTE,
  CONTEXT_SUPERSEDES_NOTE,
  TOOL_ABORTED_OUTPUT,
  composeSkills,
  coerceArgumentFields,
  invalidArgumentFields,
  missingRequiredFields,
  runtimePreamble,
  type AgentMessage,
  type AgentSkill,
  type AgentStreamCallbacks,
  type AgentToolCall,
  type AgentToolDef,
  type AgentTransport,
  type ToolExecution,
} from '../src'

/** transport scripted turn by turn; exposes the callbacks for manual driving */
function scriptedTransport(script: Array<(cb: AgentStreamCallbacks) => void>): AgentTransport & {
  requests: Array<{ messageCount: number; toolCount: number; system: string }>
  cancels: number
} {
  let turn = 0
  const transport = {
    requests: [] as Array<{ messageCount: number; toolCount: number; system: string }>,
    cancels: 0,
    lastCallbacks: null as AgentStreamCallbacks | null,
    stream(
      request: { system: string; messages: AgentMessage[]; tools: unknown[] },
      cb: AgentStreamCallbacks,
    ) {
      transport.requests.push({
        messageCount: request.messages.length,
        toolCount: request.tools.length,
        system: request.system,
      })
      transport.lastCallbacks = cb
      const step = script[turn++]
      if (step) queueMicrotask(() => step(cb))
      return {
        cancel: () => {
          transport.cancels++
          queueMicrotask(() => cb.onDone())
        },
      }
    },
  }
  return transport
}

function makeSkill(execute?: (call: AgentToolCall) => ToolExecution): AgentSkill {
  return {
    id: 'test',
    systemPrompt: 'system',
    tools: [{ name: 'do_thing', description: 'd', inputSchema: { type: 'object' } }],
    buildContext: () => 'CTX',
    executeTool: execute ?? (() => ({ output: 'ok', summary: 'done', mutated: true })),
  }
}

const flush = () => new Promise((r) => setTimeout(r, 0))

describe('runtimePreamble', () => {
  it('formats the local calendar date', () => {
    expect(runtimePreamble(new Date(2026, 8, 3, 23, 30))).toBe(
      "Today's date is 2026-09-03; the current year is 2026.\n\n",
    )
  })
})

describe('AgentLoop', () => {
  it('tells the model the current date at the top of the system prompt', async () => {
    const transport = scriptedTransport([(cb) => cb.onDone()])
    const loop = new AgentLoop({ transport, skill: makeSkill(), systemSuffix: () => '\nSUFFIX' })
    loop.run('q')
    await flush()
    expect(transport.requests[0].system).toBe(runtimePreamble() + 'system\nSUFFIX')
  })

  it('runs a plain-text turn to completion', async () => {
    const transport = scriptedTransport([
      (cb) => {
        cb.onDelta('Hello')
        cb.onDelta(', world')
        cb.onDone()
      },
    ])
    const onDone = vi.fn()
    const onText = vi.fn()
    const loop = new AgentLoop({ transport, skill: makeSkill(), events: { onDone, onText } })
    loop.run('question')
    await flush()
    expect(onText).toHaveBeenLastCalledWith('Hello, world')
    expect(onDone).toHaveBeenCalledWith({
      text: 'Hello, world',
      cancelled: false,
      turnLimit: false,
    })
    expect(loop.busy).toBe(false)
    // user message carries the skill context
    expect(loop.messages[0]).toEqual({ role: 'user', text: 'question\n\nCTX' })
    expect(loop.messages[1]).toEqual({ role: 'assistant', text: 'Hello, world' })
  })

  it('keeps earlier context snapshots while the prompt cache is warm', async () => {
    const transport = scriptedTransport([(cb) => cb.onDone(), (cb) => cb.onDone()])
    let now = 1_000_000
    const loop = new AgentLoop({ transport, skill: makeSkill(), now: () => now })
    loop.run('first')
    await flush()
    now += 60_000
    loop.run('second')
    await flush()
    // history stays append-only: the second request extends the first one's prefix
    expect(loop.messages[0]).toEqual({ role: 'user', text: 'first\n\nCTX' })
    expect(loop.messages[2]).toEqual({
      role: 'user',
      text: `second\n\n${CONTEXT_SUPERSEDES_NOTE}\nCTX`,
    })
  })

  it('folds every stale context snapshot once the prompt cache has gone cold', async () => {
    const transport = scriptedTransport([
      (cb) => cb.onDone(),
      (cb) => cb.onDone(),
      (cb) => cb.onDone(),
    ])
    let now = 1_000_000
    const loop = new AgentLoop({ transport, skill: makeSkill(), now: () => now })
    loop.run('first')
    await flush()
    now += 60_000
    loop.run('second')
    await flush()
    now += 5 * 60_000
    loop.run('third')
    await flush()
    expect(loop.messages[0]).toEqual({ role: 'user', text: `first\n\n${CONTEXT_OMITTED_NOTE}` })
    expect(loop.messages[2]).toEqual({ role: 'user', text: `second\n\n${CONTEXT_OMITTED_NOTE}` })
    expect(loop.messages[4]).toEqual({ role: 'user', text: 'third\n\nCTX' })
  })

  it('folds stale context snapshots in a warm history once they outgrow their allowance', async () => {
    const transport = scriptedTransport([
      (cb) => cb.onDone(),
      (cb) => cb.onDone(),
      (cb) => cb.onDone(),
    ])
    const big = 'x'.repeat(30 * 1024)
    const loop = new AgentLoop({
      transport,
      skill: { ...makeSkill(), buildContext: () => big },
      now: () => 1_000_000,
    })
    loop.run('first')
    await flush()
    loop.run('second')
    await flush()
    expect(loop.messages[0]).toEqual({ role: 'user', text: `first\n\n${big}` })
    loop.run('third')
    await flush()
    expect(loop.messages[0]).toEqual({ role: 'user', text: `first\n\n${CONTEXT_OMITTED_NOTE}` })
    expect(loop.messages[2]).toEqual({ role: 'user', text: `second\n\n${CONTEXT_OMITTED_NOTE}` })
  })

  it('folds stale snapshots in a warm history when the new run carries no context', async () => {
    const transport = scriptedTransport([(cb) => cb.onDone(), (cb) => cb.onDone()])
    let ctx = 'CTX'
    const loop = new AgentLoop({
      transport,
      skill: { ...makeSkill(), buildContext: () => ctx },
      now: () => 1_000_000,
    })
    loop.run('first')
    await flush()
    ctx = ''
    loop.run('second')
    await flush()
    expect(loop.messages[0]).toEqual({ role: 'user', text: `first\n\n${CONTEXT_OMITTED_NOTE}` })
    expect(loop.messages[2]).toEqual({ role: 'user', text: 'second' })
  })

  it('leaves a context-free user message alone on the next run', async () => {
    const transport = scriptedTransport([(cb) => cb.onDone(), (cb) => cb.onDone()])
    const loop = new AgentLoop({ transport, skill: { ...makeSkill(), buildContext: () => '' } })
    loop.run('first')
    await flush()
    loop.run('second')
    await flush()
    expect(loop.messages[0]).toEqual({ role: 'user', text: 'first' })
  })

  it('attaches images to the user message (and omits the field without any)', async () => {
    const transport = scriptedTransport([
      (cb) => {
        cb.onDelta('I can see it')
        cb.onDone()
      },
    ])
    const loop = new AgentLoop({ transport, skill: makeSkill() })
    const images = [{ base64: 'AAAA', mime: 'image/png' }]
    loop.run('describe the image', images)
    await flush()
    expect(loop.messages[0]).toEqual({ role: 'user', text: 'describe the image\n\nCTX', images })
    expect('images' in (loop.messages[0] as object)).toBe(true)
  })

  it('executes tools and loops back to the model', async () => {
    const transport = scriptedTransport([
      (cb) => {
        cb.onDelta('Let me edit the document first')
        cb.onToolCall({ id: 't1', name: 'do_thing', input: { a: 1 } })
        cb.onDone()
      },
      (cb) => {
        cb.onDelta('All done')
        cb.onDone()
      },
    ])
    const executed: AgentToolCall[] = []
    const skill = makeSkill((call) => {
      executed.push(call)
      return { output: 'result-1', summary: 'changed 1 spot', mutated: true }
    })
    const onToolExecuted = vi.fn()
    const onDone = vi.fn()
    const loop = new AgentLoop({
      transport,
      skill,
      captureSnapshot: () => 'SNAP',
      events: { onToolExecuted, onDone },
    })
    loop.run('make a change')
    await flush()
    await flush()

    expect(executed).toHaveLength(1)
    // first mutation carries the pre-tool snapshot
    expect(onToolExecuted).toHaveBeenCalledWith(expect.objectContaining({ snapshotBefore: 'SNAP' }))
    expect(onDone).toHaveBeenCalledWith({ text: 'All done', cancelled: false, turnLimit: false })
    // history: user / assistant+tools / tool results / assistant
    expect(loop.messages.map((m) => m.role)).toEqual(['user', 'assistant', 'tool', 'assistant'])
    const toolMsg = loop.messages[2] as Extract<AgentMessage, { role: 'tool' }>
    expect(toolMsg.results[0]).toEqual({
      id: 't1',
      name: 'do_thing',
      output: 'result-1',
      isError: undefined,
    })
    // second request included the tool round-trip
    expect(transport.requests[1].messageCount).toBe(3)
  })

  it('stores streamed reasoning on the tool-calling assistant message and drops it on the next run', async () => {
    const transport = scriptedTransport([
      (cb) => {
        cb.onReasoning?.('the user wants ')
        cb.onReasoning?.('a change')
        cb.onToolCall({ id: 't1', name: 'do_thing', input: {} })
        cb.onDone()
      },
      (cb) => {
        cb.onDelta('All done')
        cb.onDone()
      },
      (cb) => {
        cb.onDelta('Done again')
        cb.onDone()
      },
    ])
    const loop = new AgentLoop({ transport, skill: makeSkill() })
    loop.run('make a change')
    await flush()
    await flush()
    const withTools = loop.messages[1] as Extract<AgentMessage, { role: 'assistant' }>
    expect(withTools.reasoning).toBe('the user wants a change')
    // the final text-only turn carries no reasoning field
    expect('reasoning' in (loop.messages[3] as object)).toBe(false)

    // a new run strips reasoning from finished runs (echo only matters inside a run's tool loop)
    loop.run('another change')
    await flush()
    const stripped = loop.messages[1] as Extract<AgentMessage, { role: 'assistant' }>
    expect(stripped.reasoning).toBeUndefined()
  })

  it('emits onToolStart before each execution, paired with onToolExecuted', async () => {
    const transport = scriptedTransport([
      (cb) => {
        cb.onToolCall({ id: 't1', name: 'do_thing', input: { a: 1 } })
        cb.onToolCall({ id: 't2', name: 'do_thing', input: { a: 2 } })
        cb.onDone()
      },
      (cb) => cb.onDone(),
    ])
    const order: string[] = []
    const loop = new AgentLoop({
      transport,
      skill: makeSkill(() => {
        order.push('exec')
        return { output: 'ok', summary: 's' }
      }),
      events: {
        onToolStart: (call) => order.push(`start:${call.id}`),
        onToolExecuted: ({ call }) => order.push(`done:${call.id}`),
      },
    })
    loop.run('x')
    await flush()
    await flush()
    expect(order).toEqual(['start:t1', 'exec', 'done:t1', 'start:t2', 'exec', 'done:t2'])
  })

  it('only the first mutating tool carries a snapshot', async () => {
    const transport = scriptedTransport([
      (cb) => {
        cb.onToolCall({ id: 't1', name: 'do_thing', input: {} })
        cb.onToolCall({ id: 't2', name: 'do_thing', input: {} })
        cb.onDone()
      },
      (cb) => cb.onDone(),
    ])
    const onToolExecuted = vi.fn()
    const loop = new AgentLoop({
      transport,
      skill: makeSkill(),
      captureSnapshot: () => 'SNAP',
      events: { onToolExecuted },
    })
    loop.run('x')
    await flush()
    await flush()
    expect(onToolExecuted).toHaveBeenCalledTimes(2)
    expect(onToolExecuted.mock.calls[0][0].snapshotBefore).toBe('SNAP')
    expect(onToolExecuted.mock.calls[1][0].snapshotBefore).toBeUndefined()
  })

  it('after maxTurns, adds a final tool-less turn that yields a partial answer', async () => {
    const alwaysTool = (cb: AgentStreamCallbacks) => {
      cb.onToolCall({ id: 'x', name: 'do_thing', input: {} })
      cb.onDone()
    }
    const finalize = (cb: AgentStreamCallbacks) => {
      cb.onDelta('partial conclusion')
      cb.onDone()
    }
    const transport = scriptedTransport([alwaysTool, alwaysTool, finalize])
    const onDone = vi.fn()
    const loop = new AgentLoop({ transport, skill: makeSkill(), maxTurns: 2, events: { onDone } })
    loop.run('x')
    await flush()
    await flush()
    await flush()
    await flush()
    // The third turn is the finalizing one: no tools offered
    expect(transport.requests).toHaveLength(3)
    expect(transport.requests[2].toolCount).toBe(0)
    // The injected turn-limit note is removed once the run ends: left in
    // history it would tell every later run that tools are forbidden
    const note = loop.messages.find((m) => m.role === 'user' && m.text.includes('turn limit'))
    expect(note).toBeUndefined()
    expect(onDone).toHaveBeenCalledWith({
      text: 'partial conclusion',
      cancelled: false,
      turnLimit: true,
    })
  })

  it('restore drops turn-limit notes persisted by older builds', () => {
    const loop = new AgentLoop({ transport: scriptedTransport([]), skill: makeSkill() })
    loop.restore([
      { role: 'user', text: 'do the thing' },
      {
        role: 'user',
        text: '[System] The tool-call turn limit for this request has been reached; no more tools may be called this turn. Answer directly from the information already gathered; if the task is unfinished, briefly state what is done and what remains.',
      },
      { role: 'assistant', text: 'partial answer' },
    ])
    expect(loop.messages.map((m) => ('text' in m ? m.text : ''))).toEqual([
      'do the thing',
      'partial answer',
    ])
  })

  it('aborts a non-mutating turn repeated identically (text, calls and outputs)', async () => {
    const sameTurn = (cb: AgentStreamCallbacks) => {
      cb.onDelta('let me read attachment 5')
      cb.onToolCall({ id: 'x', name: 'do_thing', input: { file: 5 } })
      cb.onDone()
    }
    const transport = scriptedTransport(Array.from({ length: 6 }, () => sameTurn))
    const onError = vi.fn()
    const onDone = vi.fn()
    const loop = new AgentLoop({
      transport,
      // read-only tool: identical output every time, nothing mutated
      skill: makeSkill(() => ({ output: 'attachment body', summary: 'read' })),
      events: { onError, onDone },
    })
    loop.run('go')
    for (let i = 0; i < 14; i++) await flush()
    // the first turn seeds the signature; three identical repeats abort the run
    expect(transport.requests).toHaveLength(4)
    expect(onError).toHaveBeenCalledWith(expect.stringContaining('kept repeating'))
    expect(onDone).not.toHaveBeenCalled()
    expect(loop.busy).toBe(false)
    // the failed run rolled back out of history
    expect(loop.messages).toHaveLength(0)
  })

  it('identical mutating turns are legitimate progress, not a loop', async () => {
    const sameEdit = (cb: AgentStreamCallbacks) => {
      cb.onToolCall({ id: 'x', name: 'do_thing', input: { row: 1 } })
      cb.onDone()
    }
    const done = (cb: AgentStreamCallbacks) => {
      cb.onDelta('finished')
      cb.onDone()
    }
    const transport = scriptedTransport([...Array.from({ length: 6 }, () => sameEdit), done])
    const onError = vi.fn()
    const onDone = vi.fn()
    const loop = new AgentLoop({ transport, skill: makeSkill(), events: { onError, onDone } })
    loop.run('delete the top six rows')
    for (let i = 0; i < 16; i++) await flush()
    expect(onError).not.toHaveBeenCalled()
    expect(onDone).toHaveBeenCalledWith({ text: 'finished', cancelled: false, turnLimit: false })
  })

  it('changing tool outputs break the identical-turn streak (poll-style tools survive)', async () => {
    let poll = 0
    const sameCall = (cb: AgentStreamCallbacks) => {
      cb.onToolCall({ id: 'x', name: 'do_thing', input: { job: 7 } })
      cb.onDone()
    }
    const done = (cb: AgentStreamCallbacks) => {
      cb.onDelta('finished')
      cb.onDone()
    }
    const transport = scriptedTransport([...Array.from({ length: 6 }, () => sameCall), done])
    const onError = vi.fn()
    const onDone = vi.fn()
    const loop = new AgentLoop({
      transport,
      skill: makeSkill(() => ({ output: `progress ${poll++}%`, summary: 'poll' })),
      events: { onError, onDone },
    })
    loop.run('go')
    for (let i = 0; i < 16; i++) await flush()
    expect(onError).not.toHaveBeenCalled()
    expect(onDone).toHaveBeenCalledWith({ text: 'finished', cancelled: false, turnLimit: false })
  })

  it('nudges then aborts a run that keeps getting the same read result from new inputs', async () => {
    let n = 0
    const newKeyword = (cb: AgentStreamCallbacks) => {
      cb.onToolCall({ id: 'x', name: 'do_thing', input: { query: `keyword ${n++}` } })
      cb.onDone()
    }
    const transport = scriptedTransport(Array.from({ length: 20 }, () => newKeyword))
    const onError = vi.fn()
    const onDone = vi.fn()
    const loop = new AgentLoop({
      transport,
      skill: makeSkill(() => ({ output: '(no images)', summary: 'search' })),
      events: { onError, onDone },
    })
    loop.run('go')
    for (let i = 0; i < 40; i++) await flush()
    // first call seeds; the 4th redundant result carries the nudge; the 12th aborts
    const toolMsgs = loop.messages.filter((m) => m.role === 'tool')
    expect(toolMsgs).toHaveLength(0) // rolled back
    expect(transport.requests).toHaveLength(13)
    expect(onError).toHaveBeenCalledWith(expect.stringContaining('re-reading'))
    expect(onDone).not.toHaveBeenCalled()
  })

  it('the same query repeated with churning results is a loop from the third call on', async () => {
    let n = 0
    const sameQuery = (cb: AgentStreamCallbacks) => {
      cb.onToolCall({ id: 'x', name: 'do_thing', input: { query: 'nurses tv review' } })
      cb.onDone()
    }
    const transport = scriptedTransport(Array.from({ length: 24 }, () => sameQuery))
    const onError = vi.fn()
    const onDone = vi.fn()
    const loop = new AgentLoop({
      transport,
      // results differ every time, as a live web search does
      skill: makeSkill(() => ({ output: `result ${n++}`, summary: 'search' })),
      events: { onError, onDone },
    })
    loop.run('go')
    for (let i = 0; i < 50; i++) await flush()
    // calls 1-2 are free, calls 3..14 are twelve redundant turns, then the run aborts
    expect(transport.requests).toHaveLength(14)
    expect(onError).toHaveBeenCalledWith(expect.stringContaining('re-reading'))
    expect(onDone).not.toHaveBeenCalled()
  })

  it('the redundant-read nudge is appended to the tool result once per streak', async () => {
    let n = 0
    const newKeyword = (cb: AgentStreamCallbacks) => {
      cb.onToolCall({ id: 'x', name: 'do_thing', input: { query: `keyword ${n++}` } })
      cb.onDone()
    }
    const done = (cb: AgentStreamCallbacks) => {
      cb.onDelta('finished')
      cb.onDone()
    }
    const transport = scriptedTransport([...Array.from({ length: 6 }, () => newKeyword), done])
    const onDone = vi.fn()
    const loop = new AgentLoop({
      transport,
      skill: makeSkill(() => ({ output: '(no images)', summary: 'search' })),
      events: { onDone },
    })
    loop.run('go')
    for (let i = 0; i < 20; i++) await flush()
    expect(onDone).toHaveBeenCalledWith({ text: 'finished', cancelled: false, turnLimit: false })
    const outputs = loop.messages
      .filter((m): m is Extract<AgentMessage, { role: 'tool' }> => m.role === 'tool')
      .map((m) => m.results[0]!.output)
    expect(outputs.filter((o) => o.includes('[System] Recent tool calls'))).toHaveLength(1)
    expect(outputs[4]).toContain('[System] Recent tool calls')
  })

  it('an edit resets the redundant-read streak; distinct reads never count', async () => {
    let n = 0
    const sameResult = (cb: AgentStreamCallbacks) => {
      cb.onToolCall({ id: 'x', name: 'do_thing', input: { query: `k${n++}` } })
      cb.onDone()
    }
    const edit = (cb: AgentStreamCallbacks) => {
      cb.onToolCall({ id: 'e', name: 'do_thing', input: { edit: true } })
      cb.onDone()
    }
    const done = (cb: AgentStreamCallbacks) => {
      cb.onDelta('finished')
      cb.onDone()
    }
    const transport = scriptedTransport([
      ...Array.from({ length: 10 }, () => sameResult),
      edit,
      ...Array.from({ length: 10 }, () => sameResult),
      done,
    ])
    const onError = vi.fn()
    const onDone = vi.fn()
    const loop = new AgentLoop({
      transport,
      skill: makeSkill((call) =>
        call.input.edit
          ? { output: 'ok', summary: 'edit', mutated: true }
          : { output: '(no images)', summary: 'search' },
      ),
      events: { onError, onDone },
    })
    loop.run('go')
    for (let i = 0; i < 50; i++) await flush()
    expect(onError).not.toHaveBeenCalled()
    expect(onDone).toHaveBeenCalledWith({ text: 'finished', cancelled: false, turnLimit: false })
  })

  it('aborts after eight consecutive turns where every tool call failed', async () => {
    const failingTurn = (n: number) => (cb: AgentStreamCallbacks) => {
      // vary the input so the identical-turn guard does not trip first
      cb.onToolCall({ id: `t${n}`, name: 'nope', input: { n } })
      cb.onDone()
    }
    const transport = scriptedTransport(Array.from({ length: 10 }, (_, i) => failingTurn(i)))
    const onError = vi.fn()
    const loop = new AgentLoop({
      transport,
      skill: makeSkill(() => ({ output: 'Unknown tool: nope', isError: true, summary: 'nope' })),
      events: { onError },
    })
    loop.run('go')
    for (let i = 0; i < 20; i++) await flush()
    expect(transport.requests).toHaveLength(8)
    expect(onError).toHaveBeenCalledWith(expect.stringContaining('Every tool call failed'))
  })

  it('a successful tool call resets the failed-turn streak', async () => {
    const failingTurn = (n: number) => (cb: AgentStreamCallbacks) => {
      cb.onToolCall({ id: `f${n}`, name: 'do_thing', input: { n, fail: true } })
      cb.onDone()
    }
    const okTurn = (cb: AgentStreamCallbacks) => {
      cb.onToolCall({ id: 'ok', name: 'do_thing', input: { fail: false } })
      cb.onDone()
    }
    const done = (cb: AgentStreamCallbacks) => {
      cb.onDelta('finished')
      cb.onDone()
    }
    const transport = scriptedTransport([
      ...Array.from({ length: 7 }, (_, i) => failingTurn(i)),
      okTurn,
      ...Array.from({ length: 7 }, (_, i) => failingTurn(7 + i)),
      done,
    ])
    const onError = vi.fn()
    const onDone = vi.fn()
    const loop = new AgentLoop({
      transport,
      skill: makeSkill((call) =>
        (call.input as { fail?: boolean }).fail
          ? { output: 'boom', isError: true, summary: 'x' }
          : { output: 'ok', summary: 'x' },
      ),
      events: { onError, onDone },
    })
    loop.run('go')
    for (let i = 0; i < 40; i++) await flush()
    expect(onError).not.toHaveBeenCalled()
    expect(onDone).toHaveBeenCalledWith({ text: 'finished', cancelled: false, turnLimit: false })
  })

  it('cancel drops pending tool calls and finalizes the run', async () => {
    const transport = scriptedTransport([
      (cb) => {
        cb.onDelta('partial')
        cb.onToolCall({ id: 't1', name: 'do_thing', input: {} })
        // no onDone: waits for cancel
      },
    ])
    const executed: AgentToolCall[] = []
    const skill = makeSkill((call) => {
      executed.push(call)
      return { output: 'ok', summary: 's' }
    })
    const onDone = vi.fn()
    const loop = new AgentLoop({ transport, skill, events: { onDone } })
    loop.run('x')
    await flush()
    loop.cancel()
    await flush()
    expect(transport.cancels).toBe(1)
    expect(executed).toHaveLength(0)
    expect(onDone).toHaveBeenCalledWith({ text: 'partial', cancelled: true, turnLimit: false })
    // assistant message stored without toolCalls (no results would follow)
    expect(loop.messages[1]).toEqual({ role: 'assistant', text: 'partial' })
  })

  it('cancel during tool execution aborts the signal, skips remaining tools and starts no new turn', async () => {
    const transport = scriptedTransport([
      (cb) => {
        cb.onToolCall({ id: 't1', name: 'do_thing', input: {} })
        cb.onToolCall({ id: 't2', name: 'do_thing', input: {} })
        cb.onDone()
      },
      // The second turn should never be requested (no return to the model after cancel)
      (cb) => cb.onDone(),
    ])
    const seen: Array<{ id: string; abortedAfterCancel: boolean }> = []
    let loop: AgentLoop | null = null
    const skill = makeSkill()
    skill.executeTool = (call, signal) => {
      // Simulate the user hitting stop while a long tool is running
      loop?.cancel()
      seen.push({ id: call.id, abortedAfterCancel: signal?.aborted === true })
      return { output: 'ok', summary: 's', mutated: true }
    }
    const onDone = vi.fn()
    loop = new AgentLoop({ transport, skill, events: { onDone } })
    loop.run('x')
    await flush()
    await flush()
    // Only the first tool ran; after cancel the signal is aborted right away (long tools' inner loops break on it)
    expect(seen).toEqual([{ id: 't1', abortedAfterCancel: true }])
    // The second tool didn't run, but a paired error result was added (tool_use/tool_result stay paired)
    const toolMsg = loop.messages[2] as Extract<AgentMessage, { role: 'tool' }>
    expect(toolMsg.results.map((r) => r.id)).toEqual(['t1', 't2'])
    expect(toolMsg.results[1].isError).toBe(true)
    // No further model request; the run finishes as cancelled
    expect(transport.requests).toHaveLength(1)
    expect(onDone).toHaveBeenCalledTimes(1)
    expect(onDone).toHaveBeenCalledWith({ text: '', cancelled: true, turnLimit: false })
    expect(loop.busy).toBe(false)
  })

  it('settles the run on stop even when a long tool never checks the signal', async () => {
    const transport = scriptedTransport([
      (cb) => {
        cb.onDelta('working')
        cb.onToolCall({ id: 't1', name: 'do_thing', input: {} })
        cb.onToolCall({ id: 't2', name: 'do_thing', input: {} })
        cb.onDone()
      },
      // The second turn must never be requested (no return to the model after cancel)
      (cb) => cb.onDone(),
    ])
    let releaseTool: (() => void) | undefined
    const started: string[] = []
    const skill = makeSkill()
    skill.executeTool = (call) => {
      started.push(call.id)
      return new Promise<ToolExecution>((resolve) => {
        releaseTool = () => resolve({ output: 'late', summary: 's', mutated: true })
      })
    }
    const onDone = vi.fn()
    const onToolExecuted = vi.fn()
    const loop = new AgentLoop({ transport, skill, events: { onDone, onToolExecuted } })
    loop.run('x')
    await flush()
    expect(started).toEqual(['t1'])
    expect(onDone).not.toHaveBeenCalled()
    loop.cancel()
    await flush()
    await flush()
    // The turn is over without the tool ever settling
    expect(onDone).toHaveBeenCalledTimes(1)
    expect(onDone).toHaveBeenCalledWith({ text: 'working', cancelled: true, turnLimit: false })
    expect(loop.busy).toBe(false)
    expect(transport.requests).toHaveLength(1)
    // The second tool never ran, and both calls keep a paired result
    expect(started).toEqual(['t1'])
    const toolMsg = loop.messages[2] as Extract<AgentMessage, { role: 'tool' }>
    expect(toolMsg.results.map((r) => r.id)).toEqual(['t1', 't2'])
    expect(toolMsg.results.map((r) => r.isError)).toEqual([true, true])
    expect(toolMsg.results[0]!.output).toBe(TOOL_ABORTED_OUTPUT)
    // The in-flight tool's live indicator is closed out instead of spinning
    expect(onToolExecuted).toHaveBeenCalledTimes(1)
    expect(onToolExecuted.mock.calls[0]![0].call.id).toBe('t1')
    // The tool settling late neither revives the run nor throws
    releaseTool?.()
    await flush()
    expect(onDone).toHaveBeenCalledTimes(1)
    expect(loop.busy).toBe(false)
  })

  it('discards a long tool that rejects after the run was stopped', async () => {
    const transport = scriptedTransport([
      (cb) => {
        cb.onToolCall({ id: 't1', name: 'do_thing', input: {} })
        cb.onDone()
      },
      (cb) => cb.onDone(),
    ])
    let failTool: (() => void) | undefined
    const skill = makeSkill()
    skill.executeTool = () =>
      new Promise<ToolExecution>((_resolve, reject) => {
        failTool = () => reject(new Error('tool blew up after the stop'))
      })
    const onDone = vi.fn()
    const onError = vi.fn()
    const loop = new AgentLoop({ transport, skill, events: { onDone, onError } })
    loop.run('x')
    await flush()
    loop.cancel()
    await flush()
    expect(onDone).toHaveBeenCalledWith({ text: '', cancelled: true, turnLimit: false })
    failTool?.()
    await flush()
    expect(onError).not.toHaveBeenCalled()
    expect(loop.busy).toBe(false)
  })

  it('does not resurrect a stopped-then-reset run when the tool finally settles', async () => {
    const transport = scriptedTransport([
      (cb) => {
        cb.onToolCall({ id: 't1', name: 'do_thing', input: {} })
        cb.onDone()
      },
      (cb) => cb.onDone(),
    ])
    let releaseTool: (() => void) | undefined
    const skill = makeSkill()
    skill.executeTool = () =>
      new Promise<ToolExecution>((resolve) => {
        releaseTool = () => resolve({ output: 'late', summary: 's', mutated: true })
      })
    const onDone = vi.fn()
    const loop = new AgentLoop({ transport, skill, events: { onDone } })
    loop.run('x')
    await flush()
    loop.reset()
    await flush()
    releaseTool?.()
    await flush()
    // reset() aborted the run without a cancel, so nothing may be finalized or replayed
    expect(onDone).not.toHaveBeenCalled()
    expect(loop.busy).toBe(false)
    expect(loop.messages).toEqual([])
    expect(transport.requests).toHaveLength(1)
  })

  it('executeTool receives a live (non-aborted) signal during normal runs', async () => {
    const transport = scriptedTransport([
      (cb) => {
        cb.onToolCall({ id: 't1', name: 'do_thing', input: {} })
        cb.onDone()
      },
      (cb) => cb.onDone(),
    ])
    let sawSignal: AbortSignal | undefined
    const skill = makeSkill()
    skill.executeTool = (_call, signal) => {
      sawSignal = signal
      return { output: 'ok', summary: 's' }
    }
    const loop = new AgentLoop({ transport, skill })
    loop.run('x')
    await flush()
    await flush()
    expect(sawSignal).toBeInstanceOf(AbortSignal)
    expect(sawSignal?.aborted).toBe(false)
  })

  it('trims history at user boundaries', async () => {
    const script = Array.from({ length: 4 }, () => (cb: AgentStreamCallbacks) => {
      cb.onDelta('answer')
      cb.onDone()
    })
    const transport = scriptedTransport(script)
    const loop = new AgentLoop({ transport, skill: makeSkill(), maxHistory: 3 })
    for (let i = 0; i < 4; i++) {
      loop.run(`question${i}`)
      await flush()
    }
    // trimmed to start at a user message
    expect(loop.messages.length).toBeLessThanOrEqual(4)
    expect(loop.messages[0].role).toBe('user')
  })

  it('a long run over maxHistory is never trimmed mid-run (history keeps its user message)', async () => {
    // 21 tool turns → 1 user + 21×(assistant+tool) = 43 messages > maxHistory 40
    const script: Array<(cb: AgentStreamCallbacks) => void> = Array.from(
      { length: 21 },
      (_, i) => (cb: AgentStreamCallbacks) => {
        cb.onToolCall({ id: `t${i}`, name: 'do_thing', input: {} })
        cb.onDone()
      },
    )
    script.push((cb) => {
      cb.onDelta('all done')
      cb.onDone()
    })
    const transport = scriptedTransport(script)
    const onDone = vi.fn()
    const onError = vi.fn()
    const loop = new AgentLoop({
      transport,
      skill: makeSkill(),
      maxTurns: 30,
      maxHistory: 40,
      compaction: false,
      events: { onDone, onError },
    })
    loop.run('big job')
    for (let i = 0; i < 50; i++) await flush()
    expect(transport.requests).toHaveLength(22)
    // every request carried the full history including the run's user message
    expect(transport.requests.every((r) => r.messageCount > 0)).toBe(true)
    expect(loop.messages).toHaveLength(44)
    expect(loop.messages[0]).toMatchObject({ role: 'user' })
    expect(onError).not.toHaveBeenCalled()
    expect(onDone).toHaveBeenCalledWith({ text: 'all done', cancelled: false, turnLimit: false })
  })

  it('boundary trim is abandoned when the window holds no user message (never empties history)', async () => {
    const script: Array<(cb: AgentStreamCallbacks) => void> = Array.from(
      { length: 4 },
      (_, i) => (cb: AgentStreamCallbacks) => {
        cb.onToolCall({ id: `t${i}`, name: 'do_thing', input: {} })
        cb.onDone()
      },
    )
    script.push((cb) => {
      cb.onDelta('done')
      cb.onDone()
    })
    script.push((cb) => {
      cb.onDelta('second answer')
      cb.onDone()
    })
    const transport = scriptedTransport(script)
    const loop = new AgentLoop({
      transport,
      skill: makeSkill(),
      maxTurns: 10,
      maxHistory: 5,
      compaction: false,
    })
    loop.run('long first job') // ends with 10 messages, the only user message at index 0
    for (let i = 0; i < 20; i++) await flush()
    expect(loop.messages).toHaveLength(10)
    loop.run('follow-up')
    await flush()
    // last-5 window has no user boundary → trim abandoned, nothing lost
    expect(loop.messages[0]).toMatchObject({
      role: 'user',
      text: expect.stringContaining('long first job'),
    })
    expect(transport.requests.at(-1)!.messageCount).toBe(11)
  })

  it('restore seeds history and the next run sends it to the model', async () => {
    const transport = scriptedTransport([
      (cb) => {
        cb.onDelta('picking up from before')
        cb.onDone()
      },
    ])
    const loop = new AgentLoop({ transport, skill: makeSkill() })
    loop.restore([
      { role: 'user', text: 'previous question' },
      { role: 'assistant', text: 'previous answer' },
    ])
    expect(loop.messages).toHaveLength(2)

    loop.run('follow-up')
    await flush()
    // The request carries the 2 restored messages + the new user message
    expect(transport.requests[0].messageCount).toBe(3)
    expect(loop.messages[0]).toEqual({ role: 'user', text: 'previous question' })
  })

  it('restore is a no-op when history exists or the loop is busy', async () => {
    const transport = scriptedTransport([
      (cb) => {
        cb.onDelta('answer')
        cb.onDone()
      },
    ])
    const loop = new AgentLoop({ transport, skill: makeSkill() })
    loop.run('opening message')
    await flush()
    const before = loop.messages.length
    loop.restore([{ role: 'user', text: 'should-not-be-injected' }])
    expect(loop.messages.length).toBe(before)
    expect(
      loop.messages.some(
        (m) => m.role === 'user' && 'text' in m && m.text === 'should-not-be-injected',
      ),
    ).toBe(false)
  })

  it('a failed run rolls its user message back out of history', async () => {
    const transport = scriptedTransport([
      (cb) => cb.onError('Not signed in'),
      (cb) => {
        cb.onDelta('answer to the second question')
        cb.onDone()
      },
    ])
    const onError = vi.fn()
    const loop = new AgentLoop({ transport, skill: makeSkill(), events: { onError } })
    loop.run('change all headings to red')
    await flush()
    expect(onError).toHaveBeenCalledWith('Not signed in')
    // the failed instruction is gone, so it can't be re-executed by the next run
    expect(loop.messages).toHaveLength(0)

    loop.run('what does this report propose?')
    await flush()
    // the next request carries only the new user message — no adjacent user turns
    expect(transport.requests[1].messageCount).toBe(1)
    expect(loop.messages.map((m) => m.role)).toEqual(['user', 'assistant'])
  })

  it('a mid-run failure after tool turns rolls back the whole run', async () => {
    const transport = scriptedTransport([
      (cb) => {
        cb.onToolCall({ id: 't1', name: 'do_thing', input: {} })
        cb.onDone()
      },
      (cb) => cb.onError('network dropped'),
    ])
    const onError = vi.fn()
    const loop = new AgentLoop({ transport, skill: makeSkill(), events: { onError } })
    loop.restore([
      { role: 'user', text: 'earlier question' },
      { role: 'assistant', text: 'earlier answer' },
    ])
    loop.run('do more work')
    await flush()
    await flush()
    expect(onError).toHaveBeenCalledWith('network dropped')
    // history is back to the pre-run state: no dangling user/assistant/tool from the failed run
    expect(loop.messages).toEqual([
      { role: 'user', text: 'earlier question' },
      { role: 'assistant', text: 'earlier answer' },
    ])
  })

  it('retries the turn in place on an empty-stream error, then succeeds', async () => {
    vi.useFakeTimers()
    try {
      const transport = scriptedTransport([
        (cb) => cb.onError('Claude returned no content (empty stream)'),
        (cb) => {
          cb.onDelta('recovered answer')
          cb.onDone()
        },
      ])
      const onError = vi.fn()
      const onDone = vi.fn()
      const loop = new AgentLoop({ transport, skill: makeSkill(), events: { onError, onDone } })
      loop.run('question')
      await vi.advanceTimersByTimeAsync(0)
      expect(transport.requests).toHaveLength(1)
      await vi.advanceTimersByTimeAsync(1_000)
      expect(transport.requests).toHaveLength(2)
      // the replayed request is identical: history untouched by the failed attempt
      expect(transport.requests[1].messageCount).toBe(transport.requests[0].messageCount)
      expect(onError).not.toHaveBeenCalled()
      expect(onDone).toHaveBeenCalledWith({
        text: 'recovered answer',
        cancelled: false,
        turnLimit: false,
      })
    } finally {
      vi.useRealTimers()
    }
  })

  it('empty-stream retries exhaust after the backoff schedule and fail the run', async () => {
    vi.useFakeTimers()
    try {
      const emptyErr = (cb: AgentStreamCallbacks) =>
        cb.onError('Claude returned no content (empty stream)')
      const transport = scriptedTransport([emptyErr, emptyErr, emptyErr])
      const onError = vi.fn()
      const loop = new AgentLoop({ transport, skill: makeSkill(), events: { onError } })
      loop.run('question')
      await vi.advanceTimersByTimeAsync(0)
      await vi.advanceTimersByTimeAsync(1_000)
      await vi.advanceTimersByTimeAsync(3_000)
      expect(transport.requests).toHaveLength(3)
      expect(onError).toHaveBeenCalledWith('Claude returned no content (empty stream)')
      expect(loop.messages).toHaveLength(0)
      expect(loop.busy).toBe(false)
    } finally {
      vi.useRealTimers()
    }
  })

  it('replays a turn once when the stream dropped while sending tool arguments', async () => {
    vi.useFakeTimers()
    try {
      const dropped = (cb: AgentStreamCallbacks) => {
        cb.onDelta('Let me plan this.')
        cb.onError(
          'Claude stream closed while sending tool arguments (1532 chars received); the connection was dropped',
        )
      }
      const transport = scriptedTransport([
        dropped,
        (cb) => {
          cb.onDelta('recovered answer')
          cb.onDone()
        },
      ])
      const onError = vi.fn()
      const onDone = vi.fn()
      const loop = new AgentLoop({ transport, skill: makeSkill(), events: { onError, onDone } })
      loop.run('question')
      await vi.advanceTimersByTimeAsync(0)
      expect(transport.requests).toHaveLength(1)
      await vi.advanceTimersByTimeAsync(1_000)
      expect(transport.requests).toHaveLength(2)
      expect(transport.requests[1].messageCount).toBe(transport.requests[0].messageCount)
      expect(onError).not.toHaveBeenCalled()
      expect(onDone).toHaveBeenCalledWith({
        text: 'recovered answer',
        cancelled: false,
        turnLimit: false,
      })
    } finally {
      vi.useRealTimers()
    }
  })

  it('a second tool-argument drop fails the run instead of replaying again', async () => {
    vi.useFakeTimers()
    try {
      const dropped = (cb: AgentStreamCallbacks) =>
        cb.onError(
          'The model stream closed while sending tool arguments (10 chars received); the connection was dropped',
        )
      const transport = scriptedTransport([dropped, dropped, dropped])
      const onError = vi.fn()
      const loop = new AgentLoop({ transport, skill: makeSkill(), events: { onError } })
      loop.run('question')
      await vi.advanceTimersByTimeAsync(0)
      await vi.advanceTimersByTimeAsync(1_000)
      await vi.advanceTimersByTimeAsync(3_000)
      expect(transport.requests).toHaveLength(2)
      expect(onError).toHaveBeenCalledTimes(1)
      expect(loop.messages).toHaveLength(0)
      expect(loop.busy).toBe(false)
    } finally {
      vi.useRealTimers()
    }
  })

  it('does not retry an empty-stream error arriving after partial output', async () => {
    const transport = scriptedTransport([
      (cb) => {
        cb.onDelta('partial')
        cb.onError('Claude returned no content (empty stream)')
      },
    ])
    const onError = vi.fn()
    const loop = new AgentLoop({ transport, skill: makeSkill(), events: { onError } })
    loop.run('question')
    await flush()
    expect(transport.requests).toHaveLength(1)
    expect(onError).toHaveBeenCalledWith('Claude returned no content (empty stream)')
  })

  it('a stop during the retry backoff finalizes as a cancel', async () => {
    vi.useFakeTimers()
    try {
      const transport = scriptedTransport([
        (cb) => cb.onError('Claude returned no content (empty stream)'),
      ])
      const onError = vi.fn()
      const onDone = vi.fn()
      const loop = new AgentLoop({ transport, skill: makeSkill(), events: { onError, onDone } })
      loop.run('question')
      await vi.advanceTimersByTimeAsync(0)
      loop.cancel()
      await vi.advanceTimersByTimeAsync(1_000)
      expect(transport.requests).toHaveLength(1)
      expect(onError).not.toHaveBeenCalled()
      expect(onDone).toHaveBeenCalledWith({ text: '', cancelled: true, turnLimit: false })
      expect(loop.busy).toBe(false)
    } finally {
      vi.useRealTimers()
    }
  })

  it('restore drops unanswered user messages (trailing and adjacent)', () => {
    const transport = scriptedTransport([])
    const loop = new AgentLoop({ transport, skill: makeSkill() })
    loop.restore([
      { role: 'user', text: 'failed and never answered' },
      { role: 'user', text: 'answered question' },
      { role: 'assistant', text: 'the answer' },
      { role: 'user', text: 'trailing unanswered' },
    ])
    expect(loop.messages).toEqual([
      { role: 'user', text: 'answered question' },
      { role: 'assistant', text: 'the answer' },
    ])
  })

  it('restore keeps edits-only turns: empty assistant text gets a placeholder instead of dropping the pair', () => {
    const transport = scriptedTransport([])
    const loop = new AgentLoop({ transport, skill: makeSkill() })
    loop.restore([
      { role: 'user', text: 'translate the intro' },
      { role: 'assistant', text: '' }, // edits-only run persisted without a summary
      { role: 'user', text: 'now shorten it' },
      { role: 'assistant', text: 'shortened' },
    ])
    expect(loop.messages).toHaveLength(4)
    expect(loop.messages[0]).toEqual({ role: 'user', text: 'translate the intro' })
    const placeholder = loop.messages[1] as { role: string; text: string }
    expect(placeholder.role).toBe('assistant')
    expect(placeholder.text).not.toBe('') // providers reject empty assistant content blocks
  })

  it('after tools mutate, an empty final model turn still stores non-empty history for follow-ups', async () => {
    // Regression for genoffice#12 / #22: first AI prompt mutates via tools with no
    // prose, second prompt must not inherit an empty assistant content block.
    const transport = scriptedTransport([
      (cb) => {
        cb.onToolCall({ id: 't1', name: 'do_thing', input: { a: 1 } })
        cb.onDone()
      },
      (cb) => cb.onDone(), // model returns no text after tools
      (cb) => {
        cb.onDelta('second prompt ok')
        cb.onDone()
      },
    ])
    const onDone = vi.fn()
    const loop = new AgentLoop({
      transport,
      skill: makeSkill(),
      events: { onDone },
    })
    loop.run('first change')
    await flush()
    await flush()

    // onDone reports the raw (empty) turn text so app UIs keep their own
    // localized fallbacks; only the history entry gets the placeholder.
    expect(onDone).toHaveBeenCalledWith({
      text: '',
      cancelled: false,
      turnLimit: false,
    })
    const afterFirst = loop.messages
    expect(afterFirst.map((m) => m.role)).toEqual(['user', 'assistant', 'tool', 'assistant'])
    const finalAssistant = afterFirst[3] as Extract<AgentMessage, { role: 'assistant' }>
    expect(finalAssistant.text).toBe(COMPLETED_VIA_TOOLS_TEXT)
    expect(finalAssistant.text.length).toBeGreaterThan(0)

    onDone.mockClear()
    loop.run('follow-up')
    await flush()
    expect(onDone).toHaveBeenCalledWith({
      text: 'second prompt ok',
      cancelled: false,
      turnLimit: false,
    })
    // Follow-up request carries the prior (now non-empty) terminal assistant
    expect(transport.requests[2]!.messageCount).toBeGreaterThanOrEqual(5)
  })

  it('restore trims oversized history at a user boundary', () => {
    const transport = scriptedTransport([])
    const loop = new AgentLoop({ transport, skill: makeSkill(), maxHistory: 2 })
    loop.restore([
      { role: 'user', text: 'q1' },
      { role: 'assistant', text: 'a1' },
      { role: 'user', text: 'q2' },
      { role: 'assistant', text: 'a2' },
    ])
    expect(loop.messages.length).toBeLessThanOrEqual(2)
    expect(loop.messages[0]).toEqual({ role: 'user', text: 'q2' })
  })

  it('a skill whose tools getter throws fails the run instead of staying busy forever', async () => {
    const transport = scriptedTransport([(cb) => cb.onDone()])
    // the composed getter throws on a duplicate tool name
    const skill = composeSkills('merged', 'intro', [makeSkill(), makeSkill()])
    const onError = vi.fn()
    const onDone = vi.fn()
    const loop = new AgentLoop({ transport, skill, events: { onError, onDone } })
    loop.run('q')
    await flush()
    expect(onError).toHaveBeenCalledWith(expect.stringContaining('duplicate tool name'))
    expect(onDone).not.toHaveBeenCalled()
    // the failed instruction is rolled back, like any other failed run
    expect(loop.messages).toHaveLength(0)
    // running was cleared, so the next run is not silently dropped
    loop.run('q again')
    await flush()
    expect(onError).toHaveBeenCalledTimes(2)
  })

  it('a throwing event callback ends the run instead of wedging the loop', async () => {
    const transport = scriptedTransport([
      (cb) => {
        cb.onToolCall({ id: 't1', name: 'do_thing', input: {} })
        cb.onDone()
      },
      (cb) => cb.onDone(),
    ])
    const onError = vi.fn()
    // the consumer's own rendering code throws
    const onToolExecuted = vi.fn(() => {
      throw new Error('ui boom')
    })
    const loop = new AgentLoop({
      transport,
      skill: makeSkill(),
      events: { onToolExecuted, onError },
    })
    loop.run('q')
    await flush()
    await flush()
    expect(onToolExecuted).toHaveBeenCalled()
    expect(onError).toHaveBeenCalledWith(expect.stringContaining('ui boom'))
    // the failed instruction is rolled back, like any other failed run
    expect(loop.messages).toHaveLength(0)
    // running was cleared, so the next run is not silently dropped
    loop.run('q again')
    await flush()
    expect(transport.requests).toHaveLength(2)
  })

  it('a throwing snapshot hook ends the run instead of wedging the loop', async () => {
    const transport = scriptedTransport([
      (cb) => {
        cb.onToolCall({ id: 't1', name: 'do_thing', input: {} })
        cb.onDone()
      },
      (cb) => cb.onDone(),
    ])
    const onError = vi.fn()
    const loop = new AgentLoop({
      transport,
      skill: makeSkill(),
      // serializing the document for rollback throws
      captureSnapshot: () => {
        throw new Error('snapshot boom')
      },
      events: { onError },
    })
    loop.run('q')
    await flush()
    await flush()
    expect(onError).toHaveBeenCalledWith(expect.stringContaining('snapshot boom'))
    expect(loop.messages).toHaveLength(0)
    loop.run('q again')
    await flush()
    expect(transport.requests).toHaveLength(2)
  })

  it('a throwing onText callback ends the run instead of wedging the loop', async () => {
    // A transport drives onDelta from its own async handler (the Electron IPC
    // transport does), so the throw never reaches startTurn's try/catch.
    const transport = scriptedTransport([
      (cb) => {
        cb.onDelta('partial')
        cb.onDone()
      },
      (cb) => {
        cb.onDelta('second run')
        cb.onDone()
      },
    ])
    const onError = vi.fn()
    const onDone = vi.fn()
    const loop = new AgentLoop({
      transport,
      skill: makeSkill(),
      events: {
        onText: vi.fn(() => {
          throw new Error('render boom')
        }),
        onError,
        onDone,
      },
    })
    loop.run('q')
    await flush()
    await flush()
    expect(onError).toHaveBeenCalledWith(expect.stringContaining('render boom'))
    // the turn is closed, so the stream's own onDone cannot finalize it again
    expect(onDone).not.toHaveBeenCalled()
    expect(loop.messages).toHaveLength(0)
    // the request that threw is cancelled so it cannot overlap the next run
    expect(transport.cancels).toBe(1)
    loop.run('q again')
    await flush()
    expect(transport.requests).toHaveLength(2)
  })

  it('a throwing buildContext fails the run instead of wedging every later send', async () => {
    // buildContext runs inside run() before any turn exists, so a throw would
    // leave the loop permanently busy and silently drop every later message.
    const transport = scriptedTransport([(cb) => cb.onDone()])
    const onError = vi.fn()
    let boom = true
    const loop = new AgentLoop({
      transport,
      skill: {
        ...makeSkill(),
        // reading the live document throws once, then recovers
        buildContext: () => {
          if (boom) {
            boom = false
            throw new Error('ctx boom')
          }
          return 'CTX'
        },
      },
      events: { onError },
    })
    // the throw is reported to the consumer, not propagated into its render
    expect(() => loop.run('q')).not.toThrow()
    await flush()
    expect(onError).toHaveBeenCalledWith(expect.stringContaining('ctx boom'))
    // nothing was ever pushed: the failed instruction is not left half-started
    expect(loop.messages).toHaveLength(0)
    // running was cleared, so the next run is not silently dropped
    loop.run('q again')
    await flush()
    expect(transport.requests).toHaveLength(1)
  })

  it('a throwing formatUserMessage fails the run instead of wedging every later send', async () => {
    const transport = scriptedTransport([(cb) => cb.onDone()])
    const onError = vi.fn()
    let boom = true
    const loop = new AgentLoop({
      transport,
      skill: makeSkill(),
      formatUserMessage: (instr: string) => {
        if (boom) {
          boom = false
          throw new Error('format boom')
        }
        return instr
      },
      events: { onError },
    })
    expect(() => loop.run('q')).not.toThrow()
    await flush()
    expect(onError).toHaveBeenCalledWith(expect.stringContaining('format boom'))
    expect(loop.messages).toHaveLength(0)
    loop.run('q again')
    await flush()
    expect(transport.requests).toHaveLength(1)
  })
})

describe('AgentLoop compaction', () => {
  it('over budget before run: folds old conversation via LLM summary; new request carries the summary, not the originals', async () => {
    const bigAnswer = 'old reply'.padEnd(800, 'y')
    const transport = scriptedTransport([
      // Two real turns first: turn 1 produces a long over-budget reply
      (cb) => {
        cb.onDelta(bigAnswer)
        cb.onDone()
      },
      (cb) => {
        cb.onDelta('second-turn reply')
        cb.onDone()
      },
      // The 3rd run triggers compaction: this stream call is the summary request
      (cb) => {
        cb.onDelta('Goal: build a deck; 5 slides done')
        cb.onDone()
      },
      // Only then comes the actual model turn for run 3
      (cb) => {
        cb.onDelta('continuing')
        cb.onDone()
      },
    ])
    const loop = new AgentLoop({
      transport,
      skill: makeSkill(),
      compaction: { maxBytes: 500, keepRecentBytes: 100 },
    })
    loop.run('old instruction')
    await flush()
    loop.run('second question')
    await flush()
    loop.run('follow-up')
    await flush()
    expect(transport.requests).toHaveLength(4)
    const msgs = loop.messages
    expect(msgs[0]!.role).toBe('user')
    expect((msgs[0] as { text: string }).text).toContain('[Summary of earlier conversation')
    expect((msgs[0] as { text: string }).text).toContain('5 slides done')
    // The folded original text is gone from history
    expect(msgs.some((m) => 'text' in m && m.text === bigAnswer)).toBe(false)
    // The new user message comes after the summary
    expect(msgs.some((m) => m.role === 'user' && 'text' in m && m.text.includes('follow-up'))).toBe(
      true,
    )
  })

  it('falls back to a mechanical digest when the LLM summary fails; the turn proceeds normally', async () => {
    const transport = scriptedTransport([
      (cb) => {
        cb.onDelta('done'.padEnd(800, 'y'))
        cb.onDone()
      },
      (cb) => {
        cb.onDelta('second turn')
        cb.onDone()
      },
      (cb) => cb.onError('summary failed'),
      (cb) => {
        cb.onDelta('answer')
        cb.onDone()
      },
    ])
    const onDone = vi.fn()
    const loop = new AgentLoop({
      transport,
      skill: makeSkill(),
      compaction: { maxBytes: 500, keepRecentBytes: 100 },
      events: { onDone },
    })
    loop.run('key instruction')
    await flush()
    loop.run('second question')
    await flush()
    loop.run('continue')
    await flush()
    expect(onDone).toHaveBeenLastCalledWith({ text: 'answer', cancelled: false, turnLimit: false })
    // The mechanical digest kept the gist of the user instruction
    expect((loop.messages[0] as { text: string }).text).toContain('key instruction')
    expect((loop.messages[0] as { text: string }).text).toContain(
      '[Summary of earlier conversation',
    )
  })

  it('restore over budget folds mechanically (no LLM request)', () => {
    const transport = scriptedTransport([])
    const loop = new AgentLoop({
      transport,
      skill: makeSkill(),
      compaction: { maxBytes: 500, keepRecentBytes: 200 },
    })
    loop.restore([
      { role: 'user', text: 'very old instruction'.padEnd(600, 'x') },
      { role: 'assistant', text: 'early reply' },
      { role: 'user', text: 'recent question' },
      { role: 'assistant', text: 'recent answer' },
    ])
    expect(transport.requests).toHaveLength(0)
    expect((loop.messages[0] as { text: string }).text).toContain(
      '[Summary of earlier conversation',
    )
    expect((loop.messages[0] as { text: string }).text).toContain('very old instruction')
    expect(loop.messages.some((m) => 'text' in m && m.text === 'recent question')).toBe(true)
  })

  it('over budget mid-run truncates stale tool outputs (the 2 most recent keep the full text)', async () => {
    const big = 'z'.repeat(3_000)
    const script = Array.from({ length: 3 }, (_, i) => (cb: AgentStreamCallbacks) => {
      cb.onToolCall({ id: `t${i}`, name: 'do_thing', input: {} })
      cb.onDone()
    })
    script.push((cb) => {
      cb.onDelta('done')
      cb.onDone()
    })
    const transport = scriptedTransport(script)
    const loop = new AgentLoop({
      transport,
      skill: makeSkill(() => ({ output: big, summary: 'big output', mutated: false })),
      compaction: { maxBytes: 5_000, keepRecentBytes: 2_000, disableLlmSummary: true },
    })
    loop.run('do the work')
    await flush()
    await flush()
    await flush()
    await flush()
    const toolMsgs = loop.messages.filter((m) => m.role === 'tool')
    expect(toolMsgs).toHaveLength(3)
    const first = toolMsgs[0] as { results: Array<{ output: string }> }
    const last = toolMsgs[2] as { results: Array<{ output: string }> }
    expect(first.results[0]!.output).toContain('…(output truncated: too long)')
    expect(first.results[0]!.output.length).toBeLessThan(1_200)
    expect(last.results[0]!.output).toBe(big)
  })

  it('compaction: false disables both folding and truncation', async () => {
    const transport = scriptedTransport([
      (cb) => {
        cb.onDelta('answer')
        cb.onDone()
      },
    ])
    const loop = new AgentLoop({ transport, skill: makeSkill(), compaction: false })
    const bigText = 'x'.repeat(200_000)
    loop.restore([
      { role: 'user', text: bigText },
      { role: 'assistant', text: 'ok' },
    ])
    loop.run('continue')
    await flush()
    // Only the real model turn, no summary request; the original text was not folded
    expect(transport.requests).toHaveLength(1)
    expect((loop.messages[0] as { text: string }).text).toBe(bigText)
  })

  it('tool executor exceptions become error results and the loop continues', async () => {
    const transport = scriptedTransport([
      (cb) => {
        cb.onToolCall({ id: 't1', name: 'do_thing', input: {} })
        cb.onDone()
      },
      (cb) => {
        cb.onDelta('OK')
        cb.onDone()
      },
    ])
    const skill = makeSkill(() => {
      throw new Error('boom')
    })
    const onDone = vi.fn()
    const loop = new AgentLoop({ transport, skill, events: { onDone } })
    loop.run('x')
    await flush()
    await flush()
    const toolMsg = loop.messages[2] as Extract<AgentMessage, { role: 'tool' }>
    expect(toolMsg.results[0].isError).toBe(true)
    expect(toolMsg.results[0].output).toBe('boom')
    expect(onDone).toHaveBeenCalledWith({ text: 'OK', cancelled: false, turnLimit: false })
  })

  it('keeps the provider signature on stored tool calls while stripping turn-local hints', async () => {
    const transport = scriptedTransport([
      (cb) => {
        cb.onToolCall({
          id: 't1',
          name: 'do_thing',
          input: {},
          signature: 'c2ln',
          inputError: undefined,
        })
        cb.onDone()
      },
      (cb) => {
        cb.onDelta('done')
        cb.onDone()
      },
    ])
    const loop = new AgentLoop({ transport, skill: makeSkill() })
    loop.run('x')
    await flush()
    await flush()
    const assistant = loop.messages[1] as Extract<AgentMessage, { role: 'assistant' }>
    expect(assistant.toolCalls).toEqual([
      { id: 't1', name: 'do_thing', input: {}, signature: 'c2ln' },
    ])
  })

  it('calls with inputError are not executed; an is_error result is fed back so the model can retry', async () => {
    const transport = scriptedTransport([
      (cb) => {
        cb.onToolCall({ id: 't1', name: 'do_thing', input: {}, inputError: 'bad json' })
        cb.onDone()
      },
      (cb) => {
        cb.onToolCall({ id: 't2', name: 'do_thing', input: { a: 1 } })
        cb.onDone()
      },
      (cb) => {
        cb.onDelta('done')
        cb.onDone()
      },
    ])
    const executed: AgentToolCall[] = []
    const skill = makeSkill((call) => {
      executed.push(call)
      return { output: 'ok', summary: 'ok' }
    })
    const onDone = vi.fn()
    const loop = new AgentLoop({ transport, skill, events: { onDone } })
    loop.run('x')
    await flush()
    await flush()
    await flush()
    expect(executed.map((c) => c.id)).toEqual(['t2'])
    const toolMsg = loop.messages[2] as Extract<AgentMessage, { role: 'tool' }>
    expect(toolMsg.results[0].isError).toBe(true)
    expect(toolMsg.results[0].output).toContain('bad json')
    expect(onDone).toHaveBeenCalledWith({ text: 'done', cancelled: false, turnLimit: false })
  })

  it('a call missing a schema-required argument is not executed; the model is told which field to add', async () => {
    // an empty argument stream parses to {} without inputError (the model wrote
    // prose instead of arguments, or a gateway dropped the stream)
    const transport = scriptedTransport([
      (cb) => {
        cb.onDelta('I will bold the selection.')
        cb.onToolCall({ id: 't1', name: 'apply_ops', input: {} })
        cb.onDone()
      },
      (cb) => {
        cb.onToolCall({ id: 't2', name: 'apply_ops', input: { ops: [{ op: 'setStyle' }] } })
        cb.onDone()
      },
      (cb) => {
        cb.onDelta('done')
        cb.onDone()
      },
    ])
    const executed: AgentToolCall[] = []
    const skill = makeSkill((call) => {
      executed.push(call)
      return { output: 'ok', summary: 'ok' }
    })
    skill.tools = [
      {
        name: 'apply_ops',
        description: 'd',
        inputSchema: {
          type: 'object',
          properties: { ops: { type: 'array' }, dryRun: { type: 'boolean' } },
          required: ['ops'],
        },
      },
    ]
    const onDone = vi.fn()
    const loop = new AgentLoop({ transport, skill, events: { onDone } })
    loop.run('x')
    await flush()
    await flush()
    await flush()
    expect(executed.map((c) => c.id)).toEqual(['t2'])
    const toolMsg = loop.messages[2] as Extract<AgentMessage, { role: 'tool' }>
    expect(toolMsg.results[0].isError).toBe(true)
    expect(toolMsg.results[0].output).toContain('missing the required argument(s) "ops"')
    expect(toolMsg.results[0].output).not.toContain('JSON failed to parse')
    expect(onDone).toHaveBeenCalledWith({ text: 'done', cancelled: false, turnLimit: false })
  })

  it('a batch of empty calls in one turn is one failed attempt, not three: the model gets to retry', async () => {
    const transport = scriptedTransport([
      (cb) => {
        cb.onDelta('Bolding, italicizing and linking.')
        cb.onToolCall({ id: 'e1', name: 'apply_ops', input: {} })
        cb.onToolCall({ id: 'e2', name: 'apply_ops', input: {} })
        cb.onToolCall({ id: 'e3', name: 'apply_ops', input: {} })
        cb.onDone()
      },
      (cb) => {
        cb.onToolCall({ id: 'ok', name: 'apply_ops', input: { ops: [] } })
        cb.onDone()
      },
      (cb) => {
        cb.onDelta('done')
        cb.onDone()
      },
    ])
    const executed: AgentToolCall[] = []
    const skill = makeSkill((call) => {
      executed.push(call)
      return { output: 'ok', summary: 'ok' }
    })
    skill.tools = [
      {
        name: 'apply_ops',
        description: 'd',
        inputSchema: { type: 'object', properties: {}, required: ['ops'] },
      },
    ]
    const onError = vi.fn()
    const onDone = vi.fn()
    const loop = new AgentLoop({ transport, skill, events: { onError, onDone } })
    loop.run('x')
    for (let i = 0; i < 6; i++) await flush()
    expect(onError).not.toHaveBeenCalled()
    const toolMsg = loop.messages[2] as Extract<AgentMessage, { role: 'tool' }>
    expect(toolMsg.results.map((r) => r.isError)).toEqual([true, true, true])
    expect(executed.map((c) => c.id)).toEqual(['ok'])
    expect(onDone).toHaveBeenCalledWith({ text: 'done', cancelled: false, turnLimit: false })
  })

  it('missing-argument retries count toward the unusable-input cap', async () => {
    const transport = scriptedTransport(
      Array.from({ length: 4 }, () => (cb: AgentStreamCallbacks) => {
        cb.onToolCall({ id: 'e', name: 'apply_ops', input: {} })
        cb.onDone()
      }),
    )
    const skill = makeSkill()
    skill.tools = [
      {
        name: 'apply_ops',
        description: 'd',
        inputSchema: { type: 'object', properties: {}, required: ['ops'] },
      },
    ]
    const onError = vi.fn()
    const loop = new AgentLoop({ transport, skill, events: { onError } })
    loop.run('x')
    for (let i = 0; i < 6; i++) await flush()
    expect(onError).toHaveBeenCalledTimes(1)
    expect(onError).toHaveBeenCalledWith(expect.stringContaining('missing required arguments'))
    expect(transport.requests).toHaveLength(3)
  })

  it('tools without a required list, and optional fields, are not checked', () => {
    expect(missingRequiredFields(undefined, {})).toEqual([])
    expect(
      missingRequiredFields({ name: 'a', description: '', inputSchema: { type: 'object' } }, {}),
    ).toEqual([])
    expect(
      missingRequiredFields(
        { name: 'a', description: '', inputSchema: { type: 'object', required: ['x', 'y'] } },
        { x: 0, y: 1, z: 1 },
      ),
    ).toEqual([])
    expect(
      missingRequiredFields(
        { name: 'a', description: '', inputSchema: { type: 'object', required: ['x', 'y'] } },
        { y: '' },
      ),
    ).toEqual(['x'])
  })

  it('an argument that contradicts its own schema is fed back as a type error, not executed', async () => {
    const transport = scriptedTransport([
      (cb) => {
        cb.onToolCall({ id: 'bad', name: 'read_rows', input: { rows: 'twelve' } })
        cb.onDone()
      },
      (cb) => {
        cb.onToolCall({ id: 'good', name: 'read_rows', input: { rows: 10 } })
        cb.onDone()
      },
      (cb) => {
        cb.onDelta('done')
        cb.onDone()
      },
    ])
    const executed: AgentToolCall[] = []
    const skill = makeSkill((call) => {
      executed.push(call)
      return { output: 'ok', summary: 'ok' }
    })
    skill.tools = [
      {
        name: 'read_rows',
        description: 'd',
        inputSchema: {
          type: 'object',
          properties: { rows: { type: 'integer', maximum: 500 } },
          required: ['rows'],
        },
      },
    ]
    const onError = vi.fn()
    const loop = new AgentLoop({ transport, skill, events: { onError } })
    loop.run('x')
    for (let i = 0; i < 6; i++) await flush()
    // the mistyped call is never forwarded to the tool
    expect(executed.map((c) => c.id)).toEqual(['good'])
    const toolMsg = loop.messages[2] as Extract<AgentMessage, { role: 'tool' }>
    expect(toolMsg.results[0].isError).toBe(true)
    expect(toolMsg.results[0].output).toContain('"rows"')
    // a wrong-typed value is not a missing argument; the wording must not claim it is
    expect(toolMsg.results[0].output).not.toContain('missing the required argument')
    // it must not abort the run the way an unparseable stream does
    expect(onError).not.toHaveBeenCalled()
  })

  it('a null required field counts as missing, not as a value', () => {
    // A model that garbles a field emits "ops": null instead of leaving it
    // out. Only `undefined` was treated as missing, so the null reached the
    // tool, where Number(null) is 0 — a silently wrong value instead of the
    // targeted retry this check exists to produce.
    const tool = {
      name: 'a',
      description: '',
      inputSchema: { type: 'object', required: ['x', 'y'] },
    }
    expect(missingRequiredFields(tool, { x: 0, y: undefined })).toEqual(['y'])
    expect(missingRequiredFields(tool, { x: 0, y: null })).toEqual(['y'])
    // An absent key is still missing too
    expect(missingRequiredFields(tool, { x: 0 })).toEqual(['y'])
    // ...and a real falsy value is still a value
    expect(missingRequiredFields(tool, { x: 0, y: '' })).toEqual([])
    expect(missingRequiredFields(tool, { x: 0, y: 0 })).toEqual([])
  })

  it('a field whose own schema declares null as valid keeps a null value', () => {
    // The escape hatch: a tool that genuinely takes null (clearing a style
    // value) says so in the schema, so the check must not reject it.
    const nullable = (schema: unknown) => ({
      name: 'a',
      description: '',
      inputSchema: { type: 'object', properties: { value: schema }, required: ['value'] },
    })
    for (const schema of [
      { type: ['string', 'null'] },
      { type: 'string', nullable: true },
      { enum: ['auto', null] },
      { anyOf: [{ type: 'string' }, { type: 'null' }] },
    ]) {
      expect(missingRequiredFields(nullable(schema), { value: null })).toEqual([])
    }
    // A field that does not declare null is still checked
    expect(missingRequiredFields(nullable({ type: 'string' }), { value: null })).toEqual(['value'])
  })

  it('a null required argument produces the targeted retry, not a silent run', async () => {
    const transport = scriptedTransport([
      (cb) => {
        cb.onToolCall({ id: 'n', name: 'apply_ops', input: { ops: null } })
        cb.onDone()
      },
      (cb) => {
        cb.onToolCall({ id: 'ok', name: 'apply_ops', input: { ops: [] } })
        cb.onDone()
      },
      (cb) => {
        cb.onDelta('done')
        cb.onDone()
      },
    ])
    const executed: AgentToolCall[] = []
    const skill = makeSkill((call) => {
      executed.push(call)
      return { output: 'ok', summary: 'ok' }
    })
    skill.tools = [
      {
        name: 'apply_ops',
        description: 'd',
        inputSchema: {
          type: 'object',
          properties: { ops: { type: 'array' } },
          required: ['ops'],
        },
      },
    ]
    const onDone = vi.fn()
    const loop = new AgentLoop({ transport, skill, events: { onDone } })
    loop.run('x')
    await flush()
    await flush()
    await flush()
    // The null call never reached the tool
    expect(executed.map((c) => c.id)).toEqual(['ok'])
    const toolMsg = loop.messages[2] as Extract<AgentMessage, { role: 'tool' }>
    expect(toolMsg.results[0].isError).toBe(true)
    expect(toolMsg.results[0].output).toContain('missing the required argument(s) "ops"')
    expect(toolMsg.results[0].output).not.toContain('JSON failed to parse')
    expect(onDone).toHaveBeenCalledWith({ text: 'done', cancelled: false, turnLimit: false })
  })

  it('invalidArgumentFields reports only values that contradict their own declared schema', () => {
    const tool = (properties: Record<string, unknown>) => ({
      name: 'a',
      description: '',
      inputSchema: { type: 'object', properties },
    })
    // wrong primitive type, per field
    expect(
      invalidArgumentFields(tool({ count: { type: 'integer' } }), { count: 'twelve' }),
    ).toEqual(['"count" expected integer'])
    expect(invalidArgumentFields(tool({ name: { type: 'string' } }), { name: { a: 1 } })).toEqual([
      '"name" expected string',
    ])
    expect(invalidArgumentFields(tool({ flag: { type: 'boolean' } }), { flag: 'true' })).toEqual([
      '"flag" expected boolean',
    ])
    expect(invalidArgumentFields(tool({ rows: { type: 'array' } }), { rows: 'A1:D20' })).toEqual([
      '"rows" expected array',
    ])
    // declared range and string bounds
    expect(
      invalidArgumentFields(tool({ rows: { type: 'integer', maximum: 500 } }), {
        rows: 999999999999,
      }),
    ).toEqual(['"rows" must be <= 500'])
    expect(
      invalidArgumentFields(tool({ rows: { type: 'integer', minimum: 1 } }), { rows: 0 }),
    ).toEqual(['"rows" must be >= 1'])
    expect(
      invalidArgumentFields(tool({ q: { type: 'string', maxLength: 5 } }), { q: 'abcdefgh' }),
    ).toEqual(['"q" must be at most 5 characters'])
    // enum and array items
    expect(
      invalidArgumentFields(tool({ format: { type: 'string', enum: ['markdown', 'html'] } }), {
        format: 'pdf',
      }),
    ).toEqual(['"format" expected one of "markdown", "html"'])
    expect(
      invalidArgumentFields(tool({ guides: { type: 'array', items: { type: 'string' } } }), {
        guides: ['writing', 7],
      }),
    ).toEqual(['"guides" item 1 expected string'])
    // a type array accepts either member
    expect(invalidArgumentFields(tool({ v: { type: ['string', 'number'] } }), { v: 3 })).toEqual([])
    // and the value can still fail the other constraints of its own type
    expect(
      invalidArgumentFields(tool({ v: { type: ['string', 'number'], maximum: 10 } }), { v: 30 }),
    ).toEqual(['"v" must be <= 10'])
    // correct values pass
    expect(
      invalidArgumentFields(
        tool({ count: { type: 'integer', maximum: 500 }, q: { type: 'string' } }),
        { count: 10, q: 'hi' },
      ),
    ).toEqual([])
  })

  it('invalidArgumentFields validates nothing for a schema-less or permissive tool', () => {
    // every one of these is a real inputSchema shape in this repo, or a zod raw
    // shape: a missing or unconstrained schema is not a validation failure.
    // The first entry is absent rather than unconstrained — the type declares
    // inputSchema, but a tool deserialized from another process can lack one.
    const schemas: Array<Record<string, unknown> | undefined> = [
      undefined,
      {},
      { type: 'object' },
      { type: 'object', properties: {} },
      { type: 'object', required: ['a'] },
      { type: 'object', properties: { a: {} } },
      { type: 'object', properties: { a: { description: 'anything' } } },
      { type: 'object', properties: { a: { type: 'any' } } },
      // properties holding non-schema values must be skipped, not read as schemas
      { type: 'object', properties: { a: 'string' } },
    ]
    for (const inputSchema of schemas) {
      expect(
        invalidArgumentFields({ name: 'a', description: '', inputSchema } as AgentToolDef, {
          a: 123,
        }),
      ).toEqual([])
    }
    // a zod raw shape (keys are schemas, no `type`/`properties`) stays untouched
    expect(
      invalidArgumentFields(
        { name: 'a', description: '', inputSchema: { path: { kind: 'string' } } },
        { path: 42, other: { deep: true } },
      ),
    ).toEqual([])
    // absent fields are missingRequiredFields' job, never reported twice
    expect(invalidArgumentFields(undefined, { a: 1 })).toEqual([])
    expect(
      invalidArgumentFields(
        { name: 'a', description: '', inputSchema: { properties: { a: { type: 'string' } } } },
        {},
      ),
    ).toEqual([])
    // unknown top-level keywords are not interpreted
    expect(
      invalidArgumentFields(
        {
          name: 'a',
          description: '',
          inputSchema: { type: 'object', anyOf: [{ type: 'string' }], oneOf: [{}] },
        },
        { a: 5 },
      ),
    ).toEqual([])
  })

  it('invalidArgumentFields does not judge a null value the schema leaves unconstrained', () => {
    // a required field with no type still accepts null here; tightening that is
    // the separate null-as-missing rule, not this check
    expect(
      invalidArgumentFields(
        { name: 'a', description: '', inputSchema: { properties: { a: {} }, required: ['a'] } },
        { a: null },
      ),
    ).toEqual([])
    // but a typed field does reject it
    expect(
      invalidArgumentFields(
        { name: 'a', description: '', inputSchema: { properties: { a: { type: 'string' } } } },
        { a: null },
      ),
    ).toEqual(['"a" expected string'])
  })

  it('real tool schemas from this repo still accept their real calls', () => {
    // copied verbatim from apps/sheets/src/renderer/ai: a regression guard, so
    // tightening the checker can never quietly lock out a shipping tool
    const readCells = {
      name: 'read_cells',
      description: '',
      inputSchema: {
        type: 'object',
        properties: {
          addresses: { type: 'array', items: { type: 'string' }, description: 'max 100' },
          sheetId: { type: 'string', description: 'Target sheet id' },
        },
        required: ['addresses'],
      },
    }
    const webSearch = {
      name: 'web_search',
      description: '',
      inputSchema: {
        type: 'object',
        properties: {
          query: { type: 'string', description: 'Search keywords' },
          maxResults: { type: 'integer', description: 'Maximum number of results, default 6' },
        },
        required: ['query'],
      },
    }
    const loadGuides = {
      name: 'load_guides',
      description: '',
      inputSchema: {
        type: 'object',
        properties: { guides: { type: 'array', items: { type: 'string' } } },
        required: ['guides'],
      },
    }
    // well-formed calls of every shape these tools receive
    expect(
      invalidArgumentFields(readCells, { addresses: ['A1', 'B2'], sheetId: 'Sheet1' }),
    ).toEqual([])
    expect(invalidArgumentFields(readCells, { addresses: [] })).toEqual([])
    expect(invalidArgumentFields(webSearch, { query: 'genoffice', maxResults: 6 })).toEqual([])
    // omitted optional field, and an undeclared extra key, are both fine
    expect(invalidArgumentFields(webSearch, { query: 'genoffice' })).toEqual([])
    expect(invalidArgumentFields(webSearch, { query: 'x', page: 2 })).toEqual([])
    expect(invalidArgumentFields(loadGuides, { guides: ['writing', 'formatting'] })).toEqual([])
    // the same tools do catch a mangled argument
    expect(invalidArgumentFields(readCells, { addresses: 'A1:D20' })).toEqual([
      '"addresses" expected array',
    ])
    expect(invalidArgumentFields(webSearch, { query: 'genoffice', maxResults: '6' })).toEqual([
      '"maxResults" expected integer',
    ])
  })

  it('coerceArgumentFields repairs numeric strings and falls back to a declared default', () => {
    const tool = {
      name: 'find',
      description: '',
      inputSchema: {
        type: 'object',
        properties: {
          pages: { type: 'integer', minimum: 1, maximum: 200 },
          size: { type: ['number', 'string'] },
          look_in: { type: 'string', enum: ['values', 'formulas', 'both'], default: 'both' },
          query: { type: 'string' },
        },
      },
    }
    expect(coerceArgumentFields(tool, { pages: '20', query: 'x' })).toEqual({
      pages: 20,
      query: 'x',
    })
    expect(coerceArgumentFields(tool, { look_in: 'cells' })).toEqual({ look_in: 'both' })
    // a unit string stays a string when the schema allows one
    expect(coerceArgumentFields(tool, { size: '12pt' })).toEqual({ size: '12pt' })
    // out of range is clamped like the handlers do; non-numeric is left for invalidArgumentFields
    expect(coerceArgumentFields(tool, { pages: '0' })).toEqual({ pages: 1 })
    expect(coerceArgumentFields(tool, { pages: 100000 })).toEqual({ pages: 200 })
    expect(coerceArgumentFields(tool, { pages: '2.5' })).toEqual({ pages: '2.5' })
    expect(coerceArgumentFields(tool, { pages: 'twelve' })).toEqual({ pages: 'twelve' })
    expect(invalidArgumentFields(tool, coerceArgumentFields(tool, { pages: 'twelve' }))).toEqual([
      '"pages" expected integer',
    ])
    // untouched input is returned as the same object
    const same = { pages: 3 }
    expect(coerceArgumentFields(tool, same)).toBe(same)
    expect(coerceArgumentFields(undefined, same)).toBe(same)
  })

  it('the loop hands the handler the coerced arguments instead of a retry', async () => {
    const transport = scriptedTransport([
      (cb) => {
        cb.onToolCall({ id: 'c', name: 'find', input: { pages: '20', look_in: 'cells' } })
        cb.onDone()
      },
      (cb) => {
        cb.onDelta('done')
        cb.onDone()
      },
    ])
    const executed: AgentToolCall[] = []
    const skill = makeSkill((call) => {
      executed.push(call)
      return { output: 'ok', summary: 'ok' }
    })
    skill.tools = [
      {
        name: 'find',
        description: 'd',
        inputSchema: {
          type: 'object',
          properties: {
            pages: { type: 'integer' },
            look_in: { type: 'string', enum: ['values', 'both'], default: 'both' },
          },
        },
      },
    ]
    const loop = new AgentLoop({ transport, skill, events: { onDone: vi.fn() } })
    loop.run('x')
    await flush()
    expect(executed.map((c) => c.input)).toEqual([{ pages: 20, look_in: 'both' }])
  })

  it('a truncated tool call is fed back as "split the call", not as a JSON error', async () => {
    const transport = scriptedTransport([
      (cb) => {
        cb.onToolCall({
          id: 't1',
          name: 'do_thing',
          input: {},
          inputError: 'Unexpected end of JSON input',
          truncated: true,
        })
        cb.onStopReason?.('max_tokens')
        cb.onDone()
      },
      (cb) => {
        cb.onDelta('done')
        cb.onDone()
      },
    ])
    const executed: AgentToolCall[] = []
    const skill = makeSkill((call) => {
      executed.push(call)
      return { output: 'ok', summary: 'ok' }
    })
    const onDone = vi.fn()
    const loop = new AgentLoop({ transport, skill, events: { onDone } })
    loop.run('x')
    await flush()
    await flush()
    expect(executed).toHaveLength(0)
    const toolMsg = loop.messages[2] as Extract<AgentMessage, { role: 'tool' }>
    expect(toolMsg.results[0].isError).toBe(true)
    expect(toolMsg.results[0].output).toContain('smaller tool calls')
    expect(toolMsg.results[0].output).not.toContain('JSON failed to parse')
    // the follow-up turn completed normally, and a non-final max_tokens does not mark the result truncated
    expect(onDone).toHaveBeenCalledWith({ text: 'done', cancelled: false, turnLimit: false })
  })

  it('a max_tokens stop on the final text turn surfaces truncated: true in onDone', async () => {
    const transport = scriptedTransport([
      (cb) => {
        cb.onDelta('partial reply cut off mid-')
        cb.onStopReason?.('max_tokens')
        cb.onDone()
      },
    ])
    const onDone = vi.fn()
    const loop = new AgentLoop({ transport, skill: makeSkill(), events: { onDone } })
    loop.run('x')
    await flush()
    expect(onDone).toHaveBeenCalledWith({
      text: 'partial reply cut off mid-',
      cancelled: false,
      turnLimit: false,
      truncated: true,
    })
  })

  it('the parse-failure counter is consecutive: a successful call resets it', async () => {
    const badTurn = (cb: AgentStreamCallbacks) => {
      cb.onToolCall({ id: 'bad', name: 'do_thing', input: {}, inputError: 'bad json' })
      cb.onDone()
    }
    const goodTurn = (cb: AgentStreamCallbacks) => {
      cb.onToolCall({ id: 'good', name: 'do_thing', input: { a: 1 } })
      cb.onDone()
    }
    const finalTurn = (cb: AgentStreamCallbacks) => {
      cb.onDelta('recovered')
      cb.onDone()
    }
    // 2 fails, success, 2 fails: 4 total but never 3 in a row → the run must complete
    const transport = scriptedTransport([badTurn, badTurn, goodTurn, badTurn, badTurn, finalTurn])
    const onError = vi.fn()
    const onDone = vi.fn()
    const loop = new AgentLoop({
      transport,
      skill: makeSkill(),
      maxTurns: 10,
      events: { onError, onDone },
    })
    loop.run('x')
    for (let i = 0; i < 12; i++) await flush()
    expect(onError).not.toHaveBeenCalled()
    expect(onDone).toHaveBeenCalledWith({ text: 'recovered', cancelled: false, turnLimit: false })
  })

  it('terminates the run after consecutive input-parse failures hit the limit', async () => {
    const badTurn = (cb: AgentStreamCallbacks) => {
      cb.onToolCall({ id: 't', name: 'do_thing', input: {}, inputError: 'bad json' })
      cb.onDone()
    }
    const transport = scriptedTransport([badTurn, badTurn, badTurn, badTurn])
    const executed: AgentToolCall[] = []
    const skill = makeSkill((call) => {
      executed.push(call)
      return { output: 'ok', summary: 'ok' }
    })
    const onError = vi.fn()
    const onDone = vi.fn()
    const loop = new AgentLoop({ transport, skill, events: { onError, onDone } })
    loop.run('x')
    for (let i = 0; i < 6; i++) await flush()
    expect(executed).toHaveLength(0)
    expect(transport.requests).toHaveLength(3)
    expect(onError).toHaveBeenCalledWith(expect.stringContaining('retries stopped'))
    expect(onDone).not.toHaveBeenCalled()
    expect(loop.busy).toBe(false)
  })
})

describe('AgentLoop: verifyResponse (claimed-action guard)', () => {
  const claimText = (cb: AgentStreamCallbacks) => {
    cb.onDelta('I have selected the row for you')
    cb.onDone()
  }

  it('forces one corrective turn when the final text fails verification', async () => {
    const transport = scriptedTransport([
      claimText,
      (cb) => {
        cb.onDelta('Sorry — nothing was selected; tell me if you want me to do it')
        cb.onDone()
      },
    ])
    const verifyResponse = vi.fn().mockReturnValueOnce('[System check] claim not backed by a tool')
    const onDone = vi.fn()
    const onTurnEnd = vi.fn()
    const loop = new AgentLoop({
      transport,
      skill: { ...makeSkill(), verifyResponse },
      events: { onDone, onTurnEnd },
    })
    loop.run('locate the row')
    await flush()
    await flush()
    expect(verifyResponse).toHaveBeenCalledWith('I have selected the row for you', [])
    expect(transport.requests).toHaveLength(2)
    expect(onDone).toHaveBeenCalledWith(
      expect.objectContaining({
        text: 'Sorry — nothing was selected; tell me if you want me to do it',
      }),
    )
    // no onTurnEnd on the correction: UIs seal the current assistant bubble on
    // that event, which would keep the rejected claim visible; the corrective
    // turn must overwrite the bubble in place instead
    expect(onTurnEnd).not.toHaveBeenCalled()
    // history keeps the claim, the corrective instruction, and the fixed reply
    expect(loop.messages.map((m) => m.role)).toEqual(['user', 'assistant', 'user', 'assistant'])
    expect((loop.messages[2] as { text: string }).text).toContain('[System check]')
  })

  it('lets the corrective turn actually call the missing tool', async () => {
    const transport = scriptedTransport([
      claimText,
      (cb) => {
        cb.onToolCall({ id: 't1', name: 'do_thing', input: {} })
        cb.onDone()
      },
      (cb) => {
        cb.onDelta('Now it is really selected')
        cb.onDone()
      },
    ])
    const verifyResponse = vi.fn((_text: string, executed: readonly { name: string }[]) =>
      executed.some((c) => c.name === 'do_thing') ? null : 'call the tool first',
    )
    const onDone = vi.fn()
    const loop = new AgentLoop({
      transport,
      skill: { ...makeSkill(), verifyResponse },
      events: { onDone },
    })
    loop.run('locate the row')
    for (let i = 0; i < 4; i++) await flush()
    expect(transport.requests).toHaveLength(3)
    // the guard fired once on the unbacked claim; after the corrective turn
    // ran the tool, the run completed without re-verifying (once per run)
    expect(verifyResponse).toHaveBeenCalledTimes(1)
    expect(verifyResponse).toHaveBeenCalledWith('I have selected the row for you', [])
    expect(onDone).toHaveBeenCalledWith(
      expect.objectContaining({ text: 'Now it is really selected' }),
    )
  })

  it('applies the correction at most once per run (no loop on a stubborn model)', async () => {
    const transport = scriptedTransport([claimText, claimText])
    const verifyResponse = vi.fn().mockReturnValue('still unbacked')
    const onDone = vi.fn()
    const loop = new AgentLoop({
      transport,
      skill: { ...makeSkill(), verifyResponse },
      events: { onDone },
    })
    loop.run('locate the row')
    await flush()
    await flush()
    expect(verifyResponse).toHaveBeenCalledTimes(1)
    expect(transport.requests).toHaveLength(2)
    expect(onDone).toHaveBeenCalledWith(
      expect.objectContaining({ text: 'I have selected the row for you' }),
    )
    expect(loop.busy).toBe(false)
  })

  it('passes successful and failed executions with their ok flag', async () => {
    const transport = scriptedTransport([
      (cb) => {
        cb.onToolCall({ id: 't1', name: 'do_thing', input: { fail: true } })
        cb.onDone()
      },
      claimText,
    ])
    const verifyResponse = vi.fn().mockReturnValue(null)
    const skill = makeSkill(() => ({ output: 'boom', isError: true, summary: 'failed' }))
    const loop = new AgentLoop({ transport, skill: { ...skill, verifyResponse } })
    loop.run('x')
    for (let i = 0; i < 3; i++) await flush()
    expect(verifyResponse).toHaveBeenCalledWith('I have selected the row for you', [
      { name: 'do_thing', ok: false },
    ])
  })
})

describe('composeSkills', () => {
  it('merges prompts, tools and context, and routes execution', async () => {
    const a: AgentSkill = {
      id: 'a',
      systemPrompt: 'PA',
      tools: [{ name: 'tool_a', description: '', inputSchema: {} }],
      buildContext: () => 'CA',
      executeTool: () => ({ output: 'from-a', summary: 'a' }),
    }
    const b: AgentSkill = {
      id: 'b',
      systemPrompt: 'PB',
      tools: [{ name: 'tool_b', description: '', inputSchema: {} }],
      executeTool: () => ({ output: 'from-b', summary: 'b' }),
    }
    const merged = composeSkills('ab', 'INTRO', [a, b])
    expect(merged.systemPrompt).toBe('INTRO\n\nPA\n\nPB')
    expect(merged.tools.map((t) => t.name)).toEqual(['tool_a', 'tool_b'])
    expect(merged.buildContext?.()).toBe('CA')
    expect((await merged.executeTool({ id: '1', name: 'tool_b', input: {} })).output).toBe('from-b')
    const unknown = await merged.executeTool({ id: '2', name: 'nope', input: {} })
    expect(unknown.isError).toBe(true)
  })

  it('reflects a sub-skill whose tools vary at runtime (capability gating)', () => {
    let enabled = true
    const base = { name: 'base', description: '', inputSchema: {} }
    const gated = { name: 'gated', description: '', inputSchema: {} }
    const skill: AgentSkill = {
      id: 'dyn',
      get systemPrompt() {
        return enabled ? 'with gated' : 'without gated'
      },
      get tools() {
        return enabled ? [base, gated] : [base]
      },
      executeTool: () => ({ output: 'ok', summary: '' }),
    }
    const composed = composeSkills('x', '', [skill])
    expect(composed.tools.map((t) => t.name)).toEqual(['base', 'gated'])
    expect(composed.systemPrompt).toBe('with gated')
    enabled = false
    expect(composed.tools.map((t) => t.name)).toEqual(['base'])
    expect(composed.systemPrompt).toBe('without gated')
    // a call to the now-hidden tool routes as unknown
    const result = composed.executeTool({ id: '1', name: 'gated', input: {} })
    expect(result).toMatchObject({ isError: true })
  })

  it('rejects duplicate tool names', () => {
    const tool = { name: 'same', description: '', inputSchema: {} }
    const make = (id: string): AgentSkill => ({
      id,
      systemPrompt: '',
      tools: [tool],
      executeTool: () => ({ output: '', summary: '' }),
    })
    // the check moved into the lazy tools getter (tools can vary per request)
    expect(() => composeSkills('x', '', [make('a'), make('b')]).tools).toThrow(/duplicate/)
  })

  it('verifyResponse returns the first non-null correction across skills', () => {
    const make = (id: string, correction: string | null): AgentSkill => ({
      id,
      systemPrompt: '',
      tools: [],
      executeTool: () => ({ output: '', summary: '' }),
      verifyResponse: () => correction,
    })
    const merged = composeSkills('x', '', [
      make('a', null),
      make('b', 'fix from b'),
      make('c', 'fix from c'),
    ])
    expect(merged.verifyResponse?.('text', [])).toBe('fix from b')
    const clean = composeSkills('y', '', [make('a', null)])
    expect(clean.verifyResponse?.('text', [])).toBeNull()
  })
})

describe('cancel during retry backoff and per-turn stream budget', () => {
  it('a stop during the retry backoff rolls the run back instead of recording a placeholder reply', async () => {
    vi.useFakeTimers()
    try {
      const transport = scriptedTransport([
        (cb) => cb.onError('Claude returned no content (empty stream)'),
      ])
      const onError = vi.fn()
      const onDone = vi.fn()
      const loop = new AgentLoop({ transport, skill: makeSkill(), events: { onError, onDone } })
      loop.restore([
        { role: 'user', text: 'earlier question' },
        { role: 'assistant', text: 'earlier answer' },
      ])
      loop.run('question')
      await vi.advanceTimersByTimeAsync(0)
      loop.cancel()
      // finalizes right away, not after the backoff elapses
      expect(onDone).toHaveBeenCalledWith({ text: '', cancelled: true, turnLimit: false })
      expect(loop.busy).toBe(false)
      await vi.advanceTimersByTimeAsync(5_000)
      expect(transport.requests).toHaveLength(1)
      expect(onDone).toHaveBeenCalledTimes(1)
      expect(onError).not.toHaveBeenCalled()
      expect(loop.messages).toEqual([
        { role: 'user', text: 'earlier question' },
        { role: 'assistant', text: 'earlier answer' },
      ])
      expect(JSON.stringify(loop.messages)).not.toContain(COMPLETED_VIA_TOOLS_TEXT)
    } finally {
      vi.useRealTimers()
    }
  })

  it('a stop during the backoff after committed tool turns keeps the run history', async () => {
    vi.useFakeTimers()
    try {
      const transport = scriptedTransport([
        (cb) => {
          cb.onDelta('Editing first')
          cb.onToolCall({ id: 't1', name: 'do_thing', input: { a: 1 } })
          cb.onDone()
        },
        (cb) => cb.onError('Claude returned no content (empty stream)'),
      ])
      const onDone = vi.fn()
      const loop = new AgentLoop({ transport, skill: makeSkill(), events: { onDone } })
      loop.run('question')
      await vi.advanceTimersByTimeAsync(0)
      await vi.advanceTimersByTimeAsync(0)
      expect(transport.requests).toHaveLength(2)
      loop.cancel()
      expect(onDone).toHaveBeenCalledWith({ text: '', cancelled: true, turnLimit: false })
      await vi.advanceTimersByTimeAsync(5_000)
      expect(transport.requests).toHaveLength(2)
      expect(loop.messages.map((m) => m.role)).toEqual(['user', 'assistant', 'tool', 'assistant'])
      expect(loop.messages.at(-1)).toEqual({ role: 'assistant', text: COMPLETED_VIA_TOOLS_TEXT })
    } finally {
      vi.useRealTimers()
    }
  })

  it('a stop during the tool-argument-drop backoff keeps the text already shown', async () => {
    vi.useFakeTimers()
    try {
      const transport = scriptedTransport([
        (cb) => {
          cb.onDelta('Let me plan this.')
          cb.onError('The model stream closed while sending tool arguments (10 chars received)')
        },
      ])
      const onDone = vi.fn()
      const loop = new AgentLoop({ transport, skill: makeSkill(), events: { onDone } })
      loop.run('question')
      await vi.advanceTimersByTimeAsync(0)
      loop.cancel()
      expect(onDone).toHaveBeenCalledWith({
        text: 'Let me plan this.',
        cancelled: true,
        turnLimit: false,
      })
      expect(loop.messages.at(-1)).toEqual({ role: 'assistant', text: 'Let me plan this.' })
    } finally {
      vi.useRealTimers()
    }
  })

  it('a stop during the finalizing turn backoff drops the turn-limit note and reports turnLimit', async () => {
    vi.useFakeTimers()
    try {
      const alwaysTool = (cb: AgentStreamCallbacks) => {
        cb.onToolCall({ id: 't1', name: 'do_thing', input: {} })
        cb.onDone()
      }
      const transport = scriptedTransport([
        alwaysTool,
        (cb) => cb.onError('Claude returned no content (empty stream)'),
      ])
      const onDone = vi.fn()
      const loop = new AgentLoop({ transport, skill: makeSkill(), maxTurns: 1, events: { onDone } })
      loop.run('x')
      await vi.advanceTimersByTimeAsync(0)
      await vi.advanceTimersByTimeAsync(0)
      expect(transport.requests).toHaveLength(2)
      expect(transport.requests[1].toolCount).toBe(0)
      loop.cancel()
      expect(onDone).toHaveBeenCalledWith({ text: '', cancelled: true, turnLimit: true })
      expect(
        loop.messages.find((m) => m.role === 'user' && m.text.includes('turn limit')),
      ).toBeUndefined()
      expect(loop.messages.map((m) => m.role)).toEqual(['user', 'assistant', 'tool', 'assistant'])
    } finally {
      vi.useRealTimers()
    }
  })

  function endlessTransport(
    kind: 'onDelta' | 'onReasoning',
  ): AgentTransport & { cancels: number; chunks: number } {
    const chunk = 'x'.repeat(64 * 1024)
    const transport = {
      cancels: 0,
      chunks: 0,
      stream(_req: unknown, cb: AgentStreamCallbacks) {
        let stopped = false
        const pump = () => {
          if (stopped) return
          transport.chunks++
          if (kind === 'onDelta') cb.onDelta(chunk)
          else cb.onReasoning?.(chunk)
          queueMicrotask(pump)
        }
        queueMicrotask(pump)
        return {
          cancel: () => {
            stopped = true
            transport.cancels++
          },
        }
      },
    }
    return transport
  }

  it.each(['onDelta', 'onReasoning'] as const)(
    'a stream that never ends (%s) is aborted once the per-turn budget is exceeded',
    async (kind) => {
      const transport = endlessTransport(kind)
      const onError = vi.fn()
      const onDone = vi.fn()
      const onText = vi.fn()
      const loop = new AgentLoop({
        transport,
        skill: makeSkill(),
        events: { onError, onDone, onText },
      })
      loop.run('question')
      for (let i = 0; i < 200 && !onError.mock.calls.length; i++) await flush()
      expect(onError).toHaveBeenCalledTimes(1)
      expect(onError.mock.calls[0][0]).toMatch(/more than 2 MiB of (text|reasoning)/)
      expect(transport.cancels).toBe(1)
      // 2 MiB / 64 KiB = 32 chunks fill the budget; the 33rd trips it
      expect(transport.chunks).toBe(33)
      expect(onDone).not.toHaveBeenCalled()
      expect(loop.busy).toBe(false)
      expect(loop.messages).toHaveLength(0)
      const before = transport.chunks
      await flush()
      await flush()
      expect(transport.chunks).toBe(before)
      if (kind === 'onDelta') expect(onText.mock.calls.at(-1)?.[0].length).toBe(32 * 64 * 1024)
    },
  )
})

describe('AgentLoop usage', () => {
  it('forwards per-turn usage and reports the run sum on done', async () => {
    const transport = scriptedTransport([
      (cb) => {
        cb.onDelta('thinking about tools')
        cb.onUsage?.({ inputTokens: 100, outputTokens: 20 })
        cb.onToolCall({ id: 't1', name: 'do_thing', input: {} })
        cb.onDone()
      },
      (cb) => {
        cb.onDelta('final answer')
        cb.onUsage?.({ inputTokens: 250, outputTokens: 35 })
        cb.onDone()
      },
    ])
    const perTurn: Array<{ inputTokens?: number; outputTokens?: number }> = []
    const onDone = vi.fn()
    const loop = new AgentLoop({
      transport,
      skill: makeSkill(),
      events: { onUsage: (u) => perTurn.push(u), onDone },
    })
    loop.run('q')
    await flush()
    await flush()
    expect(perTurn).toEqual([
      { inputTokens: 100, outputTokens: 20 },
      { inputTokens: 250, outputTokens: 35 },
    ])
    expect(onDone).toHaveBeenCalledTimes(1)
    expect(onDone.mock.calls[0][0].usage).toEqual({ inputTokens: 350, outputTokens: 55 })
  })

  it('omits usage on done when the provider never reports it', async () => {
    const transport = scriptedTransport([(cb) => cb.onDone()])
    const onDone = vi.fn()
    const loop = new AgentLoop({ transport, skill: makeSkill(), events: { onDone } })
    loop.run('q')
    await flush()
    expect(onDone).toHaveBeenCalledTimes(1)
    expect('usage' in onDone.mock.calls[0][0]).toBe(false)
  })

  it('keeps the run sum when only one side is reported', async () => {
    const transport = scriptedTransport([
      (cb) => {
        cb.onUsage?.({ inputTokens: 100 })
        cb.onDone()
      },
    ])
    const onDone = vi.fn()
    const loop = new AgentLoop({ transport, skill: makeSkill(), events: { onDone } })
    loop.run('q')
    await flush()
    expect(onDone.mock.calls[0][0].usage).toEqual({ inputTokens: 100 })
  })

  it('resets the run sum for the next run', async () => {
    const transport = scriptedTransport([
      (cb) => {
        cb.onUsage?.({ inputTokens: 100, outputTokens: 10 })
        cb.onDone()
      },
      (cb) => {
        cb.onUsage?.({ inputTokens: 100, outputTokens: 10 })
        cb.onDone()
      },
    ])
    const onDone = vi.fn()
    const loop = new AgentLoop({ transport, skill: makeSkill(), events: { onDone } })
    loop.run('first')
    await flush()
    loop.run('second')
    await flush()
    expect(onDone.mock.calls[1][0].usage).toEqual({ inputTokens: 100, outputTokens: 10 })
  })
})

// genspark-ai/genoffice#3161: a scoped request ("Selection only") leaves the conversation out
describe('isolated runs', () => {
  /** transport recording every request's messages */
  function recordingTransport(script: Array<(cb: AgentStreamCallbacks) => void>) {
    const sent: AgentMessage[][] = []
    let turn = 0
    const transport: AgentTransport = {
      stream(request, cb) {
        sent.push(request.messages.map((m) => ({ ...m })))
        const step = script[turn++]
        if (step) queueMicrotask(() => step(cb))
        return { cancel: () => queueMicrotask(() => cb.onDone()) }
      },
    }
    return { transport, sent }
  }

  const answer = (text: string) => (cb: AgentStreamCallbacks) => {
    cb.onDelta(text)
    cb.onDone()
  }

  it('sends only its own message and tool turns, and keeps the history', async () => {
    const { transport, sent } = recordingTransport([
      answer('first answer'),
      (cb) => {
        cb.onToolCall({ id: 't1', name: 'do_thing', input: {} })
        cb.onDone()
      },
      answer('scoped answer'),
      answer('third answer'),
    ])
    const loop = new AgentLoop({ transport, skill: makeSkill() })
    loop.run('first')
    await flush()
    loop.run('scoped', undefined, { isolated: true })
    await flush()
    await flush()
    // both requests of the isolated run start at its own user message
    expect(sent[1]!.map((m) => m.role)).toEqual(['user'])
    expect(sent[1]![0]).toEqual({ role: 'user', text: 'scoped\n\nCTX' })
    expect(sent[2]!.map((m) => m.role)).toEqual(['user', 'assistant', 'tool'])
    expect(sent[2]![0]).toEqual({ role: 'user', text: 'scoped\n\nCTX' })
    // the conversation is kept: the next ordinary run sends all of it
    loop.run('third')
    await flush()
    expect(sent[3]!.filter((m) => m.role === 'user').map((m) => m.text.split('\n')[0])).toEqual([
      'first',
      'scoped',
      'third',
    ])
  })

  it('does not point at earlier snapshots it does not send', async () => {
    const { transport, sent } = recordingTransport([answer('a'), answer('b')])
    let now = 1_000_000
    const loop = new AgentLoop({ transport, skill: makeSkill(), now: () => now })
    loop.run('first')
    await flush()
    now += 60_000 // cache still warm: the first snapshot stays in history
    loop.run('scoped', undefined, { isolated: true })
    await flush()
    expect(sent[1]).toEqual([{ role: 'user', text: 'scoped\n\nCTX' }])
  })
})
