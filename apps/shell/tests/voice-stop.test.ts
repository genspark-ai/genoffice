import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import type { ChatMessage, ChatRequest } from '../src/main/voice/voice-agent'
import { createStopJudge, JUDGE_MS, saysStop, stopQuestion } from '../src/main/voice/voice-stop'

const answer = (content: string | null): ChatMessage => ({ role: 'assistant', content })

function judged() {
  const asked: Array<{ request: ChatRequest; signal: AbortSignal; reply(text: string): void }> = []
  const stop = vi.fn()
  const onJudged = vi.fn()
  const judge = createStopJudge({
    ask: (request, signal) =>
      new Promise((resolve, reject) => {
        signal.addEventListener('abort', () => reject(signal.reason))
        asked.push({ request, signal, reply: (text) => resolve(answer(text)) })
      }),
    stop,
    onJudged,
  })
  return { asked, stop, onJudged, judge }
}

const live = new AbortController().signal
const lastSaid = (request: ChatRequest): unknown => request.messages.at(-1)!.content

describe('the verdict', () => {
  it('is a stop only when the answer is that word', () => {
    for (const text of ['STOP', 'stop.', '**STOP**']) expect(saysStop(answer(text))).toBe(true)
    for (const text of ['GO', 'JOIN', 'They want to stop', 'stopped', ''])
      expect(saysStop(answer(text))).toBe(false)
    expect(saysStop(answer(null))).toBe(false)
  })

  it('is asked for without tools, with the command and what was said', () => {
    const request = stopQuestion('bold the title', 'that "will" do')
    expect(request.tools).toEqual([])
    expect(lastSaid(request)).toBe(
      'The command: "bold the title"\nThe user now says: "that \\"will\\" do"',
    )
  })
})

describe('stops in other words', () => {
  beforeEach(() => void vi.useFakeTimers())
  afterEach(() => void vi.useRealTimers())

  it('holds the next step until the verdict, and stops before letting it go', async () => {
    const { asked, stop, judge } = judged()
    const order: string[] = []
    stop.mockImplementation(() => void order.push('stop'))
    judge.hear('bold the title', 'that will do')
    const held = judge.settled(live).then(() => void order.push('step'))
    await vi.advanceTimersByTimeAsync(500)
    expect(order).toEqual([])
    asked[0]!.reply('STOP')
    await held
    expect(order).toEqual(['stop', 'step'])
  })

  it('lets the step go on when it is no stop, and when nothing was said', async () => {
    const { asked, stop, judge } = judged()
    await judge.settled(live)
    judge.hear('bold the title', 'and the subtitle')
    asked[0]!.reply('GO')
    await judge.settled(live)
    expect(stop).not.toHaveBeenCalled()
  })

  it('judges what is said in quick succession together', async () => {
    const { asked, stop, onJudged, judge } = judged()
    judge.hear('bold the title', 'leave it')
    const held = judge.settled(live)
    judge.hear('bold the title / leave it', 'make it blue instead')
    expect(asked[0]!.signal.aborted).toBe(true)
    expect(lastSaid(asked[1]!.request)).toContain('"leave it / make it blue instead"')
    asked[1]!.reply('GO')
    await held
    expect(stop).not.toHaveBeenCalled()
    expect(onJudged).toHaveBeenCalledTimes(1)
  })

  it('goes on without a verdict after a while', async () => {
    vi.useRealTimers()
    const timeout = vi.spyOn(AbortSignal, 'timeout').mockReturnValue(AbortSignal.abort())
    const { stop, judge } = judged()
    const failing = createStopJudge({ ask: () => Promise.reject(new Error('offline')), stop })
    failing.hear('bold the title', 'that will do')
    await failing.settled(live)
    expect(timeout).toHaveBeenCalledWith(JUDGE_MS)
    expect(stop).not.toHaveBeenCalled()
    timeout.mockRestore()
    judge.drop()
  })

  it('lets go of a step whose command is stopped, without waiting for the verdict', async () => {
    const { asked, stop, judge } = judged()
    const command = new AbortController()
    judge.hear('bold the title', 'that will do')
    const held = judge.settled(command.signal)
    command.abort()
    await held
    await judge.settled(command.signal)
    // the verdict may be on the command begun again from both halves: it still counts
    const next = judge.settled(live)
    asked[0]!.reply('STOP')
    await next
    expect(stop).toHaveBeenCalledTimes(1)
  })

  it('forgets a question about a command that is over', async () => {
    const { asked, stop, onJudged, judge } = judged()
    judge.hear('bold the title', 'that will do')
    judge.drop()
    asked[0]!.reply('STOP')
    await judge.settled(live)
    await vi.advanceTimersByTimeAsync(0)
    expect(stop).not.toHaveBeenCalled()
    expect(onJudged).not.toHaveBeenCalled()
  })
})
