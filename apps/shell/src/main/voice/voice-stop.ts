import type { ChatMessage, ChatRequest } from './voice-agent'

/**
 * Stops said in words the list of stop words does not have. While a command runs,
 * a small model reads what the user adds and says whether all of it is to stop;
 * the command goes on meanwhile, but takes no further step before the answer.
 * Electron-free, so it runs under vitest.
 */

/** with no answer by then, what was said is left to the command's own model */
export const JUDGE_MS = 3000

const SYSTEM = `An assistant is carrying out a spoken command on the user's computer, step by step. The user has just said something more, in any language. Decide what it is, and answer with one word: JOIN, STOP or GO.
1. A pause can cut one sentence in two. Read the command by itself first. When it breaks off before it says what to do, or before the thing it is about to name or quote, what comes next is its other half, even when that half alone sounds like a stop: answer JOIN. "the picture on page two" + "I don't want it", "write underneath" + "that's enough", "type the words" + "never mind" are all JOIN.
2. When the command is a whole request, and all they say now is that the assistant should stop, leave it or drop the whole thing, however it is put: answer STOP.
3. When they correct, add to, ask about or change any part of the work, name something else to do, or when it is unclear: answer GO.`

export function stopQuestion(command: string, said: string): ChatRequest {
  return {
    messages: [
      { role: 'system', content: SYSTEM },
      {
        role: 'user',
        content: `The command: ${JSON.stringify(command)}\nThe user now says: ${JSON.stringify(said)}`,
      },
    ],
    tools: [],
  }
}

export const saysStop = (message: ChatMessage): boolean =>
  typeof message.content === 'string' && /^\W*stop\b/i.test(message.content)

export interface StopJudge {
  /** something was said while `command` runs */
  hear(command: string, said: string): void
  /** resolves once nothing said is still being judged, a stop carried out by then, or once `signal` aborts */
  settled(signal: AbortSignal): Promise<void>
  /** what is being judged no longer matters: the command it was said to is over */
  drop(): void
}

export function createStopJudge(deps: {
  ask(request: ChatRequest, signal: AbortSignal): Promise<ChatMessage>
  stop(): void
  onJudged?(judged: { command: string; said: string; stop: boolean; ms: number }): void
}): StopJudge {
  let asking: { command: string; said: string[]; over: AbortController } | null = null
  let work: Promise<void> = Promise.resolve()

  const judge = async (mine: NonNullable<typeof asking>): Promise<void> => {
    const began = Date.now()
    const said = mine.said.join(' / ')
    const signal = AbortSignal.any([mine.over.signal, AbortSignal.timeout(JUDGE_MS)])
    const stop = await deps
      .ask(stopQuestion(mine.command, said), signal)
      .then(saysStop, () => false)
    if (asking !== mine) return
    asking = null
    deps.onJudged?.({ command: mine.command, said, stop, ms: Date.now() - began })
    if (stop) deps.stop()
  }
  const drop = (): void => {
    asking?.over.abort()
    asking = null
  }
  return {
    hear(command, said) {
      // said before the last was judged: the two are judged together, so a newer request outweighs a stop
      const before = asking
      drop()
      asking = {
        command: before?.command ?? command,
        said: [...(before?.said ?? []), said],
        over: new AbortController(),
      }
      work = judge(asking)
    },
    async settled(signal) {
      if (!asking || signal.aborted) return
      let release = (): void => {}
      const aborted = new Promise<void>((resolve) => (release = resolve))
      signal.addEventListener('abort', release)
      try {
        while (asking && !signal.aborted) await Promise.race([work, aborted])
      } finally {
        signal.removeEventListener('abort', release)
      }
    },
    drop,
  }
}
