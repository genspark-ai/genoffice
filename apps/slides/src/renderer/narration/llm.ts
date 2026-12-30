/** One question to the model the AI panel is set to, answered as text. */
import type { AiSettings } from '@genoffice/ai-provider'

const SILENCE_MS = 120_000

export function askModel(
  settings: AiSettings,
  system: string,
  user: string,
  signal?: AbortSignal,
  /** Room for the answer when it is longer than the output setting allows for */
  maxTokens?: number,
): Promise<string> {
  return new Promise((resolve, reject) => {
    if (signal?.aborted) return reject(new Error('aborted'))
    const requestId = crypto.randomUUID()
    let text = ''
    let timer: ReturnType<typeof setTimeout> | undefined
    const end = (err: Error | null, cancel = false): void => {
      clearTimeout(timer)
      unsub()
      signal?.removeEventListener('abort', onAbort)
      if (cancel) void window.slidesApi.aiStreamCancel(requestId)
      if (err) reject(err)
      else resolve(text)
    }
    const onAbort = (): void => end(new Error('aborted'), true)
    const arm = (): void => {
      clearTimeout(timer)
      timer = setTimeout(() => end(new Error('timeout'), true), SILENCE_MS)
    }
    const unsub = window.slidesApi.onAiStream((chunk) => {
      if (chunk.requestId !== requestId) return
      arm()
      if (chunk.type === 'delta') text += chunk.text ?? ''
      else if (chunk.type === 'done') end(text.trim() ? null : new Error('empty reply'))
      else if (chunk.type === 'error') end(new Error(chunk.error ?? 'error'))
    })
    signal?.addEventListener('abort', onAbort, { once: true })
    arm()
    window.slidesApi
      .aiStream({
        requestId,
        settings,
        system,
        messages: [{ role: 'user', text: user }],
        ...(maxTokens ? { maxTokens } : {}),
      })
      .catch((e: unknown) => end(e instanceof Error ? e : new Error(String(e))))
  })
}

/** The JSON value in a reply that may wrap it in a code fence or a sentence. */
export function replyJson(reply: string): unknown {
  const starts = [reply.indexOf('['), reply.indexOf('{')].filter((i) => i >= 0)
  if (!starts.length) throw new Error('no JSON in the reply')
  const from = Math.min(...starts)
  const to = Math.max(reply.lastIndexOf(']'), reply.lastIndexOf('}'))
  return JSON.parse(reply.slice(from, to + 1))
}
