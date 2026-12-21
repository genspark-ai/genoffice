import { gskApiKey } from '@genoffice/ai-search'
import { VOICE_SAMPLE_RATE } from '../../shared/voice-api'

/**
 * Streaming speech recognition on gsk's `stt stream`: the audio goes up while
 * the user is still talking, so the text is there about half a second after
 * they stop. The gsk key buys a ticket, the ticket opens a connection, and a
 * connection carries one utterance at a time, any number of them in a row.
 * Paid plans only: the ticket is refused otherwise, in words for the user.
 */

const FINAL_TIMEOUT_MS = 8_000
const CHUNK_BYTES = VOICE_SAMPLE_RATE * 2 * 0.25
// the service takes no new utterance on a connection ten minutes old, and closes one silent for two
const LINE_MAX_AGE_MS = 9 * 60_000
const LINE_IDLE_MS = 100_000
// a connection handed out may be held ready for most of a minute before anything is said on it
const LINE_FRESH_MS = 60_000
const SPARE_LINES = 2

const origin = (): string =>
  (process.env.GSK_BASE_URL || 'https://www.genspark.ai').replace(/\/$/, '')

// a key the service refused is left alone for a while: signing in again may bring the same key back, good now
const REFUSED_MS = 60_000
let refused = { key: '', at: 0 }

export function cloudAsrAvailable(): boolean {
  const key = gskApiKey()
  return Boolean(key && (key !== refused.key || Date.now() - refused.at >= REFUSED_MS))
}

interface Ticket {
  ticket: string
  path: string
}

async function ticket(): Promise<Ticket> {
  const key = gskApiKey() ?? ''
  const response = await fetch(`${origin()}/api/tool_cli/stt/stream/session`, {
    method: 'POST',
    headers: { 'X-Api-Key': key, 'Content-Type': 'application/json' },
    body: '{}',
    signal: AbortSignal.timeout(10_000),
  })
  if (response.status === 401) refused = { key, at: Date.now() }
  const body = (await response.json().catch(() => null)) as {
    message?: string
    data?: Partial<Ticket> | null
  } | null
  const data = body?.data
  if (!response.ok || !data?.ticket || !data.path) {
    // the service says why in words meant for the user: no paid plan, no credits, blocked by the organization
    throw new Error(body?.message || `Speech recognition is unavailable (HTTP ${response.status}).`)
  }
  return { ticket: data.ticket, path: data.path }
}

/** Whether the key may recognize speech, without recognizing anything. */
export async function checkCloudAsr(): Promise<void> {
  await ticket()
}

export interface CloudAsrStream {
  /** mono PCM16 at VOICE_SAMPLE_RATE */
  push(pcm: ArrayBuffer): void
  /** ends the utterance; resolves its text, '' when nothing was said */
  finish(): Promise<string>
  cancel(): void
  /** false once it has failed, closed or been finished: nothing pushed now would be heard */
  usable(): boolean
}

interface ServerMessage {
  type?: string
  text?: string
  message?: string
}

interface Line {
  socket: WebSocket
  openedAt: number
  /** when the service last heard from this end */
  sentAt: number
  idle: ReturnType<typeof setTimeout> | null
  /** hands what the service says to the utterance on it now; null between utterances */
  attach(listener: Listener | null): void
}

interface Listener {
  message(message: ServerMessage): void
  closed(): void
}

// Node's WebSocket takes request headers; the DOM typing of the same global does not say so.
type HeaderSocket = new (url: string, init: { headers: Record<string, string> }) => WebSocket

const spare: Line[] = []

const open = (line: Line): boolean => line.socket.readyState === WebSocket.OPEN

async function dial(): Promise<Line> {
  const { ticket: value, path } = await ticket()
  const socket = new (WebSocket as unknown as HeaderSocket)(
    `${origin().replace(/^http/, 'ws')}${path}?ticket=${encodeURIComponent(value)}`,
    { headers: { 'X-Api-Key': gskApiKey() ?? '' } },
  )
  socket.binaryType = 'arraybuffer'
  // kept beside the line, not on it: the bundler drops a call through a property it saw set to null
  let listener: Listener | null = null
  const line: Line = {
    socket,
    openedAt: Date.now(),
    sentAt: Date.now(),
    idle: null,
    attach: (next) => (listener = next),
  }
  return new Promise((resolve, reject) => {
    let ready = false
    socket.onmessage = (event) => {
      if (typeof event.data !== 'string') return
      let message: ServerMessage
      try {
        message = JSON.parse(event.data) as ServerMessage
      } catch {
        return
      }
      if (ready) return void listener?.message(message)
      if (message.type === 'ready') {
        ready = true
        resolve(line)
      } else if (message.type === 'error') {
        reject(new Error(message.message || 'Speech recognition failed.'))
        socket.close()
      }
    }
    socket.onerror = () => {
      reject(new Error('Speech recognition is unreachable.'))
      socket.close()
    }
    socket.onclose = () => {
      if (line.idle) clearTimeout(line.idle)
      const at = spare.indexOf(line)
      if (at >= 0) spare.splice(at, 1)
      reject(new Error('Speech recognition closed early.'))
      listener?.closed()
    }
  })
}

function take(): Line | null {
  for (let line = spare.pop(); line; line = spare.pop()) {
    if (line.idle) clearTimeout(line.idle)
    line.idle = null
    const now = Date.now()
    if (open(line) && now - line.openedAt < LINE_MAX_AGE_MS && now - line.sentAt < LINE_FRESH_MS) {
      return line
    }
    line.socket.close()
  }
  return null
}

/** A connection whose utterance is over waits for the next one, which then need not dial. */
function release(line: Line): void {
  line.attach(null)
  if (!open(line) || spare.length >= SPARE_LINES || Date.now() - line.openedAt >= LINE_MAX_AGE_MS) {
    return void line.socket.close()
  }
  const left = LINE_IDLE_MS - (Date.now() - line.sentAt)
  if (left <= 0) return void line.socket.close()
  line.idle = setTimeout(() => line.socket.close(), left)
  spare.push(line)
}

export function openCloudAsr(onPartial: (text: string) => void): CloudAsrStream {
  let line: Line | null = null
  let waiting: (string | Uint8Array)[] | null = []
  // the service gives up on an utterance that stays silent for some ten seconds: it starts with its first sound
  let started = false
  let settled = false
  let committed = false
  let resolveText!: (text: string) => void
  let rejectText!: (error: Error) => void
  const text = new Promise<string>((resolve, reject) => {
    resolveText = resolve
    rejectText = reject
  })
  text.catch(() => {})

  /** `keep` when the connection is known to be between utterances. */
  const settle = (error: Error | null, value = '', keep = !error): void => {
    if (settled) return
    settled = true
    if (error) rejectText(error)
    else resolveText(value)
    const mine = line
    line = null
    if (!mine) return
    if (keep) release(mine)
    else {
      mine.attach(null)
      mine.socket.close()
    }
  }
  const put = (mine: Line, frame: string | Uint8Array): void => {
    if (!started) {
      started = true
      mine.socket.send(JSON.stringify({ type: 'start', sample_rate: VOICE_SAMPLE_RATE }))
    }
    mine.socket.send(frame)
    mine.sentAt = Date.now()
  }
  const send = (frame: string | Uint8Array): void => {
    if (waiting) waiting.push(frame)
    else if (line && open(line)) put(line, frame)
  }

  void (async () => {
    const mine = take() ?? (await dial())
    // given up on while dialing: the connection is good for the next utterance
    if (settled) return release(mine)
    line = mine
    mine.attach({
      message(message) {
        if (message.type === 'partial') onPartial(message.text ?? '')
        else if (message.type === 'final') settle(null, message.text ?? '')
        else if (message.type === 'error') {
          settle(new Error(message.message || 'Speech recognition failed.'))
        }
      },
      closed: () => settle(new Error('Speech recognition closed early.')),
    })
    for (const frame of waiting ?? []) put(mine, frame)
    waiting = null
  })().catch((error: unknown) => settle(error instanceof Error ? error : new Error(String(error))))

  return {
    push(pcm) {
      const bytes = new Uint8Array(pcm)
      for (let at = 0; at < bytes.length; at += CHUNK_BYTES) {
        send(bytes.slice(at, at + CHUNK_BYTES))
      }
    },
    finish() {
      committed = true
      send(JSON.stringify({ type: 'commit' }))
      setTimeout(() => settle(new Error('Speech recognition timed out.')), FINAL_TIMEOUT_MS)
      return text
    },
    cancel() {
      if (settled) return
      // what the service had already sent for an utterance given up on would reach the next one on the connection
      settle(new Error('cancelled'), '', Boolean(line && open(line) && !started))
    },
    usable: () => !settled && !committed,
  }
}
