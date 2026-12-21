import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'

vi.mock('@genoffice/ai-search', () => ({ gskApiKey: () => 'key' }))

class FakeSocket {
  static OPEN = 1
  static all: FakeSocket[] = []
  readyState = 1
  sent: (string | Uint8Array)[] = []
  onmessage: ((event: { data: string }) => void) | null = null
  onerror: (() => void) | null = null
  onclose: (() => void) | null = null
  constructor(readonly url: string) {
    FakeSocket.all.push(this)
    queueMicrotask(() => this.say({ type: 'ready' }))
  }
  send(frame: string | Uint8Array): void {
    this.sent.push(frame)
  }
  close(): void {
    this.readyState = 3
    this.onclose?.()
  }
  say(message: object): void {
    this.onmessage?.({ data: JSON.stringify(message) })
  }
  types(): string[] {
    return this.sent.map((frame) =>
      typeof frame === 'string' ? (JSON.parse(frame) as { type: string }).type : 'audio',
    )
  }
}

const settled = (): Promise<void> => new Promise((resolve) => setTimeout(resolve, 0))

describe('openCloudAsr', () => {
  beforeEach(() => {
    FakeSocket.all = []
    vi.resetModules()
    vi.stubGlobal('WebSocket', FakeSocket)
    vi.stubGlobal(
      'fetch',
      vi.fn(async () => Response.json({ data: { ticket: 't', path: '/stt' } })),
    )
  })
  afterEach(() => vi.unstubAllGlobals())

  it('starts an utterance with its first sound and hands the text back', async () => {
    const { openCloudAsr } = await import('../src/main/voice/voice-cloud-asr')
    const partials: string[] = []
    const stream = openCloudAsr((text) => partials.push(text))
    await settled()
    const socket = FakeSocket.all[0]!
    expect(socket.url).toContain('/stt?ticket=t')
    expect(socket.sent).toEqual([])
    stream.push(new ArrayBuffer(320))
    const text = stream.finish()
    expect(socket.types()).toEqual(['start', 'audio', 'commit'])
    socket.say({ type: 'partial', text: 'open' })
    socket.say({ type: 'final', text: 'open it' })
    expect(await text).toBe('open it')
    expect(partials).toEqual(['open'])
  })

  it('carries the next utterance on the same connection', async () => {
    const { openCloudAsr } = await import('../src/main/voice/voice-cloud-asr')
    const first = openCloudAsr(() => {})
    first.push(new ArrayBuffer(320))
    await settled()
    const done = first.finish()
    FakeSocket.all[0]!.say({ type: 'final', text: 'one' })
    await done
    const second = openCloudAsr(() => {})
    second.push(new ArrayBuffer(320))
    await settled()
    expect(FakeSocket.all).toHaveLength(1)
    expect(FakeSocket.all[0]!.types()).toEqual(['start', 'audio', 'commit', 'start', 'audio'])
    second.cancel()
    expect(second.usable()).toBe(false)
  })

  it('keeps a connection nothing was said on, and closes one whose utterance was given up', async () => {
    const { openCloudAsr } = await import('../src/main/voice/voice-cloud-asr')
    const ready = openCloudAsr(() => {})
    await settled()
    ready.cancel()
    const spoken = openCloudAsr(() => {})
    spoken.push(new ArrayBuffer(320))
    await settled()
    expect(FakeSocket.all).toHaveLength(1)
    spoken.cancel()
    expect(FakeSocket.all[0]!.readyState).toBe(3)
    openCloudAsr(() => {})
    await settled()
    expect(FakeSocket.all).toHaveLength(2)
  })

  it('fails the utterance when the service reports an error, and dials again for the next', async () => {
    const { openCloudAsr } = await import('../src/main/voice/voice-cloud-asr')
    const stream = openCloudAsr(() => {})
    stream.push(new ArrayBuffer(320))
    await settled()
    const text = stream.finish()
    FakeSocket.all[0]!.say({ type: 'error', code: 'vendor_error', message: 'failed; retry.' })
    await expect(text).rejects.toThrow('failed; retry.')
    openCloudAsr(() => {})
    await settled()
    expect(FakeSocket.all).toHaveLength(2)
  })

  it('reports why a ticket was refused', async () => {
    vi.stubGlobal(
      'fetch',
      vi.fn(async () =>
        Response.json({ message: 'Paid plans only.', data: null }, { status: 403 }),
      ),
    )
    const { openCloudAsr } = await import('../src/main/voice/voice-cloud-asr')
    const stream = openCloudAsr(() => {})
    await expect(stream.finish()).rejects.toThrow('Paid plans only.')
  })
})
