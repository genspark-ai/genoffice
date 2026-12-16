/**
 * PowerPoint 97-2003 and OpenDocument decks convert in a worker of their own:
 * the page gets the .pptx bytes, an encrypted .ppt is told apart from other
 * failures, and the worker is always terminated.
 */
import { describe, expect, it } from 'vitest'
import type { OneShotReply } from '@genoffice/host/one-shot-worker'
import {
  convertLegacyDeckInWorker,
  LegacyDeckError,
  type LegacyDeckRequest,
} from '../src/browser/legacy-import'

type Reply = OneShotReply<ArrayBuffer>

/** a stand-in worker answering each request with `reply` (or never, for null) */
function fakeWorker(reply: ((req: LegacyDeckRequest) => Reply | 'crash') | null) {
  const state = { started: 0, terminated: 0, request: null as LegacyDeckRequest | null }
  const factory = () => {
    state.started++
    const worker = {
      onmessage: null as ((e: MessageEvent<Reply>) => void) | null,
      onerror: null as ((e: ErrorEvent) => void) | null,
      postMessage(req: LegacyDeckRequest) {
        state.request = req
        if (!reply) return
        const answer = reply(req)
        queueMicrotask(() => {
          if (answer === 'crash') worker.onerror?.({ message: 'boom' } as ErrorEvent)
          else worker.onmessage?.({ data: answer } as MessageEvent<Reply>)
        })
      },
      terminate() {
        state.terminated++
      },
    }
    return worker as unknown as Worker
  }
  return { factory, state }
}

const pptBytes = () => new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1])

describe('convertLegacyDeckInWorker', () => {
  it('sends the kind and a copy of the bytes, returns the .pptx and terminates the worker', async () => {
    const pptx = new Uint8Array([0x50, 0x4b, 3, 4])
    const { factory, state } = fakeWorker(() => ({ ok: true, value: pptx.slice().buffer }))
    const input = pptBytes()
    const out = await convertLegacyDeckInWorker('ppt', input, factory)
    expect([...out]).toEqual([...pptx])
    expect(state.request?.kind).toBe('ppt')
    expect(new Uint8Array(state.request!.bytes)).toEqual(input)
    expect(input.byteLength).toBe(8)
    expect(state.terminated).toBe(1)
  })

  it('reports an encrypted .ppt as encrypted and other failures as failed', async () => {
    const locked = fakeWorker(() => ({
      ok: false,
      error: { name: 'LegacyPptError', message: 'password', code: 'encrypted' },
    }))
    const err = await convertLegacyDeckInWorker('ppt', pptBytes(), locked.factory).catch(
      (e: unknown) => e,
    )
    expect(err).toBeInstanceOf(LegacyDeckError)
    expect((err as LegacyDeckError).code).toBe('encrypted')
    expect(locked.state.terminated).toBe(1)

    const corrupt = fakeWorker(() => ({
      ok: false,
      error: { name: 'LegacyPptError', message: 'corrupt', code: 'corrupt' },
    }))
    await expect(
      convertLegacyDeckInWorker('ppt', pptBytes(), corrupt.factory),
    ).rejects.toMatchObject({ code: 'failed' })

    const crashed = fakeWorker(() => 'crash')
    await expect(
      convertLegacyDeckInWorker('odp', pptBytes(), crashed.factory),
    ).rejects.toMatchObject({ code: 'failed' })
    expect(crashed.state.terminated).toBe(1)

    const hung = fakeWorker(null)
    await expect(
      convertLegacyDeckInWorker('odp', pptBytes(), hung.factory, 20),
    ).rejects.toMatchObject({ code: 'failed' })
    expect(hung.state.terminated).toBe(1)
  })
})
