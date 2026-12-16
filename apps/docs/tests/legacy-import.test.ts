/**
 * Word 97-2003, Hancom and OpenDocument files convert in a worker of their own:
 * the page gets the .docx bytes, a crash, overrun or oversized file fails
 * cleanly, and the worker is always terminated.
 */
import { describe, expect, it } from 'vitest'
import type { OneShotReply } from '@genoffice/host/one-shot-worker'
import {
  convertLegacyToDocxInWorker,
  LEGACY_IMPORT_MAX_BYTES,
  LegacyImportError,
  type LegacyImportRequest,
} from '../src/renderer/browser/legacy-import'

type Reply = OneShotReply<ArrayBuffer>

/** a stand-in worker answering each request with `reply` (or never, for null) */
function fakeWorker(reply: ((req: LegacyImportRequest) => Reply | 'crash') | null) {
  const state = { started: 0, terminated: 0, request: null as LegacyImportRequest | null }
  const factory = () => {
    state.started++
    const worker = {
      onmessage: null as ((e: MessageEvent<Reply>) => void) | null,
      onerror: null as ((e: ErrorEvent) => void) | null,
      postMessage(req: LegacyImportRequest) {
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

const docBytes = () => new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1])

describe('convertLegacyToDocxInWorker', () => {
  it('sends the kind and a copy of the bytes, returns the .docx and terminates the worker', async () => {
    const docx = new Uint8Array([0x50, 0x4b, 3, 4])
    const { factory, state } = fakeWorker(() => ({ ok: true, value: docx.slice().buffer }))
    const input = docBytes()
    const out = await convertLegacyToDocxInWorker('word97', input, factory)
    expect([...out]).toEqual([...docx])
    expect(state.request?.kind).toBe('word97')
    expect(new Uint8Array(state.request!.bytes)).toEqual(input)
    // the caller's bytes are copied, not detached
    expect(input.byteLength).toBe(8)
    expect(state.terminated).toBe(1)
  })

  it('refuses an oversized file without starting a worker', async () => {
    const { factory, state } = fakeWorker(null)
    const huge = { byteLength: LEGACY_IMPORT_MAX_BYTES + 1 } as Uint8Array
    await expect(convertLegacyToDocxInWorker('odf', huge, factory)).rejects.toMatchObject({
      code: 'too-large',
    })
    expect(state.started).toBe(0)
  })

  it('fails cleanly when the converter throws, the worker crashes or overruns', async () => {
    const threw = fakeWorker(() => ({
      ok: false,
      error: { name: 'HwpConvertError', message: 'unreadable' },
    }))
    const err = await convertLegacyToDocxInWorker('hwp', docBytes(), threw.factory).catch(
      (e: unknown) => e,
    )
    expect(err).toBeInstanceOf(LegacyImportError)
    expect((err as LegacyImportError).code).toBe('failed')
    expect(threw.state.terminated).toBe(1)

    const crashed = fakeWorker(() => 'crash')
    await expect(
      convertLegacyToDocxInWorker('word97', docBytes(), crashed.factory),
    ).rejects.toMatchObject({ code: 'failed' })
    expect(crashed.state.terminated).toBe(1)

    const hung = fakeWorker(null)
    await expect(
      convertLegacyToDocxInWorker('word97', docBytes(), hung.factory, 20),
    ).rejects.toMatchObject({ code: 'failed' })
    expect(hung.state.terminated).toBe(1)
  })
})
