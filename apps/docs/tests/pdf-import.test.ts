import { describe, expect, it } from 'vitest'
import type { OneShotReply } from '@genoffice/host/one-shot-worker'
import {
  convertPdfToDocxInWorker,
  PDF_IMPORT_MAX_BYTES,
  PdfImportError,
  type PdfImportRequest,
  type PdfImportResult,
} from '../src/renderer/browser/pdf-import'

type PdfImportResponse = OneShotReply<PdfImportResult>
import { docImportKindForPath, isOpenableDocPath } from '../src/shared/open-file'

/** a stand-in worker answering each request with `reply` (or never, for null) */
function fakeWorker(reply: ((req: PdfImportRequest) => PdfImportResponse | 'crash') | null) {
  const state = { started: 0, terminated: 0, request: null as PdfImportRequest | null }
  const factory = () => {
    state.started++
    const worker = {
      onmessage: null as ((e: MessageEvent<PdfImportResponse>) => void) | null,
      onerror: null as ((e: ErrorEvent) => void) | null,
      postMessage(req: PdfImportRequest) {
        state.request = req
        if (!reply) return
        const answer = reply(req)
        queueMicrotask(() => {
          if (answer === 'crash') worker.onerror?.({ message: 'boom' } as ErrorEvent)
          else worker.onmessage?.({ data: answer } as MessageEvent<PdfImportResponse>)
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

const pdfBytes = () => new TextEncoder().encode('%PDF-1.4\n%%EOF\n')

describe('PDF import routing', () => {
  it('treats .pdf as an openable document converted by the PDF import', () => {
    expect(docImportKindForPath('Report.PDF')).toBe('pdf')
    expect(isOpenableDocPath('report.pdf')).toBe(true)
  })
})

describe('convertPdfToDocxInWorker', () => {
  it('returns the converted bytes and terminates the worker', async () => {
    const docx = new Uint8Array([0x50, 0x4b, 3, 4])
    const { factory, state } = fakeWorker(() => ({
      ok: true,
      value: { docx: docx.slice().buffer, pages: 1 },
    }))
    const input = pdfBytes()
    const out = await convertPdfToDocxInWorker(input, factory)
    expect([...out]).toEqual([...docx])
    expect(state.request?.maxPages).toBeGreaterThan(0)
    // the caller's bytes are copied, not detached
    expect(input.byteLength).toBeGreaterThan(0)
    expect(state.terminated).toBe(1)
  })

  it('refuses an oversized file without starting a worker', async () => {
    const { factory, state } = fakeWorker(null)
    const huge = { byteLength: PDF_IMPORT_MAX_BYTES + 1 } as Uint8Array
    await expect(convertPdfToDocxInWorker(huge, factory)).rejects.toMatchObject({
      code: 'too-large',
    })
    expect(state.started).toBe(0)
  })

  it('passes the converter error code through', async () => {
    for (const code of ['password-required', 'too-many-pages', 'corrupt'] as const) {
      const { factory, state } = fakeWorker(() => ({
        ok: false,
        error: { name: 'PdfLoadError', code, message: code },
      }))
      const err = await convertPdfToDocxInWorker(pdfBytes(), factory).catch((e: unknown) => e)
      expect(err).toBeInstanceOf(PdfImportError)
      expect((err as PdfImportError).code).toBe(code)
      expect(state.terminated).toBe(1)
    }
  })

  it('fails cleanly when the worker crashes or overruns', async () => {
    const crashed = fakeWorker(() => 'crash')
    await expect(convertPdfToDocxInWorker(pdfBytes(), crashed.factory)).rejects.toMatchObject({
      code: 'failed',
    })
    expect(crashed.state.terminated).toBe(1)

    const hung = fakeWorker(null)
    await expect(convertPdfToDocxInWorker(pdfBytes(), hung.factory, 20)).rejects.toMatchObject({
      code: 'failed',
    })
    expect(hung.state.terminated).toBe(1)
  })
})
