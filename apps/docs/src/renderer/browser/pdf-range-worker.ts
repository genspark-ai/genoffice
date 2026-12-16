// the converter's font lookup (font-metrics) reads Buffer and process.platform:
// a worker has neither until these run, so they come first
import '@genoffice/host/buffer-global'
import '@genoffice/host/process-global'
import { PdfRangeSession } from '@genoffice/pdf2docx'
import { loadPdfium } from './pdfium-loader'
import type { RangeReply, RangeRequest } from './pdf-range-protocol'

/**
 * Worker entry: one share of a PDF conversion's pages, for the conversion
 * worker that started it (pdf-import-worker.ts). It ends with that worker.
 */

const scope = self as unknown as {
  onmessage: ((e: MessageEvent<RangeRequest>) => void) | null
  postMessage(message: RangeReply): void
}

let session: PdfRangeSession | null = null

async function answer(request: RangeRequest): Promise<unknown> {
  const onPage = () => scope.postMessage({ id: request.id, page: true })
  if (request.call === 'start') {
    const pdfium = await loadPdfium()
    session = new PdfRangeSession(
      pdfium,
      new Uint8Array(request.pdf),
      request.options,
      request.index,
      request.count,
    )
    return session.start()
  }
  if (!session) throw new Error('range worker not started')
  switch (request.call) {
    case 'extract':
      return session.extract(onPage)
    case 'analyze':
      return session.analyze(request.input, onPage)
    case 'replay':
      return session.replay(request.incoming, request.assumed)
    case 'metadata':
      return session.metadata()
  }
}

// calls arrive one at a time per worker: the coordinator awaits each answer
scope.onmessage = async (e) => {
  try {
    scope.postMessage({ id: e.data.id, ok: true, value: await answer(e.data) })
  } catch (err) {
    const error = err instanceof Error ? err : new Error(String(err))
    const code = (error as { code?: unknown }).code
    scope.postMessage({
      id: e.data.id,
      ok: false,
      error: {
        name: error.name,
        message: error.message,
        ...(typeof code === 'string' ? { code } : {}),
      },
    })
  }
}
