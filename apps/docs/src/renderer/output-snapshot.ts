import type { ParsedDocFull } from '@genoffice/docx-engine'
import type { DocumentSaveInputs } from './encode-document'
import type { PmNode } from './editor/convert'

export function encodeOutputSnapshot(
  parsed: ParsedDocFull,
  document: PmNode,
  settings: DocumentSaveInputs,
  signal: AbortSignal,
): Promise<Uint8Array> {
  signal.throwIfAborted()
  const worker = new Worker(new URL('./output-snapshot-worker.ts', import.meta.url), {
    type: 'module',
  })
  let abort: () => void = () => {}
  return new Promise<Uint8Array>((resolve, reject) => {
    abort = () => reject(signal.reason)
    signal.addEventListener('abort', abort, { once: true })
    worker.onmessage = ({ data }: MessageEvent<{ bytes?: Uint8Array; error?: string }>) => {
      if (data.bytes) resolve(data.bytes)
      else reject(new Error(data.error ?? 'Unable to capture the output revision'))
    }
    worker.onerror = (event) => reject(new Error(event.message || 'Output snapshot worker failed'))
    worker.onmessageerror = () => reject(new Error('Output snapshot could not be transferred'))
    worker.postMessage({ parsed, document, settings })
  }).finally(() => {
    signal.removeEventListener('abort', abort)
    worker.terminate()
  })
}
