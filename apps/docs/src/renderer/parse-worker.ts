import { parseDocx } from '@genoffice/docx-engine'
import type { ParseWorkerRequest, ParseWorkerResponse } from './parse-off-thread'

/** Worker entry: parse a .docx off the UI thread and hand the model back. */

const post = (
  msg: ParseWorkerResponse | { id: number; opening: Awaited<ReturnType<typeof parseDocx>> },
  transfer: Transferable[] = [],
) => (self as unknown as Worker).postMessage(msg, transfer)

const openings = new Map<number, () => void>()

self.onmessage = async (e: MessageEvent<ParseWorkerRequest>) => {
  if ('failHeldImport' in e.data) {
    if (openings.has(e.data.id)) {
      // Exercise the native worker error event while a test has the tail paused.
      queueMicrotask(() => {
        throw new Error('Held DOCX import interrupted')
      })
    }
    return
  }
  if ('resume' in e.data) {
    openings.get(e.data.id)?.()
    return
  }
  const { id, bytes, opening } = e.data
  try {
    performance.mark('open-v2:worker:request')
    const parsed = await parseDocx(new Uint8Array(bytes), {
      editableInlinePictures: true,
      deliverOpening: opening
        ? async (preview) => {
            const paused =
              opening === 'hold'
                ? new Promise<void>((resolve) => openings.set(id, resolve))
                : undefined
            post({ id, opening: preview })
            if (paused) await paused
            openings.delete(id)
          }
        : undefined,
    })
    // HTML altChunks convert through the host's hidden window, reachable only
    // from the UI thread: hand the bytes back for the inline parse
    if (parsed.extras.altChunksNeedConverter) {
      post({ id, ok: false, error: 'altChunk needs the UI thread', bytes }, [bytes])
      return
    }
    // the model keeps the source bytes for save patching and the embedded font
    // faces: move those buffers back instead of copying them
    const buffers = new Set<ArrayBuffer>([parsed.internal.originalBytes.buffer as ArrayBuffer])
    for (const f of parsed.embeddedFonts ?? []) buffers.add(f.data.buffer as ArrayBuffer)
    performance.mark('open-v2:worker:clone')
    post({ id, ok: true, parsed }, [...buffers])
    performance.mark('open-v2:worker:sent')
  } catch (err) {
    // the caller retries on the UI thread with the same bytes
    post({ id, ok: false, error: String(err), bytes }, [bytes])
  }
}
