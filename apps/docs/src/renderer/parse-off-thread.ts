import type { parseDocx } from '@genoffice/docx-engine'

type Parsed = Awaited<ReturnType<typeof parseDocx>>

export interface ParseWorkerRequest {
  id: number
  bytes: ArrayBuffer
}

export type ParseWorkerResponse =
  | { id: number; ok: true; parsed: Parsed }
  | { id: number; ok: false; error: string; bytes: ArrayBuffer }

/**
 * Parsing a large .docx (unzip, XML, block model) took the UI thread for
 * seconds to tens of seconds with the "Opening…" screen frozen. The parse
 * runs in a module Worker; the bytes are transferred there and the model
 * (structured-cloneable: plain objects, Maps, typed arrays) comes back with
 * its source bytes and font buffers transferred, not copied. Without Worker
 * support, or when the worker fails, the same parse runs inline.
 */

let worker: Worker | null = null
let nextId = 0
const pending = new Map<number, (r: ParseWorkerResponse) => void>()

function getWorker(): Worker | null {
  if (worker) return worker
  if (typeof Worker === 'undefined') return null
  try {
    worker = new Worker(new URL('./parse-worker.ts', import.meta.url), { type: 'module' })
  } catch {
    return null
  }
  worker.onmessage = (e: MessageEvent<ParseWorkerResponse>) => {
    const resolve = pending.get(e.data.id)
    if (!resolve) return
    pending.delete(e.data.id)
    resolve(e.data)
  }
  // a crashed worker (out of memory on a huge file) fails every waiting parse;
  // they fall back inline and the next parse starts a fresh worker
  worker.onerror = () => {
    const waiting = [...pending.entries()]
    pending.clear()
    worker?.terminate()
    worker = null
    for (const [id, resolve] of waiting) {
      resolve({ id, ok: false, error: 'parse worker failed', bytes: new ArrayBuffer(0) })
    }
  }
  return worker
}

/** how parses ran, for probes and troubleshooting */
export const parseStats = { worker: 0, inline: 0 }

export interface ParseOffThreadOptions {
  /** the caller hands the bytes over: their buffer is transferred to the worker
   *  and the view detaches. Default copies, since a save reparse may pass the
   *  live document's own source bytes (an unchanged save returns them as is) */
  owned?: boolean
}

export type DocxParse = () => Promise<Parsed>

async function parseInline(bytes: Uint8Array) {
  parseStats.inline++
  return (await import('@genoffice/docx-engine')).parseDocx(bytes)
}

/** The worker can read the package before the editor is mounted. Inline retries
 * wait until the editor has installed its document conversion services. */
export function beginDocxParse(bytes: Uint8Array, options: ParseOffThreadOptions = {}): DocxParse {
  const w = getWorker()
  if (!w) return () => parseInline(bytes)
  const whole = bytes.byteOffset === 0 && bytes.byteLength === bytes.buffer.byteLength
  const owned =
    options.owned && whole ? (bytes.buffer as ArrayBuffer) : (bytes.slice().buffer as ArrayBuffer)
  const id = ++nextId
  const reply = new Promise<ParseWorkerResponse>((resolve, reject) => {
    pending.set(id, resolve)
    try {
      w.postMessage({ id, bytes: owned } satisfies ParseWorkerRequest, [owned])
    } catch (error) {
      pending.delete(id)
      reject(error)
    }
  })
  void reply.catch(() => {})
  return async () => {
    const response = await reply
    if (response.ok) {
      parseStats.worker++
      return response.parsed
    }
    // A lost buffer is the one failure with no bytes available to retry.
    if (response.bytes.byteLength === 0) throw new Error(response.error)
    return parseInline(new Uint8Array(response.bytes))
  }
}

export function parseDocxOffThread(bytes: Uint8Array, options: ParseOffThreadOptions = {}) {
  return beginDocxParse(bytes, options)()
}
if (typeof window !== 'undefined') {
  ;(window as unknown as Record<string, unknown>).__docsParseStats = parseStats
}
