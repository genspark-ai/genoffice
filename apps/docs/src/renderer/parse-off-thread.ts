import type { parseDocx } from '@genoffice/docx-engine'

type Parsed = Awaited<ReturnType<typeof parseDocx>>

export type ParseWorkerRequest =
  | { id: number; bytes: ArrayBuffer; opening?: 'live' | 'hold' }
  | { id: number; resume: true }
  | { id: number; failHeldImport: true }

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
const openingReplies = new Map<number, (parsed: Parsed | undefined) => void>()
const pending = new Map<number, (r: ParseWorkerResponse) => void>()

function getWorker(): Worker | null {
  if (worker) return worker
  if (typeof Worker === 'undefined') return null
  try {
    worker = new Worker(new URL('./parse-worker.ts', import.meta.url), { type: 'module' })
  } catch {
    return null
  }
  worker.onmessage = (e: MessageEvent<ParseWorkerResponse | { id: number; opening: Parsed }>) => {
    performance.mark('open-v2:worker:received')
    const opening = openingReplies.get(e.data.id)
    openingReplies.delete(e.data.id)
    if ('opening' in e.data) {
      opening?.(e.data.opening)
      return
    }
    opening?.(undefined)
    const resolve = pending.get(e.data.id)
    if (!resolve) return
    pending.delete(e.data.id)
    resolve(e.data)
  }
  // A failed worker releases its requests. The next parse starts a new worker.
  worker.onerror = () => {
    for (const opening of openingReplies.values()) opening(undefined)
    openingReplies.clear()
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
  opening?: 'live' | 'hold'
}

export type DocxParse = (() => Promise<Parsed>) & {
  opening?: Promise<Parsed | undefined>
  resumeOpening?: () => void
}

async function parseInline(bytes: Uint8Array) {
  parseStats.inline++
  return (await import('@genoffice/docx-engine')).parseDocx(bytes, { editableInlinePictures: true })
}

/** The worker can read the package before the editor is mounted. Inline retries
 * wait until the editor has installed its document conversion services. */
export function beginDocxParse(bytes: Uint8Array, options: ParseOffThreadOptions = {}): DocxParse {
  performance.mark('open-v2:parse:start')
  const w = getWorker()
  if (!w) return () => parseInline(bytes)
  const whole = bytes.byteOffset === 0 && bytes.byteLength === bytes.buffer.byteLength
  const owned =
    options.owned && whole ? (bytes.buffer as ArrayBuffer) : (bytes.slice().buffer as ArrayBuffer)
  // A transferred buffer leaves with the worker if it dies. Retain one input
  // snapshot while an opening projection may have accumulated live edits.
  let retrySource = options.opening ? bytes.slice() : undefined
  const id = ++nextId
  const opening = options.opening
    ? new Promise<Parsed | undefined>((resolve) => openingReplies.set(id, resolve))
    : undefined
  const resumeOpening =
    options.opening === 'hold' ? () => w.postMessage({ id, resume: true }) : undefined
  if (resumeOpening)
    Object.assign(window, {
      __resumeOpeningParse: resumeOpening,
      __failOpeningParse: () =>
        w.postMessage({ id, failHeldImport: true } satisfies ParseWorkerRequest),
    })
  const reply = new Promise<ParseWorkerResponse>((resolve, reject) => {
    pending.set(id, resolve)
    try {
      w.postMessage({ id, bytes: owned, opening: options.opening } satisfies ParseWorkerRequest, [
        owned,
      ])
    } catch (error) {
      pending.delete(id)
      openingReplies.get(id)?.(undefined)
      openingReplies.delete(id)
      reject(error)
    }
  })
  void reply.catch(() => {})
  async function finish() {
    const response = await reply
    if (response.ok) {
      parseStats.worker++
      return response.parsed
    }
    if (response.bytes.byteLength === 0) {
      if (retrySource) return beginDocxParse(retrySource, { owned: true })()
      throw new Error(response.error)
    }
    return parseInline(new Uint8Array(response.bytes))
  }
  let completed: Promise<Parsed> | undefined
  const complete = () =>
    (completed ??= finish().finally(() => {
      retrySource = undefined
    }))
  return Object.assign(complete, { opening, resumeOpening })
}

export function parseDocxOffThread(bytes: Uint8Array, options: ParseOffThreadOptions = {}) {
  return beginDocxParse(bytes, options)()
}
if (typeof window !== 'undefined') {
  ;(window as unknown as Record<string, unknown>).__docsParseStats = parseStats
}
