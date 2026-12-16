import type { OpenListRun, RangeAnalyzeInput, RangeOptions, RangeWorker } from '@genoffice/pdf2docx'

/**
 * Messages between the PDF conversion worker (the coordinator) and the range
 * workers it starts, each converting a share of the pages
 * (@genoffice/pdf2docx parallel.ts).
 */
export type RangeCall =
  | { call: 'start'; pdf: ArrayBuffer; options: RangeOptions; index: number; count: number }
  | { call: 'extract' }
  | { call: 'analyze'; input: RangeAnalyzeInput }
  | { call: 'replay'; incoming: OpenListRun; assumed: OpenListRun[] }
  | { call: 'metadata' }

export type RangeRequest = RangeCall & { id: number }

export type RangeReply =
  | { id: number; ok: true; value: unknown }
  | { id: number; ok: false; error: { name: string; message: string; code?: string } }
  /** a page of an extract or analyze call is done */
  | { id: number; page: true }

/** a range worker in another thread, driven through RangeRequest / RangeReply */
export function remoteRangeWorker(
  worker: Worker,
  /**
   * the start call's arguments, asked for when the conversion starts the
   * worker: its copy of the PDF is made then and moves to the worker at once
   */
  start: () => Omit<Extract<RangeCall, { call: 'start' }>, 'call'>,
): RangeWorker {
  let nextId = 0
  const pending = new Map<
    number,
    { resolve(value: unknown): void; reject(error: unknown): void; onPage?: () => void }
  >()
  const failAll = (error: Error) => {
    for (const call of pending.values()) call.reject(error)
    pending.clear()
  }
  worker.onmessage = (e: MessageEvent<RangeReply>) => {
    const reply = e.data
    const call = pending.get(reply.id)
    if (!call) return
    if ('page' in reply) {
      call.onPage?.()
      return
    }
    pending.delete(reply.id)
    if (reply.ok) call.resolve(reply.value)
    else {
      // keeps the converter's error kind (PdfLoadError and its code) for the page
      const error = new Error(reply.error.message) as Error & { code?: string }
      error.name = reply.error.name
      if (reply.error.code) error.code = reply.error.code
      call.reject(error)
    }
  }
  worker.onerror = (e: ErrorEvent) => {
    e.preventDefault?.()
    failAll(new Error(e.message || 'PDF range worker failed'))
  }
  const send = <T>(call: RangeCall, onPage?: () => void, transfer: Transferable[] = []) =>
    new Promise<T>((resolve, reject) => {
      const id = nextId++
      pending.set(id, { resolve: resolve as (value: unknown) => void, reject, onPage })
      worker.postMessage({ ...call, id } satisfies RangeRequest, transfer)
    })
  return {
    start: () => {
      const args = start()
      return send({ call: 'start', ...args }, undefined, [args.pdf])
    },
    extract: (onPage) => send({ call: 'extract' }, onPage),
    analyze: (input, onPage) => send({ call: 'analyze', input }, onPage),
    replay: (incoming, assumed) => send({ call: 'replay', incoming, assumed }),
    metadata: () => send({ call: 'metadata' }),
    close: () => {
      failAll(new Error('PDF range worker closed'))
      worker.terminate()
    },
  }
}
