/**
 * Untrusted files are converted in a worker that does one job and is then
 * terminated: a hostile file can use up that worker's memory or time, or crash
 * it, but not the editor's page, and whatever it leaves behind goes with the
 * worker. The page side starts the worker, sends one request and waits for one
 * answer, within a time budget; the worker side answers with `serveOneShot`.
 */

/** what a one-shot worker answers: the job's result, or the error it threw */
export type OneShotReply<T> =
  { ok: true; value: T } | { ok: false; error: { name: string; message: string; code?: string } }

/** why a job gave no result: the worker could not start, crashed, ran out of time, or the job threw */
export type OneShotFailure = 'start' | 'crash' | 'timeout' | 'failed'

/**
 * A job that gave no result. For a job that threw, `errorName` and `code` are
 * those of the error the worker caught, so a caller can tell its kinds apart.
 */
export class OneShotWorkerError extends Error {
  readonly failure: OneShotFailure
  readonly errorName?: string
  readonly code?: string

  constructor(failure: OneShotFailure, message: string, caught?: { name?: string; code?: string }) {
    super(message)
    this.name = 'OneShotWorkerError'
    this.failure = failure
    this.errorName = caught?.name
    this.code = caught?.code
  }
}

/** starts the worker for one job; tests pass a stand-in */
export type OneShotWorkerFactory = () => Worker

/** runs one job in a fresh worker, which is terminated however the job ends */
export async function runInOneShotWorker<T>(options: {
  createWorker: OneShotWorkerFactory
  request: unknown
  /** buffers moved to the worker, not copied */
  transfer?: Transferable[]
  timeoutMs: number
  /** names the job in error messages */
  what: string
}): Promise<T> {
  const { createWorker, request, transfer = [], timeoutMs, what } = options
  let worker: Worker
  try {
    worker = createWorker()
  } catch (error) {
    throw new OneShotWorkerError('start', `could not start the ${what} worker: ${String(error)}`)
  }
  try {
    const reply = await new Promise<OneShotReply<T>>((resolve, reject) => {
      const timer = setTimeout(
        () => reject(new OneShotWorkerError('timeout', `${what} timed out`)),
        timeoutMs,
      )
      worker.onmessage = (e: MessageEvent<OneShotReply<T>>) => {
        clearTimeout(timer)
        resolve(e.data)
      }
      // out of memory on a hostile file, a wasm trap, a script that failed to load
      worker.onerror = (e: ErrorEvent) => {
        clearTimeout(timer)
        e.preventDefault?.()
        reject(new OneShotWorkerError('crash', e.message || `${what} worker failed`))
      }
      worker.postMessage(request, transfer)
    })
    if (!reply.ok) throw new OneShotWorkerError('failed', reply.error.message, reply.error)
    return reply.value
  } finally {
    worker.terminate()
  }
}

/** the worker side: answers the one request with what `job` returns, or the error it throws */
export function serveOneShot<Req, T>(
  job: (request: Req) => Promise<{ value: T; transfer?: Transferable[] }>,
): void {
  const scope = self as unknown as {
    onmessage: ((e: MessageEvent<Req>) => void) | null
    postMessage(message: OneShotReply<T>, transfer?: Transferable[]): void
  }
  scope.onmessage = async (e) => {
    try {
      const { value, transfer = [] } = await job(e.data)
      scope.postMessage({ ok: true, value }, transfer)
    } catch (err) {
      const error = err instanceof Error ? err : new Error(String(err))
      const code = (error as { code?: unknown }).code
      scope.postMessage({
        ok: false,
        error: {
          name: error.name,
          message: error.message,
          ...(typeof code === 'string' ? { code } : {}),
        },
      })
    }
  }
}

/** a copy of the bytes as their own buffer, to move to a worker while the caller keeps its own */
export function transferableCopy(bytes: Uint8Array): ArrayBuffer {
  return bytes.slice().buffer as ArrayBuffer
}

/** the bytes as an ArrayBuffer of exactly their length, to move out of a worker */
export function ownBuffer(bytes: Uint8Array): ArrayBuffer {
  return bytes.byteOffset === 0 && bytes.byteLength === bytes.buffer.byteLength
    ? (bytes.buffer as ArrayBuffer)
    : (bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer)
}
