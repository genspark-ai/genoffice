import {
  OneShotWorkerError,
  runInOneShotWorker,
  transferableCopy,
  type OneShotWorkerFactory,
} from '@genoffice/host/one-shot-worker'

/**
 * Opening a PowerPoint 97-2003 (.ppt) or OpenDocument (.odp/.otp) deck: the
 * converter makes a new .pptx from it. These are untrusted binary or zipped
 * files, so the conversion runs in a module worker started for that file and
 * terminated afterwards (or when it overruns its time budget): a hostile file
 * cannot freeze or crash the editor's page, and a large one does not stall it.
 */

export type LegacyDeckKind = 'ppt' | 'odp'

/** a conversion still running after this long is stopped */
export const LEGACY_DECK_TIMEOUT_MS = 5 * 60 * 1000

export interface LegacyDeckRequest {
  kind: LegacyDeckKind
  bytes: ArrayBuffer
}

export class LegacyDeckError extends Error {
  /** 'encrypted': a password-protected .ppt; 'failed': anything else */
  readonly code: 'encrypted' | 'failed'

  constructor(code: 'encrypted' | 'failed', message: string) {
    super(message)
    this.name = 'LegacyDeckError'
    this.code = code
  }
}

const defaultWorker: OneShotWorkerFactory = () =>
  new Worker(new URL('./legacy-import-worker.ts', import.meta.url), { type: 'module' })

/** convert the deck's bytes to .pptx bytes; failures throw LegacyDeckError */
export async function convertLegacyDeckInWorker(
  kind: LegacyDeckKind,
  bytes: Uint8Array,
  createWorker: OneShotWorkerFactory = defaultWorker,
  timeoutMs = LEGACY_DECK_TIMEOUT_MS,
): Promise<Uint8Array> {
  if (typeof Worker === 'undefined' && createWorker === defaultWorker) {
    throw new LegacyDeckError('failed', 'Web Workers are not available')
  }
  const copy = transferableCopy(bytes)
  try {
    const pptx = await runInOneShotWorker<ArrayBuffer>({
      createWorker,
      request: { kind, bytes: copy } satisfies LegacyDeckRequest,
      transfer: [copy],
      timeoutMs,
      what: 'presentation conversion',
    })
    return new Uint8Array(pptx)
  } catch (error) {
    if (error instanceof OneShotWorkerError) {
      const encrypted =
        error.failure === 'failed' &&
        error.errorName === 'LegacyPptError' &&
        error.code === 'encrypted'
      throw new LegacyDeckError(encrypted ? 'encrypted' : 'failed', error.message)
    }
    throw error
  }
}
