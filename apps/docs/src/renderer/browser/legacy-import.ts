import {
  OneShotWorkerError,
  runInOneShotWorker,
  transferableCopy,
  type OneShotWorkerFactory,
} from '@genoffice/host/one-shot-worker'
import type { DocImportKind } from '../../shared/open-file'

/**
 * File ▸ Open of a Word 97-2003 (.doc), Hancom (.hwp/.hwpx) or OpenDocument
 * (.odt/.ott) file: the converter makes a new .docx from it. These are
 * untrusted binary or zipped files, so the conversion runs in a module worker
 * started for that file and terminated afterwards (or when it overruns its
 * time budget): a hostile file cannot freeze or crash the editor's page, and a
 * large one does not stall it while it converts.
 */

export type LegacyImportKind = Exclude<DocImportKind, 'pdf'>

/** largest file the import converts */
export const LEGACY_IMPORT_MAX_BYTES = 200 * 1024 * 1024
/** a conversion still running after this long is stopped */
export const LEGACY_IMPORT_TIMEOUT_MS = 5 * 60 * 1000

export interface LegacyImportRequest {
  kind: LegacyImportKind
  bytes: ArrayBuffer
}

export class LegacyImportError extends Error {
  readonly code: 'too-large' | 'failed'

  constructor(code: 'too-large' | 'failed', message: string) {
    super(message)
    this.name = 'LegacyImportError'
    this.code = code
  }
}

const defaultWorker: OneShotWorkerFactory = () =>
  new Worker(new URL('./legacy-import-worker.ts', import.meta.url), { type: 'module' })

/** convert the file's bytes to .docx bytes; failures throw LegacyImportError */
export async function convertLegacyToDocxInWorker(
  kind: LegacyImportKind,
  bytes: Uint8Array,
  createWorker: OneShotWorkerFactory = defaultWorker,
  timeoutMs = LEGACY_IMPORT_TIMEOUT_MS,
): Promise<Uint8Array> {
  if (bytes.byteLength > LEGACY_IMPORT_MAX_BYTES) {
    throw new LegacyImportError('too-large', `file is ${bytes.byteLength} bytes`)
  }
  if (typeof Worker === 'undefined' && createWorker === defaultWorker) {
    throw new LegacyImportError('failed', 'Web Workers are not available')
  }
  // a copy goes to the worker: the caller's bytes stay usable
  const copy = transferableCopy(bytes)
  try {
    const docx = await runInOneShotWorker<ArrayBuffer>({
      createWorker,
      request: { kind, bytes: copy } satisfies LegacyImportRequest,
      transfer: [copy],
      timeoutMs,
      what: 'document conversion',
    })
    return new Uint8Array(docx)
  } catch (error) {
    if (error instanceof OneShotWorkerError) throw new LegacyImportError('failed', error.message)
    throw error
  }
}
