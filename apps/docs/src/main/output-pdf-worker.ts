import { parentPort, workerData } from 'node:worker_threads'
import { mergePrintParts } from './merge-print-parts'
import type { PdfInternalLink } from '../shared/ipc'

const input: { parts: string[]; links?: PdfInternalLink[] } = workerData

void mergePrintParts(input.parts, input.links).then(
  (data) => parentPort?.postMessage({ data }),
  (error: unknown) =>
    parentPort?.postMessage({
      error: error instanceof Error ? error.message : String(error),
    }),
)
