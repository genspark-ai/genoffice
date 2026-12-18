import type {
  HeadlessExportReport,
  HeadlessExportTarget,
} from '@genoffice/electron-utils/headless-export'
export type DocsOutputRevisionDisplay = 'simple' | 'all' | 'none' | 'original'

export type DocsOutputFormat = 'pdf' | 'images' | 'md' | 'html'
export type DocsOutputIntent = DocsOutputFormat | 'previewPdf'

export interface DocsOutputProgress {
  stage: 'prepare' | 'render' | 'write'
  completed?: number
  total?: number
}

export interface DocsOutputSelection {
  format: DocsOutputFormat
  name: string
}

export interface DocsOutputRequest extends DocsOutputSelection {
  id: string
  /** An authorization returned by this host's picker. Omitted for PDF preview. */
  target?: string
  /** Complete DOCX representation of the editor revision captured for this job. */
  document: ArrayBuffer
  revisionDisplay?: DocsOutputRevisionDisplay
}

export interface DocsOutputResult {
  ok: boolean
  path?: string
  error?: string
  preview?: Uint8Array
  /** The host has opened the PDF in its own viewer. */
  previewPresented?: boolean
  pages?: number
  imagesDropped?: number
}

/** An embedder can supply its own destination UI, background renderer and storage. */
export interface DocsOutputHost {
  /** Hosts can opt in per format when migrating an existing integration. */
  supports?(intent: DocsOutputIntent): boolean | Promise<boolean>
  select(request: DocsOutputSelection): Promise<string | null>
  run(
    request: DocsOutputRequest,
    progress: (state: DocsOutputProgress) => void,
    signal: AbortSignal,
  ): Promise<DocsOutputResult>
}

/** Internal request for an isolated editor loaded with a snapshot. */
export type DocsHeadlessTarget = Omit<HeadlessExportTarget, 'format'> & {
  format: HeadlessExportTarget['format'] | 'images'
  name?: string
  revisionDisplay?: DocsOutputRevisionDisplay
}

export interface DocsHeadlessReport extends HeadlessExportReport {
  imagesDropped?: number
}
