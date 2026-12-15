import { getDocument, PDFDataRangeTransport } from 'pdfjs-dist/legacy/build/pdf.mjs'
import { PDF_READ_CHUNK_BYTES } from '../shared/ipc'
import { DOC_OPTS } from './view-config'

export interface PdfFileRangeApi {
  readFileChunk(
    path: string,
    start: number,
    end: number,
  ): Promise<{ data: Uint8Array; fileSize: number; mtimeMs: number }>
}

/** the unit PDF.js asks for; neighbouring units it misses arrive as one request */
const RANGE_CHUNK_BYTES = 64 * 1024

/**
 * Feeds PDF.js the parts of a file it asks for, read from disk as needed.
 * Once the file's size or modification time changes its bytes no longer belong
 * to the parsed document: nothing more is handed over and `onStale` fires.
 */
export class FileRangeTransport extends PDFDataRangeTransport {
  private stale = false

  constructor(
    private readonly api: PdfFileRangeApi,
    /** asked for on every read: the file may be renamed while it is open */
    private readonly path: () => string,
    private readonly fileSize: number,
    private readonly mtimeMs: number,
    private readonly onStale: () => void,
  ) {
    super(fileSize, null)
  }

  override requestDataRange(begin: number, end: number): void {
    void this.read(begin, end).then(
      (data) => data && this.onDataRange(begin, data),
      () => this.markStale(),
    )
  }

  private async read(begin: number, end: number): Promise<Uint8Array | null> {
    const out = new Uint8Array(end - begin)
    for (let at = begin; at < end;) {
      if (this.stale) return null
      const upTo = Math.min(end, at + PDF_READ_CHUNK_BYTES)
      const { data, fileSize, mtimeMs } = await this.api.readFileChunk(this.path(), at, upTo)
      if (fileSize !== this.fileSize || mtimeMs !== this.mtimeMs || data.length !== upTo - at) {
        this.markStale()
        return null
      }
      out.set(data, at - begin)
      at = upTo
    }
    return out
  }

  private markStale(): void {
    if (this.stale) return
    this.stale = true
    this.onStale()
  }
}

/** the file was replaced before its document finished loading */
export class StaleSourceError extends Error {
  constructor() {
    super('The file changed while it was being opened')
  }
}

export async function loadPdfForView(
  api: PdfFileRangeApi,
  path: () => string,
  password: string | undefined,
  onStale: () => void,
) {
  const { fileSize, mtimeMs } = await api.readFileChunk(path(), 0, 0)
  const task = getDocument({
    range: new FileRangeTransport(api, path, fileSize, mtimeMs, onStale),
    rangeChunkSize: RANGE_CHUNK_BYTES,
    // nothing is fetched ahead of what a page needs
    disableAutoFetch: true,
    disableStream: true,
    password,
    ...DOC_OPTS,
  })
  return { task, fileSize, mtimeMs }
}

/**
 * A granted file as a document of its own, read as its pages are asked for.
 * `replaced` rejects once the file is no longer the one that was opened: what
 * is still waiting on its bytes then never answers, so callers race against it.
 */
export async function openPdfFile(api: PdfFileRangeApi, path: string) {
  let fail: (error: Error) => void = () => undefined
  const replaced = new Promise<never>((_resolve, reject) => {
    fail = reject
  })
  replaced.catch(() => undefined)
  const { task } = await loadPdfForView(
    api,
    () => path,
    undefined,
    () => fail(new StaleSourceError()),
  )
  const close = (): void => void task.destroy().catch(() => undefined)
  try {
    return { doc: await Promise.race([task.promise, replaced]), replaced, close }
  } catch (error) {
    close()
    throw error
  }
}
