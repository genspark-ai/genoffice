import type { DocsEditorApi, ImageExportTarget } from '../shared/ipc'

type PdfReader = Pick<DocsEditorApi, 'readExportPdfChunk' | 'takeExportPdf'>

/** Older embedded hosts return base64. Decode directly into the worker's byte
 * buffer: Uint8Array.from(string, map) materializes an element per character. */
function decodePdf(base64: string) {
  const text = /\s/.test(base64) ? base64.replace(/\s/g, '') : base64
  const padding = text.endsWith('==') ? 2 : Number(text.endsWith('='))
  const bytes = new Uint8Array(Math.floor((text.length * 3) / 4) - padding)
  const charsPerChunk = 64 * 1024
  let offset = 0
  for (let start = 0; start < text.length; start += charsPerChunk) {
    const chunk = atob(text.slice(start, start + charsPerChunk))
    for (let i = 0; i < chunk.length; i++) bytes[offset++] = chunk.charCodeAt(i)
  }
  if (offset !== bytes.length) throw new Error('Invalid export PDF encoding')
  return bytes
}

export async function releaseExportPdf(host: PdfReader, target: ImageExportTarget) {
  if (target.chunkedPdf) {
    const result = await host.takeExportPdf(target.pdfPath, true)
    if (!result.ok) throw new Error(result.error ?? 'Could not release export PDF')
  } else {
    // Older hosts take just the path. A canceled job may not have written it yet.
    await host.takeExportPdf(target.pdfPath)
  }
}

/** Consume the authorized temp before rasterization, including failed or
 * canceled PDF production. The Electron result has one full byte buffer and
 * one bounded IPC slice at a time. */
export async function takeImageExportPdf(
  host: PdfReader,
  target: ImageExportTarget,
  produce: () => Promise<boolean>,
) {
  let consumed = false
  try {
    if (!(await produce())) return null
    if (!target.chunkedPdf) {
      consumed = true
      const result = await host.takeExportPdf(target.pdfPath)
      if (!result.ok || !result.base64) throw new Error(result.error ?? 'Export PDF unavailable')
      return decodePdf(result.base64)
    }
    if (!host.readExportPdfChunk) throw new Error('Export PDF reader unavailable')
    let bytes: Uint8Array | undefined
    let offset = 0
    do {
      const { data, fileSize } = await host.readExportPdfChunk(target.pdfPath, offset)
      if (
        !Number.isSafeInteger(fileSize) ||
        fileSize < 1 ||
        (bytes && fileSize !== bytes.length) ||
        !data.length ||
        data.length > fileSize - offset
      )
        throw new Error('Temporary PDF changed during the read')
      bytes ??= new Uint8Array(fileSize)
      bytes.set(data, offset)
      offset += data.length
    } while (offset < bytes.length)
    return bytes
  } catch (error) {
    if (!consumed) {
      consumed = true
      try {
        await releaseExportPdf(host, target)
      } catch (cleanupError) {
        throw new AggregateError(
          [error, cleanupError],
          'Image export and PDF cleanup both failed',
          {
            cause: cleanupError,
          },
        )
      }
    }
    throw error
  } finally {
    if (!consumed) await releaseExportPdf(host, target)
  }
}
