import { open, rm } from 'node:fs/promises'
import { setTimeout as delay } from 'node:timers/promises'
import { atomicWriteFile } from './atomic-write'

// The PDF editor uses the same 8 MiB IPC ceiling for large files on Windows.
const CHUNK_BYTES = 8 * 1024 * 1024
const pendingDeletes = new Set<string>()

/** The grant is already revoked. Keep failed deletes available for the next
 * cleanup, using the atomic writer's retry schedule for transient Windows locks. */
export async function removeTempPdf(path: string) {
  for (let attempt = 0; ; attempt++) {
    try {
      await rm(path, { force: true })
      pendingDeletes.delete(path)
      return
    } catch (error) {
      const code = (error as NodeJS.ErrnoException).code ?? ''
      if (!['EPERM', 'EACCES', 'EBUSY'].includes(code) || attempt === 4) {
        pendingDeletes.add(path)
        throw error
      }
      await delay(50 * 2 ** attempt)
    }
  }
}

export function cleanUpTempPdfs(paths?: ReadonlySet<string>) {
  for (const path of new Set([...pendingDeletes, ...(paths ?? [])])) {
    void removeTempPdf(path).catch((error) =>
      console.warn('[docs] Failed to remove temp PDF:', path, error),
    )
  }
}

/** Capture the selected target before Chromium prints or pdf-lib merges.
 * Teardown may release a temp during either operation or the disk write. */
export function pdfOutputWriter(
  path: string,
  temps: ReadonlySet<string> | undefined,
  reveal: (path: string) => void,
) {
  const grant = temps?.has(path) ? temps : undefined
  return async (data: Buffer) => {
    if (grant && !grant.has(path)) throw new Error('image-export temp file was released')
    await atomicWriteFile(path, data)
    if (!grant) reveal(path)
    else if (!grant.has(path)) {
      await removeTempPdf(path)
      throw new Error('image-export temp file was released')
    }
  }
}

export async function readExportPdfChunk(
  temps: ReadonlySet<string> | undefined,
  path: unknown,
  offset: unknown,
) {
  if (typeof path !== 'string' || !temps?.has(path))
    throw new Error('not an image-export temp file')
  if (typeof offset !== 'number' || !Number.isSafeInteger(offset) || offset < 0)
    throw new Error('invalid PDF chunk offset')
  const file = await open(path, 'r')
  try {
    const info = await file.stat()
    if (!info.isFile() || offset >= info.size) throw new Error('invalid PDF chunk offset')
    const data = new Uint8Array(Math.min(CHUNK_BYTES, info.size - offset))
    let read = 0
    while (read < data.length) {
      const { bytesRead } = await file.read(data, read, data.length - read, offset + read)
      if (!bytesRead) throw new Error('Temporary PDF changed during the read')
      read += bytesRead
    }
    if (!temps.has(path)) throw new Error('image-export temp file was released')
    return { data, fileSize: info.size }
  } finally {
    await file.close()
  }
}
