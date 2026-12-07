import { open } from 'node:fs/promises'
import { inflateRawSync } from 'node:zlib'

/**
 * Whether the workbook asks every reader to recompute its formula results on
 * open (`<calcPr fullCalcOnLoad="1"/>`).
 *
 * That flag is the file saying its own cached `<v>` values are stale: Excel
 * recalculates before it paints a cell. genoffice writes the flag on every
 * save (xlsx-gateway's calcPr maintenance), so a workbook saved while a
 * dependent cache went unrefreshed reopens here showing the old number, while
 * the same file in Excel shows the recalculated one.
 *
 * Only the zip's central directory and the one workbook part are read: a
 * 100 MB package costs a few KB of I/O, not a second copy in memory. Anything
 * unexpected (zip64 offsets, encryption, a missing or unreadable part) returns
 * undefined, which leaves the caller on its previous behaviour.
 */

const EOCD_SIGNATURE = 0x06054b50
const CENTRAL_SIGNATURE = 0x02014b50
const LOCAL_SIGNATURE = 0x04034b50
const EOCD_MIN_BYTES = 22
const MAX_COMMENT_BYTES = 0xffff
const CENTRAL_DIRECTORY_MAX_BYTES = 4 * 1024 * 1024
const WORKBOOK_PART_MAX_BYTES = 8 * 1024 * 1024
const ZIP64_SENTINEL = 0xffffffff

export interface WorkbookCalcSettings {
  readonly fullCalcOnLoad: boolean
}

async function readAt(
  handle: Awaited<ReturnType<typeof open>>,
  position: number,
  length: number,
): Promise<Buffer> {
  const buffer = Buffer.alloc(length)
  const { bytesRead } = await handle.read(buffer, 0, length, position)
  return buffer.subarray(0, bytesRead)
}

/// The end-of-central-directory record is the last thing in the file, so it
/// sits inside the final 64 KB (the largest a zip comment can be). The comment
/// length must also account for the rest of the file: that rejects a signature
/// that happens to appear inside the comment itself.
function findEndOfCentralDirectory(tail: Buffer): number {
  for (let at = tail.length - EOCD_MIN_BYTES; at >= 0; at--) {
    if (tail.readUInt32LE(at) !== EOCD_SIGNATURE) continue
    if (at + EOCD_MIN_BYTES + tail.readUInt16LE(at + 20) === tail.length) return at
  }
  return -1
}

interface CentralEntry {
  readonly name: string
  readonly method: number
  readonly compressedSize: number
  readonly localOffset: number
}

function centralEntries(directory: Buffer, count: number): CentralEntry[] | undefined {
  const entries: CentralEntry[] = []
  let at = 0
  for (let index = 0; index < count; index++) {
    if (at + 46 > directory.length) return undefined
    if (directory.readUInt32LE(at) !== CENTRAL_SIGNATURE) return undefined
    const nameLength = directory.readUInt16LE(at + 28)
    const extraLength = directory.readUInt16LE(at + 30)
    const commentLength = directory.readUInt16LE(at + 32)
    if (at + 46 + nameLength > directory.length) return undefined
    entries.push({
      name: directory.toString('utf8', at + 46, at + 46 + nameLength),
      method: directory.readUInt16LE(at + 10),
      compressedSize: directory.readUInt32LE(at + 20),
      localOffset: directory.readUInt32LE(at + 42),
    })
    at += 46 + nameLength + extraLength + commentLength
  }
  return entries
}

function isWorkbookPart(name: string): boolean {
  return name === 'xl/workbook.xml'
}

export async function readWorkbookCalcSettings(
  path: string,
): Promise<WorkbookCalcSettings | undefined> {
  const handle = await open(path, 'r').catch(() => undefined)
  if (!handle) return undefined
  try {
    const { size } = await handle.stat()
    const tailLength = Math.min(size, EOCD_MIN_BYTES + MAX_COMMENT_BYTES)
    if (tailLength < EOCD_MIN_BYTES) return undefined
    const tail = await readAt(handle, size - tailLength, tailLength)
    const eocd = findEndOfCentralDirectory(tail)
    if (eocd < 0) return undefined

    const count = tail.readUInt16LE(eocd + 10)
    const directoryOffset = tail.readUInt32LE(eocd + 16)
    if (count === 0 || directoryOffset === ZIP64_SENTINEL || directoryOffset >= size) {
      return undefined
    }
    const directoryLength = Math.min(size - directoryOffset, CENTRAL_DIRECTORY_MAX_BYTES)
    const entries = centralEntries(await readAt(handle, directoryOffset, directoryLength), count)
    if (!entries) return undefined

    // `xl/workbook.xml` is the standard location; a package that puts it
    // elsewhere still gets the check through the name fallback.
    const entry =
      entries.find((candidate) => isWorkbookPart(candidate.name)) ??
      entries.find((candidate) => candidate.name.endsWith('/workbook.xml'))
    if (!entry) return undefined
    if (
      entry.localOffset === ZIP64_SENTINEL ||
      entry.compressedSize === ZIP64_SENTINEL ||
      entry.compressedSize > WORKBOOK_PART_MAX_BYTES
    ) {
      return undefined
    }

    const localHeader = await readAt(handle, entry.localOffset, 30)
    if (localHeader.length < 30 || localHeader.readUInt32LE(0) !== LOCAL_SIGNATURE) return undefined
    const dataOffset =
      entry.localOffset + 30 + localHeader.readUInt16LE(26) + localHeader.readUInt16LE(28)
    if (dataOffset + entry.compressedSize > size) return undefined
    const raw = await readAt(handle, dataOffset, entry.compressedSize)
    const xml =
      entry.method === 0
        ? raw
        : entry.method === 8
          ? inflateRawSync(raw, { maxOutputLength: WORKBOOK_PART_MAX_BYTES })
          : undefined
    if (!xml) return undefined
    return {
      fullCalcOnLoad: /<calcPr\b[^>]*\bfullCalcOnLoad="(?:1|true)"/.test(xml.toString('utf8')),
    }
  } catch {
    return undefined
  } finally {
    await handle.close().catch(() => undefined)
  }
}
