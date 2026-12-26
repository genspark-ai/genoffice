import { createHash } from 'node:crypto'
import { createReadStream } from 'node:fs'
import { open, stat } from 'node:fs/promises'
import { protocol } from 'electron'
import { DOCX_MEDIA_SCHEME_PRIVILEGE } from '@genoffice/electron-utils'
import { takeHandoff } from './byte-handoff'
import { readVersion, status as versionStatus } from '@genoffice/doc-versioning'
import {
  LAZY_MEDIA_SCHEME,
  isLazyMediaPart,
  parseLazyMediaUrl,
  readMediaPartBounded,
} from '@genoffice/docx-engine/lazy-media'
import {
  bufferSource,
  lazyMediaHashesIn,
  materializeDocx,
  openZipFile,
  readZipEntries,
  slimDocx,
  type ZipEntry,
  type ZipFile,
} from '@genoffice/docx-engine/zip-splice'

/** documents carrying at least this much browser-decodable media open lazily:
 *  below it the pictures ride along as data URLs (a copy in the model, the DOM
 *  and the undo history each) — cheap enough for a screenshot or two, not for
 *  a photo-heavy report */
const LAZY_MEDIA_MIN_BYTES = 1024 * 1024

interface Source {
  path: string
  owners: Set<number>
  table?: { size: number; mtimeMs: number; entries: Map<string, ZipEntry> }
  /** the plain document once the file on disk is encrypted and cannot be served */
  bytes?: Buffer
  /** entry table parsed from exactly `bytes` (identity-checked, never the file's) */
  memTable?: { bytes: Buffer; entries: Map<string, ZipEntry> }
}

/** original-file sha256 → where its media lives */
const sources = new Map<string, Source>()

const MIME: Record<string, string> = {
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  gif: 'image/gif',
  bmp: 'image/bmp',
  webp: 'image/webp',
  svg: 'image/svg+xml',
}

function sha256File(path: string): Promise<string> {
  return new Promise((resolve, reject) => {
    const hash = createHash('sha256')
    createReadStream(path)
      .on('error', reject)
      .on('data', (chunk) => hash.update(chunk))
      .on('end', () => resolve(hash.digest('hex')))
  })
}

function registerSource(hash: string, path: string, wcId: number): void {
  const source = sources.get(hash)
  if (source) {
    if (source.path !== path) source.table = undefined
    source.path = path
    source.owners.add(wcId)
  } else {
    sources.set(hash, { path, owners: new Set([wcId]) })
  }
}

/**
 * The document with its pictures replaced by placeholders, or null when the
 * file should be read whole (small media, encrypted container, odd zip).
 */
export async function openLazyDocx(
  filePath: string,
  wcId: number,
): Promise<{ bytes: Buffer; hash: string } | null> {
  let zip: ZipFile
  try {
    zip = await openZipFile(filePath)
  } catch {
    return null
  }
  try {
    let media = 0
    for (const e of zip.entries.values()) if (isLazyMediaPart(e.name)) media += e.usize
    if (media < LAZY_MEDIA_MIN_BYTES) return null
    const hash = await sha256File(filePath)
    const slim = await slimDocx(zip, hash, LAZY_MEDIA_MIN_BYTES)
    if (!slim) return null
    registerSource(hash, filePath, wcId)
    return { bytes: slim.bytes, hash }
  } catch {
    return null
  } finally {
    await zip.close()
  }
}

/** a recovery copy names the hash its placeholders were cut under; the
 *  on-disk file still holds those parts by name */
export async function adoptLazyMediaHashes(
  bytes: Buffer,
  filePath: string,
  wcId: number,
): Promise<void> {
  try {
    for (const hash of await lazyMediaHashesIn(bytes)) registerSource(hash, filePath, wcId)
  } catch {
    /* not a plain zip: nothing lazy in it */
  }
}

/** the file behind these pictures moved on disk: keep serving them from the new path */
export function moveLazyMediaSource(oldPath: string, newPath: string): void {
  for (const source of sources.values()) {
    if (source.path !== oldPath) continue
    source.path = newPath
    source.table = undefined
  }
}

export function forgetLazyMediaOwner(wcId: number): void {
  for (const [hash, source] of sources) {
    source.owners.delete(wcId)
    if (source.owners.size === 0) sources.delete(hash)
  }
}

async function entriesOf(source: Source): Promise<Map<string, ZipEntry> | null> {
  const st = await stat(source.path).catch(() => null)
  if (!st) return null
  if (source.table && source.table.size === st.size && source.table.mtimeMs === st.mtimeMs) {
    return source.table.entries
  }
  const zip = await openZipFile(source.path)
  try {
    // an encrypted save may have switched the source to memory meanwhile
    if (!source.bytes) source.table = { size: st.size, mtimeMs: st.mtimeMs, entries: zip.entries }
    return zip.entries
  } finally {
    await zip.close()
  }
}

async function readRange(path: string, offset: number, length: number): Promise<Buffer> {
  const fh = await open(path, 'r')
  try {
    const buf = Buffer.alloc(length)
    let done = 0
    while (done < length) {
      const { bytesRead } = await fh.read(buf, done, length - done, offset + done)
      if (bytesRead === 0) throw new Error('lazy media: source file truncated')
      done += bytesRead
    }
    return buf
  } finally {
    await fh.close()
  }
}

async function sourceZip(hash: string): Promise<ZipFile | null> {
  const source = sources.get(hash)
  if (source?.bytes) {
    const bytes = source.bytes
    const src = bufferSource(bytes)
    let mem = source.memTable
    if (!mem || mem.bytes !== bytes) {
      const entries = new Map<string, ZipEntry>()
      for (const e of await readZipEntries(src)) entries.set(e.name, e)
      source.memTable = mem = { bytes, entries }
    }
    return { ...src, entries: mem.entries, close: async () => {} }
  }
  let entries: Map<string, ZipEntry> | null = null
  if (source) {
    try {
      entries = await entriesOf(source)
    } catch {
      // a locked or corrupt source file must read as "unavailable", not
      // throw: callers' fallback (the version store HEAD, see
      // headBlobZip) can still serve the media. Without this catch a
      // transient Defender/second-instance lock aborted the whole
      // materialize instead of falling back.
      entries = null
    }
  }
  if (!source || !entries) return null
  return {
    size: (await stat(source.path)).size,
    entries,
    read: (offset, length) => {
      // the file's offsets mean nothing once the source moved to memory
      if (source.bytes) throw new Error('lazy media source replaced during read')
      return readRange(source.path, offset, length)
    },
    close: async () => {},
  }
}

/** saved bytes with lazy placeholders swapped back for the original media,
 *  plus the hashes those placeholders named.
 *
 *  `headFallback` (optional) lets materializeDocx serve placeholders from
 *  the version store's HEAD blob when the on-disk source is unavailable or
 *  lacks the part name (deleted/locked file, media renamed between versions,
 *  dangling placeholders from older artifacts). The HEAD blob is an
 *  independent copy of the document's latest media — post-F1 commits are
 *  materialized, so it usually holds real bytes where the disk file does
 *  not. Telemetry: every fallback serve is logged (D-effectiveness metric). */
export async function materializeLazyDocx(
  bytes: Buffer,
  opts?: { headFallback?: { userDataDir: string; docPath: string } },
): Promise<{ bytes: Buffer; hashes: Set<string> }> {
  const hashes = await lazyMediaHashesIn(bytes).catch(() => new Set<string>())
  if (hashes.size === 0) return { bytes, hashes }
  const opened = new Map<string, Promise<ZipFile | null>>()
  const headFallback = opts?.headFallback
  const full = await materializeDocx(
    bytes,
    (hash) => {
      let zip = opened.get(hash)
      if (!zip) opened.set(hash, (zip = sourceZip(hash)))
      return zip
    },
    headFallback
      ? {
          fallbackSourceFor: async (hash) => {
            const zip = await headBlobZip(headFallback.userDataDir, headFallback.docPath)
            if (zip) {
              console.warn(
                `[lazy-media] placeholder ${hash.slice(0, 8)}… served from the version store HEAD (disk source unavailable or part missing)`,
              )
            }
            return zip
          },
        }
      : undefined,
  )
  return { bytes: full, hashes }
}

/** The version store's HEAD blob as a media source, cached per docPath
 *  (invalidated by HEAD oid) and LRU-capped. HEAD is read through the
 *  versioning package, so it works even when the document file itself is
 *  gone — the store is the independent copy. */
const HEAD_CACHE_MAX = 8
const headCache = new Map<string, { oid: string; zip: ZipFile | null }>()

async function headBlobZip(userDataDir: string, docPath: string): Promise<ZipFile | null> {
  try {
    const st = await versionStatus({ userDataDir, docPath })
    if (!st.hasHead || !st.headOid) return null
    const cached = headCache.get(docPath)
    if (cached && cached.oid === st.headOid) return cached.zip
    const bytes = await readVersion({ userDataDir, docPath, oid: st.headOid })
    let zip: ZipFile | null = null
    if (bytes) {
      const src = bufferSource(Buffer.from(bytes))
      const entries = new Map<string, ZipEntry>()
      for (const e of await readZipEntries(src)) entries.set(e.name, e)
      zip = {
        size: bytes.byteLength,
        entries,
        read: (offset, length) => src.read(offset, length),
        close: async () => {},
      }
    }
    headCache.set(docPath, { oid: st.headOid, zip })
    while (headCache.size > HEAD_CACHE_MAX) {
      const oldest = headCache.keys().next().value
      if (oldest === undefined) break
      headCache.delete(oldest)
    }
    return zip
  } catch {
    return null
  }
}

/** after a save landed a full copy at `filePath`, serve those hashes from it;
 *  an encrypted save passes the plain bytes instead, since the file cannot be read by range */
export function pointLazyMediaAt(
  hashes: Set<string>,
  filePath: string,
  wcId: number,
  plain?: Buffer,
): void {
  for (const hash of hashes) {
    registerSource(hash, filePath, wcId)
    const source = sources.get(hash)
    if (source) {
      source.bytes = plain
      source.table = undefined
      source.memTable = undefined
    }
  }
}

/** the picture behind a lazy URL, or null when it is not served (any more) */
export async function readLazyMedia(url: string): Promise<{ body: Buffer; mime: string } | null> {
  const ref = parseLazyMediaUrl(url)
  if (!ref || !isLazyMediaPart(ref.partPath)) return null
  const zip = await sourceZip(ref.hash)
  const entry = zip?.entries.get(ref.partPath)
  if (!zip || !entry) return null
  // Bounded serve: the lazy path skips the bulk open's metered-inflate gate,
  // so a forged size header must not turn the inflate into the memory
  // primitive (see readMediaPartBounded; null → 404 below).
  const body = await readMediaPartBounded(entry, (offset, length) => zip.read(offset, length))
  if (!body) return null
  const ext = ref.partPath.split('.').pop()?.toLowerCase() ?? ''
  return {
    body: Buffer.from(body),
    mime: MIME[ext] ?? 'application/octet-stream',
  }
}

export function registerLazyMediaProtocol(): void {
  if (DOCX_MEDIA_SCHEME_PRIVILEGE.scheme !== LAZY_MEDIA_SCHEME) {
    throw new Error('lazy media scheme privilege registered under another name')
  }
  if (protocol.isProtocolHandled(LAZY_MEDIA_SCHEME)) return
  protocol.handle(LAZY_MEDIA_SCHEME, async (request) => {
    const handed = takeHandoff(request.url)
    if (handed) {
      return new Response(new Uint8Array(handed), {
        headers: {
          'Content-Type': 'application/octet-stream',
          'Content-Length': String(handed.byteLength),
          'Access-Control-Allow-Origin': '*',
        },
      })
    }
    const media = await readLazyMedia(request.url)
    if (!media) return new Response(null, { status: 404 })
    // readable by the renderer's fetch: Reduce File Size resamples these bytes
    return new Response(new Uint8Array(media.body), {
      headers: { 'Content-Type': media.mime, 'Access-Control-Allow-Origin': '*' },
    })
  })
}
