// Reads the pinned official draw.io source archive. draw.io publishes a
// tarball from the Git tag; it is a plain gzipped tar, so node:zlib is enough.
import crypto from 'node:crypto'
import fs from 'node:fs'
import path from 'node:path'
import { fileURLToPath } from 'node:url'
import zlib from 'node:zlib'

const MANIFEST_FILE = path.join(
  path.dirname(fileURLToPath(import.meta.url)),
  '..',
  'drawio-source.json',
)

export function readSourceManifest() {
  return JSON.parse(fs.readFileSync(MANIFEST_FILE, 'utf8'))
}

export function sha256(buffer) {
  return crypto.createHash('sha256').update(buffer).digest('hex')
}

export function sha512(buffer) {
  return crypto.createHash('sha512').update(buffer).digest('hex')
}

/** Minimal reader for the gzipped tar archive of the draw.io repository. */
export function* readTarEntries(gzipped) {
  const buffer = zlib.gunzipSync(gzipped)
  let offset = 0
  while (offset + 512 <= buffer.length) {
    const header = buffer.subarray(offset, offset + 512)
    if (header.every((byte) => byte === 0)) break
    const name = header.toString('utf8', 0, 100).replace(/\0.*$/s, '')
    const prefix = header.toString('utf8', 345, 500).replace(/\0.*$/s, '')
    const size = Number.parseInt(header.toString('utf8', 124, 136).replace(/\0.*$/s, '').trim(), 8)
    const type = header[156]
    const start = offset + 512
    const fullName = prefix ? `${prefix}/${name}` : name
    const data = buffer.subarray(start, start + size)
    if ((type === 0 || type === 48 || type === undefined) && !fullName.endsWith('/')) {
      yield { name: fullName, data }
    }
    offset = start + Math.ceil(size / 512) * 512
  }
}
