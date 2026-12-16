/**
 * node:zlib for the browser: the synchronous calls the engines make. Results
 * are Buffers, as Node returns them.
 *
 * Inflating runs in wasm (packages/core-wasm: zlib-rs, driven the way Node
 * drives zlib), which is faster at every size and fails with Node's errors
 * (message, `code`, `errno`). It is stricter than this shim's fflate inflate
 * was (it checks adler32 and gzip trailers, and refuses junk after a gzip
 * member and empty raw input, as Node does), so when it refuses a stream the
 * fflate path runs as before: whatever the shim returned then, it returns
 * now, and only a stream both refuse throws, with Node's error. Deflating
 * stays on fflate and crc32 on a table loop: measured in Chromium, wasm was
 * slower for the small inputs these get (deflate) or no faster (crc32).
 */
import { Buffer } from 'buffer'
import {
  deflateSync as rawDeflate,
  Gunzip,
  gzipSync as fflateGzip,
  Inflate,
  Unzlib,
  zlibSync,
} from 'fflate'
import { coreInflate, ZlibMode } from '../../../core-wasm/src/nodezlib'

type Input = Uint8Array | ArrayBuffer | string
interface Options {
  level?: number
  /** as in Node: inflating past this many bytes throws instead of allocating */
  maxOutputLength?: number
}

/** Node's default cap is the largest Buffer; keep the browser under what a tab can hold */
const DEFAULT_MAX_OUTPUT = 1024 * 1024 * 1024

/** zlib's return codes, by number, as Node names them in `error.code` */
const ZLIB_CODES: Record<number, string> = {
  0: 'Z_OK',
  1: 'Z_STREAM_END',
  2: 'Z_NEED_DICT',
  [-1]: 'Z_ERRNO',
  [-2]: 'Z_STREAM_ERROR',
  [-3]: 'Z_DATA_ERROR',
  [-4]: 'Z_MEM_ERROR',
  [-5]: 'Z_BUF_ERROR',
  [-6]: 'Z_VERSION_ERROR',
}

type NodeError = Error & { errno?: number; code?: string }

function nodeError(message: string, errno: number, code: string): NodeError {
  const error: NodeError = new Error(message)
  error.errno = errno
  error.code = code
  return error
}

function tooLarge(max: number): RangeError {
  const error = new RangeError(`Cannot create a Buffer larger than ${max} bytes`)
  ;(error as RangeError & { code?: string }).code = 'ERR_BUFFER_TOO_LARGE'
  return error
}

/** A trap (the instance could not grow its memory) is what zlib calls Z_MEM_ERROR. */
function memoryError(err: unknown): NodeError {
  const error = nodeError('Zlib error', -4, 'Z_MEM_ERROR')
  error.cause = err
  return error
}

function bytes(input: Input): Uint8Array {
  if (typeof input === 'string') return new TextEncoder().encode(input)
  return input instanceof Uint8Array ? input : new Uint8Array(input)
}

const level = (options?: Options) =>
  (options?.level === undefined || options.level < 0 ? 6 : Math.min(9, options.level)) as
    0 | 1 | 2 | 3 | 4 | 5 | 6 | 7 | 8 | 9

const out = (data: Uint8Array) => Buffer.from(data.buffer, data.byteOffset, data.byteLength)

type Decompressor = new (cb?: (data: Uint8Array, final: boolean) => void) => {
  push(chunk: Uint8Array, final?: boolean): void
}

/**
 * The fflate inflate this shim ran before the wasm one, unchanged: in chunks,
 * so a decompression bomb throws once it passes the cap.
 */
function inflateCapped(Kind: Decompressor, data: Uint8Array, options?: Options): Uint8Array {
  const max = options?.maxOutputLength ?? DEFAULT_MAX_OUTPUT
  const chunks: Uint8Array[] = []
  let total = 0
  const stream = new Kind((chunk) => {
    total += chunk.length
    if (total > max) throw tooLarge(max)
    chunks.push(chunk)
  })
  const STEP = 64 * 1024
  for (let at = 0; at < data.length; at += STEP) {
    const end = Math.min(data.length, at + STEP)
    stream.push(data.subarray(at, end), end === data.length)
  }
  if (data.length === 0) stream.push(data, true)
  const result = new Uint8Array(total)
  let offset = 0
  for (const chunk of chunks) {
    result.set(chunk, offset)
    offset += chunk.length
  }
  return result
}

/** what the fflate shim answered for `data` in `mode`, or null where it threw */
function lenient(mode: ZlibMode, data: Uint8Array, options?: Options): Uint8Array | null {
  try {
    if (mode === ZlibMode.InflateRaw) return inflateCapped(Inflate, data, options)
    if (mode === ZlibMode.Gunzip) return inflateCapped(Gunzip, data, options)
    if (mode === ZlibMode.Unzip && data[0] === 0x1f && data[1] === 0x8b) {
      return inflateCapped(Gunzip, data, options)
    }
    return inflateCapped(Unzlib, data, options)
  } catch {
    return null
  }
}

function inflateAs(mode: ZlibMode, input: Input, options?: Options): Buffer {
  const max = options?.maxOutputLength ?? DEFAULT_MAX_OUTPUT
  const data = bytes(input)
  let error: Error
  try {
    const result = coreInflate(data, mode, max)
    if (result.ok) return out(result.bytes)
    // past the cap: the fflate path would have passed it too
    if (result.tooLarge) throw tooLarge(max)
    error = nodeError(result.message, result.errno, ZLIB_CODES[result.errno] ?? 'Z_UNKNOWN')
  } catch (err) {
    if (!(err instanceof WebAssembly.RuntimeError)) throw err
    error = memoryError(err)
  }
  const fallback = lenient(mode, data, options)
  if (fallback) return out(fallback)
  throw error
}

export const inflateSync = (input: Input, options?: Options) =>
  inflateAs(ZlibMode.Inflate, input, options)
export const inflateRawSync = (input: Input, options?: Options) =>
  inflateAs(ZlibMode.InflateRaw, input, options)
export const gunzipSync = (input: Input, options?: Options) =>
  inflateAs(ZlibMode.Gunzip, input, options)
export const unzipSync = (input: Input, options?: Options) =>
  inflateAs(ZlibMode.Unzip, input, options)

export const deflateSync = (input: Input, options?: Options) =>
  out(zlibSync(bytes(input), { level: level(options) }))
export const deflateRawSync = (input: Input, options?: Options) =>
  out(rawDeflate(bytes(input), { level: level(options) }))
export const gzipSync = (input: Input, options?: Options) =>
  out(fflateGzip(bytes(input), { level: level(options) }))

export function brotliDecompressSync(): never {
  throw new Error('brotli is not available in the browser')
}

const CRC_TABLE = (() => {
  const table = new Uint32Array(256)
  for (let n = 0; n < 256; n++) {
    let c = n
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1
    table[n] = c >>> 0
  }
  return table
})()

export function crc32(input: Input, initial = 0): number {
  const data = bytes(input)
  let crc = (initial ^ 0xffffffff) >>> 0
  for (let i = 0; i < data.length; i++) crc = CRC_TABLE[(crc ^ data[i]) & 0xff] ^ (crc >>> 8)
  return (crc ^ 0xffffffff) >>> 0
}

export const constants = { Z_BEST_COMPRESSION: 9, Z_DEFAULT_COMPRESSION: -1, Z_NO_COMPRESSION: 0 }

export default {
  inflateSync,
  inflateRawSync,
  deflateSync,
  deflateRawSync,
  gzipSync,
  gunzipSync,
  unzipSync,
  brotliDecompressSync,
  crc32,
  constants,
}
