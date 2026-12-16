/**
 * node:zlib for the browser: the synchronous calls the engines make, on fflate.
 * Results are Buffers, as Node returns them.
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

type Input = Uint8Array | ArrayBuffer | string
interface Options {
  level?: number
  /** as in Node: inflating past this many bytes throws instead of allocating */
  maxOutputLength?: number
}

/** Node's default cap is the largest Buffer; keep the browser under what a tab can hold */
const DEFAULT_MAX_OUTPUT = 1024 * 1024 * 1024

type Decompressor = new (cb?: (data: Uint8Array, final: boolean) => void) => {
  push(chunk: Uint8Array, final?: boolean): void
}

/**
 * Inflate in chunks so a decompression bomb throws once it passes the cap,
 * before the whole output is allocated (fflate's one-shot calls have no cap).
 */
function inflateCapped(Kind: Decompressor, data: Uint8Array, options?: Options): Uint8Array {
  const max = options?.maxOutputLength ?? DEFAULT_MAX_OUTPUT
  const chunks: Uint8Array[] = []
  let total = 0
  const stream = new Kind((chunk) => {
    total += chunk.length
    if (total > max) {
      const error = new RangeError(`Cannot create a Buffer larger than ${max} bytes`)
      ;(error as RangeError & { code?: string }).code = 'ERR_BUFFER_TOO_LARGE'
      throw error
    }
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

function bytes(input: Input): Uint8Array {
  if (typeof input === 'string') return new TextEncoder().encode(input)
  return input instanceof Uint8Array ? input : new Uint8Array(input)
}

const level = (options?: Options) =>
  (options?.level === undefined || options.level < 0 ? 6 : Math.min(9, options.level)) as
    0 | 1 | 2 | 3 | 4 | 5 | 6 | 7 | 8 | 9

const out = (data: Uint8Array) => Buffer.from(data.buffer, data.byteOffset, data.byteLength)

export const inflateSync = (input: Input, options?: Options) =>
  out(inflateCapped(Unzlib, bytes(input), options))
export const inflateRawSync = (input: Input, options?: Options) =>
  out(inflateCapped(Inflate, bytes(input), options))
export const deflateSync = (input: Input, options?: Options) =>
  out(zlibSync(bytes(input), { level: level(options) }))
export const deflateRawSync = (input: Input, options?: Options) =>
  out(rawDeflate(bytes(input), { level: level(options) }))
export const gzipSync = (input: Input, options?: Options) =>
  out(fflateGzip(bytes(input), { level: level(options) }))
export const gunzipSync = (input: Input, options?: Options) =>
  out(inflateCapped(Gunzip, bytes(input), options))
export const unzipSync = (input: Input, options?: Options) => {
  const data = bytes(input)
  return data[0] === 0x1f && data[1] === 0x8b
    ? gunzipSync(data, options)
    : inflateSync(data, options)
}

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
