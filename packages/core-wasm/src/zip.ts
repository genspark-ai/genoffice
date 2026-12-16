/// <reference lib="dom" />
/**
 * The wasm core of @genoffice/zip-gate: the central-directory reader and the
 * metered inflate (packages/core-wasm/rust/src/zip.rs). Refusals come back
 * as codes and are worded here, in the gate's own words.
 */
import { AnswerReader, CoreInstance, lazyModule } from './runtime'
import { ZIP_WASM } from './zip-wasm.generated'

interface ZipExports {
  memory: WebAssembly.Memory
  alloc(len: number): number
  result_ptr(): number
  result_len(): number
  zip_check(ptr: number, len: number, maxParts: number, maxPart: number, maxTotal: number): number
  zip_open(ptr: number, len: number, maxParts: number, maxPart: number, maxTotal: number): number
  zip_part(index: number): number
  inflate_raw_cap(ptr: number, len: number, cap: number): number
}

export interface CoreZipLimits {
  maxParts: number
  maxPartBytes: number
  maxTotalBytes: number
}

const zipModule = lazyModule(ZIP_WASM)

const utf8 = new TextDecoder('utf-8')

/** UTF-8 with the high bytes preserved, matching what JSZip does with names. */
function latin1(bytes: Uint8Array): string {
  let out = ''
  for (const byte of bytes) out += String.fromCharCode(byte)
  return out
}

/** The gate's message for a refusal answer. */
function refusal(answer: Uint8Array): Error {
  const r = new AnswerReader(answer)
  const code = r.u32()
  const name = latin1(r.bytesField())
  const detail = utf8.decode(r.bytesField())
  const values: number[] = []
  for (let n = r.u32(); n > 0; n--) values.push(r.f64())
  const [a, b, c] = values
  switch (code) {
    case 1:
      return new Error('zip: end of central directory not found')
    case 2:
      return new Error('zip: zip64 archives are not supported')
    case 3:
      return new Error('zip: corrupt central directory')
    case 4:
      return new Error('zip: archive has no entries')
    case 5:
      return new Error('zip: encrypted entries are not supported')
    case 6:
      return new Error(`zip: corrupt local header for ${name}`)
    case 7:
      return new Error(
        `zip: entry ${name} declares ${a} bytes at ${b}, outside the ${c}-byte archive`,
      )
    case 8:
      return new Error(`zip rejected: ${a} parts exceeds the ${b} limit`)
    case 9:
      return new Error(`zip rejected: part ${name} declares ${a} uncompressed bytes (limit ${b})`)
    case 10:
      return new Error(`zip rejected: total uncompressed size ${a} exceeds the ${b} limit`)
    case 11:
      return new Error(`zip: unsupported compression method ${a} for ${name}`)
    case 12:
      return new Error(
        `zip rejected: part ${name} declares ${a} uncompressed bytes but inflates past that`,
      )
    case 13:
      return new Error(`zip rejected: part ${name} cannot be inflated: ${detail}`)
    default:
      return new Error('zip rejected: the archive cannot be read')
  }
}

/** A trap (the instance ran out of memory) is a refusal too. */
function guarded<T>(run: () => T): T {
  try {
    return run()
  } catch (err) {
    if (err instanceof WebAssembly.RuntimeError || err instanceof RangeError) {
      throw new Error(`zip rejected: the archive cannot be inflated: ${err.message}`, {
        cause: err,
      })
    }
    throw err
  }
}

/** Inflates every part, keeping nothing; throws the gate's refusal. */
export function zipCheck(bytes: Uint8Array, limits: CoreZipLimits): void {
  guarded(() => {
    const core = new CoreInstance<ZipExports>(zipModule())
    const [ptr, len] = core.put(bytes)
    const status = core.exports.zip_check(
      ptr,
      len,
      limits.maxParts,
      limits.maxPartBytes,
      limits.maxTotalBytes,
    )
    if (status !== 0) throw refusal(core.answer())
  })
}

/**
 * Every part, in directory order, keyed by its UTF-8 path (directories left
 * out; a repeated path keeps its last part); throws the gate's refusal.
 */
export function zipInflate(bytes: Uint8Array, limits: CoreZipLimits): Map<string, Uint8Array> {
  return guarded(() => {
    const core = new CoreInstance<ZipExports>(zipModule())
    const [ptr, len] = core.put(bytes)
    const status = core.exports.zip_open(
      ptr,
      len,
      limits.maxParts,
      limits.maxPartBytes,
      limits.maxTotalBytes,
    )
    if (status !== 0) throw refusal(core.answer())
    const listing = new AnswerReader(core.answer())
    const names: string[] = []
    for (let n = listing.u32(); n > 0; n--) names.push(utf8.decode(listing.bytesField()))
    const out = new Map<string, Uint8Array>()
    names.forEach((name, index) => {
      if (core.exports.zip_part(index) !== 0) throw refusal(core.answer())
      out.set(name, core.answer())
    })
    return out
  })
}

/** One deflate-raw stream, or null past `maxBytes`, corrupt, or on any failure. */
export function inflateRawCap(raw: Uint8Array, maxBytes: number): Uint8Array | null {
  try {
    const core = new CoreInstance<ZipExports>(zipModule())
    const [ptr, len] = core.put(raw)
    return core.exports.inflate_raw_cap(ptr, len, maxBytes) === 0 ? core.answer() : null
  } catch {
    return null
  }
}
