/**
 * node:crypto for the browser: the hashes and random values the engines use
 * (content hashes, GUIDs), synchronous as in Node.
 *
 * A hash whose first update brings CORE_FROM bytes or more (a whole package,
 * a font) runs on the wasm hashes of packages/core-wasm (RustCrypto), the
 * rest on @noble/hashes: measured in Chromium, wasm hashes 1.5-4x faster,
 * but making its instance costs about what noble spends on 16-32 KB, so
 * small inputs (paths, names) stay on noble.
 */
import { Buffer } from 'buffer'
import { md5, sha1 } from '@noble/hashes/legacy.js'
import { sha256, sha384, sha512 } from '@noble/hashes/sha2.js'
import { CoreHash } from '../../../core-wasm/src/hash'

const ALGORITHMS = { md5, sha1, sha256, sha384, sha512 } as const
type Algorithm = keyof typeof ALGORITHMS

/** a hash whose first update brings this many bytes runs on wasm */
const CORE_FROM = 32 * 1024

interface Engine {
  update(bytes: Uint8Array): void
  digest(): Uint8Array
}

class Hash {
  private readonly algorithm: Algorithm
  /** chosen by the first update: noble unless that update is large */
  private engine: Engine | null = null
  private finalized = false

  constructor(algorithm: string) {
    const name = algorithm.toLowerCase().replace('-', '') as Algorithm
    if (!Object.hasOwn(ALGORITHMS, name)) {
      throw new Error(`hash ${algorithm} is not available in the browser`)
    }
    this.algorithm = name
  }

  private open(size: number): Engine {
    if (this.finalized) {
      const error = new Error('Digest already called') as Error & { code?: string }
      error.code = 'ERR_CRYPTO_HASH_FINALIZED'
      throw error
    }
    this.engine ??=
      size >= CORE_FROM ? new CoreHash(this.algorithm) : ALGORITHMS[this.algorithm].create()
    return this.engine
  }

  update(data: Uint8Array | ArrayBuffer | string, encoding?: BufferEncoding): this {
    const bytes =
      typeof data === 'string'
        ? Buffer.from(data, encoding ?? 'utf8')
        : data instanceof Uint8Array
          ? data
          : new Uint8Array(data)
    this.open(bytes.length).update(bytes)
    return this
  }

  digest(): Buffer
  digest(encoding: BufferEncoding): string
  digest(encoding?: BufferEncoding): Buffer | string {
    const raw = this.open(0).digest()
    this.finalized = true
    const out = Buffer.from(raw.buffer, raw.byteOffset, raw.byteLength)
    return encoding ? out.toString(encoding) : out
  }
}

export function createHash(algorithm: string): Hash {
  return new Hash(algorithm)
}

export function randomUUID(): string {
  return globalThis.crypto.randomUUID()
}

export function randomBytes(size: number): Buffer {
  const out = new Uint8Array(size)
  for (let i = 0; i < size; i += 65536)
    globalThis.crypto.getRandomValues(out.subarray(i, i + 65536))
  return Buffer.from(out)
}

export function randomInt(min: number, max?: number): number {
  const [lo, hi] = max === undefined ? [0, min] : [min, max]
  return (
    lo +
    Math.floor((globalThis.crypto.getRandomValues(new Uint32Array(1))[0] / 2 ** 32) * (hi - lo))
  )
}

export const webcrypto = globalThis.crypto

export default { createHash, randomUUID, randomBytes, randomInt, webcrypto }
