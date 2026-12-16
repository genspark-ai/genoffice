/**
 * node:crypto for the browser: the hashes and random values the engines use
 * (content hashes, GUIDs), synchronous as in Node.
 */
import { Buffer } from 'buffer'
import { md5, sha1 } from '@noble/hashes/legacy.js'
import { sha256, sha384, sha512 } from '@noble/hashes/sha2.js'

const ALGORITHMS = { md5, sha1, sha256, sha384, sha512 } as const
type Algorithm = keyof typeof ALGORITHMS

class Hash {
  private readonly hash
  constructor(algorithm: string) {
    const fn = ALGORITHMS[algorithm.toLowerCase().replace('-', '') as Algorithm]
    if (!fn) throw new Error(`hash ${algorithm} is not available in the browser`)
    this.hash = fn.create()
  }
  update(data: Uint8Array | ArrayBuffer | string, encoding?: BufferEncoding): this {
    const bytes =
      typeof data === 'string'
        ? Buffer.from(data, encoding ?? 'utf8')
        : data instanceof Uint8Array
          ? data
          : new Uint8Array(data)
    this.hash.update(bytes)
    return this
  }
  digest(): Buffer
  digest(encoding: BufferEncoding): string
  digest(encoding?: BufferEncoding): Buffer | string {
    const out = Buffer.from(this.hash.digest())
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
