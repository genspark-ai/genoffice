/// <reference lib="dom" />
/**
 * The wasm core of the browser's createHash (packages/core-wasm/rust/src/hash.rs):
 * one instance per hash, fed update by update.
 */
import { CoreInstance, lazyModule } from './runtime'
import { HASH_WASM } from './hash-wasm.generated'

interface HashExports {
  memory: WebAssembly.Memory
  alloc(len: number): number
  result_ptr(): number
  result_len(): number
  hash_init(algorithm: number): number
  hash_update(ptr: number, len: number): number
  hash_digest(): number
}

const hashModule = lazyModule(HASH_WASM)

export const CORE_HASHES = ['md5', 'sha1', 'sha256', 'sha384', 'sha512'] as const
export type CoreHashName = (typeof CORE_HASHES)[number]

/** One running hash. */
export class CoreHash {
  private readonly core = new CoreInstance<HashExports>(hashModule())

  constructor(algorithm: CoreHashName) {
    this.core.exports.hash_init(CORE_HASHES.indexOf(algorithm))
  }

  update(bytes: Uint8Array): void {
    const [ptr, len] = this.core.put(bytes)
    this.core.exports.hash_update(ptr, len)
  }

  digest(): Uint8Array<ArrayBuffer> {
    this.core.exports.hash_digest()
    return this.core.answer()
  }
}
