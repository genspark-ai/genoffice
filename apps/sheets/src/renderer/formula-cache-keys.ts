/**
 * Two formulas never get each other's result.
 *
 * The engine keeps parsed formulas and the cells of ranges in caches. Of a key with more than 64
 * characters, it only took a 32-bit hash. The id of an opened file has 69, so that was every key
 * in some of the caches. When two keys had the same hash, one formula was calculated as the other
 * one, or with its cells. And when rows were moved, its text became the one of the other.
 */
import { FORMULA_REF_TO_ARRAY_CACHE } from '@univerjs/engine-formula'

export function installFullCacheKeys(): { dispose(): void } {
  // All caches of the engine have this class.
  const cache = Object.getPrototypeOf(FORMULA_REF_TO_ARRAY_CACHE) as { _hash(key: string): string }
  const { _hash } = cache
  cache._hash = (key) => key
  return {
    dispose() {
      cache._hash = _hash
    },
  }
}
