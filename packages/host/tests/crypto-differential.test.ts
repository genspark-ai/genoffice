/**
 * The browser's createHash against Node's, and against the noble-only shim
 * it replaced (reference-crypto.ts, kept verbatim): the same digests on both
 * sides of the size where a hash moves to wasm, fed whole or in pieces, from
 * strings, Buffers, ArrayBuffers and views.
 */
import * as node from 'node:crypto'
import { describe, expect, it } from 'vitest'
import * as shim from '../src/node-shims/crypto'
import * as reference from './reference-crypto'

const ALGORITHMS = ['md5', 'sha1', 'sha256', 'sha384', 'sha512']
const SIZES = [0, 1, 55, 64, 1000, 32 * 1024 - 1, 32 * 1024, 32 * 1024 + 1, 200_000, 3_000_001]

function bytesOf(size: number, seed: number): Buffer {
  const out = Buffer.alloc(size)
  let state = seed
  for (let i = 0; i < size; i++) {
    state = (state * 1103515245 + 12345) >>> 0
    out[i] = state >>> 24
  }
  return out
}

describe('createHash against node:crypto', () => {
  it('digests whole inputs of every size the same', () => {
    for (const algorithm of ALGORITHMS) {
      for (const size of SIZES) {
        const data = bytesOf(size, size + 1)
        const want = node.createHash(algorithm).update(data).digest('hex')
        expect(shim.createHash(algorithm).update(data).digest('hex')).toBe(want)
        expect(reference.createHash(algorithm).update(data).digest('hex')).toBe(want)
      }
    }
  })

  it('digests inputs fed in pieces the same, large first pieces included', () => {
    const data = bytesOf(300_000, 7)
    for (const algorithm of ALGORITHMS) {
      const want = node.createHash(algorithm).update(data).digest('base64')
      for (const cuts of [
        [10, 40_000],
        [40_000, 40_001, 299_999],
        [1, 2, 3, 100_000],
      ]) {
        const hash = shim.createHash(algorithm)
        let at = 0
        for (const cut of [...cuts, data.length]) {
          hash.update(data.subarray(at, cut))
          at = cut
        }
        expect(hash.digest('base64')).toBe(want)
      }
    }
  })

  it('reads strings and ArrayBuffers as Node does, other views as before', () => {
    const text = 'héllo wörld ✓ '.repeat(5000)
    const bytes = Buffer.from(text)
    const padded = new Uint8Array(bytes.length + 6)
    padded.set(bytes, 3)
    for (const algorithm of ALGORITHMS) {
      const want = node.createHash(algorithm).update(text).digest('hex')
      expect(shim.createHash(algorithm).update(text).digest('hex')).toBe(want)
      expect(
        shim
          .createHash(algorithm)
          .update(bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.length))
          .digest('hex'),
      ).toBe(want)
      // a view that is not a Uint8Array is read as the old shim read it (not as Node does)
      const view = new DataView(padded.buffer, 3, bytes.length) as unknown as Uint8Array
      expect(shim.createHash(algorithm).update(view).digest('hex')).toBe(
        reference.createHash(algorithm).update(view).digest('hex'),
      )
      for (const encoding of ['hex', 'base64', 'latin1'] as const) {
        const encoded = bytes.subarray(0, 999).toString(encoding)
        expect(shim.createHash(algorithm).update(encoded, encoding).digest('hex')).toBe(
          node.createHash(algorithm).update(encoded, encoding).digest('hex'),
        )
      }
      expect([...shim.createHash(algorithm).update(text).digest()]).toEqual([
        ...node.createHash(algorithm).update(text).digest(),
      ])
    }
  })

  it('refuses a second digest as Node does, and unknown algorithms', () => {
    for (const size of [10, 100_000]) {
      const hash = shim.createHash('sha256').update(bytesOf(size, 3))
      hash.digest()
      expect(() => hash.digest()).toThrow('Digest already called')
      expect(() => hash.update('more')).toThrow('Digest already called')
    }
    expect(() => shim.createHash('sha3-256')).toThrow('not available in the browser')
    expect(shim.createHash('SHA-256').update('x').digest('hex')).toBe(
      node.createHash('sha256').update('x').digest('hex'),
    )
  })
})
