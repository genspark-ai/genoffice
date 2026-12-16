/**
 * The browser's node:zlib against the fflate shim it replaced
 * (reference-zlib.ts, kept verbatim) and against Node's own zlib, on real
 * streams and on damaged copies of them:
 *
 * - wherever the fflate shim returned data, the shim returns the same bytes
 *   (it skipped checksums and trailers, so some streams Node refuses still
 *   inflate here, as they did);
 * - everywhere else the shim answers as Node does: the same bytes, or the
 *   same error (message, code, errno).
 *
 * The streams: every deflated part of every Office package in the repo, and
 * the same parts wrapped as zlib and gzip by Node.
 */
import { execFileSync } from 'node:child_process'
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import * as node from 'node:zlib'
import { describe, expect, it } from 'vitest'
import * as shim from '../src/node-shims/zlib'
import * as reference from './reference-zlib'

const ROOT = join(fileURLToPath(import.meta.url), '../../../..')
const tracked = execFileSync('git', ['ls-files'], { cwd: ROOT, encoding: 'utf8' }).split('\n')

/** the raw deflate streams and stored bytes of a zip's parts */
function zipParts(bytes: Buffer): Array<{ method: number; raw: Buffer }> {
  let eocd = -1
  for (let i = bytes.length - 22; i >= Math.max(0, bytes.length - 65557); i--) {
    if (bytes.readUInt32LE(i) === 0x06054b50) {
      eocd = i
      break
    }
  }
  if (eocd < 0) return []
  const parts: Array<{ method: number; raw: Buffer }> = []
  let at = bytes.readUInt32LE(eocd + 16)
  for (let n = bytes.readUInt16LE(eocd + 10); n > 0 && at + 46 <= bytes.length; n--) {
    if (bytes.readUInt32LE(at) !== 0x02014b50) break
    const method = bytes.readUInt16LE(at + 10)
    const size = bytes.readUInt32LE(at + 20)
    const local = bytes.readUInt32LE(at + 42)
    at +=
      46 + bytes.readUInt16LE(at + 28) + bytes.readUInt16LE(at + 30) + bytes.readUInt16LE(at + 32)
    if (local + 30 > bytes.length) continue
    const start = local + 30 + bytes.readUInt16LE(local + 26) + bytes.readUInt16LE(local + 28)
    parts.push({ method, raw: bytes.subarray(start, start + size) })
  }
  return parts
}

const packages = tracked.filter((path) => /\.(docx|xlsx|pptx)$/i.test(path))
const deflated: Buffer[] = []
const plain: Buffer[] = []
for (const path of packages) {
  for (const part of zipParts(readFileSync(join(ROOT, path)))) {
    if (part.method !== 8) continue
    deflated.push(part.raw)
    try {
      plain.push(node.inflateRawSync(part.raw))
    } catch {
      // a package that is broken on purpose
    }
  }
}

/** a deterministic generator, so a failure names its case */
function random(seed: number): () => number {
  let state = seed >>> 0 || 1
  return () => {
    state ^= state << 13
    state ^= state >>> 17
    state ^= state << 5
    return (state >>> 0) / 2 ** 32
  }
}

function damaged(bytes: Uint8Array, seed: number): Buffer {
  const next = random(seed)
  const out = Buffer.from(bytes)
  switch (seed % 4) {
    case 0: // flip bits anywhere
      for (let n = 1 + Math.floor(next() * 3); n > 0; n--) {
        const at = Math.floor(next() * out.length)
        out[at] = out[at]! ^ (1 << Math.floor(next() * 8))
      }
      return out
    case 1: // cut it short
      return out.subarray(0, Math.floor(next() * out.length))
    case 2: // bytes after the end
      return Buffer.concat([out, Buffer.from([Math.floor(next() * 4), 0x1f, 0x8b, 8, 0])])
    default: // damage the end (checksums, trailers)
      if (out.length > 0) {
        const at = out.length - 1 - Math.floor(next() * Math.min(out.length, 8))
        out[at] = Math.floor(next() * 256)
      }
      return out
  }
}

type Outcome = { ok: true; bytes: string } | { ok: false; error: string }

function outcome(run: () => Uint8Array): Outcome {
  try {
    const bytes = run()
    return { ok: true, bytes: Buffer.from(bytes).toString('base64') }
  } catch (err) {
    const e = err as Error & { code?: string; errno?: number }
    return { ok: false, error: `${e.constructor.name}|${e.message}|${e.code}|${e.errno}` }
  }
}

type Inflater = 'inflateSync' | 'inflateRawSync' | 'gunzipSync' | 'unzipSync'
const INFLATERS: Inflater[] = ['inflateSync', 'inflateRawSync', 'gunzipSync', 'unzipSync']

/** streams the fflate shim inflated that Node refuses, per inflater (counted, for the report) */
const lenientCases = new Map<string, number>()

/** checks the shim's answer, and returns Node's */
function sameAsNode(
  name: Inflater,
  input: Uint8Array,
  options?: { maxOutputLength: number },
): Outcome {
  const want = outcome(() => node[name](input, options))
  const old = outcome(() => reference[name](input, options))
  const got = outcome(() => shim[name](input, options))
  if (old.ok) {
    expect(got).toEqual(old)
    if (!want.ok) lenientCases.set(name, (lenientCases.get(name) ?? 0) + 1)
  } else {
    expect(got).toEqual(want)
  }
  return want
}

describe('the browser zlib against node:zlib', () => {
  it('has real streams to compare', () => {
    expect(deflated.length).toBeGreaterThan(1000)
  })

  it('inflates real package parts, raw, zlib and gzip, as Node does', () => {
    for (const raw of deflated) {
      for (const name of INFLATERS) sameAsNode(name, raw)
    }
    for (const [i, bytes] of plain.entries()) {
      if (i % 4 !== 0) continue
      const level = i % 10
      sameAsNode('inflateSync', node.deflateSync(bytes, { level }))
      sameAsNode('unzipSync', node.deflateSync(bytes, { level }))
      sameAsNode('gunzipSync', node.gzipSync(bytes, { level }))
      sameAsNode('unzipSync', node.gzipSync(bytes, { level }))
    }
  }, 60_000)

  it('answers damaged streams as the fflate shim or Node did', () => {
    let refused = 0
    for (const [i, raw] of deflated.entries()) {
      if (i % 3 !== 0) continue
      const wrapped = [
        raw,
        node.deflateSync(plain[i % plain.length]!),
        node.gzipSync(plain[i % plain.length]!),
      ]
      for (const [w, stream] of wrapped.entries()) {
        for (let seed = 1; seed <= 4; seed++) {
          const input = damaged(stream, i * 31 + w * 7 + seed)
          for (const name of INFLATERS) if (!sameAsNode(name, input).ok) refused++
        }
      }
    }
    expect(refused).toBeGreaterThan(1000)
  }, 60_000)

  it('stops at maxOutputLength where Node does, damaged streams included', () => {
    const big = plain.reduce((a, b) => (b.length > a.length ? b : a))
    const raw = node.deflateRawSync(big)
    for (const cap of [1, 100, 16383, 16384, 16385, big.length - 1, big.length]) {
      sameAsNode('inflateRawSync', raw, { maxOutputLength: cap })
      sameAsNode('gunzipSync', node.gzipSync(big), { maxOutputLength: cap })
      for (let seed = 1; seed <= 8; seed++) {
        sameAsNode('inflateRawSync', damaged(raw, seed), { maxOutputLength: cap })
      }
    }
  })

  it('handles empty input, multi-member gzip and zero padding as Node does', () => {
    const gz = node.gzipSync('abc')
    for (const name of INFLATERS) sameAsNode(name, new Uint8Array(0))
    sameAsNode('gunzipSync', Buffer.concat([gz, gz]))
    sameAsNode('unzipSync', Buffer.concat([gz, gz]))
    sameAsNode('gunzipSync', Buffer.concat([gz, Buffer.alloc(9)]))
    sameAsNode('gunzipSync', Buffer.concat([gz, Buffer.from([0x1f])]))
    sameAsNode('inflateSync', Buffer.concat([node.deflateSync('abc'), Buffer.from('junk')]))
    sameAsNode('unzipSync', Buffer.from([0x1f]))
  })

  it('gives what the fflate shim gave for every stream Node accepts', () => {
    for (const raw of deflated) {
      const old = outcome(() => reference.inflateRawSync(raw))
      const now = outcome(() => shim.inflateRawSync(raw))
      if (old.ok && outcome(() => node.inflateRawSync(raw)).ok) expect(now).toEqual(old)
    }
  })

  it('returns what the fflate shim returned where Node refuses', () => {
    // the cases the coordinator named: each one inflated before, so it still does
    const gz = node.gzipSync('lenient')
    const z = node.deflateSync('lenient')
    const badAdler = Buffer.from(z)
    badAdler[badAdler.length - 1] ^= 1
    const badCrc = Buffer.from(gz)
    badCrc[badCrc.length - 5] ^= 1
    for (const [name, input] of [
      ['inflateSync', badAdler],
      ['unzipSync', badAdler],
      ['gunzipSync', badCrc],
      ['gunzipSync', gz.subarray(0, gz.length - 4)],
      ['gunzipSync', Buffer.concat([gz, Buffer.from([1, 2, 3])])],
      ['inflateRawSync', new Uint8Array(0)],
    ] as const) {
      expect(outcome(() => node[name](input)).ok).toBe(false)
      expect(shim[name](input)).toEqual(reference[name](input))
    }
    expect(lenientCases.size).toBeGreaterThan(0)
  })
})

describe('the browser zlib, kept parts', () => {
  it('deflates and computes crc32 as before', () => {
    for (const bytes of plain.slice(0, 200)) {
      expect(shim.deflateRawSync(bytes)).toEqual(reference.deflateRawSync(bytes))
      expect(shim.crc32(bytes)).toBe(node.crc32(bytes))
    }
  })

  it('still has no brotli, as before', () => {
    expect(() => shim.brotliDecompressSync()).toThrow('brotli is not available in the browser')
  })
})
