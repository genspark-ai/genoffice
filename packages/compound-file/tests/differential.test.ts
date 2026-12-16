/**
 * The wasm reader against the `cfb`-based code it replaced (reference-open.ts
 * and reference-package.ts, kept verbatim), on real legacy files, Package
 * objects and damaged copies of them: the same streams with the same bytes,
 * and a refusal exactly where `cfb` refused. Only the wording of a refusal's
 * reason, which was `cfb`'s, may differ.
 */
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import * as CFB from 'cfb'
import { describe, expect, it } from 'vitest'
import { openOle2Container, readPackageObject, writePackageObject } from '../src'
import { openOle2Container as referenceOpen } from './reference-open'
import { CfbHang, read as sandboxedRead } from './sandboxed-cfb'
import {
  readPackageObject as referenceRead,
  writePackageObject as referenceWrite,
} from './reference-package'

const ROOT = join(fileURLToPath(import.meta.url), '../../../..')
const LEGACY = [
  'packages/doc2docx/tests/fixtures/word97-sample.doc',
  'packages/doc2docx/tests/fixtures/rich.doc',
  'packages/doc2docx/tests/fixtures/image.doc',
  'packages/doc2docx/tests/fixtures/text-long.doc',
  'packages/ppt2pptx/tests/fixtures/legacy-sample.ppt',
].map((path) => new Uint8Array(readFileSync(join(ROOT, path))))

const LIMITS = { maxBytes: 256 * 1024 * 1024, maxStreamBytes: 64 * 1024 * 1024 }

function random(seed: number): () => number {
  let state = seed >>> 0 || 1
  return () => {
    state ^= state << 13
    state ^= state >>> 17
    state ^= state << 5
    return (state >>> 0) / 2 ** 32
  }
}

/** a 32-bit field the reader trusts, set to a value a damaged file might carry */
const SUSPECT = [0, 1, 2, 7, 0x7f, 0xfffffffe, 0xffffffff, 0xfffffffd, 0x10000, 0x7fffffff]

function damaged(bytes: Uint8Array, seed: number): Uint8Array {
  const next = random(seed)
  const out = bytes.slice()
  const view = new DataView(out.buffer)
  const pick = () => SUSPECT[Math.floor(next() * SUSPECT.length)]!
  switch (seed % 5) {
    case 0: // header fields: FAT, directory and mini-FAT starts, counts, DIFAT
      view.setUint32(44 + 4 * Math.floor(next() * 17), pick(), true)
      return out
    case 1: // directory entry fields: siblings, child, start, size, type
      for (let n = 1 + Math.floor(next() * 3); n > 0; n--) {
        const field = [66, 68, 72, 76, 116, 120][Math.floor(next() * 6)]!
        const entry = Math.floor(next() * (out.length / 128))
        if (entry * 128 + field + 4 <= out.length) {
          if (field === 66) out[entry * 128 + field] = Math.floor(next() * 6)
          else view.setUint32(entry * 128 + field, pick(), true)
        }
      }
      return out
    case 2: // FAT entries
      for (let n = 1 + Math.floor(next() * 4); n > 0; n--) {
        const at = (Math.floor(next() * (out.length / 4)) * 4) & ~3
        if (at + 4 <= out.length) view.setUint32(at, pick(), true)
      }
      return out
    case 3: // cut it short
      return out.subarray(0, 512 + Math.floor(next() * (out.length - 512)))
    default: // random bytes anywhere
      for (let n = 1 + Math.floor(next() * 6); n > 0; n--) {
        out[Math.floor(next() * out.length)] = Math.floor(next() * 256)
      }
      return out
  }
}

/** an opener's answer, comparable across the two */
function opened(result: ReturnType<typeof openOle2Container>) {
  if (!result.ok) return { ok: false, code: result.code }
  const names = result.container.streams()
  return { ok: true, streams: names.map((name) => [name, result.container.stream(name)]) }
}

/**
 * `cfb` never returns on some damaged files (a sector walk with no cycle
 * check, a tree walk that grows until memory runs out); the wasm stops.
 */
function cfbHangs(bytes: Uint8Array): boolean {
  try {
    sandboxedRead(bytes, { type: 'buffer' })
  } catch (err) {
    return err instanceof CfbHang
  }
  return false
}

function referenceOpened(bytes: Uint8Array) {
  return cfbHangs(bytes) ? ('hang' as const) : opened(referenceOpen(bytes, LIMITS))
}

describe('the wasm compound-file reader against cfb', () => {
  it('opens real legacy files to the same streams', () => {
    for (const bytes of LEGACY) {
      const result = opened(openOle2Container(bytes, LIMITS))
      expect(result.ok).toBe(true)
      expect(result).toEqual(referenceOpened(bytes))
    }
  })

  it('answers the same for damaged files', { timeout: 300_000 }, () => {
    let refused = 0
    let hung = 0
    let oursMs = 0
    for (const [index, bytes] of LEGACY.entries()) {
      // cfb is slow on the large deck: fewer cases there
      const cases = bytes.length > 100_000 ? 30 : 120
      for (let seed = 1; seed <= cases; seed++) {
        const input = damaged(bytes, seed * 7919 + index)
        const started = performance.now()
        const ours = opened(openOle2Container(input, LIMITS))
        oursMs += performance.now() - started
        const theirs = referenceOpened(input)
        if (theirs === 'hang') {
          hung++
          continue
        }
        expect(ours, `fixture ${index}, seed ${seed}`).toEqual(theirs)
        if (!ours.ok) refused++
      }
    }
    expect(refused).toBeGreaterThan(40)
    expect(hung).toBeLessThan(20)
    // a refusal is quick: no hostile file costs the wasm reader what it cost cfb
    expect(oursMs).toBeLessThan(10_000)
  })

  it(
    'writes Package objects that both readers, and cfb itself, read back',
    { timeout: 120_000 },
    () => {
      const names = [
        'report.pdf',
        'Résumé final.docx',
        '数据.xlsx',
        'a/b\\c.txt',
        '',
        'x'.repeat(300),
      ]
      const sizes = [0, 1, 63, 64, 4095, 4096, 70_000]
      for (const fileName of names) {
        for (const size of sizes) {
          const data = Uint8Array.from({ length: size }, (_, i) => (i * 31 + size) & 0xff)
          const written = writePackageObject({ fileName, data })
          const expected = referenceRead(referenceWrite({ fileName, data }), Infinity)
          expect(readPackageObject(written, Infinity)).toEqual(expected)
          expect(referenceRead(written, Infinity)).toEqual(expected)
          // the layout cfb writes: same streams, same bytes, same class id
          const parsed = CFB.read(written, { type: 'buffer' })
          const theirs = CFB.read(referenceWrite({ fileName, data }), { type: 'buffer' })
          const streams = (c: CFB.CFB$Container) =>
            c.FileIndex.filter((e) => e.type === 2 && e.name !== '\u0001Sh33tJ5')
              .map((e) => [e.name, Uint8Array.from(e.content as Uint8Array)])
              .sort()
          expect(streams(parsed)).toEqual(streams(theirs))
          expect(parsed.FileIndex[0]!.clsid).toEqual(theirs.FileIndex[0]!.clsid)
        }
      }
    },
  )

  it('writes a Package object past 109 FAT sectors, through a DIFAT chain', () => {
    const data = new Uint8Array(8 * 1024 * 1024)
    for (let i = 0; i < data.length; i++) data[i] = (i * 13) & 0xff
    const written = writePackageObject({ fileName: 'big.bin', data })
    const header = new DataView(written.buffer, written.byteOffset)
    expect(header.getUint32(44, true)).toBeGreaterThan(109) // FAT sectors
    expect(header.getUint32(72, true)).toBeGreaterThan(0) // DIFAT sectors
    const read = readPackageObject(written, Infinity)!
    expect(read.fileName).toBe('big.bin')
    // compared as one buffer: an element-wise deep equal of 8 MB is slow
    expect(Buffer.from(read.data).equals(Buffer.from(data))).toBe(true)
  })

  it('reads damaged Package objects the same', () => {
    const data = Uint8Array.from({ length: 5000 }, (_, i) => i & 0xff)
    const objects = [
      writePackageObject({ fileName: 'small.txt', data: data.subarray(0, 100) }),
      writePackageObject({ fileName: 'große.bin', data }),
    ]
    for (const [index, bytes] of objects.entries()) {
      for (let seed = 1; seed <= 200; seed++) {
        const input = damaged(bytes, seed * 31 + index)
        if (cfbHangs(input)) continue
        expect(readPackageObject(input, Infinity), `object ${index}, seed ${seed}`).toEqual(
          referenceRead(input, Infinity),
        )
      }
    }
  })
})
