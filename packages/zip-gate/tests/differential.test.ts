/**
 * The wasm gate against the TypeScript gate it replaced (reference-gate.ts,
 * kept verbatim), on real packages and on damaged copies of them: the same
 * answer, the same parts, the same refusal. The one wording allowed to differ
 * is the inflater's own reason after "cannot be inflated:", which was the
 * browser's.
 */
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { assertZipInflatesWithinLimits, inflateRawWithinCap, inflateZipWithinLimits } from '../src'
import * as reference from './reference-gate'

const ROOT = join(fileURLToPath(import.meta.url), '../../../..')
const FIXTURES = [
  'packages/pptx-engine/tests/fixtures/01_standard_business.pptx',
  'packages/pptx-engine/tests/fixtures/05_unicode_cjk_emoji.pptx',
  'packages/docx-engine/tests/fixtures/truths/render-hf-anchor-reserve/probe.docx',
  'packages/docx-engine/tests/fixtures/truths/symbol-emoji-fallback-line/probe.docx',
].map((path) => new Uint8Array(readFileSync(join(ROOT, path))))

const LIMITS = { maxParts: 10000, maxPartBytes: 512 * 1024 * 1024, maxTotalBytes: 1.5 * 2 ** 30 }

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

function damaged(bytes: Uint8Array, seed: number): Uint8Array {
  const next = random(seed)
  const out = bytes.slice()
  switch (seed % 4) {
    case 0: // flip a few bytes anywhere
      for (let n = 1 + Math.floor(next() * 4); n > 0; n--) {
        out[Math.floor(next() * out.length)] = Math.floor(next() * 256)
      }
      return out
    case 1: // flip bytes in the central directory and the records at the end
      for (let n = 1 + Math.floor(next() * 3); n > 0; n--) {
        const at = out.length - 1 - Math.floor(next() * Math.min(out.length, 2048))
        out[at] = Math.floor(next() * 256)
      }
      return out
    case 2: // cut it short
      return out.subarray(0, Math.floor(next() * out.length))
    default: // damage the compressed data of the parts
      for (let n = 1 + Math.floor(next() * 8); n > 0; n--) {
        const at = Math.floor(next() * out.length * 0.8)
        out[at] = out[at]! ^ (1 << Math.floor(next() * 8))
      }
      return out
  }
}

type Outcome = { ok: true; value: unknown } | { ok: false; message: string }

async function outcome(run: () => Promise<unknown>): Promise<Outcome> {
  try {
    return { ok: true, value: await run() }
  } catch (err) {
    const message = (err as Error).message
    // the inflater's own reason was the browser's text
    return { ok: false, message: message.replace(/cannot be inflated: .*/s, 'cannot be inflated') }
  }
}

describe('the wasm zip gate against the TypeScript gate', () => {
  it('opens real packages to the same parts', async () => {
    for (const bytes of FIXTURES) {
      await assertZipInflatesWithinLimits(bytes, LIMITS)
      const parts = await inflateZipWithinLimits(bytes, LIMITS)
      expect(parts).toEqual(await reference.inflateZipWithinLimits(bytes, LIMITS))
      const zip = await JSZip.loadAsync(bytes)
      for (const [name, data] of parts) {
        expect(data).toEqual(await zip.file(name)!.async('uint8array'))
      }
    }
  })

  it('answers the same for damaged packages', { timeout: 120_000 }, async () => {
    let refused = 0
    for (const [index, bytes] of FIXTURES.entries()) {
      for (let seed = 1; seed <= 120; seed++) {
        const input = damaged(bytes, seed * 7919 + index)
        const label = `fixture ${index}, seed ${seed}`
        const check = await outcome(() => assertZipInflatesWithinLimits(input, LIMITS))
        expect(check, label).toEqual(
          await outcome(() => reference.assertZipInflatesWithinLimits(input, LIMITS)),
        )
        const open = await outcome(() => inflateZipWithinLimits(input, LIMITS))
        expect(open, label).toEqual(
          await outcome(() => reference.inflateZipWithinLimits(input, LIMITS)),
        )
        if (!check.ok) refused++
      }
    }
    // the corpus exercises the refusals, not only the happy path
    expect(refused).toBeGreaterThan(100)
  })

  it('answers the same under tight limits', async () => {
    const tight = [
      { maxParts: 3, maxPartBytes: LIMITS.maxPartBytes, maxTotalBytes: LIMITS.maxTotalBytes },
      { maxParts: 10000, maxPartBytes: 2000, maxTotalBytes: LIMITS.maxTotalBytes },
      { maxParts: 10000, maxPartBytes: LIMITS.maxPartBytes, maxTotalBytes: 20000 },
    ]
    for (const bytes of FIXTURES) {
      for (const limits of tight) {
        expect(await outcome(() => assertZipInflatesWithinLimits(bytes, limits))).toEqual(
          await outcome(() => reference.assertZipInflatesWithinLimits(bytes, limits)),
        )
        expect(await outcome(() => inflateZipWithinLimits(bytes, limits))).toEqual(
          await outcome(() => reference.inflateZipWithinLimits(bytes, limits)),
        )
      }
    }
  })

  it('inflates single streams the same, under and over the cap and damaged', async () => {
    const zip = await JSZip.loadAsync(FIXTURES[0]!)
    const name = Object.keys(zip.files).find((n) => n.endsWith('.xml') && !zip.files[n]!.dir)!
    const data = await zip.file(name)!.async('uint8array')
    const raw = new Uint8Array(
      await new Response(
        new Blob([data as Uint8Array<ArrayBuffer>])
          .stream()
          .pipeThrough(new CompressionStream('deflate-raw')),
      ).arrayBuffer(),
    )
    for (const cap of [0, data.length - 1, data.length, data.length + 1, Infinity, NaN, -1]) {
      expect(await inflateRawWithinCap(raw, cap)).toEqual(
        await reference.inflateRawWithinCap(raw, cap),
      )
    }
    for (let seed = 1; seed <= 60; seed++) {
      const input = damaged(raw, seed * 4 + 3)
      expect(await inflateRawWithinCap(input, 1 << 20), `seed ${seed}`).toEqual(
        await reference.inflateRawWithinCap(input, 1 << 20),
      )
    }
  })
})
