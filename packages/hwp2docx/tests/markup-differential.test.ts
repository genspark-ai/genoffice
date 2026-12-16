/**
 * The wasm reading of HWPX packages (packages/core-wasm/src/markup.ts)
 * against the JSZip + fast-xml-parser reading it replaced (reference-package.ts
 * and reference-xml.ts, kept verbatim): the same XML trees, the same package
 * and the same .docx parts and HwpConvertError, on real documents and on
 * damaged copies of them. The XML and zip readers are compared case by case
 * in odf2ooxml's markup-differential test; this one covers what HWPX adds.
 *
 * Set HWPX_CORPUS_DIR to sweep a folder of .hwp/.hwpx files as well.
 */
import { readdirSync, readFileSync, statSync } from 'node:fs'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import JSZip from 'jszip'
import { describe, expect, it, vi } from 'vitest'
import { hwpToHwpx } from '../src/index'
import { loadHwpxPackage, type HwpxPackage } from '../src/package'
import { parseXml, parseXmlBytes } from '../src/xml'
import * as referencePackage from './reference-package'
import { parseXml as referenceParse } from './reference-xml'

const FIXTURES = join(fileURLToPath(import.meta.url), '../fixtures/markup')

function fixtures(): Array<[string, Uint8Array]> {
  const out: Array<[string, Uint8Array]> = readdirSync(FIXTURES).map((name) => [
    name,
    new Uint8Array(readFileSync(join(FIXTURES, name))),
  ])
  const corpus = process.env.HWPX_CORPUS_DIR
  if (corpus) {
    const walk = (dir: string): void => {
      for (const name of readdirSync(dir)) {
        const path = join(dir, name)
        if (statSync(path).isDirectory()) walk(path)
        else if (/\.hwpx?$/i.test(name)) out.push([path, new Uint8Array(readFileSync(path))])
      }
    }
    walk(corpus)
  }
  return out
}

/** the HWPX packages: the .hwpx fixtures, and what rhwp makes of the .hwp ones */
async function packages(): Promise<Array<[string, Uint8Array]>> {
  const out: Array<[string, Uint8Array]> = []
  for (const [name, bytes] of fixtures()) {
    out.push([name, /\.hwp$/i.test(name) ? await hwpToHwpx(bytes) : bytes])
  }
  return out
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

function damaged(bytes: Uint8Array, seed: number): Uint8Array {
  const next = random(seed)
  const out = bytes.slice()
  switch (seed % 4) {
    case 0: // a few bytes anywhere
      for (let n = 1 + Math.floor(next() * 4); n > 0; n--) {
        out[Math.floor(next() * out.length)] = Math.floor(next() * 256)
      }
      return out
    case 1: // the central directory and the records at the end
      for (let n = 1 + Math.floor(next() * 3); n > 0; n--) {
        const at = out.length - 1 - Math.floor(next() * Math.min(out.length, 3000))
        out[at] = Math.floor(next() * 256)
      }
      return out
    case 2: // cut short
      return out.subarray(0, Math.floor(next() * out.length))
    default: // bits of the compressed data
      for (let n = 1 + Math.floor(next() * 3); n > 0; n--) {
        const at = Math.floor(next() * out.length * 0.9)
        out[at] = out[at]! ^ (1 << Math.floor(next() * 8))
      }
      return out
  }
}

/** the same values and the same key order all the way down */
function sameTree(a: unknown, b: unknown): boolean {
  if (Array.isArray(a)) {
    return Array.isArray(b) && a.length === b.length && a.every((x, i) => sameTree(x, b[i]))
  }
  if (a && typeof a === 'object') {
    if (!b || typeof b !== 'object' || Object.getPrototypeOf(a) !== Object.getPrototypeOf(b)) {
      return false
    }
    const ka = Object.keys(a)
    const kb = Object.keys(b)
    return (
      ka.join('\0') === kb.join('\0') &&
      ka.every((k) =>
        sameTree((a as Record<string, unknown>)[k], (b as Record<string, unknown>)[k]),
      )
    )
  }
  return a === b
}

function expectSameTree(mine: unknown, reference: unknown, label: string): void {
  if (!sameTree(mine, reference)) {
    expect(JSON.stringify(mine), label).toBe(JSON.stringify(reference))
    expect.fail(`${label}: key order differs`)
  }
}

describe('HWPX XML as fast-xml-parser reads it', () => {
  it('reads every part, whole, cut short and mutated, the same way', async () => {
    const next = random(5)
    const tokens = [
      '<',
      '>',
      '/',
      '"',
      '&amp;',
      '&#1;',
      '<![CDATA[',
      ']]>',
      '<!--',
      '<hp:t>',
      '</hp:t>',
      ' x="1"',
      'constructor',
    ]
    for (const [name, bytes] of await packages()) {
      const zip = await JSZip.loadAsync(bytes)
      for (const part of Object.keys(zip.files)) {
        if (!/\.(xml|hpf)$/.test(part)) continue
        const raw = await zip.file(part)!.async('uint8array')
        const xml = new TextDecoder().decode(raw)
        expectSameTree(parseXmlBytes(raw), referenceParse(xml), `${name} ${part}`)
        expectSameTree(parseXml(xml), referenceParse(xml), `${name} ${part}`)
        for (let i = 0; i < 8; i++) {
          let s = xml
          for (let n = 1 + Math.floor(next() * 3); n > 0; n--) {
            const at = Math.floor(next() * s.length)
            const token = tokens[Math.floor(next() * tokens.length)]!
            s = next() < 0.3 ? s.slice(0, at) : s.slice(0, at) + token + s.slice(at + 1)
          }
          expectSameTree(parseXml(s), referenceParse(s), `${name} ${part} #${i}`)
        }
      }
    }
  }, 120_000)
})

async function outcome(read: () => Promise<unknown>): Promise<string> {
  try {
    const value = await read()
    return `ok ${value instanceof Uint8Array ? Buffer.from(value).toString('base64') : JSON.stringify(value)}`
  } catch (err) {
    return `${(err as Error).constructor.name} ${(err as Error).message}`
  }
}

async function describePackage(load: () => Promise<HwpxPackage>, ids: string[]): Promise<string> {
  try {
    const pack = await load()
    const reads: string[] = []
    for (const id of ids) {
      reads.push(
        await outcome(async () => {
          const found = await pack.readBinary(id)
          return found && { ...found, bytes: Buffer.from(found.bytes).toString('base64') }
        }),
      )
    }
    return JSON.stringify([pack.header, pack.sections, reads])
  } catch (err) {
    return `${(err as Error).name} ${(err as Error).message}`
  }
}

/** UUIDs and timestamps are minted per save: everything else must match byte for byte */
async function conversionOutcome(convert: () => Promise<{ docx: Uint8Array }>): Promise<string> {
  try {
    const result = await convert()
    const zip = await JSZip.loadAsync(result.docx)
    const parts: string[] = []
    for (const name of Object.keys(zip.files)) {
      let text = Buffer.from(await zip.files[name]!.async('uint8array')).toString('latin1')
      if (/\.(xml|rels)$/.test(name)) {
        text = text
          .replace(/\{[0-9A-F-]{36}\}/g, '{UUID}')
          .replace(/\d{4}-\d\d-\d\dT\d\d:\d\d:\d\dZ/g, 'TIME')
      }
      parts.push(`${name} ${Buffer.from(text, 'latin1').toString('base64')}`)
    }
    return `ok ${JSON.stringify({ ...result, docx: undefined })}\n${parts.join('\n')}`
  } catch (err) {
    const e = err as Error & { code?: string }
    return `${e.constructor.name} ${e.name} ${e.code} ${e.message}`
  }
}

type Converters = typeof import('../src/index')

/** the package entry point twice: as it is, and over the reference reader */
async function converters(): Promise<{ mine: Converters; reference: Converters }> {
  vi.resetModules()
  const mine = await import('../src/index')
  vi.resetModules()
  let mocked = false
  vi.doMock('../src/package', () => {
    mocked = true
    return import('./reference-package')
  })
  const reference = await import('../src/index')
  expect(mocked).toBe(true)
  vi.doUnmock('../src/package')
  vi.resetModules()
  return { mine, reference }
}

describe('HWPX packages and conversions as before', () => {
  it('loads real documents and damaged copies into the same package', async () => {
    for (const [name, bytes] of await packages()) {
      const ids = ['image1', 'image2', 'image3', 'image4', 'image5', 'missing']
      for (let seed = 0; seed <= 24; seed++) {
        const input = seed === 0 ? bytes : damaged(bytes, seed)
        expect(
          await describePackage(() => loadHwpxPackage(input.slice()), ids),
          `${name} #${seed}`,
        ).toBe(await describePackage(() => referencePackage.loadHwpxPackage(input.slice()), ids))
      }
    }
  }, 120_000)

  it('converts real documents and damaged copies to the same parts and errors', async () => {
    const { mine, reference } = await converters()
    for (const [name, bytes] of fixtures()) {
      for (let seed = 0; seed <= 10; seed++) {
        const input = seed === 0 ? bytes : damaged(bytes, seed + 100)
        expect(
          await conversionOutcome(() => mine.convertHwpToDocx(input.slice())),
          `${name} #${seed}`,
        ).toBe(await conversionOutcome(() => reference.convertHwpToDocx(input.slice())))
      }
    }
  }, 300_000)
})
