/**
 * Differential tests of the wasm text path (src/analyze/text-core.ts, Rust
 * in packages/core-wasm/rust/src/pdf) against the TypeScript it replaces.
 *
 * The TypeScript stays in src as the fallback (RTL text, small inputs, NaN
 * input), unchanged: mode 'ts' runs exactly the old code. Every comparison is
 * of a canonical form that keeps property order, -0, NaN, typed-array bytes
 * and object sharing (two references to one box object stay one object), so
 * "equal" here is stricter than deep equality.
 */
import { readFileSync } from 'node:fs'
import JSZip from 'jszip'
import { afterEach, describe, expect, it, vi } from 'vitest'
import { convertPdfToDocx, convertPdfToPptx, convertPdfToXlsx } from '../src'
import { analyzeChars, analyzePage } from '../src/analyze'
import { analyzeCharsTs } from '../src/analyze/chars'
import { setTextCoreMode, textCoreStats, type TextCoreMode } from '../src/analyze/text-core'
import { extractPage, withPdfDocument } from '../src/extract'
import type { ExtractedPage } from '../src/extract'
import type { PdfChar } from '../src/ir'
import { pdfCoreMemoryBytes, runPdfCore } from '../../core-wasm/src/pdf'
import { scriptOf } from '../src/script'
import * as F from './helpers/fixtures'
import { loadPdfium } from './helpers/wasm'

afterEach(() => setTextCoreMode('auto'))

/** canonical text of a value: key order, -0, NaN, bytes and sharing kept */
function canon(value: unknown): string {
  const ids = new Map<object, number>()
  const parts: string[] = []
  const walk = (x: unknown): void => {
    if (typeof x === 'number') {
      parts.push(Object.is(x, -0) ? '-0' : String(x))
      return
    }
    if (x === undefined) {
      parts.push('u')
      return
    }
    if (x === null || typeof x !== 'object') {
      parts.push(JSON.stringify(x))
      return
    }
    const seen = ids.get(x)
    if (seen !== undefined) {
      parts.push(`@${seen}`)
      return
    }
    ids.set(x, ids.size)
    if (x instanceof Uint8Array) {
      parts.push(`b${Buffer.from(x).toString('base64')}`)
      return
    }
    if (x instanceof Set || x instanceof Map) {
      parts.push(x instanceof Set ? 'S[' : 'M[')
      for (const v of x) walk(v)
      parts.push(']')
      return
    }
    if (Array.isArray(x)) {
      parts.push('[')
      for (const v of x) {
        walk(v)
        parts.push(',')
      }
      parts.push(']')
      return
    }
    parts.push('{')
    for (const [k, v] of Object.entries(x)) {
      parts.push(`${JSON.stringify(k)}:`)
      walk(v)
      parts.push(',')
    }
    parts.push('}')
  }
  walk(value)
  return parts.join('')
}

type Builder = () => Promise<Uint8Array>

const fixtureBuilders = async (): Promise<Array<[string, Builder]>> => {
  const m = await loadPdfium()
  const out: Array<[string, Builder]> = [
    [
      'invoice-text-merge',
      async () =>
        new Uint8Array(readFileSync(new URL('fixtures/invoice-text-merge.pdf', import.meta.url))),
    ],
    ['dense-text', () => F.buildDenseTextPdf(2)],
    ['dense-table', () => F.buildDenseTablePdf(2)],
    ['dense-stream', () => F.buildDenseStreamPdf(2)],
    ['latin1', () => F.buildLatin1TextPdf(['Ça coûte 12,50 €', 'naïve façade — déjà vu'])],
  ]
  const skip = new Set(['buildCjkPdf', 'buildHandAcroFormPdf', 'buildLatin1TextPdf'])
  for (const [name, fn] of Object.entries(F)) {
    if (!name.startsWith('build') || skip.has(name) || name.startsWith('buildDense')) continue
    out.push([name, fn as Builder])
  }
  const font = F.cjkFontBytes()
  if (font) {
    out.push([
      'cjk',
      async () =>
        F.buildCjkPdf(m, font, [
          { text: '你好世界，这是一个测试。Mixed English text', x: 72, y: 700 },
          { text: '第二行文本 with 12.5% numbers', x: 72, y: 680 },
          { text: 'カタカナ と ひらがな 한국어 문장', x: 72, y: 660 },
          { text: 'مرحبا بالعالم', x: 72, y: 640 },
        ]),
    ])
  }
  // PDFium's first extraction of a document in a process reports slightly
  // different glyph boxes than every later one (font cache warm-up): each
  // fixture is extracted once before anything is compared
  return out.map(([name, build]): [string, Builder] => [
    name,
    async () => {
      const pdf = await build()
      await extractAll(pdf)
      return pdf
    },
  ])
}

async function extractAll(pdf: Uint8Array): Promise<ExtractedPage[]> {
  const m = await loadPdfium()
  const pages: ExtractedPage[] = []
  withPdfDocument(m, pdf, (doc) => {
    const total = m._FPDF_GetPageCount(doc)
    for (let i = 0; i < total; i++) pages.push(extractPage(m, doc, i, {}))
  })
  return pages
}

/** analyzes freshly extracted pages (optionally perturbed) in one mode */
async function analyzeIn(
  mode: TextCoreMode,
  pdf: Uint8Array,
  opts: { absoluteLayout?: boolean },
  perturb?: (page: ExtractedPage, index: number) => void,
): Promise<string> {
  const pages = await extractAll(pdf)
  pages.forEach((p, i) => perturb?.(p, i))
  setTextCoreMode(mode)
  try {
    const listSeq = { next: 0 }
    const out = pages.map((p) =>
      analyzePage(p, { absoluteLayout: opts.absoluteLayout === true, listSeq }),
    )
    // the analysis edits the extracted page in place (dedupe, calibration):
    // those edits are part of the answer
    return canon({ out, pages, listSeq })
  } finally {
    setTextCoreMode('auto')
  }
}

describe('text core: layout model on every fixture', () => {
  it('equals the TypeScript in both layout modes, at every size', async () => {
    const builders = await fixtureBuilders()
    expect(builders.length).toBeGreaterThan(25)
    const withCore = new Set<string>()
    for (const [name, build] of builders) {
      const pdf = await build()
      for (const absoluteLayout of [false, true]) {
        const ts = await analyzeIn('ts', pdf, { absoluteLayout })
        const before = textCoreStats.answered
        expect(await analyzeIn('wasm', pdf, { absoluteLayout }), `${name} wasm`).toBe(ts)
        if (textCoreStats.answered > before) withCore.add(name)
        expect(await analyzeIn('auto', pdf, { absoluteLayout }), `${name} auto`).toBe(ts)
      }
    }
    // every text-bearing fixture went through the core
    expect(withCore.size).toBeGreaterThan(20)
  }, 300_000)
})

describe('text core: output parts', () => {
  const partsOf = async (bytes: Uint8Array): Promise<Map<string, string>> => {
    const zip = await JSZip.loadAsync(bytes)
    const out = new Map<string, string>()
    for (const name of Object.keys(zip.files).sort()) {
      const file = zip.files[name]!
      if (file.dir) continue
      const bytes = Buffer.from(await file.async('uint8array'))
      // pptx-engine mints a random a16:creationId per shape: not ours to compare
      out.set(
        name,
        name.endsWith('.xml')
          ? bytes
              .toString('latin1')
              .replace(/creationId([^>]*?) id="\{[0-9A-F-]{36}\}"/g, 'creationId$1')
              // …and docProps/core.xml carries the clock
              .replace(/(<dcterms:(?:created|modified)[^>]*>)[^<]*/g, '$1')
          : bytes.toString('base64'),
      )
    }
    return out
  }

  it('docx, pptx and xlsx parts are byte-identical', async () => {
    const pdfium = await loadPdfium()
    const builders = await fixtureBuilders()
    const picked = builders.filter(([n]) =>
      [
        'invoice-text-merge',
        'dense-text',
        'dense-table',
        'dense-stream',
        'buildTwoColumnPdf',
        'buildListPdf',
        'buildStyledPdf',
        'buildStreamTablePdf',
        'cjk',
      ].includes(n),
    )
    for (const [name, build] of picked) {
      const pdf = await build()
      const run = async (mode: TextCoreMode) => {
        setTextCoreMode(mode)
        try {
          const docx = await convertPdfToDocx(pdf, { pdfium })
          const pptx = await convertPdfToPptx(pdf, { pdfium })
          const xlsx = await convertPdfToXlsx(pdf, { pdfium })
          return {
            docx: await partsOf(docx.docx),
            pptx: await partsOf(pptx.pptx),
            xlsx: await partsOf(xlsx.xlsx),
            notes: canon([docx.warnings, docx.pageResults, pptx.warnings, xlsx.warnings]),
          }
        } finally {
          setTextCoreMode('auto')
        }
      }
      const ts = await run('ts')
      const wasm = await run('wasm')
      expect(wasm.notes, name).toBe(ts.notes)
      for (const kind of ['docx', 'pptx', 'xlsx'] as const) {
        expect([...wasm[kind].keys()], `${name} ${kind}`).toEqual([...ts[kind].keys()])
        for (const [part, bytes] of ts[kind]) {
          expect(wasm[kind].get(part), `${name} ${kind} ${part}`).toBe(bytes)
        }
      }
    }
  }, 300_000)
})

// ── perturbed input ──

function lcg(seed: number): () => number {
  let s = seed >>> 0 || 1
  return () => {
    s = (Math.imul(s, 1664525) + 1013904223) >>> 0
    return s / 4294967296
  }
}

const shift = (r: { x0: number; y0: number; x1: number; y1: number }, dx: number, dy: number) => {
  r.x0 += dx
  r.x1 += dx
  r.y0 += dy
  r.y1 += dy
}

/** seeded damage to a page's chars: jitter, reorder, twins, odd sizes,
 * injected spaces / newlines / marks / notes, style flips */
function perturbChars(chars: PdfChar[], seed: number): void {
  const rnd = lcg(seed)
  const pick = (): PdfChar | undefined => chars[Math.floor(rnd() * chars.length)]
  const ops = 5 + Math.floor(rnd() * 40)
  for (let k = 0; k < ops && chars.length > 0; k++) {
    const op = Math.floor(rnd() * 16)
    const c = pick()!
    switch (op) {
      case 0:
        shift(c.box, (rnd() - 0.5) * 20, (rnd() - 0.5) * 10)
        break
      case 1: {
        const d = (rnd() - 0.5) * 6
        c.originX += d
        shift(c.looseBox, d, 0)
        break
      }
      case 2: {
        // a double-drawn twin, slightly offset (or a verbatim ligature copy)
        const twin: PdfChar = { ...c, box: { ...c.box }, looseBox: { ...c.looseBox } }
        if (rnd() < 0.5) shift(twin.box, rnd() * 0.6, rnd() * 0.3)
        if (rnd() < 0.3) twin.fontSize *= 1.1
        if (rnd() < 0.3) twin.textObjId = (c.textObjId ?? 0) + 1
        chars.splice(chars.indexOf(c) + 1, 0, twin)
        break
      }
      case 3: {
        const values = [
          0,
          -1,
          -0,
          0.04,
          -0.04,
          1e22,
          2.25,
          12.25,
          Infinity,
          1e-300,
          7.05,
          1e15 + 0.25,
        ]
        c.fontSize = values[Math.floor(rnd() * values.length)]!
        break
      }
      case 4: {
        const at = Math.floor(rnd() * chars.length)
        const space: PdfChar = { ...c, code: 0x20, text: ' ', isGenerated: rnd() < 0.5 }
        chars.splice(at, 0, space)
        break
      }
      case 5: {
        const at = Math.floor(rnd() * chars.length)
        const nl: PdfChar = {
          ...c,
          code: rnd() < 0.5 ? 0x0a : 0x0d,
          text: '\n',
          isGenerated: rnd() < 0.5,
        }
        chars.splice(at, 0, nl)
        break
      }
      case 6: {
        const mark: PdfChar = { ...c, code: 0x301, text: '́', box: { ...c.box }, script: 'common' }
        if (rnd() < 0.5) mark.box = { x0: c.box.x0, y0: c.box.y0, x1: c.box.x0, y1: c.box.y1 }
        chars.splice(chars.indexOf(c) + 1, 0, mark)
        break
      }
      case 7:
        c.noteRef = `fn${k}`
        break
      case 8:
        c.italic = !c.italic
        c.underline = rnd() < 0.5 ? true : undefined
        c.highlight = rnd() < 0.3 ? '' : rnd() < 0.5 ? 'ffff00' : undefined
        break
      case 9:
        c.hscale = [0.5, 0.98, 1, 1.2, 7, Infinity][Math.floor(rnd() * 6)]
        break
      case 10: {
        // reorder a run (content order ≠ visual order)
        const at = Math.floor(rnd() * chars.length)
        const run = chars.splice(at, 1 + Math.floor(rnd() * 8))
        chars.splice(Math.floor(rnd() * chars.length), 0, ...run.reverse())
        break
      }
      case 11:
        c.code = [0x2014, 0x02, 0, 0x0a, 0x4e00, 0xac00, 0xe01, 0x110000][Math.floor(rnd() * 8)]!
        c.text = c.code > 0 && c.code <= 0x10ffff ? String.fromCodePoint(c.code) : ''
        c.script = c.code >= 0 && c.code <= 0x10ffff ? scriptOf(c.code) : 'common'
        break
      case 12:
        c.isHyphen = !c.isHyphen
        c.isGenerated = !c.isGenerated
        break
      case 13:
        c.box = { x0: c.box.x0, y0: c.box.y0, x1: c.box.x0, y1: c.box.y0 }
        break
      case 14:
        c.originY += (rnd() - 0.5) * c.fontSize
        break
      case 15:
        c.fontFamily = rnd() < 0.5 ? `${c.fontFamily}-Bold` : 'Times|1'
        c.fontWeight = rnd() < 0.5 ? 700 : 400
        c.href = rnd() < 0.5 ? 'https://example.invalid/' : undefined
        break
    }
  }
}

describe('text core: perturbed input', () => {
  it('equals the TypeScript on many damaged copies of every page', async () => {
    const builders = await fixtureBuilders()
    const wanted = [
      'invoice-text-merge',
      'dense-text',
      'dense-stream',
      'buildTwoColumnPdf',
      'buildListPdf',
      'buildStyledPdf',
      'buildSpacedPdf',
      'buildStreamTablePdf',
      'buildTextFormPdf',
      'cjk',
    ]
    let copies = 0
    let answered = 0
    for (const [name, build] of builders.filter(([n]) => wanted.includes(n))) {
      const pdf = await build()
      const seeds = name.startsWith('dense') ? 4 : 24
      for (let seed = 1; seed <= seeds; seed++) {
        const perturb = (p: ExtractedPage, i: number): void =>
          perturbChars(p.chars, seed * 1000 + i)
        const ts = await analyzeIn('ts', pdf, {}, perturb)
        const before = textCoreStats.answered
        expect(await analyzeIn('wasm', pdf, {}, perturb), `${name} seed ${seed}`).toBe(ts)
        if (textCoreStats.answered > before) answered++
        copies++
      }
    }
    expect(copies).toBeGreaterThan(100)
    // the damage must not have sent everything down the fallback
    expect(answered).toBe(copies)
  }, 600_000)

  it('analyzeChars equals the TypeScript on random char soups', async () => {
    const pages = await extractAll(await F.buildDenseTextPdf(1))
    const pool = pages[0]!.chars
    for (let seed = 1; seed <= 400; seed++) {
      const rnd = lcg(seed)
      const start = Math.floor(rnd() * pool.length)
      const take = 1 + Math.floor(rnd() * 400)
      const fresh = (): PdfChar[] => {
        const chars = pool
          .slice(start, start + take)
          .map((c) => ({ ...c, box: { ...c.box }, looseBox: { ...c.looseBox } }))
        perturbChars(chars, seed)
        return chars
      }
      const ts = canon(analyzeCharsTs(fresh()))
      setTextCoreMode('wasm')
      expect(canon(analyzeChars(fresh())), `seed ${seed}`).toBe(ts)
      setTextCoreMode('auto')
    }
  }, 120_000)

  it('falls back to the TypeScript on NaN, RTL and presentation-form input', async () => {
    const pages = await extractAll(await F.buildDenseTextPdf(1))
    const base = pages[0]!.chars.slice(0, 300)
    const variants: Array<(cs: PdfChar[]) => void> = [
      (cs) => (cs[5]!.originX = NaN),
      (cs) => (cs[9]!.fontSize = NaN),
      (cs) => Object.assign(cs[3]!, { code: 0x627, text: 'ا', script: 'arabic' }),
      (cs) => Object.assign(cs[3]!, { code: 0x5d0, text: 'א', script: 'hebrew' }),
      (cs) => Object.assign(cs[3]!, { code: 0xfef5, text: 'ﻵ', script: 'common' }),
    ]
    for (const [i, change] of variants.entries()) {
      const fresh = (): PdfChar[] => {
        const cs = base.map((c) => ({ ...c, box: { ...c.box }, looseBox: { ...c.looseBox } }))
        change(cs)
        return cs
      }
      const ts = canon(analyzeCharsTs(fresh()))
      setTextCoreMode('wasm')
      expect(canon(analyzeChars(fresh())), `variant ${i}`).toBe(ts)
      setTextCoreMode('auto')
    }
  })
})

describe('text core: instance', () => {
  it('keeps one instance whose memory does not grow from call to call', async () => {
    const pdf = await F.buildDenseTextPdf(3)
    const pass = async (): Promise<number> => {
      for (const p of await extractAll(pdf)) analyzePage(p, { listSeq: { next: 0 } })
      return pdfCoreMemoryBytes()
    }
    // the first pass sets the high-water mark; repeating the work reuses it
    const first = await pass()
    expect(first).toBeGreaterThan(0)
    expect(await pass()).toBe(first)
    expect(await pass()).toBe(first)
  })

  it('a trap (out of memory) falls back to the TypeScript and the next call works', async () => {
    // 2^29 f64 = 4 GiB: more than a wasm32 memory can hold
    expect(
      runPdfCore(
        'pdf_lines',
        2 ** 29,
        1,
        () => true,
        () => 1,
      ),
    ).toBeNull()
    const pages = await extractAll(await F.buildDenseTextPdf(1))
    const chars = pages[0]!.chars.slice(0, 200)
    const before = textCoreStats.answered
    setTextCoreMode('wasm')
    const lines = analyzeChars(chars)
    setTextCoreMode('auto')
    expect(textCoreStats.answered).toBe(before + 1)
    expect(canon(lines)).toBe(canon(analyzeCharsTs(chars)))
  })
})

describe('text core: no WebAssembly', () => {
  it('a module that cannot compile leaves the TypeScript doing the work', async () => {
    // a fresh copy of the bridge, in a realm whose WebAssembly refuses to compile
    vi.resetModules()
    const real = globalThis.WebAssembly
    vi.stubGlobal('WebAssembly', {
      ...real,
      Module: function () {
        throw new real.CompileError("Refused to compile: 'wasm-unsafe-eval' is not allowed")
      },
    })
    try {
      const bridge = await import('../../core-wasm/src/pdf')
      expect(bridge.pdfCoreReady(true)).toBe(false)
      expect(
        bridge.runPdfCore(
          'pdf_lines',
          23,
          1,
          () => true,
          () => 1,
        ),
      ).toBeNull()
    } finally {
      vi.unstubAllGlobals()
      vi.resetModules()
    }
  })
})
