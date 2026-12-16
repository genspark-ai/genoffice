/**
 * The wasm reading of ODF packages (packages/core-wasm/src/markup.ts) against
 * the JSZip + fast-xml-parser reading it replaced (reference-odf.ts and
 * reference-xml.ts, kept verbatim): the same XML trees, the same zip entries
 * and bytes, the same .docx/.pptx parts and the same OdfConvertError, on real
 * documents and on damaged copies of them.
 *
 * Set ODF_CORPUS_DIR to sweep a folder of .odt/.odp files as well.
 */
import { readdirSync, readFileSync, statSync } from 'node:fs'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import JSZip from 'jszip'
import { describe, expect, it, vi } from 'vitest'
import { MarkupPackage, type MarkupPart } from '../../core-wasm/src/markup'
import { loadOdfPackage, type OdfPackage } from '../src/odf'
import { parseOdfXml, parseOdfXmlBytes } from '../src/xml'
import * as referenceOdf from './reference-odf'
import { parseOdfXml as referenceParse } from './reference-xml'

const FIXTURES = join(fileURLToPath(import.meta.url), '../fixtures/markup')

function fixtures(): Array<[string, Uint8Array]> {
  const out: Array<[string, Uint8Array]> = readdirSync(FIXTURES).map((name) => [
    name,
    new Uint8Array(readFileSync(join(FIXTURES, name))),
  ])
  const corpus = process.env.ODF_CORPUS_DIR
  if (corpus) {
    const walk = (dir: string): void => {
      for (const name of readdirSync(dir)) {
        const path = join(dir, name)
        if (statSync(path).isDirectory()) walk(path)
        else if (/\.od[tp]$/i.test(name)) out.push([path, new Uint8Array(readFileSync(path))])
      }
    }
    walk(corpus)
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
  const view = new DataView(out.buffer)
  switch (seed % 6) {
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
    case 3: // bits of the compressed data
      for (let n = 1 + Math.floor(next() * 3); n > 0; n--) {
        const at = Math.floor(next() * out.length * 0.9)
        out[at] = out[at]! ^ (1 << Math.floor(next() * 8))
      }
      return out
    case 4: {
      // a size field of a central-directory record
      const at = view.getUint32(out.length - 22 + 16, true)
      const field = at + [20, 24, 42, 38][Math.floor(next() * 4)]!
      const value = [0, 1, 0xffffffff, 0x7fffffff, 16384, 5][Math.floor(next() * 6)]!
      if (field + 4 <= out.length) view.setUint32(field, value, true)
      return out
    }
    default: {
      // junk before the archive
      const pre = new Uint8Array(1 + Math.floor(next() * 100)).fill(7)
      const joined = new Uint8Array(pre.length + out.length)
      joined.set(pre)
      joined.set(out, pre.length)
      return joined
    }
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

// ---- XML -----------------------------------------------------------------------

/** malformed and corner-case XML fast-xml-parser tolerates (or throws on) in its own way */
const MALFORMED = [
  '',
  '   ',
  'plain text',
  'text<a/>after',
  '<a>',
  '<a><b></a>',
  '<a></b>',
  '</a>',
  '<a></a></a>',
  '<a/><b/>trailing',
  '<a>x</a >',
  '<a>x</ a>',
  '<a b="1" b="2"/>',
  '<a b=c/>',
  "<a b='x>y'/>",
  '<a b="x>y">z</a>',
  '<a  b = "1"\tc=\'2\'\n d="3"/>',
  '<a b/>',
  '<a b="1"c="2"/>',
  '<a b="&amp;&lt;&gt;&quot;&apos;"/>',
  '<a b="&#65;&#x41;&#0;&#1;&#xD800;&#9;"/>',
  '<a>&amp;&lt;&gt;&quot;&apos;&AMP;&foo;&;&#;&amp</a>',
  '<a>&#0;&#x0;&#1;&#x1F;&#9;&#10;&#13;&#65;&#xD800;&#xdfff;&#x110000;&#12345678901;</a>',
  '<?xml version="1.1"?><a>&#1;&#x1F;&#0;</a>',
  "<?xml version='1.10' ?><a>&#1;</a>",
  '<?pi a="1"?><a/>',
  '<?pi?><a/><?>',
  '<a><![CDATA[x<y>&amp;]]></a>',
  '<a><![CDATA[unterminated</a>',
  '<a><![CDATA[]]></a>',
  '<a><!-- c --></a>',
  '<a><!-- unterminated</a>',
  '<a><!----></a>',
  '<a><!x></a>',
  '<!DOCTYPE a [<!ENTITY e "v">]><a>&e;</a>',
  '<!DOCTYPE a><a/>',
  '<a>\r\n line\r two\n</a>',
  '<a b="\r\n"/>',
  '\uFEFF<a/>',
  '<a>\uFEFF</a>',
  '<toString/>',
  '<a toString="1" valueOf="2"/>',
  '<constructor/>',
  '<a constructor="1"/>',
  '<__proto__/>',
  '<a __proto__="x"/>',
  '<prototype/>',
  '<#text/>',
  '<#comment>x</#comment>',
  '<a :@="1"/>',
  '<a xmlns:p="u" p:q="v"><p:b/></a>',
  '<한글 속성="값">텍스트</한글>',
  '<a>😀 é</a>',
  '<a/b/>',
  '<a></>',
  '<a>' + '<b>'.repeat(99) + '</b>'.repeat(99) + '</a>',
  '<a>' + '<b>'.repeat(100) + '</b>'.repeat(100) + '</a>',
  '<a>' + '<b>'.repeat(120) + '</a>',
  '<a>\u2028\u00a0\u3000 </a>',
  '<a b="1"  >  </a  >',
  '<a\nb="1"/>',
  '<a\tb="\t1">',
  '<x="1" x="1">',
]

const TOKENS = [
  '<',
  '>',
  '/',
  '?',
  '!',
  '<!--',
  '-->',
  '--',
  '<![CDATA[',
  ']]>',
  '<![',
  ']]',
  '<?xml version="1.1"?>',
  '<?xml version="1.0"?>',
  '<?pi a="1"?>',
  '<?pi?>',
  '<?>',
  '?>',
  '"',
  "'",
  '=',
  ' ',
  '\t',
  '\n',
  '\r',
  '\r\n',
  '\u00a0',
  '\u3000',
  '\uFEFF',
  '&amp;',
  '&lt;',
  '&quot;',
  '&apos;',
  '&AMP;',
  '&#0;',
  '&#x1;',
  '&#x1f;',
  '&#9;',
  '&#65;',
  '&#xD800;',
  '&#-1;',
  '&# 0;',
  '&#0x1;',
  '&#X0X1;',
  '&#x110000;',
  '&',
  ';',
  '&foo;',
  '&#;',
  'a',
  'b',
  'b:c',
  'x-y.z',
  'toString',
  'constructor',
  '__proto__',
  'valueOf',
  '#text',
  ':@',
  '1',
  '😀',
  'é',
  '한글',
  '<a>',
  '</a>',
  '<a/>',
  '<a />',
  '<b>',
  '</b>',
  '</ a >',
  '</>',
  '<a b="1">',
  "<a b='x>y'>",
  '<a b=c>',
  '<a  b = "1"  c="2"/>',
  '<a b="1" b="2">',
  '<a/b/>',
  '<a b/>',
  '<toString>',
  '</toString>',
  '<#text/>',
  '<a constructor="1"/>',
  '<!D',
  '<!x>',
  '<!-->',
  '<!--->',
  '<a b="&amp;&lt;&#0;">',
]

function tokenSoup(next: () => number): string {
  let s = ''
  for (let n = 1 + Math.floor(next() * 30); n > 0; n--)
    s += TOKENS[Math.floor(next() * TOKENS.length)]
  return s
}

function generated(next: () => number, depth = 0): string {
  const pick = <T>(list: T[]): T => list[Math.floor(next() * list.length)]!
  let s = ''
  for (let n = Math.floor(next() * 5); n > 0; n--) {
    const r = next()
    if (r < 0.35 && depth < 6) {
      const name = pick(['a', 'b', 'p:q', 'text:p', 'toString', 'x.y', '한'])
      let attrs = ''
      for (let k = Math.floor(next() * 3); k > 0; k--) {
        const quote = pick(['"', "'"])
        const value = tokenSoup(next).slice(0, 12).split(quote).join('')
        attrs +=
          pick([' ', '\t', '\n']) +
          pick(['k', 'p:k', 'v']) +
          pick(['=', ' = ']) +
          quote +
          value +
          quote
      }
      if (next() < 0.3) s += `<${name}${attrs}${pick(['/', ' /'])}>`
      else s += `<${name}${attrs}>${generated(next, depth + 1)}</${next() < 0.9 ? name : 'zz'}>`
    } else if (r < 0.7) s += tokenSoup(next).slice(0, 20)
    else s += pick(['text ', 'more\ttext', ' ', '\n  ', 'x&amp;y', '&lt;&gt;'])
  }
  return s
}

/** what the reference reads where the wasm core hands the input back to fast-xml-parser */
function checkString(xml: string): void {
  expectSameTree(parseOdfXml(xml), referenceParse(xml), JSON.stringify(xml).slice(0, 200))
}

function checkBytes(bytes: Uint8Array): void {
  expectSameTree(
    parseOdfXmlBytes(bytes),
    referenceParse(new TextDecoder().decode(bytes)),
    JSON.stringify(Array.from(bytes)).slice(0, 200),
  )
}

async function xmlParts(bytes: Uint8Array): Promise<string[]> {
  const zip = await JSZip.loadAsync(bytes)
  const out: string[] = []
  for (const name of Object.keys(zip.files)) {
    if (name.endsWith('.xml')) out.push(await zip.file(name)!.async('string'))
  }
  return out
}

describe('XML as fast-xml-parser reads it', () => {
  it('reads malformed and corner-case XML the same way', () => {
    for (const xml of MALFORMED) {
      checkString(xml)
      checkBytes(new TextEncoder().encode(xml))
    }
  })

  it('reads invalid UTF-8, BOMs and lone CRs the same way', () => {
    const next = random(11)
    const extra = [
      0xff, 0xc0, 0xe0, 0xed, 0xa0, 0x80, 0xf0, 0x9f, 0xf4, 0x90, 0x0d, 0xef, 0xbb, 0xbf,
    ]
    for (let i = 0; i < 2000; i++) {
      const bytes = Array.from(new TextEncoder().encode(generated(next)))
      for (let n = Math.floor(next() * 4); n > 0; n--) {
        const at = Math.floor(next() * (bytes.length + 1))
        bytes.splice(at, next() < 0.3 ? 1 : 0, extra[Math.floor(next() * extra.length)]!)
      }
      if (next() < 0.2) bytes.unshift(0xef, 0xbb, 0xbf)
      if (next() < 0.1) bytes.unshift(0xef, 0xbb, 0xbf)
      checkBytes(new Uint8Array(bytes))
    }
  })

  it('reads generated markup and token soup the same way', () => {
    const next = random(7)
    for (let i = 0; i < 4000; i++) checkString(tokenSoup(next))
    for (let i = 0; i < 4000; i++) checkString(generated(next))
  })

  it('reads the parts of real documents, whole and mutated, the same way', async () => {
    const next = random(3)
    for (const [, bytes] of fixtures()) {
      for (const xml of await xmlParts(bytes)) {
        checkString(xml)
        checkBytes(new TextEncoder().encode(xml))
        for (let i = 0; i < 6; i++) {
          let s = xml
          for (let n = 1 + Math.floor(next() * 4); n > 0; n--) {
            const at = Math.floor(next() * s.length)
            const token = TOKENS[Math.floor(next() * TOKENS.length)]!
            const r = next()
            if (r < 0.4) s = s.slice(0, at) + token + s.slice(at + 1)
            else if (r < 0.6) s = s.slice(0, at) + s.slice(at + 1 + Math.floor(next() * 20))
            else if (r < 0.8) s = s.slice(0, at)
            else s = s.slice(0, at) + token + s.slice(at)
          }
          checkString(s)
        }
      }
    }
  }, 120_000)
})

// ---- zip -----------------------------------------------------------------------

/** the old reader's capped stream read, with the cap reported instead of thrown */
function jszipRead(entry: JSZip.JSZipObject, cap: number): Promise<Uint8Array | 'over'> {
  interface ChunkStream {
    on(event: string, fn: (value: never) => void): ChunkStream
    pause(): ChunkStream
    resume(): ChunkStream
  }
  return new Promise((resolve, reject) => {
    const chunks: Uint8Array[] = []
    let total = 0
    const stream = (
      entry as unknown as { internalStream(type: 'uint8array'): ChunkStream }
    ).internalStream('uint8array')
    stream.on('data', (chunk: Uint8Array) => {
      total += chunk.length
      if (total > cap) {
        stream.pause()
        resolve('over')
        return
      }
      chunks.push(chunk)
    })
    stream.on('error', (err: Error) => reject(err))
    stream.on('end', () => {
      const out = new Uint8Array(total)
      let offset = 0
      for (const chunk of chunks) {
        out.set(chunk, offset)
        offset += chunk.length
      }
      resolve(out)
    })
    stream.resume()
  })
}

async function outcome(
  read: () => Promise<Uint8Array | 'over'> | Uint8Array | 'over',
): Promise<string> {
  try {
    const value = await read()
    return value === 'over' ? 'over' : `ok ${Buffer.from(value).toString('base64')}`
  } catch (err) {
    return `${(err as Error).constructor.name} ${(err as Error).message}`
  }
}

async function compareZip(bytes: Uint8Array, label: string): Promise<void> {
  let reference: JSZip | null
  try {
    reference = await JSZip.loadAsync(bytes.slice())
  } catch {
    reference = null
  }
  const mine = MarkupPackage.load(bytes)
  expect(mine === null, `${label}: opens`).toBe(reference === null)
  if (!reference || !mine) return
  const names = Object.keys(reference.files)
  expect(mine.paths(), label).toEqual(names)
  for (const name of [...names, ...names.map((n) => n.replace(/\/$/, ''))]) {
    const a = reference.file(name)
    const b: MarkupPart | null = mine.file(name)
    expect(b === null, `${label} ${name}`).toBe(a === null)
    if (!a || !b) continue
    const declared =
      (a as unknown as { _data?: { uncompressedSize?: number } })._data?.uncompressedSize ?? 0
    expect(b.declaredSize, `${label} ${name}`).toBe(declared)
    for (const cap of [64 * 1024 * 1024, 100, 20000]) {
      expect(await outcome(() => b.read(cap)), `${label} ${name} ${cap}`).toBe(
        await outcome(() => jszipRead(a, cap)),
      )
    }
  }
}

describe('zip packages as JSZip reads them', () => {
  it('opens real documents and damaged copies the same way', async () => {
    for (const [name, bytes] of fixtures()) {
      await compareZip(bytes, name)
      for (let seed = 1; seed <= 30; seed++)
        await compareZip(damaged(bytes, seed), `${name} #${seed}`)
    }
  }, 120_000)

  it('reads names, folders and odd entries the same way', async () => {
    const zip = new JSZip()
    zip.file('a/../b/./c.xml', '<x/>')
    zip.file('dir/', null, { dir: true })
    zip.file('empty.txt', '')
    zip.file('stored.bin', new Uint8Array(70000).fill(3), { compression: 'STORE' })
    zip.file(
      'deflated.bin',
      new Uint8Array(70000).map((_, i) => (i * 7919) % 251),
      {
        compression: 'DEFLATE',
      },
    )
    zip.file('한글/이름.xml', '<a>한</a>')
    zip.file('toString', 'x')
    zip.file('__proto__/x', 'y')
    zip.file('unix', 'z', { unixPermissions: 0o40755 })
    for (const platform of ['DOS', 'UNIX'] as const) {
      const bytes = await zip.generateAsync({ type: 'uint8array', platform })
      await compareZip(bytes, platform)
      for (let seed = 1; seed <= 40; seed++)
        await compareZip(damaged(bytes, seed), `${platform} #${seed}`)
    }
  }, 120_000)
})

// ---- packages and conversions -----------------------------------------------------

async function describePackage(pack: OdfPackage | null, paths: string[]): Promise<string> {
  if (!pack) return 'null'
  const reads: string[] = []
  for (const path of paths) {
    reads.push(await outcome(async () => (await pack.read(path)) ?? new Uint8Array(0)))
  }
  return JSON.stringify([pack.contentRoots, pack.stylesRoots, reads])
}

async function loadOutcome(
  load: () => Promise<OdfPackage | null>,
  paths: string[],
): Promise<string> {
  try {
    return await describePackage(await load(), paths)
  } catch (err) {
    return `${(err as Error).name} ${(err as Error).message}`
  }
}

/** UUIDs and timestamps are minted per save: everything else must match byte for byte */
async function conversionOutcome(convert: () => Promise<Record<string, unknown>>): Promise<string> {
  try {
    const result = await convert()
    const bytes = (result.docx ?? result.pptx) as Uint8Array
    const zip = await JSZip.loadAsync(bytes)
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
    const meta = { ...result, docx: undefined, pptx: undefined }
    return `ok ${JSON.stringify(meta)}\n${parts.join('\n')}`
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
  vi.doMock('../src/odf', () => {
    mocked = true
    return import('./reference-odf')
  })
  const reference = await import('../src/index')
  expect(mocked).toBe(true)
  vi.doUnmock('../src/odf')
  vi.resetModules()
  return { mine, reference }
}

async function convert(module: Converters, name: string, bytes: Uint8Array): Promise<string> {
  return conversionOutcome(() =>
    /\.odp$/i.test(name)
      ? (module.convertOdpToPptx(bytes.slice()) as unknown as Promise<Record<string, unknown>>)
      : (module.convertOdtToDocx(bytes.slice()) as unknown as Promise<Record<string, unknown>>),
  )
}

const PNG_1X1 = Uint8Array.from(
  atob(
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==',
  ),
  (c) => c.charCodeAt(0),
)

/** a PNG followed by `extra` incompressible bytes: more input chunks to inflate */
function bigPng(extra: number, seed: number): Uint8Array {
  const next = random(seed)
  const out = new Uint8Array(PNG_1X1.length + extra)
  out.set(PNG_1X1)
  for (let i = PNG_1X1.length; i < out.length; i++) out[i] = Math.floor(next() * 256)
  return out
}

/** an .odp whose slides' pictures inflate in a different order than they are read */
async function picturesOdp(): Promise<Uint8Array> {
  const ns =
    'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"' +
    ' xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0"' +
    ' xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"' +
    ' xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0"' +
    ' xmlns:presentation="urn:oasis:names:tc:opendocument:xmlns:presentation:1.0"' +
    ' xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0"' +
    ' xmlns:xlink="http://www.w3.org/1999/xlink"'
  const picture = (href: string, y: string): string =>
    `<draw:frame svg:x="1cm" svg:y="${y}" svg:width="4cm" svg:height="3cm">` +
    `<draw:image xlink:href="${href}"/></draw:frame>`
  const slides = [
    ['Pictures/big.png', 'Pictures/small.png', 'Pictures/mid.png'],
    ['Pictures/small2.png', 'Pictures/big.png'],
    ['Pictures/missing.png', 'Pictures/mid.png'],
  ]
    .map(
      (hrefs) =>
        '<draw:page draw:master-page-name="Default">' +
        hrefs.map((href, i) => picture(href, `${i + 1}cm`)).join('') +
        '</draw:page>',
    )
    .join('')
  const zip = new JSZip()
  zip.file('mimetype', 'application/vnd.oasis.opendocument.presentation', { compression: 'STORE' })
  zip.file(
    'content.xml',
    `<?xml version="1.0" encoding="UTF-8"?><office:document-content ${ns}><office:body>` +
      `<office:presentation>${slides}</office:presentation></office:body></office:document-content>`,
  )
  zip.file(
    'styles.xml',
    `<?xml version="1.0" encoding="UTF-8"?><office:document-styles ${ns}><office:automatic-styles>` +
      '<style:page-layout style:name="PM1"><style:page-layout-properties fo:page-width="25.4cm" fo:page-height="19.05cm"/></style:page-layout>' +
      '</office:automatic-styles><office:master-styles><style:master-page style:name="Default" style:page-layout-name="PM1"/>' +
      '</office:master-styles></office:document-styles>',
  )
  zip.file('Pictures/big.png', bigPng(70000, 1), { compression: 'DEFLATE' })
  zip.file('Pictures/mid.png', bigPng(20000, 2), { compression: 'DEFLATE' })
  zip.file('Pictures/small.png', PNG_1X1, { compression: 'DEFLATE' })
  zip.file('Pictures/small2.png', bigPng(10, 3), { compression: 'STORE' })
  return zip.generateAsync({ type: 'uint8array' })
}

describe('ODF packages and conversions as before', () => {
  it('loads real documents and damaged copies into the same package', async () => {
    for (const [name, bytes] of fixtures()) {
      const paths = Object.keys((await JSZip.loadAsync(bytes)).files).concat([
        'missing.png',
        '%50ictures/x',
        '%E0%A4%A',
      ])
      for (let seed = 0; seed <= 20; seed++) {
        const input = seed === 0 ? bytes : damaged(bytes, seed)
        expect(
          await loadOutcome(() => loadOdfPackage(input.slice()), paths),
          `${name} #${seed}`,
        ).toBe(await loadOutcome(() => referenceOdf.loadOdfPackage(input.slice()), paths))
      }
    }
  }, 120_000)

  it('converts real documents and damaged copies to the same parts and errors', async () => {
    const { mine, reference } = await converters()
    for (const [name, bytes] of fixtures()) {
      for (let seed = 0; seed <= 12; seed++) {
        const input = seed === 0 ? bytes : damaged(bytes, seed + 100)
        expect(await convert(mine, name, input), `${name} #${seed}`).toBe(
          await convert(reference, name, input),
        )
      }
    }
  }, 300_000)

  it('places pictures that finish inflating out of order where the old reader did', async () => {
    const { mine, reference } = await converters()
    const odp = await picturesOdp()
    const before = await convert(reference, 'pictures.odp', odp)
    expect(before.startsWith('ok ')).toBe(true)
    // the pictures are added as their reads finish, small ones first: without
    // the turns odf.ts waits, the media and relationships come out reordered
    expect(await convert(mine, 'pictures.odp', odp)).toBe(before)
  }, 60_000)
})
