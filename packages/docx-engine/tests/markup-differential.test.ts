/**
 * .docx parts read through the wasm core (src/xml-utils.ts) against the
 * fast-xml-parser reading it replaced (reference-xml-parser.ts): the same
 * trees, and the same throws, for every XML part of the repository's .docx
 * files, for hand-written edge cases and for damaged copies of real parts.
 */
import { readdirSync, readFileSync, statSync } from 'node:fs'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { deepXmlParser, xmlParser } from '../src/xml-utils'
import * as reference from './reference-xml-parser'

const ROOT = join(fileURLToPath(import.meta.url), '../../../..')
const SKIP = new Set(['node_modules', '.git', 'dist', 'out', 'release', 'artifacts'])

function docxFiles(): string[] {
  const out: string[] = []
  const walk = (dir: string): void => {
    for (const name of readdirSync(dir)) {
      if (SKIP.has(name)) continue
      const path = join(dir, name)
      if (statSync(path).isDirectory()) walk(path)
      else if (/\.docx$/i.test(name)) out.push(path)
    }
  }
  walk(ROOT)
  return out.sort()
}

/**
 * The tree written out without recursion (5000-deep tables are in the cases),
 * keys in insertion order, so the order of attributes and names counts too.
 */
function serialize(tree: unknown): string {
  let out = ''
  const stack: unknown[] = [tree]
  while (stack.length > 0) {
    const item = stack.pop()
    if (typeof item === 'symbol') {
      out += item.description
    } else if (Array.isArray(item)) {
      out += '['
      stack.push(Symbol(']'))
      for (let i = item.length - 1; i >= 0; i--) stack.push(item[i], Symbol(','))
    } else if (item !== null && typeof item === 'object') {
      out += '{'
      stack.push(Symbol('}'))
      const keys = Object.keys(item)
      for (let i = keys.length - 1; i >= 0; i--) {
        stack.push(
          (item as Record<string, unknown>)[keys[i]!],
          Symbol(JSON.stringify(keys[i]) + ':'),
        )
      }
    } else {
      out += JSON.stringify(item) ?? 'undefined'
    }
  }
  return out
}

function outcome(read: () => unknown): string {
  try {
    return serialize(read())
  } catch (err) {
    return 'threw: ' + (err instanceof Error ? err.message : String(err))
  }
}

function same(xml: string): void {
  expect(outcome(() => xmlParser.parse(xml))).toEqual(outcome(() => reference.xmlParser.parse(xml)))
  expect(outcome(() => deepXmlParser.parse(xml))).toEqual(
    outcome(() => reference.deepXmlParser.parse(xml)),
  )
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

const PIECES = [
  '<',
  '>',
  '/',
  '&',
  '&amp;',
  '&#65;',
  '"',
  "'",
  '<?',
  '?>',
  '<!--',
  ']]>',
  '\r',
  '\ufeff',
  ' ',
]

function damaged(xml: string, seed: number): string {
  const next = random(seed)
  let out = xml
  for (let n = 1 + Math.floor(next() * 3); n > 0; n--) {
    const at = Math.floor(next() * out.length)
    const cut = Math.floor(next() * 4)
    out = out.slice(0, at) + PIECES[Math.floor(next() * PIECES.length)] + out.slice(at + cut)
  }
  return out
}

function nested(depth: number): string {
  return '<d>'.repeat(depth) + 'x' + '</d>'.repeat(depth)
}

const EDGE_CASES = [
  '',
  ' ',
  'text only',
  '<a/>',
  '\ufeff<a/>',
  ' <a/> ',
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<a x="1">t</a>',
  '\ufeff<?xml version="1.0"?><a/>',
  '<?xml version=\'1.0\'  encoding = "UTF-8" ?>\n<a/>\n',
  '<?xml version="1.0"?><?mso-application progid="Word.Document"?>\n<a/>',
  '<?xml version="1.0"?>x<a/>',
  '<?xml version="1.0"?><a/><?tail?>',
  '<?xml version="1.0"?><a><?pi in body?></a>',
  '<?xml version="1.0"',
  '<?xml version="1.0"?><!DOCTYPE a [<!ENTITY e "x">]><a>&e;</a>',
  '<?xml?><a/>',
  '<?xml version="1.0" ?  ><a/>',
  '<?xml version="1.0"?>',
  '<a>one<!-- c -->two</a>',
  '<a>one<![CDATA[<x>]]>two</a>',
  '<a>&#65;&#x42;&amp;amp;&lt;&gt;&quot;&apos;</a>',
  '<a b="&#65;&apos;&amp;">x</a>',
  '<a b="x\ty\nz">q\r\nr\rs</a>',
  '<a><b/>tail</a>',
  '<a> <b/> </a>',
  '<a xmlns:w="u"><w:t xml:space="preserve"> x </w:t></a>',
  '<a b="1" b="2"/>',
  '<a b/>',
  '<a b=1/>',
  '<a>unclosed',
  '<a></b>',
  '</a>',
  '<a><b></a>',
  '<a>\ud800</a>',
  '<a>caf\u00e9 \u{1f600}</a>',
  '<a/><b/>',
  nested(100),
  nested(101),
  nested(102),
  nested(5000),
]

describe('.docx XML through the wasm core', () => {
  it('reads hand-written edge cases as fast-xml-parser did', () => {
    for (const xml of EDGE_CASES) same(xml)
  })

  const files = docxFiles()

  it('finds the repository .docx files', () => {
    expect(files.length).toBeGreaterThan(50)
  })

  it('reads every XML part of the repository .docx files as fast-xml-parser did', async () => {
    let parts = 0
    for (const file of files) {
      let zip: JSZip
      try {
        zip = await JSZip.loadAsync(readFileSync(file))
      } catch {
        continue // encrypted or deliberately broken
      }
      for (const entry of Object.values(zip.files)) {
        if (entry.dir || !/\.(xml|rels)$/i.test(entry.name)) continue
        const xml = await entry.async('string')
        same(xml)
        parts++
      }
    }
    expect(parts).toBeGreaterThan(500)
  }, 120_000)

  it('reads damaged copies of real parts as fast-xml-parser did', async () => {
    const zip = await JSZip.loadAsync(
      readFileSync(files.find((f) => /generated/.test(f)) ?? files[0]!),
    )
    const sources: string[] = []
    for (const entry of Object.values(zip.files)) {
      if (!entry.dir && /\.(xml|rels)$/i.test(entry.name)) sources.push(await entry.async('string'))
    }
    for (let seed = 1; seed <= 600; seed++) {
      same(damaged(sources[seed % sources.length]!, seed))
    }
  }, 120_000)
})
