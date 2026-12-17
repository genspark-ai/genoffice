/**
 * genoffice#2788: a face of a font collection is read without loading the whole
 * collection, and comes out byte for byte as the full-file extraction did.
 */
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterAll, describe, expect, it } from 'vitest'

import { extractFace, readFace } from '../src/font-locate'
import { buildSfnt } from './helpers/synthetic-font'

const dir = mkdtempSync(join(tmpdir(), 'font-face-'))
afterAll(() => rmSync(dir, { recursive: true, force: true }))

/** a face whose tables carry recognisable, odd-length bytes */
const face = (seed: number) =>
  buildSfnt([
    ['cmap', Buffer.alloc(37, seed)],
    ['head', Buffer.alloc(54, seed + 1)],
    ['name', Buffer.alloc(101, seed + 2)],
  ])

/** a 'ttcf' collection of `faces`, each after `gap` bytes of filler, table offsets relocated */
function buildTtc(faces: Buffer[], gap: number): { file: Buffer; offsets: number[] } {
  const header = Buffer.alloc(12 + 4 * faces.length)
  header.write('ttcf', 0, 'latin1')
  header.writeUInt32BE(0x00010000, 4)
  header.writeUInt32BE(faces.length, 8)
  const parts: Buffer[] = [header]
  const offsets: number[] = []
  let at = header.length
  faces.forEach((sfnt, i) => {
    parts.push(Buffer.alloc(gap, 0xee))
    at += gap
    const relocated = Buffer.from(sfnt)
    const numTables = relocated.readUInt16BE(4)
    for (let t = 0; t < numTables; t++) {
      const e = 12 + 16 * t
      relocated.writeUInt32BE(relocated.readUInt32BE(e + 8) + at, e + 8)
    }
    header.writeUInt32BE(at, 12 + 4 * i)
    offsets.push(at)
    parts.push(relocated)
    at += relocated.length
  })
  return { file: Buffer.concat(parts), offsets }
}

describe('readFace', () => {
  it('extracts each face of a collection exactly as the full-file read did', () => {
    // 4 MB of filler stands in for a large collection's other faces
    const { file, offsets } = buildTtc([face(1), face(7)], 4 * 1024 * 1024)
    const path = join(dir, 'collection.ttc')
    writeFileSync(path, file)
    for (const offset of offsets) {
      const partial = readFace(path, offset)
      expect(partial.equals(extractFace(readFileSync(path), offset))).toBe(true)
      // a standalone face: small, starting with an sfnt version, not the collection
      expect(partial.length).toBeLessThan(1024)
      expect(partial.readUInt32BE(0)).toBe(0x00010000)
    }
    // the two faces carry their own tables
    expect(readFace(path, offsets[0]!).equals(readFace(path, offsets[1]!))).toBe(false)
  })

  it('reads a plain font file whole', () => {
    const sfnt = face(3)
    const path = join(dir, 'plain.ttf')
    writeFileSync(path, sfnt)
    expect(readFace(path, 0).equals(sfnt)).toBe(true)
  })

  it('fails on a collection cut short, as a full read would', () => {
    const { file, offsets } = buildTtc([face(1)], 16)
    const path = join(dir, 'short.ttc')
    writeFileSync(path, file.subarray(0, file.length - 40))
    expect(() => readFace(path, offsets[0]!)).toThrow()
  })
})
