import { createRequire } from 'node:module'
import { createHash } from 'node:crypto'
import { mkdtempSync, readFileSync, rmSync, statSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { inflateRawSync } from 'node:zlib'
import { afterEach, describe, expect, it } from 'vitest'

const require = createRequire(import.meta.url)
const {
  updateInformationFor,
  embeddedBlockMapLength,
  readUpdateInformation,
  refreshAppImageFeedEntry,
  embedUpdateInformation,
} = require('../../../scripts/linux-appimage-update-info.cjs')
const { buildBlockMap } = require('app-builder-lib/out/targets/blockmap/blockmap')

/** ELF64 header + .upd_info + .shstrtab + section table, then a payload. */
function fakeRuntime(updInfoSize = 1024): Buffer {
  const names = Buffer.from('\0.upd_info\0.shstrtab\0', 'latin1')
  const updOff = 64
  const strOff = updOff + updInfoSize
  const shoff = strOff + names.length
  const buf = Buffer.alloc(shoff + 3 * 64)
  buf.writeUInt32BE(0x7f454c46, 0)
  buf[4] = 2
  buf[5] = 1
  buf.writeBigUInt64LE(BigInt(shoff), 0x28)
  buf.writeUInt16LE(64, 0x3a)
  buf.writeUInt16LE(3, 0x3c)
  buf.writeUInt16LE(2, 0x3e)
  names.copy(buf, strOff)
  const section = (i: number, nameOff: number, off: number, size: number) => {
    buf.writeUInt32LE(nameOff, shoff + i * 64)
    buf.writeBigUInt64LE(BigInt(off), shoff + i * 64 + 0x18)
    buf.writeBigUInt64LE(BigInt(size), shoff + i * 64 + 0x20)
  }
  section(1, 1, updOff, updInfoSize)
  section(2, 11, strOff, names.length)
  return buf
}

const dirs: string[] = []
async function fakeAppImage(name: string, runtime = fakeRuntime()) {
  const dir = mkdtempSync(join(tmpdir(), 'appimage-upd-'))
  dirs.push(dir)
  const file = join(dir, name)
  const payload = Buffer.alloc(300_000)
  for (let i = 0; i < payload.length; i++) payload[i] = (i * 2654435761) >>> 24
  writeFileSync(file, Buffer.concat([runtime, payload]))
  const feed = await buildBlockMap(file, 'deflate')
  return { file, feed, bodySize: runtime.length + payload.length }
}
afterEach(() => {
  for (const d of dirs.splice(0)) rmSync(d, { recursive: true, force: true })
})

describe('linux-appimage-update-info', () => {
  it('names the zsync asset of the matching arch', () => {
    expect(updateInformationFor('GenOffice-0.14.835.AppImage')).toBe(
      'gh-releases-zsync|genspark-ai|genoffice|latest|GenOffice-*.AppImage.zsync',
    )
    expect(updateInformationFor('GenOffice-0.14.835-arm64.AppImage')).toBe(
      'gh-releases-zsync|genspark-ai|genoffice|latest|GenOffice-*-arm64.AppImage.zsync',
    )
  })

  it('writes the section and leaves a block map that matches the final file', async () => {
    const { file, feed: before, bodySize } = await fakeAppImage('GenOffice-1.2.3.AppImage')
    const info = updateInformationFor('GenOffice-1.2.3.AppImage')
    const feed = await embedUpdateInformation(file, info, buildBlockMap)

    expect(readUpdateInformation(file)).toBe(info)
    const bytes = readFileSync(file)
    expect(feed.size).toBe(bytes.length)
    expect(feed.sha512).toBe(createHash('sha512').update(bytes).digest('base64'))
    expect(feed.sha512).not.toBe(before.sha512)
    expect(embeddedBlockMapLength(file)).toBe(feed.blockMapSize + 4)

    // what electron-updater reads: the trailing map describes every byte before it
    const mapEnd = bytes.length - 4
    const map = JSON.parse(
      inflateRawSync(bytes.subarray(mapEnd - feed.blockMapSize, mapEnd)).toString(),
    )
    const sizes: number[] = map.files[0].sizes
    expect(sizes.reduce((a, b) => a + b, 0)).toBe(bodySize)
    const fresh = join(file, '..', 'fresh')
    writeFileSync(fresh, bytes.subarray(0, bodySize))
    await buildBlockMap(fresh, 'deflate')
    expect(readFileSync(fresh).equals(bytes)).toBe(true)
  })

  it('is stable when run twice', async () => {
    const { file } = await fakeAppImage('GenOffice-1.2.3.AppImage')
    const info = updateInformationFor('GenOffice-1.2.3.AppImage')
    const first = await embedUpdateInformation(file, info, buildBlockMap)
    const second = await embedUpdateInformation(file, info, buildBlockMap)
    expect(second).toEqual(first)
    expect(statSync(file).size).toBe(first.size)
  })

  it('refuses a file without an embedded block map or with a short section', async () => {
    const { file } = await fakeAppImage('GenOffice-1.2.3.AppImage', fakeRuntime(16))
    await expect(
      embedUpdateInformation(file, updateInformationFor('x.AppImage'), buildBlockMap),
    ).rejects.toThrow(/does not fit/)
    const bare = join(file, '..', 'bare.AppImage')
    writeFileSync(bare, Buffer.concat([fakeRuntime(), Buffer.alloc(5000, 7)]))
    expect(() => embeddedBlockMapLength(bare)).toThrow()
  })

  it('rewrites only the AppImage entry and the legacy top-level sha512', () => {
    const yml = [
      'version: 1.2.3',
      'files:',
      '  - url: GenOffice-1.2.3.AppImage',
      '    sha512: OLD',
      '    size: 10',
      '    blockMapSize: 2',
      '  - url: genoffice_1.2.3_amd64.deb',
      '    sha512: DEB',
      '    size: 20',
      'path: GenOffice-1.2.3.AppImage',
      'sha512: OLD',
      "releaseDate: '2026-01-01T00:00:00.000Z'",
      '',
    ].join('\n')
    const out = refreshAppImageFeedEntry(yml, 'GenOffice-1.2.3.AppImage', {
      sha512: 'NEW',
      size: 11,
      blockMapSize: 3,
    })
    expect(out).toBe(
      yml
        .replace(
          '    sha512: OLD\n    size: 10\n    blockMapSize: 2',
          '    sha512: NEW\n    size: 11\n    blockMapSize: 3',
        )
        .replace('\nsha512: OLD', '\nsha512: NEW'),
    )
    expect(
      refreshAppImageFeedEntry(yml, 'Other.AppImage', { sha512: 'N', size: 1, blockMapSize: 1 }),
    ).toBe(yml)
  })
})
