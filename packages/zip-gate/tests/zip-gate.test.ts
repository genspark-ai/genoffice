import JSZip from 'jszip'
import { deflateRawSync } from 'node:zlib'
import { describe, expect, it } from 'vitest'
import {
  assertDeclaredSizesWithinLimits,
  assertZipInflatesWithinLimits,
  DEFAULT_ZIP_LIMITS,
  inflateRawWithinCap,
  inflateZipWithinLimits,
  type DeclaredPart,
} from '../src/index'

const KB = 1024
const MB = 1024 * KB

/** Small budgets so the tests stay fast; the shape of the check is the point. */
const LIMITS = { maxParts: 100, maxPartBytes: 2 * MB, maxTotalBytes: 8 * MB } as const

const NAME = 'word/document.xml'

/** A valid one-part archive whose real payload is `realBytes`, with the
 *  central directory's declared uncompressed size rewritten to `declares`. */
async function onePart(
  realBytes: number,
  declares: number,
  opts?: { method?: 'store'; name?: string },
): Promise<Buffer> {
  const zip = new JSZip()
  const name = opts?.name ?? NAME
  const content =
    opts?.method === 'store'
      ? zip.file(name, Buffer.alloc(realBytes), { compression: 'STORE' })
      : zip.file(name, Buffer.alloc(realBytes))
  void content
  const bytes = (await zip.generateAsync({ type: 'nodebuffer' })) as Buffer
  // rewrite the *file* entry's declared size (JSZip also emits an auto-created
  // directory entry whose central record comes first)
  const centralName = bytes.lastIndexOf(Buffer.from(name))
  bytes.writeUInt32LE(declares, centralName - 46 + 24)
  return bytes
}

describe('assertZipInflatesWithinLimits', () => {
  it('refuses a part that declares less than it inflates to', async () => {
    // The #759 case: megabytes behind a 300-byte declaration. Every declared
    // number is inside the limits, so only inflating can find out.
    const archive = await onePart(1024 * KB, 300)
    await expect(assertZipInflatesWithinLimits(archive, LIMITS)).rejects.toThrow(
      new RegExp(
        `part ${NAME.replace(/\//g, '\\/')} declares 300 uncompressed bytes but inflates past that`,
      ),
    )
  })

  it('catches the lie at the declared size, not at the payload', async () => {
    const archive = await onePart(1024 * KB, 300)
    const before = process.memoryUsage().rss
    await expect(assertZipInflatesWithinLimits(archive, LIMITS)).rejects.toThrow(/inflates past/)
    // The budget is one byte past the claim, so nothing near the payload size
    // is ever allocated.
    expect(process.memoryUsage().rss - before).toBeLessThan(16 * MB)
  })

  it('accepts an honest part, and a stored part that tells the truth', async () => {
    await expect(
      assertZipInflatesWithinLimits(await onePart(300, 300), LIMITS),
    ).resolves.toBeUndefined()
    await expect(
      assertZipInflatesWithinLimits(
        await onePart(64 * KB, 64 * KB, { method: 'store', name: 'word/media/image1.png' }),
        LIMITS,
      ),
    ).resolves.toBeUndefined()
  })

  it('refuses an empty directory planted in the archive comment', async () => {
    const good = await onePart(1024 * KB, 300)
    const eocd = good.length - 22
    const fake = Buffer.from('PK\u0005\u0006' + '\u0000'.repeat(18), 'latin1')
    const commented = Buffer.concat([good, fake])
    commented.writeUInt16LE(fake.length, eocd + 20)
    await expect(assertZipInflatesWithinLimits(commented, LIMITS)).rejects.toThrow(/no entries/)
  })

  it('checks the directory a reader uses when a comment swallows a second archive', async () => {
    // JSZip reads the last record, which here belongs to the lying archive
    const honest = await onePart(300, 300, { method: 'store' })
    const liar = 'word/media/big.bin'
    const zip = new JSZip()
    zip.file(liar, Buffer.alloc(1024 * KB), { compression: 'DEFLATE' })
    const lying = (await zip.generateAsync({ type: 'nodebuffer' })) as Buffer
    lying.writeUInt32LE(300, lying.lastIndexOf(Buffer.from(liar)) - 46 + 24)
    const tail = Buffer.concat([lying, Buffer.from([0])])
    const decoy = Buffer.concat([honest, tail])
    decoy.writeUInt16LE(tail.length, honest.length - 22 + 20)
    expect(Object.keys((await JSZip.loadAsync(decoy)).files)).toContain(liar)
    await expect(assertZipInflatesWithinLimits(decoy, LIMITS)).rejects.toThrow()
  })

  it('accepts an honest archive followed by stray bytes', async () => {
    const padded = Buffer.concat([await onePart(300, 300, { method: 'store' }), Buffer.from([0])])
    await expect(assertZipInflatesWithinLimits(padded, LIMITS)).resolves.toBeUndefined()
  })

  it('accepts an honest archive that has a comment', async () => {
    const good = await onePart(300, 300, { method: 'store' })
    const eocd = good.length - 22
    const comment = Buffer.from('genoffice', 'utf8')
    const commented = Buffer.concat([good, comment])
    commented.writeUInt16LE(comment.length, eocd + 20)
    await expect(assertZipInflatesWithinLimits(commented, LIMITS)).resolves.toBeUndefined()
  })

  it('refuses a stored part that holds more bytes than it declares', async () => {
    await expect(
      assertZipInflatesWithinLimits(await onePart(64 * KB, 300, { method: 'store' }), LIMITS),
    ).rejects.toThrow(/inflates past that/)
  })

  it('rejects oversized declarations before inflating anything', async () => {
    const big = await onePart(300, LIMITS.maxPartBytes + 1)
    await expect(assertZipInflatesWithinLimits(big, LIMITS)).rejects.toThrow(/limit 2097152/)
  })

  it('rejects excess totals from verified lengths, not claims', async () => {
    // Two stored 3 MB parts honestly declaring 3 MB each: the verified total
    // busts the 4 MB budget even though no single part is over maxPartBytes.
    const zip = new JSZip()
    zip.file('a.bin', Buffer.alloc(3 * MB), { compression: 'STORE' })
    zip.file('b.bin', Buffer.alloc(3 * MB), { compression: 'STORE' })
    const bytes = (await zip.generateAsync({ type: 'nodebuffer' })) as Buffer
    await expect(
      assertZipInflatesWithinLimits(new Uint8Array(bytes), {
        ...LIMITS,
        maxPartBytes: 4 * MB,
        maxTotalBytes: 5 * MB,
      }),
    ).rejects.toThrow(/total uncompressed size/)
  })

  it('bounds every entry against the archive and refuses unsupported forms', async () => {
    // A declared csize past the end of the file must never reach a reader
    // that allocates from declarations.
    const good = await onePart(300, 300)
    const centralOfPart = good.lastIndexOf(Buffer.from(NAME)) - 46
    const oversized = Buffer.from(good)
    oversized.writeUInt32LE(0xffffff00, centralOfPart + 20)
    await expect(assertZipInflatesWithinLimits(oversized, LIMITS)).rejects.toThrow(
      /outside the .*-byte archive/,
    )

    // Encrypted flag in the central directory.
    const encrypted = Buffer.from(good)
    encrypted.writeUInt16LE(0x1, centralOfPart + 8)
    await expect(assertZipInflatesWithinLimits(encrypted, LIMITS)).rejects.toThrow(/encrypted/)

    // Garbage that is not a zip at all.
    await expect(assertZipInflatesWithinLimits(Buffer.from('not a zip'), LIMITS)).rejects.toThrow(
      /end of central directory/,
    )
  })

  it('keeps the default policy shared with the engines', () => {
    expect(DEFAULT_ZIP_LIMITS.maxParts).toBe(10000)
    expect(DEFAULT_ZIP_LIMITS.maxPartBytes).toBe(512 * 1024 * 1024)
    expect(DEFAULT_ZIP_LIMITS.maxTotalBytes).toBe(1.5 * 1024 * 1024 * 1024)
  })
})

describe('inflateZipWithinLimits', () => {
  it('returns every part as JSZip reads it, under its UTF-8 path', async () => {
    const zip = new JSZip()
    zip.file('ppt/slides/slide1.xml', '<p:sld>' + 'x'.repeat(100 * KB) + '</p:sld>')
    zip.file('ppt/media/ünïcode image.png', Buffer.alloc(3 * KB, 7), { compression: 'STORE' })
    zip.file('empty.txt', '')
    const bytes = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' })
    const parts = await inflateZipWithinLimits(bytes, LIMITS)
    const reread = await JSZip.loadAsync(bytes)
    const expected = Object.values(reread.files).filter((f) => !f.dir)
    expect([...parts.keys()].sort()).toEqual(expected.map((f) => f.name).sort())
    for (const file of expected) {
      expect(Buffer.from(parts.get(file.name)!)).toEqual(
        Buffer.from(await file.async('uint8array')),
      )
    }
  })

  it('applies the same limits as the gate', async () => {
    await expect(inflateZipWithinLimits(await onePart(1024 * KB, 300), LIMITS)).rejects.toThrow(
      /inflates past/,
    )
    await expect(inflateZipWithinLimits(await onePart(10, 3 * MB), LIMITS)).rejects.toThrow(
      /declares/,
    )
    await expect(
      inflateZipWithinLimits(await onePart(64, 32, { method: 'store' }), LIMITS),
    ).rejects.toThrow(/inflates past/)
    const many = new JSZip()
    for (let i = 0; i < 5; i++) many.file(`p${i}.bin`, Buffer.alloc(MB))
    const bytes = await many.generateAsync({ type: 'uint8array', compression: 'DEFLATE' })
    await expect(
      inflateZipWithinLimits(bytes, { ...LIMITS, maxTotalBytes: 3 * MB }),
    ).rejects.toThrow(/total uncompressed size/)
  })
})

describe('assertDeclaredSizesWithinLimits', () => {
  it('rejects too many parts by declared count alone', () => {
    const parts: DeclaredPart[] = Array.from({ length: LIMITS.maxParts + 1 }, (_, i) => ({
      name: `p/${i}`,
      usize: 1,
    }))
    expect(() => assertDeclaredSizesWithinLimits(parts, LIMITS)).toThrow(/parts exceeds/)
    expect(() =>
      assertDeclaredSizesWithinLimits([{ name: 'a.xml', usize: 10 }], LIMITS),
    ).not.toThrow()
  })
})

describe('inflateRawWithinCap', () => {
  it('returns the inflated bytes for an honest stream', async () => {
    const raw = deflateRawSync(Buffer.alloc(64 * KB))
    const out = await inflateRawWithinCap(raw, 128 * KB)
    expect(out).not.toBeNull()
    expect(out!.byteLength).toBe(64 * KB)
    expect(out![0]).toBe(0)
    expect(out![63 * KB]).toBe(0)
  })

  it('accepts output exactly at the cap and refuses one byte past it', async () => {
    const raw = deflateRawSync(Buffer.alloc(100))
    await expect(inflateRawWithinCap(raw, 100)).resolves.not.toBeNull()
    await expect(inflateRawWithinCap(raw, 99)).resolves.toBeNull()
  })

  it('refuses a non-finite or negative cap', async () => {
    // NaN makes `seen > maxBytes` false for every chunk, so the old gate let
    // the entire part through instead of refusing a meaningless budget
    const raw = deflateRawSync(Buffer.alloc(100))
    for (const cap of [NaN, Infinity, -Infinity, -1]) {
      await expect(inflateRawWithinCap(raw, cap)).resolves.toBeNull()
    }
  })

  it('cancels a lying stream at the cap instead of materialising the payload', async () => {
    // 1 MB of output behind a small compressed block — the serving-side twin
    // of the #759 bomb, where the caller never gate-checked the declaration.
    const raw = deflateRawSync(Buffer.alloc(1024 * KB))
    const before = process.memoryUsage().rss
    await expect(inflateRawWithinCap(raw, 128 * KB)).resolves.toBeNull()
    expect(process.memoryUsage().rss - before).toBeLessThan(32 * MB)
  })

  it('returns null for corrupt input instead of throwing', async () => {
    await expect(inflateRawWithinCap(Buffer.from('not a deflate stream'), 1024)).resolves.toBeNull()
  })
})
