import { describe, expect, it } from 'vitest'
import * as CFB from 'cfb'
import {
  hasOle2Signature,
  readPackageObject,
  rewritePackageObject,
  writePackageObject,
} from '../src/index'

const DATA = Uint8Array.from({ length: 5000 }, (_, i) => i % 251)
const MAX = 1 << 20

describe('Package object', () => {
  it('carries a file with its name and gives both back', () => {
    const bin = writePackageObject({ fileName: 'notes.txt', data: DATA })
    expect(hasOle2Signature(bin)).toBe(true)
    expect(readPackageObject(bin, MAX)).toEqual({ fileName: 'notes.txt', data: DATA })
  })

  it('is a compound file of the Package class with the two object streams', () => {
    const cfb = CFB.read(writePackageObject({ fileName: 'a.pdf', data: DATA }), { type: 'buffer' })
    expect(cfb.FileIndex[0]!.clsid).toBe('0c00030000000000c000000000000046')
    // the writing library adds a marker stream of its own, which readers of the object pass over
    expect(cfb.FileIndex.filter((e) => e.type === 2).map((e) => e.name)).toEqual(
      expect.arrayContaining(['\u0001CompObj', '\u0001Ole10Native']),
    )
    const native = Uint8Array.from(
      cfb.FileIndex.find((e) => e.name === '\u0001Ole10Native')!.content as number[],
    )
    const view = new DataView(native.buffer)
    expect(view.getUint32(0, true)).toBe(native.length - 4)
    expect(view.getUint16(4, true)).toBe(2)
    expect(String.fromCharCode(...native.subarray(6, 11))).toBe('a.pdf')
  })

  it('keeps a name outside ASCII, an empty file, and only the name of a path', () => {
    const name = '\u62a5\u544a 2026.txt'
    expect(
      readPackageObject(writePackageObject({ fileName: name, data: DATA }), MAX)?.fileName,
    ).toBe(name)
    // a character outside the basic plane is two units in every count
    const emoji = 'plan \ud83d\ude80.txt'
    expect(readPackageObject(writePackageObject({ fileName: emoji, data: DATA }), MAX)).toEqual({
      fileName: emoji,
      data: DATA,
    })
    const empty = readPackageObject(
      writePackageObject({ fileName: 'C:\\Users\\x\\empty.csv', data: new Uint8Array() }),
      MAX,
    )
    expect(empty).toEqual({ fileName: 'empty.csv', data: new Uint8Array() })
  })

  it('is null for bytes that are no Package object or are over the cap', () => {
    const bin = writePackageObject({ fileName: 'notes.txt', data: DATA })
    expect(readPackageObject(new Uint8Array([1, 2, 3]), MAX)).toBeNull()
    expect(readPackageObject(bin, 100)).toBeNull()
    const other = CFB.utils.cfb_new()
    CFB.utils.cfb_add(other, 'WordDocument', new Uint8Array(10))
    expect(
      readPackageObject(new Uint8Array(CFB.write(other, { type: 'buffer' }) as Uint8Array), MAX),
    ).toBeNull()
    // a stream cut short of the size it declares
    const cut = CFB.read(bin, { type: 'buffer' })
    const entry = cut.FileIndex.find((e) => e.name === '\u0001Ole10Native')!
    entry.content = (entry.content as Uint8Array).slice(0, 40) as never
    entry.size = 40
    expect(
      readPackageObject(new Uint8Array(CFB.write(cut, { type: 'buffer' }) as Uint8Array), MAX),
    ).toBeNull()
  })

  const nativeOf = (bin: Uint8Array) => {
    const cfb = CFB.read(bin, { type: 'buffer' })
    return Uint8Array.from(
      cfb.FileIndex.find((e) => e.name === '\u0001Ole10Native')!.content as number[],
    )
  }

  it('takes an edited file in place of the one it carries, of any length', () => {
    for (const name of ['notes.txt', 'plan \ud83d\ude80.txt']) {
      const bin = writePackageObject({ fileName: name, data: DATA })
      for (const edited of [
        Uint8Array.from({ length: 12 }, (_, i) => i),
        Uint8Array.from({ length: 9000 }, (_, i) => (i * 7) % 256),
        new Uint8Array(),
      ]) {
        const next = rewritePackageObject(bin, edited, MAX)!
        expect(readPackageObject(next, MAX)).toEqual({ fileName: name, data: edited })
        const native = nativeOf(next)
        expect(new DataView(native.buffer).getUint32(0, true)).toBe(native.length - 4)
        const cfb = CFB.read(next, { type: 'buffer' })
        expect(cfb.FileIndex[0]!.clsid).toBe('0c00030000000000c000000000000046')
        const comp = (c: CFB.CFB$Container) =>
          Array.from(c.FileIndex.find((e) => e.name === '\u0001CompObj')!.content as number[])
        expect(comp(cfb)).toEqual(comp(CFB.read(bin, { type: 'buffer' })))
      }
    }
  })

  it('keeps the label and the paths another application recorded with the file', () => {
    const z = (text: string) => [...text].map((c) => c.charCodeAt(0)).concat(0)
    const le = (n: number, bytes: number) =>
      Array.from({ length: bytes }, (_, i) => (n >>> (8 * i)) & 0xff)
    const temp = z('C:\\Temp\\notes (2).txt')
    const head = [
      ...le(2, 2),
      ...z('notes.txt'),
      ...z('C:\\work\\notes.txt'),
      ...le(0, 2),
      ...le(3, 2),
      ...le(temp.length, 4),
      ...temp,
    ]
    const body = [...head, ...le(4, 4), 1, 2, 3, 4]
    const foreign = CFB.utils.cfb_new()
    CFB.utils.cfb_add(
      foreign,
      '\u0001Ole10Native',
      Uint8Array.from([...le(body.length, 4), ...body]),
    )
    CFB.utils.cfb_add(foreign, '\u0003ObjInfo', Uint8Array.of(0x40, 0, 3, 0, 4, 0))
    const bin = new Uint8Array(CFB.write(foreign, { type: 'buffer' }) as Uint8Array)

    const edited = Uint8Array.from({ length: 6000 }, (_, i) => i % 200)
    const next = rewritePackageObject(bin, edited, MAX)!
    const native = nativeOf(next)
    expect(Array.from(native.subarray(4, 4 + head.length))).toEqual(head)
    expect(Array.from(native.subarray(4 + head.length, 8 + head.length))).toEqual(le(6000, 4))
    expect(native.length).toBe(8 + head.length + 6000)
    expect(readPackageObject(next, MAX)).toEqual({ fileName: 'notes.txt', data: edited })
    const info = CFB.read(next, { type: 'buffer' }).FileIndex.find(
      (e) => e.name === '\u0003ObjInfo',
    )!
    expect(Array.from(info.content as number[])).toEqual([0x40, 0, 3, 0, 4, 0])
  })

  it('does not rewrite bytes that are no Package object or are over the cap', () => {
    const bin = writePackageObject({ fileName: 'notes.txt', data: DATA })
    expect(rewritePackageObject(new Uint8Array([1, 2, 3]), DATA, MAX)).toBeNull()
    expect(rewritePackageObject(bin, DATA, 100)).toBeNull()
  })
})
