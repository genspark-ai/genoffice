import { describe, it, expect } from 'vitest'
import { mkdtempSync, readFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { fileURLToPath } from 'node:url'
import { dirname, join } from 'node:path'
import JSZip from 'jszip'
import { openPptx, savePptx, savePptxToFile, commitSaved, addElement } from '../src/index'

const here = dirname(fileURLToPath(import.meta.url))
const fx = (name: string) => readFileSync(join(here, 'fixtures', name))
const out = () => join(mkdtempSync(join(tmpdir(), 'save-stream-')), 'out.pptx')

describe('savePptxToFile', () => {
  it('writes a package that reopens with the same slides as the in-memory save', async () => {
    const opened = await openPptx(fx('01_standard_business.pptx'))
    const target = out()
    await savePptxToFile(opened, target)

    const fromDisk = await openPptx(readFileSync(target))
    const fromMemory = await openPptx(
      await savePptx(await openPptx(fx('01_standard_business.pptx'))),
    )
    expect(fromDisk.deck.slides.length).toBe(fromMemory.deck.slides.length)
    expect([...fromDisk.archive.entries.keys()].sort()).toEqual(
      [...fromMemory.archive.entries.keys()].sort(),
    )
  })

  it('carries unsaved edits into the streamed file', async () => {
    const opened = await openPptx(fx('01_standard_business.pptx'))
    addElement(opened.deck.slides[0]!, {
      kind: 'textbox',
      offset: { x: 914400, y: 914400, cx: 6096000, cy: 914400 },
      paragraphs: [{ runs: [{ text: 'streamed edit', bold: true, fontSize: 28 }] }],
    })
    const target = out()
    await savePptxToFile(opened, target)

    const reopened = await openPptx(readFileSync(target))
    const xml = reopened.archive.readText(reopened.deck.slides[0]!.path)!
    expect(xml).toContain('streamed edit')
  })

  it('leaves media uncompressed, with no stored entry behind a data descriptor', async () => {
    const zipIn = await JSZip.loadAsync(fx('01_standard_business.pptx'))
    // incompressible on purpose: a deflated copy would not be smaller either way
    const noise = (n: number) => {
      const out = new Uint8Array(n)
      let seed = 0x2545f491
      for (let i = 0; i < n; i++) {
        seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0
        out[i] = seed >>> 24
      }
      return out
    }
    const added = {
      'ppt/media/picture.png': noise(200_000),
      'docProps/thumbnail.jpeg': noise(70_000),
      'ppt/printerSettings/printerSettings9.bin': noise(9_000),
    }
    for (const [path, bytes] of Object.entries(added)) zipIn.file(path, bytes)
    const input = await openPptx(await zipIn.generateAsync({ type: 'uint8array' }))
    const before = new Map(input.archive.entries)
    const target = out()
    await savePptxToFile(input, target)

    // the central directory: method and general-purpose flags of every entry
    const file = readFileSync(target)
    const end = file.lastIndexOf(Buffer.from('PK\x05\x06', 'latin1'))
    let at = file.readUInt32LE(end + 16)
    const entries = new Map<string, { flags: number; method: number; packed: number }>()
    for (let i = 0; i < file.readUInt16LE(end + 10); i++) {
      expect(file.readUInt32LE(at)).toBe(0x02014b50)
      const nameLen = file.readUInt16LE(at + 28)
      const name = file.toString('utf8', at + 46, at + 46 + nameLen)
      const local = file.readUInt32LE(at + 42)
      // the local header says the same as the directory
      expect(file.readUInt16LE(local + 6), name).toBe(file.readUInt16LE(at + 8))
      expect(file.readUInt16LE(local + 8), name).toBe(file.readUInt16LE(at + 10))
      entries.set(name, {
        flags: file.readUInt16LE(at + 8),
        method: file.readUInt16LE(at + 10),
        packed: file.readUInt32LE(at + 20),
      })
      at += 46 + nameLen + file.readUInt16LE(at + 30) + file.readUInt16LE(at + 32)
    }
    const streamedAndStored = [...entries].filter(([, e]) => e.method === 0 && (e.flags & 8) !== 0)
    expect(streamedAndStored.map(([name]) => name)).toEqual([])

    // not deflated again: the bytes plus the block headers, 5 per 64 KB at most
    for (const [path, bytes] of Object.entries(added)) {
      const { method, packed } = entries.get(path)!
      expect(method, path).toBe(8)
      expect(packed, path).toBeGreaterThanOrEqual(bytes.length)
      expect(packed - bytes.length, path).toBeLessThanOrEqual(5 * Math.ceil(bytes.length / 16_384))
    }
    const xml = entries.get('ppt/presentation.xml')!
    expect(xml.packed).toBeLessThan(before.get('ppt/presentation.xml')!.length)

    // every part unpacks to the bytes it had
    const saved = await openPptx(file)
    expect([...saved.archive.entries.keys()].sort()).toEqual([...before.keys()].sort())
    for (const [path, bytes] of before) {
      expect(Buffer.from(saved.archive.readBytes(path)!).equals(Buffer.from(bytes)), path).toBe(
        true,
      )
    }
  })

  it('the in-memory save stores media, with sizes in the local header', async () => {
    const bytes = Buffer.from(await savePptx(await openPptx(fx('01_standard_business.pptx'))))
    const end = bytes.lastIndexOf(Buffer.from('PK\x05\x06', 'latin1'))
    let at = bytes.readUInt32LE(end + 16)
    const stored: string[] = []
    for (let i = 0; i < bytes.readUInt16LE(end + 10); i++) {
      const nameLen = bytes.readUInt16LE(at + 28)
      const name = bytes.toString('utf8', at + 46, at + 46 + nameLen)
      expect(bytes.readUInt16LE(at + 8) & 8, name).toBe(0)
      if (bytes.readUInt16LE(at + 10) === 0 && !name.endsWith('/')) stored.push(name)
      at += 46 + nameLen + bytes.readUInt16LE(at + 30) + bytes.readUInt16LE(at + 32)
    }
    expect(stored).toContain('ppt/media/image1.png')
  })

  // commitSaved replaced the post-save reopen; a save snapshots the dirty slides
  // before it streams, so an edit committed after that snapshot is not in the
  // file. Clearing it anyway reported the deck clean and dropped the edit.
  it('commitSaved: an edit committed after the save snapshot stays dirty and reaches the next save', async () => {
    const opened = await openPptx(fx('01_standard_business.pptx'))
    const slide = opened.deck.slides[0]!
    addElement(slide, {
      kind: 'textbox',
      offset: { x: 914400, y: 914400, cx: 6096000, cy: 914400 },
      paragraphs: [{ runs: [{ text: 'BEFORE_SNAPSHOT' }] }],
    })
    // buildZip runs synchronously inside savePptx, so the snapshot is taken
    // before the statement below and the second edit lands after it.
    const write = savePptx(opened)
    addElement(slide, {
      kind: 'textbox',
      offset: { x: 914400, y: 2286000, cx: 6096000, cy: 914400 },
      paragraphs: [{ runs: [{ text: 'AFTER_SNAPSHOT' }] }],
    })
    await write
    commitSaved(opened)

    expect(slide.structureDirty).toBe(true)

    const reopened = await openPptx(await savePptx(opened))
    const xml = reopened.archive.readText(slide.path)!
    expect(xml).toContain('BEFORE_SNAPSHOT')
    expect(xml).toContain('AFTER_SNAPSHOT')
  })

  it('commitSaved: a slide first edited during the save is written by the next save', async () => {
    const opened = await openPptx(fx('01_standard_business.pptx'))
    const slide = opened.deck.slides[1]!
    const write = savePptx(opened)
    addElement(slide, {
      kind: 'textbox',
      offset: { x: 914400, y: 914400, cx: 6096000, cy: 914400 },
      paragraphs: [{ runs: [{ text: 'SLIDE_CLEAN_AT_SNAPSHOT' }] }],
    })
    await write
    commitSaved(opened)

    expect(slide.structureDirty).toBe(true)
    const reopened = await openPptx(await savePptx(opened))
    expect(reopened.archive.readText(slide.path)).toContain('SLIDE_CLEAN_AT_SNAPSHOT')
  })

  // commitSaved replaces the post-save reopen; a stale anchor would silently
  // revert the first edit on the second save.
  it('commitSaved: two consecutive edit+save cycles keep both edits', async () => {
    const opened = await openPptx(fx('01_standard_business.pptx'))
    const slide = opened.deck.slides[0]!
    addElement(slide, {
      kind: 'textbox',
      offset: { x: 914400, y: 914400, cx: 6096000, cy: 914400 },
      paragraphs: [{ runs: [{ text: 'FIRST_CYCLE_EDIT' }] }],
    })
    await savePptx(opened)
    commitSaved(opened)
    expect(slide.structureDirty).toBeUndefined()

    addElement(slide, {
      kind: 'textbox',
      offset: { x: 914400, y: 2286000, cx: 6096000, cy: 914400 },
      paragraphs: [{ runs: [{ text: 'SECOND_CYCLE_EDIT' }] }],
    })
    const finalBytes = await savePptx(opened)

    const reopened = await openPptx(finalBytes)
    const xml = reopened.archive.readText(slide.path)!
    expect(xml).toContain('FIRST_CYCLE_EDIT')
    expect(xml).toContain('SECOND_CYCLE_EDIT')
  })
})

describe('savePptxToFile error containment', () => {
  it('rejects instead of throwing past the caller when the target is unwritable', async () => {
    const opened = await openPptx(fx('01_standard_business.pptx'))
    let uncaught: unknown = null
    const onUncaught = (error: unknown) => {
      uncaught = error
    }
    process.on('uncaughtException', onUncaught)
    try {
      await expect(savePptxToFile(opened, '/definitely/not/a/directory/out.pptx')).rejects.toThrow()
      await new Promise((resolve) => setTimeout(resolve, 200))
    } finally {
      process.off('uncaughtException', onUncaught)
    }
    expect(uncaught).toBeNull()
  })
})
