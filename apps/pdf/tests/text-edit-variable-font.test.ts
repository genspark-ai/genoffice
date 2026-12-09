// @vitest-environment node
import { readFileSync } from 'node:fs'
import { resolve } from 'node:path'
import { PDFDict, PDFDocument, PDFName, PDFRawStream, decodePDFRawStream } from 'pdf-lib'
import type { PDFRef } from 'pdf-lib'
import { afterEach, describe, expect, it, vi } from 'vitest'
import { tableOffset } from '../src/main/font-cmap'
import type { AxisPin } from '../src/main/font-instance'
import { isItalicFace, renameInstance, variationFor } from '../src/main/font-instance'
import { subsetTtf } from '../src/main/font-subset'
import { applyTextEdits, loadPdfium } from '../src/main/text-edit'
import { systemFontId } from '../src/shared/ipc'
import type { TextEditInput } from '../src/shared/ipc'

const VF_PATH = resolve(__dirname, '../../docs/src/renderer/fonts/MonaspaceNeon-VF.ttf')

const installed = vi.hoisted(() => ({ withoutSlant: false, italicSibling: false, none: false }))

// The family is "installed" only as one variable file, as Inter is from rsms.me —
// optionally one without a slant axis (an upright-only variable file)
vi.mock('../src/main/font-locate', async () => {
  const { readFileSync: read } = await import('node:fs')
  const { resolve: res } = await import('node:path')
  const vf = () => {
    const bytes = read(res(__dirname, '../../docs/src/renderer/fonts/MonaspaceNeon-VF.ttf'))
    if (installed.withoutSlant) {
      // Rename the axis: hb then pins an unknown axis at its default, no lean left
      const at = bytes.indexOf(Buffer.from('slnt', 'latin1'), bytes.indexOf('fvar') + 16)
      bytes.write('xslt', bytes.indexOf('slnt', at), 'latin1')
    }
    return bytes
  }
  return {
    // As the real index: the variable file answers to its family name only — a
    // static instance's "Monaspace Neon SemiBold" or PS name "…-SemiBold" miss.
    // With an italic sibling file installed, a weight-only want ties the two and
    // the index may hand back the italic one; Regular or Italic in the want decide.
    findSystemFont: (ps: string, family: string) => {
      if (installed.none) return null
      if (family.toLowerCase().replace(/[^a-z]/g, '') !== 'monaspaceneon') return null
      if (!installed.italicSibling || /regular/i.test(ps)) return vf()
      const italic = vf()
      const head = italic.indexOf('head', 12)
      const at = italic.readUInt32BE(head + 8)
      italic.writeUInt16BE(italic.readUInt16BE(at + 44) | 0x2, at + 44)
      return italic
    },
    findFontCovering: () => null,
    isTruetype: (bytes: Buffer) => bytes.readUInt32BE(0) !== 0x4f54544f,
  }
})
vi.mock('../src/main/font-subset', async (importOriginal) => {
  const real = await importOriginal<typeof import('../src/main/font-subset')>()
  return { ...real, subsetTtf: vi.fn(real.subsetTtf) }
})
afterEach(() => {
  installed.withoutSlant = false
  installed.italicSibling = false
  installed.none = false
  vi.mocked(subsetTtf).mockClear()
})

/** One-page PDF drawing `text` in a static subset of the variable face at the style
    `ps` names, holding only that text's glyphs — what an exported PDF carries */
const runIn = (ps: string, text: string) => runsIn([{ ps, text }])

/** One line of consecutive runs, each in its own face (one text object apiece) */
async function runsIn(runs: { ps: string; text: string }[]) {
  const doc = await PDFDocument.create()
  const page = doc.addPage([595, 842])
  const ctx = doc.context
  const fonts = new Map<string, PDFRef>()
  for (const [i, { ps, text }] of runs.entries()) fonts.set(`F${i}`, await embedFace(ctx, ps, text))
  page.node.setFontDictionary(PDFName.of('F0'), fonts.get('F0')!)
  for (let i = 1; i < runs.length; i++)
    page.node.setFontDictionary(PDFName.of(`F${i}`), fonts.get(`F${i}`)!)
  let x = 50
  const ops = runs.map(({ text }, i) => {
    const op = `BT /F${i} 14 Tf ${x} 700 Td (${text}) Tj ET`
    x += text.length * 8.4
    return op
  })
  const content = ctx.flateStream(ops.join('\n'))
  page.node.set(PDFName.of('Contents'), ctx.register(content))
  vi.mocked(subsetTtf).mockClear()
  return doc.save({ useObjectStreams: false })
}

/** A TrueType font dict for `text` in the face `ps` names */
async function embedFace(ctx: PDFDocument['context'], ps: string, text: string) {
  const vf = readFileSync(VF_PATH)
  const program = renameInstance(await subsetTtf(vf, text, variationFor(vf, ps)), ps)
  const file = ctx.flateStream(program, { Length1: program.length })
  const descriptor = ctx.obj({
    Type: 'FontDescriptor',
    FontName: ps,
    Flags: 32,
    FontBBox: [0, -250, 600, 900],
    ItalicAngle: 0,
    Ascent: 900,
    Descent: -250,
    CapHeight: 700,
    StemV: 120,
    FontFile2: ctx.register(file),
  })
  const font = ctx.obj({
    Type: 'Font',
    Subtype: 'TrueType',
    BaseFont: ps,
    FirstChar: 32,
    LastChar: 126,
    Widths: Array.from({ length: 95 }, () => 600),
    Encoding: 'WinAnsiEncoding',
    FontDescriptor: ctx.register(descriptor),
  })
  return ctx.register(font)
}

/** Every embedded TrueType program in the file (each descriptor's FontFile2) */
async function fontPrograms(bytes: Uint8Array): Promise<Buffer[]> {
  const doc = await PDFDocument.load(bytes)
  const out: Buffer[] = []
  for (const [, obj] of doc.context.enumerateIndirectObjects()) {
    if (!(obj instanceof PDFDict)) continue
    const file = obj.lookupMaybe(PDFName.of('FontFile2'), PDFRawStream)
    if (file) out.push(Buffer.from(decodePDFRawStream(file).decode()))
  }
  return out
}

const weightClass = (font: Buffer) => font.readUInt16BE(tableOffset(font, 'OS/2') + 4)

/** The font program the edit added (pdfium writes it without a cmap) */
async function rebuiltFace(before: Uint8Array, edit: Partial<TextEditInput>): Promise<Buffer> {
  const result = await applyTextEdits(before, [
    {
      pageIndex: 0,
      rect: [45, 694, 130, 718],
      oldText: 'Hello',
      newText: 'Hello jump',
      fontSize: 14,
      ...edit,
    },
  ])
  expect(result.skipped).toEqual([])
  const old = await fontPrograms(before)
  const added = (await fontPrograms(result.bytes)).filter((p) => !old.some((b) => b.equals(p)))
  expect(added).toHaveLength(1)
  return added[0]!
}

/** Axis pins of every subset the rebuild asked for, by tag */
const pinsAsked = () =>
  vi
    .mocked(subsetTtf)
    .mock.calls.map(([, , pins]) =>
      Object.fromEntries(((pins ?? []) as AxisPin[]).map((p) => [p.tag, p.value])),
    )

describe('rebuilding a run whose installed face is one variable file', () => {
  it('keeps a SemiBold run SemiBold', async () => {
    // j, u, m, p are not in the embedded subset: the rebuild must fetch the installed
    // face, which is the variable file — its default instance would draw Regular
    const face = await rebuiltFace(await runIn('MonaspaceNeon-SemiBold', 'Hello'), {})
    expect(tableOffset(face, 'fvar')).toBe(-1)
    expect(weightClass(face)).toBe(600)
  })

  it('names the instance after its style, so the next edit keeps the weight too', async () => {
    const first = await applyTextEdits(await runIn('MonaspaceNeon-SemiBold', 'Hello'), [
      {
        pageIndex: 0,
        rect: [45, 694, 130, 718],
        oldText: 'Hello',
        newText: 'Hello jump',
        fontSize: 14,
      },
    ])
    expect(first.skipped).toEqual([])
    // The BaseFont names the weight drawn, not the variable file's own "…-Regular"
    expect(Buffer.from(first.bytes).toString('latin1')).toMatch(/MonaspaceNeon-SemiBold/)
    expect(Buffer.from(first.bytes).toString('latin1')).not.toMatch(/MonaspaceNeon\w*-Regular/)
    // A second edit reads the run's font back: w, x, z are in no subset so far
    const face = await rebuiltFace(first.bytes, {
      oldText: 'Hello jump',
      newText: 'Hello jump wxz',
    })
    expect(weightClass(face)).toBe(600)
  })

  it('keeps an upright run upright when the family also installs an italic file', async () => {
    installed.italicSibling = true
    const face = await rebuiltFace(await runIn('MonaspaceNeon-SemiBold', 'Hello'), {})
    expect(weightClass(face)).toBe(600)
    expect(isItalicFace(face)).toBe(false)
  })

  it('draws an italic toggle on a Bold run Bold and slanted through the slant axis', async () => {
    const face = await rebuiltFace(await runIn('MonaspaceNeon-Bold', 'Hello'), {
      newItalic: true,
    })
    expect(weightClass(face)).toBe(700)
    expect(pinsAsked()).toEqual([expect.objectContaining({ wght: 700, slnt: -11 })])
  })

  it('keeps the weight of a Bold run when the file has no slant to give it', async () => {
    installed.withoutSlant = true
    const face = await rebuiltFace(await runIn('MonaspaceNeon-Bold', 'Hello'), {
      newItalic: true,
    })
    expect(weightClass(face)).toBe(700)
    expect(pinsAsked().every((p) => p.wght === 700)).toBe(true)
  })
})

describe('an installed family picked from the font menu', () => {
  it('draws Bold from the family itself, not a stroke over Regular', async () => {
    const before = await runIn('MonaspaceNeon-Regular', 'Hello')
    const result = await applyTextEdits(before, [
      {
        pageIndex: 0,
        rect: [45, 694, 130, 718],
        oldText: 'Hello',
        newText: 'Hello jump',
        fontSize: 14,
        newFont: systemFontId('Monaspace Neon'),
        newBold: true,
      },
    ])
    expect(result.skipped).toEqual([])
    expect(pinsAsked()).toEqual([expect.objectContaining({ wght: 700 })])
    // A real bold face: the rebuilt run is filled, not stroked over (mode 2)
    expect((await objectDrawing(result.bytes, 'jump'))?.mode).toBe(0)
    const face = await rebuiltFace(before, {
      newFont: systemFontId('Monaspace Neon'),
      newBold: true,
    })
    expect(weightClass(face)).toBe(700)
  })

  it('draws the family Regular when no toggle asks for weight', async () => {
    const face = await rebuiltFace(await runIn('MonaspaceNeon-Bold', 'Hello'), {
      newFont: systemFontId('Monaspace Neon'),
    })
    expect(weightClass(face)).toBe(400)
  })
})

/** BaseFont of the text object drawing `needle` on page 1 */
const faceDrawing = async (bytes: Uint8Array, needle: string): Promise<string | null> =>
  (await objectDrawing(bytes, needle))?.font ?? null

/** BaseFont and text render mode of the text object drawing `needle` on page 1 */
async function objectDrawing(
  bytes: Uint8Array,
  needle: string,
): Promise<{ font: string; mode: number } | null> {
  const m = await loadPdfium()
  const ptr = m._malloc(bytes.length)
  m.HEAPU8.set(bytes, ptr)
  const doc = m._FPDF_LoadMemDocument(ptr, bytes.length, 0)
  const page = m._FPDF_LoadPage(doc, 0)
  const textPage = m._FPDFText_LoadPage(page)
  const str = (read: (b: number, l: number) => number, utf16 = false) => {
    const n = read(0, 0)
    if (n <= (utf16 ? 2 : 1)) return ''
    const b = m._malloc(n)
    read(b, n)
    const raw = Buffer.from(m.HEAPU8.subarray(b, b + n - (utf16 ? 2 : 1)))
    m._free(b)
    return utf16 ? raw.toString('utf16le') : raw.toString()
  }
  try {
    for (let i = 0; i < m._FPDFPage_CountObjects(page); i++) {
      const obj = m._FPDFPage_GetObject(page, i)
      if (m._FPDFPageObj_GetType(obj) !== 1) continue
      const text = str((b, l) => m._FPDFTextObj_GetText(obj, textPage, b, l), true)
      if (!text.includes(needle)) continue
      const font = m._FPDFTextObj_GetFont(obj)
      return {
        font: str((b, l) => m._FPDFFont_GetBaseFontName(font, b, l)),
        mode: m._FPDFTextObj_GetTextRenderMode(obj),
      }
    }
    return null
  } finally {
    m._FPDFText_ClosePage(textPage)
    m._FPDF_ClosePage(page)
    m._FPDF_CloseDocument(doc)
    m._free(ptr)
  }
}

describe('typing inside a run that mixes faces', () => {
  it('draws the typed text in the face of the text before it, not the run anchor', async () => {
    // "Hello" Bold leads the line (the rebuild anchor); " world" is Regular
    const before = await runsIn([
      { ps: 'MonaspaceNeon-Bold', text: 'Hello' },
      { ps: 'MonaspaceNeon-Regular', text: ' world' },
    ])
    const result = await applyTextEdits(before, [
      {
        pageIndex: 0,
        rect: [45, 694, 200, 718],
        oldText: 'Hello world',
        newText: 'Hello worldjq',
        fontSize: 14,
      },
    ])
    expect(result.skipped).toEqual([])
    expect(await faceDrawing(result.bytes, 'jq')).toBe('MonaspaceNeon-Regular')
  })

  it("leaves the text to the run's own face when the neighbour's cannot draw it", async () => {
    installed.none = true
    // H and e are in the Bold subset only, and nothing is installed: the Regular
    // neighbour cannot draw them, the run's Bold face can — no generic fallback
    const before = await runsIn([
      { ps: 'MonaspaceNeon-Bold', text: 'Hello ' },
      { ps: 'MonaspaceNeon-Regular', text: 'world' },
    ])
    const result = await applyTextEdits(before, [
      {
        pageIndex: 0,
        rect: [45, 694, 200, 718],
        oldText: 'Hello world',
        newText: 'Hello worldHHe',
        fontSize: 14,
      },
    ])
    expect(result.skipped).toEqual([])
    expect(await faceDrawing(result.bytes, 'HHe')).toBe('MonaspaceNeon-Bold')
  })
})

/** Page-space x of the first `ch` in page 1's text */
async function originOf(bytes: Uint8Array, ch: string): Promise<number | null> {
  const m = await loadPdfium()
  const ptr = m._malloc(bytes.length)
  m.HEAPU8.set(bytes, ptr)
  const doc = m._FPDF_LoadMemDocument(ptr, bytes.length, 0)
  const page = m._FPDF_LoadPage(doc, 0)
  const textPage = m._FPDFText_LoadPage(page)
  const xy = m._malloc(16)
  try {
    const n = m._FPDFText_CountChars(textPage)
    const buf = m._malloc((n + 1) * 2)
    m._FPDFText_GetText(textPage, 0, n, buf)
    const text = Buffer.from(m.HEAPU8.subarray(buf, buf + n * 2)).toString('utf16le')
    m._free(buf)
    const i = text.indexOf(ch)
    if (i < 0 || !m._FPDFText_GetCharOrigin(textPage, i, xy, xy + 8)) return null
    return m.HEAPF64[xy >> 3]!
  } finally {
    m._free(xy)
    m._FPDFText_ClosePage(textPage)
    m._FPDF_ClosePage(page)
    m._FPDF_CloseDocument(doc)
    m._free(ptr)
  }
}

describe('a kept object that draws its own trailing space', () => {
  it('leaves the next word where it was when text is typed after it', async () => {
    // Producers split "Date paid" into "Date " (space and all) and "paid"
    const before = await runsIn([
      { ps: 'MonaspaceNeon-Medium', text: 'Date ' },
      { ps: 'MonaspaceNeon-Medium', text: 'paid' },
    ])
    const result = await applyTextEdits(before, [
      {
        pageIndex: 0,
        rect: [45, 694, 200, 718],
        oldText: 'Date paid',
        newText: 'Date paid jq',
        fontSize: 14,
      },
    ])
    expect(result.skipped).toEqual([])
    const was = await originOf(before, 'p')
    expect(was).not.toBeNull()
    expect(await originOf(result.bytes, 'p')).toBeCloseTo(was!, 1)
  })
})

/** A box of stacked lines, one text object per line, each in its own face */
async function linesIn(lines: { ps: string; text: string; y: number }[]) {
  const doc = await PDFDocument.create()
  const page = doc.addPage([595, 842])
  const ctx = doc.context
  for (const [i, { ps, text }] of lines.entries())
    page.node.setFontDictionary(PDFName.of(`F${i}`), await embedFace(ctx, ps, text))
  const ops = lines.map(({ text, y }, i) => `BT /F${i} 14 Tf 50 ${y} Td (${text}) Tj ET`)
  page.node.set(PDFName.of('Contents'), ctx.register(ctx.flateStream(ops.join('\n'))))
  vi.mocked(subsetTtf).mockClear()
  return doc.save({ useObjectStreams: false })
}

describe('a box whose lines are in different faces', () => {
  // "Bill to" SemiBold leads the box (the rebuild anchor) over a Regular address
  const billTo = () =>
    linesIn([
      { ps: 'MonaspaceNeon-SemiBold', text: 'Bill to', y: 700 },
      { ps: 'MonaspaceNeon-Regular', text: 'Jane Example', y: 683 },
    ])
  const boxEdit = (newText: string, extra: Partial<TextEditInput> = {}): TextEditInput => ({
    pageIndex: 0,
    rect: [45, 678, 200, 714],
    oldText: 'Bill to Jane Example',
    newText,
    fontSize: 14,
    origin: [50, 700],
    lineLeading: 17,
    ...extra,
  })
  const apply = async (edit: TextEditInput) => {
    const result = await applyTextEdits(await billTo(), [edit])
    expect(result.skipped).toEqual([])
    return result.bytes
  }

  it('saves an edited address line in its own face, not the heading above', async () => {
    const bytes = await apply(boxEdit('Bill to\nJane Sample'))
    expect(await faceDrawing(bytes, 'Sample')).toBe('MonaspaceNeon-Regular')
    expect(await faceDrawing(bytes, 'Bill')).toBe('MonaspaceNeon-SemiBold')
  })

  it('keeps each line in its own face when the box is redrawn whole', async () => {
    // a size for the whole box takes the full-redraw path
    const bytes = await apply(boxEdit('Bill to\nJane Sample', { newFontSize: 14 }))
    expect(await faceDrawing(bytes, 'Sample')).toBe('MonaspaceNeon-Regular')
    expect(await faceDrawing(bytes, 'Bill')).toBe('MonaspaceNeon-SemiBold')
  })

  it('keeps each word in its own face when a narrower box re-wraps the lines', async () => {
    // the width handles: "to" leaves the heading's line for the address's
    const bytes = await apply(boxEdit('Bill\nto Jane Example', { newFontSize: 14 }))
    expect(await faceDrawing(bytes, 'Bill')).toBe('MonaspaceNeon-SemiBold')
    expect(await faceDrawing(bytes, 'to')).toBe('MonaspaceNeon-SemiBold')
    expect(await faceDrawing(bytes, 'Jane')).toBe('MonaspaceNeon-Regular')
  })

  it('draws the whole box in the face the user picks for it', async () => {
    const bytes = await apply(boxEdit('Bill to\nJane Example', { newBold: true }))
    expect(await faceDrawing(bytes, 'Jane')).not.toBe('MonaspaceNeon-Regular')
  })
})
