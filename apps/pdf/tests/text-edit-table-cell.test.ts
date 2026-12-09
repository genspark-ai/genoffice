// @vitest-environment node
import { PDFDocument, PDFName, StandardFonts } from 'pdf-lib'
import { describe, expect, it } from 'vitest'
import { applyTextEdits, loadPdfium } from '../src/main/text-edit'

/** One table row drawn as ONE text object, its cells set apart by TJ gaps — how
    invoice generators draw "Qty  Unit price  Amount" */
async function rowInOneObject(cells: string[], gap = -4000): Promise<Uint8Array> {
  return rowFromTj(cells.map((c) => `(${c})`).join(` ${gap} `))
}

async function rowFromTj(tj: string): Promise<Uint8Array> {
  const doc = await PDFDocument.create()
  const page = doc.addPage([595, 842])
  const font = await doc.embedFont(StandardFonts.Helvetica)
  page.node.setFontDictionary(PDFName.of('F1'), font.ref)
  page.node.set(
    PDFName.of('Contents'),
    doc.context.register(doc.context.flateStream(`BT /F1 14 Tf 50 700 Td [${tj}] TJ ET`)),
  )
  return doc.save({ useObjectStreams: false })
}

/** Page chars (synthesized gap chars left out) with their origins, and the object count */
async function layout(bytes: Uint8Array) {
  const m = await loadPdfium()
  const ptr = m._malloc(bytes.length)
  m.HEAPU8.set(bytes, ptr)
  const doc = m._FPDF_LoadMemDocument(ptr, bytes.length, 0)
  const page = m._FPDF_LoadPage(doc, 0)
  const textPage = m._FPDFText_LoadPage(page)
  const buf = m._malloc(16)
  try {
    const chars: { ch: string; x: number }[] = []
    for (let i = 0; i < m._FPDFText_CountChars(textPage); i++) {
      if (m._FPDFText_IsGenerated(textPage, i)) continue
      m._FPDFText_GetText(textPage, i, 1, buf)
      const ch = String.fromCharCode(m.HEAPU8[buf]! | (m.HEAPU8[buf + 1]! << 8))
      m._FPDFText_GetCharOrigin(textPage, i, buf, buf + 8)
      chars.push({ ch, x: m.HEAPF64[buf >> 3]! })
    }
    return { chars, objects: m._FPDFPage_CountObjects(page) }
  } finally {
    m._free(buf)
    m._FPDFText_ClosePage(textPage)
    m._FPDF_ClosePage(page)
    m._FPDF_CloseDocument(doc)
    m._free(ptr)
  }
}

/** x of each cell's first glyph, left to right: a run of chars starts a cell when it
    sits further than a glyph's width from the previous one */
const cellStarts = (chars: { ch: string; x: number }[]) =>
  chars.filter((c, i) => i === 0 || c.x - chars[i - 1]!.x > 14).map((c) => c.x)

/** Edit rect around the n-th cell (0-based) of a row */
async function cellRect(bytes: Uint8Array, n: number): Promise<[number, number, number, number]> {
  const starts = cellStarts((await layout(bytes)).chars)
  return [starts[n]! - 1, 694, starts[n]! + 40, 716]
}

describe('editing one cell of a row drawn as one text object', () => {
  it('changes that cell only: the others keep their place', async () => {
    const before = await rowInOneObject(['1', '$5.00', '$5.00'])
    const cellsBefore = cellStarts((await layout(before)).chars)
    expect(cellsBefore).toHaveLength(3)
    const result = await applyTextEdits(before, [
      {
        pageIndex: 0,
        rect: await cellRect(before, 1),
        oldText: '$5.00',
        newText: '$50000',
        fontSize: 14,
      },
    ])
    expect(result.skipped).toEqual([])
    const after = await layout(result.bytes)
    expect(after.chars.map((c) => c.ch).join('')).toBe('1$50000$5.00')
    const cellsAfter = cellStarts(after.chars)
    expect(cellsAfter).toHaveLength(3)
    // Qty and Amount untouched; the edited cell grows from its own left edge
    cellsAfter.forEach((x, i) => expect(x).toBeCloseTo(cellsBefore[i]!, 1))
  })

  it('keeps a cell whose own words are set apart by a gap as one piece', async () => {
    const before = await rowFromTj('(1) -4000 (Unit) -400 (price) -4000 ($5.00)')
    const cellsBefore = cellStarts((await layout(before)).chars)
    expect(cellsBefore).toHaveLength(3)
    const result = await applyTextEdits(before, [
      {
        pageIndex: 0,
        rect: [cellsBefore[1]! - 1, 694, cellsBefore[1]! + 66, 716],
        oldText: 'Unit price',
        newText: 'Unit cost',
        fontSize: 14,
      },
    ])
    expect(result.skipped).toEqual([])
    const after = await layout(result.bytes)
    expect(after.chars.map((c) => c.ch).join('')).toBe('1Unit cost$5.00')
    expect(after.objects).toBe(3)
    const cellsAfter = cellStarts(after.chars)
    expect(cellsAfter).toHaveLength(3)
    cellsAfter.forEach((x, i) => expect(x).toBeCloseTo(cellsBefore[i]!, 1))
  })

  it('edits the cell it was asked for when two cells read the same', async () => {
    // Unit price and Amount both read "$5.00": the edit on Amount must not land on
    // the first "$5.00" of the object
    const before = await rowInOneObject(['1', '$5.00', '$5.00'])
    const result = await applyTextEdits(before, [
      {
        pageIndex: 0,
        rect: await cellRect(before, 2),
        oldText: '$5.00',
        newText: '$7.50',
        fontSize: 14,
      },
    ])
    expect(result.skipped).toEqual([])
    expect((await layout(result.bytes)).chars.map((c) => c.ch).join('')).toBe('1$5.00$7.50')
  })

  it('deletes one cell without moving the others', async () => {
    const before = await rowInOneObject(['1', '$5.00', '$7.00'])
    const cellsBefore = cellStarts((await layout(before)).chars)
    const result = await applyTextEdits(before, [
      {
        pageIndex: 0,
        rect: await cellRect(before, 1),
        oldText: '$5.00',
        newText: '',
        fontSize: 14,
      },
    ])
    expect(result.skipped).toEqual([])
    const after = await layout(result.bytes)
    expect(after.chars.map((c) => c.ch).join('')).toBe('1$7.00')
    const cellsAfter = cellStarts(after.chars)
    expect(cellsAfter[0]).toBeCloseTo(cellsBefore[0]!, 1)
    expect(cellsAfter[1]).toBeCloseTo(cellsBefore[2]!, 1)
  })

  it('leaves a plain line (no gaps) rewritten as one object, as before', async () => {
    const before = await rowInOneObject(['Hello world'], 0)
    const result = await applyTextEdits(before, [
      {
        pageIndex: 0,
        rect: [80, 694, 140, 716],
        oldText: 'world',
        newText: 'there',
        fontSize: 14,
      },
    ])
    expect(result.skipped).toEqual([])
    const after = await layout(result.bytes)
    expect(after.chars.map((c) => c.ch).join('')).toBe('Hello there')
    expect(after.objects).toBe(1)
  })
})
