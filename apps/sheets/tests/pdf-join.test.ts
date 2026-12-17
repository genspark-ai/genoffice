import { PDFDocument } from 'pdf-lib'
import { describe, expect, it } from 'vitest'

import { joinPdfs } from '../src/main/pdf-join'

/// a PDF whose pages are `widths` points wide, so the joined order is visible
async function pdfOf(widths: number[]): Promise<Uint8Array> {
  const document = await PDFDocument.create()
  for (const width of widths) document.addPage([width, 400])
  return document.save()
}

describe('joinPdfs (split PDF export)', () => {
  it('keeps every page of every part, parts in order', async () => {
    const joined = await PDFDocument.load(
      await joinPdfs([await pdfOf([101, 102]), await pdfOf([103]), await pdfOf([104, 105])]),
    )
    expect(joined.getPages().map((page) => page.getWidth())).toEqual([101, 102, 103, 104, 105])
  })
})
