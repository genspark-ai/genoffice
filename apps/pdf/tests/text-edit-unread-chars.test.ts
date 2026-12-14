// @vitest-environment node
import { PDFDocument, StandardFonts } from 'pdf-lib'
import { describe, expect, it } from 'vitest'
import { applyTextEdits, nearlySameText, validateTextEdits } from '../src/main/text-edit'
import { repairDraftFromEngine } from '../src/renderer/text-edit-preview'
import type { TextDraft } from '../src/renderer/text-edit-preview'
import { repairUnread } from '../src/shared/unread-chars'

async function pageText(bytes: Uint8Array): Promise<string> {
  const { getDocument } = await import('pdfjs-dist/legacy/build/pdf.mjs')
  const task = getDocument({ data: new Uint8Array(bytes), disableFontFace: true })
  const doc = await task.promise
  try {
    const content = await (await doc.getPage(1)).getTextContent()
    return content.items.map((i) => ('str' in i ? i.str : '')).join('')
  } finally {
    await task.destroy()
  }
}

describe('nearlySameText', () => {
  it('lets an unread char stand for whatever the engine reads there', () => {
    expect(nearlySameText('Tax(0%on$5.00)', 'Tax\u00000%on$5.00\u0000')).toBe(true)
    expect(nearlySameText('Tax(0%on$5.00)', 'Tax�0%on$5.00�')).toBe(true)
  })

  it('takes one char read differently in a short run, a tenth in a long one', () => {
    expect(nearlySameText('Tax(0%on$5.00)', 'TaxՄ0%on$5.00)')).toBe(true)
    expect(nearlySameText('Tax(0%on$5.00)', 'TaxՄ0%on$5.00Յ')).toBe(false)
  })

  it('refuses different lengths, identical texts and tiny runs', () => {
    expect(nearlySameText('Tax(0%)', 'Tax0%')).toBe(false)
    expect(nearlySameText('Subtotal', 'Subtotal')).toBe(false)
    expect(nearlySameText('(1)', '\u00001\u0000')).toBe(false)
  })
})

describe('editing a run whose glyphs the page view could not read', () => {
  it('finds the run and keeps the glyphs the user did not touch', async () => {
    const doc = await PDFDocument.create()
    const page = doc.addPage([595, 842])
    const font = await doc.embedFont(StandardFonts.Helvetica)
    page.drawText('Tax (0% on $5.00)', { x: 50, y: 700, size: 14, font })
    const bytes = await doc.save()
    // How the page view reads it when the font's ToUnicode skips the parentheses
    const oldText = 'Tax \u00000% on $5.00\u0000'
    const result = await applyTextEdits(bytes, [
      {
        pageIndex: 0,
        rect: [45, 694, 175, 718],
        oldText,
        newText: oldText.replace('5.00', '9.00'),
        fontSize: 14,
      },
    ])
    expect(result.skipped).toEqual([])
    expect(await pageText(result.bytes)).toBe('Tax (0% on $9.00)')
  })
})

describe('repairUnread', () => {
  it('fills blanks with the engine reading and keeps the view spacing', () => {
    expect(repairUnread('Tax \u00000% on $5.00\u0000', 'Tax (0% on $5.00) ')).toBe(
      'Tax (0% on $5.00)',
    )
    // A wrapped receipt number: the view's line break stays, the hyphens come back
    expect(repairUnread('1234\u00005678\u0000\n9012', '1234-5678-9012')).toBe('1234-5678-\n9012')
  })

  it('puts back glyphs the view dropped outright', () => {
    expect(repairUnread('Tax 0% on $5.00', 'Tax (0% on $5.00)')).toBe('Tax (0% on $5.00)')
  })

  it('returns the view untouched when it read everything, null when the texts differ', () => {
    expect(repairUnread('Subtotal', 'Subtotal')).toBe('Subtotal')
    expect(repairUnread('Subtotal', 'Total due')).toBeNull()
    expect(repairUnread('Tax 0%', 'Tax (((0%')).toBeNull()
  })
})

describe('a run the page view read with blanks or gaps', () => {
  async function taxPdf() {
    const doc = await PDFDocument.create()
    const page = doc.addPage([595, 842])
    const font = await doc.embedFont(StandardFonts.Helvetica)
    page.drawText('Tax (0% on $5.00)', { x: 50, y: 700, size: 14, font })
    return doc.save()
  }

  it('is found by the editor probe, which hands back the engine reading', async () => {
    const [v] = await validateTextEdits(
      await taxPdf(),
      [
        {
          pageIndex: 0,
          rect: [45, 694, 175, 718],
          oldText: 'Tax 0% on $5.00',
          newText: 'Tax 0% on $5.00',
          fontSize: 14,
        },
      ],
      true,
    )
    expect(v!.reason).toBeNull()
    expect(repairUnread('Tax 0% on $5.00', v!.engineText!)).toBe('Tax (0% on $5.00)')
  })

  it('is refused once committed without the repair, as save would skip it', async () => {
    const bytes = await taxPdf()
    const edit = {
      pageIndex: 0,
      rect: [45, 694, 175, 718] as [number, number, number, number],
      oldText: 'Tax 0% on $5.00',
      newText: 'Tax 0% on $9.00',
      fontSize: 14,
    }
    const [v] = await validateTextEdits(bytes, [edit])
    const saved = await applyTextEdits(bytes, [edit])
    expect(saved.skipped).toHaveLength(1)
    expect(v!.reason).toBe(saved.skipped[0]!.reason)
  })

  it('is found when the rect stops short of a glyph read as a blank', async () => {
    // Drawn in pieces like the receipt: the closing parenthesis is an object of its
    // own just past the right edge of the rect the page view hands in
    const doc = await PDFDocument.create()
    const page = doc.addPage([595, 842])
    const font = await doc.embedFont(StandardFonts.Helvetica)
    const pieces = ['Tax (', '0% on $5.00', ')']
    let x = 50
    for (const t of pieces) {
      page.drawText(t, { x, y: 700, size: 14, font })
      x += font.widthOfTextAtSize(t, 14)
    }
    const closeAt = x - font.widthOfTextAtSize(')', 14)
    const [v] = await validateTextEdits(await doc.save(), [
      {
        pageIndex: 0,
        rect: [49, 697, closeAt - 0.8, 710],
        oldText: 'Tax \u0000 0% on $5.00\u0000',
        newText: 'Tax \u0000 0% on $5.00\u0000',
        fontSize: 14,
      },
    ])
    expect(v!.reason).toBeNull()
    expect(repairUnread('Tax \u0000 0% on $5.00\u0000', v!.engineText!)).toBe('Tax ( 0% on $5.00)')
  })

  it('is repaired in an untouched draft only', () => {
    const draft = {
      origIdx: 0,
      rect: [0, 0, 10, 10],
      oldText: 'Tax 0% on $5.00',
      value: 'Tax 0% on $5.00',
      fontSize: 14,
    } as unknown as TextDraft
    const v = { reason: null, engineText: 'Tax (0% on $5.00)' }
    expect(repairDraftFromEngine(draft, v).value).toBe('Tax (0% on $5.00)')
    expect(repairDraftFromEngine(draft, v).oldText).toBe('Tax (0% on $5.00)')
    const typed = { ...draft, value: 'Tax 0% on $9.00' }
    expect(repairDraftFromEngine(typed, v)).toBe(typed)
  })
})
