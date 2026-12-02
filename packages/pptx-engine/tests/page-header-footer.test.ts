import { describe, it, expect } from 'vitest'
import {
  applyPageHeaderFooter,
  createBlankPptx,
  handoutPageTexts,
  notesPageTexts,
  notesPathForSlide,
  openPptx,
  pageMasterPath,
  readPageHeaderFooter,
  savePptx,
  setSlideNotes,
} from '../src/index'
import { validatePptx, xmllintAvailable } from '../../../tools/ooxml-validate/validate-pptx.mjs'

const SETTINGS = {
  header: 'Draft <1> & more',
  footer: 'Acme',
  date: '',
  dateAuto: true,
  pageNumber: true,
}
const dateText = (type: string) => (type.startsWith('datetime') ? 'TODAY' : null)
const byType = (texts: { type: string; text: string }[]) =>
  Object.fromEntries(texts.map((t) => [t.type, t.text]))

async function deckWithNotes() {
  const opened = await openPptx(await createBlankPptx())
  setSlideNotes(opened, 0, 'speaker notes')
  return opened
}

describe('Header and Footer > Notes and Handouts', () => {
  it('a deck never applied to shows the page number alone', async () => {
    const opened = await openPptx(await createBlankPptx())
    expect(readPageHeaderFooter(opened.archive)).toEqual({
      header: null,
      footer: null,
      date: null,
      pageNumber: true,
    })
    expect(handoutPageTexts(opened.archive, 1)).toEqual([])
  })

  it('writes the texts to both masters and the placeholders to every notes slide', async () => {
    const opened = await deckWithNotes()
    const { archive } = opened
    const notesPath = notesPathForSlide(archive, opened.deck.slides[0]!.path)!
    expect(applyPageHeaderFooter(archive, SETTINGS)).toBe(true)
    expect(applyPageHeaderFooter(archive, SETTINGS)).toBe(false)

    expect(readPageHeaderFooter(archive)).toMatchObject({
      header: 'Draft <1> & more',
      footer: 'Acme',
      dateAuto: true,
      pageNumber: true,
    })
    for (const kind of ['notes', 'handout'] as const) {
      const xml = archive.readText(pageMasterPath(archive, kind)!)!
      expect(xml).toMatch(/<p:clrMap\b[^>]*\/><p:hf\/>/)
      expect(xml).toContain('<a:t>Draft &lt;1&gt; &amp; more</a:t>')
      expect(xml).toContain('type="datetime1"')
    }
    const notes = archive.readText(notesPath)!
    expect(notes.match(/<p:ph type="(hdr|dt|ftr|sldNum)"/g)).toHaveLength(4)
    expect(notes).toContain('speaker notes')
    expect(byType(notesPageTexts(archive, notesPath, 3, dateText))).toEqual({
      hdr: 'Draft <1> & more',
      dt: 'TODAY',
      ftr: 'Acme',
      sldNum: '3',
    })
    expect(byType(handoutPageTexts(archive, 2, dateText))).toEqual({
      hdr: 'Draft <1> & more',
      dt: 'TODAY',
      ftr: 'Acme',
      sldNum: '2',
    })
  })

  it('turning items off names them in <p:hf> and takes them off the notes slides', async () => {
    const opened = await deckWithNotes()
    const { archive } = opened
    const notesPath = notesPathForSlide(archive, opened.deck.slides[0]!.path)!
    applyPageHeaderFooter(archive, SETTINGS)
    const off = { header: null, footer: 'Acme', date: null, pageNumber: false }
    expect(applyPageHeaderFooter(archive, off)).toBe(true)
    expect(archive.readText(pageMasterPath(archive, 'handout')!)).toContain(
      '<p:hf hdr="0" dt="0" sldNum="0"/>',
    )
    expect(archive.readText(notesPath)!.match(/<p:ph type="(hdr|dt|ftr|sldNum)"/g)).toEqual([
      '<p:ph type="ftr"',
    ])
    expect(byType(notesPageTexts(archive, notesPath, 1, dateText))).toEqual({ ftr: 'Acme' })
    expect(byType(handoutPageTexts(archive, 1, dateText))).toEqual({ ftr: 'Acme' })
    expect(readPageHeaderFooter(archive)).toEqual(off)
  })

  it('a slide without notes shows what the master gives, and notes made later carry it', async () => {
    const opened = await openPptx(await createBlankPptx())
    const { archive } = opened
    const fixed = { header: 'H', footer: null, date: '1 May', pageNumber: true }
    applyPageHeaderFooter(archive, fixed)
    expect(byType(notesPageTexts(archive, null, 7, dateText))).toEqual({
      hdr: 'H',
      dt: '1 May',
      sldNum: '7',
    })
    setSlideNotes(opened, 0, 'typed later')
    const notesPath = notesPathForSlide(archive, opened.deck.slides[0]!.path)!
    expect(byType(notesPageTexts(archive, notesPath, 7, dateText))).toEqual({
      hdr: 'H',
      dt: '1 May',
      sldNum: '7',
    })
    const ids = [...archive.readText(notesPath)!.matchAll(/<p:cNvPr id="(\d+)"/g)].map((m) => m[1])
    expect(new Set(ids).size).toBe(ids.length)
  })
})

describe.skipIf(!xmllintAvailable() && !process.env.CI)('schema', () => {
  it('masters and notes slides with header and footer validate', async () => {
    const opened = await deckWithNotes()
    applyPageHeaderFooter(opened.archive, SETTINGS)
    applyPageHeaderFooter(opened.archive, { ...SETTINGS, header: null, pageNumber: false })
    expect(await validatePptx(await savePptx(opened))).toEqual([])
  })
})
