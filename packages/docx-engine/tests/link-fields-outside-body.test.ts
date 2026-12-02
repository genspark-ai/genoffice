/** INCLUDETEXT / LINK fields outside the body text: in text boxes, headers and notes. */
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import {
  applyLinkFieldEdits,
  blockLinkFields,
  breakBlockLinkField,
  editBlockLinkField,
  editedBlockLinkFields,
  parseDocx,
  saveDocx,
  type HeaderFooter,
} from '../src'
import { buildNotesXml, parseNotesXml } from '../src/notes'
import { buildDocx } from './helpers/build-docx'

const begin = (instr: string, attrs = '') =>
  `<w:r><w:fldChar w:fldCharType="begin"${attrs}/></w:r>` +
  `<w:r><w:instrText xml:space="preserve"> ${instr} </w:instrText></w:r>` +
  '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
const END = '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
const text = (s: string) => `<w:r><w:t xml:space="preserve">${s}</w:t></w:r>`
const field = (instr: string, result: string) => begin(instr) + text(result) + END

const INCLUDE = 'INCLUDETEXT "C:\\\\docs\\\\terms.docx" Clause'
const LINK = 'LINK Excel.Sheet.12 "C:\\\\data\\\\book.xlsx" "Sheet1!R1C1" \\a \\t'
const boxContent = `<w:txbxContent><w:p>${text('Boxed ')}${field(INCLUDE, 'terms')}${field(LINK, '42')}</w:p></w:txbxContent>`
/** a text box as Word writes it: the drawing, and the same content again as its fallback */
const TEXT_BOX =
  `<w:p>${field('INCLUDETEXT "C:\\\\docs\\\\lead.docx"', 'lead')}<w:r><mc:AlternateContent>` +
  `<mc:Choice Requires="wps"><w:drawing><wps:txbx>${boxContent}</wps:txbx></w:drawing></mc:Choice>` +
  `<mc:Fallback><w:pict><v:textbox>${boxContent}</v:textbox></w:pict></mc:Fallback>` +
  '</mc:AlternateContent></w:r></w:p>'

describe('link fields of a text box written with its fallback copy', () => {
  it('are listed once, and a change reaches the copy', () => {
    expect(blockLinkFields(TEXT_BOX).map((f) => f.instr.trim())).toEqual([
      'INCLUDETEXT "C:\\\\docs\\\\lead.docx"',
      INCLUDE,
      LINK,
    ])
    const locked = editBlockLinkField(TEXT_BOX, 1, {
      locked: true,
      instr: ' INCLUDETEXT "D:\\\\new.docx" Clause ',
    })!
    expect(locked.match(/w:fldLock="true"/g)).toHaveLength(2)
    expect(locked.match(/INCLUDETEXT "D:\\\\new\.docx" Clause/g)).toHaveLength(2)
    expect(locked).not.toContain('terms.docx')
    expect(blockLinkFields(locked).map((f) => f.locked)).toEqual([false, true, false])
    const broken = breakBlockLinkField(TEXT_BOX, 2)!
    expect(broken).not.toContain('LINK Excel')
    expect(broken.match(/>42</g)).toHaveLength(2)
    expect(blockLinkFields(broken)).toHaveLength(2)
  })

  it('a copy that does not hold the same fields is left as it is', () => {
    const stale = TEXT_BOX.replace(/(<mc:Fallback>.*)terms\.docx/, '$1old.docx')
    expect(blockLinkFields(stale)).toHaveLength(3)
    const edited = editBlockLinkField(stale, 1, { locked: true })!
    expect(edited.match(/w:fldLock="true"/g)).toHaveLength(1)
    expect(edited).toContain('old.docx')
  })

  it('edits made by the place of each field in the file are applied together', () => {
    const edits = {
      0: { locked: true },
      1: { broken: true as const },
      2: { instr: ' LINK Excel.Sheet.12 "D:\\\\other.xlsx" "Sheet1!R1C1" \\t ' },
    }
    expect(editedBlockLinkFields(TEXT_BOX, edits)).toEqual([
      { index: 0, instr: ' INCLUDETEXT "C:\\\\docs\\\\lead.docx" ', locked: true },
      {
        index: 2,
        instr: ' LINK Excel.Sheet.12 "D:\\\\other.xlsx" "Sheet1!R1C1" \\t ',
        locked: false,
      },
    ])
    const out = applyLinkFieldEdits(TEXT_BOX, edits)
    expect(blockLinkFields(out).map((f) => [f.instr.trim().split(' ')[0], f.locked])).toEqual([
      ['INCLUDETEXT', true],
      ['LINK', false],
    ])
    expect(out).not.toContain('terms.docx')
    expect(out.match(/other\.xlsx/g)).toHaveLength(2)
    expect(out.match(/>terms</g)).toHaveLength(2)
    // an edit that finds no field changes nothing
    expect(applyLinkFieldEdits(TEXT_BOX, { 7: { locked: true } })).toBe(TEXT_BOX)
  })
})

describe('link fields of a header', () => {
  const HEADER = `<w:p>${text('Terms: ')}${field(INCLUDE, 'as agreed')}</w:p><w:p>${field(LINK, '42')}</w:p>`
  const build = () =>
    buildDocx({ bodyXml: '<w:p><w:r><w:t>body</w:t></w:r></w:p>', headerXml: HEADER })
  const headerXml = async (bytes: Uint8Array) =>
    (await JSZip.loadAsync(bytes)).file('word/header1.xml')!.async('string')

  it('are read with the part, and what Edit > Links did is written into its bytes', async () => {
    const bytes = await build()
    const parsed = await parseDocx(bytes)
    const part = Object.values(parsed.hfParts ?? {})[0]
    expect(part.linkFields?.map((f) => [f.index, f.instr.trim(), f.locked])).toEqual([
      [0, INCLUDE, false],
      [1, LINK, false],
    ])
    const header: HeaderFooter = {
      text: parsed.headerText ?? '',
      paras: parsed.headerParas ?? undefined,
      pictureOnly: true,
      linkFieldEdits: {
        0: { locked: true, instr: ' INCLUDETEXT "D:\\\\new\\\\terms.docx" Clause ' },
        1: { broken: true },
      },
    }
    const saved = await saveDocx(parsed, [], { header })
    const before = await headerXml(bytes)
    const after = await headerXml(saved)
    expect(after).toBe(
      before
        .replace('w:fldCharType="begin"/>', 'w:fldCharType="begin" w:fldLock="true"/>')
        .replace(` ${INCLUDE} `, ' INCLUDETEXT "D:\\\\new\\\\terms.docx" Clause ')
        .replace(begin(LINK), '')
        .replace(`${text('42')}${END}`, text('42')),
    )
    const again = Object.values((await parseDocx(saved)).hfParts ?? {})[0]
    expect(again.linkFields).toEqual([
      { index: 0, instr: ' INCLUDETEXT "D:\\\\new\\\\terms.docx" Clause ', locked: true },
    ])
  })

  it('a header that was not touched keeps its bytes', async () => {
    const bytes = await build()
    const parsed = await parseDocx(bytes)
    expect(await headerXml(await saveDocx(parsed, []))).toBe(await headerXml(bytes))
  })
})

describe('link fields of a note', () => {
  const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
  const NOTES =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:footnotes ${W}>` +
    '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>' +
    `<w:footnote w:id="2"><w:p><w:r><w:footnoteRef/></w:r>${text(' See ')}${field(INCLUDE, 'the terms')}</w:p></w:footnote>` +
    `<w:footnote w:id="3"><w:p><w:r><w:footnoteRef/></w:r>${text(' Plain')}</w:p></w:footnote>` +
    '</w:footnotes>'

  it('are read with the note and edited in its own XML, typed into or not', () => {
    const notes = parseNotesXml(NOTES, 'footnote')
    expect(notes.map((n) => n.linkFields?.map((f) => f.instr.trim()))).toEqual([
      [INCLUDE],
      undefined,
    ])
    expect(buildNotesXml('footnote', notes, NOTES)).toBe(NOTES)
    const locked = buildNotesXml(
      'footnote',
      [{ ...notes[0], linkFieldEdits: { 0: { locked: true } } }, notes[1]],
      NOTES,
    )
    expect(locked).toBe(
      NOTES.replace('w:fldCharType="begin"/>', 'w:fldCharType="begin" w:fldLock="true"/>'),
    )
    const broken = buildNotesXml(
      'footnote',
      [{ ...notes[0], linkFieldEdits: { 0: { broken: true } } }, notes[1]],
      NOTES,
    )
    expect(broken).toBe(NOTES.replace(begin(INCLUDE), '').replace(END, ''))
    expect(parseNotesXml(broken, 'footnote')[0].linkFields).toBeUndefined()
  })
})
