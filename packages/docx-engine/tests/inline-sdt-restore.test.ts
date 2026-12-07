/**
 * Inline content controls of a paragraph the editor wrote again: they come
 * back around the same text (a dropdown or date picker of a form template
 * used to turn into plain text after any edit in its paragraph).
 */
import { describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import { parseDocx, saveDocx } from '../src/index'
import { restoreParagraphControls } from '../src/inline-sdt-restore'
import { buildDocx } from './helpers/build-docx'

const run = (t: string) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`
const drop =
  '<w:sdtPr><w:alias w:val="Skema"/><w:id w:val="101"/><w:dropDownList>' +
  '<w:listItem w:displayText="Penelitian Dasar" w:value="PD"/></w:dropDownList></w:sdtPr>'
const date =
  '<w:sdtPr><w:id w:val="102"/><w:date w:fullDate="2026-12-05T00:00:00Z">' +
  '<w:dateFormat w:val="d MMMM yyyy"/></w:date></w:sdtPr>'
const sdt = (props: string, inner: string) =>
  `<w:sdt>${props}<w:sdtContent>${inner}</w:sdtContent></w:sdt>`

const original =
  '<w:p>' +
  run('Skema hibah ') +
  sdt(drop, run('Penelitian Dasar')) +
  run(' diajukan pada ') +
  sdt(date, run('5 Desember 2026')) +
  run(' oleh pengusul.') +
  '</w:p>'

describe('inline content controls of a rewritten paragraph', () => {
  it('a dropdown and a date picker come back around their text after another word changed', () => {
    // what the generator writes for the edited paragraph: plain runs only
    const rewritten =
      '<w:p>' +
      run('Skema hibah Penelitian Dasar diajukan pada 5 Desember 2026 oleh tim pengusul.') +
      '</w:p>'
    const out = restoreParagraphControls(original, rewritten)
    expect(out).toContain(sdt(drop, run('Penelitian Dasar')))
    expect(out).toContain(sdt(date, run('5 Desember 2026')))
    expect(out.replace(/<[^>]+>/g, '')).toBe(
      'Skema hibah Penelitian Dasar diajukan pada 5 Desember 2026 oleh tim pengusul.',
    )
  })

  it('an empty control goes back to where it stood', () => {
    const props = '<w:sdtPr><w:tag w:val="goog_rdk_0"/><w:id w:val="7"/></w:sdtPr>'
    const before =
      '<w:p>' + run('Judul ') + `<w:sdt>${props}<w:sdtContent/></w:sdt>` + run('naskah') + '</w:p>'
    const after = '<w:p>' + run('Judul naskah baru') + '</w:p>'
    const out = restoreParagraphControls(before, after)
    expect(out).toContain(`<w:sdt>${props}<w:sdtContent/></w:sdt>`)
    expect(out.indexOf('<w:sdt>')).toBeGreaterThan(out.indexOf('Judul '))
    expect(out.replace(/<[^>]+>/g, '')).toBe('Judul naskah baru')
  })

  it('a control whose own text the user changed is not wrapped around other text', () => {
    const rewritten =
      '<w:p>' +
      run('Skema hibah Penelitian Terapan diajukan pada 5 Desember 2026 oleh pengusul.') +
      '</w:p>'
    const out = restoreParagraphControls(original, rewritten)
    expect(out).not.toContain('w:dropDownList')
    expect(out).toContain(sdt(date, run('5 Desember 2026')))
  })

  it('text that appears twice is wrapped where the control stood', () => {
    const before = '<w:p>' + run('ya, ') + sdt(drop, run('ya')) + run(' dan tidak') + '</w:p>'
    const after = '<w:p>' + run('ya, ya dan tidak juga') + '</w:p>'
    const out = restoreParagraphControls(before, after)
    // the second "ya" (offset 4), not the first
    expect(out).toMatch(/ya, <\/w:t><\/w:r><w:sdt>/)
  })

  it('a paragraph written back unchanged is left as it is', () => {
    expect(restoreParagraphControls(original, original)).toBe(original)
  })

  it("saveDocx keeps a form paragraph's controls when the paragraph is edited", async () => {
    const parsed = await parseDocx(
      await buildDocx({ bodyXml: original + '<w:p>' + run('Paragraf kedua.') + '</w:p>' }),
    )
    const p0 = parsed.blocks.find((b) => b.docxIndex === 0)!
    expect(p0.inlineContentControls?.length).toBe(2)
    // the editor rewrites the first paragraph from its model
    const saved = await saveDocx(parsed, [
      {
        kind: 'generated',
        docxIndex: 0,
        block: {
          kind: 'paragraph',
          runs: [
            {
              text: 'Skema hibah Penelitian Dasar diajukan pada 5 Desember 2026 oleh tim pengusul.',
            },
          ],
        },
      } as never,
      { kind: 'original', docxIndex: 1 },
    ])
    const xml = await (await JSZip.loadAsync(saved)).file('word/document.xml')!.async('string')
    expect(xml).toContain('w:dropDownList')
    expect(xml).toContain('<w:date w:fullDate="2026-12-05T00:00:00Z">')
    expect(xml).toContain('tim pengusul')
  })
})
