import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { pptxToText } from '../src/index'
import {
  EQUATION_INLINE_SLIDE,
  EQUATION_TABLE_CELL_SLIDE,
  EQUATION_TEXT_BOX_SLIDE,
} from '../../pptx-engine/tests/fixtures/powerpoint-equations'

const NS =
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
  'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" ' +
  'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" ' +
  'xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" ' +
  'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"'
const HALF =
  '<a14:m><m:oMath><m:f><m:num><m:r><m:t>1</m:t></m:r></m:num>' +
  '<m:den><m:r><m:t>2</m:t></m:r></m:den></m:f></m:oMath></a14:m>'
const run = (text: string) => `<a:r><a:t>${text}</a:t></a:r>`
const shape = (paragraphs: string, nvPr = '') =>
  `<p:sp><p:nvSpPr><p:nvPr>${nvPr}</p:nvPr></p:nvSpPr><p:txBody>${paragraphs}</p:txBody></p:sp>`
/** the shape as PowerPoint wraps it: a picture of it, with a blank run, for readers without a14 */
const wrapped = (paragraphs: string, nvPr = '') =>
  `<mc:AlternateContent><mc:Choice Requires="a14">${shape(paragraphs, nvPr)}</mc:Choice>` +
  `<mc:Fallback>${shape(`<a:p>${run('\u00a0')}</a:p>`, nvPr)}</mc:Fallback></mc:AlternateContent>`
const slide = (shapes: string) =>
  `<p:sld ${NS}><p:cSld><p:spTree>${shapes}</p:spTree></p:cSld></p:sld>`

async function read(slideXml: string, notesXml?: string): Promise<string> {
  const zip = new JSZip()
  zip.file('ppt/slides/slide1.xml', slideXml)
  if (notesXml) {
    zip.file('ppt/notesSlides/notesSlide1.xml', notesXml)
    zip.file(
      'ppt/slides/_rels/slide1.xml.rels',
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Target="../notesSlides/notesSlide1.xml" ' +
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide"/>' +
        '</Relationships>',
    )
  }
  return pptxToText(await zip.generateAsync({ type: 'uint8array' }))
}

describe('pptx text beside an equation', () => {
  it('reads the slides PowerPoint writes for an equation', async () => {
    expect(await read(EQUATION_INLINE_SLIDE)).toBe('## Slide 1\nbefore a^2+b^2=c^2 after')
    expect(await read(EQUATION_TEXT_BOX_SLIDE)).toBe('## Slide 1\nx=(−b±√(b^2−4ac))/2a')
    expect(await read(EQUATION_TABLE_CELL_SLIDE)).toBe('## Slide 1\nParity text box\nA=πr^2')
  })

  it('keeps every paragraph of a text box that holds one equation', async () => {
    const body = `<a:p>${run('Dosage')}</a:p><a:p>${run('Take ')}${HALF}${run(' of it')}</a:p>`
    expect(await read(slide(wrapped(body)))).toBe('## Slide 1\nDosage\nTake 1/2 of it')
  })

  it('reads an equation written without the wrapper, and text after an empty one', async () => {
    const body = `<a:p>${run('A')}<a14:m/>${run('B')}</a:p><a:p>${HALF}</a:p>`
    expect(await read(slide(shape(body)))).toBe('## Slide 1\nAB\n1/2')
  })

  it('keeps the tokens of an equation it cannot read', async () => {
    const other = HALF.replace(/<(\/?)m:/g, '<$1n:')
    const body = `<a:p>${run('T ')}${other}${run(' end')}</a:p>`
    expect(await read(slide(shape(body)))).toBe('## Slide 1\nT 12 end')
  })

  it('keeps text between equations whose end tag has a space', async () => {
    const half = HALF.replace('</a14:m>', '</a14:m >')
    const body = `<a:p>${run('A ')}${half}${run(' KEEP ')}${HALF}</a:p>`
    expect(await read(slide(shape(body)))).toBe('## Slide 1\nA 1/2 KEEP 1/2')
  })

  it('does not rescan the slide for every unclosed tag', async () => {
    const start = performance.now()
    await expect(read(slide('<a14:m>'.repeat(80_000)))).rejects.toThrow()
    await read(slide(`<a14:m>${'<a '.repeat(80_000)}</a14:m>`))
    expect(performance.now() - start).toBeLessThan(5_000)
  })

  it('keeps speaker notes that hold an equation', async () => {
    const notes = wrapped(`<a:p>${run('Say ')}${HALF}</a:p>`, '<p:ph type="body" idx="1"/>')
    expect(
      await read(
        slide(shape(`<a:p>${run('Title')}</a:p>`)),
        `<p:notes ${NS}><p:cSld><p:spTree>${notes}</p:spTree></p:cSld></p:notes>`,
      ),
    ).toBe('## Slide 1\nTitle\n### Notes\nSay 1/2')
  })
})
