import { deepStrictEqual } from 'node:assert/strict'
import { readFile } from 'node:fs/promises'
import { describe, expect, it } from 'vitest'
import { parseDocx, readSectionSettings, readSections } from '../src'
import { buildDocx } from './helpers/build-docx'

type Parsed = Awaited<ReturnType<typeof parseDocx>>
const paragraph = (text: string) => '<w:p><w:r><w:t>' + text + '</w:t></w:r></w:p>'
const firstSection =
  '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:header="480"/></w:sectPr>'
const finalSection = '<w:sectPr><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/></w:sectPr>'
const breakParagraph = (section: string) => '<w:p><w:pPr>' + section + '</w:pPr></w:p>'
const fieldStart =
  '<w:p><w:r><w:t xml:space="preserve">Report: </w:t></w:r>' +
  '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
  '<w:r><w:instrText xml:space="preserve"> IF </w:instrText></w:r></w:p>'
const fieldEnd =
  '<w:p><w:r><w:instrText xml:space="preserve"> 1 = 1 </w:instrText></w:r>' +
  '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
  '<w:r><w:t>Fictional result.</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>'

async function observe(bytes: Uint8Array) {
  const openings: Parsed[] = []
  const final = await parseDocx(bytes, {
    async deliverOpening(projection) {
      openings.push(structuredClone(projection))
    },
  })
  // Compare the entire parsed document, including package bytes. Node compares
  // typed arrays directly instead of visiting every byte as an assertion key.
  deepStrictEqual(final, await parseDocx(bytes))
  return { openings, final }
}

function expectStableOpening(opening: Parsed, final: Parsed) {
  expect(opening.blocks).toEqual(final.blocks.slice(0, opening.blocks.length))
  expect(opening.extras.elements).toEqual(final.extras.elements.slice(0, opening.blocks.length))
  expect(opening.extras.openingSections).toEqual({
    sections: readSections(final),
    defaultSection: readSectionSettings(final),
  })
  expect(final.extras.openingSections).toBeUndefined()
}

describe('DOCX opening projection', () => {
  it('can deliver the unchanged fictional benchmark before the rest of the blocks', async () => {
    const fixture = new URL('../../../benchmarks/docs/fixture-v1.docx', import.meta.url)
    const { openings, final } = await observe(new Uint8Array(await readFile(fixture)))
    expect(openings).toHaveLength(1)
    expect(openings[0].blocks).toHaveLength(32)
    expectStableOpening(openings[0], final)
  })

  it('builds through a cross-paragraph instruction before publishing its opening', async () => {
    const bytes = await buildDocx({
      bodyXml:
        paragraph('Fictional ordinary paragraph.').repeat(31) +
        fieldStart +
        fieldEnd +
        paragraph('Fictional tail.').repeat(40),
      sectPrXml: finalSection,
    })
    const { openings, final } = await observe(bytes)
    expect(openings).toHaveLength(1)
    const [opening] = openings
    expect(opening.blocks).toHaveLength(33)
    expect(opening.blocks[31].invisibleMarker).toBe(true)
    expect(opening.blocks[32].fieldDisplay?.left).toBe('Report: Fictional result.')
    expectStableOpening(opening, final)
  })

  it('does not wait for later instructions once its field dependency has closed', async () => {
    const bytes = await buildDocx({
      bodyXml:
        paragraph('Fictional ordinary paragraph.').repeat(4) +
        fieldStart +
        fieldEnd +
        paragraph('Fictional middle.').repeat(70) +
        fieldStart +
        fieldEnd +
        paragraph('Fictional tail.').repeat(15),
    })
    const { openings, final } = await observe(bytes)
    expect(openings).toHaveLength(1)
    expect(openings[0].blocks).toHaveLength(32)
    expectStableOpening(openings[0], final)
  })

  it('indexes section anchors in the same block coordinates as split content controls', async () => {
    const control = (inner: string) =>
      '<w:sdt><w:sdtPr><w:id w:val="123"/></w:sdtPr><w:sdtContent>' +
      inner +
      '</w:sdtContent></w:sdt>'
    const bytes = await buildDocx({
      bodyXml:
        paragraph('Fictional ordinary paragraph.').repeat(30) +
        control(paragraph('First item.') + paragraph('Second item.') + paragraph('Third item.')) +
        paragraph('Before first break.').repeat(7) +
        breakParagraph(firstSection) +
        control(paragraph('Fourth item.') + paragraph('Fifth item.')) +
        paragraph('Fictional tail.').repeat(30),
      sectPrXml: finalSection,
    })
    const { openings, final } = await observe(bytes)
    expect(openings).toHaveLength(1)
    const [opening] = openings
    expect(opening.blocks).toHaveLength(33)
    expect(opening.extras.openingSections?.sections.map((entry) => entry.lastBlockIndex)).toEqual([
      40, 73,
    ])
    expect(opening.extras.openingSections?.defaultSection.pageWidth).toBe(16838)
    expectStableOpening(opening, final)
  })

  it('waits for a complete model when package chunks can change the source coordinates', async () => {
    const bytes = await buildDocx({
      bodyXml:
        paragraph('Fictional introductory paragraph.').repeat(48) +
        '<w:altChunk r:id="rIdUnknown"/>' +
        paragraph('Fictional tail.').repeat(32),
    })
    const { openings, final } = await observe(bytes)
    expect(openings).toHaveLength(0)
    expect(final.blocks).toHaveLength(82)
  })
})
