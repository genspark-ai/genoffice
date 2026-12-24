import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { generateDocx } from '../src/generate'

// 1x1 transparent PNG
const PNG_1PX = Buffer.from(
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==',
  'base64',
)
const EMU_PER_PX = 9525

const picture = (width: number, height: number) => ({
  text: '',
  inlineImage: true,
  large: width > 64 || height > 64,
  shotId: 's1',
  width,
  height,
})

async function documentXml(ir: unknown[]): Promise<string> {
  const [xml] = await documentParts(ir)
  return xml
}

/** The document and its relationships. */
async function documentParts(ir: unknown[]): Promise<string[]> {
  const zip = await JSZip.loadAsync(await generateDocx(ir, { s1: PNG_1PX }, {}))
  return Promise.all(
    ['word/document.xml', 'word/_rels/document.xml.rels'].map((name) =>
      zip.file(name)!.async('string'),
    ),
  )
}

/** Width and height of every picture, in px. */
function sizes(xml: string): number[][] {
  return [...xml.matchAll(/<wp:extent cx="(\d+)" cy="(\d+)"\/>/g)].map(([, cx, cy]) => [
    Math.round(Number(cx) / EMU_PER_PX),
    Math.round(Number(cy) / EMU_PER_PX),
  ])
}

describe('pictures in a line of text', () => {
  it('fits a picture into the page and keeps its proportions', async () => {
    const xml = await documentXml([
      { type: 'para', runs: [{ text: 'Icon ' }, picture(20, 20), picture(200, 120)] },
      { type: 'para', runs: [{ text: 'Wide ' }, picture(1600, 800)] },
    ])
    const [icon, small, wide] = sizes(xml)
    expect(icon).toEqual([20, 20])
    expect(small).toEqual([200, 120])
    // an A4 page of 794 px with margins of 1134 twentieths of a point
    expect(wide).toEqual([Math.floor(794 - (2 * 1134) / 15), 321])
  })

  it('never makes a picture taller than the page', async () => {
    const [size] = sizes(
      await documentXml([{ type: 'para', runs: [{ text: 'Tall ' }, picture(600, 2400)] }]),
    )
    expect(size[1]).toBeLessThan(1123 - (2 * 1134) / 15)
    expect(size[0]).toBe(Math.round(size[1] / 4))
  })

  it('keeps the link of a picture', async () => {
    const xml = await documentXml([
      { type: 'para', runs: [{ text: 'See ' }, { ...picture(200, 120), href: 'https://e.org/' }] },
      { type: 'para', runs: [{ text: 'See ' }, { ...picture(200, 120), anchor: 'part' }] },
    ])
    expect(xml).toMatch(/<w:hyperlink [^>]*r:id="[^"]+"[^>]*><w:r><w:drawing>/)
    expect(xml).toMatch(/<w:hyperlink [^>]*w:anchor="h2d_part_[^"]+"[^>]*><w:r><w:drawing>/)
  })

  it('gives the click on a linked picture a target', async () => {
    const block = { type: 'image', shotId: 's1', width: 200, height: 120 }
    const [xml, rels] = await documentParts([
      { type: 'para', runs: [{ text: 'See ' }, { ...picture(200, 120), href: 'https://e.org/' }] },
      { type: 'para', runs: [{ text: 'See ' }, { ...picture(200, 120), anchor: 'part' }] },
      { ...block, anchor: 'other' },
      // A link of text needs no relationship.
      { type: 'para', runs: [{ text: 'See the part', anchor: 'part' }] },
    ])
    // The picture has its link in two places, each with the id of a relationship.
    const ids = [...xml.matchAll(/<a:hlinkClick [^>]*r:id="([^"]+)"/g)].map(([, id]) => id)
    expect(ids).toHaveLength(6)
    const targets = [...rels.matchAll(/<Relationship ([^>]*hyperlink"[^>]*)\/>/g)].map(
      ([, relationship]) => ({
        id: /Id="([^"]+)"/.exec(relationship)![1],
        target: /Target="(\w+:|#h2d_[a-z]+_)/.exec(relationship)![1],
        external: relationship.includes('TargetMode="External"'),
      }),
    )
    expect(new Set(targets.map(({ id }) => id))).toEqual(new Set(ids))
    expect(targets.map(({ target, external }) => [target, external])).toEqual([
      ['https:', true],
      ['#h2d_part_', false],
      ['#h2d_other_', false],
    ])
  })

  it('leaves room for the indent of a list and for the other cells of a row', async () => {
    const [paragraph] = sizes(await documentXml([{ type: 'para', runs: [picture(1600, 800)] }]))
    const [item] = sizes(
      await documentXml([
        { type: 'list', items: [{ runs: [picture(1600, 800)], indentLeftPx: 100 }] },
      ]),
    )
    expect(paragraph[0] - item[0]).toBe(100)
    const [cell] = sizes(
      await documentXml([
        {
          type: 'table',
          colWidths: [300, 300],
          rows: [
            {
              cells: [
                { runs: [picture(1600, 800)], padPx: { left: 20, right: 20 } },
                { runs: [{ text: 'x' }] },
              ],
            },
          ],
        },
      ]),
    )
    expect(cell[0]).toBe(Math.floor(paragraph[0] / 2) - 40)
  })

  it('does not cut a picture down to an exact line height', async () => {
    const style = { cjk: true, exactLineHeightPx: 24 }
    const text = { text: '\u4ea7\u54c1\u56fe\u7247' }
    const table = (runs: unknown[]) => ({
      type: 'table',
      colWidths: [300],
      rows: [{ cells: [{ runs, style }] }],
    })
    // The line rule of the paragraph that holds the text.
    const rule = (xml: string) => {
      const paragraphs = xml.match(/<w:p>.*?<\/w:p>/gs) || []
      const holder = paragraphs.find((paragraph) => paragraph.includes(text.text))
      return /w:lineRule="(\w+)"/.exec(holder ?? '')?.[1]
    }
    for (const node of [(runs: unknown[]) => ({ type: 'para', runs, style }), table]) {
      expect(rule(await documentXml([node([text])]))).toBe('exact')
      expect(rule(await documentXml([node([text, picture(16, 16)])]))).toBe('exact')
      expect(rule(await documentXml([node([text, picture(200, 120)])]))).toBe('atLeast')
    }
  })
})
