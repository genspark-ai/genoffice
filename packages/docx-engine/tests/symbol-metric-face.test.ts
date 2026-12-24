import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { parseDocx, saveDocx } from '../src/index'
import { buildDocx } from './helpers/build-docx'

const text = (t: string) => `<w:r><w:t>${t}</w:t></w:r>`

async function firstBlock(bodyXml: string) {
  const doc = await parseDocx(await buildDocx({ bodyXml }))
  return doc.blocks[0]!
}

describe('text decoded from the Symbol font (genoffice#3319)', () => {
  it('gives decoded Symbol text a display face and no authored one', async () => {
    const block = await firstBlock(
      '<w:p><w:r><w:rPr><w:rFonts w:ascii="Symbol" w:hAnsi="Symbol"/><w:sz w:val="28"/></w:rPr><w:t>&#xF028;</w:t></w:r>' +
        '<w:r><w:rPr><w:rFonts w:ascii="Wingdings" w:hAnsi="Wingdings"/></w:rPr><w:t>&#xF043;</w:t></w:r>' +
        `${text('x')}</w:p>`,
    )
    const [paren, ding, plain] = block.runs!
    expect(paren).toMatchObject({ text: '(', metricFace: 'Times New Roman' })
    expect(paren!.fontAscii).toBeUndefined()
    expect(paren!.font).toBeUndefined()
    expect(ding!.metricFace).toBeUndefined()
    expect(plain!.metricFace).toBeUndefined()
  })

  it('writes no face for the decoded text when its paragraph is saved again', async () => {
    const parsed = await parseDocx(
      await buildDocx({
        bodyXml:
          '<w:p><w:r><w:rPr><w:rFonts w:ascii="Symbol" w:hAnsi="Symbol"/></w:rPr><w:t>&#xF028;</w:t></w:r></w:p>',
      }),
    )
    const saved = await saveDocx(parsed, [
      { kind: 'generated', block: { type: 'paragraph', runs: parsed.blocks[0]!.runs! } },
    ])
    const xml = await (await JSZip.loadAsync(saved)).file('word/document.xml')!.async('string')
    expect(xml).toContain('>(</w:t>')
    expect(xml).not.toContain('Times New Roman')
  })

  it('keeps a decoded run apart from a neighbour of the same format', async () => {
    const block = await firstBlock(
      `<w:p>${text(',')}<w:r><w:rPr><w:rFonts w:ascii="Symbol" w:hAnsi="Symbol"/></w:rPr><w:t>&#xF02D;</w:t></w:r></w:p>`,
    )
    expect(block.runs!.map((r) => [r.text, r.metricFace])).toEqual([
      [',', undefined],
      ['\u2212', 'Times New Roman'],
    ])
  })
})
