/**
 * A paragraph that states no spacing takes its style chain's and the document
 * defaults': unstatedParaSpacing says what a header paragraph read from its part
 * carries for it.
 */
import { describe, expect, it } from 'vitest'
import { parseDocx, resolveCtxOf, unstatedParaSpacing } from '../src'
import { buildDocx } from './helpers/build-docx'

const NS =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
const style = (id: string, pPr: string) =>
  `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${id}"/>` +
  `<w:basedOn w:val="Normal"/><w:pPr>${pPr}</w:pPr></w:style>`
const STYLES =
  style('Plain', '<w:spacing w:before="200" w:after="100"/>') +
  style('Tight', '<w:spacing w:after="0"/>') +
  style(
    'Auto',
    '<w:spacing w:before="120" w:beforeAutospacing="1" w:after="240" w:afterAutospacing="1"/>',
  ) +
  style('Tabs', '<w:tabs><w:tab w:val="center" w:pos="4680"/></w:tabs>')
const IDS = [undefined, 'Plain', 'Tight', 'Auto', 'Tabs', 'Missing']

describe('unstatedParaSpacing', () => {
  it('is the spacing a header paragraph naming only the style is read with', async () => {
    const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/header'
    const type = 'application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml'
    const paras = IDS.map(
      (id, i) =>
        `<w:p>${id ? `<w:pPr><w:pStyle w:val="${id}"/></w:pPr>` : ''}<w:r><w:t>p${i}</w:t></w:r></w:p>`,
    ).join('')
    const parsed = await parseDocx(
      await buildDocx({
        bodyXml: '<w:p><w:r><w:t>body</w:t></w:r></w:p>',
        extraStylesXml: STYLES,
        extraRels: `<Relationship Id="rId71" Type="${rel}" Target="header1.xml"/>`,
        extraParts: [
          {
            path: 'word/header1.xml',
            xml: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:hdr ${NS}>${paras}</w:hdr>`,
            contentType: type,
          },
        ],
        sectPrExtra: '<w:headerReference w:type="default" r:id="rId71"/>',
      }),
    )
    const ctx = resolveCtxOf(parsed)
    const read = parsed.headerParas!.map((p) => [p.spaceBefore ?? 0, p.spaceAfter ?? 0])
    expect(IDS.map((id) => unstatedParaSpacing(id, ctx))).toEqual(
      read.map(([before, after]) => ({
        ...(before ? { spaceBefore: before } : {}),
        ...(after ? { spaceAfter: after } : {}),
      })),
    )
    expect(read).toEqual([
      [0, 160],
      [200, 100],
      [0, 0],
      [280, 280],
      [0, 160],
      [0, 160],
    ])
  })
})
