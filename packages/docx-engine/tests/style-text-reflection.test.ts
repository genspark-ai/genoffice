import { describe, expect, it } from 'vitest'
import { parseDocx } from '../src/index'
import { buildDocx } from './helpers/build-docx'

const W14_NS =
  'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" ' +
  'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" mc:Ignorable="w14"'

const REFLECTION =
  '<w14:reflection w14:blurRad="6350" w14:stA="55000" w14:stPos="0" w14:endA="300" ' +
  'w14:endPos="45500" w14:dist="0" w14:dir="5400000" w14:fadeDir="5400000" w14:sx="100000" ' +
  'w14:sy="-100000" w14:kx="0" w14:ky="0" w14:algn="bl"/>'

const style = (id: string, rPr: string, extra = '', type = 'paragraph') =>
  `<w:style w:type="${type}" w:styleId="${id}"><w:name w:val="${id}"/>${extra}` +
  `<w:rPr>${rPr}</w:rPr></w:style>`

const STYLES_XML =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  `<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ${W14_NS}>` +
  '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>' +
  style('Mirrored', REFLECTION, '<w:link w:val="MirroredChar"/>') +
  style('MirroredChar', '<w:b/>', '<w:link w:val="Mirrored"/>', 'character') +
  style('Kept', '<w:b/>', '<w:basedOn w:val="Mirrored"/>') +
  style(
    'Off',
    '<w14:reflection w14:blurRad="0" w14:stA="0" w14:stPos="0" w14:endA="0" ' +
      'w14:endPos="0" w14:dist="0" w14:dir="0" w14:fadeDir="0" w14:sx="0" w14:sy="0" ' +
      'w14:kx="0" w14:ky="0" w14:algn="none"/>',
    '<w:basedOn w:val="Mirrored"/>',
  ) +
  '</w:styles>'

describe('w14:reflection in a style', () => {
  it('is read on the style, its linked character style and the styles based on it', async () => {
    const doc = await parseDocx(
      await buildDocx({
        bodyXml:
          '<w:p><w:pPr><w:pStyle w:val="Mirrored"/></w:pPr><w:r><w:t>Title</w:t></w:r></w:p>',
        docRootExtraAttrs: W14_NS,
        stylesXml: STYLES_XML,
      }),
    )
    const reflection = { startAlpha: 0.55, endPos: 0.455, blurPt: 0.5, distPt: 0 }
    expect(doc.styles.get('Mirrored')?.display?.textReflection).toEqual(reflection)
    expect(doc.styles.get('MirroredChar')?.display?.textReflection).toEqual(reflection)
    expect(doc.styles.get('Kept')?.display?.textReflection).toEqual(reflection)
    expect(doc.styles.get('Off')?.display?.textReflection).toBeNull()
  })
})
