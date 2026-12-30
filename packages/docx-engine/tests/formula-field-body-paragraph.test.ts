import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { parseDocx, saveDocx, type GeneratedBlock } from '../src/index'
import { buildDocx } from './helpers/build-docx'

const begin = '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
const sep = '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
const end = '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
const instr = (text: string) =>
  `<w:r><w:instrText xml:space="preserve"> ${text} </w:instrText></w:r>`
const t = (text: string, rPr = '') => `<w:r>${rPr}<w:t xml:space="preserve">${text}</w:t></w:r>`

/** a circled number written as a formula field, the way a number-format switch produces it */
const circled = begin + instr('= 1 \\* GB3 \\* MERGEFORMAT') + sep + t('\u2460') + end

const anchor = (x: number, y: number, body: string) =>
  '<w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing>' +
  '<wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="2" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">' +
  '<wp:simplePos x="0" y="0"/>' +
  `<wp:positionH relativeFrom="column"><wp:posOffset>${x}</wp:posOffset></wp:positionH>` +
  `<wp:positionV relativeFrom="paragraph"><wp:posOffset>${y}</wp:posOffset></wp:positionV>` +
  '<wp:extent cx="520000" cy="410000"/><wp:wrapNone/><wp:docPr id="1" name="Shape 1"/>' +
  '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
  `<wps:wsp><wps:cNvSpPr/>${body}<wps:bodyPr/></wps:wsp>` +
  '</a:graphicData></a:graphic></wp:anchor></w:drawing></mc:Choice>' +
  '<mc:Fallback><w:pict><v:shape style="position:absolute;width:41pt;height:32pt">' +
  '<v:textbox><w:txbxContent><w:p><w:r><w:t>Note 1</w:t></w:r></w:p></w:txbxContent></v:textbox>' +
  '</v:shape></w:pict></mc:Fallback></mc:AlternateContent></w:r>'

const rect = (ln: string, txbx = '') =>
  '<wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="520000" cy="410000"/></a:xfrm>' +
  `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/>${ln}</wps:spPr>${txbx}`

const label =
  '<wps:txbx><w:txbxContent><w:p><w:r><w:t>Note 1</w:t></w:r></w:p></w:txbxContent></wps:txbx>'
const blackLine = '<a:ln w="6350"><a:solidFill><a:prstClr val="black"/></a:solidFill></a:ln>'

const documentXmlOf = async (bytes: Uint8Array) =>
  (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string')

describe('a formula field in a body paragraph', () => {
  it('is a field run of an editable paragraph, its cached result the text', async () => {
    const doc = await parseDocx(await buildDocx({ bodyXml: `<w:p>${circled}${t('Body')}</w:p>` }))
    const block = doc.blocks[0]
    expect(block.type).toBe('paragraph')
    expect(block.runs).toEqual([
      expect.objectContaining({ text: '\u2460', instrField: '= 1 \\* GB3 \\* MERGEFORMAT' }),
      expect.objectContaining({ text: 'Body' }),
    ])
  })

  it('leaves the text box beside it a floating box in the margin, read once', async () => {
    const xml = `<w:p>${anchor(-870000, 270000, rect(blackLine, label))}${circled}${t('Body')}</w:p>`
    const doc = await parseDocx(await buildDocx({ bodyXml: xml }))
    const block = doc.blocks[0]
    expect(block.label).toBe('Text box')
    expect(block.fieldDisplay).toBeUndefined()
    expect(block.textboxes).toHaveLength(1)
    expect(block.textboxes![0]).toMatchObject({ floating: true, offsetXEmu: -870000 })
    expect(block.textboxes![0].paras[0].runs.map((r) => r.text).join('')).toBe('Note 1')
    expect(block.strayRuns?.map((r) => r.text).join('')).toBe('\u2460Body')
    expect(block.strayRuns?.[0].instrField).toBe('= 1 \\* GB3 \\* MERGEFORMAT')
    // the bytes are the file's own: both halves of the AlternateContent go back as they came
    expect(block.originalXml?.match(/Note 1/g)).toHaveLength(2)
  })

  it('saves back as the same field when its paragraph is edited', async () => {
    const doc = await parseDocx(await buildDocx({ bodyXml: `<w:p>${circled}${t('Body')}</w:p>` }))
    const bytes = await saveDocx(doc, [
      { kind: 'generated', block: doc.blocks[0] as GeneratedBlock },
    ])
    const xml = await documentXmlOf(bytes)
    expect(xml.match(/w:fldCharType="begin"/g)).toHaveLength(1)
    expect(xml).toContain('= 1 \\* GB3 \\* MERGEFORMAT')
    const reopened = await parseDocx(bytes)
    expect(reopened.blocks[0].runs?.map((run) => run.text).join('')).toBe('\u2460Body')
    expect(reopened.blocks[0].runs?.[0].instrField).toBe('= 1 \\* GB3 \\* MERGEFORMAT')
  })

  it('saves the paragraph of a text box as the bytes it had, the box and its fallback once each', async () => {
    const xml = `<w:p>${anchor(-870000, 270000, rect(blackLine, label))}${circled}${t('Body')}</w:p>`
    const doc = await parseDocx(await buildDocx({ bodyXml: xml }))
    const saved = await documentXmlOf(
      await saveDocx(doc, [{ kind: 'original', docxIndex: doc.blocks[0].docxIndex! }]),
    )
    expect(saved).toContain(xml)
    expect(saved.match(/<mc:Choice/g)).toHaveLength(1)
    expect(saved.match(/<mc:Fallback/g)).toHaveLength(1)
  })

  it('stays a protected field paragraph when the formula is built from another field', async () => {
    const nested =
      begin +
      instr('=') +
      begin +
      instr('PAGE') +
      sep +
      t('2') +
      end +
      instr('+1') +
      sep +
      t('3') +
      end
    const doc = await parseDocx(await buildDocx({ bodyXml: `<w:p>${nested}</w:p>` }))
    expect(doc.blocks[0].type).toBe('passthrough')
    expect(doc.blocks[0].label).toBe('Field (=)')
  })
})

describe('a shape outline', () => {
  it('takes the shade of an RGB colour, mixed toward black in linear light', async () => {
    const ln =
      '<a:ln w="25400"><a:solidFill><a:srgbClr val="4F81BD"><a:shade val="50000"/></a:srgbClr></a:solidFill></a:ln>'
    const xml = `<w:p>${anchor(0, 0, rect(ln).replace('prst="rect"', 'prst="ellipse"'))}${t('Body')}</w:p>`
    const doc = await parseDocx(await buildDocx({ bodyXml: xml }))
    expect(doc.blocks[0].textboxes?.[0].borderColor).toBe('385D8A')
  })

  it('takes its tint mixed toward white in linear light', async () => {
    const ln =
      '<a:ln w="25400"><a:solidFill><a:srgbClr val="4F81BD"><a:tint val="50000"/></a:srgbClr></a:solidFill></a:ln>'
    const xml = `<w:p>${anchor(0, 0, rect(ln).replace('prst="rect"', 'prst="ellipse"'))}${t('Body')}</w:p>`
    const doc = await parseDocx(await buildDocx({ bodyXml: xml }))
    expect(doc.blocks[0].textboxes?.[0].borderColor).toBe('C2CDE1')
  })
})

describe('a paragraph of underlined spaces holding a shape', () => {
  const underlined = '<w:rPr><w:u w:val="thick"/></w:rPr>'
  const shape = anchor(0, 0, rect(blackLine).replace('prst="rect"', 'prst="ellipse"'))

  it('keeps the spaces as its line of text: they are the rule the reader sees', async () => {
    const doc = await parseDocx(
      await buildDocx({ bodyXml: `<w:p>${shape}${t('          ', underlined)}</w:p>` }),
    )
    const block = doc.blocks[0]
    expect(block.textboxes).toHaveLength(1)
    expect(block.strayRuns).toEqual([
      expect.objectContaining({ text: '          ', underline: true }),
    ])
  })

  it('has no line of text when nothing is drawn on the spaces', async () => {
    const doc = await parseDocx(
      await buildDocx({ bodyXml: `<w:p>${shape}${t('          ')}</w:p>` }),
    )
    expect(doc.blocks[0].textboxes).toHaveLength(1)
    expect(doc.blocks[0].strayRuns).toBeUndefined()
  })
})
