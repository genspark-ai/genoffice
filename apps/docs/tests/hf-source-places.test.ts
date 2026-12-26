/**
 * The paragraphs of a header or footer name their places in the part
 * (HfParagraph.source). The strip editor and the text view keep the place on
 * each paragraph they hand back, so the save writes each where it came from.
 */
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import {
  PAGE_MARK,
  parseDocx,
  saveDocx,
  type HeaderFooter,
  type HfParagraph,
  type HfPartInfo,
  type SectionInfo,
} from '@genoffice/docx-engine'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { hfDocJson, hfEditablePara, hfValueFromDoc } from '../src/renderer/editor/hf-editor'
import { applyHfText, hfDetached, hfEditText } from '../src/renderer/editor/hf-text'
import { resolveHf, withHfLink, type HfSectionState } from '../src/renderer/hf-sections'

const IMAGE_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image'
const RELS = `<Relationship Id="rId1" Type="${IMAGE_REL}" Target="media/image1.png"/>`
const WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape'
const ANCHOR_OPEN =
  '<wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0"' +
  ' relativeHeight="251659264" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">' +
  '<wp:simplePos x="0" y="0"/>' +
  '<wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>' +
  '<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>'
const picture = (id: number) =>
  `<w:r><w:drawing>${ANCHOR_OPEN}<wp:extent cx="1524000" cy="762000"/>` +
  `<wp:wrapSquare wrapText="bothSides"/><wp:docPr id="${id}" name="Picture ${id}"/>` +
  '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
  `<pic:pic><pic:nvPicPr><pic:cNvPr id="${id}" name="Picture ${id}"/><pic:cNvPicPr/></pic:nvPicPr>` +
  '<pic:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
  '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1524000" cy="762000"/></a:xfrm>' +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData>' +
  '</a:graphic></wp:anchor></w:drawing></w:r>'
const textBox = (id: number, inside: string) =>
  `<w:r><w:drawing>${ANCHOR_OPEN}<wp:extent cx="1524000" cy="400000"/><wp:wrapNone/>` +
  `<wp:docPr id="${id}" name="Text Box ${id}"/><a:graphic><a:graphicData uri="${WPS}">` +
  `<wps:wsp xmlns:wps="${WPS}"><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/>` +
  '<a:ext cx="1524000" cy="400000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' +
  `</wps:spPr><wps:txbx><w:txbxContent><w:p><w:r><w:t>${inside}</w:t></w:r></w:p>` +
  '</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic>' +
  '</wp:anchor></w:drawing></w:r>'
const text = (t: string) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`
const para = (inner: string, pPr = '') => `<w:p>${pPr}${inner}</w:p>`
const line = (t: string, pPr = '') => para(text(t), pPr)
const RIGHT = '<w:pPr><w:jc w:val="right"/></w:pPr>'
const control = (id: number, content: string) =>
  `<w:sdt><w:sdtPr><w:id w:val="${id}"/></w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`
const PAGE_FIELD =
  '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
  '<w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>' +
  '<w:r><w:fldChar w:fldCharType="end"/></w:r>'

const build = (inner: string) =>
  buildDocx({
    bodyXml: '<w:p><w:r><w:t>body</w:t></w:r></w:p>',
    withImage: true,
    headerXml: inner,
    headerRelsXml: RELS,
  })
const partOf = async (bytes: Uint8Array) =>
  (await JSZip.loadAsync(bytes)).file('word/header1.xml')!.async('string')
const textOf = (p: HfParagraph) => p.runs.map((r) => r.text).join('')
/** the header as the app holds it once read */
async function read(bytes: Uint8Array) {
  const parsed = await parseDocx(bytes)
  const paras = parsed.headerParas ?? []
  const value: HeaderFooter = {
    text: paras.map(textOf).join(''),
    paras,
    pageNumber: paras.some((p) => textOf(p).includes(PAGE_MARK)),
  }
  return { parsed, value }
}
/** each paragraph of a part: [n] for a drawing, {text} for a text box, then its text */
const linesOf = (xml: string) =>
  xml
    .replace(/^[\s\S]*?<w:hdr\b[^>]*>/, '')
    .replace(
      /<w:txbxContent>[\s\S]*?<w:t[^>]*>([^<]*)<\/w:t>[\s\S]*?<\/w:txbxContent>/g,
      '<box t="$1"/>',
    )
    .split(/(?=<w:p[ >])/)
    .filter((p) => p.startsWith('<w:p'))
    .map(
      (p) =>
        [...p.matchAll(/<wp:docPr id="(\d+)"/g)].map((m) => `[${m[1]}]`).join('') +
        [...p.matchAll(/<box t="([^"]*)"\/>/g)].map((m) => `{${m[1]}}`).join('') +
        (p.includes('<w:instrText') ? '<PAGE>' : '') +
        [...p.matchAll(/<w:t[^>]*>([^<]*)<\/w:t>/g)].map((m) => m[1]).join(''),
    )

const SHAPES: Record<string, string> = {
  'a floating text box between two lines':
    line('Above') + para(textBox(5, 'In the box')) + line('Under', RIGHT),
  'a floating text box last': line('Above', RIGHT) + para(textBox(5, 'In the box')),
  'only a floating text box': para(textBox(5, 'In the box')),
  'a text box beside text': para(textBox(5, 'In the box') + text('Beside box')) + line('Under'),
  'a picture on its own line': line('Above') + para(picture(7)) + line('Under'),
  'a picture last': line('Above') + para(picture(7)),
  'text beside a picture': line('Above') + para(picture(7) + text('Beside')) + line('Under'),
  'a page number beside a picture': para(picture(7) + PAGE_FIELD) + line('Under'),
  'a content control': line('Above') + control(1, line('One') + line('Two')) + line('Under'),
  'boxes, controls and pictures':
    para(textBox(5, 'In the box')) +
    control(1, line('In control')) +
    para(picture(7) + PAGE_FIELD) +
    para(picture(8)) +
    line('Under'),
}
const TEXTS = (listed: string) => {
  const lines = listed.split('\n')
  return [
    listed,
    '',
    'Solo',
    'One\nTwo',
    `${listed}\nExtra`,
    lines.slice(0, -1).join('\n'),
    lines.slice(1).join('\n'),
    lines.map((l, i) => (i === 0 ? '' : l)).join('\n'),
    lines.map((l) => `${l}!`).join('\n'),
  ]
}

describe('setting the text of a header as lines', () => {
  it.each(Object.entries(SHAPES))(
    'is the same set twice, and set again after a save: %s',
    async (_name, inner) => {
      const { parsed, value } = await read(await build(inner))
      const boxes = (v: HeaderFooter) => v.paras!.filter((p) => p.source?.box).map(textOf)
      for (const asked of TEXTS(hfEditText(value))) {
        const once = applyHfText(value, asked)
        expect(applyHfText(once, asked).paras, asked).toEqual(once.paras)
        expect(applyHfText(once, hfEditText(once)).paras, asked).toEqual(once.paras)
        expect(boxes(once), asked).toEqual(boxes(value))
        const saved = await saveDocx(parsed, [], { header: once })
        const first = await partOf(saved)
        const reopened = await read(saved)
        const again = await saveDocx(reopened.parsed, [], {
          header: applyHfText(reopened.value, asked),
        })
        expect(linesOf(await partOf(again)), asked).toEqual(linesOf(first))
      }
    },
  )

  it('lists the text paragraphs, and the line of a picture or a floating box as a blank line, not the text of the box', async () => {
    const { value } = await read(
      await build(
        line('Above') + para(picture(7)) + line('Middle') + para(textBox(5, 'In the box')),
      ),
    )
    expect(value.paras!.map((p) => [textOf(p), !!p.lineOnly, !!p.source?.box])).toEqual([
      ['Above', false, false],
      ['', true, false],
      ['Middle', false, false],
      ['', true, false],
      ['In the box', false, true],
    ])
    expect(hfEditText(value)).toBe('Above\n\nMiddle\n')
  })

  it('leaves the box alone and adds a line in the format of the last text line, saved after it', async () => {
    const { parsed, value } = await read(
      await build(line('Above', RIGHT) + para(textBox(5, 'In the box'))),
    )
    const next = applyHfText(value, 'Above\nMore')
    expect(next.paras!.map((p) => [textOf(p), p.align, p.source?.at, !!p.lineOnly])).toEqual([
      ['Above', 'right', '0', false],
      ['More', 'right', undefined, false],
      ['', undefined, '1', true],
      ['In the box', undefined, '1', false],
    ])
    const xml = await partOf(await saveDocx(parsed, [], { header: next }))
    expect(linesOf(xml)).toEqual(['Above', 'More', '[5]{In the box}'])
  })

  it('puts text on the text paragraphs, never in the line of a picture', async () => {
    const { parsed, value } = await read(
      await build(para(picture(7)) + line('Above') + line('Under')),
    )
    const next = applyHfText(value, 'One\nTwo')
    expect(next.paras!.map((p) => [textOf(p), p.source?.at])).toEqual([
      ['', '0'],
      ['One', '1'],
      ['Two', '2'],
    ])
    const xml = await partOf(await saveDocx(parsed, [], { header: next }))
    expect(linesOf(xml)).toEqual(['[7]', 'One', 'Two'])
  })

  it('a line cleared beside a picture reads back as the same lines', async () => {
    const { parsed, value } = await read(
      await build(line('Above') + para(picture(7) + text('Beside')) + line('Under')),
    )
    const asked = 'Above\n\nUnder'
    const saved = await saveDocx(parsed, [], { header: applyHfText(value, asked) })
    expect(linesOf(await partOf(saved))).toEqual(['Above', '[7]', 'Under'])
    const reopened = await read(saved)
    expect(hfEditText(reopened.value)).toBe(asked)
    const again = await saveDocx(reopened.parsed, [], {
      header: applyHfText(reopened.value, asked),
    })
    expect(linesOf(await partOf(again))).toEqual(['Above', '[7]', 'Under'])
  })

  it('the page number follows its field', async () => {
    const { parsed, value } = await read(await build(para(PAGE_FIELD) + line('Under')))
    expect(hfEditText(value)).toBe('{PAGE}\nUnder')
    const without = applyHfText(value, 'Title\nUnder')
    expect(without.pageNumber).toBe(false)
    const xml = await partOf(await saveDocx(parsed, [], { header: without }))
    expect(linesOf(xml)).toEqual(['Title', 'Under'])
    expect(applyHfText(value, 'Title {PAGE}').pageNumber).toBe(true)
    // a typed '#' that stands for the number keeps standing for it
    expect(applyHfText({ text: '- # -', pageNumber: true }, '- # -').pageNumber).toBe(true)
  })
})

describe('the places of the paragraphs through the strip editor', () => {
  const INNER =
    line('Above') +
    control(1, line('In control')) +
    para(picture(7) + text('Beside')) +
    para(textBox(5, 'In the box')) +
    line('Under')

  it('an untouched strip hands every place back', async () => {
    const { value } = await read(await build(INNER))
    const back = hfValueFromDoc(hfDocJson(value), value)
    expect(back.paras!.map((p) => [textOf(p), p.source])).toEqual(
      value.paras!.map((p) => [textOf(p), p.source]),
    )
    expect(back.sourcePlaces).toBe(true)
  })

  it('text read out of a text box is shown, not edited', async () => {
    const { value } = await read(await build(INNER))
    const box = value.paras!.find((p) => p.source?.box)!
    expect(hfEditablePara(box)).toBe(false)
    expect(
      hfEditablePara({ runs: [{ text: 'In an inline box' }], source: { at: '0', box: true } }),
    ).toBe(false)
    const doc = hfDocJson(value)
    expect(doc.content!.some((n) => JSON.stringify(n).includes('In the box'))).toBe(false)
  })

  it('a paragraph cut in two keeps its place on one half, the other stands beside it; a typed one has none; a deleted one is gone', async () => {
    const { parsed, value } = await read(await build(INNER))
    const doc = hfDocJson(value)
    const nodes = doc.content!
    const beside = nodes.findIndex((n) => JSON.stringify(n).includes('Beside'))
    const half = { ...nodes[beside], content: [{ type: 'text', text: 'Tail' }] }
    const typed = { type: 'docParagraph', content: [{ type: 'text', text: 'Typed' }] }
    const edited = [...nodes.slice(1, beside + 1), half, typed, ...nodes.slice(beside + 1)]
    const back = hfValueFromDoc({ type: 'doc', content: edited }, value)
    expect(back.paras!.map((p) => [textOf(p), p.source?.at, !!p.source?.box])).toEqual([
      ['In control', '1/0', false],
      ['Beside', '2', false],
      ['Tail', '2', false],
      ['Typed', undefined, false],
      ['', '3', false],
      ['In the box', '3', true],
      ['Under', '4', false],
    ])
    expect(back.paras![2].source).toEqual({ at: '2', half: 'after' })
    const xml = await partOf(await saveDocx(parsed, [], { header: back }))
    expect(linesOf(xml)).toEqual([
      'In control',
      '[7]Beside',
      'Tail',
      'Typed',
      '[5]{In the box}',
      'Under',
    ])
    expect(xml).toMatch(
      /<w:sdtContent><w:p>(?:(?!<\/w:p>).)*In control<\/w:t><\/w:r><\/w:p><\/w:sdtContent>/,
    )
  })
})

describe('Link to Previous switched off', () => {
  const stamped = (t: string, at: string): HfParagraph => ({ runs: [{ text: t }], source: { at } })
  const part = (t: string): HfPartInfo => ({
    text: t,
    hasPageNumber: false,
    paras: [stamped(t, '0')],
  })
  const section = (lastBlockIndex: number, header?: string): SectionInfo => ({
    settings: {} as SectionInfo['settings'],
    startType: 'nextPage',
    firstBlockIndex: 0,
    lastBlockIndex,
    sectPrXml: '',
    titlePg: false,
    headerRefs: header ? { default: header } : {},
    footerRefs: {},
  })
  const state = (second?: string): HfSectionState => ({
    sections: [section(10, 'rId1'), section(20, second)],
    edits: {},
    links: second ? { '20:header': true } : {},
    parsed: { hfParts: { rId1: part('first'), rId2: part('second') } },
  })

  it('the copy saved to another part names no place of the part it was read from', () => {
    for (const second of [undefined, 'rId2']) {
      const s = state(second)
      expect(resolveHf(s, 1, 'header', 'default').value?.paras?.[0].source).toEqual({ at: '0' })
      const copy = withHfLink(s, 1, 'header', 'default', false)!.edits['20:header']
      expect(copy.paras).toEqual([{ runs: [{ text: 'first' }] }])
      expect(copy.sourcePlaces).toBeUndefined()
    }
  })

  it('a copy for the part the section already shares keeps the places', () => {
    const copy = withHfLink(state('rId1'), 1, 'header', 'default', false)!.edits['20:header']
    expect(copy.paras).toEqual([stamped('first', '0')])
  })

  it('hfDetached takes the places off', () => {
    const value: HeaderFooter = { text: 'a', paras: [stamped('a', '0')], sourcePlaces: true }
    expect(hfDetached(value)).toEqual({ text: 'a', paras: [{ runs: [{ text: 'a' }] }] })
  })
})
