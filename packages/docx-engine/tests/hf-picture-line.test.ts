/**
 * A picture alone in a paragraph of a header or footer stands on a line of
 * its own between the lines of text: the part's picture list tells which line
 * and where it stands, and a save of the edited text leaves the picture's
 * paragraph where it stood.
 */
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { parseDocx, saveDocx, type HeaderFooter, type HfParagraph } from '../src/index'
import { buildDocx } from './helpers/build-docx'

const IMAGE_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image'
const RELS = `<Relationship Id="rId1" Type="${IMAGE_REL}" Target="media/image1.png"/>`
const pic = (id: number) =>
  '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
  `<pic:pic><pic:nvPicPr><pic:cNvPr id="${id}" name="Picture ${id}"/><pic:cNvPicPr/></pic:nvPicPr>` +
  '<pic:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
  '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1524000" cy="762000"/></a:xfrm>' +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic>'
const inline = (id: number) =>
  '<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">' +
  `<wp:extent cx="1524000" cy="762000"/><wp:docPr id="${id}" name="Picture ${id}"/>${pic(id)}` +
  '</wp:inline></w:drawing></w:r>'
const text = (t: string) => `<w:p><w:r><w:t>${t}</w:t></w:r></w:p>`
/** pictures alone in a paragraph with its own spacing: 6 pt before, 12 pt after */
const picture = (...ids: number[]) =>
  `<w:p><w:pPr><w:spacing w:before="120" w:after="240"/></w:pPr>${ids.map(inline).join('')}</w:p>`

type Kind = 'header' | 'footer'
const build = (kind: Kind, inner: string) =>
  buildDocx({
    bodyXml: '<w:p><w:r><w:t>body</w:t></w:r></w:p>',
    withImage: true,
    [`${kind}Xml`]: inner,
    [`${kind}RelsXml`]: RELS,
  })
const parasOf = (parsed: Awaited<ReturnType<typeof parseDocx>>, kind: Kind) =>
  (kind === 'header' ? parsed.headerParas : parsed.footerParas) ?? []
const linesOf = async (bytes: Uint8Array, kind: Kind) => {
  const xml = await (await JSZip.loadAsync(bytes)).file(`word/${kind}1.xml`)!.async('string')
  return (xml.match(/<w:p[ >][\s\S]*?<\/w:p>/g) ?? []).map((p) => {
    const ids = [...p.matchAll(/<wp:docPr id="(\d+)"/g)].map((m) => m[1])
    const words = [...p.matchAll(/<w:t[^>]*>([^<]*)<\/w:t>/g)].map((m) => m[1]).join('')
    return ids.length ? `[picture ${ids.join(' ')}]${words}` : words
  })
}
const edited = (paras: HfParagraph[], change: Record<number, string>): HeaderFooter => {
  const next = paras.map((p, i) => (i in change ? { ...p, runs: [{ text: change[i] }] } : p))
  return { text: next.map((p) => p.runs.map((r) => r.text).join('')).join(''), paras: next }
}

/** a floating picture alone in its paragraph: the paragraph keeps a line of the strip */
const drawing = (id: number) =>
  '<w:p><w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0"' +
  ' relativeHeight="2" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">' +
  '<wp:simplePos x="0" y="0"/>' +
  '<wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>' +
  '<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>' +
  `<wp:extent cx="1524000" cy="762000"/><wp:wrapSquare wrapText="bothSides"/><wp:docPr id="${id}" name="Picture ${id}"/>${pic(id)}` +
  '</wp:anchor></w:drawing></w:r></w:p>'

describe.each(['header', 'footer'] as const)('pictures on lines of their own in a %s', (kind) => {
  const STRIP =
    text('Line one') + picture(11) + text('Line two') + picture(12, 13) + picture(14) + text('End')

  it('tell the line each stands on and where it stands among the paragraphs', async () => {
    const parsed = await parseDocx(await build(kind, STRIP))
    expect(parasOf(parsed, kind).map((p) => p.runs.map((r) => r.text).join(''))).toEqual([
      'Line one',
      'Line two',
      'End',
    ])
    const images = Object.values(parsed.hfParts ?? {})[0].images ?? []
    expect(images.map((i) => i.line)).toEqual([
      { n: 0, before: 1, spaceBefore: 120, spaceAfter: 240, at: '1' },
      { n: 1, before: 2, spaceBefore: 120, spaceAfter: 240, at: '3' },
      { n: 1, before: 2, spaceBefore: 120, spaceAfter: 240, at: '3' },
      { n: 2, before: 2, spaceBefore: 120, spaceAfter: 240, at: '4' },
    ])
  })

  it('a picture after the last paragraph stands after it; a floating one is on no line', async () => {
    const floating =
      '<w:p><w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0"' +
      ' relativeHeight="2" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">' +
      '<wp:simplePos x="0" y="0"/>' +
      '<wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>' +
      '<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>' +
      `<wp:extent cx="1524000" cy="762000"/><wp:wrapSquare wrapText="bothSides"/><wp:docPr id="20" name="Picture 20"/>${pic(20)}` +
      '</wp:anchor></w:drawing></w:r><w:r><w:t>Around</w:t></w:r></w:p>'
    const parsed = await parseDocx(
      await build(kind, floating + text('Only line') + `<w:p>${inline(11)}</w:p>`),
    )
    const images = Object.values(parsed.hfParts ?? {})[0].images ?? []
    expect(images.map((i) => [i.floating === true, i.line?.n, i.line?.before])).toEqual([
      [true, undefined, undefined],
      [false, 0, 2],
    ])
  })

  it('stay between the lines they stood between when the text is edited and saved', async () => {
    const parsed = await parseDocx(await build(kind, STRIP))
    const paras = parasOf(parsed, kind)
    const saved = await saveDocx(parsed, [], {
      [kind]: edited(paras, { 0: 'Line one, edited', 2: 'End, edited' }),
    })
    expect(await linesOf(saved, kind)).toEqual([
      'Line one, edited',
      '[picture 11]',
      'Line two',
      '[picture 12 13]',
      '[picture 14]',
      'End, edited',
    ])
    // and read back on the same lines
    const again = Object.values((await parseDocx(saved)).hfParts ?? {})[0].images ?? []
    expect(again.map((i) => [i.line?.n, i.line?.before])).toEqual([
      [0, 1],
      [1, 2],
      [1, 2],
      [2, 2],
    ])
  })

  it('a line typed after another is saved in its place, above the picture that follows', async () => {
    const parsed = await parseDocx(await build(kind, STRIP))
    const [one, two, end] = parasOf(parsed, kind)
    const typed = (t: string): HfParagraph => ({ runs: [{ text: t }], samePlace: true })
    const saved = await saveDocx(parsed, [], {
      [kind]: { text: 'x', paras: [one, typed('Typed'), typed('Typed too'), two, end] },
    })
    expect(await linesOf(saved, kind)).toEqual([
      'Line one',
      'Typed',
      'Typed too',
      '[picture 11]',
      'Line two',
      '[picture 12 13]',
      '[picture 14]',
      'End',
    ])
    // read back: paragraphs of the part like the others, the pictures after them
    const again = await parseDocx(saved)
    expect(parasOf(again, kind).some((p) => p.samePlace)).toBe(false)
    const images = Object.values(again.hfParts ?? {})[0].images ?? []
    expect(images.map((i) => i.line?.before)).toEqual([3, 4, 4, 4])
  })

  it('lines typed after the line of a drawing are saved right after it, above the picture that follows', async () => {
    const parsed = await parseDocx(
      await build(kind, drawing(20) + picture(11) + text('Line one') + drawing(21) + picture(12)),
    )
    const [first, one, second] = parasOf(parsed, kind)
    expect([first, one, second].map((p) => [p.lineOnly, p.source?.at])).toEqual([
      [true, '0'],
      [undefined, '2'],
      [true, '3'],
    ])
    const typed = (t: string): HfParagraph => ({
      runs: t ? [{ text: t }] : [],
      samePlace: true,
    })
    const saved = await saveDocx(parsed, [], {
      [kind]: {
        text: 'x',
        paras: [first, typed('Typed'), typed(''), typed('Typed too'), one, second, typed('Last')],
      },
    })
    expect(await linesOf(saved, kind)).toEqual([
      '[picture 20]',
      'Typed',
      '',
      'Typed too',
      '[picture 11]',
      'Line one',
      '[picture 21]',
      'Last',
      '[picture 12]',
    ])
    // typed in the line itself, it joins the drawing's paragraph; in a strip without any other text
    const alone = await parseDocx(await build(kind, drawing(20) + picture(11)))
    const [line] = parasOf(alone, kind)
    const inLine = await saveDocx(alone, [], {
      [kind]: { text: 'x', paras: [{ ...line, runs: [{ text: 'In it' }] }, typed('Typed')] },
    })
    expect(await linesOf(inLine, kind)).toEqual(['[picture 20]In it', 'Typed', '[picture 11]'])
    // nothing typed: every paragraph as it was
    const same = await saveDocx(parsed, [], { [kind]: edited([first, one, second], { 1: 'New' }) })
    expect(await linesOf(same, kind)).toEqual([
      '[picture 20]',
      '[picture 11]',
      'New',
      '[picture 21]',
      '[picture 12]',
    ])
  })

  it('a line typed at the end goes after the last paragraph of the text; one taken out leaves the others where they stand', async () => {
    const parsed = await parseDocx(await build(kind, STRIP))
    const paras = parasOf(parsed, kind)
    const more = await saveDocx(parsed, [], {
      [kind]: { text: 'x', paras: [...paras, { runs: [{ text: 'One more' }] }] },
    })
    expect(await linesOf(more, kind)).toEqual([
      'Line one',
      '[picture 11]',
      'Line two',
      '[picture 12 13]',
      '[picture 14]',
      'End',
      'One more',
    ])
    const fewer = await saveDocx(parsed, [], {
      [kind]: { text: 'x', paras: [paras[0], paras[2]] },
    })
    expect(await linesOf(fewer, kind)).toEqual([
      'Line one',
      '[picture 11]',
      '[picture 12 13]',
      '[picture 14]',
      'End',
    ])
  })
})
