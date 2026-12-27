/**
 * Hyperlinks of the pictures a header or footer keeps on its own list: one on
 * a line of its own and a floating one. Read from the part, and a link put on,
 * changed or taken off written into the part with every other byte kept.
 */
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import {
  parseDocx,
  saveDocx,
  type HeaderFooter,
  type HfImage,
  type PictureHyperlink,
} from '../src/index'
import { buildDocx } from './helpers/build-docx'
import { packageXmlProblems } from './helpers/strict-xml'

const IMAGE_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image'
const LINK_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink'
const RELS =
  `<Relationship Id="rId1" Type="${IMAGE_REL}" Target="media/image1.png"/>` +
  `<Relationship Id="rId7" Type="${LINK_REL}" Target="https://example.com/old" TargetMode="External"/>`

const pic = (id: number) =>
  '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
  `<pic:pic><pic:nvPicPr><pic:cNvPr id="${id}" name="Picture ${id}"/><pic:cNvPicPr/></pic:nvPicPr>` +
  '<pic:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
  '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1524000" cy="762000"/></a:xfrm>' +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic>'
const docPr = (id: number, click = '') =>
  click
    ? `<wp:docPr id="${id}" name="Picture ${id}">${click}</wp:docPr>`
    : `<wp:docPr id="${id}" name="Picture ${id}"/>`
const CLICK =
  '<a:hlinkClick xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" r:id="rId7" tooltip="Old place"/>'
/** a picture alone in its paragraph, in the line */
const alone = (id: number, click = '') =>
  '<w:p><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">' +
  `<wp:extent cx="1524000" cy="762000"/>${docPr(id, click)}${pic(id)}` +
  '</wp:inline></w:drawing></w:r></w:p>'
/** a picture floating from a paragraph that also has text */
const floating = (id: number, click = '') =>
  '<w:p><w:r><w:drawing><wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0"' +
  ' relativeHeight="251659264" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">' +
  '<wp:simplePos x="0" y="0"/>' +
  '<wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>' +
  '<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>' +
  '<wp:extent cx="1524000" cy="762000"/><wp:wrapSquare wrapText="bothSides"/>' +
  `${docPr(id, click)}${pic(id)}</wp:anchor></w:drawing></w:r>` +
  '<w:r><w:t>Text around the picture</w:t></w:r></w:p>'
const TEXT = '<w:p><w:r><w:t>Quarterly review</w:t></w:r></w:p>'

type Kind = 'header' | 'footer'
const build = (kind: Kind, inner: string) =>
  buildDocx({
    bodyXml: '<w:p><w:r><w:t>body</w:t></w:r></w:p>',
    withImage: true,
    [`${kind}Xml`]: inner,
    [`${kind}RelsXml`]: RELS,
  })

async function partOf(bytes: Uint8Array, kind: Kind) {
  const zip = await JSZip.loadAsync(bytes)
  const xml = await zip.file(`word/${kind}1.xml`)!.async('string')
  const rels = await zip.file(`word/_rels/${kind}1.xml.rels`)!.async('string')
  const rel = (id: string | undefined) =>
    id ? (new RegExp(`<Relationship\\b[^>]*Id="${id}"[^>]*>`).exec(rels)?.[0] ?? '') : ''
  /** each picture's click as the relationship it names, '' for a picture without one */
  const clicks = [...xml.matchAll(/<wp:docPr\b[^>]*?(?:\/>|>[\s\S]*?<\/wp:docPr>)/g)].map((m) =>
    rel(/<a:hlinkClick\b[^>]*r:id="([^"]+)"/.exec(m[0])?.[1]),
  )
  return { xml, rels, clicks }
}
const imagesOf = async (bytes: Uint8Array): Promise<HfImage[]> =>
  Object.values((await parseDocx(bytes)).hfParts ?? {})[0].images ?? []
/** the strip as the file has it, with links put on its pictures and nothing else changed */
const withLinks = (
  parsed: Awaited<ReturnType<typeof parseDocx>>,
  kind: Kind,
  pictureHyperlinks: Record<number, PictureHyperlink | null>,
): HeaderFooter => ({
  text: (kind === 'header' ? parsed.headerText : parsed.footerText) ?? '',
  paras: (kind === 'header' ? parsed.headerParas : parsed.footerParas) ?? undefined,
  pictureOnly: true,
  pictureHyperlinks,
})
const withoutClicks = (xml: string) =>
  xml.replace(/<a:hlinkClick\b[^>]*\/>/g, '').replace(/(<wp:docPr\b[^>]*)><\/wp:docPr>/g, '$1/>')

describe.each(['header', 'footer'] as const)('hyperlinks of the pictures of a %s', (kind) => {
  const STRIP = TEXT + alone(11) + floating(12)

  it('each picture tells where its drawing stands and where it leads', async () => {
    const images = await imagesOf(await build(kind, TEXT + alone(11, CLICK) + floating(12)))
    expect(images.map((i) => [i.floating === true, i.hlinkDrawing, i.hlink])).toEqual([
      [false, 0, { href: 'https://example.com/old', tooltip: 'Old place' }],
      [true, 1, undefined],
    ])
  })

  it('a link is put on a picture on a line of its own and on a floating one', async () => {
    const bytes = await build(kind, STRIP)
    const before = await partOf(bytes, kind)
    const parsed = await parseDocx(bytes)
    const saved = await saveDocx(parsed, [], {
      [kind]: withLinks(parsed, kind, {
        0: { href: 'https://example.com/a?x=1&y=2' },
        1: { href: 'https://example.com/b', tooltip: 'Floating & linked' },
      }),
    })
    const after = await partOf(saved, kind)
    expect(after.clicks[0]).toContain('Target="https://example.com/a?x=1&amp;y=2"')
    expect(after.clicks[0]).toContain('TargetMode="External"')
    expect(after.clicks[0]).toContain(`Type="${LINK_REL}"`)
    expect(after.clicks[1]).toContain('Target="https://example.com/b"')
    expect(after.xml).toContain('tooltip="Floating &amp; linked"')
    expect(after.xml).not.toContain('aidocs-')
    // the pictures are the pictures they were, and nothing else of the part moved
    expect(withoutClicks(after.xml)).toBe(before.xml)
    expect(await packageXmlProblems(saved)).toEqual([])
    expect((await imagesOf(saved)).map((i) => i.hlink)).toEqual([
      { href: 'https://example.com/a?x=1&y=2' },
      { href: 'https://example.com/b', tooltip: 'Floating & linked' },
    ])
  })

  it('a link is changed, and taken off', async () => {
    const bytes = await build(kind, TEXT + alone(11, CLICK) + floating(12, CLICK))
    const parsed = await parseDocx(bytes)
    const saved = await saveDocx(parsed, [], {
      [kind]: withLinks(parsed, kind, { 0: { href: 'https://example.com/new' }, 1: null }),
    })
    const after = await partOf(saved, kind)
    expect(after.clicks[0]).toContain('Target="https://example.com/new"')
    expect(after.clicks[1]).toBe('')
    expect(after.xml.match(/<a:hlinkClick\b/g)).toHaveLength(1)
    expect((await imagesOf(saved)).map((i) => i.hlink)).toEqual([
      { href: 'https://example.com/new' },
      undefined,
    ])
    // the picture that lost its link is still a picture
    expect(after.xml.match(/<w:drawing>/g)).toHaveLength(2)
  })

  it('a place in the document is a link without an outside target', async () => {
    const parsed = await parseDocx(await build(kind, STRIP))
    const saved = await saveDocx(parsed, [], {
      [kind]: withLinks(parsed, kind, { 1: { href: '#Summary' } }),
    })
    const after = await partOf(saved, kind)
    expect(after.clicks[1]).toContain('Target="#Summary"')
    expect(after.clicks[1]).not.toContain('TargetMode')
    expect((await imagesOf(saved))[1].hlink).toEqual({ href: '#Summary' })
  })

  it('stays through a second save, and when the text of the strip is edited as well', async () => {
    const first = await parseDocx(await build(kind, STRIP))
    const once = await saveDocx(first, [], {
      [kind]: withLinks(first, kind, { 0: { href: 'https://example.com/a' } }),
    })
    const second = await parseDocx(once)
    const paras = (kind === 'header' ? second.headerParas : second.footerParas) ?? []
    const twice = await saveDocx(second, [], {
      [kind]: {
        text: 'Annual review',
        paras: paras.map((p, i) => (i === 0 ? { ...p, runs: [{ text: 'Annual review' }] } : p)),
        pictureHyperlinks: { 1: { href: 'https://example.com/b' } },
      },
    })
    const after = await partOf(twice, kind)
    expect(after.xml).toContain('Annual review')
    expect(after.xml.match(/Text around the picture/g)).toHaveLength(1)
    const links = (await imagesOf(twice)).map(
      (i) => `${i.floating ? 'floating' : 'own line'} ${i.hlink?.href}`,
    )
    expect(links.sort()).toEqual([
      'floating https://example.com/b',
      'own line https://example.com/a',
    ])
  })
})

describe('hyperlinks of header pictures in the other shapes files keep them in', () => {
  it('a hyperlink around a picture alone in its paragraph is read, follows a change and goes with the link', async () => {
    const wrapped =
      '<w:p><w:hyperlink r:id="rId7" w:tooltip="Old place" w:history="1"><w:r><w:drawing>' +
      '<wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="1524000" cy="762000"/>' +
      `${docPr(11)}${pic(11)}</wp:inline></w:drawing></w:r></w:hyperlink></w:p>`
    const bytes = await build('header', TEXT + wrapped)
    const parsed = await parseDocx(bytes)
    expect((await imagesOf(bytes))[0].hlink).toEqual({
      href: 'https://example.com/old',
      tooltip: 'Old place',
    })
    const changed = await partOf(
      await saveDocx(parsed, [], {
        header: withLinks(parsed, 'header', { 0: { href: 'https://example.com/new' } }),
      }),
      'header',
    )
    expect(changed.clicks[0]).toContain('Target="https://example.com/new"')
    const wrapId = /<w:hyperlink\b[^>]*r:id="([^"]+)"/.exec(changed.xml)?.[1]
    expect(changed.rels).toMatch(new RegExp(`Id="${wrapId}"[^>]*Target="https://example.com/new"`))
    const removed = await partOf(
      await saveDocx(parsed, [], { header: withLinks(parsed, 'header', { 0: null }) }),
      'header',
    )
    expect(removed.xml).not.toContain('<w:hyperlink')
    expect(removed.xml).not.toContain('<a:hlinkClick')
    expect(removed.xml.match(/<w:drawing>/g)).toHaveLength(1)
  })

  it('a text box, a group and a picture without a wp:docPr are not given an ordinal', async () => {
    const box =
      '<w:p><w:r><w:drawing><wp:anchor behindDoc="0" simplePos="0" locked="0" layoutInCell="1" allowOverlap="1" relativeHeight="2">' +
      '<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionH>' +
      '<wp:positionV relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionV>' +
      '<wp:extent cx="1524000" cy="762000"/><wp:wrapNone/><wp:docPr id="20" name="Box"/>' +
      '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
      '<wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:spPr>' +
      '<a:blipFill><a:blip r:embed="rId1"/></a:blipFill></wps:spPr><wps:bodyPr/></wps:wsp>' +
      '</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p>'
    const images = await imagesOf(await build('header', box + alone(11)))
    expect(images.filter((i) => i.hlinkDrawing !== undefined).map((i) => i.hlinkDrawing)).toEqual([
      1,
    ])
  })
})
