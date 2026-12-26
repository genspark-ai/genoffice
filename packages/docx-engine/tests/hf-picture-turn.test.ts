import { describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import { parseDocx, saveDocx, type HeaderFooter } from '../src/index'
import { buildDocx } from './helpers/build-docx'

/**
 * A turned picture of a header or footer part (pic a:xfrm rot): the
 * part's picture list tells the angle, on a line of its own and floating alike.
 */

const NS =
  ' xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"' +
  ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"' +
  ' xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"' +
  ' xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"' +
  ' xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"'

const pic = (id: number, rot: number | null) =>
  '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
  `<pic:pic><pic:nvPicPr><pic:cNvPr id="${id}" name="Picture ${id}"/><pic:cNvPicPr/></pic:nvPicPr>` +
  '<pic:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
  `<pic:spPr><a:xfrm${rot == null ? '' : ` rot="${rot}"`}><a:off x="0" y="0"/><a:ext cx="1524000" cy="762000"/></a:xfrm>` +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic>'

const inline = (id: number, rot: number | null) =>
  '<w:p><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">' +
  `<wp:extent cx="1524000" cy="762000"/><wp:docPr id="${id}" name="Picture ${id}"/>` +
  `${pic(id, rot)}</wp:inline></w:drawing></w:r></w:p>`

const anchored = (id: number, rot: number | null) =>
  '<w:p><w:r><w:drawing><wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0"' +
  ' relativeHeight="251659264" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">' +
  '<wp:simplePos x="0" y="0"/>' +
  '<wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>' +
  '<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>' +
  '<wp:extent cx="1524000" cy="762000"/><wp:wrapSquare wrapText="bothSides"/>' +
  `<wp:docPr id="${id}" name="Picture ${id}"/>${pic(id, rot)}</wp:anchor></w:drawing>` +
  '<w:t>Text around the picture</w:t></w:r></w:p>'

const RELS =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
  '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/>' +
  '</Relationships>'

function bytesOf(kind: 'header' | 'footer', inner: string) {
  const tag = kind === 'header' ? 'w:hdr' : 'w:ftr'
  return buildDocx({
    bodyXml: '<w:p><w:r><w:t>Body</w:t></w:r></w:p>',
    withImage: true,
    extraRels: `<Relationship Id="rId20" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${kind}" Target="${kind}1.xml"/>`,
    sectPrExtra: `<w:${kind}Reference w:type="default" r:id="rId20"/>`,
    extraParts: [
      {
        path: `word/${kind}1.xml`,
        xml: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><${tag}${NS}>${inner}</${tag}>`,
        contentType: `application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}+xml`,
      },
      {
        path: `word/_rels/${kind}1.xml.rels`,
        xml: RELS,
        contentType: 'application/vnd.openxmlformats-package.relationships+xml',
      },
    ],
  })
}

async function imagesOf(kind: 'header' | 'footer', inner: string) {
  const doc = await parseDocx(await bytesOf(kind, inner))
  return Object.values(doc.hfParts ?? {})[0].images ?? []
}

describe('the turn of a header or footer picture', () => {
  it('is read for a picture on a line of its own', async () => {
    const images = await imagesOf('header', inline(1, 37 * 60000))
    expect(images).toHaveLength(1)
    expect(images[0].floating).toBeUndefined()
    expect(images[0].rotationDeg).toBe(37)
    // the size stays the one the file gives, before the turn
    expect(images[0].widthPx).toBe(160)
    expect(images[0].heightPx).toBe(80)
  })

  it('is read for a floating picture, in a footer too', async () => {
    for (const kind of ['header', 'footer'] as const) {
      const images = await imagesOf(kind, anchored(1, 37 * 60000))
      expect(images).toHaveLength(1)
      expect(images[0].floating).toBe(true)
      expect(images[0].rotationDeg).toBe(37)
    }
  })

  it('counts a turn against the clock from the full circle', async () => {
    const images = await imagesOf('header', inline(1, -45 * 60000))
    expect(images[0].rotationDeg).toBe(315)
  })

  it('leaves an upright picture without an angle', async () => {
    const images = await imagesOf('header', inline(1, null) + anchored(2, 0))
    expect(images).toHaveLength(2)
    for (const image of images) expect(image.rotationDeg).toBeUndefined()
  })
})

describe('the turn of a header or footer picture through a save', () => {
  const TEXT = '<w:p><w:r><w:t>Quarterly review</w:t></w:r></w:p>'

  it.each(['header', 'footer'] as const)(
    'stays in a %s whose text was edited, on a line of its own and floating',
    async (kind) => {
      const parsed = await parseDocx(
        await bytesOf(kind, TEXT + inline(1, 37 * 60000) + anchored(2, 37 * 60000)),
      )
      const paras = (kind === 'header' ? parsed.headerParas : parsed.footerParas) ?? []
      const edited: HeaderFooter = {
        text: 'Annual review',
        paras: paras.map((p, i) => (i === 0 ? { ...p, runs: [{ text: 'Annual review' }] } : p)),
      }
      const saved = await saveDocx(parsed, [], { [kind]: edited })
      const xml = await (await JSZip.loadAsync(saved)).file(`word/${kind}1.xml`)!.async('string')
      expect(xml).toContain('Annual review')
      expect(xml.match(/<a:xfrm rot="2220000">/g)).toHaveLength(2)
      const images = Object.values((await parseDocx(saved)).hfParts ?? {})[0].images ?? []
      expect(
        images
          .map((image) => `${image.floating ? 'floating' : 'own line'} ${image.rotationDeg}`)
          .sort(),
      ).toEqual(['floating 37', 'own line 37'])
    },
  )
})
