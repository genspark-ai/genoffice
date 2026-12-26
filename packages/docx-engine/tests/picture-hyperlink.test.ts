/**
 * A picture's hyperlink is kept on the picture, as Word keeps it: read from
 * the drawing (or the w:hyperlink the picture stands in), written back
 * without touching anything else, and named by a relationship at the save.
 */
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import {
  parseDocx,
  pictureHyperlinkOf,
  pictureHyperlinkToken,
  saveDocx,
  setPictureHyperlink,
  type Run,
  type SaveBlock,
} from '../src'
import { hasPictureHyperlinkToken, resolvePictureHyperlinkTokens } from '../src/picture-hyperlink'
import { buildDocx } from './helpers/build-docx'

const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main'
const HLINK_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink'

const graphic = (cNvPr = '<pic:cNvPr id="0" name="Picture 1"/>') =>
  '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
  `<pic:pic><pic:nvPicPr>${cNvPr}<pic:cNvPicPr/></pic:nvPicPr>` +
  '<pic:blipFill><a:blip r:embed="rId10"/><a:srcRect l="10000"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
  '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="952500" cy="476250"/></a:xfrm>' +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>' +
  '</a:graphicData></a:graphic>'

const inline = (docPr = '<wp:docPr id="1" name="Picture 1" descr="A logo"/>', cNvPr?: string) =>
  '<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">' +
  `<wp:extent cx="952500" cy="476250"/>${docPr}${graphic(cNvPr)}</wp:inline></w:drawing>`

const anchored = (docPr = '<wp:docPr id="2" name="Picture 2" descr="A photo"/>') =>
  '<w:drawing><wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" ' +
  'relativeHeight="251659264" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">' +
  '<wp:simplePos x="0" y="0"/>' +
  '<wp:positionH relativeFrom="column"><wp:posOffset>360000</wp:posOffset></wp:positionH>' +
  '<wp:positionV relativeFrom="paragraph"><wp:posOffset>120000</wp:posOffset></wp:positionV>' +
  '<wp:extent cx="952500" cy="476250"/><wp:effectExtent l="0" t="0" r="0" b="0"/>' +
  `<wp:wrapSquare wrapText="bothSides"/>${docPr}<wp:cNvGraphicFramePr/>` +
  `${graphic()}</wp:anchor></w:drawing>`

const click = (rId: string, extra = '') => `<a:hlinkClick xmlns:a="${A_NS}" r:id="${rId}"${extra}/>`
const linkedDocPr = (rId: string, extra = '') =>
  `<wp:docPr id="1" name="Picture 1" descr="A logo">${click(rId, extra)}</wp:docPr>`

const rels = new Map([
  ['rId7', { target: 'https://example.com/a?b=1&c=2', type: HLINK_TYPE, targetMode: 'External' }],
  ['rId8', { target: '#Place', type: HLINK_TYPE }],
])

const text = (t: string) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`

describe('reading a picture hyperlink', () => {
  it('reads the click of the drawing through the relationship it names', () => {
    expect(pictureHyperlinkOf(inline(linkedDocPr('rId7')), rels)).toEqual({
      href: 'https://example.com/a?b=1&c=2',
    })
    expect(
      pictureHyperlinkOf(inline(linkedDocPr('rId8', ' tooltip="Go &amp; see"')), rels),
    ).toEqual({ href: '#Place', tooltip: 'Go & see' })
  })

  it('has none for a plain picture, an unknown relationship or a drawing with no docPr', () => {
    expect(pictureHyperlinkOf(inline(), rels)).toBeNull()
    expect(pictureHyperlinkOf(inline(linkedDocPr('rId99')), rels)).toBeNull()
    expect(pictureHyperlinkOf('<w:pict><v:shape/></w:pict>', rels)).toBeNull()
  })

  it('reads the w:hyperlink a picture stands in when the picture has no click of its own', () => {
    const para = `<w:p><w:hyperlink r:id="rId7" w:tooltip="Tip" w:history="1"><w:r>${inline()}</w:r></w:hyperlink></w:p>`
    expect(pictureHyperlinkOf(para, rels)).toEqual({
      href: 'https://example.com/a?b=1&c=2',
      tooltip: 'Tip',
    })
    const place = `<w:p><w:hyperlink w:anchor="Place"><w:r>${inline()}</w:r></w:hyperlink></w:p>`
    expect(pictureHyperlinkOf(place, rels)).toEqual({ href: '#Place' })
    // a link that ended before the picture is not the picture's
    const before = `<w:p><w:hyperlink r:id="rId7">${text('site')}</w:hyperlink><w:r>${inline()}</w:r></w:p>`
    expect(pictureHyperlinkOf(before, rels)).toBeNull()
  })

  it('reads a link set in this session before the save names its relationship', () => {
    const pending = setPictureHyperlink(inline(), { href: 'https://new.example/x y' })
    expect(pictureHyperlinkOf(pending, new Map())).toEqual({ href: 'https://new.example/x y' })
  })
})

describe('writing a picture hyperlink', () => {
  it('adds the click to the docPr and changes nothing else', () => {
    const before = inline()
    const after = setPictureHyperlink(before, { href: 'https://example.com', tooltip: 'A "tip"' })
    const token = pictureHyperlinkToken('https://example.com')
    const added = `<wp:docPr id="1" name="Picture 1" descr="A logo"><a:hlinkClick xmlns:a="${A_NS}" r:id="${token}" tooltip="A &quot;tip&quot;"/></wp:docPr>`
    expect(after).toBe(before.replace('<wp:docPr id="1" name="Picture 1" descr="A logo"/>', added))
    // size, crop, alternative text and the picture itself are the same bytes
    expect(setPictureHyperlink(after, null)).toBe(before)
  })

  it('keeps a floating picture floating where it is', () => {
    const before = anchored()
    const after = setPictureHyperlink(before, { href: 'https://example.com' })
    expect(after.replace(/<a:hlinkClick[^>]*\/>/, '').replace('></wp:docPr>', '/>')).toBe(before)
    for (const kept of [
      '<wp:wrapSquare wrapText="bothSides"/>',
      '<wp:posOffset>360000</wp:posOffset>',
    ])
      expect(after).toContain(kept)
  })

  it('replaces the click a file has and keeps what else the docPr holds', () => {
    const ext = '<a:extLst><a:ext uri="{x}"/></a:extLst>'
    const docPr = `<wp:docPr id="1" name="Picture 1">${click('rId7', ' tooltip="Old"')}${ext}</wp:docPr>`
    const after = setPictureHyperlink(inline(docPr), { href: 'https://new.example' })
    const token = pictureHyperlinkToken('https://new.example')
    expect(after).toContain(
      `<wp:docPr id="1" name="Picture 1"><a:hlinkClick xmlns:a="${A_NS}" r:id="${token}"/>${ext}</wp:docPr>`,
    )
    expect(after).not.toContain('rId7')
    expect(setPictureHyperlink(inline(docPr), null)).toContain(
      `<wp:docPr id="1" name="Picture 1">${ext}</wp:docPr>`,
    )
  })

  it('keeps the copy on pic:cNvPr in step when the file has one, and adds none', () => {
    const copy = '<pic:cNvPr id="0" name="Picture 1"><a:hlinkClick r:id="rId7"/></pic:cNvPr>'
    const both = inline(linkedDocPr('rId7'), copy)
    const token = pictureHyperlinkToken('https://new.example')
    const changed = setPictureHyperlink(both, { href: 'https://new.example' })
    expect(changed).toContain(
      `<pic:cNvPr id="0" name="Picture 1"><a:hlinkClick r:id="${token}"/></pic:cNvPr>`,
    )
    expect(changed).not.toContain('rId7')
    const removed = setPictureHyperlink(both, null)
    expect(removed).toBe(inline())
    expect(setPictureHyperlink(inline(), { href: 'https://new.example' })).toContain(
      '<pic:cNvPr id="0" name="Picture 1"/>',
    )
  })

  it('points the w:hyperlink around the picture at the same place, or takes it off', () => {
    const para = `<w:p><w:hyperlink r:id="rId7" w:history="1"><w:r>${inline(linkedDocPr('rId7'))}</w:r></w:hyperlink></w:p>`
    const token = pictureHyperlinkToken('https://new.example')
    const changed = setPictureHyperlink(para, { href: 'https://new.example', tooltip: 'Tip' })
    expect(changed).toContain(`<w:hyperlink r:id="${token}" w:tooltip="Tip" w:history="1"><w:r>`)
    expect(changed).not.toContain('rId7')
    const place = setPictureHyperlink(para, { href: '#Place' })
    expect(place).toContain('<w:hyperlink w:anchor="Place" w:history="1"><w:r>')
    expect(setPictureHyperlink(para, null)).toBe(`<w:p><w:r>${inline()}</w:r></w:p>`)
  })

  it('leaves a link that ended before the picture alone', () => {
    const para = `<w:p><w:hyperlink r:id="rId7">${text('site')}</w:hyperlink><w:r>${inline()}</w:r></w:p>`
    const changed = setPictureHyperlink(para, { href: 'https://new.example' })
    expect(changed).toContain(`<w:hyperlink r:id="rId7">${text('site')}</w:hyperlink>`)
  })

  it('leaves a VML picture as it is', () => {
    const pict = '<w:pict><v:shape id="x"><v:imagedata r:id="rId10"/></v:shape></w:pict>'
    expect(setPictureHyperlink(pict, { href: 'https://example.com' })).toBe(pict)
  })

  it('names every pending link through the relationship the save gives it', () => {
    const xml =
      setPictureHyperlink(inline(), { href: 'https://a.example/?q=1&r=2' }) +
      setPictureHyperlink(anchored(), { href: '#Place' })
    expect(hasPictureHyperlinkToken(xml)).toBe(true)
    const asked: string[] = []
    const out = resolvePictureHyperlinkTokens(xml, (href) => {
      asked.push(href)
      return `rId${20 + asked.length}`
    })
    expect(asked).toEqual(['https://a.example/?q=1&r=2', '#Place'])
    expect(out).toContain('r:id="rId21"')
    expect(out).toContain('r:id="rId22"')
    expect(hasPictureHyperlinkToken(out)).toBe(false)
  })
})

const relsOf = async (bytes: Uint8Array, path = 'word/_rels/document.xml.rels') => {
  const zip = await JSZip.loadAsync(bytes)
  const xml = (await zip.file(path)?.async('string')) ?? ''
  return [...xml.matchAll(/<Relationship\b[^>]*>/g)].map((m) => ({
    id: /\bId="([^"]*)"/.exec(m[0])?.[1],
    type: /\bType="([^"]*)"/.exec(m[0])?.[1],
    target: /\bTarget="([^"]*)"/.exec(m[0])?.[1]?.replace(/&amp;/g, '&'),
    external: /TargetMode="External"/.test(m[0]),
  }))
}
/** the paragraphs of the body, without the section's own trailing element */
const paragraphs = (parsed: Awaited<ReturnType<typeof parseDocx>>) =>
  parsed.blocks.flatMap((block) =>
    block.type === 'paragraph' && block.runs ? [{ ...block, runs: block.runs }] : [],
  )
const documentXmlOf = async (bytes: Uint8Array) =>
  (await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string')) ?? ''

const wordLinked =
  `<w:p>${text('See ')}<w:hyperlink r:id="rId20" w:history="1"><w:r><w:rPr><w:noProof/></w:rPr>` +
  `${inline(linkedDocPr('rId20'), '<pic:cNvPr id="0" name="Picture 1"><a:hlinkClick r:id="rId20"/></pic:cNvPr>')}` +
  `</w:r></w:hyperlink>${text(' here.')}</w:p>` +
  `<w:p>${text('Around ')}<w:r>${anchored(`<wp:docPr id="2" name="Picture 2">${click('rId21', ' tooltip="Photo"')}</wp:docPr>`)}</w:r>${text(' it.')}</w:p>`
const wordRels =
  `<Relationship Id="rId20" Type="${HLINK_TYPE}" Target="https://word.example/in-line" TargetMode="External"/>` +
  `<Relationship Id="rId21" Type="${HLINK_TYPE}" Target="https://word.example/floating" TargetMode="External"/>`

describe('a linked picture made in Word, opened and saved', () => {
  it('reads both links', async () => {
    const parsed = await parseDocx(
      await buildDocx({ bodyXml: wordLinked, withImage: true, extraRels: wordRels }),
    )
    const runs = parsed.blocks.flatMap((b) => ('runs' in b ? (b.runs ?? []) : []))
    const pictures = runs.filter((run: Run) => run.image)
    expect(pictures.map((run) => run.image?.hyperlink)).toEqual([
      { href: 'https://word.example/in-line' },
      { href: 'https://word.example/floating', tooltip: 'Photo' },
    ])
    // the picture in a line of text also stands in the link of the text
    expect(pictures[0]?.link?.href).toBe('https://word.example/in-line')
    expect(pictures[1]?.link).toBeUndefined()
  })

  it('keeps the links through a save that rewrites their paragraphs', async () => {
    const source = await buildDocx({ bodyXml: wordLinked, withImage: true, extraRels: wordRels })
    const parsed = await parseDocx(source)
    const blocks = paragraphs(parsed).map((block) => ({
      kind: 'generated',
      docxIndex: block.docxIndex,
      block: {
        type: 'paragraph',
        runs: block.runs.map((run, i) =>
          i === 0 && !run.image ? { ...run, text: `${run.text}!` } : run,
        ),
      },
    })) as SaveBlock[]
    const bytes = await saveDocx(parsed, blocks)
    const xml = await documentXmlOf(bytes)
    expect(xml).toContain('See !')
    // the drawings are the bytes they were, clicks included
    expect(xml).toContain(linkedDocPr('rId20'))
    expect(xml).toContain(
      '<pic:cNvPr id="0" name="Picture 1"><a:hlinkClick r:id="rId20"/></pic:cNvPr>',
    )
    expect(xml).toContain(
      `<wp:docPr id="2" name="Picture 2">${click('rId21', ' tooltip="Photo"')}</wp:docPr>`,
    )
    const saved = await relsOf(bytes)
    expect(saved.find((r) => r.id === 'rId20')).toMatchObject({
      target: 'https://word.example/in-line',
      external: true,
    })
    expect(saved.find((r) => r.id === 'rId21')).toMatchObject({
      target: 'https://word.example/floating',
      external: true,
    })
    const reparsed = await parseDocx(bytes)
    const pictures = reparsed.blocks
      .flatMap((b) => ('runs' in b ? (b.runs ?? []) : []))
      .filter((run: Run) => run.image)
    expect(pictures.map((run) => run.image?.hyperlink?.href)).toEqual([
      'https://word.example/in-line',
      'https://word.example/floating',
    ])
  })

  it('is the same file after a save nothing was changed for', async () => {
    const source = await buildDocx({ bodyXml: wordLinked, withImage: true, extraRels: wordRels })
    const parsed = await parseDocx(source)
    const bytes = await saveDocx(
      parsed,
      paragraphs(parsed).map((b) => ({ kind: 'original', docxIndex: b.docxIndex! })) as SaveBlock[],
    )
    expect(await documentXmlOf(bytes)).toBe(await documentXmlOf(source))
    expect(await relsOf(bytes)).toEqual(await relsOf(source))
  })
})

describe('a link set here, saved and opened again', () => {
  it('writes one relationship per place: an address outside, a place of the document inside', async () => {
    const body =
      `<w:p>${text('One ')}<w:r>${inline()}</w:r></w:p>` +
      `<w:p>${text('Two ')}<w:r>${anchored()}</w:r></w:p>` +
      `<w:p>${text('Three ')}<w:r>${inline('<wp:docPr id="3" name="Picture 3"/>')}</w:r></w:p>`
    const parsed = await parseDocx(await buildDocx({ bodyXml: body, withImage: true }))
    const links = [
      { href: 'https://example.com/?a=1&b=2', tooltip: 'Tip' },
      { href: 'https://example.com/?a=1&b=2' },
      { href: '#Place' },
    ]
    let n = 0
    const was = paragraphs(parsed)
      .flatMap((b) => b.runs)
      .filter((run) => run.image)
    const blocks = paragraphs(parsed).map((block) => ({
      kind: 'generated',
      docxIndex: block.docxIndex,
      block: {
        type: 'paragraph',
        runs: block.runs.map((run) =>
          run.image
            ? {
                ...run,
                image: { ...run.image, xml: setPictureHyperlink(run.image.xml, links[n++]!) },
              }
            : run,
        ),
      },
    })) as SaveBlock[]
    const bytes = await saveDocx(parsed, blocks)
    const xml = await documentXmlOf(bytes)
    expect(xml).not.toContain('aidocs-hlink:')
    const made = (await relsOf(bytes)).filter((r) => r.type === HLINK_TYPE)
    expect(made).toHaveLength(2)
    expect(made.find((r) => r.external)?.target).toBe('https://example.com/?a=1&b=2')
    expect(made.find((r) => !r.external)?.target).toBe('#Place')
    const pictures = (await parseDocx(bytes)).blocks
      .flatMap((b) => ('runs' in b ? (b.runs ?? []) : []))
      .filter((run: Run) => run.image)
    expect(pictures.map((run) => run.image?.hyperlink)).toEqual(links)
    // still the pictures they were: size, wrap, place, crop and alternative text
    const { hyperlink: _link, xml: _xml, ...rest } = pictures[1]!.image!
    const { xml: _wasXml, ...wasRest } = was[1]!.image!
    expect(rest).toEqual(wasRest)
    expect(pictures.map((run) => run.image?.wrap ?? null)).toEqual(
      was.map((run) => run.image?.wrap ?? null),
    )
    expect(pictures.map((run) => [run.image?.widthPx, run.image?.heightPx])).toEqual([
      [100, 50],
      [100, 50],
      [100, 50],
    ])
    for (const kept of ['descr="A logo"', 'descr="A photo"', '<a:srcRect l="10000"/>'])
      expect(xml).toContain(kept)
  })
})
