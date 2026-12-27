/**
 * A header or footer paragraph that shares its line with a floating picture
 * (or another drawing the strip's text does not hold): its text is shown and
 * edited in the strip, and a save writes it back once, beside the drawing.
 */
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { parseDocx, saveDocx, type HeaderFooter, type HfParagraph } from '../src/index'
import { hfHeldContent, hfWithHeld } from '../src/hf-held-content'
import { buildDocx } from './helpers/build-docx'

const IMAGE_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image'
const RELS = `<Relationship Id="rId1" Type="${IMAGE_REL}" Target="media/image1.png"/>`
const WP = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

const pic = (id: number) =>
  '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
  `<pic:pic><pic:nvPicPr><pic:cNvPr id="${id}" name="Picture ${id}"/><pic:cNvPicPr/></pic:nvPicPr>` +
  '<pic:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
  '<pic:spPr><a:xfrm rot="2220000"><a:off x="0" y="0"/><a:ext cx="1524000" cy="762000"/></a:xfrm>' +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic>'
/** a picture floating from its paragraph with text around it, turned 37 degrees */
const anchor = (id: number) =>
  '<w:drawing><wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0"' +
  ' relativeHeight="251659264" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">' +
  '<wp:simplePos x="0" y="0"/>' +
  '<wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>' +
  '<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>' +
  '<wp:extent cx="1524000" cy="762000"/><wp:wrapSquare wrapText="bothSides"/>' +
  `<wp:docPr id="${id}" name="Picture ${id}"/>${pic(id)}</wp:anchor></w:drawing>`
const text = (t: string) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`
const para = (inner: string) => `<w:p>${inner}</w:p>`

const ABOVE = para(text('Line above'))
const BESIDE = para(`<w:r>${anchor(7)}</w:r>${text('Text around the picture')}`)
const UNDER = para(text('Line under'))
const STRIP = ABOVE + BESIDE + UNDER

type Kind = 'header' | 'footer'
const partOf = async (bytes: Uint8Array, name: string) =>
  (await JSZip.loadAsync(bytes)).file(`word/${name}`)!.async('string')
/** each paragraph of a part: whether it has a drawing, and its text */
const linesOf = (xml: string) =>
  (xml.match(/<w:p[ >][\s\S]*?<\/w:p>/g) ?? []).map(
    (p) =>
      `${p.includes('<w:drawing>') ? '[picture] ' : ''}` +
      [...p.matchAll(/<w:t[^>]*>([^<]*)<\/w:t>/g)].map((m) => m[1]).join(''),
  )
const drawingsOf = (xml: string) => xml.match(/<w:drawing>[\s\S]*?<\/w:drawing>/g) ?? []

const build = (kind: Kind, inner = STRIP) =>
  buildDocx({
    bodyXml: '<w:p><w:r><w:t>body</w:t></w:r></w:p>',
    withImage: true,
    [`${kind}Xml`]: inner,
    [`${kind}RelsXml`]: RELS,
  })
const parasOf = (parsed: Awaited<ReturnType<typeof parseDocx>>, kind: Kind) =>
  (kind === 'header' ? parsed.headerParas : parsed.footerParas) ?? []
/** the strip as its editor hands it back, with the text of some paragraphs changed */
const edited = (paras: HfParagraph[], change: Record<number, string>): HeaderFooter => {
  const next = paras.map((p, i) => (i in change ? { ...p, runs: [{ text: change[i] }] } : p))
  return { text: next.map((p) => p.runs.map((r) => r.text).join('')).join(''), paras: next }
}

describe.each(['header', 'footer'] as const)('text beside a floating picture of a %s', (kind) => {
  const file = `${kind}1.xml`

  it('is read once, on the paragraph that holds the picture', async () => {
    const paras = parasOf(await parseDocx(await build(kind)), kind)
    expect(paras.map((p) => p.runs.map((r) => r.text).join(''))).toEqual([
      'Line above',
      'Text around the picture',
      'Line under',
    ])
    expect(paras.map((p) => p.source?.at)).toEqual(['0', '1', '2'])
  })

  it('is written once when another line of the strip was edited', async () => {
    const bytes = await build(kind)
    const parsed = await parseDocx(bytes)
    const saved = await saveDocx(parsed, [], {
      [kind]: edited(parasOf(parsed, kind), { 2: 'Line under, edited' }),
    })
    const xml = await partOf(saved, file)
    expect(linesOf(xml)).toEqual([
      'Line above',
      '[picture] Text around the picture',
      'Line under, edited',
    ])
    // the picture is the one of the file: its place, its wrap, its turn
    expect(drawingsOf(xml)).toEqual([anchor(7)])
  })

  it('takes the new text when its own line was edited', async () => {
    const parsed = await parseDocx(await build(kind))
    const saved = await saveDocx(parsed, [], {
      [kind]: edited(parasOf(parsed, kind), { 1: 'New words around it' }),
    })
    const xml = await partOf(saved, file)
    expect(linesOf(xml)).toEqual(['Line above', '[picture] New words around it', 'Line under'])
    expect(drawingsOf(xml)).toEqual([anchor(7)])
  })

  it('stays once through a second edit and save', async () => {
    const first = await parseDocx(await build(kind))
    const once = await saveDocx(first, [], {
      [kind]: edited(parasOf(first, kind), { 0: 'Line above, once' }),
    })
    const second = await parseDocx(once)
    expect(parasOf(second, kind).map((p) => p.source?.at)).toEqual(['0', '1', '2'])
    const twice = await saveDocx(second, [], {
      [kind]: edited(parasOf(second, kind), { 0: 'Line above, twice', 1: 'Around, twice' }),
    })
    const xml = await partOf(twice, file)
    expect(linesOf(xml)).toEqual(['Line above, twice', '[picture] Around, twice', 'Line under'])
    expect(drawingsOf(xml)).toEqual([anchor(7)])
    const again = await parseDocx(twice)
    const images = Object.values(again.hfParts ?? {})[0].images ?? []
    expect(images.map((i) => [i.floating, i.wrap, i.wrapDistPx?.l])).toEqual([[true, 'square', 12]])
  })

  it('keeps the picture, without the text, when its line was taken out of the strip', async () => {
    const parsed = await parseDocx(await build(kind))
    const paras = parasOf(parsed, kind)
    const saved = await saveDocx(parsed, [], {
      [kind]: { text: 'Line aboveLine under', paras: [paras[0], paras[2]] },
    })
    const xml = await partOf(saved, file)
    expect(xml.match(/Text around the picture/g)).toBeNull()
    expect(linesOf(xml).sort()).toEqual(['Line above', 'Line under', '[picture] '].sort())
    expect(drawingsOf(xml)).toEqual([anchor(7)])
  })

  it('writes the picture once when its line was split in two', async () => {
    const parsed = await parseDocx(await build(kind))
    const paras = parasOf(parsed, kind)
    const halves = [
      { ...paras[1], runs: [{ text: 'Text around' }] },
      { ...paras[1], runs: [{ text: 'the picture' }] },
    ]
    const saved = await saveDocx(parsed, [], {
      [kind]: { text: 'x', paras: [paras[0], ...halves, paras[2]] },
    })
    const xml = await partOf(saved, file)
    expect(linesOf(xml)).toEqual([
      'Line above',
      '[picture] Text around',
      'the picture',
      'Line under',
    ])
  })
})

describe('text beside a drawing of a header, in the shapes files keep it in', () => {
  const roundTrip = async (inner: string, change: Record<number, string>) => {
    const parsed = await parseDocx(await build('header', inner))
    const saved = await saveDocx(parsed, [], {
      header: edited(parasOf(parsed, 'header'), change),
    })
    return partOf(saved, 'header1.xml')
  }

  it('a run that carries the picture and the text together', async () => {
    const xml = await roundTrip(
      para(`<w:r><w:rPr><w:noProof/></w:rPr>${anchor(7)}<w:t>Text around</w:t></w:r>`) + UNDER,
      { 0: 'Text around, edited', 1: 'Line under, edited' },
    )
    expect(linesOf(xml)).toEqual(['[picture] Text around, edited', 'Line under, edited'])
    // the run of the picture keeps its own properties
    expect(xml).toContain(`<w:r><w:rPr><w:noProof/></w:rPr>${anchor(7)}</w:r>`)
  })

  it('a picture after the text stays after it', async () => {
    const xml = await roundTrip(para(`${text('Text first')}<w:r>${anchor(7)}</w:r>`) + UNDER, {
      0: 'Text first, edited',
    })
    expect(linesOf(xml)).toEqual(['[picture] Text first, edited', 'Line under'])
    expect(xml.indexOf('Text first, edited')).toBeLessThan(xml.indexOf('<w:drawing>'))
  })

  /** the first paragraph of a part as its text reads, with [picture] where a drawing stands */
  const firstLine = (xml: string) =>
    xml
      .match(/<w:p[ >][\s\S]*?<\/w:p>/)![0]
      .replace(/<w:drawing>[\s\S]*?<\/w:drawing>/g, '[picture]')
      .replace(/<[^>]+>/g, '')

  it('a picture between two stretches of text stays between them', async () => {
    const between = para(`${text('Text before ')}<w:r>${anchor(7)}</w:r>${text('and text after')}`)
    const xml = await roundTrip(between + UNDER, { 1: 'Line under, edited' })
    expect(firstLine(xml)).toBe('Text before [picture]and text after')
    expect(drawingsOf(xml)).toEqual([anchor(7)])
    // through a second save too
    const again = await parseDocx(
      await saveDocx(await parseDocx(await build('header', between + UNDER)), [], {
        header: edited(parasOf(await parseDocx(await build('header', between + UNDER)), 'header'), {
          1: 'Once',
        }),
      }),
    )
    const twice = await partOf(
      await saveDocx(again, [], { header: edited(parasOf(again, 'header'), { 1: 'Twice' }) }),
      'header1.xml',
    )
    expect(firstLine(twice)).toBe('Text before [picture]and text after')
  })

  it('stays after as many characters when the text of its line is edited', async () => {
    const between = para(`${text('Text before ')}<w:r>${anchor(7)}</w:r>${text('and text after')}`)
    const longer = await roundTrip(between + UNDER, { 0: 'Text before and more text after it' })
    expect(firstLine(longer)).toBe('Text before [picture]and more text after it')
    // text that no longer reaches its place: the picture follows what is left
    const shorter = await roundTrip(between + UNDER, { 0: 'Short' })
    expect(firstLine(shorter)).toBe('Short[picture]')
    expect(drawingsOf(shorter)).toEqual([anchor(7)])
  })

  it('a picture in the middle of the text of a link stays in the middle of it', async () => {
    const LINK_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink'
    const linked = para(
      `${text('See ')}<w:hyperlink r:id="rId9">${text('the first half ')}<w:r>${anchor(7)}</w:r>` +
        `${text('and the second half')}</w:hyperlink>${text(' of it.')}`,
    )
    const bytes = await buildDocx({
      bodyXml: '<w:p><w:r><w:t>body</w:t></w:r></w:p>',
      withImage: true,
      headerXml: linked + UNDER,
      headerRelsXml:
        RELS +
        `<Relationship Id="rId9" Type="${LINK_REL}" Target="https://example.com/" TargetMode="External"/>`,
    })
    const parsed = await parseDocx(bytes)
    const paras = parasOf(parsed, 'header')
    const more = { ...paras[0], runs: [...paras[0].runs, { text: ' More.' }] }
    const saved = await saveDocx(parsed, [], { header: edited([more, paras[1]], {}) })
    const xml = await partOf(saved, 'header1.xml')
    expect(firstLine(xml)).toBe('See the first half [picture]and the second half of it. More.')
    expect(drawingsOf(xml)).toEqual([anchor(7)])
    // the picture is still inside a link, and so is the text on both sides of it
    const first = xml.match(/<w:p[ >][\s\S]*?<\/w:p>/)![0]
    const links = first.match(/<w:hyperlink[\s\S]*?<\/w:hyperlink>/g) ?? []
    expect(
      links.map((l) => (l.includes('<w:drawing>') ? '[picture]' : l.replace(/<[^>]+>/g, ''))),
    ).toEqual(['the first half ', '[picture]', 'and the second half'])
  })

  it('pictures before, between and after the text each keep their place', async () => {
    const three = para(
      `<w:r>${anchor(5)}</w:r>${text('One ')}<w:r>${anchor(6)}</w:r>${text('two')}<w:r>${anchor(7)}</w:r>`,
    )
    const xml = await roundTrip(three + UNDER, { 1: 'Line under, edited' })
    expect(firstLine(xml)).toBe('[picture]One [picture]two[picture]')
    expect(drawingsOf(xml)).toEqual([anchor(5), anchor(6), anchor(7)])
  })

  it('a picture in the line of text beside the floating one is not doubled either', async () => {
    const inline =
      '<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">' +
      `<wp:extent cx="1524000" cy="762000"/><wp:docPr id="9" name="Picture 9"/>${pic(9)}` +
      '</wp:inline></w:drawing></w:r>'
    const xml = await roundTrip(
      para(`<w:r>${anchor(7)}</w:r>${text('Logo ')}${inline}${text(' and words')}`) + UNDER,
      { 1: 'Line under, edited' },
    )
    expect(drawingsOf(xml)).toHaveLength(2)
    expect(xml.match(/Logo /g)).toHaveLength(1)
    expect(xml.match(/ and words/g)).toHaveLength(1)
  })

  it('stays under a picture that stands alone above it', async () => {
    const alone = para(`<w:r>${anchor(5)}</w:r>`)
    const xml = await roundTrip(alone + BESIDE, { 1: 'Around, edited' })
    expect(linesOf(xml)).toEqual(['[picture] ', '[picture] Around, edited'])
    expect(drawingsOf(xml)).toEqual([anchor(5), anchor(7)])
  })

  it('a picture alone in its paragraph keeps its bytes, as before', async () => {
    const alone = para(`<w:r>${anchor(7)}</w:r>`)
    const parsed = await parseDocx(await build('header', ABOVE + alone + UNDER))
    expect(parasOf(parsed, 'header').map((p) => p.lineOnly)).toEqual([undefined, true, undefined])
    const saved = await saveDocx(parsed, [], {
      header: edited(parasOf(parsed, 'header'), { 0: 'Line above, edited' }),
    })
    const xml = await partOf(saved, 'header1.xml')
    expect(xml).toContain(alone)
    expect(xml.match(/Line under/g)).toHaveLength(1)
  })
})

describe('text beside a floating picture on first and even pages', () => {
  const HF_NS =
    'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
    `xmlns:r="${WP}" ` +
    'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" ' +
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
    'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"'
  const PARTS = [
    ['header', 'default', 'header1.xml'],
    ['header', 'first', 'header2.xml'],
    ['header', 'even', 'header3.xml'],
    ['footer', 'default', 'footer1.xml'],
    ['footer', 'first', 'footer2.xml'],
    ['footer', 'even', 'footer3.xml'],
  ] as const
  const buildAll = () =>
    buildDocx({
      bodyXml: '<w:p><w:r><w:t>body</w:t></w:r></w:p>',
      withImage: true,
      extraRels: PARTS.map(
        ([kind, , file], i) =>
          `<Relationship Id="rIdHf${i}" Type="${WP}/${kind}" Target="${file}"/>`,
      ).join(''),
      sectPrExtra:
        PARTS.map(
          ([kind, type], i) => `<w:${kind}Reference w:type="${type}" r:id="rIdHf${i}"/>`,
        ).join('') + '<w:titlePg/>',
      extraParts: PARTS.flatMap(([kind, type, file]) => {
        const tag = kind === 'header' ? 'w:hdr' : 'w:ftr'
        const mark = para(text(`${type} ${kind}`))
        return [
          {
            path: `word/${file}`,
            xml: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><${tag} ${HF_NS}>${mark}${BESIDE}</${tag}>`,
            contentType: `application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}+xml`,
          },
          {
            path: `word/_rels/${file}.rels`,
            xml:
              '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
              `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${RELS}</Relationships>`,
            contentType: 'application/vnd.openxmlformats-package.relationships+xml',
          },
        ]
      }),
    })

  it('each edited part writes its text once; the parts left alone keep their bytes', async () => {
    const bytes = await buildAll()
    const parsed = await parseDocx(bytes)
    const change = (paras: HfParagraph[] | undefined) => edited(paras ?? [], { 0: 'edited' })
    const saved = await saveDocx(parsed, [], {
      headerFirst: change(parsed.headerFirst?.paras),
      footerFirst: change(parsed.footerFirst?.paras),
      headerEven: change(parsed.headerEven?.paras),
      footer: change(parsed.footerParas ?? undefined),
    })
    for (const file of ['header2.xml', 'footer2.xml', 'header3.xml', 'footer1.xml']) {
      const xml = await partOf(saved, file)
      expect(linesOf(xml), file).toEqual(['edited', '[picture] Text around the picture'])
      expect(drawingsOf(xml), file).toEqual([anchor(7)])
    }
    for (const file of ['header1.xml', 'footer3.xml'])
      expect(await partOf(saved, file), file).toBe(await partOf(bytes, file))
  })
})

describe('what a paragraph holds, put back among the runs written now', () => {
  const HELD = '<w:r><w:drawing><wp:anchor/></w:drawing></w:r>'
  const heldAfter = (before: string, after: string) =>
    hfHeldContent(para(`${text(before)}${HELD}${text(after)}`))!
  const plain = (xml: string) =>
    xml.replace(/<w:drawing>[\s\S]*?<\/w:drawing>/g, '[held]').replace(/<[^>]+>/g, '')

  it('tells each piece and how much text stood before it', () => {
    const held = heldAfter('Text before ', 'and after')
    expect(held.pieces).toEqual([{ xml: HELD, at: 12 }])
    expect(held.chars).toBe(21)
    // a character reference is one character
    expect(heldAfter('A &amp; B ', 'c').pieces[0].at).toBe(6)
  })

  it("cuts a run where the piece stood, both halves with the run's properties", () => {
    const run =
      '<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">Text before and after</w:t></w:r>'
    const out = hfWithHeld(run, heldAfter('Text before ', 'and after'))
    expect(out).toBe(
      '<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">Text before </w:t></w:r>' +
        HELD +
        '<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">and after</w:t></w:r>',
    )
  })

  it('never cuts a character reference', () => {
    const out = hfWithHeld(text('A &amp; B c'), heldAfter('A &amp;', ' B c'))
    expect(out).toBe(`${text('A &amp;')}${HELD}${text(' B c')}`)
  })

  it('stands at a boundary of two runs without cutting either', () => {
    const runs = `${text('Text before ')}${text('and after')}`
    expect(hfWithHeld(runs, heldAfter('Text before ', 'and after'))).toBe(
      `${text('Text before ')}${HELD}${text('and after')}`,
    )
  })

  it('does not go inside a field', () => {
    const field =
      '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
      '<w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>' +
      '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
      '<w:r><w:t>12</w:t></w:r>' +
      '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
    // it stood after "Page 1": the number has two digits now
    const held = heldAfter('Page 1', ' of the report')
    const out = hfWithHeld(`${text('Page ')}${field}${text(' of the report')}`, held)
    expect(plain(out)).toBe('Page  PAGE 12[held] of the report')
    expect(out.indexOf(HELD)).toBeGreaterThan(out.indexOf('w:fldCharType="end"'))
  })

  it('cuts a hyperlink in two around a piece that stood in the middle of its text', () => {
    const link = (inner: string) => `<w:hyperlink r:id="rId9">${inner}</w:hyperlink>`
    const held = hfHeldContent(para(link(`${text('Link text ')}${HELD}${text('goes on')}`)))!
    expect(held.pieces).toEqual([{ xml: link(HELD), at: 10 }])
    // the link's text in one run, as it is written now
    expect(hfWithHeld(link(text('Link text goes on')), held)).toBe(
      link(text('Link text ')) + link(HELD) + link(text('goes on')),
    )
    // in two runs that meet at the place: neither is cut
    expect(hfWithHeld(link(text('Link text ') + text('goes on')), held)).toBe(
      link(text('Link text ')) + link(HELD) + link(text('goes on')),
    )
    // plain text before the link moves the place with it
    const after = hfHeldContent(
      para(`${text('See ')}${link(`${text('this ')}${HELD}${text('page')}`)}`),
    )!
    expect(plain(hfWithHeld(`${text('See ')}${link(text('this page'))}`, after))).toBe(
      'See this [held]page',
    )
    // a hyperlink that holds a field is not cut: the piece follows it
    const field =
      '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:t>12</w:t></w:r>' +
      '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
    const out = hfWithHeld(link(`${text('Link text goes on ')}${field}`), held)
    expect(out).toBe(link(`${text('Link text goes on ')}${field}`) + link(HELD))
  })

  it('a place inside something of a link that is not cut is the end of it, and later pieces keep theirs', () => {
    const link = (inner: string) => `<w:hyperlink r:id="rId9">${inner}</w:hyperlink>`
    const held = hfHeldContent(
      para(link(`${text('Link inser')}${HELD}${text('ted words an')}${HELD}${text('d more')}`)),
    )!
    expect(held.pieces.map((piece) => piece.at)).toEqual([10, 22])
    // the middle of the link's text is a tracked insertion now
    const inserted = `<w:ins w:id="1" w:author="A">${text('inserted words')}</w:ins>`
    const out = hfWithHeld(link(`${text('Link ')}${inserted}${text(' and more')}`), held)
    expect(out).toBe(
      link(`${text('Link ')}${inserted}`) +
        link(HELD) +
        link(text(' an')) +
        link(HELD) +
        link(text('d more')),
    )
    // both places inside it: both pieces follow it, in their order
    const both = hfHeldContent(
      para(link(`${text('Link in')}${HELD}${text('serted wo')}${HELD}${text('rds and more')}`)),
    )!
    expect(plain(hfWithHeld(link(`${text('Link ')}${inserted}${text(' and more')}`), both))).toBe(
      'Link inserted words[held][held] and more',
    )
  })

  it("two things in one run with text between them are two pieces, each with the run's properties", () => {
    const drawing = '<w:drawing><wp:anchor/></w:drawing>'
    const held = hfHeldContent(
      para(
        `<w:r><w:rPr><w:noProof/></w:rPr>${drawing}<w:t>mid</w:t>${drawing}<w:t>end</w:t></w:r>`,
      ),
    )!
    const own = `<w:r><w:rPr><w:noProof/></w:rPr>${drawing}</w:r>`
    expect(held.pieces).toEqual([
      { xml: own, at: 0 },
      { xml: own, at: 3 },
    ])
    expect(plain(hfWithHeld(text('midend'), held))).toBe('[held]mid[held]end')
    // with no text between them they stay one piece, byte for byte
    const together = hfHeldContent(
      para(`<w:r><w:rPr><w:noProof/></w:rPr>${drawing}${drawing}<w:t>end</w:t></w:r>`),
    )!
    expect(together.pieces).toEqual([
      { xml: `<w:r><w:rPr><w:noProof/></w:rPr>${drawing}${drawing}</w:r>`, at: 0 },
    ])
  })

  it('first, last, or after the text that is left', () => {
    const first = hfHeldContent(para(`${HELD}${text('Words')}`))!
    expect(plain(hfWithHeld(text('New words'), first))).toBe('[held]New words')
    const last = hfHeldContent(para(`${text('Words')}${HELD}`))!
    expect(plain(hfWithHeld(text('New words, more of them'), last))).toBe(
      'New words, more of them[held]',
    )
    expect(plain(hfWithHeld(text('Te'), heldAfter('Text before ', 'and after')))).toBe('Te[held]')
    expect(plain(hfWithHeld('', heldAfter('Text before ', 'and after')))).toBe('[held]')
  })
})
