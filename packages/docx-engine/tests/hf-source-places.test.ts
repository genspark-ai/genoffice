/**
 * A header or footer is saved paragraph by paragraph: each paragraph the part
 * is read into names the paragraph of the file it came from, and an edit of
 * the part writes it back there: inside its content control, beside the
 * drawing it shares its line with, and never as text of the strip when it was
 * read out of a text box.
 */
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import {
  PAGE_MARK,
  hfLineSlots,
  parseDocx,
  saveDocx,
  type HeaderFooter,
  type HfParagraph,
} from '../src/index'
import { buildDocx } from './helpers/build-docx'
import { xmlProblem } from './helpers/strict-xml'

const IMAGE_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image'
const RELS = `<Relationship Id="rId1" Type="${IMAGE_REL}" Target="media/image1.png"/>`
const WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape'

const graphic = (id: number) =>
  '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
  `<pic:pic><pic:nvPicPr><pic:cNvPr id="${id}" name="Picture ${id}"/><pic:cNvPicPr/></pic:nvPicPr>` +
  '<pic:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
  '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1524000" cy="762000"/></a:xfrm>' +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic>'
const ANCHOR_OPEN =
  '<wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0"' +
  ' relativeHeight="251659264" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">' +
  '<wp:simplePos x="0" y="0"/>' +
  '<wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>' +
  '<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>'
/** a run with a picture floating from its paragraph */
const picture = (id: number) =>
  `<w:r><w:drawing>${ANCHOR_OPEN}<wp:extent cx="1524000" cy="762000"/>` +
  `<wp:wrapSquare wrapText="bothSides"/><wp:docPr id="${id}" name="Picture ${id}"/>` +
  `${graphic(id)}</wp:anchor></w:drawing></w:r>`
/** a run with a floating text box */
const textBox = (id: number, inside: string) =>
  `<w:r><w:drawing>${ANCHOR_OPEN}<wp:extent cx="1524000" cy="400000"/><wp:wrapNone/>` +
  `<wp:docPr id="${id}" name="Text Box ${id}"/><a:graphic><a:graphicData uri="${WPS}">` +
  `<wps:wsp xmlns:wps="${WPS}"><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/>` +
  '<a:ext cx="1524000" cy="400000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' +
  `</wps:spPr><wps:txbx><w:txbxContent><w:p><w:r><w:t>${inside}</w:t></w:r></w:p>` +
  '</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic>' +
  '</wp:anchor></w:drawing></w:r>'
const text = (t: string) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`
const para = (inner: string) => `<w:p>${inner}</w:p>`
const line = (t: string) => para(text(t))
const TAB = '<w:r><w:tab/></w:r>'
const PAGE_SIMPLE = '<w:fldSimple w:instr=" PAGE "/>'
const PAGE_COMPLEX =
  '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
  '<w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>' +
  '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
const control = (id: number, content: string) =>
  `<w:sdt><w:sdtPr><w:id w:val="${id}"/></w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`
const custom = (content: string) =>
  `<w:customXml w:uri="urn:example" w:element="part">${content}</w:customXml>`
const table = (a: string, b: string) =>
  '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/>' +
  '<w:gridCol w:w="4000"/></w:tblGrid><w:tr>' +
  `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${line(a)}</w:tc>` +
  `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${line(b)}</w:tc></w:tr></w:tbl>`

type Kind = 'header' | 'footer'
type Parsed = Awaited<ReturnType<typeof parseDocx>>
const build = (kind: Kind, inner: string) =>
  buildDocx({
    bodyXml: '<w:p><w:r><w:t>body</w:t></w:r></w:p>',
    withImage: true,
    [`${kind}Xml`]: inner,
    [`${kind}RelsXml`]: RELS,
  })
const partOf = async (bytes: Uint8Array, kind: Kind) =>
  (await JSZip.loadAsync(bytes)).file(`word/${kind}1.xml`)!.async('string')
const parasOf = (parsed: Parsed, kind: Kind) =>
  (kind === 'header' ? parsed.headerParas : parsed.footerParas) ?? []
const textOf = (p: HfParagraph) => p.runs.map((r) => r.text).join('')
const valueOf = (paras: HfParagraph[]): HeaderFooter => ({
  text: paras.map(textOf).join(''),
  paras,
  pageNumber: paras.some((p) => textOf(p).includes(PAGE_MARK)),
  sourcePlaces: true,
})
const typed = (t: string): HfParagraph => ({ runs: [{ text: t }] })
const retext = (p: HfParagraph, t: string): HfParagraph => ({ ...p, runs: [{ text: t }] })

/**
 * What a part holds, in order: paragraphs as `text`, with [n] for a drawing,
 * {text} for a text box, <PAGE> for a page field and <tab>; a content control
 * as (…), a custom XML wrapper as <<…>>, a table as [table …].
 */
function outline(xml: string): string {
  const body = xml
    .replace(/^[\s\S]*?<w:(?:hdr|ftr)\b[^>]*>/, '')
    .replace(/<\/w:(?:hdr|ftr)>\s*$/, '')
  const flat = body
    .replace(/<w:txbxContent>([\s\S]*?)<\/w:txbxContent>/g, (_, inner: string) => {
      const inside = [...inner.matchAll(/<w:t[^>]*>([^<]*)<\/w:t>/g)].map((m) => m[1]).join('')
      return `<box t="${inside}"/>`
    })
    .replace(
      /<w:fldChar w:fldCharType="separate"\/>[\s\S]*?(?=<w:r><w:fldChar w:fldCharType="end")/g,
      '',
    )
  const tokens =
    /<(\/?)w:(sdt|customXml|tbl)(?:\s[^>]*)?>|<w:p(?:\s[^>]*)?>|<\/w:p>|<w:p\/>|<wp:docPr id="(\d+)"|<box t="([^"]*)"\/>|<w:instrText[^>]*>\s*(\w+)[^<]*<\/w:instrText>|<w:fldSimple w:instr="\s*(\w+)[^"]*"|<w:tab\/>|<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/g
  const out: string[] = []
  let open = ''
  const wraps: Record<string, [string, string]> = {
    sdt: ['(', ')'],
    customXml: ['<<', '>>'],
    tbl: ['[table', ']'],
  }
  for (const m of flat.matchAll(tokens)) {
    const [whole, closing, wrap, drawing, box, field, simple, t] = m
    if (wrap) out.push(wraps[wrap][closing ? 1 : 0])
    else if (whole.startsWith('<w:p') && !whole.endsWith('/>')) open = ''
    else if (whole === '</w:p>') out.push(`'${open}'`)
    else if (whole === '<w:p/>') out.push("''")
    else if (drawing) open += `[${drawing}]`
    else if (box !== undefined) open += `{${box}}`
    else if (field ?? simple) open += `<${field ?? simple}>`
    else if (whole === '<w:tab/>') open += '<tab>'
    else if (t !== undefined) open += t
  }
  return out.join(' ')
}

/** save an edit, check the part reads well, and return its outline with the part read again */
async function saveEdit(kind: Kind, parsed: Parsed, paras: HfParagraph[]) {
  const saved = await saveDocx(parsed, [], { [kind]: valueOf(paras) })
  const xml = await partOf(saved, kind)
  expect(xmlProblem(xml)).toBeNull()
  const again = await parseDocx(saved)
  // a second save of what was read back changes nothing
  const twice = await saveDocx(again, [], { [kind]: valueOf(parasOf(again, kind)) })
  expect(outline(await partOf(twice, kind))).toBe(outline(xml))
  return { xml, outline: outline(xml), again: parasOf(again, kind) }
}

describe.each(['header', 'footer'] as const)('the places of the paragraphs of a %s', (kind) => {
  it('each paragraph read names its place, through controls and custom XML', async () => {
    const parsed = await parseDocx(
      await build(
        kind,
        line('Above') +
          control(1, line('In control') + control(2, line('Nested'))) +
          custom(line('In custom')) +
          para(textBox(5, 'In the box') + text('Beside box')) +
          para(picture(7)) +
          table('A1', 'B1') +
          line('Under'),
      ),
    )
    expect(
      parasOf(parsed, kind).map((p) => [
        p.cells ? 'row' : textOf(p),
        p.source?.at,
        p.source?.box,
        p.lineOnly,
      ]),
    ).toEqual([
      ['Above', '0', undefined, undefined],
      ['In control', '1/0', undefined, undefined],
      ['Nested', '1/1/0', undefined, undefined],
      ['In custom', '2/0', undefined, undefined],
      ['Beside box', '3', undefined, undefined],
      ['In the box', '3', true, undefined],
      ['', '4', undefined, true],
      ['row', '5', undefined, undefined],
      ['Under', '6', undefined, undefined],
    ])
  })

  it('a part saved with no edit keeps its bytes', async () => {
    const inner =
      line('Above') +
      control(1, line('In control')) +
      para(textBox(5, 'In the box')) +
      para(picture(7) + PAGE_SIMPLE)
    const bytes = await build(kind, inner)
    const saved = await saveDocx(await parseDocx(bytes), [], {})
    expect(await partOf(saved, kind)).toBe(await partOf(bytes, kind))
  })

  it('text of a floating text box is not written again as a paragraph', async () => {
    const parsed = await parseDocx(
      await build(kind, line('Above') + para(textBox(5, 'In the box')) + line('Under')),
    )
    const paras = parasOf(parsed, kind)
    const edit = paras.map((p) => (textOf(p) === 'Above' ? retext(p, 'Above, edited') : p))
    const first = await saveEdit(kind, parsed, edit)
    expect(first.outline).toBe("'Above, edited' '[5]{In the box}' 'Under'")
    // and it does not grow with a second edit
    const second = await saveEdit(
      kind,
      await parseDocx(await saveDocx(parsed, [], { [kind]: valueOf(edit) })),
      first.again.map((p) => (textOf(p) === 'Under' ? retext(p, 'Under, edited') : p)),
    )
    expect(second.outline).toBe("'Above, edited' '[5]{In the box}' 'Under, edited'")
  })

  it('a text box beside text stays in its paragraph, and the box before a control leaves the control alone', async () => {
    const parsed = await parseDocx(
      await build(
        kind,
        para(textBox(5, 'In the box') + text('Beside box')) +
          control(1, line('In control')) +
          line('Under'),
      ),
    )
    const paras = parasOf(parsed, kind)
    const edit = paras.map((p) => (textOf(p) === 'Under' ? retext(p, 'Under, edited') : p))
    const { outline: saved } = await saveEdit(kind, parsed, edit)
    expect(saved).toBe("'[5]{In the box}Beside box' ( 'In control' ) 'Under, edited'")
  })

  it('a paragraph of a content control is written inside it, once', async () => {
    const parsed = await parseDocx(
      await build(kind, line('Above') + control(1, line('In control')) + line('Under')),
    )
    const paras = parasOf(parsed, kind)
    const other = await saveEdit(
      kind,
      parsed,
      paras.map((p) => (textOf(p) === 'Above' ? retext(p, 'Above, edited') : p)),
    )
    expect(other.outline).toBe("'Above, edited' ( 'In control' ) 'Under'")
    const own = await saveEdit(
      kind,
      parsed,
      paras.map((p) => (textOf(p) === 'In control' ? retext(p, 'In control, edited') : p)),
    )
    expect(own.outline).toBe("'Above' ( 'In control, edited' ) 'Under'")
    expect(own.again.map((p) => p.source?.at)).toEqual(['0', '1/0', '2'])
  })

  it.each([
    ['a simple field', PAGE_SIMPLE, '<PAGE>'],
    ['a field with no result run', PAGE_COMPLEX, '<PAGE>'],
    ['a tab', TAB, '<tab>'],
  ])(
    'a floating picture beside %s: one paragraph after an edit of another line',
    async (_name, beside, shown) => {
      const parsed = await parseDocx(
        await build(kind, line('Above') + para(picture(7) + beside) + line('Under')),
      )
      const paras = parasOf(parsed, kind)
      const edit = paras.map((p) => (textOf(p) === 'Above' ? retext(p, 'Above, edited') : p))
      const { outline: saved } = await saveEdit(kind, parsed, edit)
      expect(saved).toBe(`'Above, edited' '[7]${shown}' 'Under'`)
    },
  )

  it('two paragraphs with a floating picture each: the text of the first deleted, the pictures stay in order', async () => {
    const parsed = await parseDocx(
      await build(
        kind,
        para(picture(7) + text('First')) + para(picture(8) + text('Second')) + line('Under'),
      ),
    )
    const paras = parasOf(parsed, kind)
    const { outline: saved, again } = await saveEdit(
      kind,
      parsed,
      paras.filter((p) => textOf(p) !== 'First'),
    )
    expect(saved).toBe("'[7]' '[8]Second' 'Under'")
    expect(again.map((p) => [textOf(p), p.lineOnly])).toEqual([
      ['', true],
      ['Second', undefined],
      ['Under', undefined],
    ])
  })

  it('a control paragraph with a floating picture, and paragraphs under custom XML, are written once', async () => {
    const parsed = await parseDocx(
      await build(
        kind,
        line('Above') +
          control(1, para(picture(7) + text('Beside in control'))) +
          custom(line('In custom') + para(picture(8) + text('Beside in custom'))) +
          line('Under'),
      ),
    )
    const paras = parasOf(parsed, kind)
    const edit = paras.map((p) => (textOf(p) === 'Above' ? retext(p, 'Above, edited') : p))
    const { outline: saved } = await saveEdit(kind, parsed, edit)
    expect(saved).toBe(
      "'Above, edited' ( '[7]Beside in control' ) << 'In custom' '[8]Beside in custom' >> 'Under'",
    )
  })

  it('new lines go after the line before them: inside a control between two of its lines, after it past its last', async () => {
    const inner =
      line('Above') + control(1, line('One') + line('Two')) + para(picture(7)) + line('Under')
    const parsed = await parseDocx(await build(kind, inner))
    const [above, one, two, drawing, under] = parasOf(parsed, kind)
    const between = await saveEdit(kind, parsed, [above, one, typed('New'), two, drawing, under])
    expect(between.outline).toBe("'Above' ( 'One' 'New' 'Two' ) '[7]' 'Under'")
    const past = await saveEdit(kind, parsed, [above, one, two, typed('New'), drawing, under])
    expect(past.outline).toBe("'Above' ( 'One' 'Two' ) 'New' '[7]' 'Under'")
    const before = await saveEdit(kind, parsed, [above, typed('New'), one, two, drawing, under])
    expect(before.outline).toBe("'Above' 'New' ( 'One' 'Two' ) '[7]' 'Under'")
    const first = await saveEdit(kind, parsed, [typed('New'), above, one, two, drawing, under])
    expect(first.outline).toBe("'New' 'Above' ( 'One' 'Two' ) '[7]' 'Under'")
    const last = await saveEdit(kind, parsed, [above, one, two, drawing, under, typed('New')])
    expect(last.outline).toBe("'Above' ( 'One' 'Two' ) '[7]' 'Under' 'New'")
    const afterDrawing = await saveEdit(kind, parsed, [
      above,
      one,
      two,
      drawing,
      typed('New'),
      under,
    ])
    expect(afterDrawing.outline).toBe("'Above' ( 'One' 'Two' ) '[7]' 'New' 'Under'")
  })

  it('a line typed after the only line of a part that is one control stays in the control', async () => {
    const parsed = await parseDocx(await build(kind, control(1, para(PAGE_COMPLEX))))
    const [page] = parasOf(parsed, kind)
    const { outline: saved } = await saveEdit(kind, parsed, [page, typed('New')])
    expect(saved).toBe("( '<PAGE>' 'New' )")
  })

  it('lines taken out leave the others at their places, and a control emptied goes with its content', async () => {
    const inner =
      line('Above') +
      control(1, line('One') + line('Two')) +
      control(2, control(3, line('Deep'))) +
      '<w:sdt><w:sdtPr><w:id w:val="4"/></w:sdtPr><w:sdtContent/></w:sdt>' +
      control(5, para(picture(7) + text('Beside'))) +
      line('Under')
    const parsed = await parseDocx(await build(kind, inner))
    const paras = parasOf(parsed, kind)
    const without = (...gone: string[]) => paras.filter((p) => !gone.includes(textOf(p)))
    const one = await saveEdit(kind, parsed, without('One'))
    expect(one.outline).toBe("'Above' ( 'Two' ) ( ( 'Deep' ) ) ( ) ( '[7]Beside' ) 'Under'")
    // the control the file has empty keeps its bytes; the picture stays in its control
    const all = await saveEdit(kind, parsed, without('One', 'Two', 'Deep', 'Beside'))
    expect(all.outline).toBe("'Above' ( ) ( '[7]' ) 'Under'")
    expect(all.xml).toContain('<w:sdt><w:sdtPr><w:id w:val="4"/></w:sdtPr><w:sdtContent/></w:sdt>')
    expect(all.xml).not.toContain('<w:id w:val="1"/>')
    expect(all.xml).not.toContain('<w:id w:val="2"/>')
  })

  it('a table in a control or under custom XML takes the edits of its own cells', async () => {
    const inner =
      custom(table('A1', 'B1')) + control(1, table('A2', 'B2') + line('In control')) + line('Under')
    const parsed = await parseDocx(await build(kind, inner))
    const paras = parasOf(parsed, kind)
    const rows = paras.filter((p) => p.cells)
    const edit = paras.map((p) =>
      p === rows[1]
        ? {
            ...p,
            cells: p.cells!.map((cell, i) =>
              i === 0
                ? { ...cell, paras: [[{ text: 'A2, edited' }]], rewrite: true as const }
                : cell,
            ),
          }
        : p,
    )
    const saved = await saveDocx(parsed, [], { [kind]: { ...valueOf(edit), text: '' } })
    expect(outline(await partOf(saved, kind))).toBe(
      "<< [table 'A1' 'B1' ] >> ( [table 'A2, edited' 'B2' ] 'In control' ) 'Under'",
    )
  })

  it('a paragraph named twice, or out of the order of the file, is written once', async () => {
    const parsed = await parseDocx(
      await build(kind, line('Above') + control(1, line('In control')) + line('Under')),
    )
    const [above, inControl, under] = parasOf(parsed, kind)
    // a paragraph cut in two leaves the place on both halves: the first keeps it
    const cut = await saveEdit(kind, parsed, [above, retext(above, 'Tail'), inControl, under])
    expect(cut.outline).toBe("'Above' 'Tail' ( 'In control' ) 'Under'")
    const moved = await saveEdit(kind, parsed, [under, above, inControl])
    expect(moved.outline).toBe("'Under' 'Above' ( 'In control' )")
  })

  it('paragraphs with no place are dealt out in order, as before', async () => {
    const parsed = await parseDocx(
      await build(kind, line('Above') + para(picture(7)) + line('Under')),
    )
    const saved = await saveDocx(parsed, [], {
      [kind]: { text: 'OneTwo', paras: [typed('One'), typed('Two')] },
    })
    expect(outline(await partOf(saved, kind))).toBe("'One' '[7]' 'Two'")
  })

  it('everything deleted and typed anew: the new lines stand where the first line stood', async () => {
    const parsed = await parseDocx(
      await build(
        kind,
        para(picture(7)) + line('Above') + control(1, line('In control')) + line('Under'),
      ),
    )
    const { outline: saved } = await saveEdit(kind, parsed, [typed('One'), typed('Two')])
    expect(saved).toBe("'[7]' 'One' 'Two'")
  })

  it('a watermark in its control and a paragraph the part is not read into keep their bytes', async () => {
    const watermark =
      '<w:p><w:pPr><w:pStyle w:val="Header"/></w:pPr><w:r><w:pict>' +
      '<v:shape xmlns:v="urn:schemas-microsoft-com:vml" id="PowerPlusWaterMarkObject1"' +
      ' type="#_x0000_t136" style="position:absolute;margin-left:0;margin-top:0;width:400pt;' +
      'height:100pt;rotation:315;z-index:-251658752" fillcolor="silver" stroked="f">' +
      '<v:textpath style="font-family:&quot;Calibri&quot;;font-size:1pt" string="DRAFT"/>' +
      '</v:shape></w:pict></w:r></w:p>'
    const unread = para('<w:r><w:lastRenderedPageBreak/></w:r>')
    const parsed = await parseDocx(
      await build(kind, control(1, watermark) + line('Above') + unread + line('Under')),
    )
    const paras = parasOf(parsed, kind)
    const saved = await saveDocx(parsed, [], {
      [kind]: valueOf(paras.filter((p) => textOf(p) !== 'Above')),
    })
    const xml = await partOf(saved, kind)
    expect(xml).toContain(control(1, watermark))
    expect(xml).toContain(unread)
    expect(xml).not.toContain('Above')
  })
})

const FIELD = (instr: string, result: string) =>
  '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
  `<w:r><w:instrText xml:space="preserve"> ${instr} </w:instrText></w:r>` +
  '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
  `${text(result)}<w:r><w:fldChar w:fldCharType="end"/></w:r>`
/** paragraphs that hold more than the text model does */
const RICH: Record<string, string> = {
  bookmark: `<w:bookmarkStart w:id="1" w:name="mark"/>${text('Marked')}<w:bookmarkEnd w:id="1"/>`,
  proofErr: `<w:proofErr w:type="spellStart"/>${text('Proofed')}<w:proofErr w:type="spellEnd"/>`,
  smartTag: `<w:smartTag w:uri="urn:example" w:element="tag">${text('Tagged')}</w:smartTag>`,
  runControl:
    `${text('Title: ')}<w:sdt><w:sdtPr><w:id w:val="9"/><w:text/></w:sdtPr>` +
    `<w:sdtContent>${text('Inline')}</w:sdtContent></w:sdt>`,
  styleref: FIELD('STYLEREF "Heading 1"', 'Chapter One'),
  date: FIELD('DATE \\@ "yyyy-MM-dd"', '2026-01-01'),
  filename: text('File: ') + FIELD('FILENAME \\p', 'report.docx'),
  docProperty: `<w:fldSimple w:instr=" DOCPROPERTY Company ">${text('Example')}</w:fldSimple>`,
  ptab:
    `${text('Left')}<w:r><w:ptab w:relativeTo="margin" w:alignment="right" w:leader="none"/></w:r>` +
    FIELD('PAGE', '1'),
  pageSwitches: FIELD('PAGE \\* roman \\* MERGEFORMAT', 'iii'),
  pageSimple: `<w:fldSimple w:instr=" PAGE ">${text('2')}</w:fldSimple>`,
  framePr:
    '<w:pPr><w:framePr w:wrap="around" w:vAnchor="text" w:hAnchor="margin" w:xAlign="right" w:y="1"/></w:pPr>' +
    FIELD('PAGE', '1'),
  markProps: `<w:pPr><w:rPr><w:b/><w:color w:val="FF0000"/></w:rPr></w:pPr>${text('Bold mark')}`,
  linkedPageBesidePicture: `${picture(7)}<w:hyperlink w:anchor="top">${FIELD('PAGE', '1')}</w:hyperlink>`,
}

describe.each(['header', 'footer'] as const)('paragraphs of a %s the edit left alone', (kind) => {
  it.each(Object.keys(RICH))('keep their bytes when another line is edited: %s', async (name) => {
    const rich = para(RICH[name])
    for (const held of [rich, control(41, rich)]) {
      const parsed = await parseDocx(await build(kind, line('Above') + held + line('Under')))
      const paras = parasOf(parsed, kind)
      const edited = paras.map((p, i) => (i === 0 ? retext(p, 'Above, edited') : p))
      const xml = await partOf(await saveDocx(parsed, [], { [kind]: valueOf(edited) }), kind)
      expect(xmlProblem(xml)).toBeNull()
      expect(xml).toContain('Above, edited')
      expect(xml).toContain(held)
    }
  })

  it('a paragraph that was edited is written anew, the ones around it are not', async () => {
    const marked = para(RICH.bookmark)
    const parsed = await parseDocx(await build(kind, marked + line('Mid') + marked))
    const paras = parasOf(parsed, kind)
    const xml = await partOf(
      await saveDocx(parsed, [], {
        [kind]: valueOf([retext(paras[0], 'Marked, edited'), paras[1], paras[2]]),
      }),
      kind,
    )
    expect(outline(xml)).toBe("'Marked, edited' 'Mid' 'Marked'")
    expect(xml.split(marked).length - 1).toBe(1)
  })
})

describe.each(['header', 'footer'] as const)('split and typed lines of a %s', (kind) => {
  const half = (p: HfParagraph, t: string, side: 'before' | 'after'): HfParagraph => ({
    ...retext(p, t),
    source: { at: p.source!.at, half: side },
  })

  it('a line split off a control stays in it, on its side, whatever else the part holds', async () => {
    const numbered = control(1, para(PAGE_COMPLEX))
    for (const [inner, rest] of [
      [numbered + '<w:p/>', " ''"],
      [numbered, ''],
      [line('Above') + numbered, ''],
    ] as const) {
      const parsed = await parseDocx(await build(kind, inner))
      const paras = parasOf(parsed, kind)
      const k = paras.findIndex((p) => textOf(p).includes(PAGE_MARK))
      const number = paras[k]
      const lead = paras.slice(0, k)
      const tail = paras.slice(k + 1)
      const above = lead.length ? "'Above' " : ''
      // Enter before the number: the empty half stands before it, the number keeps its control
      const before = await saveEdit(kind, parsed, [
        ...lead,
        half(number, '', 'before'),
        number,
        ...tail,
      ])
      expect(before.outline).toBe(`${above}( '' '<PAGE>' )${rest}`)
      // Enter after it, then typing
      const after = await saveEdit(kind, parsed, [
        ...lead,
        number,
        half(number, 'Typed', 'after'),
        ...tail,
      ])
      expect(after.outline).toBe(`${above}( '<PAGE>' 'Typed' )${rest}`)
    }
  })

  it('a second paragraph that names a kept place stands after it, in its control', async () => {
    const parsed = await parseDocx(
      await build(kind, line('Above') + control(1, line('In control')) + line('Under')),
    )
    const [above, inControl, under] = parasOf(parsed, kind)
    const { outline: saved } = await saveEdit(kind, parsed, [
      above,
      retext(inControl, 'In'),
      retext(inControl, 'control'),
      under,
    ])
    expect(saved).toBe("'Above' ( 'In' 'control' ) 'Under'")
  })

  it('a split-off line follows its paragraph when that is moved', async () => {
    const parsed = await parseDocx(
      await build(kind, line('Above') + control(1, line('In control')) + line('Under')),
    )
    const [above, inControl, under] = parasOf(parsed, kind)
    const { outline: saved } = await saveEdit(kind, parsed, [
      inControl,
      retext(above, 'Ab'),
      half(above, 'ove', 'after'),
      under,
    ])
    expect(saved).toBe("( 'In control' ) 'Ab' 'ove' 'Under'")
  })

  it("text typed in the line of a floating drawing is written in the drawing's paragraph", async () => {
    const alone = para(picture(7))
    for (const [inner, want] of [
      [line('Above') + alone + line('Under'), "'Above' '[7]Typed' 'Under'"],
      [alone + line('Under'), "'[7]Typed' 'Under'"],
      [line('Above') + alone, "'Above' '[7]Typed'"],
      [line('Above') + control(1, alone) + line('Under'), "'Above' ( '[7]Typed' ) 'Under'"],
    ] as const) {
      const parsed = await parseDocx(await build(kind, inner))
      const paras = parasOf(parsed, kind)
      const k = paras.findIndex((p) => p.lineOnly)
      const edit = paras.map((p, i) => (i === k ? retext(p, 'Typed') : p))
      const { outline: saved, xml } = await saveEdit(kind, parsed, edit)
      expect(saved).toBe(want)
      expect(xml.match(/<wp:anchor /g)).toHaveLength(1)
      // a line split off it stays after it, where the drawing's paragraph stands
      const more = {
        ...retext(paras[k], 'More'),
        source: { at: paras[k].source!.at, half: 'after' as const },
      }
      const split = await saveEdit(kind, parsed, [
        ...edit.slice(0, k + 1),
        more,
        ...edit.slice(k + 1),
      ])
      expect(split.outline).toBe(want.replace("'[7]Typed'", "'[7]Typed' 'More'"))
    }
  })

  it('text typed in the line of a drawing leaves the properties of its paragraph as they were', async () => {
    const PPR =
      '<w:pPr><w:pStyle w:val="Header"/><w:framePr w:wrap="around" w:vAnchor="text" w:hAnchor="margin" w:xAlign="right" w:y="1"/>' +
      '<w:tabs><w:tab w:val="center" w:pos="4000"/><w:tab w:val="right" w:pos="8000"/></w:tabs>' +
      '<w:spacing w:before="120" w:after="240"/><w:jc w:val="right"/>' +
      '<w:rPr><w:b/><w:color w:val="FF0000"/></w:rPr></w:pPr>'
    const V =
      'xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"'
    const vmlMark =
      `<w:r><w:pict ${V}><v:shape id="PowerPlusWaterMarkObject1" o:spid="_x0000_s2049" type="#_x0000_t136"` +
      ' style="position:absolute;margin-left:0;margin-top:0;width:400pt;height:100pt;rotation:315;z-index:-251658752;' +
      'mso-position-horizontal:center;mso-position-horizontal-relative:margin;mso-position-vertical:center;' +
      'mso-position-vertical-relative:margin" fillcolor="silver" stroked="f">' +
      '<v:textpath style="font-family:&quot;Calibri&quot;;font-size:1pt" string="DRAFT"/></v:shape></w:pict></w:r>'
    const behind = picture(77)
      .replace('behindDoc="0"', 'behindDoc="1"')
      .replace('wrapSquare wrapText="bothSides"', 'wrapNone')
    const DRAWINGS = {
      'a floating picture': picture(7),
      'a watermark shape': vmlMark,
      'a picture behind the text': behind,
      'a text box': textBox(5, 'In the box'),
    }
    for (const [name, drawing] of Object.entries(DRAWINGS))
      for (const wrap of [(x: string) => x, (x: string) => control(1, x)]) {
        const own = `<w:p>${PPR}${drawing}</w:p>`
        const parsed = await parseDocx(await build(kind, line('Above') + wrap(own) + line('Under')))
        const paras = parasOf(parsed, kind)
        const k = paras.findIndex((p) => p.lineOnly)
        expect(k, name).toBeGreaterThan(0)
        const { xml } = await saveEdit(
          kind,
          parsed,
          paras.map((p, i) => (i === k ? retext(p, 'Typed') : p)),
        )
        const held = xml
          .replace(/<w:txbxContent>[\s\S]*?<\/w:txbxContent>/g, '')
          .split(/(?=<w:p>)/)
          .find((part) => part.includes(drawing.slice(0, 60)))!
        expect(held.startsWith(`<w:p>${PPR}`), name).toBe(true)
        expect(held, name).toContain('>Typed</w:t>')
        // a format the user did change is the one written
        const centred = await saveEdit(
          kind,
          parsed,
          paras.map((p, i) => (i === k ? { ...retext(p, 'Typed'), align: 'center' as const } : p)),
        )
        expect(centred.xml, name).toContain('<w:jc w:val="center"/>')
      }
  })

  it('a line typed after the last line of a control goes after the control', async () => {
    const parsed = await parseDocx(
      await build(kind, line('Above') + control(1, line('In control')) + line('Under')),
    )
    const [above, inControl, under] = parasOf(parsed, kind)
    const { outline: saved } = await saveEdit(kind, parsed, [above, inControl, typed('New'), under])
    expect(saved).toBe("'Above' ( 'In control' ) 'New' 'Under'")
  })

  it('everything typed anew stands where the first line stood, below a table in its control', async () => {
    const parsed = await parseDocx(
      await build(kind, control(1, table('A1', 'B1') + line('After table')) + line('Under')),
    )
    const { outline: saved } = await saveEdit(kind, parsed, [typed('Fresh')])
    expect(saved).toBe("( [table 'A1' 'B1' ] 'Fresh' )")
  })
})

describe.each(['header', 'footer'] as const)('a bound control of a %s', (kind) => {
  const bound = (content: string) =>
    '<w:sdt><w:sdtPr><w:alias w:val="Title"/><w:id w:val="9"/>' +
    '<w:dataBinding w:xpath="/ns0:coreProperties[1]/ns1:title[1]"' +
    ' w:storeItemID="{6C3C8BC8-F283-45AE-878A-BAB7291924A1}"/><w:text/></w:sdtPr>' +
    `<w:sdtContent>${content}</w:sdtContent></w:sdt>`
  const INNER = line('Above') + bound(line('Bound title')) + line('Under')

  it('is read as text that is shown and never written', async () => {
    const parsed = await parseDocx(await build(kind, INNER))
    const paras = parasOf(parsed, kind)
    expect(paras.map((p) => [textOf(p), p.source])).toEqual([
      ['Above', { at: '0' }],
      ['Bound title', { at: '1/0', bound: true }],
      ['Under', { at: '2' }],
    ])
    // text set on it, a copy of it and its removal all leave the control as it is
    for (const edit of [
      [paras[0], retext(paras[1], 'Typed over'), paras[2]],
      [paras[0], paras[1], retext(paras[1], 'A copy'), retext(paras[2], 'Under, edited')],
      [paras[0], retext(paras[2], 'Under, edited')],
    ]) {
      const { xml, outline: saved } = await saveEdit(kind, parsed, edit)
      expect(xml).toContain(bound(line('Bound title')))
      expect(saved).toMatch(/^'Above' \( 'Bound title' \) 'Under(, edited)?'$/)
    }
  })

  it('a line typed after it stands after the control', async () => {
    const parsed = await parseDocx(await build(kind, INNER))
    const [above, title, under] = parasOf(parsed, kind)
    const { outline: saved } = await saveEdit(kind, parsed, [above, title, typed('New'), under])
    expect(saved).toBe("'Above' ( 'Bound title' ) 'New' 'Under'")
  })
})

describe.each(['header', 'footer'] as const)('accepted and rejected changes of a %s', (kind) => {
  const A = 'w:id="1" w:author="A" w:date="2026-01-01T00:00:00Z"'
  const insertedMark = `<w:pPr><w:rPr><w:ins ${A}/></w:rPr></w:pPr>`
  const save = async (inner: string, edit: (paras: HfParagraph[]) => HfParagraph[]) => {
    const parsed = await parseDocx(await build(kind, inner))
    const value = {
      ...valueOf(edit(parasOf(parsed, kind))),
      revisionsResolved: [{ mode: 'reject' as const }],
    }
    const xml = await partOf(await saveDocx(parsed, [], { [kind]: value }), kind)
    expect(xmlProblem(xml)).toBeNull()
    return outline(xml)
  }
  const last = (paras: HfParagraph[]) =>
    paras.map((p, i) => (i === paras.length - 1 ? retext(p, `${textOf(p)}!`) : p))

  it('a rejected paragraph mark joins two paragraphs: the text stays beside its picture', async () => {
    const beside = para(picture(7) + text('Beside'))
    const mid = `<w:p>${insertedMark}${text('Mid')}</w:p>`
    expect(await save(beside + mid + line('Under'), last)).toBe("'[7]Beside' 'Mid' 'Under!'")
    // the mark above the picture's paragraph, and the mark of that paragraph itself
    const above = `<w:p>${insertedMark}${text('Above')}</w:p>`
    expect(await save(above + beside + line('Under'), last)).toBe("'Above' '[7]Beside' 'Under!'")
    const own = `<w:p>${insertedMark}${picture(7)}${text('Beside')}</w:p>`
    expect(await save(own + line('Under'), last)).toBe("'[7]Beside' 'Under!'")
  })

  it('two pictures keep their own lines when the mark between them goes', async () => {
    const first = para(picture(7) + text('First'))
    const mid = `<w:p>${insertedMark}${text('Mid')}</w:p>`
    const second = para(picture(8) + text('Second'))
    expect(await save(first + mid + second, (paras) => paras)).toBe("'[7]First' 'Mid' '[8]Second'")
  })
})

describe('where a line that is no paragraph of the strip stands once it is saved', () => {
  const at = (path: string): HfParagraph => ({ runs: [], source: { at: path } })
  const slots = (paras: HfParagraph[], line: string, lead?: true) =>
    hfLineSlots(paras, [{ at: line, ...(lead ? { lead } : {}) }])![0]

  it('goes by the places the paragraphs name, not by their count', () => {
    // the part: 0 text, 1 text, 2 the line, 3 text, 4 text
    expect(slots([at('0'), at('1'), at('3'), at('4')], '2')).toBe(2)
    expect(slots([at('0'), at('3'), at('4')], '2')).toBe(1)
    // one moved to the end is a new line after the last: the line stays where it was
    expect(slots([at('0'), at('3'), at('4'), at('1')], '2')).toBe(1)
    // a typed line follows the one before it
    expect(slots([at('0'), typed('New'), at('3')], '2')).toBe(2)
    expect(slots([typed('New'), at('3')], '2')).toBe(0)
    expect(slots([typed('New'), at('1')], '2')).toBe(2)
    // nothing left in place: the new lines stand where the first text stood
    expect(slots([typed('One'), typed('Two')], '2')).toBe(2)
    expect(slots([typed('One'), typed('Two')], '0', true)).toBe(0)
  })

  it('tells nothing for a line that names no place', () => {
    expect(hfLineSlots([at('0')], [{}])).toBeNull()
  })
})
