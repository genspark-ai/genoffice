import { describe, expect, it } from 'vitest'
import { mergePPrFormat, parseDocx, saveDocx, setPPrChange } from '../src/index'
import { mergeRPrModel } from '../src/generate'
import { upsertStyleXml } from '../src/style-upsert'
import { buildDocx } from './helpers/build-docx'

const BIDI_BODY =
  '<w:p><w:pPr><w:bidi/><w:jc w:val="right"/></w:pPr><w:r><w:t>כותרת</w:t></w:r></w:p>' +
  '<w:p><w:pPr><w:bidi/><w:jc w:val="left"/></w:pPr><w:r><w:t>שמאל</w:t></w:r></w:p>' +
  '<w:p><w:pPr><w:bidi/></w:pPr><w:r><w:t>ברירת מחדל</w:t></w:r></w:p>' +
  '<w:p><w:pPr><w:jc w:val="right"/></w:pPr><w:r><w:t>LTR right</w:t></w:r></w:p>'

describe('RTL paragraphs (w:bidi + Word jc left/right swap)', () => {
  it('parses bidi and stores the visual alignment (jc left/right swapped)', async () => {
    const doc = await parseDocx(await buildDocx({ bodyXml: BIDI_BODY }))
    expect(doc.blocks[0].format).toMatchObject({ bidi: true, align: 'left' })
    expect(doc.blocks[1].format).toMatchObject({ bidi: true, align: 'right' })
    expect(doc.blocks[2].format?.bidi).toBe(true)
    expect(doc.blocks[2].format?.align).toBeUndefined()
    // non-bidi paragraphs are not swapped
    expect(doc.blocks[3].format?.bidi).toBeUndefined()
    expect(doc.blocks[3].format?.align).toBe('right')
  })

  it('keeps untouched bidi paragraphs byte-identical', async () => {
    const bytes = await buildDocx({ bodyXml: BIDI_BODY })
    const doc = await parseDocx(bytes)
    const blocks = doc.blocks
      .filter((b) => !b.hidden && b.docxIndex !== null)
      .map((b) => ({ kind: 'original' as const, docxIndex: b.docxIndex! }))
    expect(await saveDocx(doc, blocks)).toEqual(bytes)
  })

  it('mergePPrFormat writes the logical jc back and keeps a single w:bidi', () => {
    const out = mergePPrFormat('<w:pPr><w:bidi/><w:jc w:val="right"/></w:pPr>', {
      bidi: true,
      align: 'left',
    })
    expect(out.match(/<w:bidi\/>/g)).toHaveLength(1)
    expect(out).toContain('<w:jc w:val="right"/>')
    // visual right maps back to logical left
    const out2 = mergePPrFormat('<w:pPr><w:bidi/><w:jc w:val="left"/></w:pPr>', {
      bidi: true,
      align: 'right',
    })
    expect(out2).toContain('<w:jc w:val="left"/>')
  })

  it('an own off overrides a right-to-left style; an untouched one keeps its bytes', () => {
    expect(mergePPrFormat('<w:pPr><w:jc w:val="center"/></w:pPr>', { bidi: false })).toContain(
      '<w:bidi w:val="0"/>',
    )
    expect(mergePPrFormat('', { bidi: false, align: 'right' })).toBe(
      '<w:pPr><w:bidi w:val="0"/><w:jc w:val="right"/></w:pPr>',
    )
    const raw = '<w:pPr><w:bidi w:val="0"/></w:pPr>'
    expect(mergePPrFormat(raw, {})).toBe(raw)
    expect(mergePPrFormat('<w:pPr><w:bidi/></w:pPr>', { bidi: false })).toBe(raw)
  })
})

describe('an own w:bidi off under a right-to-left style', () => {
  const RTL_STYLES =
    '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/>' +
    '<w:pPr><w:bidi/></w:pPr></w:style></w:styles>'
  const BODY =
    '<w:p><w:pPr><w:bidi w:val="0"/></w:pPr><w:r><w:t>plain</w:t></w:r></w:p>' +
    '<w:p><w:r><w:t>inherits</w:t></w:r></w:p>'

  it('reads as an own left-to-right, and the file is saved back byte for byte', async () => {
    const bytes = await buildDocx({ bodyXml: BODY, stylesXml: RTL_STYLES })
    const doc = await parseDocx(bytes)
    expect(doc.blocks[0].format?.bidi).toBe(false)
    expect(doc.blocks[0].format?.bidiInherited).toBeFalsy()
    expect(doc.blocks[1].format?.bidi).toBeUndefined()
    expect(doc.blocks[1].format?.bidiInherited).toBe(true)
    const blocks = doc.blocks
      .filter((b) => !b.hidden && b.docxIndex !== null)
      .map((b) => ({ kind: 'original' as const, docxIndex: b.docxIndex! }))
    expect(await saveDocx(doc, blocks)).toEqual(bytes)
  })

  it('w:jc beside an own off keeps its plain meaning', async () => {
    const doc = await parseDocx(
      await buildDocx({
        bodyXml:
          '<w:p><w:pPr><w:bidi w:val="0"/><w:jc w:val="right"/></w:pPr><w:r><w:t>plain</w:t></w:r></w:p>',
        stylesXml: RTL_STYLES,
      }),
    )
    expect(doc.blocks[0].format).toMatchObject({ bidi: false, align: 'right' })
  })
})

describe('the direction a tracked paragraph format change records', () => {
  const change = (old: Record<string, unknown>) =>
    setPPrChange(
      '<w:pPr><w:jc w:val="center"/></w:pPr>',
      JSON.stringify({ author: 'A', old: { type: 'docParagraph', ...old } }),
    )
  const record = (pPr: string) =>
    `<w:pPr><w:jc w:val="center"/><w:pPrChange w:id="0" w:author="A"><w:pPr>${pPr}</w:pPr></w:pPrChange></w:pPr>`

  it('an editor record says nothing for the default direction and an off for an own one', () => {
    const format = { align: 'left', bidi: false }
    expect(change({ format: { ...format, bidiOff: false } })).toBe(record('<w:jc w:val="left"/>'))
    expect(change({ format: { ...format, bidiOff: null } })).toBe(record('<w:jc w:val="left"/>'))
    expect(change({ format: { ...format, bidiOff: true } })).toBe(
      record('<w:bidi w:val="0"/><w:jc w:val="left"/>'),
    )
    expect(change({ format: { align: 'right', bidi: true, bidiOff: false } })).toBe(
      record('<w:bidi/><w:jc w:val="left"/>'),
    )
  })

  it('a record read from a file keeps its own off', async () => {
    const doc = await parseDocx(
      await buildDocx({
        bodyXml:
          '<w:p><w:pPr><w:bidi/><w:pPrChange w:id="3" w:author="A"><w:pPr><w:bidi w:val="0"/></w:pPr></w:pPrChange></w:pPr><w:r><w:t>x</w:t></w:r></w:p>',
      }),
    )
    const info = doc.blocks[0].pPrChangeInfo!
    expect(info.old).toMatchObject({ bidi: false })
    expect(setPPrChange('<w:pPr><w:bidi/></w:pPr>', JSON.stringify(info))).toBe(
      '<w:pPr><w:bidi/><w:pPrChange w:id="3" w:author="A"><w:pPr><w:bidi w:val="0"/></w:pPr></w:pPrChange></w:pPr>',
    )
  })
})

describe('a style that runs right to left', () => {
  const styles =
    '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/>' +
    '<w:pPr><w:keepNext/><w:jc w:val="center"/></w:pPr></w:style></w:styles>'

  it('takes w:bidi in schema order and drops it again', () => {
    const on = upsertStyleXml(styles, { styleId: 'Normal', pPr: { bidi: true, align: 'right' } })
    expect(on).toContain('<w:pPr><w:keepNext/><w:bidi/><w:jc w:val="right"/></w:pPr>')
    const off = upsertStyleXml(on, { styleId: 'Normal', pPr: { bidi: false } })
    expect(off).toContain('<w:bidi w:val="0"/>')
  })
})

describe('run-level w:rtl without paragraph w:bidi (HTML-converted docs)', () => {
  const INFERRED_BODY =
    '<w:p><w:pPr><w:jc w:val="right"/></w:pPr>' +
    '<w:r><w:rPr><w:rtl/></w:rPr><w:t>مرحبا بالعالم</w:t></w:r></w:p>'

  it('keeps format.bidi unset and jc unswapped; the run carries rtl', async () => {
    const doc = await parseDocx(await buildDocx({ bodyXml: INFERRED_BODY }))
    expect(doc.blocks[0].format?.bidi).toBeUndefined()
    expect(doc.blocks[0].format?.align).toBe('right')
    expect(doc.blocks[0].runs?.[0].rtl).toBe(true)
  })

  it('stays byte-identical on save', async () => {
    const bytes = await buildDocx({ bodyXml: INFERRED_BODY })
    const doc = await parseDocx(bytes)
    const blocks = doc.blocks
      .filter((b) => !b.hidden && b.docxIndex !== null)
      .map((b) => ({ kind: 'original' as const, docxIndex: b.docxIndex! }))
    expect(await saveDocx(doc, blocks)).toEqual(bytes)
  })
})

describe('before/afterAutospacing', () => {
  const SPACING =
    '<w:spacing w:before="100" w:beforeAutospacing="1" w:after="100" w:afterAutospacing="1"/>'

  it('models the auto flags and keeps the literals (renderer applies Word auto 14pt)', async () => {
    const body =
      '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>' +
      SPACING +
      '</w:pPr><w:r><w:t>item</w:t></w:r></w:p>' +
      '<w:p><w:pPr>' +
      SPACING +
      '</w:pPr><w:r><w:t>plain</w:t></w:r></w:p>'
    const doc = await parseDocx(await buildDocx({ bodyXml: body, withNumbering: true }))
    for (const block of doc.blocks.slice(0, 2)) {
      expect(block.format).toMatchObject({
        spaceBefore: 100,
        spaceAfter: 100,
        spaceBeforeAuto: true,
        spaceAfterAuto: true,
      })
    }
  })

  it('stays byte-identical on save', async () => {
    const raw = `<w:pPr>${SPACING}</w:pPr>`
    const doc = await parseDocx(
      await buildDocx({ bodyXml: `<w:p>${raw}<w:r><w:t>x</w:t></w:r></w:p>` }),
    )
    expect(mergePPrFormat(raw, doc.blocks[0].format)).toBe(raw)
  })

  it('emits the autospacing attributes when the spacing group is rebuilt', () => {
    const out = mergePPrFormat('<w:pPr><w:spacing w:before="60"/></w:pPr>', {
      spaceBefore: 100,
      spaceBeforeAuto: true,
      spaceAfterAuto: true,
    })
    expect(out).toContain('w:beforeAutospacing="1"')
    expect(out).toContain('w:afterAutospacing="1"')
  })

  it('parses an explicit "0" as false and writes it back (overrides a style-chain auto)', async () => {
    const raw = '<w:pPr><w:spacing w:before="100" w:beforeAutospacing="0"/></w:pPr>'
    const doc = await parseDocx(
      await buildDocx({ bodyXml: `<w:p>${raw}<w:r><w:t>x</w:t></w:r></w:p>` }),
    )
    expect(doc.blocks[0].format?.spaceBeforeAuto).toBe(false)
    // unchanged: bytes preserved
    expect(mergePPrFormat(raw, doc.blocks[0].format)).toBe(raw)
    // rebuilt: the explicit off must survive, or the style's auto wins again in Word
    const out = mergePPrFormat('<w:pPr><w:spacing w:before="60"/></w:pPr>', {
      spaceBefore: 100,
      spaceBeforeAuto: false,
    })
    expect(out).toContain('w:beforeAutospacing="0"')
  })
})

describe('contextualSpacing tri-state', () => {
  it('parses explicit off (w:val="0") as false so it can override a style-chain true', async () => {
    const body =
      '<w:p><w:pPr><w:contextualSpacing w:val="0"/></w:pPr><w:r><w:t>off</w:t></w:r></w:p>' +
      '<w:p><w:pPr><w:contextualSpacing/></w:pPr><w:r><w:t>on</w:t></w:r></w:p>' +
      '<w:p><w:r><w:t>absent</w:t></w:r></w:p>'
    const doc = await parseDocx(await buildDocx({ bodyXml: body }))
    expect(doc.blocks[0].format?.contextualSpacing).toBe(false)
    expect(doc.blocks[1].format?.contextualSpacing).toBe(true)
    expect(doc.blocks[2].format?.contextualSpacing).toBeUndefined()
  })
})

describe('RTL tables (tblPr w:bidiVisual)', () => {
  it('parses bidiVisual into the table model', async () => {
    const xml =
      '<w:tbl><w:tblPr><w:bidiVisual/><w:tblW w:w="0" w:type="auto"/></w:tblPr>' +
      '<w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>' +
      '<w:tr><w:tc><w:p><w:r><w:t>א</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'
    const doc = await parseDocx(await buildDocx({ bodyXml: xml }))
    expect(doc.blocks[0].table?.bidiVisual).toBe(true)
  })
})

describe('complex-script bold and italic', () => {
  // Word renders Arabic and Hebrew bold from w:bCs, not w:b, so emitting only w:b makes
  // the Bold button do nothing to that text.
  const CS_RUN = '<w:rPr><w:rFonts w:cs="Traditional Arabic"/><w:szCs w:val="28"/></w:rPr>'

  it('emits the Cs twin when bold is turned on', () => {
    const out = mergeRPrModel(CS_RUN, { text: 'مرحبا', bold: true }, false)
    expect(out).toContain('<w:b/>')
    expect(out).toContain('<w:bCs/>')
  })

  it('emits the Cs twin when italic is turned on', () => {
    const out = mergeRPrModel(CS_RUN, { text: 'مرحبا', italic: true }, false)
    expect(out).toContain('<w:i/>')
    expect(out).toContain('<w:iCs/>')
  })

  it('restores it after the flag is turned off and on again', () => {
    const bold = '<w:rPr><w:rFonts w:cs="Traditional Arabic"/><w:b/><w:bCs/></w:rPr>'
    const off = mergeRPrModel(bold, { text: 'مرحبا', bold: false }, false)
    expect(off).not.toContain('<w:b/>')
    expect(off).not.toContain('<w:bCs/>')
    expect(mergeRPrModel(off, { text: 'مرحبا', bold: true }, false)).toContain('<w:bCs/>')
  })

  it('leaves an unchanged run on its original bytes', () => {
    const bold = '<w:rPr><w:rFonts w:cs="Traditional Arabic"/><w:b/><w:bCs/></w:rPr>'
    expect(mergeRPrModel(bold, { text: 'مرحبا', bold: true }, false)).toBe(bold)
  })

  it('rebuilds the twins the way size already does', () => {
    // w:sz has written its w:szCs companion from the model for as long as this path has
    // existed, so a rebuild has always restored a Cs value the original may not have carried.
    // Bold and italic were the two properties left out of that.
    const fresh = mergeRPrModel('', { text: 'مرحبا', bold: true, sizeHalfPoints: 28 }, false)
    expect(fresh).toContain('<w:szCs w:val="28"/>')
    expect(fresh).toContain('<w:b/><w:bCs/>')
  })
})
