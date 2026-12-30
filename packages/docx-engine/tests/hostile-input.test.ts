import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { compareDocuments, parseDocx, saveDocx } from '../src/index'
import { dropDoctype } from '../src/parse-package'
import { MAX_BODY_ELEMENTS } from '../src/scan'
import { buildDocx, IMAGE_PARAGRAPH_XML } from './helpers/build-docx'
import { lonePictureOf } from './helpers/lone-picture'

/** overwrite the declared uncompressed size of every central-directory record */
function patchCentralSizes(bytes: Uint8Array, size: number): Uint8Array {
  const out = bytes.slice()
  const dv = new DataView(out.buffer, out.byteOffset, out.byteLength)
  for (let i = 0; i + 28 <= out.length; i++) {
    if (out[i] === 0x50 && out[i + 1] === 0x4b && out[i + 2] === 0x01 && out[i + 3] === 0x02) {
      dv.setUint32(i + 24, size, true)
    }
  }
  return out
}

const PLAIN_PARA = '<w:p><w:r><w:t>hello</w:t></w:r></w:p>'

describe('zip bomb protection', () => {
  it('rejects a part whose declared uncompressed size exceeds the per-part limit', async () => {
    const bytes = await buildDocx({ bodyXml: PLAIN_PARA })
    const bomb = patchCentralSizes(bytes, 600 * 1024 * 1024)
    await expect(parseDocx(bomb)).rejects.toThrow(/zip rejected.*uncompressed/)
  })

  it('rejects an archive whose total declared uncompressed size exceeds the limit', async () => {
    const bytes = await buildDocx({ bodyXml: PLAIN_PARA })
    const zip = await JSZip.loadAsync(bytes)
    expect(Object.values(zip.files).filter((f) => !f.dir).length).toBeGreaterThanOrEqual(4)
    const bomb = patchCentralSizes(bytes, 450 * 1024 * 1024)
    await expect(parseDocx(bomb)).rejects.toThrow(/total uncompressed/)
  })

  it('rejects an archive with too many parts', async () => {
    const zip = await JSZip.loadAsync(await buildDocx({ bodyXml: PLAIN_PARA }))
    for (let i = 0; i < 10010; i++) zip.file(`junk/${i}.bin`, 'x')
    const bytes = await zip.generateAsync({ type: 'uint8array' })
    await expect(parseDocx(bytes)).rejects.toThrow(/parts exceeds/)
  })

  it('still opens a normal document', async () => {
    const doc = await parseDocx(await buildDocx({ bodyXml: PLAIN_PARA }))
    expect(doc.blocks[0].runs?.[0]?.text).toBe('hello')
  })
})

describe('malformed XML degrades instead of failing the document', () => {
  const DEEP = 3000

  it('turns an unparseable paragraph into a byte-preserving passthrough block', async () => {
    const nested =
      '<w:p>' +
      '<w:smartTag>'.repeat(DEEP) +
      '<w:r><w:t>deep</w:t></w:r>' +
      '</w:smartTag>'.repeat(DEEP) +
      '</w:p>'
    const source = await buildDocx({ bodyXml: nested + PLAIN_PARA })
    const doc = await parseDocx(source)
    expect(doc.blocks[0].type).toBe('passthrough')
    expect(doc.blocks[0].previewText).toContain('deep')
    expect(doc.blocks[1].runs?.[0]?.text).toBe('hello')
    const saved = await saveDocx(doc, [
      { kind: 'original', docxIndex: 0 },
      { kind: 'original', docxIndex: 1 },
    ])
    expect(saved).toEqual(source)
  })

  it('drops the textbox display model when its XML is unparseable, keeping the block', async () => {
    const drawing =
      '<w:p><w:r><w:drawing><wp:anchor><w:txbxContent>' +
      '<a:g>'.repeat(DEEP) +
      '</a:g>'.repeat(DEEP) +
      '<w:p><w:r><w:t>boxed</w:t></w:r></w:p>' +
      '</w:txbxContent></wp:anchor></w:drawing></w:r></w:p>'
    const source = await buildDocx({ bodyXml: drawing })
    const doc = await parseDocx(source)
    expect(doc.blocks[0].type).toBe('passthrough')
    expect(doc.blocks[0].textboxes).toBeUndefined()
    const saved = await saveDocx(doc, [{ kind: 'original', docxIndex: 0 }])
    expect(saved).toEqual(source)
  })

  it('degrades an unparseable styles.xml to an empty style table', async () => {
    const zip = await JSZip.loadAsync(await buildDocx({ bodyXml: PLAIN_PARA }))
    const deepStyles =
      '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:x>'.repeat(DEEP) +
      '</w:x>'.repeat(DEEP) +
      '</w:styles>'
    zip.file('word/styles.xml', deepStyles)
    const doc = await parseDocx(await zip.generateAsync({ type: 'uint8array' }))
    expect(doc.styles.size).toBe(0)
    expect(doc.blocks[0].runs?.[0]?.text).toBe('hello')
  })
})

describe('DOCTYPE prologue in a relationships part', () => {
  it('opens the document and still resolves rels (external entity never fetched)', async () => {
    const zip = await JSZip.loadAsync(
      await buildDocx({ bodyXml: IMAGE_PARAGRAPH_XML + PLAIN_PARA, withImage: true }),
    )
    const rels = await zip.file('word/_rels/document.xml.rels')!.async('string')
    const poisoned = rels
      .replace('?>', '?>\n<!DOCTYPE test [\n<!ENTITY test SYSTEM "file:///dev/random">\n]>')
      .replace('<Relationship Id="rId10"', '&test;<Relationship Id="rId10"')
    expect(poisoned).toContain('<!DOCTYPE')
    zip.file('word/_rels/document.xml.rels', poisoned)
    const doc = await parseDocx(await zip.generateAsync({ type: 'uint8array' }))
    expect(lonePictureOf(doc.blocks[0])?.dataUrl).toMatch(/^data:image\/png;base64,/)
    expect(doc.blocks[1].runs?.[0]?.text).toBe('hello')
  })
})

describe('DOCTYPE in the main document part', () => {
  const withDoctype = async (bodyXml: string, doctype: string): Promise<Uint8Array> => {
    const zip = await JSZip.loadAsync(await buildDocx({ bodyXml }))
    const xml = await zip.file('word/document.xml')!.async('string')
    zip.file('word/document.xml', xml.replace('<w:document', `${doctype}<w:document`))
    return zip.generateAsync({ type: 'uint8array' })
  }
  const documentXmlOf = async (bytes: Uint8Array): Promise<string> =>
    (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string')

  it('never expands a declared entity and reads its reference as literal text', async () => {
    const doc = await parseDocx(
      await withDoctype(
        '<w:p><w:r><w:t>ENT[&a;]</w:t></w:r></w:p>',
        '<!DOCTYPE w:document [<!ENTITY a "EXPANDED">]>',
      ),
    )
    expect(doc.blocks[0].runs?.[0]?.text).toBe('ENT[&a;]')
  })

  it('writes a comparison with no DTD and no undeclared entity reference', async () => {
    const original = await parseDocx(
      await buildDocx({ bodyXml: '<w:p><w:r><w:t>The silver lantern.</w:t></w:r></w:p>' }),
    )
    const revised = await parseDocx(
      await withDoctype(
        '<w:p><w:r><w:t>The copper lantern.</w:t></w:r></w:p>' +
          '<w:p><w:r><w:t>kept &a; as is</w:t></w:r></w:p>',
        '<!DOCTYPE w:document [<!ENTITY a "<w:p><w:r><w:t>SMUGGLED]</w:t></w:r></w:p>">]>',
      ),
    )
    for (const [a, b] of [
      [original, revised],
      [revised, original],
    ]) {
      const xml = await documentXmlOf((await compareDocuments(a, b)).bytes)
      expect(xml).not.toContain('<!DOCTYPE')
      expect(xml).not.toContain('SMUGGLED')
      expect(xml).not.toContain('&a;')
      expect(xml).toContain('<w:ins ')
    }
  })
})

describe('dropping a DOCTYPE', () => {
  const ROOT = '<w:document><w:body><w:p/></w:body></w:document>'

  it('ends the declaration past a bracket, quote or angle inside a subset comment', () => {
    const doctype = '<!DOCTYPE w:document [<!-- ] > " \' --><?pi ]> ?><!ENTITY a "x]>y">]>'
    expect(dropDoctype(`<?xml version="1.0"?>${doctype}${ROOT}`)).toBe(
      `<?xml version="1.0"?>${ROOT}`,
    )
  })

  it('finds the declaration behind a prolog comment or instruction that looks like a tag', () => {
    const prolog = '<?xml version="1.0"?><!-- <a> --><?pi <b ?>'
    expect(dropDoctype(`${prolog}<!DOCTYPE w:document [<!ENTITY a "x">]>${ROOT}`)).toBe(
      prolog + ROOT,
    )
  })

  it('closes a comment or instruction past its own opener', () => {
    const doctype = '<!DOCTYPE w:document [<!ENTITY a "x">]>'
    for (const prolog of ['<!--> <!DOCTYPE x> -->', '<!---> <a> -->', '<?> <a> ?>']) {
      expect(dropDoctype(prolog + doctype + ROOT)).toBe(prolog + ROOT)
    }
    const subset = '<!DOCTYPE w:document [<!--> ]> --><?> ]> ?>]>'
    expect(dropDoctype(subset + ROOT)).toBe(ROOT)
  })

  it('leaves an ampersand inside CDATA, a comment or an instruction as written', () => {
    const body =
      '<w:document><![CDATA[a &b; & c]]><!-- &d; --><?pi &e; ?><w:t>&f; &amp; &#65;</w:t></w:document>'
    expect(dropDoctype(`<!DOCTYPE w:document>${body}`)).toBe(body.replace('&f;', '&amp;f;'))
  })

  it('leaves alone a declaration that never closes or sits past the root, without backtracking', () => {
    const open = `<!DOCTYPE w:document [${'["\''.repeat(200_000)}`
    const started = Date.now()
    expect(dropDoctype(open + ROOT)).toBe(open + ROOT)
    expect(Date.now() - started).toBeLessThan(2000)
    const inText = `${ROOT.replace('<w:p/>', '<![CDATA[<!DOCTYPE x>]]>')}`
    expect(dropDoctype(inText)).toBe(inText)
  })
})

describe('element flood in the main document part', () => {
  it('refuses a body with more elements than the limit instead of modelling them', async () => {
    const flood = await buildDocx({ bodyXml: PLAIN_PARA + '<w:p/>'.repeat(MAX_BODY_ELEMENTS) })
    await expect(parseDocx(flood)).rejects.toThrow(/body elements \(limit\)/)
  })
})
