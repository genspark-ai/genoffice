/**
 * Large documents for the performance budgets (perf-budgets.spec.ts), built at
 * test time so the repository holds no multi-megabyte fixtures. Every builder
 * is deterministic: the same call gives the same bytes.
 */
import JSZip from 'jszip'

/** the last thing in every long document: seen on screen means fully loaded */
export const END_MARKER = 'ENDOFDOCUMENTMARKER'

const WORDS = (
  'the quick brown fox jumps over lazy dog report revenue quarter analysis ' +
  'market growth customer product strategy team results data'
).split(' ')

/** a fixed-seed generator, so a fixture's text never changes between runs */
function seeded(seed: number): () => number {
  let state = seed >>> 0
  return () => {
    state = (state * 1664525 + 1013904223) >>> 0
    return state / 2 ** 32
  }
}

function sentence(random: () => number, words: number): string {
  return Array.from({ length: words }, () => WORDS[Math.floor(random() * WORDS.length)]).join(' ')
}

/** objects in order (object n is entry n - 1), written with an exact xref table */
function writePdf(objects: Array<string | Buffer>): Buffer {
  const parts: Buffer[] = [Buffer.from('%PDF-1.4\n%\xe2\xe3\xcf\xd3\n', 'latin1')]
  let length = parts[0]!.length
  const offsets: number[] = []
  objects.forEach((body, i) => {
    offsets.push(length)
    const chunk = Buffer.concat([
      Buffer.from(`${i + 1} 0 obj\n`, 'latin1'),
      typeof body === 'string' ? Buffer.from(body, 'latin1') : body,
      Buffer.from('\nendobj\n', 'latin1'),
    ])
    parts.push(chunk)
    length += chunk.length
  })
  let tail = `xref\n0 ${objects.length + 1}\n0000000000 65535 f \n`
  tail += offsets.map((o) => `${String(o).padStart(10, '0')} 00000 n \n`).join('')
  tail += `trailer\n<< /Size ${objects.length + 1} /Root 1 0 R >>\nstartxref\n${length}\n%%EOF\n`
  parts.push(Buffer.from(tail, 'latin1'))
  return Buffer.concat(parts)
}

function stream(dict: string, data: Buffer): Buffer {
  return Buffer.concat([
    Buffer.from(`<< ${dict} /Length ${data.length} >>\nstream\n`, 'latin1'),
    data,
    Buffer.from('\nendstream', 'latin1'),
  ])
}

/** one Helvetica line per entry, laid out from the top of a Letter page */
function textOps(lines: string[], top: number, size: number, leading: number): string {
  return lines
    .map((line, i) => `BT /F1 ${size} Tf 72 ${top - i * leading} Td (${line}) Tj ET`)
    .join('\n')
}

/**
 * A long text-only PDF: `pages` Letter pages of 52 lines each, a heading per
 * page, the END_MARKER on the last line of the last page.
 */
export function longTextPdf(pages: number): Buffer {
  const random = seeded(7)
  const pageIds = Array.from({ length: pages }, (_, i) => 4 + i * 2)
  const objects: Array<string | Buffer> = [
    '<< /Type /Catalog /Pages 2 0 R >>',
    `<< /Type /Pages /Kids [${pageIds.map((id) => `${id} 0 R`).join(' ')}] /Count ${pages} >>`,
    '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>',
  ]
  for (let p = 0; p < pages; p++) {
    const lines = Array.from({ length: 52 }, () => sentence(random, 13))
    if (p === pages - 1) lines[lines.length - 1] = END_MARKER
    const ops =
      `BT /F1 16 Tf 72 745 Td (Section ${p + 1} ${sentence(random, 3)}) Tj ET\n` +
      textOps(lines, 720, 10, 13)
    objects.push(
      `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents ${5 + p * 2} 0 R ` +
        '/Resources << /Font << /F1 3 0 R >> >> >>',
    )
    objects.push(stream('', Buffer.from(ops, 'latin1')))
  }
  return writePdf(objects)
}

/** ASCII85 as a PDF filter writes it, ~> included */
export function ascii85(bytes: Uint8Array): Buffer {
  let out = ''
  for (let i = 0; i < bytes.length; i += 4) {
    const chunk = bytes.subarray(i, i + 4)
    const padded = new Uint8Array(4)
    padded.set(chunk)
    let value = ((padded[0]! << 24) | (padded[1]! << 16) | (padded[2]! << 8) | padded[3]!) >>> 0
    if (value === 0 && chunk.length === 4) {
      out += 'z'
      continue
    }
    const digits: string[] = []
    for (let d = 0; d < 5; d++) {
      digits.unshift(String.fromCharCode(33 + (value % 85)))
      value = Math.floor(value / 85)
    }
    out += digits.slice(0, chunk.length + 1).join('')
  }
  return Buffer.from(out + '~>', 'latin1')
}

export interface Jpeg {
  bytes: Uint8Array
  width: number
  height: number
}

/**
 * A photo-heavy PDF the way ReportLab writes one: every JPEG stored under
 * ASCII85Decode + DCTDecode, two photos and a few text lines per page.
 */
export function photoPdf(photos: Jpeg[], pages: number): Buffer {
  const random = seeded(11)
  const objects: Array<string | Buffer> = [
    '<< /Type /Catalog /Pages 2 0 R >>',
    '', // the page tree, once the page ids are known
    '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>',
  ]
  const imageIds = photos.map((photo) => {
    objects.push(
      stream(
        `/Type /XObject /Subtype /Image /Width ${photo.width} /Height ${photo.height} ` +
          '/ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter [/ASCII85Decode /DCTDecode]',
        ascii85(photo.bytes),
      ),
    )
    return objects.length
  })
  const pageIds: number[] = []
  for (let p = 0; p < pages; p++) {
    const lines = Array.from({ length: 24 }, () => sentence(random, 13))
    if (p === pages - 1) lines[lines.length - 1] = END_MARKER
    const a = imageIds[(2 * p) % imageIds.length]!
    const b = imageIds[(2 * p + 1) % imageIds.length]!
    const ops =
      textOps(lines, 740, 10, 13) +
      `\nq 220 0 0 150 72 80 cm /Im${a} Do Q\nq 220 0 0 150 312 80 cm /Im${b} Do Q`
    objects.push(stream('', Buffer.from(ops, 'latin1')))
    const contents = objects.length
    objects.push(
      `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents ${contents} 0 R ` +
        `/Resources << /Font << /F1 3 0 R >> /XObject << /Im${a} ${a} 0 R /Im${b} ${b} 0 R >> >> >>`,
    )
    pageIds.push(objects.length)
  }
  objects[1] =
    `<< /Type /Pages /Kids [${pageIds.map((id) => `${id} 0 R`).join(' ')}] ` + `/Count ${pages} >>`
  return writePdf(objects)
}

const xmlEscape = (text: string) =>
  text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')

/** a minimal .docx package around a document.xml body */
async function docxOf(body: string): Promise<Buffer> {
  const zip = new JSZip()
  const date = new Date('2020-01-01T00:00:00Z')
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
      '</Types>',
    { date },
  )
  zip.file(
    '_rels/.rels',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
      '</Relationships>',
    { date },
  )
  zip.file(
    'word/document.xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      `<w:body>${body}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/>` +
      '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>' +
      '</w:sectPr></w:body></w:document>',
    { date },
  )
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' })
}

/**
 * A long Word document: `paragraphs` body paragraphs of ~60 words (about
 * seven to a page), a heading every 20, the END_MARKER last.
 */
export async function longDocx(paragraphs: number): Promise<Buffer> {
  const random = seeded(3)
  const parts: string[] = []
  for (let i = 0; i < paragraphs; i++) {
    if (i % 20 === 0) {
      parts.push(
        '<w:p><w:pPr><w:spacing w:before="240"/></w:pPr><w:r><w:rPr><w:b/><w:sz w:val="28"/></w:rPr>' +
          `<w:t>Chapter ${i / 20 + 1}</w:t></w:r></w:p>`,
      )
    }
    const text = i === paragraphs - 1 ? END_MARKER : sentence(random, 60)
    parts.push(`<w:p><w:r><w:t xml:space="preserve">${xmlEscape(text)}</w:t></w:r></w:p>`)
  }
  return docxOf(parts.join(''))
}

const col = (i: number) => String.fromCharCode(65 + i)

/**
 * A workbook of `rows` rows of formulas: A is the row number, B..F each add
 * one to the cell on their left, and G is the running average of F
 * (SUM(F$1:Fr)/r), so a change at the top recalculates every G. Each formula
 * stores its value, as Excel writes them.
 */
export async function formulaXlsx(
  rows: number,
  options: { functions?: boolean } = {},
): Promise<Buffer> {
  const zip = new JSZip()
  const date = new Date('2020-01-01T00:00:00Z')
  const add = (name: string, xml: string) =>
    zip.file(name, '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + xml, { date })
  add(
    '[Content_Types].xml',
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
      '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
      '</Types>',
  )
  add(
    '_rels/.rels',
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
      '</Relationships>',
  )
  add(
    'xl/workbook.xml',
    '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>',
  )
  add(
    'xl/_rels/workbook.xml.rels',
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
      '</Relationships>',
  )
  const rowsXml: string[] = []
  let runningSum = 0
  for (let r = 1; r <= rows; r++) {
    const cells = [`<c r="A${r}"><v>${r}</v></c>`]
    for (let c = 1; c <= 5; c++) {
      // ROUND(x+1,0) is the same number, but a function: Sheets keeps the
      // cached value of a function formula and recomputes plain arithmetic
      const formula = options.functions ? `ROUND(${col(c - 1)}${r}+1,0)` : `${col(c - 1)}${r}+1`
      cells.push(`<c r="${col(c)}${r}"><f>${formula}</f><v>${r + c}</v></c>`)
    }
    runningSum += r + 5
    cells.push(`<c r="G${r}"><f>SUM(F$1:F${r})/${r}</f><v>${runningSum / r}</v></c>`)
    rowsXml.push(`<row r="${r}">${cells.join('')}</row>`)
  }
  add(
    'xl/worksheets/sheet1.xml',
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      `<sheetData>${rowsXml.join('')}</sheetData></worksheet>`,
  )
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' })
}

const P_NS =
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
  'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
const REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

/**
 * A long photo deck: `slides` Title and Content slides built on `base` (a
 * deck whose slideLayout2 is Title and Content), each with a title, five
 * bullets and a photo of its own (the photos repeat, but each slide stores its
 * copy, as decks pasted together do). The last slide's title is END_MARKER.
 */
export async function longPptx(base: Uint8Array, slides: number, photos: Jpeg[]): Promise<Buffer> {
  const random = seeded(5)
  const date = new Date('2020-01-01T00:00:00Z')
  const zip = await JSZip.loadAsync(base)
  for (const name of Object.keys(zip.files)) {
    if (/^ppt\/slides\//.test(name)) zip.remove(name)
  }
  const presRels = await zip.file('ppt/_rels/presentation.xml.rels')!.async('string')
  const kept = presRels.replace(/<Relationship [^>]*relationships\/slide"[^>]*\/>/g, '')
  const ids: string[] = []
  const rels: string[] = []
  const overrides: string[] = []
  for (let i = 1; i <= slides; i++) {
    const photo = photos[(i - 1) % photos.length]!
    // the picture fills the right half of a 16:9 slide, keeping its aspect
    const cx = 5_400_000
    const cy = Math.round((cx * photo.height) / photo.width)
    const title = i === slides ? END_MARKER : `Slide ${i}: ${sentence(random, 5)}`
    const bullets = Array.from(
      { length: 5 },
      () =>
        `<a:p><a:r><a:rPr lang="en-US"/><a:t>${xmlEscape(sentence(random, 8))}</a:t></a:r></a:p>`,
    ).join('')
    zip.file(
      `ppt/slides/slide${i}.xml`,
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sld ${P_NS}><p:cSld><p:spTree>` +
        '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>' +
        '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title 1"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>' +
        '<p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>' +
        `<a:p><a:r><a:rPr lang="en-US"/><a:t>${xmlEscape(title)}</a:t></a:r></a:p></p:txBody></p:sp>` +
        '<p:sp><p:nvSpPr><p:cNvPr id="3" name="Content 2"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>' +
        '<p:nvPr><p:ph idx="1"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="600000" y="1600000"/>' +
        '<a:ext cx="5400000" cy="4500000"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/>' +
        `${bullets}</p:txBody></p:sp>` +
        '<p:pic><p:nvPicPr><p:cNvPr id="4" name="Picture 3"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/>' +
        '</p:cNvPicPr><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rId2"/><a:stretch><a:fillRect/>' +
        '</a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="6300000" y="1600000"/>' +
        `<a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>` +
        '</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>',
      { date },
    )
    zip.file(
      `ppt/slides/_rels/slide${i}.xml.rels`,
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        `<Relationship Id="rId1" Type="${REL_NS}/slideLayout" Target="../slideLayouts/slideLayout2.xml"/>` +
        `<Relationship Id="rId2" Type="${REL_NS}/image" Target="../media/image${i}.jpeg"/>` +
        '</Relationships>',
      { date },
    )
    // JPEG data does not deflate: store it, as PowerPoint does
    zip.file(`ppt/media/image${i}.jpeg`, photo.bytes, { date, compression: 'STORE' })
    ids.push(`<p:sldId id="${255 + i}" r:id="rIdS${i}"/>`)
    rels.push(`<Relationship Id="rIdS${i}" Type="${REL_NS}/slide" Target="slides/slide${i}.xml"/>`)
    overrides.push(
      `<Override PartName="/ppt/slides/slide${i}.xml" ` +
        'ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>',
    )
  }
  zip.file(
    'ppt/_rels/presentation.xml.rels',
    kept.replace('</Relationships>', `${rels.join('')}</Relationships>`),
    { date },
  )
  const pres = await zip.file('ppt/presentation.xml')!.async('string')
  zip.file(
    'ppt/presentation.xml',
    pres.replace(/<p:sldIdLst>.*?<\/p:sldIdLst>/, `<p:sldIdLst>${ids.join('')}</p:sldIdLst>`),
    { date },
  )
  const types = await zip.file('[Content_Types].xml')!.async('string')
  zip.file(
    '[Content_Types].xml',
    types
      .replace(/<Override PartName="\/ppt\/slides\/[^>]*\/>/g, '')
      .replace('</Types>', `${overrides.join('')}</Types>`),
    { date },
  )
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' })
}
