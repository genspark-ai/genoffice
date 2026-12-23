import { describe, expect, it, vi } from 'vitest'
import { LegacyDocError, convertLegacyDocToDocx } from '../src/index'
import { fixtureBytes } from './helpers/fixtures'

const CHINESE = '\u4e2d\u6587'
const utf8 = (text: string) => new TextEncoder().encode(text)

/** the record form an office automation system exports: HTML with mso- styles under a .doc name */
const page = (body: string, charset = 'utf-8') =>
  `<html><head><meta http-equiv="Content-Type" content="text/html; charset=${charset}" /></head>` +
  `<body><table style="mso-padding-alt:0.75pt 0.75pt 0.75pt 0.75pt"><tr><td colspan="2">${body}</td></tr></table></body></html>`

/** the host's side: the pages it is handed, and the document it makes of them */
function host() {
  const docx = new Uint8Array([0x50, 0x4b, 0x03, 0x04])
  const htmlToDocx = vi.fn(async (_html: string): Promise<Uint8Array | null> => docx)
  return { docx, htmlToDocx, pages: () => htmlToDocx.mock.calls.map(([html]) => html) }
}

async function failure(run: Promise<unknown>): Promise<LegacyDocError> {
  const error = await run.then(
    () => null,
    (reason: unknown) => reason,
  )
  expect(error).toBeInstanceOf(LegacyDocError)
  return error as LegacyDocError
}

describe('HTML saved under a .doc name', () => {
  it('goes to the converter of the host', async () => {
    const { docx, htmlToDocx, pages } = host()
    const result = await convertLegacyDocToDocx(utf8(page(CHINESE)), { htmlToDocx })
    expect(pages()).toEqual([page(CHINESE)])
    expect(result.docx).toBe(docx)
    expect(result.warnings).toEqual([
      'the file is an HTML page; it was converted as a browser shows it',
    ])
  })

  it.each([
    ['a GB2312 page', [...utf8('<html><head><meta charset="gb2312"></head><body>')]],
    ['a GBK page in an XML declaration', [...utf8('<?xml version="1.0" encoding="gbk"?><html>')]],
  ])('decodes %s and has it name the encoding it is in now', async (_name, head) => {
    const { htmlToDocx, pages } = host()
    const bytes = Uint8Array.from([...head, 0xd6, 0xd0, 0xce, 0xc4])
    await convertLegacyDocToDocx(bytes, { htmlToDocx })
    expect(pages()[0]).toContain(CHINESE)
    expect(pages()[0]).toContain('utf-8')
    expect(pages()[0]).not.toMatch(/gb/i)
  })

  it('decodes a UTF-16 page and skips blank lines before the markup', async () => {
    const { htmlToDocx, pages } = host()
    const text = `\ufeff\r\n\r\n${page(CHINESE, 'unicode')}`
    await convertLegacyDocToDocx(new Uint8Array(Buffer.from(text, 'utf16le')), { htmlToDocx })
    expect(pages()[0]!.trim()).toBe(page(CHINESE))
  })

  it.each([
    '<table border="1"><tr><td>no html element</td></tr></table>',
    '<meta http-equiv="Content-Type" content="text/html; charset=utf-8"><p>text</p>',
    '<!-- saved from a web page --><div>text</div>',
    '<?xml version="1.0"?>\n<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Strict//EN" ""><html/>',
  ])('takes a page by its first tag: %s', async (html) => {
    const { htmlToDocx, pages } = host()
    await convertLegacyDocToDocx(utf8(html), { htmlToDocx })
    expect(pages()).toEqual([html])
  })

  it('drops the Word settings a browser would print as text', async () => {
    const { htmlToDocx, pages } = host()
    const settings = '<xml><w:WordDocument><w:View>Print</w:View></xml>'
    const html = (island: string) =>
      `<html><head>${island}</head><body>${island}<p>First</p><xml><p>Last</p></body></html>`
    await convertLegacyDocToDocx(utf8(html(settings)), { htmlToDocx })
    // an island that never closes stays, and takes nothing after it along
    expect(pages()).toEqual([html('')])
  })

  it('says so when the page cannot be converted, or the host has no converter', async () => {
    const failing = convertLegacyDocToDocx(utf8(page('text')), { htmlToDocx: async () => null })
    expect((await failure(failing)).code).toBe('html_failed')
    expect((await failure(convertLegacyDocToDocx(utf8(page('text'))))).code).toBe('html_failed')
  })
})

describe('a web archive saved under a .doc name', () => {
  const PNG =
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=='

  it('converts the page of a Confluence export with its pictures', async () => {
    const { htmlToDocx, pages } = host()
    const archive = [
      'Date: Mon, 30 Nov 2020 13:22:14 +0000 (UTC)',
      'Message-ID: <1.2.3@confluence>',
      'Subject: Exported From Confluence',
      'MIME-Version: 1.0',
      'Content-Type: multipart/related; ',
      '\tboundary="----=_Part_36"',
      '',
      '------=_Part_36',
      'Content-Type: text/html; charset=UTF-8',
      'Content-Transfer-Encoding: quoted-printable',
      'Content-Location: file:///C:/exported.html',
      '',
      '<html><body><p>=E4=B8=AD=E6=96=87</p><img src=3D"8b7b49a0fc73f267"></body>=',
      '</html>',
      '------=_Part_36',
      'Content-Type: application/octet-stream',
      'Content-Transfer-Encoding: base64',
      'Content-Location: file:///C:/8b7b49a0fc73f267',
      '',
      PNG,
      '------=_Part_36--',
      '',
    ].join('\n')
    await convertLegacyDocToDocx(utf8(archive), { htmlToDocx })
    expect(pages()).toEqual([
      `<html><body><p>${CHINESE}</p><img src="data:image/png;base64,${PNG}"></body></html>`,
    ])
  })
})

describe('other content saved under a .doc name', () => {
  it.each([
    ['rtf', '{\\rtf1\\ansi\\deff0{\\fonttbl{\\f0 Arial;}}\\pard text\\par}'],
    [
      'word_xml',
      '<?xml version="1.0"?>\n<?mso-application progid="Word.Document"?>\n<w:wordDocument xmlns:w="http://schemas.microsoft.com/office/word/2003/wordml"/>',
    ],
    [
      'word_xml',
      '<?xml version="1.0"?><pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage"/>',
    ],
    ['not_cfb', 'Notes on HTML: a page starts with <html> and ends with </html>.'],
  ])('is refused as %s and never rendered', async (code, text) => {
    const { htmlToDocx } = host()
    const error = await failure(convertLegacyDocToDocx(utf8(text), { htmlToDocx }))
    expect(error.code).toBe(code)
    expect(htmlToDocx).not.toHaveBeenCalled()
  })

  it('leaves a Word 97-2003 document to the binary reader', async () => {
    const { htmlToDocx, docx } = host()
    const result = await convertLegacyDocToDocx(fixtureBytes('text-basic'), { htmlToDocx })
    expect(result.docx).not.toBe(docx)
    expect(htmlToDocx).not.toHaveBeenCalled()
  })
})
