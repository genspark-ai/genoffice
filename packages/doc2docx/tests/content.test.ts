import { describe, expect, it, vi } from 'vitest'
import { LegacyDocError, convertLegacyDocToDocx } from '../src/index'
import { fixtureBytes } from './helpers/fixtures'

const CHINESE = '\u4e2d\u6587'
const utf8 = (text: string) => new TextEncoder().encode(text)
const latin1 = (text: string) => Uint8Array.from(text, (c) => c.charCodeAt(0))

/** what turns the scripts of a page off */
const POLICY =
  `<meta http-equiv="Content-Security-Policy" content="default-src 'none'; ` +
  `style-src 'unsafe-inline' http: https:; img-src data: http: https:; font-src data: http: https:">`

/** the record form an office automation system exports: HTML with mso- styles under a .doc name */
const page = (body: string, charset = 'utf-8') =>
  `<html><head><meta http-equiv="Content-Type" content="text/html; charset=${charset}" /></head>` +
  `<body><table style="mso-padding-alt:0.75pt 0.75pt 0.75pt 0.75pt"><tr><td colspan="2">${body}</td></tr></table></body></html>`

/** the host's side: the pages it is handed, less the policy each must have, and the document it makes of them */
function host() {
  const docx = new Uint8Array([0x50, 0x4b, 0x03, 0x04])
  const htmlToDocx = vi.fn(async (_html: string): Promise<Uint8Array | null> => docx)
  const pages = () =>
    htmlToDocx.mock.calls.map(([html]) => {
      expect(html).toContain(POLICY)
      return html.replace(POLICY, '')
    })
  return { docx, htmlToDocx, pages }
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
    '<link rel="stylesheet" href="a.css" />\n</head>\n<body><h2>text</h2></body>',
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

  it.each([
    ['', '<p>text</p><script>run()</script>'],
    ['<!DOCTYPE html>', '\n<html><head><script>run()</script></head></html>'],
    ['\r\n<?xml version="1.0"?>\n<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0" "">', '<html/>'],
    // a browser is past the comment before the doctype comes, and in <body> after the space
    ['', '<!--><script>run()</script>--><!DOCTYPE html>'],
    ['', '<!-- --!><script>run()</script>--><!DOCTYPE html>'],
    ['', '\u00a0<!DOCTYPE html><script>run()</script>'],
  ])('turns the scripts of a page off before any can run: %j, then %j', async (before, after) => {
    const { htmlToDocx } = host()
    await convertLegacyDocToDocx(utf8(before + after), { htmlToDocx })
    expect(htmlToDocx.mock.calls).toEqual([[before + POLICY + after]])
  })

  it.each([
    '<meta http-equiv="refresh" content="0;url=other.html">',
    "<META content='0;url=other.html?a>b' HTTP-EQUIV = Refresh>",
    '<meta/http-equiv=&#114;efresh/content=0;url=other.html>',
  ])('stays on a page that sends the browser on: %s', async (tag) => {
    const { htmlToDocx, pages } = host()
    await convertLegacyDocToDocx(utf8(`<html><head>${tag}</head></html>`), { htmlToDocx })
    expect(pages()).toEqual([`<html><head>${tag.replace(/http-equiv/i, 'data-$&')}</head></html>`])
  })

  it('loses one character to a damaged byte, not the whole page', async () => {
    const { htmlToDocx, pages } = host()
    const bytes = utf8(page(CHINESE.repeat(20)))
    const at = bytes.indexOf(0xe4)
    await convertLegacyDocToDocx(
      Uint8Array.from([...bytes.subarray(0, at), ...bytes.subarray(at + 1)]),
      {
        htmlToDocx,
      },
    )
    expect(pages()[0]).toContain(CHINESE.repeat(20).slice(1))
  })

  it('reads a page that names no charset in the one the host expects', async () => {
    const { htmlToDocx, pages } = host()
    const options = { htmlToDocx, legacyCharset: 'gb18030' }
    await convertLegacyDocToDocx(latin1('<div>\xd6\xd0\xce\xc4</div>'), options)
    await convertLegacyDocToDocx(utf8(`<div>${CHINESE}</div>`), options)
    await convertLegacyDocToDocx(latin1('<div>caf\xe9 \x80</div>'), options)
    expect(pages()).toEqual([
      `<div>${CHINESE}</div>`,
      `<div>${CHINESE}</div>`,
      '<div>caf\u00e9 \u20ac</div>',
    ])
  })

  it('takes a page without a BOM that calls itself UTF-16 for UTF-8, as browsers do', async () => {
    const { htmlToDocx, pages } = host()
    await convertLegacyDocToDocx(utf8(page(CHINESE, 'unicode')), { htmlToDocx })
    expect(pages()).toEqual([page(CHINESE)])
  })

  it('refuses a page above the limit of the converter before it decodes it', async () => {
    const { htmlToDocx } = host()
    const bytes = new Uint8Array(64 * 1024 * 1024 + 1)
    bytes.set(utf8('<html>'))
    expect((await failure(convertLegacyDocToDocx(bytes, { htmlToDocx }))).code).toBe(
      'limits_exceeded',
    )
    bytes.set(utf8('MIME-Version: 1.0\n\n'))
    expect((await failure(convertLegacyDocToDocx(bytes, { htmlToDocx }))).code).toBe(
      'limits_exceeded',
    )
    expect(htmlToDocx).not.toHaveBeenCalled()
  })

  it('is not held up by a tag full of spaces', async () => {
    const { htmlToDocx, pages } = host()
    const html = `<meta charset=${' '.repeat(100_000)}><p>text</p>`
    await convertLegacyDocToDocx(utf8(html), { htmlToDocx })
    expect(pages()).toEqual([html])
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

  const archive = (html: string, picture: string) =>
    [
      'MIME-Version: 1.0',
      'Content-Type: multipart/related; boundary="b"',
      '',
      '--b',
      'Content-Type: text/html; charset=utf-8',
      'Content-Transfer-Encoding: base64',
      '',
      html,
      '--b',
      'Content-Type: image/png',
      'Content-Transfer-Encoding: base64',
      'Content-Location: a.png',
      '',
      picture,
      '--b--',
      '',
    ].join('\r\n')
  const HTML = '<p>text</p><img src="a.png">'

  it.each(['\ufeff', '\r\n\r\n'])('finds its headers after %j', async (before) => {
    const { htmlToDocx, pages } = host()
    await convertLegacyDocToDocx(utf8(before + archive(btoa(HTML), PNG)), { htmlToDocx })
    expect(pages()).toEqual([`<p>text</p><img src="data:image/png;base64,${PNG}">`])
  })

  it('leaves out a damaged picture and keeps the page', async () => {
    const { htmlToDocx, pages } = host()
    await convertLegacyDocToDocx(utf8(archive(btoa(HTML), 'iVBOR')), { htmlToDocx })
    expect(pages()).toEqual([HTML])
  })

  it('is refused as corrupt when the page itself is damaged', async () => {
    const { htmlToDocx } = host()
    const error = await failure(convertLegacyDocToDocx(utf8(archive('PHA+d', PNG)), { htmlToDocx }))
    expect(error.code).toBe('corrupt')
    expect(htmlToDocx).not.toHaveBeenCalled()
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
