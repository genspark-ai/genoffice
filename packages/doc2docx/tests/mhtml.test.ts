import { describe, expect, it } from 'vitest'
import { sniffDocContent, unpackMhtml } from '../src/index'

const bytes = (text: string) => new TextEncoder().encode(text)
const latin1 = (text: string) => Uint8Array.from(text, (char) => char.charCodeAt(0))

// a 1x1 PNG
const PNG =
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg=='

function archive(parts: string[], lead = 'MIME-Version: 1.0\r\n'): string {
  return (
    `${lead}Content-Type: multipart/related;\r\n\tboundary="----=_Part_1"\r\n\r\n` +
    'This document is a Web archive file.\r\n\r\n' +
    parts.map((part) => `------=_Part_1\r\n${part}\r\n`).join('') +
    '------=_Part_1--\r\n'
  )
}

describe('a web archive as one HTML page', () => {
  it('decodes a quoted-printable page and inlines the picture it names by a relative path', () => {
    const file = archive([
      'Content-Location: file:///C:/2A821E05/readme.htm\r\n' +
        'Content-Transfer-Encoding: quoted-printable\r\n' +
        'Content-Type: text/html; charset="utf-8"\r\n\r\n' +
        '<html><head><meta http-equiv=3DContent-Type content=3D"text/html; charset=3Dus-ascii"></head>\r\n' +
        '<body><p>Caf=C3=A9 notes, a long line that the writer broke with a soft =\r\n' +
        'return</p><img src=3D"readme_files/image001.png"><img src=3D"missing.png"></body></html>\r\n',
      'Content-Location: file:///C:/2A821E05/readme_files/image001.png\r\n' +
        'Content-Transfer-Encoding: base64\r\n' +
        `Content-Type: image/png\r\n\r\n${PNG.slice(0, 40)}\r\n${PNG.slice(40)}\r\n`,
      'Content-Location: file:///C:/2A821E05/readme_files/filelist.xml\r\n' +
        'Content-Type: text/xml\r\n\r\n<xml/>\r\n',
    ])
    expect(sniffDocContent(bytes(file))).toBe('mhtml')
    const html = unpackMhtml(bytes(file))!
    expect(html).toContain(
      '<p>Caf\u00e9 notes, a long line that the writer broke with a soft return</p>',
    )
    expect(html).toContain(`<img src="data:image/png;base64,${PNG}">`)
    expect(html).toContain('<img src="missing.png">')
    expect(html).toContain('charset=utf-8">')
  })

  it('reads a wiki export: mail headers first, a base64 UTF-16 page, a picture named by content id', () => {
    const page = '\ufeff<html><body><h1>\u8bb0\u5f55</h1><img src="cid:logo@export"></body></html>'
    const utf16 = [...page].map((char) => {
      const code = char.charCodeAt(0)
      return String.fromCharCode(code & 0xff, code >> 8)
    })
    const file = archive(
      [
        'Content-Type: text/html; charset="unicode"\r\nContent-Transfer-Encoding: base64\r\n' +
          `Content-Location: file:///C:/exported.html\r\n\r\n${btoa(utf16.join(''))}\r\n`,
        'Content-Type: image/png\r\nContent-Transfer-Encoding: base64\r\n' +
          `Content-ID: <logo@export>\r\n\r\n${PNG}\r\n`,
      ],
      'Message-ID: <1.2.3@host>\r\nSubject: Exported From Confluence\r\nMIME-Version: 1.0\r\n',
    )
    expect(sniffDocContent(bytes(file))).toBe('mhtml')
    expect(unpackMhtml(bytes(file))).toBe(
      `<html><body><h1>\u8bb0\u5f55</h1><img src="data:image/png;base64,${PNG}"></body></html>`,
    )
  })

  it('takes the charset the part states over the page, and an unencoded 8-bit body as it is', () => {
    // "\u4e2d" in GBK, in a part with no transfer encoding
    const file = archive([
      'Content-Type: text/html; charset=gbk\r\n\r\n<html><body><p>\xd6\xd0</p></body></html>',
    ])
    expect(unpackMhtml(latin1(file))).toBe('<html><body><p>\u4e2d</p></body></html>')
  })

  it('inlines a stylesheet for a link and a picture for a CSS url, each only where it fits', () => {
    const file = archive([
      'Content-Type: text/html; charset=utf-8\r\nContent-Location: http://site/page.html\r\n\r\n' +
        '<html><head><link rel="stylesheet" href="css/a.css"></head>' +
        '<body style="background:url(img/bg.png)"><a href="img/bg.png">open</a></body></html>',
      'Content-Type: text/css\r\nContent-Location: http://site/css/a.css\r\n\r\np{color:red}',
      `Content-Type: image/png\r\nContent-Transfer-Encoding: base64\r\nContent-Location: http://site/img/bg.png\r\n\r\n${PNG}`,
    ])
    const html = unpackMhtml(bytes(file))!
    expect(html).toContain(`href="data:text/css;base64,${btoa('p{color:red}')}"`)
    expect(html).toContain(`<body style="background:url(data:image/png;base64,${PNG})">`)
    expect(html).toContain('<a href="img/bg.png">')
  })

  it('reads a single-part archive and returns nothing when no part is a page', () => {
    const single =
      'MIME-Version: 1.0\r\nContent-Type: text/html; charset=utf-8\r\n' +
      'Content-Transfer-Encoding: quoted-printable\r\n\r\n<p>a =3D b</p>'
    expect(sniffDocContent(bytes(single))).toBe('mhtml')
    expect(unpackMhtml(bytes(single))).toBe('<p>a = b</p>')
    expect(unpackMhtml(bytes(archive(['Content-Type: image/png\r\n\r\nxx'])))).toBeNull()
    expect(sniffDocContent(bytes('Subject: hello\r\n\r\njust a note'))).toBe('unknown')
  })
})
