import { describe, expect, it } from 'vitest'
import { decodeHtmlBytes, sniffDocContent } from '../src/index'
import { fixtureBytes } from './helpers/fixtures'

const bytes = (text: string) => new TextEncoder().encode(text)

function utf16le(text: string): Uint8Array {
  const out = new Uint8Array(2 + text.length * 2)
  out.set([0xff, 0xfe])
  for (let i = 0; i < text.length; i++) {
    out[2 + i * 2] = text.charCodeAt(i) & 0xff
    out[3 + i * 2] = text.charCodeAt(i) >> 8
  }
  return out
}

describe('what a .doc file really holds', () => {
  it('reads a Word 97-2003 binary and a renamed .docx by signature', () => {
    expect(sniffDocContent(fixtureBytes('word97-sample'))).toBe('cfb')
    expect(sniffDocContent(new Uint8Array([0x50, 0x4b, 3, 4, 0, 0]))).toBe('zip')
  })

  it('reads an exported HTML page, with or without a wrapper, BOM or leading space', () => {
    expect(sniffDocContent(bytes('<html><head><meta charset="utf-8" /></head><body>'))).toBe('html')
    expect(sniffDocContent(bytes('\ufeff\r\n  <!DOCTYPE html>\n<HTML lang="zh">'))).toBe('html')
    expect(
      sniffDocContent(bytes('<?xml version="1.0"?>\n<html xmlns="http://www.w3.org/1999/xhtml">')),
    ).toBe('html')
    expect(sniffDocContent(bytes('<table border="1"><tr><td>cell</td></tr></table>'))).toBe('html')
    expect(sniffDocContent(utf16le('<html><body><p>text</p></body></html>'))).toBe('html')
  })

  it('tells RTF, MHTML and Word 2003 XML apart from HTML', () => {
    expect(sniffDocContent(bytes('{\\rtf1\\ansi body}'))).toBe('rtf')
    expect(
      sniffDocContent(
        bytes(
          'MIME-Version: 1.0\r\nContent-Type: multipart/related; boundary="x"\r\n\r\n--x\r\n<html>',
        ),
      ),
    ).toBe('mhtml')
    expect(
      sniffDocContent(
        bytes(
          '<?xml version="1.0"?>\n<?mso-application progid="Word.Document"?>\n<w:wordDocument>',
        ),
      ),
    ).toBe('wordml')
    expect(sniffDocContent(bytes('<?xml version="1.0"?><pkg:package xmlns:pkg="x">'))).toBe(
      'wordml',
    )
  })

  it('reads a fragment that opens with a comment or a list', () => {
    expect(sniffDocContent(bytes('<!-- exported -->\n<!-- v2 --><ul><li>one</li></ul>'))).toBe(
      'html',
    )
    expect(sniffDocContent(bytes('<strong>Notice</strong><p>text</p>'))).toBe('html')
    expect(sniffDocContent(bytes('<!-- only a comment -->'))).toBe('unknown')
    expect(sniffDocContent(bytes('<record><name>x</name></record>'))).toBe('unknown')
  })

  it('leaves anything else to the Word reader to reject', () => {
    expect(sniffDocContent(new Uint8Array(0))).toBe('unknown')
    expect(sniffDocContent(bytes('not a compound document'))).toBe('unknown')
    expect(sniffDocContent(bytes('<?xml version="1.0"?><root/>'))).toBe('unknown')
    expect(sniffDocContent(bytes('a < b and <html> later'))).toBe('unknown')
  })
})

describe('the text of an HTML page under a .doc name', () => {
  it('follows the declared charset and leaves a UTF-8 declaration behind', () => {
    // "\u4e2d\u6587" in GBK
    const gbk = new Uint8Array([
      ...bytes('<html><head><meta charset="gbk"></head><body>'),
      0xd6,
      0xd0,
      0xce,
      0xc4,
    ])
    expect(decodeHtmlBytes(gbk)).toBe('<html><head><meta charset="utf-8"></head><body>\u4e2d\u6587')
    const legacy = bytes(
      '<meta http-equiv="Content-Type" content="text/html; charset=gb2312" /><p>a</p>',
    )
    expect(decodeHtmlBytes(legacy)).toContain('charset=utf-8" />')
  })

  it('rewrites the declaration of a UTF-16 page too, and every declaration in the page', () => {
    expect(
      decodeHtmlBytes(
        utf16le('<meta http-equiv="Content-Type" content="text/html; charset=unicode"><p>a</p>'),
      ),
    ).toBe('<meta http-equiv="Content-Type" content="text/html; charset=utf-8"><p>a</p>')
    expect(decodeHtmlBytes(bytes("<meta charset='gbk'><meta charset=gbk><p>a</p>"))).toBe(
      "<meta charset='utf-8'><meta charset=utf-8><p>a</p>",
    )
  })

  it('reads a quoted label inside a Content-Type pragma', () => {
    const page = `<meta http-equiv="Content-Type" content="text/html; charset='gbk'"><p>`
    expect(decodeHtmlBytes(new Uint8Array([...bytes(page), 0xd6, 0xd0]))).toBe(
      page.replace('gbk', 'utf-8') + '\u4e2d',
    )
  })

  it('takes the encoding from a real declaration only', () => {
    const page =
      '<!-- <meta charset="shift_jis"> --><meta name="description" content="about charset=big5">' +
      '<meta charset="gbk"><p>'
    const decoded = decodeHtmlBytes(new Uint8Array([...bytes(page), 0xd6, 0xd0]))
    expect(decoded).toBe(page.replace('charset="gbk"', 'charset="utf-8"') + '\u4e2d')
  })

  it('follows a byte-order mark over the declaration, and reads UTF-8 when nothing is declared', () => {
    expect(decodeHtmlBytes(utf16le('<html><body>\u4e2d</body></html>'))).toBe(
      '<html><body>\u4e2d</body></html>',
    )
    expect(decodeHtmlBytes(bytes('<p>caf\u00e9</p>'))).toBe('<p>caf\u00e9</p>')
    expect(decodeHtmlBytes(bytes('<meta charset="no-such-charset"><p>ok</p>'))).toContain(
      '<p>ok</p>',
    )
  })
})
