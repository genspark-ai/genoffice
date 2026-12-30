import { describe, expect, it } from 'vitest'
import { pastedPage } from '../src/renderer/document/pasted-page'

describe('pastedPage', () => {
  it('keeps a whole document as it is', () => {
    const page = '<!doctype html><html><body><p>Hi</p></body></html>'
    expect(pastedPage(`  ${page}\n`, 'en')).toBe(`${page}\n`)
  })

  it('puts a fragment into a page, dollar signs included', () => {
    const page = pastedPage("<p>Only $& and $' today</p>", 'en')!
    expect(page).toContain('<!DOCTYPE html>')
    expect(page).toContain("<body>\n<p>Only $& and $' today</p>\n  </body>")
  })

  it('is not misled by a fragment that only mentions a document tag', () => {
    for (const mention of ['<!-- goes in <body> -->', '<script>const s = "<html>"</script>'])
      expect(pastedPage(`${mention}<p>Hi</p>`, 'en')).toMatch(/^<!DOCTYPE html>/)
    const saved = '<!-- saved page -->\n<html><body>Hi</body></html>'
    expect(pastedPage(saved, 'en')).toBe(`${saved}\n`)
  })

  it('turns Windows line ends into the ones the editor counts in', () => {
    expect(pastedPage('<html>\r\n<body>\r\n</body>\r</html>', 'en')).toBe(
      '<html>\n<body>\n</body>\n</html>\n',
    )
    expect(pastedPage('<h1>A</h1>\r\n<p>B</p>', 'en')).not.toContain('\r')
  })

  it.each(['', '   ', 'plain words', '1 < 2 and 3 > 2'])('declines %j', (text) => {
    expect(pastedPage(text, 'en')).toBeNull()
  })
})
