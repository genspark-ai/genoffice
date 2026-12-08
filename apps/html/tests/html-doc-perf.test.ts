import { describe, expect, it } from 'vitest'
import { buildParseMap, childrenOf, elementCovering } from '../src/renderer/document/parse-map'
import { applyPatches } from '../src/renderer/document/patch'
import { rewriteDocumentImageSources } from '../src/renderer/document/image-rewrites'
import { isDocEmpty } from '../src/renderer/document/blank'
import { instrumentForPreview } from '../src/renderer/preview/instrument'

describe('HTML document engine performance & parity regressions', () => {
  it('masks base64 payloads in buildParseMap with exact unmapped offsets and cached lookups', () => {
    const payload = 'A'.repeat(2048)
    const html = [
      '<!doctype html><html><body>',
      `<section id="hero"><img src="data:image/png;base64,${payload}" alt="chart"><p>Alpha</p></section>`,
      '<section id="next"><p>Beta</p></section>',
      '</body></html>',
    ].join('\n')

    const map = buildParseMap(html, 1)
    const img = map.elements.find((e) => e.tag === 'img')
    const p = map.elements.find(
      (e) => e.tag === 'p' && html.slice(e.range[0], e.range[1]).includes('Alpha'),
    )
    const hero = map.elements.find(
      (e) => e.tag === 'section' && html.slice(e.startTag[0], e.startTag[1]).includes('hero'),
    )

    expect(img).toBeDefined()
    expect(p).toBeDefined()
    expect(hero).toBeDefined()
    expect(html.slice(img!.startTag[0], img!.startTag[1])).toBe(
      `<img src="data:image/png;base64,${payload}" alt="chart">`,
    )
    expect(html.slice(p!.range[0], p!.range[1])).toBe('<p>Alpha</p>')

    const heroKids = childrenOf(map, hero!.sid)
    expect(heroKids.map((k) => k.tag)).toEqual(['img', 'p'])
    expect(elementCovering(map, p!.range[0] + 1, p!.range[1] - 1)?.sid).toBe(p!.sid)

    const edited = html.replace('Alpha', 'Alpha-updated')
    const rebuilt = buildParseMap(edited, 2, map)
    const rebuiltHero = rebuilt.elements.find(
      (e) => e.tag === 'section' && edited.slice(e.startTag[0], e.startTag[1]).includes('hero'),
    )
    expect(rebuiltHero?.sid).toBe(hero!.sid)
  })

  it('instruments preview forward cleanly with authored DATA-GX-SID and script blocks', () => {
    const html = [
      '<html><head><style>.a { content: "</div>"; }</style></head>',
      '<BODY><div DATA-GX-SID="999"><p>One</p><script>const x = "<p>fake</p>";</script></div></BODY></html>',
    ].join('')
    const map = buildParseMap(html, 3)
    const divEntry = map.elements.find((e) => e.tag === 'div')!
    const out = instrumentForPreview(html, map, '/*INSP*/')

    expect(out).toContain(`<div data-gx-sid="${divEntry.sid}">`)
    expect(out).not.toMatch(/data-gx-sid="[^"]*"[^>]*data-gx-sid=/i)
    expect(out).toContain('const x = "<p>fake</p>";')
    expect(out).toContain('/*INSP*/')
    expect(out.lastIndexOf('</BODY>')).toBeGreaterThan(out.indexOf('/*INSP*/'))
  })

  it('applies multiple patches and image rewrites accurately in single forward passes', () => {
    const base = '<p><img src="a.png"><img src="b.png"><em>ok</em></p>'
    const aFrom = base.indexOf('a.png')
    const okFrom = base.indexOf('ok')
    const patched = applyPatches(base, [
      { from: okFrom, to: okFrom + 2, text: 'yes' },
      { from: aFrom, to: aFrom + 5, text: 'x.png' },
    ])
    expect(patched).toBe('<p><img src="x.png"><img src="b.png"><em>yes</em></p>')

    const rewritten = rewriteDocumentImageSources(
      base,
      new Map([
        ['a.png', 'assets/a-hash.png'],
        ['b.png', 'assets/b-hash.png'],
      ]),
    )
    expect(rewritten).toBe(
      '<p><img src="assets/a-hash.png"><img src="assets/b-hash.png"><em>ok</em></p>',
    )
  })

  it('detects empty vs content documents via streaming scan in isDocEmpty', () => {
    expect(isDocEmpty('')).toBe(true)
    expect(
      isDocEmpty(
        '  <!-- comment -->\n<!doctype html><html><head><title>X</title></head><body><p> \n </p></body></html>',
      ),
    ).toBe(true)
    expect(isDocEmpty('<div><img src="a.png"></div>')).toBe(false)
    expect(isDocEmpty('<html><body><p>Hello</p></body></html>')).toBe(false)
    expect(isDocEmpty('<html><body><svg></svg></body></html>')).toBe(false)
  })
})
