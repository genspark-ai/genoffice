/**
 * Standalone HTML export: editing chrome is dropped, review wrappers are
 * flattened to their accepted text, authored attributes survive, and the
 * output carries no app class names (jsdom resolves inline styles only, so
 * the cascade itself is exercised on the real app).
 */
import { describe, expect, it } from 'vitest'
import { buildStandaloneHtml, resolveContent } from '../src/renderer/html-export'

function mount(html: string): HTMLElement {
  const root = document.createElement('div')
  root.className = 'doc-page ProseMirror'
  root.innerHTML = html
  document.body.appendChild(root)
  return root
}

describe('buildStandaloneHtml', () => {
  it('drops widgets and tracked deletions, unwraps comments and insertions', () => {
    const root = mount(
      '<p class="doc-p">Hello <span class="doc-comment">noted</span> ' +
        '<span class="doc-ins">added</span><span class="doc-del">gone</span>' +
        '<span class="ProseMirror-widget">⚑</span></p>' +
        '<div class="page-gap">page 2</div>',
    )
    const out = buildStandaloneHtml(root, { title: 'T' })
    expect(out).toContain('<p>Hello noted added</p>')
    expect(out).not.toContain('gone')
    expect(out).not.toContain('⚑')
    expect(out).not.toContain('page 2')
    expect(out).not.toMatch(/class="doc-/)
  })

  it('keeps links, images, table spans and inline widths', () => {
    const root = mount(
      '<p><a href="https://x.test" class="doc-link">x</a>' +
        '<img src="data:image/png;base64,AAAA" alt="pic" style="width:120px;height:40px"></p>' +
        '<table class="doc-table"><tbody><tr><td colspan="2" style="width:200px">c</td></tr></tbody></table>',
    )
    const out = buildStandaloneHtml(root, { title: 'T', textWidthPx: 600 })
    expect(out).toMatch(/<a href="https:\/\/x.test"[^>]*>x<\/a>/)
    expect(out).toMatch(/<img src="data:image\/png;base64,AAAA" alt="pic" width="120" height="40"/)
    expect(out).toMatch(/<td colspan="2" style="[^"]*width:200px/)
    expect(out).toContain('max-width:600px')
    expect(out).toMatch(/^<!DOCTYPE html>/)
  })

  it('keeps the cut of a picture on an exact line', () => {
    const root = mount(
      '<p><img src="data:image/png;base64,AAAA" style="width:40px;height:40px;clip-path:inset(25px 0px 0px)"></p>',
    )
    const img = buildStandaloneHtml(root, { title: 'T' }).match(/<img [^>]*>/)?.[0] ?? ''
    expect(img).toContain('clip-path:inset(25px 0px 0px)')
  })

  it('keeps the part of a picture its file shows, and layers standing in for the src', () => {
    const root = mount(
      '<p><img src="data:image/png;base64,AAAA" style="width:120px;height:40px;object-view-box:inset(20% 30% 40% 10%)">' +
        '<img src="data:image/png;base64,AAAA" style="width:120px;height:40px;object-fit:none;object-position:-100000px -100000px">' +
        '<img src="data:image/png;base64,AAAA" style="width:120px;height:40px"></p>',
    )
    const imgs = buildStandaloneHtml(root, { title: 'T' }).match(/<img [^>]*>/g) ?? []
    expect(imgs).toHaveLength(3)
    expect(imgs[0]).toContain('object-view-box:inset(20% 30% 40% 10%)')
    expect(imgs[1]).toContain('object-fit:none;object-position:-100000px -100000px')
    expect(imgs[2]).not.toContain('object-')
  })

  it('keeps the recolor of a picture', () => {
    const root = mount(
      '<p><img src="data:image/png;base64,AAAA" style="width:120px;height:40px;filter:grayscale(1)">' +
        '<img src="data:image/png;base64,AAAA" style="width:120px;height:40px"></p>',
    )
    const imgs = buildStandaloneHtml(root, { title: 'T' }).match(/<img [^>]*>/g) ?? []
    expect(imgs[0]).toContain('filter:grayscale(1)')
    expect(imgs[1]).not.toContain('filter')
  })

  it('keeps the raised-run offset but drops the paragraph leading shift', () => {
    const root = mount(
      '<p class="doc-p" style="position:relative;top:-2px">base' +
        '<span style="position:relative;top:-3pt">up</span></p>',
    )
    const out = buildStandaloneHtml(root, { title: 'T' })
    expect(out).toMatch(/<span style="[^"]*position:relative;top:-3pt[^"]*">up<\/span>/)
    expect(out).toMatch(/<p>base</)
  })

  it('keeps the offset on a character-scaled (inline-block) raised run', () => {
    const root = mount(
      '<p class="doc-p"><span style="display:inline-block;position:relative;top:-3pt">up</span></p>',
    )
    const out = buildStandaloneHtml(root, { title: 'T' })
    expect(out).toMatch(/<span style="[^"]*position:relative;top:-3pt[^"]*">up<\/span>/)
  })

  it('exports tab leaders as a border, not the on-screen glyph run', () => {
    const root = mount(
      '<p class="doc-p has-tab-stops">Intro<span class="doc-tab doc-tab-leader-dot" ' +
        'style="tab-size:400px">\t</span>5</p>',
    )
    const out = buildStandaloneHtml(root, { title: 'T' })
    expect(out).toMatch(/<span style="[^"]*border-bottom:1px dotted currentColor[^"]*">\t<\/span>5/)
    expect(out).not.toMatch(/\.{3}/)
  })

  it('escapes text and restores lifted screen-only classes', () => {
    const wrap = document.createElement('div')
    wrap.className = 'workspace page-dark'
    document.body.appendChild(wrap)
    const root = document.createElement('div')
    root.innerHTML = '<p>a &lt; b &amp; "c"</p>'
    wrap.appendChild(root)
    const out = buildStandaloneHtml(root, { title: 'A & B' })
    expect(out).toContain('<p>a &lt; b &amp; "c"</p>')
    expect(out).toContain('<title>A &amp; B</title>')
    expect(wrap.classList.contains('page-dark')).toBe(true)
  })
})

describe('resolveContent', () => {
  it('resolves strings, escapes, attr() and the ordered counter', () => {
    const el = document.createElement('p')
    el.setAttribute('data-marker', '(a)')
    expect(resolveContent('attr(data-marker) "\\00a0"', el)).toBe('(a) ')
    expect(resolveContent('"•"', el)).toBe('•')
    expect(resolveContent('none', el)).toBe('')
    const list = document.createElement('div')
    for (let i = 0; i < 3; i++) {
      const li = document.createElement('p')
      li.className = 'doc-li doc-li-ordered'
      list.appendChild(li)
    }
    expect(resolveContent('counter(doc-ol) "."', list.children[2])).toBe('3.')
  })

  it('emits the replacement character instead of throwing on out-of-range escapes', () => {
    const el = document.createElement('p')
    expect(resolveContent('"\\FFFFFF "', el)).toBe('�')
    expect(resolveContent('"\\110000 "', el)).toBe('�')
    expect(resolveContent('"\\D800 "', el)).toBe('�')
    expect(resolveContent('"\\41 "', el)).toBe('A')
  })
})
