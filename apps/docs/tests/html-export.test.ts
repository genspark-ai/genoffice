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
  it('a table painted through columns is written as a plain table with its own merged cells', () => {
    const root = document.createElement('div')
    root.innerHTML =
      '<style>.doc-col-table{display:block;width:900px}</style>' +
      '<table class="doc-table doc-col-table"><tbody>' +
      '<tr><td rowspan="4" data-base-rowspan="2">a</td><td>b</td></tr>' +
      '<tr class="ProseMirror-widget doc-col-seam"><td></td></tr>' +
      '<tr><td>c</td></tr></tbody></table>'
    document.body.append(root)
    const table = root.querySelector('table')!
    const out = buildStandaloneHtml(root, { title: 'T' })
    expect(out).toContain('rowspan="2"')
    expect(out).not.toContain('900px')
    expect(out.match(/<tr/g)).toHaveLength(2)
    expect(table.classList.contains('doc-col-table')).toBe(true)
    root.remove()
  })

  it('a document painted in columns is written in its flow, without the canvas placement', () => {
    const root = document.createElement('div')
    root.innerHTML =
      '<style>.doc-col-block{width:288px;transform:translate(336px,-860px)}' +
      '.doc-col-cut{column-count:2;column-gap:48px}</style>' +
      '<p class="doc-col-block" style="--col-w:288px;--col-dx:0px;--col-dy:0px">one</p>' +
      '<p class="doc-col-block doc-col-cut" style="--col-w:288px;--col-dx:0px;--col-dy:0px">two' +
      '<span class="ProseMirror-widget doc-col-cut-brk"></span> more</p>' +
      '<p class="doc-col-block" style="--col-w:288px;--col-dx:336px;--col-dy:-860px">three</p>'
    document.body.append(root)
    const out = buildStandaloneHtml(root, {
      title: 'T',
      paintedColumns: true,
      columns: { count: 2, gapPx: 48 },
    })
    expect(out).not.toContain('transform')
    expect(out).not.toContain('288px')
    // the cut paragraph is one paragraph again, and the page itself flows in two columns
    expect(out.match(/column-count/g)).toHaveLength(1)
    expect(out).toMatch(/<div class="doc" style="[^"]*column-count:2;column-gap:48px/)
    expect(out).toContain('two more')
    // the canvas keeps its placement
    expect(root.querySelectorAll('.doc-col-block')).toHaveLength(3)
    expect(root.querySelectorAll('.doc-col-cut')).toHaveLength(1)
    root.remove()
  })

  it('a text box that fits its text is as wide as that in the file too', () => {
    const root = mount(
      '<style>.doc-textbox-fits{width:max-content;max-width:100%}' +
        '.doc-textbox-fits:has(br){width:620px}</style>' +
        '<div class="doc-textbox doc-textbox-fits">one line</div>' +
        '<div class="doc-textbox doc-textbox-fits">broken<br>by hand</div>',
    )
    const out = buildStandaloneHtml(root, { title: 'T' })
    expect(out).toMatch(/width:max-content;max-width:100%[^>]*>one line/)
    expect(out).toMatch(/width:620px[^>]*>broken/)
    root.remove()
  })

  it('sections of different page sizes without columns keep their blocks as they are', () => {
    const root = document.createElement('div')
    // such a block carries its section's width in the variable a column's width uses
    root.innerHTML =
      '<style>.doc-col-block{transform:translate(164px,0px)}</style>' +
      '<p class="doc-col-block" style="--col-w:600px;--doc-content-w:600px;--page-cx:164px">one</p>'
    document.body.append(root)
    const out = buildStandaloneHtml(root, { title: 'T', paintedColumns: false, columns: null })
    expect(out).toContain('transform')
    expect(out).not.toContain('column-count')
    expect(root.querySelectorAll('.doc-col-block')).toHaveLength(1)
    root.remove()
  })

  it('the block a page opens with is written, with its own space before', () => {
    const root = document.createElement('div')
    // what the canvas does to a block at the top of a page (styles.css)
    root.innerHTML =
      '<style>.page-break-lead{margin-top:0 !important}' +
      '.page-break-lead-trim{margin-top:var(--lead-mt) !important}' +
      '.page-break-before{margin-top:14pt}</style>' +
      '<p>before</p>' +
      '<div class="ProseMirror-widget page-gap">page 2</div>' +
      '<p class="doc-p page-break-lead" style="margin-top:16px">paragraph</p>' +
      '<div class="ProseMirror-widget page-gap">page 3</div>' +
      '<h1 class="doc-h page-break-lead" style="margin-top:32px">heading</h1>' +
      '<div class="ProseMirror-widget page-gap">page 4</div>' +
      '<div class="doc-li page-break-lead">list item</div>' +
      '<div class="ProseMirror-widget page-gap">page 5</div>' +
      '<table class="doc-table page-break-lead"><tbody><tr><td>cell</td></tr></tbody></table>' +
      '<div class="ProseMirror-widget page-gap">page 6</div>' +
      '<p class="doc-p page-break-lead-trim" style="margin-top:24px;--lead-mt:8px">trimmed</p>' +
      '<div class="ProseMirror-widget page-gap">page 7</div>' +
      '<p class="doc-p page-break-before page-break-lead">page break</p>' +
      '<div class="ProseMirror-widget page-gap">page 8</div>' +
      '<p class="doc-p page-break-before page-break-lead" style="margin-top:12px">spaced</p>'
    document.body.append(root)
    const canvas = root.innerHTML
    const out = buildStandaloneHtml(root, { title: 'T' })
    const body = new DOMParser().parseFromString(out, 'text/html').querySelector('.doc')!
    const blocks = Array.from(body.children).filter((el) => el.tagName !== 'STYLE')
    expect(blocks.map((el) => el.textContent)).toEqual([
      'before',
      'paragraph',
      'heading',
      'list item',
      'cell',
      'trimmed',
      'page break',
      'spaced',
    ])
    expect(blocks.map((el) => (el as HTMLElement).style.marginTop)).toEqual([
      '',
      '16px',
      '32px',
      '',
      '',
      '24px',
      '',
      '12px',
    ])
    // the canvas keeps its page tops
    expect(root.innerHTML).toBe(canvas)
    root.remove()
  })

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

  it('keeps the first page floats and leaves out those of the last page footer, as the footer itself', () => {
    const root = mount(
      '<div class="page-float-host page-first-floats ProseMirror-widget">' +
        '<img class="page-hf-float-img" src="data:image/png;base64,AAAA" alt="mark"></div>' +
        '<p class="doc-p">Body</p>' +
        '<div class="page-float-host page-last-floats ProseMirror-widget">' +
        '<img class="page-hf-float-img" src="data:image/png;base64,BBBB" alt="seal"></div>',
    )
    const out = buildStandaloneHtml(root, { title: 'T' })
    expect(out).toContain('alt="mark"')
    expect(out).not.toContain('alt="seal"')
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
