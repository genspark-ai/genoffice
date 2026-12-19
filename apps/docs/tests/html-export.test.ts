/**
 * Standalone HTML export: editing chrome is dropped, review wrappers are
 * flattened to their accepted text, authored attributes survive, and the
 * output carries no app class names (jsdom resolves inline styles only, so
 * the cascade itself is exercised on the real app).
 */
import { describe, expect, it, vi } from 'vitest'
import { Editor } from '@tiptap/core'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { setPageGaps } from '../src/renderer/editor/pagination-gaps'
import { buildStandaloneHtml, resolveContent } from '../src/renderer/html-export'
import {
  exportWithNaturalTypography,
  withoutScreenTypography,
} from '../src/renderer/editor/model-html-typography'
import { waitForMeasurementResources } from '../src/renderer/editor/model-measure-presentation'
import { createModelMeasureWindow } from '../src/renderer/editor/model-measure-window'

function mount(html: string): HTMLElement {
  const root = document.createElement('div')
  root.className = 'doc-page ProseMirror'
  root.innerHTML = html
  document.body.appendChild(root)
  return root
}

describe('buildStandaloneHtml', () => {
  it('exports CJK text, linked character formatting and broken images in the same natural window', async () => {
    const scroller = document.body.appendChild(document.createElement('div'))
    scroller.className = 'editor-scroll'
    const host = scroller.appendChild(document.createElement('div'))
    host.className = 'page-wrap'
    const text = {
      type: 'text',
      text: '甲，乙。',
      marks: [
        { type: 'link', attrs: { href: '#ChapterOne' } },
        { type: 'docTextStyle', attrs: { charSpacingTwips: 15 } },
      ],
    }
    const picture = 'data:image/png;base64,AAAA'
    const editor = new Editor({
      element: host,
      extensions: editorExtensions,
      editorProps: { attributes: { class: 'doc-page' } },
      content: {
        type: 'doc',
        content: [
          { type: 'docParagraph', content: [text] },
          {
            type: 'docParagraph',
            content: [
              text,
              { type: 'docInlineImage', attrs: { dataUrl: picture, widthPx: 20, heightPx: 20 } },
              { type: 'docInlineImage', attrs: { dataUrl: picture } },
            ],
          },
        ],
      },
    })
    const fonts = Object.getOwnPropertyDescriptor(document, 'fonts')
    Object.defineProperty(document, 'fonts', {
      configurable: true,
      value: { ready: Promise.resolve() },
    })
    try {
      for (const img of editor.view.dom.querySelectorAll('img'))
        img.alt = 'Unavailable illustration'
      const live = editor.view.dom.querySelector<HTMLElement>('p [style*="letter-spacing"]')!
      live.style.letterSpacing = '-9px'
      // This computed value belongs to the screen layout. The mixed paragraph
      // keeps its image and the linked text on either side follows its marks.
      const state = editor.state
      const exporting = exportWithNaturalTypography(
        editor.view,
        state,
        { title: 'Mixed' },
        (revision, target, signal, purpose) => ({
          doc: revision.doc,
          signal,
          marginTopPx: 0,
          prepare: async ({ view }) => {
            const images = view.dom.querySelectorAll('img[src]')
            expect(images).toHaveLength(2)
            // jsdom does not fetch images. Complete one failed request before
            // capture and deliver the other error while export is waiting.
            Object.defineProperty(images[0], 'complete', { value: true })
            const ready = waitForMeasurementResources(
              view.dom,
              signal,
              purpose ? 'output' : 'layout',
            )
            images[1].dispatchEvent(new Event('error'))
            await ready
          },
          window: createModelMeasureWindow(target, withoutScreenTypography(revision), {
            attributes: { class: 'doc-page' },
            nodeViews: editor.extensionManager.nodeViews,
          }),
        }),
        new AbortController().signal,
        true,
      )
      editor.commands.insertContentAt(1, 'later')
      const html = await exporting
      const result = new DOMParser().parseFromString(html, 'text/html')
      expect(
        Array.from(result.querySelectorAll('p a'), (a) => [a.getAttribute('href'), a.textContent]),
      ).toEqual([
        ['#ChapterOne', text.text],
        ['#ChapterOne', text.text],
      ])
      const images = Array.from(result.querySelectorAll('p + p img'))
      expect(images.map((img) => [img.getAttribute('src'), img.getAttribute('alt')])).toEqual([
        [picture, 'Unavailable illustration'],
        [picture, 'Unavailable illustration'],
      ])
      expect(images[0].getAttribute('width')).toBe('20')
      expect(html).not.toContain('-9px')
      expect(html).toMatch(/letter-spacing:(?:0\.75pt|1px)/)
      expect(scroller.querySelector('[data-model-measure]')).toBeNull()
    } finally {
      if (fonts) Object.defineProperty(document, 'fonts', fonts)
      else Reflect.deleteProperty(document, 'fonts')
      editor.destroy()
      scroller.remove()
    }
  })

  it.each(['abort', 'failure'])(
    'cleans the natural paper when preparation ends in %s',
    async (reason) => {
      const scroller = document.body.appendChild(document.createElement('div'))
      scroller.className = 'editor-scroll'
      const parent = scroller.appendChild(document.createElement('div'))
      parent.className = 'page-wrap'
      const editor = new Editor({
        element: parent,
        extensions: editorExtensions,
        content: {
          type: 'doc',
          content: [
            { type: 'docParagraph', content: [{ type: 'text', text: '\u4e2d\uff0c\u6587\u3002' }] },
          ],
        },
      })
      const before = editor.state
      const controller = new AbortController()
      const error = new Error(reason)
      const release = vi.fn(() => {
        if (reason === 'abort') controller.abort(error)
      })
      const flow = vi.fn(() => {
        throw error
      })
      try {
        await expect(
          exportWithNaturalTypography(
            editor.view,
            before,
            { title: 'Body' },
            flow,
            controller.signal,
            true,
            release,
          ),
        ).rejects.toBe(error)
        expect(release).toHaveBeenCalledTimes(1)
        expect(flow).toHaveBeenCalledTimes(reason === 'abort' ? 0 : 1)
        expect(scroller.querySelector('[data-model-measure]')).toBeNull()
        expect(editor.view.dom.isConnected).toBe(true)
        expect(editor.state).toBe(before)
      } finally {
        editor.destroy()
        scroller.remove()
      }
    },
  )

  it('exports the original page-leading paragraph and picture table with pagination applied', () => {
    const host = document.body.appendChild(document.createElement('div'))
    const picture = 'data:image/png;base64,AAAA'
    const editor = new Editor({
      element: host,
      extensions: editorExtensions,
      editorProps: { attributes: { class: 'doc-page' } },
      content: {
        type: 'doc',
        content: [
          { type: 'docParagraph', content: [{ type: 'text', text: 'Page one' }] },
          {
            type: 'docParagraph',
            attrs: { pageBreakBefore: true },
            content: [{ type: 'text', text: 'Page two' }],
          },
          {
            type: 'docTable',
            content: [
              {
                type: 'docTableRow',
                content: [
                  {
                    type: 'docTableCell',
                    content: [
                      {
                        type: 'docParagraph',
                        content: [
                          {
                            type: 'docInlineImage',
                            attrs: { dataUrl: picture, widthPx: 48, heightPx: 32 },
                          },
                        ],
                      },
                    ],
                  },
                ],
              },
            ],
          },
        ],
      },
    })
    try {
      const root = editor.view.dom
      const opts = { title: 'Pages' }
      const original = buildStandaloneHtml(root, opts)
      const metrics = { marginTop: 80, marginBottom: 80, marginLeft: 80, marginRight: 80 }
      setPageGaps(
        editor.view,
        Array.from(root.children)
          .slice(1)
          .map((el) => ({
            el: el as HTMLElement,
            metrics,
            suppressLeadMt: true,
          })),
      )
      expect(root.querySelectorAll('.page-break-lead')).toHaveLength(2)
      expect(root.querySelectorAll('.page-gap')).toHaveLength(2)
      const exported = buildStandaloneHtml(root, opts)
      expect(exported).toContain('Page two')
      expect(exported).toContain('<table')
      expect(exported).toContain(picture)
      expect(exported).toBe(original)
      expect(root.classList.contains('exporting-html')).toBe(false)
    } finally {
      editor.destroy()
      host.remove()
    }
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

  it('writes authored page breaks and list numbers without the localized editing labels', () => {
    const root = mount(
      '<p class="page-break-before" data-page-break-label="分页符">Header</p>' +
        '<p class="page-break-before doc-li" data-page-break-label="分页符">List item</p>' +
        '<div class="doc-field-pagebreak"><span>分页符</span></div>',
    )
    const computed = window.getComputedStyle.bind(window)
    const style = vi.spyOn(window, 'getComputedStyle').mockImplementation((el, pseudo) => {
      if (!pseudo) return computed(el)
      const marker = document.createElement('span')
      marker.style.content =
        el.hasAttribute('data-page-break-label') &&
        pseudo === (el.classList.contains('doc-li') ? '::after' : '::before')
          ? '"分页符"'
          : el.classList.contains('doc-li') && pseudo === '::before'
            ? '"1."'
            : 'none'
      return marker.style
    })
    try {
      const html = buildStandaloneHtml(root, { title: '' })
      expect(html).not.toContain('分页符')
      expect(html).toContain('1.</span>List item')
      expect(html.match(/page-break-before:always/g)).toHaveLength(2)
      expect(html).toContain('page-break-after:always')
    } finally {
      style.mockRestore()
      root.remove()
    }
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
