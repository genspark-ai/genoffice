// @vitest-environment jsdom
import { describe, expect, it } from 'vitest'
import { cloneBlockHtml } from '../src/renderer/preview-canvas-snapshot'

describe('cloneBlockHtml with rendered pictures', () => {
  it('turns a rendered picture canvas into an image the clone shows', () => {
    const wrap = document.createElement('div')
    wrap.className = 'doc-img-wrap doc-picture-fx-ready'
    const canvas = document.createElement('canvas')
    canvas.className = 'doc-picture-fx'
    canvas.setAttribute('style', 'position:absolute;left:2px;width:20px;height:10px')
    canvas.toDataURL = () => 'data:image/png;base64,RENDERED'
    const img = document.createElement('img')
    img.className = 'doc-protected-img'
    img.src = 'data:image/png;base64,PLAIN'
    wrap.append(canvas, img)

    const html = cloneBlockHtml(wrap)
    expect(html).not.toContain('<canvas')
    expect(html).not.toContain('RENDERED</canvas>')
    expect(html).toContain('<img class="doc-picture-fx"')
    expect(html).toContain('src="data:image/png;base64,RENDERED"')
    expect(html).toContain('position:absolute;left:2px;width:20px;height:10px')
    // the plain picture stays hidden behind the rendered one, as in the page
    expect(html).toContain('doc-picture-fx-ready')
  })

  it('keeps the run picture render key out of the copied markup', () => {
    const p = document.createElement('p')
    const img = document.createElement('img')
    img.className = 'doc-inline-img doc-picture-fx-ready'
    img.setAttribute('data-picture-fx-key', 'data:image/png;base64,HUGE')
    p.append(img)

    const html = cloneBlockHtml(p)
    expect(html).not.toContain('data-picture-fx-key')
    expect(html).toContain('doc-inline-img')
  })
})
