import { describe, expect, it } from 'vitest'
import { pdfPageHtml } from '../src/shared/pdf-page'

describe('pdfPageHtml', () => {
  const one = '<svg width="640" height="360"></svg>'
  const two = '<svg width="800" height="1200"></svg>'
  const html = pdfPageHtml([
    { svg: one, width: 640, height: 360 },
    { svg: two, width: 800, height: 1200 },
  ])

  it('makes each sheet exactly its picture, without margins', () => {
    expect(html).toContain('@page s0{size:640px 360px;margin:0}')
    expect(html).toContain('@page s1{size:800px 1200px;margin:0}')
    expect(html).toContain('.s1{page:s1;width:800px;height:1200px}')
    expect(html).toContain(`<body><div class="s0">${one}</div><div class="s1">${two}</div></body>`)
  })

  it('lets the page load inline images and nothing else', () => {
    expect(html).toContain(`default-src 'none'; img-src data:; style-src 'unsafe-inline'`)
  })
})
