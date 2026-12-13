import { describe, expect, it } from 'vitest'
import { pdfPageHtml } from '../src/shared/pdf-page'

describe('pdfPageHtml', () => {
  const html = pdfPageHtml('<svg width="640" height="360"></svg>', 640, 360)

  it('makes the sheet exactly the board, without margins', () => {
    expect(html).toContain('@page{size:640px 360px;margin:0}')
    expect(html).toContain('<body><svg width="640" height="360"></svg></body>')
  })

  it('lets the page load inline images and nothing else', () => {
    expect(html).toContain(`default-src 'none'; img-src data:; style-src 'unsafe-inline'`)
  })
})
