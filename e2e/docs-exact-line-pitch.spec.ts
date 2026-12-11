/**
 * genspark-ai/genoffice#2798: an "exactly" line spacing fixes the line pitch,
 * as in Word, whatever size the runs on the line are. A paragraph of three
 * lines at exact 14pt is 3 × 18.67 px tall with 11pt text, with a 20pt word on
 * every line, set directly, through a style, or in a table cell. An "at least"
 * line still grows with a taller run.
 */
import { test, expect } from '@playwright/test'
import { mkdtempSync, realpathSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'
import { docxWith, withWordPart } from './docs-objects-fixture'

const VIDEO_DIR = 'docs-exact-line-pitch'
const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
const EXACT = '<w:spacing w:before="0" w:after="0" w:line="280" w:lineRule="exact"/>'
const ATLEAST = '<w:spacing w:before="0" w:after="0" w:line="280" w:lineRule="atLeast"/>'
const small = (t: string) =>
  `<w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="22"/></w:rPr><w:t xml:space="preserve">${t}</w:t></w:r>`
const big = (t: string) =>
  `<w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="40"/></w:rPr><w:t xml:space="preserve">${t}</w:t></w:r>`
const br = '<w:r><w:br/></w:r>'

/** a labelled three-line paragraph; `withBig` puts a 20pt word on every line */
const probe = (label: string, pPr: string, withBig: boolean) => {
  const line = (n: number) => small(`${label} line ${n} `) + (withBig ? big('BIG') : '')
  return `<w:p><w:pPr>${pPr}</w:pPr>${line(1)}${br}${line(2)}${br}${line(3)}</w:p>`
}

const STYLES = `<?xml version="1.0" encoding="UTF-8"?><w:styles ${W}><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="22"/></w:rPr></w:style><w:style w:type="paragraph" w:customStyle="1" w:styleId="Exact14"><w:name w:val="Exact14"/><w:basedOn w:val="Normal"/><w:pPr>${EXACT}</w:pPr></w:style></w:styles>`

const BODY =
  probe('PLAIN', EXACT, false) +
  probe('BIG', EXACT, true) +
  probe('STYLEBIG', '<w:pStyle w:val="Exact14"/>', true) +
  probe('ATLEAST', ATLEAST, true) +
  '<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="9000"/></w:tblGrid><w:tr><w:tc>' +
  probe('CELLBIG', EXACT, true) +
  '</w:tc></w:tr></w:tbl>' +
  '<w:p/><w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>'

test('an exact line spacing fixes the pitch whatever the run sizes', async () => {
  test.setTimeout(180_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-exact-')))
  const docPath = join(dir, 'exact.docx')
  writeFileSync(docPath, await withWordPart(await docxWith(BODY), 'styles', STYLES))
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: VIDEO_DIR,
    openFile: docPath,
  })
  try {
    const page = await waitForPageWithUrl(launched.app, '://docs/')
    await expect(page.locator('.doc-page p', { hasText: 'CELLBIG line 3' })).toBeVisible({
      timeout: 30_000,
    })
    await page.waitForTimeout(500)
    const heights = await page.evaluate(() => {
      const out: Record<string, number> = {}
      for (const label of ['PLAIN', 'BIG', 'STYLEBIG', 'ATLEAST', 'CELLBIG']) {
        const p = Array.from(document.querySelectorAll('.doc-page p')).find((el) =>
          el.textContent?.startsWith(`${label} line 1`),
        )
        out[label] = p ? Math.round(p.getBoundingClientRect().height * 100) / 100 : -1
      }
      return out
    })
    console.log('HEIGHTS', JSON.stringify(heights))
    const zoom = await page.evaluate(() => {
      const z = document.querySelector('.doc-zoom') as HTMLElement | null
      return z ? parseFloat(getComputedStyle(z).zoom || '1') || 1 : 1
    })
    const three = ((3 * 280) / 20) * (96 / 72) * zoom // 3 lines of 14pt
    expect(heights.PLAIN).toBeCloseTo(three, 0)
    expect(heights.BIG).toBeCloseTo(three, 0)
    expect(heights.STYLEBIG).toBeCloseTo(three, 0)
    expect(heights.CELLBIG).toBeCloseTo(three, 0)
    // at least: the 20pt word makes each line taller than 14pt
    expect(heights.ATLEAST).toBeGreaterThan(three + 3)
    await page.screenshot({ path: test.info().outputPath('exact-lines.png') })
  } finally {
    await closeAndSaveVideo(launched, VIDEO_DIR)
    rmSync(dir, { recursive: true, force: true })
  }
})
