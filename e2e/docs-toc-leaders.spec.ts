import { expect, test } from '@playwright/test'
import { writeFile } from 'node:fs/promises'
import { buildDocx } from '../packages/docx-engine/tests/helpers/build-docx'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl } from './helpers'

test('TOC leaders close the last title line when adjacent runs have different font metrics', async () => {
  const source = test.info().outputPath('observatory-contents.docx')
  const stop = 9360
  const entry = (prefix: string, title: string, page: string) =>
    '<w:p><w:pPr><w:pStyle w:val="TOC1"/>' +
    `<w:tabs><w:tab w:val="right" w:pos="${stop}" w:leader="dot"/></w:tabs></w:pPr>` +
    '<w:r><w:rPr><w:rFonts w:ascii="Times New Roman"/><w:sz w:val="34"/></w:rPr>' +
    `<w:t xml:space="preserve">${prefix} </w:t></w:r>` +
    '<w:r><w:rPr><w:rFonts w:ascii="Arial" w:eastAsia="宋体"/><w:sz w:val="21"/></w:rPr>' +
    `<w:t>${title}</w:t></w:r><w:r><w:tab/></w:r><w:r><w:t>${page}</w:t></w:r></w:p>`
  await writeFile(
    source,
    await buildDocx({
      bodyXml:
        entry('1.2', '星环观测站值班规则', '8') +
        entry('2.1', '云层测绘台补给计划', '14') +
        entry('3.4', '虚构远航队持续观测记录'.repeat(5), '21'),
    }),
  )
  const launched = await launchShell({
    openFile: source,
    onboardingSeen: true,
    recordVideo: false,
    videoDir: 'docs-toc-leaders',
  })
  try {
    const page = await waitForPageWithUrl(launched.app, '://docs/')
    const viewport = page.locator('[data-model-viewport]')
    await expect(viewport).toHaveAttribute('aria-busy', 'false')
    const lines = viewport.locator('.doc-toc-line:visible')
    await expect(lines).toHaveCount(3)
    await page.evaluate(() => document.fonts.ready.then(() => undefined))
    const layout = () =>
      lines.evaluateAll((entries) =>
        entries.map((entry) => {
          const title = entry.querySelector('.doc-toc-title')!
          const tail = entry.querySelector('.doc-toc-tail')!
          const number = tail.querySelector('.doc-toc-page')!
          const titleLines = Array.from(title.getClientRects())
          const finalTitle = titleLines.at(-1)!
          const leader = tail.getBoundingClientRect()
          return {
            lines: titleLines.length,
            titleRight: finalTitle.right,
            leaderLeft: leader.left,
            pageRight: number.getBoundingClientRect().right,
            tabRight: entry.getBoundingClientRect().right,
          }
        }),
      )
    await expect(async () => {
      const rows = await layout()
      expect(rows.map((row) => row.lines)).toEqual([1, 1, 2])
      for (const row of rows) {
        expect(Math.abs(row.titleRight - row.leaderLeft), JSON.stringify(row)).toBeLessThan(2)
        expect(Math.abs(row.pageRight - row.tabRight), JSON.stringify(row)).toBeLessThan(2)
      }
    }).toPass({ timeout: 3000 })
  } finally {
    await closeAndSaveVideo(launched, 'docs-toc-leaders')
  }
})
