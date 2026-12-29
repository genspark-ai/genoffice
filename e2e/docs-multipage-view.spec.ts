/**
 * Word's Multiple Pages: zooming out flows the pages into columns, the live
 * editor sits on the active page and follows clicks and caret moves, and
 * zooming back in collapses the grid to the single column.
 */
import { test, expect } from '@playwright/test'
import { mkdtempSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import JSZip from 'jszip'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

const MAC = process.platform === 'darwin'
const POLL = { timeout: 15_000, intervals: [250, 500, 1000] }

test('multiple pages grid follows clicks and the caret, collapses at 100%', async () => {
  test.setTimeout(120_000)
  const launched = await launchShell({ onboardingSeen: true, videoDir: 'docs-multipage-view' })
  const { app, page } = launched
  try {
    await page.locator('.quick-card').first().click()
    const editor = await waitForPageWithUrl(app, '://docs/')
    const docPage = editor.locator('.doc-page[contenteditable="true"]')
    await docPage.waitFor()
    await docPage.click()
    await editor.keyboard.type('Page one.', { delay: 10 })
    await editor.keyboard.press('ControlOrMeta+Enter')
    await editor.keyboard.type('Page two.', { delay: 10 })
    await editor.keyboard.press('ControlOrMeta+Enter')
    await editor.keyboard.type('Page three.', { delay: 10 })
    await expect(editor.locator('.status-page')).toContainText('3', POLL)

    // ---- View ▸ Multiple Pages: at least two columns, the live page is the caret's ----
    await editor.locator('.ribbon-tab', { hasText: /^View$/ }).click()
    await editor.locator(':is(.rb-big, .rb-small)', { hasText: /^Multiple Pages$/ }).click()
    const grid = editor.locator('.doc-zoom.multipage')
    await grid.waitFor(POLL)
    const slots = editor.locator('.mp-slot')
    await expect(slots).toHaveCount(2, POLL)
    await editor.screenshot({ path: 'test-results/docs-multipage-view-grid.png' })
    await expect(editor.locator('.mp-slot[data-page="3"]')).toHaveCount(0)
    const lefts = await slots.evaluateAll((els) =>
      els.map((el) => Math.round(el.getBoundingClientRect().left)),
    )
    expect(new Set(lefts).size).toBe(2)
    const liveBox = (await editor.locator('.doc-live').boundingBox())!
    const slot2Box = (await editor.locator('.mp-slot[data-page="2"]').boundingBox())!
    expect(Math.abs(liveBox.height - slot2Box.height)).toBeLessThan(2)
    await expect(editor.locator('.mp-slot[data-page="1"] .mp-page')).toContainText('Page one.')
    await expect(docPage).toContainText('Page three.')
    await expect(editor.locator('.status-page')).toContainText('3')

    // ---- clicking a painted page moves the live editor there and lands the caret ----
    const slot1 = editor.locator('.mp-slot[data-page="1"]')
    const box1 = (await slot1.boundingBox())!
    await editor.mouse.click(box1.x + box1.width / 2, box1.y + box1.height * 0.1)
    await expect(editor.locator('.mp-slot[data-page="1"]')).toHaveCount(0, POLL)
    await expect(editor.locator('.mp-slot[data-page="3"]')).toHaveCount(1)
    await editor.keyboard.type(' Edited.', { delay: 10 })
    await expect(docPage.locator('p').first()).toContainText('Page one. Edited.')
    await expect(editor.locator('.status-page')).toContainText('1')
    await editor.screenshot({ path: 'test-results/docs-multipage-view.png' })

    // ---- a caret move onto another page turns the live window ----
    // the end of the document: ⌘End on the Mac, where ⌘↓ is Word's next paragraph
    await editor.keyboard.press(MAC ? 'Meta+End' : 'Control+End')
    await expect(editor.locator('.mp-slot[data-page="3"]')).toHaveCount(0, POLL)
    await expect(editor.locator('.mp-slot[data-page="1"]')).toHaveCount(1)
    await expect(editor.locator('.mp-slot[data-page="1"] .mp-page')).toContainText(
      'Page one. Edited.',
      POLL,
    )

    // ---- One Page turns the arrangement off; a plain zoom-out alone keeps one column ----
    await editor.locator(':is(.rb-big, .rb-small)', { hasText: /^One Page$/ }).click()
    await expect(editor.locator('.doc-zoom.multipage')).toHaveCount(0, POLL)
    await editor.locator('.zoom-slider').focus()
    await editor.keyboard.press('Home')
    await expect(editor.locator('.zoom-value')).toHaveText('10%')
    await expect(editor.locator('.doc-zoom.multipage')).toHaveCount(0)
    await editor.locator(':is(.rb-big, .rb-small)', { hasText: /^Multiple Pages$/ }).click()
    await grid.waitFor(POLL)

    // ---- the Zoom dialog offers the mode; 100% collapses the grid ----
    await editor.locator('.zoom-value').click()
    const dialog = editor.locator('.zoom-dialog')
    await dialog.waitFor()
    await expect(dialog.locator('.zoom-dialog-radio', { hasText: 'Multiple Pages' })).toHaveCount(1)
    await dialog.locator('.zoom-dialog-radio', { hasText: '100%' }).click()
    await dialog.locator('button[type="submit"]').click()
    await expect(editor.locator('.doc-zoom.multipage')).toHaveCount(0, POLL)
    await expect(slots).toHaveCount(0)
    await expect(docPage).toContainText('Page three.')
  } finally {
    await closeAndSaveVideo(launched)
  }
})

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'

async function tableDocx(rows: number): Promise<string> {
  const cell = (text: string) =>
    `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`
  const row = (i: number) =>
    `<w:tr>${cell(`field ${i}`)}${cell('string')}${cell(`row ${i}`)}</w:tr>`
  const edge = (side: string) => `<w:${side} w:val="single" w:sz="4" w:space="0" w:color="000000"/>`
  const borders = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map(edge).join('')
  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
  )
  zip.file(
    '_rels/.rels',
    '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
  )
  zip.file(
    'word/document.xml',
    `<?xml version="1.0" encoding="UTF-8"?><w:document ${W}><w:body><w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/><w:tblBorders>${borders}</w:tblBorders></w:tblPr>${Array.from({ length: rows }, (_, i) => row(i + 1)).join('')}</w:tbl><w:p/><w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:body></w:document>`,
  )
  const path = join(mkdtempSync(join(tmpdir(), 'docs-multipage-')), 'table.docx')
  writeFileSync(path, await zip.generateAsync({ type: 'nodebuffer' }))
  return path
}

test('multiple pages: a late page of a long table starts at its own top (genoffice#3380)', async () => {
  test.setTimeout(180_000)
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'docs-multipage-table',
    openFile: await tableDocx(600),
  })
  const { app } = launched
  try {
    const editor = await waitForPageWithUrl(app, '://docs/')
    await editor.locator('.doc-page[contenteditable="true"]').waitFor({ timeout: 60_000 })
    await editor.locator('.ribbon-tab', { hasText: /^View$/ }).click()
    await editor.locator(':is(.rb-big, .rb-small)', { hasText: /^Multiple Pages$/ }).click()
    await editor.locator('.doc-zoom.multipage').waitFor(POLL)
    await expect(editor.locator('.zoom-value')).not.toHaveText('100%', POLL)

    // the live window moves to the last page
    await editor.locator('.doc-page[contenteditable="true"]').focus()
    await editor.keyboard.press(MAC ? 'Meta+End' : 'Control+End')

    const drift = () =>
      editor.evaluate(() => {
        const live = document.querySelector<HTMLElement>('.doc-live')!
        const wrap = live.querySelector<HTMLElement>('.page-wrap')!
        const zoom = live.getBoundingClientRect().width / parseFloat(live.style.width)
        const wr = wrap.getBoundingClientRect()
        const tops = [
          ...wrap.querySelectorAll<HTMLElement>('.page-gap:not(.page-gap-carry), .page-gap-cut'),
        ]
          .map((g) => {
            const r = g.getBoundingClientRect()
            const mt = parseFloat(getComputedStyle(g).getPropertyValue('--gap-mt')) || 0
            return (r.bottom - wr.top) / zoom - mt
          })
          .sort((a, b) => a - b)
        const shown = -parseFloat(wrap.style.marginTop)
        return { pages: tops.length + 1, shown, drift: Math.abs(shown - tops[tops.length - 1]) }
      })
    await expect.poll(async () => (await drift()).pages, POLL).toBeGreaterThan(8)
    await expect.poll(async () => (await drift()).shown, POLL).toBeGreaterThan(8000)
    await expect.poll(async () => (await drift()).drift, POLL).toBeLessThan(1.5)
    await editor.screenshot({ path: 'test-results/docs-multipage-table.png' })
  } finally {
    await closeAndSaveVideo(launched)
  }
})
