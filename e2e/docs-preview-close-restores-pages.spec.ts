/**
 * Closing the page preview gives the editing view its pages back.
 *
 * genoffice#3282: after Print > Cancel the document ran on as one page. The
 * preview measures the canvas without its page gaps, and nothing asked for a
 * layout pass when it closed, so the gaps stayed away until the next edit.
 * Print, the preview's own Close and a PDF export all go through the preview.
 */
import { test, expect, type Page } from '@playwright/test'
import { mkdtempSync, realpathSync, rmSync, statSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import JSZip from 'jszip'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
const PARAGRAPHS = 320

/** plain paragraphs over a dozen pages: more than one print job of a PDF export holds */
async function longDocx(): Promise<Buffer> {
  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
  )
  zip.file(
    '_rels/.rels',
    '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
  )
  const paras = Array.from(
    { length: PARAGRAPHS },
    (_, i) => `<w:p><w:r><w:t>Paragraph ${i + 1} of the body.</w:t></w:r></w:p>`,
  ).join('')
  zip.file(
    'word/document.xml',
    `<?xml version="1.0" encoding="UTF-8"?><w:document ${W}><w:body>${paras}<w:sectPr/></w:body></w:document>`,
  )
  return zip.generateAsync({ type: 'nodebuffer' })
}

/** page gaps of the canvas and where its last paragraph sits */
const layoutOf = (page: Page): Promise<string> =>
  page.evaluate(() => {
    const pm = document.querySelector<HTMLElement>('.editor-scroll .ProseMirror')
    if (!pm) return 'no canvas'
    const last = pm.lastElementChild
    const top = last ? last.getBoundingClientRect().top - pm.getBoundingClientRect().top : 0
    return `${pm.querySelectorAll('.page-gap').length} gaps, last block at ${Math.round(top)}`
  })

async function settledLayout(page: Page): Promise<string> {
  await page.evaluate(() => document.fonts.ready.then(() => undefined))
  let prev = ''
  let stableSince = Date.now()
  for (const deadline = Date.now() + 30_000; Date.now() < deadline;) {
    const cur = await layoutOf(page)
    if (cur !== prev) {
      prev = cur
      stableSince = Date.now()
    } else if (Date.now() - stableSince > 800) break
    await page.waitForTimeout(120)
  }
  return prev
}

test('the pages come back when the print sheet, the preview or a PDF export closes', async () => {
  test.setTimeout(240_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-preview-close-')))
  const docPath = join(dir, 'long.docx')
  writeFileSync(docPath, await longDocx())
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'docs-preview-close-restores-pages',
    openFile: docPath,
  })
  const { app } = launched
  try {
    const page = await waitForPageWithUrl(app, '://docs/')
    await page
      .locator('.doc-page p', { hasText: `Paragraph ${PARAGRAPHS} of` })
      .first()
      .waitFor()
    const before = await settledLayout(page)
    expect(Number(before.split(' ')[0])).toBeGreaterThan(10)

    const preview = page.locator('.pagination-preview')
    const clickMenu = (top: string, path: string[]) =>
      expect
        .poll(
          () =>
            app.evaluate(
              ({ Menu }, { top, path }) => {
                let item = Menu.getApplicationMenu()?.items.find((i) => i.label === top)
                for (const label of path)
                  item = item?.submenu?.items.find((i) => i.label.startsWith(label))
                if (!item?.enabled) return false
                item.click()
                return true
              },
              { top, path },
            ),
          { timeout: 15_000 },
        )
        .toBe(true)

    await clickMenu('File', ['Print'])
    const sheet = page.locator('.print-dialog')
    await expect(sheet).toBeVisible({ timeout: 30_000 })
    await expect(preview.locator('.pv-page').first()).toBeAttached({ timeout: 30_000 })
    await sheet.locator('button', { hasText: 'Cancel' }).click()
    await expect(preview).toHaveCount(0)
    expect(await layoutOf(page)).toBe(before)

    await page.evaluate(() =>
      (window as unknown as { __openPagePreview: () => void }).__openPagePreview(),
    )
    await expect(preview.locator('.pv-page').first()).toBeVisible({ timeout: 30_000 })
    await preview.locator('button.pv-close', { hasText: 'Close' }).click()
    await expect(preview).toHaveCount(0)
    expect(await layoutOf(page)).toBe(before)

    const pdfPath = join(dir, 'long.pdf')
    await app.evaluate(({ dialog, shell }, out) => {
      dialog.showSaveDialog = async () => ({ canceled: false, filePath: out })
      shell.showItemInFolder = () => {}
    }, pdfPath)
    expect(
      await page.evaluate(() =>
        (window as unknown as { __exportPdf: () => Promise<boolean> }).__exportPdf(),
      ),
    ).toBe(true)
    expect(statSync(pdfPath).size).toBeGreaterThan(0)
    await expect(preview).toHaveCount(0)
    expect(await layoutOf(page)).toBe(before)
  } finally {
    await closeAndSaveVideo(launched, 'docs-preview-close-restores-pages')
    rmSync(dir, { recursive: true, force: true })
  }
})
