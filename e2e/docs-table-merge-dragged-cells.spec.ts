/**
 * Cells dragged over merge (genspark-ai/genoffice#3312): a drag down the first
 * column of a new 3 x 3 table is a text selection across cells, and Merge Cells
 * takes the cells it runs from and to, as Word does.
 */
import { test, expect, type Page } from '@playwright/test'
import { para, saveFromMenu } from './docs-objects-fixture'
import { caretAtEnd, open, ribbon, ribbonTab, savedBody } from './docs-word-acceptance-kit'

const VIDEO_DIR = 'docs-table-merge-dragged-cells'

const cellAt = (page: Page, row: number, col: number) =>
  page.locator('.doc-page table tr').nth(row).locator('td').nth(col)

async function drag(page: Page, from: [number, number], to: [number, number]) {
  const a = (await cellAt(page, ...from).boundingBox())!
  const b = (await cellAt(page, ...to).boundingBox())!
  await page.mouse.move(a.x + a.width / 2, a.y + a.height / 2)
  await page.mouse.down()
  await page.mouse.move(b.x + b.width / 2, b.y + b.height / 2, { steps: 12 })
  await page.mouse.up()
}

async function insertGrid(page: Page) {
  await expect(page.locator('.doc-page p', { hasText: 'before' })).toBeVisible({ timeout: 30_000 })
  await caretAtEnd(page, 'before')
  await ribbonTab(page, 'Insert')
  await ribbon(page, 'Table').click()
  // the picker is ten cells wide: this one is the third of its third row
  await page.locator('.table-picker-grid .table-cell').nth(22).click()
  await expect(page.locator('.doc-page table td')).toHaveCount(9)
}

/** each saved row as its cells' merge marks: `v` restart, `c` continue, `-` none */
const savedMerges = async (docPath: string) =>
  ((await savedBody(docPath)).match(/<w:tr[ >][\s\S]*?<\/w:tr>/g) ?? []).map((row) =>
    (row.match(/<w:tc>[\s\S]*?<\/w:tc>/g) ?? [])
      .map((tc) =>
        /<w:vMerge w:val="restart"\/>/.test(tc) ? 'v' : /<w:vMerge\/>/.test(tc) ? 'c' : '-',
      )
      .join(''),
  )

test('a drag down the first column of a new table merges it from Table Layout, and saves as a vertical merge', async () => {
  test.setTimeout(180_000)
  const s = await open(VIDEO_DIR, ['before', 'after'].map(para).join(''), 'column.docx')
  try {
    const { app, page, docPath } = s
    await insertGrid(page)
    // past the undo grouping window, so the merge is a step of its own
    await page.waitForTimeout(800)
    await drag(page, [0, 0], [2, 0])
    await ribbonTab(page, 'Table Layout')
    await page.screenshot({ path: test.info().outputPath('dragged.png') })
    await expect(ribbon(page, 'Merge Cells')).toBeEnabled()
    await ribbon(page, 'Merge Cells').click()
    await expect(page.locator('.doc-page td[rowspan="3"]')).toHaveCount(1)
    await expect(page.locator('.doc-page table td')).toHaveCount(7)
    await page.screenshot({ path: test.info().outputPath('merged.png') })

    await page.keyboard.press('ControlOrMeta+z')
    await expect(page.locator('.doc-page table td')).toHaveCount(9)
    await page.keyboard.press('ControlOrMeta+Shift+z')
    await expect(page.locator('.doc-page table td')).toHaveCount(7)

    await saveFromMenu(app)
    await expect
      .poll(() => savedMerges(docPath), { timeout: 30_000 })
      .toEqual(['v--', 'c--', 'c--'])
  } finally {
    await s.close()
  }
})

test('a drag along a row with text in it merges from the right-click menu and keeps the text', async () => {
  test.setTimeout(180_000)
  const s = await open(VIDEO_DIR, ['before', 'after'].map(para).join(''), 'row.docx')
  try {
    const { page } = s
    await insertGrid(page)
    await cellAt(page, 0, 0).click()
    await page.keyboard.type('one')
    await page.keyboard.press('Tab')
    await page.keyboard.type('two')
    await drag(page, [0, 0], [0, 1])
    await cellAt(page, 0, 1).click({ button: 'right' })
    const merge = page.locator('.ctx-menu .ctx-item', { hasText: /^Merge Cells$/ })
    await expect(merge).toBeEnabled()
    await merge.click()
    await expect(page.locator('.doc-page td[colspan="2"]')).toHaveCount(1)
    await expect(page.locator('.doc-page td[colspan="2"]')).toHaveText('onetwo')
    await expect(page.locator('.doc-page table td')).toHaveCount(8)
  } finally {
    await s.close()
  }
})
