/**
 * Table Properties > Table direction (genoffice#13): right-to-left mirrors
 * the columns on the page, is saved as w:bidiVisual, Insert Left puts the new
 * column on the left of the screen, and one undo brings the table back.
 */
import { test, expect, type Page } from '@playwright/test'
import JSZip from 'jszip'
import { mkdtempSync, readFileSync, realpathSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'
import { docxWith, para, saveFromMenu } from './docs-objects-fixture'

const VIDEO_DIR = 'docs-table-direction'

const cellXml = (text: string) =>
  `<w:tc><w:tcPr><w:tcW w:w="2400" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`
const TABLE =
  '<w:tbl><w:tblPr><w:tblW w:w="7200" w:type="dxa"/><w:tblBorders>' +
  ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']
    .map((side) => `<w:${side} w:val="single" w:sz="4" w:space="0" w:color="000000"/>`)
    .join('') +
  '</w:tblBorders></w:tblPr>' +
  '<w:tblGrid><w:gridCol w:w="2400"/><w:gridCol w:w="2400"/><w:gridCol w:w="2400"/></w:tblGrid>' +
  `<w:tr>${cellXml('one')}${cellXml('two')}${cellXml('three')}</w:tr></w:tbl>`

const documentXml = async (docPath: string) =>
  (await JSZip.loadAsync(readFileSync(docPath))).file('word/document.xml')?.async('string') ?? ''

interface EditorWindow {
  __aidocs: { editor: { commands: { undo(): boolean } } }
}

/** the first row's cell texts as they read on screen, left to right */
const onScreen = (page: Page) =>
  page.evaluate(() =>
    Array.from(document.querySelectorAll('.doc-page .doc-table tr:first-child > :is(td, th)'))
      .map((cell) => ({
        text: (cell.textContent ?? '').trim(),
        left: cell.getBoundingClientRect().left,
      }))
      .sort((a, b) => a.left - b.left)
      .map((cell) => cell.text),
  )

test('Table direction mirrors the columns, saves w:bidiVisual and undoes in one step', async () => {
  test.setTimeout(180_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-table-direction-')))
  const docPath = join(dir, 'table.docx')
  writeFileSync(docPath, await docxWith(para('Before') + TABLE + para('After')))
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: VIDEO_DIR,
    openFile: docPath,
  })
  try {
    const { app } = launched
    const page = await waitForPageWithUrl(app, '://docs/')
    const table = page.locator('.doc-page .doc-table').first()
    await expect(table).toBeVisible({ timeout: 30_000 })
    expect(await onScreen(page)).toEqual(['one', 'two', 'three'])
    const before = (await table.boundingBox())!

    // pressing the tab that is already selected collapses the ribbon
    const tableLayoutTab = async () => {
      const tab = page.locator('.ribbon-tab', { hasText: 'Table Layout' })
      if (!(await tab.evaluate((el) => el.classList.contains('active')))) await tab.click()
    }
    const openProperties = async () => {
      await table.locator('td, th', { hasText: 'one' }).click()
      await tableLayoutTab()
      await page.getByRole('button', { name: 'Table Properties' }).click()
      const dialog = page.locator('.modal.table-properties-dialog')
      await expect(dialog).toBeVisible()
      return dialog
    }

    let dialog = await openProperties()
    await expect(dialog.getByLabel('Left-to-right')).toBeChecked()
    await dialog.locator('.table-properties-segment', { hasText: 'Right-to-left' }).click()
    await dialog.getByRole('button', { name: 'OK' }).click()
    await expect(dialog).toBeHidden()
    await expect(table).toHaveAttribute('dir', 'rtl')
    expect(await onScreen(page)).toEqual(['three', 'two', 'one'])
    // a right-to-left table hangs from the right margin
    const mirrored = (await table.boundingBox())!
    expect(mirrored.x + mirrored.width).toBeGreaterThan(before.x + before.width)
    // the cell text keeps its own direction
    await expect(table.locator('p', { hasText: 'one' })).toHaveCSS('direction', 'ltr')

    // Insert Left is the left of the screen
    await table.locator('td, th', { hasText: 'two' }).click()
    await tableLayoutTab()
    await page.getByRole('button', { name: 'Insert Left' }).click()
    expect(await onScreen(page)).toEqual(['three', '', 'two', 'one'])

    const history = (step: 'undo' | 'redo') =>
      page.evaluate(
        (step) => (window as unknown as EditorWindow).__aidocs.editor.commands[step](),
        step,
      )
    await history('undo')
    expect(await onScreen(page)).toEqual(['three', 'two', 'one'])
    await history('undo')
    await expect(table).not.toHaveAttribute('dir', 'rtl')
    expect(await onScreen(page)).toEqual(['one', 'two', 'three'])
    await history('redo')
    await expect(table).toHaveAttribute('dir', 'rtl')

    // the border after the first column is its left edge here: it arms there,
    // and dragging it left widens that column at the cost of the next one
    const widths = () =>
      page.evaluate(() => {
        const out: Record<string, number> = {}
        const cells = document.querySelectorAll('.doc-page .doc-table tr:first-child > :is(td, th)')
        for (const cell of cells)
          out[(cell.textContent ?? '').trim()] = cell.getBoundingClientRect().width
        out.table = document.querySelector('.doc-page .doc-table')!.getBoundingClientRect().width
        return out
      })
    const armed = () =>
      page.evaluate(() =>
        Array.from(document.querySelectorAll('.doc-page .doc-table .col-resize-zone'))
          .map((cell) => (cell.textContent ?? '').trim())
          .sort(),
      )
    const first = (await table.locator('td, th', { hasText: 'one' }).boundingBox())!
    const y = first.y + first.height / 2
    // the table's own right edge is no column border
    await page.mouse.move(first.x + first.width - 1, y)
    await page.waitForTimeout(200)
    expect(await armed()).toEqual([])
    const start = await widths()
    await page.mouse.move(first.x + 1, y)
    await expect.poll(armed, { timeout: 5_000 }).toEqual(['one', 'two'])
    await page.mouse.down()
    for (let step = 1; step <= 8; step++) {
      await page.mouse.move(first.x + 1 - step * 8, y)
      await page.waitForTimeout(30)
    }
    await expect
      .poll(async () => (await widths()).one, { timeout: 3_000 })
      .toBeGreaterThan(start.one + 40)
    await page.mouse.up()
    await page.waitForTimeout(300)
    const dragged = await widths()
    expect(dragged.one).toBeGreaterThan(start.one + 40)
    expect(dragged.two).toBeLessThan(start.two - 40)
    expect(Math.abs(dragged.three - start.three)).toBeLessThan(2)
    expect(Math.abs(dragged.table - start.table)).toBeLessThan(2)
    expect(await onScreen(page)).toEqual(['three', 'two', 'one'])

    await saveFromMenu(app)
    await expect.poll(() => documentXml(docPath), { timeout: 30_000 }).toContain('<w:bidiVisual/>')
    // the grid is in column order: the widened column is the first one
    const grid = Array.from((await documentXml(docPath)).matchAll(/<w:gridCol w:w="(\d+)"/g)).map(
      (match) => Number(match[1]),
    )
    expect(grid).toHaveLength(3)
    expect(grid[0]).toBeGreaterThan(2400 + 500)
    expect(grid[1]).toBeLessThan(2400 - 500)
    expect(Math.abs(grid[2] - 2400)).toBeLessThan(30)

    // the dialog reads the direction back, and left-to-right takes it out of the file
    dialog = await openProperties()
    await expect(dialog.getByLabel('Right-to-left')).toBeChecked()
    await dialog.locator('.table-properties-segment', { hasText: 'Left-to-right' }).click()
    await dialog.getByRole('button', { name: 'OK' }).click()
    await expect(dialog).toBeHidden()
    await expect(table).not.toHaveAttribute('dir', 'rtl')
    expect(await onScreen(page)).toEqual(['one', 'two', 'three'])
    await saveFromMenu(app)
    await expect
      .poll(async () => (await documentXml(docPath)).includes('w:bidiVisual'), { timeout: 30_000 })
      .toBe(false)
  } finally {
    await closeAndSaveVideo(launched, VIDEO_DIR)
    rmSync(dir, { recursive: true, force: true })
  }
})
