import { test, expect } from '@playwright/test'
import { mkdtemp, readFile, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import JSZip from 'jszip'
import type { ElectronApplication, Page } from '@playwright/test'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

// the preload exposes window.__genofficeDebug only under this env var
process.env.GENOFFICE_DEBUG_HOOKS = '1'

const MOD = process.platform === 'darwin' ? 'Meta' : 'Control'
/// the grid's own value for Center Across Selection in a cell style's `ht`
const ACROSS = 7

const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const DOC_RELS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

/**
 * A title centered across A1:E1 and a number across A3:C3, as Excel stores
 * them (genoffice#3356); column G and row 12 are centered as a whole.
 */
async function writeFixture(path: string): Promise<void> {
  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
      '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
      '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
      '</Types>',
  )
  zip.file(
    '_rels/.rels',
    `${XML}<Relationships xmlns="${RELS}">` +
      `<Relationship Id="rId1" Type="${DOC_RELS}/officeDocument" Target="xl/workbook.xml"/>` +
      '</Relationships>',
  )
  zip.file(
    'xl/workbook.xml',
    `${XML}<workbook xmlns="${MAIN}" xmlns:r="${DOC_RELS}">` +
      '<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>',
  )
  zip.file(
    'xl/_rels/workbook.xml.rels',
    `${XML}<Relationships xmlns="${RELS}">` +
      `<Relationship Id="rId1" Type="${DOC_RELS}/worksheet" Target="worksheets/sheet1.xml"/>` +
      `<Relationship Id="rId2" Type="${DOC_RELS}/styles" Target="styles.xml"/>` +
      '</Relationships>',
  )
  zip.file(
    'xl/styles.xml',
    `${XML}<styleSheet xmlns="${MAIN}">` +
      '<fonts count="1"><font><sz val="11"/><name val="Arial"/></font></fonts>' +
      '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
      '<borders count="1"><border/></borders>' +
      '<cellStyleXfs count="1"><xf/></cellStyleXfs>' +
      '<cellXfs count="3"><xf/><xf applyAlignment="1"><alignment horizontal="centerContinuous"/></xf>' +
      '<xf applyAlignment="1"><alignment horizontal="center"/></xf></cellXfs>' +
      '</styleSheet>',
  )
  const blanks = (row: number, columns: string): string =>
    [...columns].map((column) => `<c r="${column}${row}" s="1"/>`).join('')
  zip.file(
    'xl/worksheets/sheet1.xml',
    `${XML}<worksheet xmlns="${MAIN}"><cols><col min="7" max="7" width="12" customWidth="1" style="2"/></cols><sheetData>` +
      `<row r="1"><c r="A1" s="1" t="inlineStr"><is><t>Quarterly Report</t></is></c>${blanks(1, 'BCDE')}</row>` +
      `<row r="3"><c r="A3" s="1"><v>12345</v></c>${blanks(3, 'BC')}</row>` +
      '<row r="5"><c r="A5" t="inlineStr"><is><t>plain</t></is></c></row>' +
      '<row r="12" customFormat="1" s="2"/>' +
      '</sheetData></worksheet>',
  )
  await writeFile(path, await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }))
}

/** `A1` → the horizontal alignment its cell style holds in the saved file ('' = none). */
async function savedAlignments(archive: string): Promise<Record<string, string>> {
  const zip = await JSZip.loadAsync(await readFile(archive))
  const styles = (await zip.file('xl/styles.xml')?.async('string')) ?? ''
  const sheet = (await zip.file('xl/worksheets/sheet1.xml')?.async('string')) ?? ''
  const cellXfs = /<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/.exec(styles)?.[1] ?? ''
  const xfs = [...cellXfs.matchAll(/<xf\b[^>]*\/>|<xf\b[^>]*>[\s\S]*?<\/xf>/g)].map(
    (xf) => /<alignment\b[^>]*\bhorizontal="([^"]*)"/.exec(xf[0])?.[1] ?? '',
  )
  const out: Record<string, string> = {}
  for (const cell of sheet.matchAll(/<c\b([^>]*?)\/?>/g)) {
    const address = /\br="([A-Z]+\d+)"/.exec(cell[1] ?? '')?.[1]
    const style = /\bs="(\d+)"/.exec(cell[1] ?? '')?.[1]
    if (address) out[address] = style === undefined ? '' : (xfs[Number(style)] ?? '?')
  }
  return out
}

interface Facade {
  univerAPI: {
    getActiveWorkbook(): {
      getActiveSheet(): {
        getZoom(): number
        hideColumns(column: number, count: number): void
        showColumns(column: number, count: number): void
        insertColumnsBefore(column: number, count: number): void
        getMergeData(): unknown[]
        getRange(
          row: number,
          column: number,
          rows?: number,
          columns?: number,
        ): {
          activate(): void
          getCellStyleData(): { ht?: number } | null
          getCellRect(): { left: number; right: number; top: number; bottom: number }
        }
      }
    }
  }
}

async function select(page: Page, row: number, column: number, columns = 1): Promise<void> {
  await page.evaluate(
    ([r, c, n]) => {
      const debug = (window as unknown as { __genofficeDebug: Facade }).__genofficeDebug
      debug.univerAPI.getActiveWorkbook().getActiveSheet().getRange(r, c, 1, n).activate()
    },
    [row, column, columns] as const,
  )
  await page.waitForTimeout(300)
}

/** the `ht` of each cell from column A on (0 = none) */
function alignments(page: Page, row: number, columns: number): Promise<number[]> {
  return page.evaluate(
    ([r, n]) => {
      const debug = (window as unknown as { __genofficeDebug: Facade }).__genofficeDebug
      const sheet = debug.univerAPI.getActiveWorkbook().getActiveSheet()
      return Array.from({ length: n }, (_, c) => sheet.getRange(r, c).getCellStyleData()?.ht ?? 0)
    },
    [row, columns] as const,
  )
}

/**
 * Where the text drawn over `from..to` of a row sits: how far the middle of
 * its ink is from the middle of those columns, and whether any ink is there.
 */
async function inkOffCenter(page: Page, row: number, from: number, to: number): Promise<number> {
  // the selection outline is dark too: park it away from the row
  await select(page, 30, 0)
  return page.evaluate(
    ([r, a, b]) => {
      const debug = (window as unknown as { __genofficeDebug: Facade }).__genofficeDebug
      const sheet = debug.univerAPI.getActiveWorkbook().getActiveSheet()
      const zoom = sheet.getZoom()
      const first = sheet.getRange(r, a).getCellRect()
      const last = sheet.getRange(r, b).getCellRect()
      let grid: HTMLCanvasElement | null = null
      for (const canvas of document.querySelectorAll('canvas')) {
        const rect = canvas.getBoundingClientRect()
        if (rect.width > 500 && rect.height > 300) grid = canvas
      }
      const ctx = grid?.getContext('2d')
      if (!grid || !ctx) throw new Error('worksheet canvas not found')
      const dpr = grid.width / grid.getBoundingClientRect().width
      const x0 = Math.round(first.left * zoom * dpr)
      const x1 = Math.round(last.right * zoom * dpr)
      const y0 = Math.round((first.top * zoom + 3) * dpr)
      const y1 = Math.round((first.bottom * zoom - 3) * dpr)
      const image = ctx.getImageData(x0, y0, x1 - x0, y1 - y0)
      let min = Infinity
      let max = -Infinity
      for (let i = 0; i < image.data.length; i += 4) {
        // text is near black; gridlines and the page are light, bare canvas is clear
        if (image.data[i + 3]! < 200) continue
        if (image.data[i]! + image.data[i + 1]! + image.data[i + 2]! >= 240) continue
        const x = (i / 4) % image.width
        if (x < min) min = x
        if (x > max) max = x
      }
      if (min === Infinity) return Number.NaN
      return ((min + max) / 2 - image.width / 2) / dpr
    },
    [row, from, to] as const,
  )
}

async function cellPoint(
  page: Page,
  row: number,
  column: number,
): Promise<{ x: number; y: number }> {
  return page.evaluate(
    ([r, c]) => {
      const debug = (window as unknown as { __genofficeDebug: Facade }).__genofficeDebug
      const sheet = debug.univerAPI.getActiveWorkbook().getActiveSheet()
      const zoom = sheet.getZoom()
      const rect = sheet.getRange(r, c).getCellRect()
      for (const canvas of document.querySelectorAll('canvas')) {
        const box = canvas.getBoundingClientRect()
        if (box.width > 500 && box.height > 300) {
          return {
            x: box.x + ((rect.left + rect.right) / 2) * zoom,
            y: box.y + ((rect.top + rect.bottom) / 2) * zoom,
          }
        }
      }
      throw new Error('worksheet canvas not found')
    },
    [row, column] as const,
  )
}

/** Opens Format Cells on the selection; returns what Horizontal shows, then picks `label` or cancels. */
async function horizontalInDialog(page: Page, label?: string): Promise<string | null> {
  await page.keyboard.press('Control+1')
  await page.waitForSelector('.cell-format-dialog', { timeout: 10_000 })
  await page.locator('.cell-format-dialog .dlg-tabs button', { hasText: 'Alignment' }).click()
  const trigger = page.locator('.cell-format-dialog button.gs-dd-btn[aria-label="Horizontal"]')
  const shown = await trigger.getAttribute('data-value')
  if (label) {
    await trigger.click()
    await page.locator('.gs-dd-item', { hasText: label }).first().click()
    await page.locator('.cell-format-dialog .modal-actions .primary').click()
  } else {
    await page.locator('.cell-format-dialog .modal-actions button').first().click()
  }
  await page.waitForTimeout(500)
  return shown
}

async function type(page: Page, row: number, column: number, text: string): Promise<void> {
  await select(page, row, column)
  await page.keyboard.type(text)
  await page.keyboard.press('Enter')
  await page.waitForTimeout(500)
}

async function openWorkbook(app: ElectronApplication): Promise<Page> {
  const sheets = await waitForPageWithUrl(app, '://sheets/')
  await sheets.waitForFunction(() => document.body.textContent?.includes('Sheet1'), null, {
    timeout: 30_000,
  })
  await sheets.waitForTimeout(2_000)
  return sheets
}

test.describe('sheets: Center Across Selection', () => {
  test('is applied from Format Cells, follows edits, and round-trips through the file', async () => {
    test.setTimeout(240_000)
    const scratch = await mkdtemp(join(tmpdir(), 'genoffice-center-across-'))
    const workbook = join(scratch, 'center-across.xlsx')
    await writeFixture(workbook)

    const first = await launchShell({
      onboardingSeen: true,
      videoDir: 'sheets-center-across',
      openFile: workbook,
    })
    try {
      const sheets = await openWorkbook(first.app)
      const idle = await cellPoint(sheets, 20, 8)
      await sheets.mouse.click(idle.x, idle.y)

      // a file's runs: text and a number each sit in the middle of their run
      expect(await alignments(sheets, 0, 6)).toEqual([ACROSS, ACROSS, ACROSS, ACROSS, ACROSS, 0])
      expect(Math.abs(await inkOffCenter(sheets, 0, 0, 4))).toBeLessThan(2)
      expect(Math.abs(await inkOffCenter(sheets, 2, 0, 2))).toBeLessThan(2)
      await select(sheets, 0, 0)
      expect(await horizontalInDialog(sheets)).toBe('centerContinuous')
      await select(sheets, 4, 0)
      expect(await horizontalInDialog(sheets)).toBe('general')

      // a value typed into the run splits it; clearing it joins the run again
      await type(sheets, 0, 2, 'X')
      expect(Math.abs(await inkOffCenter(sheets, 0, 0, 1))).toBeLessThan(2)
      expect(Math.abs(await inkOffCenter(sheets, 0, 2, 4))).toBeLessThan(2)
      await select(sheets, 0, 2)
      await sheets.keyboard.press('Delete')
      await sheets.waitForTimeout(500)
      expect(Math.abs(await inkOffCenter(sheets, 0, 0, 4))).toBeLessThan(2)

      // applied from the dialog: every cell of the selection takes it, none merge
      await type(sheets, 6, 0, 'Total')
      await select(sheets, 6, 0, 4)
      await horizontalInDialog(sheets, 'Center Across Selection')
      expect(await alignments(sheets, 6, 5)).toEqual([ACROSS, ACROSS, ACROSS, ACROSS, 0])
      expect(Math.abs(await inkOffCenter(sheets, 6, 0, 3))).toBeLessThan(2)
      const merges = await sheets.evaluate(() => {
        const debug = (window as unknown as { __genofficeDebug: Facade }).__genofficeDebug
        return debug.univerAPI.getActiveWorkbook().getActiveSheet().getMergeData().length
      })
      expect(merges).toBe(0)
      await select(sheets, 6, 2)
      expect(await horizontalInDialog(sheets)).toBe('centerContinuous')

      await sheets.mouse.click(idle.x, idle.y)
      await sheets.keyboard.press(`${MOD}+z`)
      await sheets.waitForTimeout(500)
      expect(await alignments(sheets, 6, 4)).toEqual([0, 0, 0, 0])
      expect(await inkOffCenter(sheets, 6, 0, 3)).toBeLessThan(-20)
      await sheets.keyboard.press(`${MOD}+y`)
      await sheets.waitForTimeout(500)
      expect(await alignments(sheets, 6, 4)).toEqual([ACROSS, ACROSS, ACROSS, ACROSS])
      expect(Math.abs(await inkOffCenter(sheets, 6, 0, 3))).toBeLessThan(2)

      // copy and paste carry it
      await select(sheets, 6, 0, 4)
      await sheets.keyboard.press(`${MOD}+c`)
      await sheets.waitForTimeout(500)
      // other programs read the HTML, which can only say centered
      const html = await first.app.evaluate(({ clipboard }) => clipboard.readHTML())
      expect(html).toMatch(/<td[^>]*text-align: center[^>]*>Total/)
      await select(sheets, 8, 0)
      await sheets.keyboard.press(`${MOD}+v`)
      await sheets.waitForTimeout(800)
      await sheets.keyboard.press('Escape')
      expect(await alignments(sheets, 8, 5)).toEqual([ACROSS, ACROSS, ACROSS, ACROSS, 0])
      expect(Math.abs(await inkOffCenter(sheets, 8, 0, 3))).toBeLessThan(2)

      // so does the format painter
      await type(sheets, 10, 0, 'Painted')
      await select(sheets, 0, 0, 5)
      await sheets.locator('button[aria-label="Format Painter"]').first().click()
      const from = await cellPoint(sheets, 10, 0)
      const to = await cellPoint(sheets, 10, 4)
      await sheets.mouse.move(from.x, from.y)
      await sheets.mouse.down()
      await sheets.mouse.move(to.x, to.y, { steps: 8 })
      await sheets.mouse.up()
      await sheets.waitForTimeout(800)
      expect(await alignments(sheets, 10, 6)).toEqual([ACROSS, ACROSS, ACROSS, ACROSS, ACROSS, 0])
      expect(Math.abs(await inkOffCenter(sheets, 10, 0, 4))).toBeLessThan(2)

      // another alignment replaces it
      await select(sheets, 8, 0, 4)
      await sheets.locator('button[aria-label="Align left"]').first().click()
      await sheets.waitForTimeout(500)
      expect(await alignments(sheets, 8, 4)).toEqual([1, 1, 1, 1])
      expect(await inkOffCenter(sheets, 8, 0, 3)).toBeLessThan(-20)

      // an alignment that was undone is not saved either
      await select(sheets, 4, 0)
      await sheets.locator('button[aria-label="Align center"]').first().click()
      await sheets.waitForTimeout(400)
      await sheets.mouse.click(idle.x, idle.y)
      await sheets.keyboard.press(`${MOD}+z`)
      await sheets.waitForTimeout(500)
      expect(await alignments(sheets, 4, 1)).toEqual([0])

      // General is the cell's own: it does not show its column's or row's alignment
      await type(sheets, 2, 6, 'abc')
      expect(Math.abs(await inkOffCenter(sheets, 2, 6, 6))).toBeLessThan(2)
      await select(sheets, 2, 6)
      expect(await horizontalInDialog(sheets, 'General')).toBe('center')
      expect(await inkOffCenter(sheets, 2, 6, 6)).toBeLessThan(-10)
      await select(sheets, 2, 6)
      expect(await horizontalInDialog(sheets)).toBe('general')
      await sheets.mouse.click(idle.x, idle.y)
      await sheets.keyboard.press(`${MOD}+z`)
      await sheets.waitForTimeout(500)
      expect(Math.abs(await inkOffCenter(sheets, 2, 6, 6))).toBeLessThan(2)
      await sheets.keyboard.press(`${MOD}+y`)
      await sheets.waitForTimeout(500)
      expect(await inkOffCenter(sheets, 2, 6, 6)).toBeLessThan(-10)
      await type(sheets, 11, 1, 'row')
      await select(sheets, 11, 1)
      await horizontalInDialog(sheets, 'General')
      expect(await inkOffCenter(sheets, 11, 1, 1)).toBeLessThan(-5)

      // an undone alignment leaves the cell following its column
      for (const [row, text] of [
        [4, 'def'],
        [6, 'ghi'],
      ] as const) {
        await type(sheets, row, 6, text)
        await select(sheets, row, 6)
        await sheets.locator('button[aria-label="Align left"]').first().click()
        await sheets.waitForTimeout(400)
        await sheets.mouse.click(idle.x, idle.y)
        await sheets.keyboard.press(`${MOD}+z`)
        await sheets.waitForTimeout(500)
        expect(Math.abs(await inkOffCenter(sheets, row, 6, 6))).toBeLessThan(2)
      }
      // and moved, it follows where it lands: down the column, then out of it
      for (const [row, toRow, toColumn] of [
        [4, 14, 6],
        [6, 6, 9],
      ] as const) {
        await select(sheets, row, 6)
        await sheets.keyboard.press(`${MOD}+x`)
        await sheets.waitForTimeout(400)
        await select(sheets, toRow, toColumn)
        await sheets.keyboard.press(`${MOD}+v`)
        await sheets.waitForTimeout(800)
        await sheets.keyboard.press('Escape')
      }
      expect(Math.abs(await inkOffCenter(sheets, 14, 6, 6))).toBeLessThan(2)
      expect(await inkOffCenter(sheets, 6, 9, 9)).toBeLessThan(-5)

      // a hidden column inside the run takes no room in it
      await sheets.evaluate(() => {
        const debug = (window as unknown as { __genofficeDebug: Facade }).__genofficeDebug
        debug.univerAPI.getActiveWorkbook().getActiveSheet().hideColumns(1, 1)
      })
      await sheets.waitForTimeout(600)
      expect(Math.abs(await inkOffCenter(sheets, 0, 0, 4))).toBeLessThan(2)
      await sheets.evaluate(() => {
        const debug = (window as unknown as { __genofficeDebug: Facade }).__genofficeDebug
        debug.univerAPI.getActiveWorkbook().getActiveSheet().showColumns(1, 1)
      })
      await sheets.waitForTimeout(600)

      // a column inserted inside a run joins it
      // what Home > Insert > Insert column runs; the button folds away in a narrow ribbon
      await sheets.evaluate(() => {
        const debug = (window as unknown as { __genofficeDebug: Facade }).__genofficeDebug
        debug.univerAPI.getActiveWorkbook().getActiveSheet().insertColumnsBefore(2, 1)
      })
      await sheets.waitForTimeout(1_500)
      expect(await alignments(sheets, 0, 7)).toEqual([
        ACROSS,
        ACROSS,
        ACROSS,
        ACROSS,
        ACROSS,
        ACROSS,
        0,
      ])
      expect(Math.abs(await inkOffCenter(sheets, 0, 0, 5))).toBeLessThan(2)

      await first.app.evaluate(({ webContents }) => {
        const wc = webContents.getAllWebContents().find((w) => w.getURL().includes('://sheets/'))
        wc?.send('menu:action', 'save')
      })
      await expect(async () => {
        expect((await savedAlignments(workbook)).A7).toBe('centerContinuous')
      }).toPass({ timeout: 15_000 })
      const saved = await savedAlignments(workbook)
      for (const cell of ['A1', 'B1', 'C1', 'D1', 'E1', 'F1', 'A3', 'C3']) {
        expect(saved[cell], cell).toBe('centerContinuous')
      }
      for (const cell of ['A7', 'B7', 'C7', 'D7', 'E7', 'A11', 'F11']) {
        expect(saved[cell], cell).toBe('centerContinuous')
      }
      for (const cell of ['A9', 'B9', 'E9']) expect(saved[cell], cell).toBe('left')
      expect(saved.A5 ?? '').toBe('')
      // column G is H after the insert
      expect(saved.H3, 'H3').toBe('')
      expect(saved.B12, 'B12').toBe('')
      expect(saved.H15, 'H15').toBe('center')
      expect(saved.K7, 'K7').toBe('')
    } finally {
      await closeAndSaveVideo(first, 'sheets-center-across')
    }

    const second = await launchShell({
      onboardingSeen: true,
      videoDir: 'sheets-center-across-reopen',
      openFile: workbook,
    })
    try {
      const sheets = await openWorkbook(second.app)
      const idle = await cellPoint(sheets, 20, 8)
      await sheets.mouse.click(idle.x, idle.y)
      expect(await alignments(sheets, 6, 6)).toEqual([ACROSS, ACROSS, ACROSS, ACROSS, ACROSS, 0])
      expect(Math.abs(await inkOffCenter(sheets, 6, 0, 4))).toBeLessThan(2)
      expect(Math.abs(await inkOffCenter(sheets, 0, 0, 5))).toBeLessThan(2)
      expect(await alignments(sheets, 8, 2)).toEqual([1, 1])
      expect(await inkOffCenter(sheets, 2, 7, 7)).toBeLessThan(-10)
      expect(await inkOffCenter(sheets, 11, 1, 1)).toBeLessThan(-5)
      expect(Math.abs(await inkOffCenter(sheets, 14, 7, 7))).toBeLessThan(2)
      expect(await inkOffCenter(sheets, 6, 10, 10)).toBeLessThan(-5)
      await select(sheets, 6, 1)
      expect(await horizontalInDialog(sheets)).toBe('centerContinuous')
    } finally {
      await closeAndSaveVideo(second, 'sheets-center-across-reopen')
    }
  })
})
