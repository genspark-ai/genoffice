import { test, expect } from '@playwright/test'
import { existsSync } from 'node:fs'
import { mkdtemp, readFile, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import JSZip from 'jszip'
import { PDFDocument } from 'pdf-lib'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

/**
 * File ▸ Export PDF of a sheet too large for one print request: the job goes
 * to the main process in parts (one hidden print window each) and lands as
 * one PDF holding every page, through the same save dialog as a small one.
 */

const ROWS = 4_000
const COLUMNS = 21

function columnName(index: number): string {
  let name = ''
  for (let n = index + 1; n > 0; n = Math.floor((n - 1) / 26)) {
    name = String.fromCharCode(65 + ((n - 1) % 26)) + name
  }
  return name
}

/// a single-sheet workbook of ROWS x COLUMNS text cells, written by hand
async function largeWorkbook(path: string): Promise<void> {
  const rows: string[] = []
  for (let row = 1; row <= ROWS; row += 1) {
    const cells: string[] = []
    for (let column = 0; column < COLUMNS; column += 1) {
      const ref = `${columnName(column)}${row}`
      cells.push(
        `<c r="${ref}" t="inlineStr"><is><t>row ${row} col ${column} sample text</t></is></c>`,
      )
    }
    rows.push(`<row r="${row}">${cells.join('')}</row>`)
  }
  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>',
  )
  zip.file(
    '_rels/.rels',
    '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>',
  )
  zip.file(
    'xl/workbook.xml',
    '<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Large" sheetId="1" r:id="rId1"/></sheets></workbook>',
  )
  zip.file(
    'xl/_rels/workbook.xml.rels',
    '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>',
  )
  zip.file(
    'xl/worksheets/sheet1.xml',
    `<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="A1:${columnName(COLUMNS - 1)}${ROWS}"/><sheetData>${rows.join('')}</sheetData></worksheet>`,
  )
  await writeFile(path, await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }))
}

test.describe('Sheets PDF export in parts', () => {
  test.setTimeout(240_000)

  test('Export PDF of an 84,000-cell sheet writes one PDF of every page from several parts', async () => {
    const scratch = await mkdtemp(join(tmpdir(), 'genoffice-pdf-parts-e2e-'))
    const workbook = join(scratch, 'large.xlsx')
    const target = join(scratch, 'large.pdf')
    await largeWorkbook(workbook)

    const launched = await launchShell({
      onboardingSeen: true,
      videoDir: 'sheets-pdf-export-parts',
      openFile: workbook,
    })
    try {
      const sheets = await waitForPageWithUrl(launched.app, '://sheets/')
      // The sheet tab appears before the first viewport in a progressive
      // open. Menu actions are disabled while the opening overlay is up.
      await expect(
        sheets
          .locator('main:not([inert]) [data-u-comp="slide-tab-item"]')
          .filter({ hasText: 'Large' }),
      ).toBeVisible({ timeout: 60_000 })

      // the save picker returns the target; every hidden print window (one
      // per part) is counted
      await launched.app.evaluate(({ app, dialog }, pdfPath) => {
        dialog.showSaveDialog = async () => ({ canceled: false, filePath: pdfPath })
        const counter = globalThis as unknown as { __printWindows: number }
        counter.__printWindows = 0
        app.on('browser-window-created', (_event, window) => {
          if (!window.isVisible()) counter.__printWindows += 1
        })
      }, target)

      // one request: the export itself waits for the full load (a second one
      // would start a new job and drop this one)
      await launched.app.evaluate(({ webContents }) => {
        const wc = webContents.getAllWebContents().find((w) => w.getURL().includes('://sheets/'))
        wc?.send('menu:action', 'export-pdf')
      })
      await expect
        .poll(() => existsSync(target), { timeout: 180_000, intervals: [2_000] })
        .toBe(true)

      const printWindows = await launched.app.evaluate(
        () => (globalThis as unknown as { __printWindows: number }).__printWindows,
      )
      expect(printWindows).toBeGreaterThan(1)

      const pdf = await PDFDocument.load(await readFile(target))
      // 4,000 rows of 20pt on A4 portrait, 21 columns over pages across
      expect(pdf.getPageCount()).toBeGreaterThan(200)
    } finally {
      await closeAndSaveVideo(launched, 'sheets-pdf-export-parts')
    }
  })
})
