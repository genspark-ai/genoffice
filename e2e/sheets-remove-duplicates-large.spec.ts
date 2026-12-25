import { test, expect } from '@playwright/test'
import { mkdtemp, readFile, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import JSZip from 'jszip'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

process.env.GENOFFICE_DEBUG_HOOKS = '1'

// Above the cell count that keeps formulas live, so the workbook opens
// streamed and loads the rest without the formula engine.
const ROWS = 30_000

/** Row 1 is a header; every later pair of rows repeats one key. */
async function writeFixture(path: string): Promise<void> {
  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
      '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
      '</Types>',
  )
  zip.file(
    '_rels/.rels',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
      '</Relationships>',
  )
  zip.file(
    'xl/workbook.xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>',
  )
  zip.file(
    'xl/_rels/workbook.xml.rels',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
      '</Relationships>',
  )
  const chunks: string[] = [
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      `<dimension ref="A1:B${ROWS}"/><sheetData>` +
      '<row r="1"><c r="A1" t="inlineStr"><is><t>KEY</t></is></c><c r="B1" t="inlineStr"><is><t>TAG</t></is></c></row>',
  ]
  for (let row = 2; row <= ROWS; row += 1) {
    chunks.push(
      `<row r="${row}"><c r="A${row}"><v>${Math.floor(row / 2)}</v></c><c r="B${row}"><v>7</v></c></row>`,
    )
  }
  chunks.push('</sheetData></worksheet>')
  zip.file('xl/worksheets/sheet1.xml', chunks.join(''))
  await writeFile(path, await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }))
}

const UNIQUE_KEYS = Math.floor(ROWS / 2)

test.describe('sheets: Remove Duplicates on a workbook too large for live formulas', () => {
  test('runs once the workbook is loaded, and the result is saved', async () => {
    test.setTimeout(240_000)
    const scratch = await mkdtemp(join(tmpdir(), 'genoffice-dedupe-large-'))
    const fixture = join(scratch, 'dedupe-large.xlsx')
    await writeFixture(fixture)
    const launched = await launchShell({
      onboardingSeen: true,
      videoDir: 'sheets-remove-duplicates-large',
      openFile: fixture,
    })
    try {
      const sheets = await waitForPageWithUrl(launched.app, '://sheets/')
      await sheets.waitForFunction(
        () => Boolean((window as unknown as Record<string, unknown>).__genofficeDebug),
        null,
        { timeout: 60_000 },
      )
      const cellValue = (row: number): Promise<string | null> =>
        sheets.evaluate((index) => {
          const debug = (window as unknown as Record<string, unknown>).__genofficeDebug as {
            univerAPI: {
              getActiveWorkbook(): {
                getActiveSheet(): {
                  getRange(r: number, c: number): { getCellData(): { v?: unknown } | null }
                }
              }
            }
          }
          const data = debug.univerAPI
            .getActiveWorkbook()
            .getActiveSheet()
            .getRange(index, 0)
            .getCellData()
          return data?.v == null ? null : String(data.v)
        }, row)
      await expect(async () => {
        expect(await cellValue(0)).toBe('KEY')
      }).toPass({ timeout: 60_000 })

      const selectData = (): Promise<void> =>
        sheets.evaluate((rows) => {
          const debug = (window as unknown as Record<string, unknown>).__genofficeDebug as {
            univerAPI: {
              getActiveWorkbook(): {
                setActiveRange(range: unknown): void
                getActiveSheet(): { getRange(r: number, c: number, h: number, w: number): unknown }
              }
            }
          }
          const workbook = debug.univerAPI.getActiveWorkbook()
          workbook.setActiveRange(workbook.getActiveSheet().getRange(0, 0, rows, 2))
        }, ROWS)

      await sheets.getByRole('button', { name: 'Data', exact: true }).click()
      const status = sheets.locator('.status-msg')
      // Until the load finishes the action answers with the Load-all offer or
      // the loading notice; it must go through once the data is all there.
      await expect(async () => {
        const offer = sheets.getByRole('button', { name: 'Load all', exact: true })
        if (await offer.isVisible()) await offer.click()
        await selectData()
        await sheets.locator('button[data-tip="Remove Duplicates"]').first().click()
        const dialog = sheets.getByRole('dialog', { name: 'Remove Duplicates' })
        await dialog.getByRole('button', { name: 'OK', exact: true }).click()
        await expect(status).toHaveText(`Removed ${ROWS - 1 - UNIQUE_KEYS} duplicate row(s).`, {
          timeout: 3_000,
        })
      }).toPass({ timeout: 150_000, intervals: [3_000] })

      // Row 3 held the second copy of key 1; key 2 moved up into it.
      expect(await cellValue(2)).toBe('2')
      expect(await cellValue(UNIQUE_KEYS)).toBe(String(UNIQUE_KEYS))
      expect(await cellValue(UNIQUE_KEYS + 1)).toBeNull()

      await launched.app.evaluate(({ webContents }) => {
        const wc = webContents.getAllWebContents().find((w) => w.getURL().includes('://sheets/'))
        wc?.send('menu:action', 'save')
      })
      await expect(async () => {
        const zip = await JSZip.loadAsync(await readFile(fixture))
        const xml = (await zip.file('xl/worksheets/sheet1.xml')?.async('string')) ?? ''
        expect(xml).toMatch(/<c r="A3"[^>]*><v>2<\/v>/)
        expect(xml).toMatch(new RegExp(`<c r="A${UNIQUE_KEYS + 1}"[^>]*><v>${UNIQUE_KEYS}</v>`))
        expect(xml).not.toMatch(new RegExp(`<c r="A${ROWS}"[^>]*><v>`))
      }).toPass({ timeout: 60_000 })
    } finally {
      await closeAndSaveVideo(launched, 'sheets-remove-duplicates-large')
    }
  })
})
