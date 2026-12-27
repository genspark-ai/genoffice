import { test, expect, type Page } from '@playwright/test'
import { mkdtemp, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import JSZip from 'jszip'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

process.env.GENOFFICE_DEBUG_HOOKS = '1'

// Past the cell count a workbook can load in full, so the filter runs on the file.
const DATA_ROWS = 260_000
const REGIONS = ['South', 'North', 'East', 'West', 'Central', 'Overseas', 'Online', 'Partner']
const NORTH_ROWS = DATA_ROWS / REGIONS.length

/** Row 1 is a header; data row n holds ID n and region n mod 8, so North is every 8th row. */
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
  const text = (ref: string, value: string) =>
    `<c r="${ref}" t="inlineStr"><is><t>${value}</t></is></c>`
  const chunks: string[] = [
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      `<dimension ref="A1:D${DATA_ROWS + 1}"/><sheetData>` +
      `<row r="1">${text('A1', 'ID')}${text('B1', 'Region')}${text('C1', 'Amount')}${text('D1', 'Qty')}</row>`,
  ]
  for (let id = 1; id <= DATA_ROWS; id += 1) {
    const row = id + 1
    chunks.push(
      `<row r="${row}"><c r="A${row}"><v>${id}</v></c>${text(`B${row}`, REGIONS[id % REGIONS.length]!)}` +
        `<c r="C${row}"><v>${(id * 7) % 1000}</v></c><c r="D${row}"><v>${id % 50}</v></c></row>`,
    )
  }
  chunks.push(`</sheetData><autoFilter ref="A1:D${DATA_ROWS + 1}"/></worksheet>`)
  zip.file('xl/worksheets/sheet1.xml', chunks.join(''))
  await writeFile(path, await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }))
}

interface DebugSheet {
  getFilter(): unknown
  getSheet(): { isRowFiltered(row: number): boolean }
  getRange(row: number, column: number): { getCellData(): { v?: unknown } | null }
  scrollToCell(row: number, column: number): void
  getSheetId(): string
}
interface Debug {
  univerAPI: {
    getActiveWorkbook(): { getId(): string; getActiveSheet(): DebugSheet }
    executeCommand(id: string, params: unknown): Promise<boolean>
  }
}

const cellText = (page: Page, row: number, column: number): Promise<string | null> =>
  page.evaluate(
    ([r, c]) => {
      const debug = (window as unknown as { __genofficeDebug: Debug }).__genofficeDebug
      const data = debug.univerAPI
        .getActiveWorkbook()
        .getActiveSheet()
        .getRange(r as number, c as number)
        .getCellData()
      return data?.v == null ? null : String(data.v)
    },
    [row, column],
  )

const filteredOutCount = (page: Page): Promise<number> =>
  page.evaluate((rows) => {
    const debug = (window as unknown as { __genofficeDebug: Debug }).__genofficeDebug
    const sheet = debug.univerAPI.getActiveWorkbook().getActiveSheet().getSheet()
    let hidden = 0
    for (let row = 1; row <= rows; row += 1) if (sheet.isRowFiltered(row)) hidden += 1
    return hidden
  }, DATA_ROWS)

const rowFiltered = (page: Page, row: number): Promise<boolean> =>
  page.evaluate((index) => {
    const debug = (window as unknown as { __genofficeDebug: Debug }).__genofficeDebug
    return debug.univerAPI.getActiveWorkbook().getActiveSheet().getSheet().isRowFiltered(index)
  }, row)

async function openRegionFilter(page: Page): Promise<void> {
  await page.evaluate(async () => {
    const debug = (window as unknown as { __genofficeDebug: Debug }).__genofficeDebug
    const workbook = debug.univerAPI.getActiveWorkbook()
    await debug.univerAPI.executeCommand('sheet.operation.open-filter-panel', {
      unitId: workbook.getId(),
      subUnitId: workbook.getActiveSheet().getSheetId(),
      col: 1,
    })
  })
}

test.describe('sheets: a filter on a workbook too large to load in full (genoffice#2926)', () => {
  test('filters on the file, and scrolling the filtered sheet shows the rows that match', async () => {
    test.setTimeout(240_000)
    const scratch = await mkdtemp(join(tmpdir(), 'genoffice-large-filter-'))
    const fixture = join(scratch, 'large-filter.xlsx')
    await writeFixture(fixture)
    const launched = await launchShell({
      onboardingSeen: true,
      videoDir: 'sheets-large-filter-scroll',
      openFile: fixture,
    })
    try {
      const sheets = await waitForPageWithUrl(launched.app, '://sheets/')
      await sheets.waitForFunction(
        () => Boolean((window as unknown as Record<string, unknown>).__genofficeDebug),
        null,
        { timeout: 60_000 },
      )
      await expect(async () => {
        expect(await cellText(sheets, 0, 0)).toBe('ID')
      }).toPass({ timeout: 60_000 })

      // The file's own filter is installed once the sheet has been indexed;
      // from then on the panel opens without any "load the workbook" step.
      const panel = sheets.locator('.streamed-filter-panel')
      await expect(async () => {
        await openRegionFilter(sheets)
        await expect(panel).toBeVisible({ timeout: 1_000 })
      }).toPass({ timeout: 90_000 })
      await expect(sheets.getByRole('button', { name: 'Load all', exact: true })).toHaveCount(0)

      const items = panel.locator('.streamed-filter-items label')
      await expect(items).toHaveCount(REGIONS.length, { timeout: 30_000 })
      await expect(items.filter({ hasText: 'North' })).toContainText(`(${NORTH_ROWS})`)
      await panel.locator('.streamed-filter-checklist > label input').uncheck()
      await items.filter({ hasText: 'North' }).locator('input').check()
      await panel.locator('.gs-btn.primary').click()
      await expect(panel).toBeHidden({ timeout: 60_000 })

      await expect(async () => {
        expect(await filteredOutCount(sheets)).toBe(DATA_ROWS - NORTH_ROWS)
      }).toPass({ timeout: 60_000 })
      // ID 1 is North: sheet row 2 stays, the seven after it go.
      expect(await rowFiltered(sheets, 1)).toBe(false)
      expect(await rowFiltered(sheets, 2)).toBe(true)
      await expect(async () => {
        expect(await cellText(sheets, 1, 1)).toBe('North')
        expect(await cellText(sheets, 9, 0)).toBe('9')
      }).toPass({ timeout: 30_000 })

      // Far down the sheet: the matching rows around the target arrive, each
      // a row run of its own between filtered-out rows.
      const target = 200_001
      await sheets.evaluate((row) => {
        const debug = (window as unknown as { __genofficeDebug: Debug }).__genofficeDebug
        debug.univerAPI.getActiveWorkbook().getActiveSheet().scrollToCell(row, 0)
      }, target)
      await expect(async () => {
        for (const row of [target, target + 8, target + 80]) {
          expect(await cellText(sheets, row, 0)).toBe(String(row))
          expect(await cellText(sheets, row, 1)).toBe('North')
        }
      }).toPass({ timeout: 30_000 })
      expect(await rowFiltered(sheets, target + 1)).toBe(true)
      expect(await filteredOutCount(sheets)).toBe(DATA_ROWS - NORTH_ROWS)

      // the panel hangs off the header cell, so bring the header back first
      await sheets.evaluate(() => {
        const debug = (window as unknown as { __genofficeDebug: Debug }).__genofficeDebug
        debug.univerAPI.getActiveWorkbook().getActiveSheet().scrollToCell(0, 0)
      })
      await expect(async () => {
        await openRegionFilter(sheets)
        await expect(panel).toBeVisible({ timeout: 1_000 })
      }).toPass({ timeout: 30_000 })
      await panel.locator('.streamed-filter-footer > button').click()
      await expect(async () => {
        expect(await filteredOutCount(sheets)).toBe(0)
      }).toPass({ timeout: 60_000 })
    } finally {
      await closeAndSaveVideo(launched, 'sheets-large-filter-scroll')
    }
  })
})
