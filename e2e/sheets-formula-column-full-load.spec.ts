import { test, expect, type Page } from '@playwright/test'
import { mkdtemp, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import JSZip from 'jszip'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

process.env.GENOFFICE_DEBUG_HOOKS = '1'

// Too many formulas to keep live, few enough cells to load in full unasked:
// the sidecar recalculates the column and its values go over the loaded cells.
const DATA_ROWS = 30_000
const REGIONS = ['South', 'North', 'East', 'West', 'Central', 'Overseas', 'Online', 'Partner']

/** Row 1 is a header; data row n holds ID n, a quantity, three plain cells and F = A * B. */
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
      '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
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
      '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
      '</Relationships>',
  )
  // the sidecar's formula engine takes a workbook only with its named cell styles
  zip.file(
    'xl/styles.xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>' +
      '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
      '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
      '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>' +
      '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' +
      '</styleSheet>',
  )
  const text = (ref: string, value: string) =>
    `<c r="${ref}" t="inlineStr"><is><t>${value}</t></is></c>`
  const header = ['ID', 'Qty', 'Region', 'Note', 'Score', 'Total']
    .map((name, index) => text(`${'ABCDEF'[index]}1`, name))
    .join('')
  const chunks: string[] = [
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      `<dimension ref="A1:F${DATA_ROWS + 1}"/><sheetData><row r="1">${header}</row>`,
  ]
  for (let id = 1; id <= DATA_ROWS; id += 1) {
    const row = id + 1
    const qty = (id % 50) + 1
    chunks.push(
      `<row r="${row}"><c r="A${row}"><v>${id}</v></c><c r="B${row}"><v>${qty}</v></c>` +
        text(`C${row}`, REGIONS[id % REGIONS.length]!) +
        text(`D${row}`, `note ${id % 1000}`) +
        `<c r="E${row}"><v>${id % 97}</v></c>` +
        `<c r="F${row}"><f>A${row}*B${row}</f><v>${id * qty}</v></c></row>`,
    )
  }
  chunks.push(`</sheetData><autoFilter ref="A1:F${DATA_ROWS + 1}"/></worksheet>`)
  zip.file('xl/worksheets/sheet1.xml', chunks.join(''))
  await writeFile(path, await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }))
}

interface Debug {
  univerAPI: {
    getActiveWorkbook(): {
      getId(): string
      getActiveSheet(): {
        getSheetId(): string
        getRange(row: number, column: number): { getCellData(): { v?: unknown } | null }
      }
    }
    executeCommand(id: string, params: unknown): Promise<boolean>
  }
}

const cellValue = (page: Page, row: number, column: number): Promise<string | null> =>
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

test.describe('sheets: a large sheet with a formula column loads in full (genoffice#2926)', () => {
  test('the load ends, the window keeps answering, and the filter opens on all rows', async () => {
    test.setTimeout(240_000)
    const scratch = await mkdtemp(join(tmpdir(), 'genoffice-formula-load-'))
    const fixture = join(scratch, 'formula-column.xlsx')
    await writeFixture(fixture)
    const launched = await launchShell({
      onboardingSeen: true,
      videoDir: 'sheets-formula-column-full-load',
      openFile: fixture,
    })
    try {
      const sheets = await waitForPageWithUrl(launched.app, '://sheets/')
      await sheets.waitForFunction(
        () => Boolean((window as unknown as Record<string, unknown>).__genofficeDebug),
        null,
        { timeout: 60_000 },
      )
      // the longest stretch without a painted frame, and every status line, from here on
      await sheets.evaluate(() => {
        const record = { last: performance.now(), longest: 0, status: [] as string[] }
        ;(window as unknown as { __watch: typeof record }).__watch = record
        const tick = (now: number) => {
          record.longest = Math.max(record.longest, now - record.last)
          record.last = now
          requestAnimationFrame(tick)
        }
        requestAnimationFrame(tick)
        setInterval(() => {
          const text = document.querySelector('.status-msg')?.textContent ?? ''
          if (text !== record.status.at(-1)) record.status.push(text)
        }, 25)
      })
      await expect(async () => {
        expect(await cellValue(sheets, 0, 0)).toBe('ID')
      }).toPass({ timeout: 60_000 })

      await expect
        .poll(
          () =>
            sheets.evaluate(() =>
              (window as unknown as { __watch: { status: string[] } }).__watch.status.some((text) =>
                text.startsWith('Formulas recalculated'),
              ),
            ),
          { timeout: 60_000 },
        )
        .toBe(true)

      // The filter needs every row in the grid. The workbook loads itself
      // shortly after opening; until it has, the click gets an offer or a notice.
      const panel = sheets.locator('[data-u-comp="sheets-filter-panel"]').first()
      await expect(async () => {
        const offer = sheets.getByRole('button', { name: 'Load all', exact: true })
        if (await offer.isVisible()) await offer.click()
        await sheets.evaluate(async () => {
          const debug = (window as unknown as { __genofficeDebug: Debug }).__genofficeDebug
          const workbook = debug.univerAPI.getActiveWorkbook()
          await debug.univerAPI.executeCommand('sheet.operation.open-filter-panel', {
            unitId: workbook.getId(),
            subUnitId: workbook.getActiveSheet().getSheetId(),
            col: 2,
          })
        })
        await expect(panel).toBeVisible({ timeout: 1_000 })
      }).toPass({ timeout: 60_000, intervals: [1_000] })
      await expect(panel).toContainText(`${DATA_ROWS}/${DATA_ROWS}`, { timeout: 30_000 })
      await expect(panel).toContainText(`North(${DATA_ROWS / REGIONS.length})`)

      // Recalculated or cached, the column shows A * B from the first row to the last.
      for (const id of [1, 9_000, 18_500, DATA_ROWS]) {
        expect(Number(await cellValue(sheets, id, 5))).toBe(id * ((id % 50) + 1))
      }
      const longest = await sheets.evaluate(
        () => (window as unknown as { __watch: { longest: number } }).__watch.longest,
      )
      expect(longest).toBeLessThan(15_000)
    } finally {
      await closeAndSaveVideo(launched, 'sheets-formula-column-full-load')
    }
  })
})
