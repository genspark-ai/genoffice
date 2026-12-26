import { test, expect, type Page } from '@playwright/test'
import { mkdtemp, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import JSZip from 'jszip'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

process.env.GENOFFICE_DEBUG_HOOKS = '1'

const ROWS = 27
const COLUMNS = 45
const LONG_COLUMN = 4
const LINES = 320

function columnName(index: number): string {
  let name = ''
  for (let n = index + 1; n > 0; n = Math.floor((n - 1) / 26)) {
    name = String.fromCharCode(65 + ((n - 1) % 26)) + name
  }
  return name
}

function longText(row: number): string {
  return Array.from({ length: LINES }, (_, line) =>
    `row ${row} line ${line} `.padEnd(96, 'quarterly revenue forecast '),
  ).join('\n')
}

const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const DOC_RELS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

/** genoffice#2873: E2:E27 hold ~31,000 characters in ~320 lines each, wrapped, in one-line rows. */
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
      '<sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>',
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
      '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>' +
      '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
      '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
      '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
      '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf></cellXfs>' +
      '</styleSheet>',
  )
  const rows: string[] = []
  for (let row = 1; row <= ROWS; row += 1) {
    const cells: string[] = []
    for (let column = 0; column < COLUMNS; column += 1) {
      const ref = `${columnName(column)}${row}`
      const long = row > 1 && column === LONG_COLUMN
      const text = long
        ? longText(row)
        : row === 1
          ? `Header ${column + 1}`
          : `r${row}c${column + 1}`
      cells.push(
        `<c r="${ref}"${long ? ' s="1"' : ''} t="inlineStr"><is><t xml:space="preserve">${text}</t></is></c>`,
      )
    }
    rows.push(`<row r="${row}" ht="15" customHeight="1">${cells.join('')}</row>`)
  }
  zip.file(
    'xl/worksheets/sheet1.xml',
    `${XML}<worksheet xmlns="${MAIN}"><dimension ref="A1:${columnName(COLUMNS - 1)}${ROWS}"/>` +
      `<sheetData>${rows.join('')}</sheetData></worksheet>`,
  )
  await writeFile(path, await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }))
}

interface CellProbe {
  stored: string
  laidOut: string
}

/** The text the cell stores and the text its render cache laid out. */
function probe(page: Page, row: number, column: number): Promise<CellProbe> {
  return page.evaluate(
    ([r, c]) => {
      const sheet = (window as any).__genofficeDebug.univerAPI.getActiveWorkbook().getActiveSheet()
      const cached = sheet.getSkeleton().stylesCache.fontMatrix.getValue(r, c)
      return {
        stored: sheet.getRange(r, c).getCellData()?.p?.body?.dataStream ?? '',
        laidOut:
          cached?.documentSkeleton?.getViewModel().getDataModel().getBody()?.dataStream ?? '',
      }
    },
    [row, column] as const,
  )
}

test.describe('sheets: very long wrapped multi-line cells (genoffice#2873)', () => {
  test('open, scroll and edit without laying out the lines that are clipped away', async () => {
    test.setTimeout(240_000)
    const scratch = await mkdtemp(join(tmpdir(), 'genoffice-long-cells-'))
    const fixture = join(scratch, 'long-cells.xlsx')
    await writeFixture(fixture)
    const launched = await launchShell({
      onboardingSeen: true,
      videoDir: 'sheets-long-multiline-cells',
      openFile: fixture,
    })
    try {
      const sheets = await waitForPageWithUrl(launched.app, '://sheets/')
      await sheets.waitForFunction(
        () => {
          const api = (window as any).__genofficeDebug?.univerAPI
          const sheet = api?.getActiveWorkbook()?.getActiveSheet()
          return sheet?.getSheetName() === 'Data' && Boolean(sheet.getRange(1, 0).getValue())
        },
        null,
        { timeout: 60_000 },
      )
      const full = `${longText(2).replace(/\n/g, '\r')}\r\n`
      await expect
        .poll(async () => (await probe(sheets, 1, LONG_COLUMN)).laidOut.length, { timeout: 30_000 })
        .toBeGreaterThan(0)
      const oneLine = await probe(sheets, 1, LONG_COLUMN)
      expect(oneLine.stored).toBe(full)
      expect(oneLine.laidOut.length).toBeLessThan(2_000)
      expect(full.startsWith(oneLine.laidOut.slice(0, -2))).toBe(true)

      // Column E leaves and re-enters the viewport; before the fix every
      // re-entry froze the grid for longer than this whole bound.
      await sheets.evaluate(() => {
        const w = window as unknown as { __frames: number[] }
        w.__frames = []
        const tick = (): void => {
          w.__frames.push(performance.now())
          requestAnimationFrame(tick)
        }
        requestAnimationFrame(tick)
      })
      await sheets.mouse.move(800, 400)
      for (let cycle = 0; cycle < 3; cycle += 1) {
        for (const delta of [120, -120]) {
          for (let step = 0; step < 12; step += 1) {
            await sheets.mouse.wheel(delta, 0)
            await sheets.waitForTimeout(40)
          }
          await sheets.waitForTimeout(200)
        }
      }
      const worstGap = await sheets.evaluate(() => {
        const frames = (window as unknown as { __frames: number[] }).__frames
        let worst = 0
        for (let i = 1; i < frames.length; i += 1)
          worst = Math.max(worst, frames[i] - frames[i - 1])
        return worst
      })
      expect(worstGap).toBeLessThan(2_500)

      // A taller row shows more lines, so more of the text is laid out.
      await sheets.evaluate(async () => {
        const api = (window as any).__genofficeDebug.univerAPI
        await api.executeCommand('sheet.command.set-row-height', {
          ranges: [{ startRow: 1, endRow: 1, startColumn: 0, endColumn: 44 }],
          value: 400,
        })
      })
      await expect
        .poll(async () => (await probe(sheets, 1, LONG_COLUMN)).laidOut.length, { timeout: 30_000 })
        .toBeGreaterThan(oneLine.laidOut.length)
      const tall = await probe(sheets, 1, LONG_COLUMN)
      expect(tall.laidOut.length).toBeLessThan(full.length)
      expect(full.startsWith(tall.laidOut.slice(0, -2))).toBe(true)

      // The editor works on the whole text: a character typed at its end lands after the last line.
      await sheets.evaluate(() => {
        const api = (window as any).__genofficeDebug.univerAPI
        api.getActiveWorkbook().getActiveSheet().getRange(2, 4).activate()
      })
      await sheets.keyboard.press('F2')
      await sheets.waitForTimeout(1_000)
      await sheets.keyboard.type('!')
      await sheets.keyboard.press('Enter')
      const expected = `${longText(3).replace(/\n/g, '\r')}!\r\n`
      await expect
        .poll(async () => (await probe(sheets, 2, LONG_COLUMN)).stored.length, { timeout: 30_000 })
        .toBe(expected.length)
      expect((await probe(sheets, 2, LONG_COLUMN)).stored).toBe(expected)
    } finally {
      await closeAndSaveVideo(launched, 'sheets-long-multiline-cells')
    }
  })
})
