import { mkdtemp, readFile, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { test, expect } from '@playwright/test'
import JSZip from 'jszip'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl } from './helpers'

const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const OFFICE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const RELATIONS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml'
const SHEETS = ['Total', 'JAN', 'FEB']

/**
 * B has units. C multiplies them by the name YTD2024, and D sums up the cells of all
 * sheets from JAN to FEB. Both are filled down, as one shared formula each.
 */
async function workbook(): Promise<Buffer> {
  const zip = new JSZip()
  const parts = SHEETS.map((_, i) => `sheet${i + 1}.xml`)
  const overrides = parts.map(
    (part) => `<Override PartName="/xl/worksheets/${part}" ContentType="${TYPE}.worksheet+xml"/>`,
  )
  zip.file(
    '[Content_Types].xml',
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      `<Override PartName="/xl/workbook.xml" ContentType="${TYPE}.sheet.main+xml"/>${overrides.join('')}</Types>`,
  )
  zip.file(
    '_rels/.rels',
    `<Relationships xmlns="${RELATIONS}"><Relationship Id="rId1" Type="${OFFICE}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
  )
  const sheets = SHEETS.map(
    (name, i) => `<sheet name="${name}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`,
  )
  zip.file(
    'xl/workbook.xml',
    `<workbook xmlns="${MAIN}" xmlns:r="${OFFICE}"><sheets>${sheets.join('')}</sheets>` +
      '<definedNames><definedName name="YTD2024">JAN!$A$1</definedName></definedNames></workbook>',
  )
  const relations = parts.map(
    (part, i) =>
      `<Relationship Id="rId${i + 1}" Type="${OFFICE}/worksheet" Target="worksheets/${part}"/>`,
  )
  zip.file(
    'xl/_rels/workbook.xml.rels',
    `<Relationships xmlns="${RELATIONS}">${relations.join('')}</Relationships>`,
  )
  const filled = (column: string, row: number, id: number, formula: string, value: number) => {
    const master = `<f t="shared" ref="${column}2:${column}5" si="${id}">${formula}</f>`
    return `<c r="${column}${row}">${row === 2 ? master : `<f t="shared" si="${id}"/>`}<v>${value}</v></c>`
  }
  const rows = [2, 3, 4, 5]
  const total = rows.map(
    (row) =>
      `<row r="${row}"><c r="B${row}"><v>${row}</v></c>${filled('C', row, 0, 'B2*YTD2024', row * 10)}` +
      `${filled('D', row, 1, 'SUM(JAN:FEB!B2)', row * 300)}</row>`,
  )
  const month = (factor: number) => [
    '<row r="1"><c r="A1"><v>10</v></c></row>',
    ...rows.map((row) => `<row r="${row}"><c r="B${row}"><v>${row * factor}</v></c></row>`),
  ]
  for (const [i, data] of [total, month(100), month(200)].entries()) {
    zip.file(
      `xl/worksheets/${parts[i]}`,
      `<worksheet xmlns="${MAIN}"><sheetData>${data.join('')}</sheetData></worksheet>`,
    )
  }
  return zip.generateAsync({ type: 'nodebuffer' })
}

interface Facade {
  getActiveWorkbook(): {
    getActiveSheet(): {
      insertRowsBefore(row: number, count: number): unknown
      getRange(a1: string): { getValues(): unknown[][] }
    }
  } | null
}

test('sheets: names like YTD2024 and sums over sheets survive an inserted row', async () => {
  const path = join(await mkdtemp(join(tmpdir(), 'genoffice-names-')), 'budget.xlsx')
  await writeFile(path, await workbook())
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'sheets-names-like-cells',
    openFile: path,
    env: { GENOFFICE_DEBUG_HOOKS: '1' },
  })
  try {
    const sheets = await waitForPageWithUrl(launched.app, '://sheets/')
    const values = (insertAt?: number): Promise<unknown> =>
      sheets.evaluate((insertAt) => {
        const debug = (window as unknown as { __genofficeDebug?: { univerAPI: Facade } })
          .__genofficeDebug
        const sheet = debug?.univerAPI.getActiveWorkbook()?.getActiveSheet()
        if (insertAt !== undefined) sheet!.insertRowsBefore(insertAt, 1)
        return sheet?.getRange('C2:D6').getValues()
      }, insertAt)
    const item = (row: number) => [row * 10, row * 300]
    const blank = [null, null]
    await expect
      .poll(() => values(), { timeout: 30_000 })
      .toEqual([item(2), item(3), item(4), item(5), blank])
    await values(3) // before row 4
    await expect
      .poll(() => values(), { timeout: 15_000 })
      .toEqual([item(2), item(3), blank, item(4), item(5)])
    await launched.app.evaluate(({ webContents }) => {
      const wc = webContents.getAllWebContents().find((w) => w.getURL().includes('://sheets/'))
      wc?.send('menu:action', 'save')
    })

    await expect(async () => {
      const zip = await JSZip.loadAsync(await readFile(path))
      const sheet = (await zip.file('xl/worksheets/sheet1.xml')?.async('string')) ?? ''
      const formula = (cell: string) => new RegExp(`r="${cell}"><f>(.*?)</f>`).exec(sheet)?.[1]
      expect(['C5', 'C6', 'D5', 'D6'].map(formula)).toEqual([
        'B5*YTD2024',
        'B6*YTD2024',
        'SUM(JAN:FEB!B4)',
        'SUM(JAN:FEB!B5)',
      ])
    }).toPass({ timeout: 20_000 })
  } finally {
    await closeAndSaveVideo(launched, 'sheets-names-like-cells')
  }
})
