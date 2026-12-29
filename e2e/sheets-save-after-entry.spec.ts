import { mkdtemp, readFile, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { test, expect, type Page } from '@playwright/test'
import JSZip from 'jszip'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl } from './helpers'

const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const OFFICE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const RELATIONS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml'

/** 1 in A1 and 2 in A2, B1 is =A1*2, and C1 is =SUM(A1:A2) */
async function workbook(): Promise<Buffer> {
  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      `<Override PartName="/xl/workbook.xml" ContentType="${TYPE}.sheet.main+xml"/>` +
      `<Override PartName="/xl/worksheets/sheet1.xml" ContentType="${TYPE}.worksheet+xml"/></Types>`,
  )
  zip.file(
    '_rels/.rels',
    `<Relationships xmlns="${RELATIONS}"><Relationship Id="rId1" Type="${OFFICE}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
  )
  zip.file(
    'xl/workbook.xml',
    `<workbook xmlns="${MAIN}" xmlns:r="${OFFICE}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>`,
  )
  zip.file(
    'xl/_rels/workbook.xml.rels',
    `<Relationships xmlns="${RELATIONS}"><Relationship Id="rId1" Type="${OFFICE}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
  )
  zip.file(
    'xl/worksheets/sheet1.xml',
    `<worksheet xmlns="${MAIN}"><sheetData>` +
      '<row r="1"><c r="A1"><v>1</v></c><c r="B1"><f>A1*2</f><v>2</v></c><c r="C1"><f>SUM(A1:A2)</f><v>3</v></c></row>' +
      '<row r="2"><c r="A2"><v>2</v></c></row></sheetData></worksheet>',
  )
  return zip.generateAsync({ type: 'nodebuffer' })
}

interface Facade {
  getActiveWorkbook(): {
    getActiveSheet(): {
      insertRowsBefore(row: number, count: number): unknown
      getRange(a1: string): { getValue(): unknown; activate(): unknown }
    }
  } | null
}

/** Opens the workbook, runs the step, saves at once, and returns the saved sheet when it has `edit`. */
async function savedAfter(step: (page: Page) => Promise<void>, edit: string): Promise<string> {
  const path = join(await mkdtemp(join(tmpdir(), 'genoffice-save-entry-')), 'entry.xlsx')
  await writeFile(path, await workbook())
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'sheets-save-after-entry',
    openFile: path,
    env: { GENOFFICE_DEBUG_HOOKS: '1' },
  })
  try {
    const page = await waitForPageWithUrl(launched.app, '://sheets/')
    const valueOfC1 = () =>
      page.evaluate(() => {
        const debug = (window as unknown as { __genofficeDebug?: { univerAPI: Facade } })
          .__genofficeDebug
        return debug?.univerAPI.getActiveWorkbook()?.getActiveSheet().getRange('C1').getValue()
      })
    await expect.poll(valueOfC1, { timeout: 30_000 }).toBe(3)
    // the first calculation of the workbook
    await page.waitForTimeout(1_500)
    await step(page)
    await launched.app.evaluate(({ webContents }) => {
      const wc = webContents.getAllWebContents().find((w) => w.getURL().includes('://sheets/'))
      wc?.send('menu:action', 'save')
    })

    let sheet = ''
    await expect(async () => {
      const zip = await JSZip.loadAsync(await readFile(path))
      sheet = (await zip.file('xl/worksheets/sheet1.xml')?.async('string')) ?? ''
      expect(sheet).toContain(edit)
    }).toPass({ timeout: 20_000 })
    return sheet
  } finally {
    await closeAndSaveVideo(launched, 'sheets-save-after-entry')
  }
}

const withSheet = (page: Page, action: 'select A1' | 'insert a row'): Promise<void> =>
  page.evaluate((action) => {
    const debug = (window as unknown as { __genofficeDebug: { univerAPI: Facade } })
      .__genofficeDebug
    const sheet = debug.univerAPI.getActiveWorkbook()!.getActiveSheet()
    if (action === 'select A1') sheet.getRange('A1').activate()
    else sheet.insertRowsBefore(1, 1)
  }, action)

test('sheets: a save right after an entry has the new results of the formulas', async () => {
  const sheet = await savedAfter(async (page) => {
    await withSheet(page, 'select A1')
    await page.waitForTimeout(300)
    await page.keyboard.type('500', { delay: 50 })
  }, '<v>500</v>')
  expect(sheet).toContain('<f>A1*2</f><v>1000</v>')
  expect(sheet).toContain('<f>SUM(A1:A2)</f><v>502</v>')
})

test('sheets: a save right after a row is inserted keeps the results of the formulas', async () => {
  const sheet = await savedAfter((page) => withSheet(page, 'insert a row'), 'SUM(A1:A3)')
  expect(sheet).toContain('<f>A1*2</f><v>2</v>')
  expect(sheet).toContain('<f>SUM(A1:A3)</f><v>3</v>')
})
