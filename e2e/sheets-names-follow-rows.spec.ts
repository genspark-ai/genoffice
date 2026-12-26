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

/** 1 to 5 in A2:A6, which is called Costs. */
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
    `<workbook xmlns="${MAIN}" xmlns:r="${OFFICE}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets>` +
      '<definedNames><definedName name="Costs">Data!$A$2:$A$6</definedName></definedNames></workbook>',
  )
  zip.file(
    'xl/_rels/workbook.xml.rels',
    `<Relationships xmlns="${RELATIONS}"><Relationship Id="rId1" Type="${OFFICE}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
  )
  const rows = [1, 2, 3, 4, 5].map(
    (v) => `<row r="${v + 1}"><c r="A${v + 1}"><v>${v}</v></c></row>`,
  )
  zip.file(
    'xl/worksheets/sheet1.xml',
    `<worksheet xmlns="${MAIN}"><sheetData>${rows.join('')}</sheetData></worksheet>`,
  )
  return zip.generateAsync({ type: 'nodebuffer' })
}

interface Sheet {
  insertRowsBefore(row: number, count: number): unknown
  getRange(a1: string): { getValue(): unknown; setValue(value: unknown): unknown }
}
interface Facade {
  getActiveWorkbook(): { getActiveSheet(): Sheet } | null
}

test('sheets: SUM of a name includes a row that was inserted into it', async () => {
  const path = join(await mkdtemp(join(tmpdir(), 'genoffice-name-rows-')), 'costs.xlsx')
  await writeFile(path, await workbook())
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'sheets-names-follow-rows',
    openFile: path,
    env: { GENOFFICE_DEBUG_HOOKS: '1' },
  })
  try {
    const sheets = await waitForPageWithUrl(launched.app, '://sheets/')
    const value = (cell: string): Promise<unknown> =>
      sheets.evaluate((cell) => {
        const debug = (window as unknown as { __genofficeDebug?: { univerAPI: Facade } })
          .__genofficeDebug
        return debug?.univerAPI.getActiveWorkbook()?.getActiveSheet().getRange(cell).getValue()
      }, cell)
    const change = (step: 'type' | 'insert' | 'fill'): Promise<void> =>
      sheets.evaluate((step) => {
        const debug = (window as unknown as { __genofficeDebug: { univerAPI: Facade } })
          .__genofficeDebug
        const sheet = debug.univerAPI.getActiveWorkbook()!.getActiveSheet()
        if (step === 'type') sheet.getRange('C1').setValue({ f: '=SUM(Costs)' })
        if (step === 'insert') sheet.insertRowsBefore(3, 1)
        if (step === 'fill') sheet.getRange('A4').setValue(100)
      }, step)
    await expect.poll(() => value('A6'), { timeout: 30_000 }).toBe(5)
    await change('type')
    await expect.poll(() => value('C1'), { timeout: 15_000 }).toBe(15)
    await change('insert')
    await expect.poll(() => value('A7'), { timeout: 15_000 }).toBe(5)
    await change('fill')
    await expect.poll(() => value('C1'), { timeout: 15_000 }).toBe(115)
    await launched.app.evaluate(({ webContents }) => {
      const wc = webContents.getAllWebContents().find((w) => w.getURL().includes('://sheets/'))
      wc?.send('menu:action', 'save')
    })

    await expect(async () => {
      const zip = await JSZip.loadAsync(await readFile(path))
      const sheet = (await zip.file('xl/worksheets/sheet1.xml')?.async('string')) ?? ''
      expect(sheet).toMatch(/<c r="C1"[^>]*><f>SUM\(Costs\)<\/f><v>115<\/v><\/c>/)
    }).toPass({ timeout: 20_000 })
  } finally {
    await closeAndSaveVideo(launched, 'sheets-names-follow-rows')
  }
})
