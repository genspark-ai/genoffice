import { test, expect } from '@playwright/test'
import { mkdtemp, readFile, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import JSZip from 'jszip'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl } from './helpers'

const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const OFFICE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const RELATIONS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml'

/** A1:A4 are the numbers 1 to 4, and B1:B4 are twice as much. */
async function workbook(): Promise<Buffer> {
  const rows = [1, 2, 3, 4].map(
    (r) =>
      `<row r="${r}"><c r="A${r}"><v>${r}</v></c><c r="B${r}"><f>A${r}*2</f><v>${r * 2}</v></c></row>`,
  )
  const parts = {
    '[Content_Types].xml':
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      `<Override PartName="/xl/workbook.xml" ContentType="${TYPE}.sheet.main+xml"/>` +
      `<Override PartName="/xl/worksheets/sheet1.xml" ContentType="${TYPE}.worksheet+xml"/></Types>`,
    '_rels/.rels': `<Relationships xmlns="${RELATIONS}"><Relationship Id="rId1" Type="${OFFICE}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    'xl/workbook.xml': `<workbook xmlns="${MAIN}" xmlns:r="${OFFICE}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    'xl/_rels/workbook.xml.rels': `<Relationships xmlns="${RELATIONS}"><Relationship Id="rId1" Type="${OFFICE}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
    'xl/worksheets/sheet1.xml': `<worksheet xmlns="${MAIN}"><sheetData>${rows.join('')}</sheetData></worksheet>`,
  }
  const zip = new JSZip()
  for (const [name, xml] of Object.entries(parts)) zip.file(name, xml)
  return zip.generateAsync({ type: 'nodebuffer' })
}

interface Range {
  activate(): unknown
  setValue(value: unknown): unknown
  setValues(values: unknown[][]): unknown
}
interface Sheet {
  getRange(a1: string): Range
  getSheet(): { getCellRaw(row: number, column: number): { f?: string; v?: unknown } | null }
  insertRowsBefore(row: number, count: number): unknown
}
interface Facade {
  getActiveWorkbook(): { getActiveSheet(): Sheet } | null
}

test('sheets: a formula cell goes on calculating after it was formatted', async () => {
  const path = join(await mkdtemp(join(tmpdir(), 'genoffice-format-e2e-')), 'numbers.xlsx')
  await writeFile(path, await workbook())
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'sheets-format-keeps-formula',
    openFile: path,
    env: { GENOFFICE_DEBUG_HOOKS: '1' },
  })
  try {
    const sheets = await waitForPageWithUrl(launched.app, '://sheets/')
    /** Runs `step`, then gives the formulas and values of B1:B4. */
    const cells = (step: 'look' | 'select' | 'type over' | 'insert' | 'numbers', at = 0) =>
      sheets.evaluate(
        ({ step, at }) => {
          const debug = (window as unknown as { __genofficeDebug?: { univerAPI: Facade } })
            .__genofficeDebug
          const sheet = debug?.univerAPI.getActiveWorkbook()?.getActiveSheet()
          if (step === 'select') sheet!.getRange(`B${at}`).activate()
          if (step === 'type over') sheet!.getRange(`B${at}`).setValue('x')
          if (step === 'insert') sheet!.insertRowsBefore(at, 1)
          if (step === 'numbers') sheet!.getRange('A1:A4').setValues([[100], [200], [300], [400]])
          return [0, 1, 2, 3].map((row) => {
            const cell = sheet?.getSheet().getCellRaw(row, 1)
            return `${cell?.f} ${cell?.v}`
          })
        },
        { step, at },
      )
    const formulas = (factor: number): string[] =>
      [1, 2, 3, 4].map((r) => `=A${r}*2 ${r * 2 * factor}`)
    const look = (): Promise<string[]> => cells('look')
    await expect.poll(look, { timeout: 60_000 }).toEqual(formulas(1))

    await cells('select', 1)
    await sheets.locator('button[aria-label="Increase Indent"]').click()
    await cells('select', 2)
    await sheets.locator('button[aria-label="Bold"]').first().click()
    await cells('select', 3)
    await cells('type over', 3)
    await sheets.keyboard.press('Control+z')
    await expect.poll(look, { timeout: 10_000 }).toEqual(formulas(1))

    // The area is loaded again after this.
    await cells('insert', 6)
    await expect.poll(look, { timeout: 10_000 }).toEqual(formulas(1))
    await cells('numbers')
    await expect.poll(look, { timeout: 10_000 }).toEqual(formulas(100))

    await launched.app.evaluate(({ webContents }) => {
      const wc = webContents.getAllWebContents().find((w) => w.getURL().includes('://sheets/'))
      wc?.send('menu:action', 'save')
    })
    await expect(async () => {
      const zip = await JSZip.loadAsync(await readFile(path))
      const xml = (await zip.file('xl/worksheets/sheet1.xml')?.async('string')) ?? ''
      const saved = [...xml.matchAll(/<f>(A\d\*2)<\/f>(?:<v>(\d+)<\/v>)?/g)]
      expect(saved.map(([, formula, value]) => `=${formula} ${value}`)).toEqual(formulas(100))
    }).toPass({ timeout: 20_000 })
  } finally {
    await closeAndSaveVideo(launched, 'sheets-format-keeps-formula')
  }
})
