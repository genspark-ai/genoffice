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

const SHEET = 'xl/worksheets/sheet1.xml'
const text = (cell: string, value: string): string =>
  `<c r="${cell}" t="inlineStr"><is><t>${value}</t></is></c>`
const ROWS = [
  `<row r="1">${text('A1', 'top')}</row>`,
  `<row r="3" ht="40" customHeight="1">${text('A3', 'third')}${text('CV3', 'far right')}</row>`,
  `<row r="500">${text('A500', 'far down')}</row>`,
  // so large that the app only loads the part it shows
  `<row r="20001">${text('CV20001', 'end')}</row>`,
]

async function workbook(): Promise<Buffer> {
  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      `<Override PartName="/xl/workbook.xml" ContentType="${TYPE}.sheet.main+xml"/>` +
      `<Override PartName="/${SHEET}" ContentType="${TYPE}.worksheet+xml"/></Types>`,
  )
  zip.file(
    '_rels/.rels',
    `<Relationships xmlns="${RELATIONS}"><Relationship Id="rId1" Type="${OFFICE}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
  )
  zip.file(
    'xl/workbook.xml',
    `<workbook xmlns="${MAIN}" xmlns:r="${OFFICE}"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>`,
  )
  zip.file(
    'xl/_rels/workbook.xml.rels',
    `<Relationships xmlns="${RELATIONS}"><Relationship Id="rId1" Type="${OFFICE}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
  )
  zip.file(SHEET, `<worksheet xmlns="${MAIN}"><sheetData>${ROWS.join('')}</sheetData></worksheet>`)
  return zip.generateAsync({ type: 'nodebuffer' })
}

interface Facade {
  undo(): Promise<boolean>
  getActiveWorkbook(): {
    getActiveSheet(): {
      deleteRows(row: number, count: number): unknown
      getRange(a1: string): { getValue(): unknown; setValue(value: string): unknown }
    }
  } | null
}

test('sheets: rows are complete again in the file after their deletion is undone', async () => {
  const path = join(await mkdtemp(join(tmpdir(), 'genoffice-undo-rows-')), 'rows.xlsx')
  await writeFile(path, await workbook())
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'sheets-undo-deleted-rows',
    openFile: path,
    env: { GENOFFICE_DEBUG_HOOKS: '1' },
  })
  try {
    const sheets = await waitForPageWithUrl(launched.app, '://sheets/')
    /** Deletes rows and undoes it, or only reads A3. */
    const third = (rows?: readonly [number, number]): Promise<unknown> =>
      sheets.evaluate(async (rows) => {
        const api = (window as unknown as { __genofficeDebug?: { univerAPI: Facade } })
          .__genofficeDebug?.univerAPI
        const sheet = api?.getActiveWorkbook()?.getActiveSheet()
        if (rows) {
          sheet!.deleteRows(...rows)
          await api!.undo()
        }
        return sheet?.getRange('A3').getValue() ?? null
      }, rows)
    await expect.poll(() => third(), { timeout: 30_000 }).toBe('third')
    for (const rows of [
      [2, 1],
      [400, 300],
    ] as const) {
      expect(await third(rows)).toBe('third')
    }
    await sheets.evaluate(() => {
      const api = (window as unknown as { __genofficeDebug: { univerAPI: Facade } })
        .__genofficeDebug.univerAPI
      api.getActiveWorkbook()!.getActiveSheet().getRange('A1').setValue('edited')
    })
    await launched.app.evaluate(({ webContents }) => {
      const wc = webContents.getAllWebContents().find((w) => w.getURL().includes('://sheets/'))
      wc?.send('menu:action', 'save')
    })

    let xml = ''
    await expect(async () => {
      const zip = await JSZip.loadAsync(await readFile(path))
      xml = (await zip.file(SHEET)?.async('string')) ?? ''
      expect(xml).not.toContain('top')
    }).toPass({ timeout: 20_000 })
    for (const row of ROWS.slice(1)) expect(xml).toContain(row)
  } finally {
    await closeAndSaveVideo(launched, 'sheets-undo-deleted-rows')
  }
})
