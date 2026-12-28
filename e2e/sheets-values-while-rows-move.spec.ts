import { mkdtemp, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { test, expect } from '@playwright/test'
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
      getRange(a1: string): { getValue(): unknown }
    }
  } | null
}

test('sheets: the formulas of a sheet keep their values while a row is inserted', async () => {
  const path = join(await mkdtemp(join(tmpdir(), 'genoffice-moved-values-')), 'moved.xlsx')
  await writeFile(path, await workbook())
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'sheets-values-while-rows-move',
    openFile: path,
    env: { GENOFFICE_DEBUG_HOOKS: '1' },
  })
  try {
    const page = await waitForPageWithUrl(launched.app, '://sheets/')
    /** The different contents of B1 and C1 in the next two seconds. */
    const seen = (insert: boolean): Promise<string[]> =>
      page.evaluate(async (insert) => {
        const debug = (window as unknown as { __genofficeDebug?: { univerAPI: Facade } })
          .__genofficeDebug
        const sheet = debug?.univerAPI.getActiveWorkbook()?.getActiveSheet()
        if (insert) sheet?.insertRowsBefore(1, 1)
        const contents = new Set<string>()
        for (const start = Date.now(); Date.now() - start < 2_000;) {
          contents.add(['B1', 'C1'].map((a1) => sheet?.getRange(a1).getValue() ?? '').join(' '))
          await new Promise((resolve) => setTimeout(resolve, 10))
        }
        return [...contents]
      }, insert)
    await expect.poll(() => seen(false), { timeout: 30_000 }).toEqual(['2 3'])
    expect(await seen(true)).toEqual(['2 3'])
  } finally {
    await closeAndSaveVideo(launched, 'sheets-values-while-rows-move')
  }
})
