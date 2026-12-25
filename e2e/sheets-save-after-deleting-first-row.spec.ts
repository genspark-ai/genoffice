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

/** Tasks with their days late in B. More than 5 days are red, and "First" is the name of A2. */
async function workbook(): Promise<Buffer> {
  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      `<Override PartName="/xl/workbook.xml" ContentType="${TYPE}.sheet.main+xml"/>` +
      `<Override PartName="/xl/worksheets/sheet1.xml" ContentType="${TYPE}.worksheet+xml"/>` +
      `<Override PartName="/xl/styles.xml" ContentType="${TYPE}.styles+xml"/></Types>`,
  )
  zip.file(
    '_rels/.rels',
    `<Relationships xmlns="${RELATIONS}"><Relationship Id="rId1" Type="${OFFICE}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
  )
  zip.file(
    'xl/workbook.xml',
    `<workbook xmlns="${MAIN}" xmlns:r="${OFFICE}"><sheets><sheet name="Tasks" sheetId="1" r:id="rId1"/></sheets>` +
      '<definedNames><definedName name="First">Tasks!$A$2</definedName></definedNames></workbook>',
  )
  zip.file(
    'xl/_rels/workbook.xml.rels',
    `<Relationships xmlns="${RELATIONS}"><Relationship Id="rId1" Type="${OFFICE}/worksheet" Target="worksheets/sheet1.xml"/>` +
      `<Relationship Id="rId2" Type="${OFFICE}/styles" Target="styles.xml"/></Relationships>`,
  )
  zip.file(
    'xl/styles.xml',
    `<styleSheet xmlns="${MAIN}"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>` +
      '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
      '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
      '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>' +
      '<dxfs count="1"><dxf><fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf></dxfs></styleSheet>',
  )
  const rows = [1, 2, 3, 4, 5, 6].map(
    (row) =>
      `<row r="${row}"><c r="A${row}"><v>${row}</v></c><c r="B${row}"><v>${row * 2}</v></c></row>`,
  )
  zip.file(
    'xl/worksheets/sheet1.xml',
    `<worksheet xmlns="${MAIN}"><sheetData>${rows.join('')}</sheetData>` +
      '<conditionalFormatting sqref="A2:B6"><cfRule type="expression" dxfId="0" priority="1">' +
      '<formula>$B2&gt;5</formula></cfRule></conditionalFormatting></worksheet>',
  )
  return zip.generateAsync({ type: 'nodebuffer' })
}

interface Sheet {
  deleteRows(row: number, count: number): unknown
  getRange(a1: string): { getValue(): unknown }
  getConditionalFormattingRules(): unknown[]
}
interface Facade {
  getActiveWorkbook(): { getActiveSheet(): Sheet } | null
}

test('sheets: a table with a colour rule is saved after its first row was deleted', async () => {
  const path = join(await mkdtemp(join(tmpdir(), 'genoffice-first-row-')), 'tasks.xlsx')
  await writeFile(path, await workbook())
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'sheets-save-after-deleting-first-row',
    openFile: path,
    env: { GENOFFICE_DEBUG_HOOKS: '1' },
  })
  try {
    const sheets = await waitForPageWithUrl(launched.app, '://sheets/')
    const state = (deleteFirst = false): Promise<unknown> =>
      sheets.evaluate((deleteFirst) => {
        const debug = (window as unknown as { __genofficeDebug?: { univerAPI: Facade } })
          .__genofficeDebug
        const sheet = debug?.univerAPI.getActiveWorkbook()?.getActiveSheet()
        if (deleteFirst) sheet!.deleteRows(1, 1)
        return [sheet?.getRange('A2').getValue(), sheet?.getConditionalFormattingRules().length]
      }, deleteFirst)
    await expect.poll(() => state(), { timeout: 30_000 }).toEqual([2, 1])
    expect(await state(true)).toEqual([3, 1])
    await launched.app.evaluate(({ webContents }) => {
      const wc = webContents.getAllWebContents().find((w) => w.getURL().includes('://sheets/'))
      wc?.send('menu:action', 'save')
    })

    await expect(async () => {
      const zip = await JSZip.loadAsync(await readFile(path))
      const sheet = (await zip.file('xl/worksheets/sheet1.xml')?.async('string')) ?? ''
      expect(sheet.match(/<row /g)).toHaveLength(5)
      expect(sheet).toContain('sqref="A2:B5"')
      expect(sheet).toContain('<formula>$B2&gt;5</formula>')
      expect(await zip.file('xl/workbook.xml')?.async('string')).toMatch(
        /<definedName name="First"[^>]*>[^<]*#REF!<\/definedName>/,
      )
    }).toPass({ timeout: 20_000 })
  } finally {
    await closeAndSaveVideo(launched, 'sheets-save-after-deleting-first-row')
  }
})
