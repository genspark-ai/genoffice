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

const relations = (...targets: [string, string][]): string =>
  `<Relationships xmlns="${RELATIONS}">${targets
    .map(([type, target], i) => {
      return `<Relationship Id="rId${i + 1}" Type="${OFFICE}/${type}" Target="${target}"/>`
    })
    .join('')}</Relationships>`

/** Everything here reaches down to the last row, as Excel writes it for a whole column. */
async function workbook(): Promise<Buffer> {
  const rows = [1, 2, 3, 4, 5].map((r) => {
    const shared = r === 2 ? '<f t="shared" ref="B2:B5" si="0">COUNTIF(A$2:A$1048576,A2)</f>' : ''
    const count = r === 1 ? '' : `<c r="B${r}">${shared || '<f t="shared" si="0"/>'}<v>1</v></c>`
    const sum = r === 1 ? '<c r="D1"><f>SUM(A2:A1048576)</f><v>14</v></c>' : ''
    return `<row r="${r}"><c r="A${r}"><v>${r}</v></c>${count}${sum}</row>`
  })
  const parts = {
    '[Content_Types].xml':
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      `<Override PartName="/xl/workbook.xml" ContentType="${TYPE}.sheet.main+xml"/>` +
      `<Override PartName="/xl/worksheets/sheet1.xml" ContentType="${TYPE}.worksheet+xml"/>` +
      `<Override PartName="/xl/worksheets/sheet2.xml" ContentType="${TYPE}.worksheet+xml"/>` +
      `<Override PartName="/xl/styles.xml" ContentType="${TYPE}.styles+xml"/></Types>`,
    '_rels/.rels': relations(['officeDocument', 'xl/workbook.xml']),
    'xl/workbook.xml':
      `<workbook xmlns="${MAIN}" xmlns:r="${OFFICE}"><sheets>` +
      '<sheet name="Data" sheetId="1" r:id="rId1"/><sheet name="Sums" sheetId="2" r:id="rId2"/></sheets>' +
      '<definedNames><definedName name="_xlnm.Print_Area" localSheetId="0">Data!$A$1:$C$1048576</definedName>' +
      '<definedName name="Values">Data!$A$2:$A$1048576</definedName></definedNames></workbook>',
    'xl/_rels/workbook.xml.rels': relations(
      ['worksheet', 'worksheets/sheet1.xml'],
      ['worksheet', 'worksheets/sheet2.xml'],
      ['styles', 'styles.xml'],
    ),
    'xl/styles.xml':
      `<styleSheet xmlns="${MAIN}"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>` +
      '<fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders>' +
      '<cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="1"><xf/></cellXfs></styleSheet>',
    'xl/worksheets/sheet1.xml':
      `<worksheet xmlns="${MAIN}"><sheetData>${rows.join('')}</sheetData><autoFilter ref="A1:C1048576"/>` +
      '<dataValidations count="1"><dataValidation type="list" sqref="C2:C1048576">' +
      '<formula1>$A$2:$A$1048576</formula1></dataValidation></dataValidations></worksheet>',
    'xl/worksheets/sheet2.xml': `<worksheet xmlns="${MAIN}"><sheetData><row r="1"><c r="A1"><f>SUM(Data!A2:A1048576)</f><v>14</v></c></row></sheetData></worksheet>`,
  }
  const zip = new JSZip()
  for (const [name, xml] of Object.entries(parts)) zip.file(name, xml)
  return zip.generateAsync({ type: 'nodebuffer' })
}

interface Facade {
  getActiveWorkbook(): {
    getActiveSheet(): {
      insertRows(row: number, count: number): unknown
      getRange(a1: string): { getFormula(): string }
      getDataValidations(): unknown[]
    } | null
  } | null
}

test('sheets: rows inserted above ranges for a whole column leave a workbook that Excel can open', async () => {
  const path = join(await mkdtemp(join(tmpdir(), 'genoffice-sheet-end-e2e-')), 'columns.xlsx')
  await writeFile(path, await workbook())
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'sheets-insert-at-sheet-end',
    openFile: path,
    env: { GENOFFICE_DEBUG_HOOKS: '1' },
  })
  try {
    const sheets = await waitForPageWithUrl(launched.app, '://sheets/')
    const onSheet = (insert: boolean): Promise<unknown> =>
      sheets.evaluate((insertRows) => {
        const debug = (window as unknown as { __genofficeDebug?: { univerAPI: Facade } })
          .__genofficeDebug
        const sheet = debug?.univerAPI.getActiveWorkbook()?.getActiveSheet()
        if (insertRows) {
          sheet?.insertRows(1, 1)
          sheet?.insertRows(1, 1)
        }
        return [sheet?.getRange('D1').getFormula(), sheet?.getDataValidations().length]
      }, insert)
    await expect.poll(() => onSheet(false), { timeout: 30_000 }).toEqual(['=SUM(A2:A1048576)', 1])
    await onSheet(true)
    await launched.app.evaluate(({ webContents }) => {
      const wc = webContents.getAllWebContents().find((w) => w.getURL().includes('://sheets/'))
      wc?.send('menu:action', 'save')
    })

    await expect(async () => {
      const zip = await JSZip.loadAsync(await readFile(path))
      const xml = async (name: string): Promise<string> =>
        (await zip.file(`xl/${name}.xml`)?.async('string')) ?? ''
      const data = await xml('worksheets/sheet1')
      expect(data).toContain('SUM(A4:A1048576)')
      expect(data).toContain('COUNTIF(A$4:A$1048576,A4)')
      expect(data).toContain('<autoFilter ref="A1:C1048576"')
      expect(data).toMatch(/<dataValidation [^>]*sqref="C[2-4]:C1048576"/)
      expect(await xml('worksheets/sheet2')).toContain('SUM(Data!A4:A1048576)')
      const names = await xml('workbook')
      expect(names).toContain('Data!$A$1:$C$1048576')
      expect(names).toContain('Data!$A$4:$A$1048576')
      expect(data + names).not.toMatch(/104857[78]/)
    }).toPass({ timeout: 20_000 })
  } finally {
    await closeAndSaveVideo(launched, 'sheets-insert-at-sheet-end')
  }
})
