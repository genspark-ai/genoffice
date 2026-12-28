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

const list = (cells: string, source: string): string =>
  `<dataValidation type="list" allowBlank="1" sqref="${cells}"><formula1>${source}</formula1></dataValidation>`

const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main'
const XM = 'http://schemas.microsoft.com/office/excel/2006/main'
const BAR_ID = '{0B1F1A5C-0000-0000-0000-000000000001}'
/** A data bar as Excel writes it, in two parts. The save can move it, but not change it. */
const BAR =
  '<conditionalFormatting sqref="B2:B5"><cfRule type="dataBar" priority="2">' +
  '<dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar>' +
  `<extLst><ext xmlns:x14="${X14}" uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}"><x14:id>${BAR_ID}</x14:id></ext></extLst>` +
  '</cfRule></conditionalFormatting>'
const BAR_EXTENSION =
  `<extLst><ext xmlns:x14="${X14}" uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}"><x14:conditionalFormattings>` +
  `<x14:conditionalFormatting xmlns:xm="${XM}"><x14:cfRule type="dataBar" id="${BAR_ID}">` +
  '<x14:dataBar minLength="0" maxLength="100"><x14:cfvo type="autoMin"/><x14:cfvo type="autoMax"/></x14:dataBar>' +
  '</x14:cfRule><xm:sqref>B2:B5</xm:sqref></x14:conditionalFormatting>' +
  '</x14:conditionalFormattings></ext></extLst>'

/** Traffic lights with the values 8 and 14 of two cells as limits, which are numbers in the app. */
const LIGHTS =
  '<conditionalFormatting sqref="B2:B9"><cfRule type="iconSet" priority="1"><iconSet iconSet="3TrafficLights1">' +
  '<cfvo type="percent" val="0"/><cfvo type="num" val="$D$1"/><cfvo type="num" val="$E$1"/>' +
  '</iconSet></cfRule></conditionalFormatting>'

/** A list of tasks: late ones are red, and the entries in F2:F4 are for both sheets. */
async function workbook(): Promise<Buffer> {
  const text = (ref: string, value: string): string =>
    `<c r="${ref}" t="inlineStr"><is><t>${value}</t></is></c>`
  const rows = [1, 2, 3, 4, 5].map((r) => {
    const entry = r > 1 && r < 5 ? text(`F${r}`, ['Open', 'Doing', 'Done'][r - 2]!) : ''
    return `<row r="${r}">${text(`A${r}`, `Task ${r}`)}<c r="B${r}"><v>${r * 2}</v></c>${entry}</row>`
  })
  const sheet = (data: string, formats: string, validation: string, extension = ''): string =>
    `<worksheet xmlns="${MAIN}"><sheetData>${data}</sheetData>${formats}` +
    `<dataValidations count="1">${validation}</dataValidations>${extension}</worksheet>`
  const parts = {
    '[Content_Types].xml':
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      `<Override PartName="/xl/workbook.xml" ContentType="${TYPE}.sheet.main+xml"/>` +
      `<Override PartName="/xl/worksheets/sheet1.xml" ContentType="${TYPE}.worksheet+xml"/>` +
      `<Override PartName="/xl/worksheets/sheet2.xml" ContentType="${TYPE}.worksheet+xml"/>` +
      `<Override PartName="/xl/styles.xml" ContentType="${TYPE}.styles+xml"/></Types>`,
    '_rels/.rels': `<Relationships xmlns="${RELATIONS}"><Relationship Id="rId1" Type="${OFFICE}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    'xl/workbook.xml': `<workbook xmlns="${MAIN}" xmlns:r="${OFFICE}"><sheets><sheet name="Tasks" sheetId="1" r:id="rId1"/><sheet name="Plan" sheetId="2" r:id="rId2"/></sheets></workbook>`,
    'xl/_rels/workbook.xml.rels': `<Relationships xmlns="${RELATIONS}"><Relationship Id="rId1" Type="${OFFICE}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${OFFICE}/worksheet" Target="worksheets/sheet2.xml"/><Relationship Id="rId3" Type="${OFFICE}/styles" Target="styles.xml"/></Relationships>`,
    'xl/styles.xml':
      `<styleSheet xmlns="${MAIN}"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>` +
      '<fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders>' +
      '<cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="1"><xf/></cellXfs>' +
      '<dxfs count="1"><dxf><font><color rgb="FFFF0000"/></font></dxf></dxfs></styleSheet>',
    'xl/worksheets/sheet1.xml': sheet(
      rows.join(''),
      `<conditionalFormatting sqref="A2:C5"><cfRule type="expression" dxfId="0" priority="1"><formula>$B2&gt;5</formula></cfRule></conditionalFormatting>${BAR}`,
      list('C2:C5', '$F$2:$F$4'),
      BAR_EXTENSION,
    ),
    'xl/worksheets/sheet2.xml': sheet(
      `<row r="1">${text('A1', 'State')}<c r="D1"><v>8</v></c><c r="E1"><v>14</v></c></row>`,
      LIGHTS,
      list('A2:A9', 'Tasks!$F$2:$F$4'),
    ),
  }
  const zip = new JSZip()
  for (const [name, xml] of Object.entries(parts)) zip.file(name, xml)
  return zip.generateAsync({ type: 'nodebuffer' })
}

interface Sheet {
  insertRowsBefore(row: number, count: number): unknown
  getConditionalFormattingRules(): unknown[]
  getDataValidations(): { rule: { formula1?: string } }[]
}
interface Facade {
  getActiveWorkbook(): {
    getSheetByName(name: string): Sheet | null
    setActiveSheet(sheet: Sheet): unknown
  } | null
}

test('sheets: a row inserted into a table keeps its formats and the dropdown lists right', async () => {
  const path = join(await mkdtemp(join(tmpdir(), 'genoffice-rules-e2e-')), 'tasks.xlsx')
  await writeFile(path, await workbook())
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'sheets-rules-after-insert',
    openFile: path,
    env: { GENOFFICE_DEBUG_HOOKS: '1' },
  })
  try {
    const sheets = await waitForPageWithUrl(launched.app, '://sheets/')
    const rules = (step?: 'show Plan' | 'insert rows'): Promise<unknown[]> =>
      sheets.evaluate((step) => {
        const debug = (window as unknown as { __genofficeDebug?: { univerAPI: Facade } })
          .__genofficeDebug
        const book = debug?.univerAPI.getActiveWorkbook()
        const [tasks, plan] = ['Tasks', 'Plan'].map((name) => book?.getSheetByName(name))
        if (step === 'show Plan') book!.setActiveSheet(plan!)
        if (step === 'insert rows') {
          book!.setActiveSheet(tasks!)
          tasks!.insertRowsBefore(2, 1)
          plan!.insertRowsBefore(0, 1)
        }
        return [
          tasks?.getConditionalFormattingRules().length,
          ...[tasks, plan].map((sheet) => sheet?.getDataValidations()[0]?.rule.formula1),
        ]
      }, step)
    // The app doesn't read the rules of a sheet before the sheet is shown.
    await expect
      .poll(async () => (await rules()).slice(0, 2), { timeout: 30_000 })
      .toEqual([2, '=$F$2:$F$4'])
    await rules('show Plan')
    await expect
      .poll(() => rules(), { timeout: 30_000 })
      .toEqual([2, '=$F$2:$F$4', '=Tasks!$F$2:$F$4'])
    await rules('insert rows')
    expect(await rules()).toEqual([2, '=$F$2:$F$5', '=Tasks!$F$2:$F$5'])
    await launched.app.evaluate(({ webContents }) => {
      const wc = webContents.getAllWebContents().find((w) => w.getURL().includes('://sheets/'))
      wc?.send('menu:action', 'save')
    })

    await expect(async () => {
      const zip = await JSZip.loadAsync(await readFile(path))
      const xml = (await zip.file('xl/worksheets/sheet1.xml')?.async('string')) ?? ''
      const formats = xml.match(/<conditionalFormatting .*?<\/conditionalFormatting>/g) ?? []
      expect(formats).toHaveLength(2)
      expect(formats[0]).toContain('sqref="A2:C6"')
      expect(formats[0]).toContain('<formula>$B2&gt;5</formula>')
      expect(formats[1]).toContain('sqref="B2:B6"')
      expect(formats[1]).toContain(BAR_ID)
      expect(xml).toMatch(/<dataValidation [^>]*sqref="C2:C6"/)
      expect(xml).toContain('<formula1>$F$2:$F$5</formula1>')
      const plan = (await zip.file('xl/worksheets/sheet2.xml')?.async('string')) ?? ''
      expect(plan).toContain('Tasks!$F$2:$F$5')
      // the app's id of the workbook, which means nothing in the file
      expect(plan).not.toContain('[file-')
      expect(plan).toContain('sqref="B3:B10"')
      expect(plan.match(/<cfvo [^>]*>/g)?.join('')).toMatch(/val="8".*val="14"/)
    }).toPass({ timeout: 20_000 })
  } finally {
    await closeAndSaveVideo(launched, 'sheets-rules-after-insert')
  }
})
