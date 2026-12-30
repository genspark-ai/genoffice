import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'

import { applyCellEditsToXlsx } from '@genoffice/xlsx-gateway/gateway/xlsx-gateway'
import {
  applyActiveTab,
  applyPageSetupState,
  PageSetupError,
} from '@genoffice/xlsx-gateway/gateway/xlsx-page-setup'

const sheet = (views: string): string => `<worksheet>${views}<sheetData/></worksheet>`
const VIEW = '<sheetViews><sheetView workbookViewId="0"/></sheetViews>'
const left = (xml: string, state: Omit<Parameters<typeof applyPageSetupState>[1], 'sheetName'>) =>
  applyPageSetupState(xml, { sheetName: 'S', ...state })

describe('where a sheet was left, written into its sheetView', () => {
  it('writes the top-left cell, the selection and the open tab on a plain sheet', () => {
    expect(
      left(sheet(VIEW), {
        topLeftCell: 'C41',
        selection: { activeCell: 'F46', sqref: 'F46:G48' },
        tabSelected: true,
      }),
    ).toBe(
      sheet(
        '<sheetViews><sheetView topLeftCell="C41" tabSelected="1" workbookViewId="0">' +
          '<selection activeCell="F46" sqref="F46:G48"/></sheetView></sheetViews>',
      ),
    )
  })

  it('creates the sheetViews section a bare worksheet lacks', () => {
    expect(left('<worksheet><cols/><sheetData/></worksheet>', { topLeftCell: 'A9' })).toBe(
      '<worksheet><sheetViews><sheetView topLeftCell="A9" workbookViewId="0"/></sheetViews>' +
        '<cols/><sheetData/></worksheet>',
    )
  })

  it('goes back to the defaults without leaving attributes behind', () => {
    const scrolled = sheet(
      '<sheetViews><sheetView tabSelected="1" topLeftCell="C41" workbookViewId="0">' +
        '<selection activeCell="F46" sqref="F46"/></sheetView></sheetViews>',
    )
    expect(
      left(scrolled, {
        topLeftCell: 'A1',
        selection: { activeCell: 'A1', sqref: 'A1' },
        tabSelected: false,
      }),
    ).toBe(sheet(VIEW))
  })

  it('leaves a sheet alone when the state says nothing about its view', () => {
    const scrolled = sheet(
      '<sheetViews><sheetView topLeftCell="C41" workbookViewId="0">' +
        '<selection activeCell="F46" sqref="F46"/></sheetView></sheetViews>',
    )
    expect(left(scrolled, { zoomScale: 100 })).toBe(scrolled)
  })

  it('keeps the frozen pane: the scroll goes to the pane, the selection to the pane of its cell', () => {
    const frozen = sheet(
      '<sheetViews><sheetView workbookViewId="0">' +
        '<pane xSplit="1" ySplit="2" topLeftCell="B3" activePane="bottomRight" state="frozen"/>' +
        '<selection pane="topRight" activeCell="B1" sqref="B1"/>' +
        '<selection pane="bottomLeft" activeCell="A3" sqref="A3"/>' +
        '<selection pane="bottomRight" activeCell="B3" sqref="B3"/>' +
        '</sheetView></sheetViews>',
    )
    const moved = left(frozen, {
      topLeftCell: 'D30',
      selection: { activeCell: 'E35', sqref: 'E35:F36' },
    })
    expect(moved).toContain(
      '<pane xSplit="1" ySplit="2" topLeftCell="D30" activePane="bottomRight" state="frozen"/>' +
        '<selection pane="bottomRight" activeCell="E35" sqref="E35:F36"/>',
    )
    expect(moved).toContain('<selection pane="topRight" activeCell="B1" sqref="B1"/>')
    expect(moved).not.toContain('sqref="B3"')
    expect(moved).not.toMatch(/<sheetView[^>]*topLeftCell/)

    // a cell in the frozen rows is selected in the pane above
    const above = left(frozen, { selection: { activeCell: 'C1', sqref: 'C1' } })
    expect(above).toContain('activePane="topRight"')
    expect(above).toContain('<selection pane="topRight" activeCell="C1" sqref="C1"/>')
    expect(above).not.toContain('sqref="B1"')
    expect(above).toContain('<selection pane="bottomRight" activeCell="B3" sqref="B3"/>')
  })

  it('never scrolls a frozen pane into its own frozen rows or columns', () => {
    const frozen = sheet(
      '<sheetViews><sheetView workbookViewId="0">' +
        '<pane ySplit="3" topLeftCell="A4" activePane="bottomLeft" state="frozen"/>' +
        '</sheetView></sheetViews>',
    )
    expect(left(frozen, { topLeftCell: 'B2' })).toContain('topLeftCell="B4"')
  })

  it('writes the position after a pane frozen by the same save', () => {
    const moved = left(sheet(VIEW), {
      frozenRows: 1,
      frozenColumns: 0,
      topLeftCell: 'A40',
      selection: { activeCell: 'F46', sqref: 'F46' },
    })
    expect(moved).toContain(
      '<pane ySplit="1" topLeftCell="A40" activePane="bottomLeft" state="frozen"/>' +
        '<selection pane="bottomLeft" activeCell="F46" sqref="F46"/>',
    )
  })

  it('gives a split that is not frozen only the selection of its active pane', () => {
    const split = sheet(
      '<sheetViews><sheetView topLeftCell="B7" workbookViewId="0">' +
        '<pane ySplit="2000" topLeftCell="A40" activePane="bottomLeft" state="split"/>' +
        '<selection activeCell="B8" sqref="B8"/>' +
        '<selection pane="bottomLeft" activeCell="C44" sqref="C44"/>' +
        '</sheetView></sheetViews>',
    )
    const moved = left(split, {
      topLeftCell: 'A90',
      selection: { activeCell: 'D50', sqref: 'D50' },
    })
    expect(moved).toContain('<sheetView topLeftCell="B7" workbookViewId="0">')
    expect(moved).toContain(
      '<pane ySplit="2000" topLeftCell="A40" activePane="bottomLeft" state="split"/>' +
        '<selection pane="bottomLeft" activeCell="D50" sqref="D50"/>' +
        '<selection activeCell="B8" sqref="B8"/>',
    )
  })

  it('touches the first sheetView only and keeps what else it holds', () => {
    const two = sheet(
      '<sheetViews><sheetView workbookViewId="0"><pivotSelection pane="topLeft"/></sheetView>' +
        '<sheetView workbookViewId="1"><selection activeCell="Z9" sqref="Z9"/></sheetView></sheetViews>',
    )
    expect(left(two, { selection: { activeCell: 'B2', sqref: 'B2 D4:E5' } })).toBe(
      sheet(
        '<sheetViews><sheetView workbookViewId="0"><selection activeCell="B2" sqref="B2 D4:E5"/>' +
          '<pivotSelection pane="topLeft"/></sheetView>' +
          '<sheetView workbookViewId="1"><selection activeCell="Z9" sqref="Z9"/></sheetView></sheetViews>',
      ),
    )
  })

  it('refuses references that are not cells', () => {
    expect(() => left(sheet(VIEW), { topLeftCell: 'A0' })).toThrow(PageSetupError)
    expect(() => left(sheet(VIEW), { selection: { activeCell: 'A1', sqref: 'A1" x="' } })).toThrow(
      PageSetupError,
    )
  })
})

describe('applyActiveTab', () => {
  const book = (views: string, sheets: string): string =>
    `<workbook>${views}<sheets>${sheets}</sheets></workbook>`
  const SHEETS =
    '<sheet name="One" sheetId="1" r:id="rId1"/>' +
    '<sheet name="Two" sheetId="2" state="hidden" r:id="rId2"/>' +
    '<sheet name="Three &amp; four" sheetId="3" r:id="rId3"/>'

  it('sets the index of the sheet among all sheets, hidden ones included', () => {
    expect(
      applyActiveTab(
        book('<bookViews><workbookView xWindow="0" activeTab="1"/></bookViews>', SHEETS),
        'Three & four',
      ),
    ).toBe(book('<bookViews><workbookView xWindow="0" activeTab="2"/></bookViews>', SHEETS))
  })

  it('adds the workbook view a file lacks, and drops the attribute for the first tab', () => {
    expect(applyActiveTab(book('', SHEETS), 'Three & four')).toBe(
      book('<bookViews><workbookView activeTab="2"/></bookViews>', SHEETS),
    )
    expect(
      applyActiveTab(book('<bookViews><workbookView activeTab="2"/></bookViews>', SHEETS), 'One'),
    ).toBe(book('<bookViews><workbookView/></bookViews>', SHEETS))
    expect(applyActiveTab(book('', SHEETS), 'One')).toBe(book('', SHEETS))
  })

  it('never opens the workbook on a hidden or an unknown sheet', () => {
    const before = book('<bookViews><workbookView activeTab="0"/></bookViews>', SHEETS)
    expect(applyActiveTab(before, 'Two')).toBe(before)
    expect(applyActiveTab(before, 'Gone')).toBe(before)
  })
})

describe('a save that only says where sheets were left', () => {
  const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
  const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  const worksheet = (views: string): string =>
    `<worksheet xmlns="${MAIN}">${views}<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>`

  async function workbookWithChartSheet(): Promise<Buffer> {
    const zip = new JSZip()
    zip.file(
      '[Content_Types].xml',
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
        '<Default Extension="xml" ContentType="application/xml"/>' +
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
        '<Override PartName="/xl/chartsheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml"/>' +
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
        '<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
        '</Types>',
    )
    zip.file(
      '_rels/.rels',
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        `<Relationship Id="rId1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    )
    zip.file(
      'xl/workbook.xml',
      `<workbook xmlns="${MAIN}" xmlns:r="${REL}"><bookViews><workbookView/></bookViews><sheets>` +
        '<sheet name="Chart" sheetId="1" r:id="rId1"/><sheet name="Data" sheetId="2" r:id="rId2"/>' +
        '<sheet name="Notes" sheetId="3" r:id="rId3"/></sheets></workbook>',
    )
    zip.file(
      'xl/_rels/workbook.xml.rels',
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        `<Relationship Id="rId1" Type="${REL}/chartsheet" Target="chartsheets/sheet1.xml"/>` +
        `<Relationship Id="rId2" Type="${REL}/worksheet" Target="worksheets/sheet1.xml"/>` +
        `<Relationship Id="rId3" Type="${REL}/worksheet" Target="worksheets/sheet2.xml"/></Relationships>`,
    )
    zip.file(
      'xl/chartsheets/sheet1.xml',
      `<chartsheet xmlns="${MAIN}"><sheetViews><sheetView tabSelected="1" workbookViewId="0"/></sheetViews></chartsheet>`,
    )
    zip.file('xl/worksheets/sheet1.xml', worksheet(''))
    zip.file('xl/worksheets/sheet2.xml', worksheet(''))
    return zip.generateAsync({ type: 'nodebuffer' })
  }

  const read = async (saved: Buffer, name: string): Promise<string> =>
    (await (await JSZip.loadAsync(saved)).file(name)?.async('string')) ?? ''
  const save = (source: Buffer, states: Parameters<typeof applyCellEditsToXlsx>[11]) =>
    applyCellEditsToXlsx(source, [], [], [], undefined, [], [], [], [], [], null, states)

  it('takes the open tab off a chart sheet, which has no cells, and puts it on a worksheet', async () => {
    const saved = await save(await workbookWithChartSheet(), [
      { sheetName: 'Chart', tabSelected: false, topLeftCell: 'A9' },
      {
        sheetName: 'Notes',
        tabSelected: true,
        topLeftCell: 'A9',
        selection: { activeCell: 'B12', sqref: 'B12' },
      },
    ])
    expect(await read(saved.buffer, 'xl/chartsheets/sheet1.xml')).toContain(
      '<sheetViews><sheetView workbookViewId="0"/></sheetViews>',
    )
    expect(await read(saved.buffer, 'xl/worksheets/sheet2.xml')).toContain(
      '<sheetView topLeftCell="A9" tabSelected="1" workbookViewId="0">' +
        '<selection activeCell="B12" sqref="B12"/></sheetView>',
    )
    expect(await read(saved.buffer, 'xl/workbook.xml')).toContain('<workbookView activeTab="2"/>')
    expect([...saved.touchedEntries].sort()).toEqual(
      expect.arrayContaining(['xl/chartsheets/sheet1.xml', 'xl/worksheets/sheet2.xml']),
    )
    expect(saved.touchedEntries).not.toContain('xl/worksheets/sheet1.xml')
  })

  it('still refuses any other change to a sheet without cells', async () => {
    await expect(
      save(await workbookWithChartSheet(), [{ sheetName: 'Chart', zoomScale: 80 }]),
    ).rejects.toThrow(/no sheetData/)
  })

  it('follows a sheet renamed by the same save', async () => {
    const saved = await applyCellEditsToXlsx(
      await workbookWithChartSheet(),
      [],
      [],
      [],
      {
        renames: [{ sheetName: 'Notes', newName: 'Remarks' }],
        additions: [],
        removals: [],
        hiddenChanges: [],
        orderChanged: false,
        order: ['Chart', 'Data', 'Remarks'],
      },
      [],
      [],
      [],
      [],
      [],
      null,
      [{ sheetName: 'Notes', tabSelected: true }],
    )
    expect(await read(saved.buffer, 'xl/workbook.xml')).toContain('activeTab="2"')
  })
})
