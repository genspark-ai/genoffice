import { test, expect } from '@playwright/test'
import { mkdtemp, readFile, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import type { Page } from '@playwright/test'
import JSZip from 'jszip'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl, type LaunchedApp } from './helpers'

process.env.GENOFFICE_DEBUG_HOOKS = '1'

const CONTENT_TYPES = `<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>`
const PACKAGE_RELS = `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`
const WORKBOOK = `<?xml version="1.0" encoding="UTF-8"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>`
const WORKBOOK_RELS = `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`
// xf 1 centered, xf 2 yellow fill, xf 3 right-aligned
const STYLES = `<?xml version="1.0" encoding="UTF-8"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFFFF00"/></patternFill></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="4"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment horizontal="center"/></xf><xf numFmtId="0" fontId="0" fillId="2" borderId="0" xfId="0" applyFill="1"/><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment horizontal="right"/></xf></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`
// column B centered, columns C:D yellow, row 5 right-aligned
const WORKSHEET = `<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="A1:A1"/><sheetViews><sheetView workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="15"/><cols><col min="2" max="2" width="13" style="1" customWidth="1"/><col min="3" max="4" width="13" style="2" customWidth="1"/></cols><sheetData><row r="1"><c r="A1"><v>1</v></c></row><row r="5" s="3" customFormat="1"/></sheetData></worksheet>`

const CELLS = {
  B3: [2, 1],
  D3: [2, 3],
  F5: [4, 5],
  C5: [4, 2],
  C8: [7, 2],
  F3: [2, 5],
} as const
type Address = keyof typeof CELLS

interface Shown {
  value: unknown
  align: number
  fill: string
  bold: boolean
}

async function makeWorkbook(): Promise<string> {
  const zip = new JSZip()
  zip.file('[Content_Types].xml', CONTENT_TYPES)
  zip.file('_rels/.rels', PACKAGE_RELS)
  zip.file('xl/workbook.xml', WORKBOOK)
  zip.file('xl/_rels/workbook.xml.rels', WORKBOOK_RELS)
  zip.file('xl/styles.xml', STYLES)
  zip.file('xl/worksheets/sheet1.xml', WORKSHEET)
  const path = join(await mkdtemp(join(tmpdir(), 'genoffice-new-cell-format-')), 'styled.xlsx')
  await writeFile(path, await zip.generateAsync({ type: 'nodebuffer' }))
  return path
}

async function openWorkbook(launched: LaunchedApp): Promise<Page> {
  const sheets = await waitForPageWithUrl(launched.app, '://sheets/')
  await sheets.waitForFunction(() => document.body.textContent?.includes('Sheet1'), null, {
    timeout: 30_000,
  })
  await sheets.waitForTimeout(3_000)
  return sheets
}

interface DebugWindow {
  __genofficeDebug: {
    univerAPI: {
      getActiveWorkbook(): {
        getActiveSheet(): {
          getRange(
            row: number,
            column: number,
          ): { activate(): unknown; setFontWeight(weight: string): unknown }
          getSheet(): {
            getCellRaw(row: number, column: number): { v?: unknown } | null | undefined
            getComposedCellStyle(
              row: number,
              column: number,
            ): { ht?: number; bg?: { rgb?: string | null } | null; bl?: number } | null
          }
        }
      }
    }
  }
}

function shown(page: Page): Promise<Record<Address, Shown>> {
  return page.evaluate((cells) => {
    const sheet = (window as unknown as DebugWindow).__genofficeDebug.univerAPI
      .getActiveWorkbook()
      .getActiveSheet()
      .getSheet()
    const out: Record<string, Shown> = {}
    for (const [address, [row, column]] of Object.entries(cells)) {
      const style = sheet.getComposedCellStyle(row, column)
      const fill = style?.bg?.rgb ?? ''
      out[address] = {
        value: sheet.getCellRaw(row, column)?.v ?? null,
        align: style?.ht ?? 0,
        fill: fill.toUpperCase() === '#FFFFFF' ? '' : fill.toUpperCase(),
        bold: style?.bl === 1,
      }
    }
    return out
  }, CELLS) as Promise<Record<Address, Shown>>
}

async function typeInto(page: Page, address: Address, text: string): Promise<void> {
  await page.evaluate(([row, column]) => {
    ;(window as unknown as DebugWindow).__genofficeDebug.univerAPI
      .getActiveWorkbook()
      .getActiveSheet()
      .getRange(row, column)
      .activate()
  }, CELLS[address])
  await page.waitForTimeout(150)
  await page.keyboard.type(text, { delay: 30 })
  await page.keyboard.press('Enter')
  await page.waitForTimeout(250)
}

async function savedCells(path: string): Promise<Record<string, string | undefined>> {
  const zip = await JSZip.loadAsync(await readFile(path))
  const sheet = (await zip.file('xl/worksheets/sheet1.xml')?.async('string')) ?? ''
  const styles = (await zip.file('xl/styles.xml')?.async('string')) ?? ''
  const xfs = [
    ...(/<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/.exec(styles)?.[1] ?? '').matchAll(
      /<xf\b[^>]*?(?:\/>|>[\s\S]*?<\/xf>)/g,
    ),
  ].map((match) => match[0])
  const out: Record<string, string | undefined> = {}
  for (const address of Object.keys(CELLS)) {
    const open = new RegExp(`<c\\b[^>]*\\br="${address}"[^>]*>`).exec(sheet)?.[0]
    if (open === undefined) continue
    const index = /\ss="(\d+)"/.exec(open)?.[1]
    out[address] = index === undefined ? '' : xfs[Number(index)]
  }
  return out
}

test('sheets: a cell typed into a formatted row or column keeps that format after save', async () => {
  test.setTimeout(150_000)
  const workbook = await makeWorkbook()
  let before: Record<Address, Shown>

  const first = await launchShell({
    onboardingSeen: true,
    videoDir: 'sheets-new-cell-format',
    openFile: workbook,
  })
  try {
    const sheets = await openWorkbook(first)
    const grid = await sheets.evaluate(() => {
      for (const canvas of document.querySelectorAll('canvas')) {
        const rect = canvas.getBoundingClientRect()
        if (rect.width > 500 && rect.height > 300) return { x: rect.x, y: rect.y }
      }
      return null
    })
    if (!grid) throw new Error('worksheet canvas not found')
    await sheets.mouse.click(grid.x + 46 + 43, grid.y + 24 + 12)

    await typeInto(sheets, 'B3', 'column')
    await typeInto(sheets, 'D3', '=1+2')
    await typeInto(sheets, 'F5', 'row')
    await typeInto(sheets, 'C5', 'both')
    await typeInto(sheets, 'F3', 'plain')
    await sheets.evaluate(([row, column]) => {
      ;(window as unknown as DebugWindow).__genofficeDebug.univerAPI
        .getActiveWorkbook()
        .getActiveSheet()
        .getRange(row, column)
        .setFontWeight('bold')
    }, CELLS.C8)

    before = await shown(sheets)
    expect(before.B3).toEqual({ value: 'column', align: 2, fill: '', bold: false })
    expect(before.D3).toMatchObject({ align: 0, fill: '#FFFF00' })
    expect(before.F5).toMatchObject({ value: 'row', align: 3, fill: '' })
    // the row's format wins where a formatted column crosses it
    expect(before.C5).toMatchObject({ value: 'both', align: 3, fill: '' })
    expect(before.C8).toMatchObject({ fill: '#FFFF00', bold: true })
    expect(before.F3).toEqual({ value: 'plain', align: 0, fill: '', bold: false })

    await first.app.evaluate(({ webContents }) => {
      const wc = webContents.getAllWebContents().find((w) => w.getURL().includes('://sheets/'))
      wc?.send('menu:action', 'save')
    })
    await expect(async () => {
      const cells = await savedCells(workbook)
      expect(cells.B3).toContain('<alignment horizontal="center"/>')
      expect(cells.D3).toContain('fillId="2"')
      expect(cells.F5).toContain('<alignment horizontal="right"/>')
      expect(cells.C5).toContain('<alignment horizontal="right"/>')
      expect(cells.C5).toContain('fillId="0"')
      expect(cells.C8).toContain('fillId="2"')
      expect(cells.C8).not.toContain('fontId="0"')
      // a cell outside any formatted row or column is written without a style
      expect(cells.F3).toBe('')
    }).toPass({ timeout: 20_000 })
  } finally {
    await closeAndSaveVideo(first, 'sheets-new-cell-format')
  }

  const second = await launchShell({
    onboardingSeen: true,
    videoDir: 'sheets-new-cell-format-reopen',
    openFile: workbook,
  })
  try {
    const sheets = await openWorkbook(second)
    expect(await shown(sheets)).toEqual(before)
  } finally {
    await closeAndSaveVideo(second, 'sheets-new-cell-format-reopen')
  }
})
