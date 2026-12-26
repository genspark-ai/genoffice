import { expect, test } from '@playwright/test'
import type { FWorksheet } from '@univerjs/sheets/facade'
import type {} from '@univerjs/sheets-filter/facade'
import { mkdtemp, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import {
  assembleWithJsZip,
  createBufferEntrySource,
  planCellEditsToXlsx,
  type SheetVisualAddition,
} from '@genoffice/xlsx-gateway/gateway/xlsx-gateway'
import { buildStructureFixture } from '../apps/sheets/tests/fixture-builder'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl } from './helpers'

async function chartWorkbook(firstRow = 4, count = 18): Promise<Buffer> {
  const source = await buildStructureFixture()
  const charts: SheetVisualAddition[] = Array.from({ length: count }, (_, i) => {
    const row = firstRow + 22 * Math.floor(i / 3)
    const col = 1 + 8 * (i % 3)
    return {
      sheetName: 'Data',
      anchor: {
        fromRow: row,
        toRow: row + 18,
        fromColumn: col,
        toColumn: col + 7,
        fromRowOffset: 0,
        toRowOffset: 0,
        fromColumnOffset: 0,
        toColumnOffset: 0,
      },
      chart: {
        chartType: 'bar',
        title: 'Comparison',
        series: [{ name: 'Results', categories: ['First group', 'Second group'], values: [5, 7] }],
      },
    }
  })
  const plan = await planCellEditsToXlsx(
    await createBufferEntrySource(source),
    [],
    [],
    [],
    undefined,
    [],
    [],
    [],
    [],
    [],
    null,
    charts,
  )
  return (await assembleWithJsZip(source, plan)).buffer
}

test('wheel scrolling moves existing charts without remounting their SVG text', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'sheets-chart-scroll-'))
  const file = join(dir, 'charts.xlsx')
  await writeFile(file, await chartWorkbook())
  const launched = await launchShell({
    onboardingSeen: true,
    env: { GENOFFICE_DEBUG_HOOKS: '1' },
    openFile: file,
    videoDir: 'sheets-chart-scroll',
  })
  try {
    const page = await waitForPageWithUrl(launched.app, '://sheets/')
    const charts = page.locator('.xlsx-chart')
    await expect(charts).toHaveCount(18)
    const svg = charts.first().locator('svg.chart-svg')
    const layout = () =>
      svg.evaluate((el) => ({
        y: el.getBoundingClientRect().top,
        unit: el.style.getPropertyValue('--chart-pt'),
      }))
    await expect.poll(async () => (await layout()).unit).toMatch(/^(?!1px$).+px$/)
    await page.waitForTimeout(550)
    const before = await layout()
    const monitor = await page.evaluateHandle(() => {
      const api = (
        window as unknown as {
          __genofficeDebug: {
            univerAPI: {
              registerComponent(key: string, ...args: unknown[]): unknown
              getActiveWorkbook(): {
                getSheets(): unknown[]
                setActiveSheet(sheet: unknown): void
              }
            }
          }
        }
      ).__genofficeDebug.univerAPI
      const original = api.registerComponent.bind(api)
      const keys: string[] = []
      api.registerComponent = (key, ...args) => {
        if (key.startsWith('xlsx-')) keys.push(key)
        return original(key, ...args)
      }
      const book = api.getActiveWorkbook()
      return {
        keys,
        activate: (index: number) => book.setActiveSheet(book.getSheets()[index]),
      }
    })
    const originals = await charts.elementHandles()
    const point = (await charts.first().boundingBox())!
    await page.mouse.move(point.x + 80, point.y + 80)
    for (const delta of [100, -100, 100, -100, 100, -100]) {
      await page.mouse.wheel(0, delta)
      await expect.poll(async () => (await layout()).y < before.y).toBe(delta > 0)
      // Cross the 100 ms deferred install and subsequent font measurement.
      await page.waitForTimeout(320)
      expect(await monitor.evaluate(({ keys }) => keys.length)).toBe(0)
      for (const node of originals) expect(await node.evaluate((el) => el.isConnected)).toBe(true)
      expect((await layout()).unit).toBe(before.unit)
    }
    expect((await layout()).y).toBeCloseTo(before.y, 1)

    // Background preloading can re-activate the already visible sheet.
    await monitor.evaluate(({ activate }) => activate(0))
    await page.waitForTimeout(320)
    expect(await monitor.evaluate(({ keys }) => keys.length)).toBe(0)
    await monitor.evaluate(({ activate }) => activate(1))
    await expect(charts).toHaveCount(0)
    await monitor.evaluate(({ activate }) => activate(0))
    await expect(charts).toHaveCount(18)
    await expect.poll(async () => (await layout()).unit).toMatch(/^(?!1px$).+px$/)
  } finally {
    await closeAndSaveVideo(launched, 'sheets-chart-scroll')
    await rm(dir, { recursive: true, force: true })
  }
})

test('chart frames follow row and column changes without switching sheets', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'sheets-chart-geometry-'))
  const file = join(dir, 'charts.xlsx')
  await writeFile(file, await chartWorkbook(30, 1))
  const launched = await launchShell({
    onboardingSeen: true,
    env: { GENOFFICE_DEBUG_HOOKS: '1' },
    openFile: file,
    videoDir: 'sheets-chart-geometry',
  })
  try {
    const page = await waitForPageWithUrl(launched.app, '://sheets/')
    const chart = page.locator('.xlsx-chart')
    const height = () => chart.evaluate((el) => el.getBoundingClientRect().height)
    const width = () => chart.evaluate((el) => el.getBoundingClientRect().width)
    await expect.poll(height).toBeGreaterThan(0)
    const sheet = await page.evaluateHandle(() => {
      type API = { getActiveWorkbook(): { getActiveSheet(): FWorksheet } }
      const { univerAPI } = (window as unknown as { __genofficeDebug: { univerAPI: API } })
        .__genofficeDebug
      return univerAPI.getActiveWorkbook().getActiveSheet()
    })

    // The chart spans rows 30–48 and columns 1–8. Change only interior cells.
    const originalHeight = await height()
    const rowHeight = await sheet.evaluate((s) => s.getRowHeight(34))
    // The ratio the grid draws at, so the assertion works at any zoom. Not the
    // frame's height over its rows: the frame is a fixed inset smaller than they are.
    const scale = await sheet.evaluate((s) => s.getZoom())
    expect(Math.abs(originalHeight - 18 * rowHeight * scale)).toBeLessThanOrEqual(2)
    const taller = originalHeight + 4 * (150 - rowHeight) * scale
    await sheet.evaluate((s) => void s.setRowHeights(34, 4, 150))
    await expect.poll(height).toBeCloseTo(taller, 0)
    await sheet.evaluate((s) => void s.hideRows(34, 4))
    await expect.poll(height).toBeCloseTo(originalHeight - 4 * rowHeight * scale, 0)
    await sheet.evaluate((s) => void s.showRows(34, 4))
    await expect.poll(height).toBeCloseTo(taller, 0)

    const originalWidth = await width()
    await sheet.evaluate((s) => void s.setColumnWidths(3, 2, 200))
    await expect.poll(width).toBeGreaterThan(originalWidth)
    const wider = await width()
    await sheet.evaluate((s) => void s.hideColumns(3, 2))
    await expect.poll(width).toBeLessThan(originalWidth)
    await sheet.evaluate((s) => void s.showColumns(3, 2))
    await expect.poll(width).toBeCloseTo(wider, 0)

    await sheet.evaluate((s) => void s.insertRowsBefore(40, 2))
    await expect.poll(height).toBeGreaterThan(taller)
    await sheet.evaluate((s) => void s.deleteRows(40, 2))
    await expect.poll(height).toBeCloseTo(taller, 0)
    await sheet.evaluate((s) => void s.insertColumnsBefore(6, 2))
    await expect.poll(width).toBeGreaterThan(wider)
    await sheet.evaluate((s) => void s.deleteColumns(6, 2))
    await expect.poll(width).toBeCloseTo(wider, 0)

    await sheet.evaluate(async (s) => {
      const range = s.getRange(33, 0, 5, 1)
      await range.setValues([['Group'], ['keep'], ['drop'], ['keep'], ['drop']])
      range.createFilter()
      s.getFilter()?.setColumnFilterCriteria(0, { colId: 0, filters: { filters: ['keep'] } })
    })
    await expect.poll(height).toBeCloseTo(taller - 2 * 150 * scale, 0)
    await sheet.evaluate((s) => s.getFilter()?.remove())
    await expect.poll(height).toBeCloseTo(taller, 0)
  } finally {
    await closeAndSaveVideo(launched, 'sheets-chart-geometry')
    await rm(dir, { recursive: true, force: true })
  }
})
