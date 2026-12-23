import { expect, test } from '@playwright/test'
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

async function chartWorkbook(): Promise<Buffer> {
  const source = await buildStructureFixture()
  const charts: SheetVisualAddition[] = Array.from({ length: 18 }, (_, i) => {
    const row = 4 + 22 * Math.floor(i / 3)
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
