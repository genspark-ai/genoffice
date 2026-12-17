import { test, expect } from '@playwright/test'
import { copyFile, mkdtemp } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import type { Page } from '@playwright/test'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl, screenshotPath } from './helpers'

// the picture is grown by zooming through Univer's Facade
process.env.GENOFFICE_DEBUG_HOOKS = '1'

const FIXTURE = resolve(__dirname, '../apps/sheets/fixtures/generated/compatibility-basic.xlsx')

async function waitForWorkbook(page: Page): Promise<void> {
  await page.waitForFunction(() => document.body.textContent?.includes('Sheet1'), null, {
    timeout: 30_000,
  })
  await page.waitForTimeout(1_500)
}

interface Probe {
  canvas: { right: number; bottom: number }
  box: { left: number; top: number; right: number; bottom: number }
  shown: { right: number; bottom: number }
  /// what a pointer on each scrollbar lane, under the picture, lands on
  hitBottom: string
  hitRight: string
}

function probe(page: Page): Promise<Probe | null> {
  return page.evaluate(() => {
    let canvas: DOMRect | null = null
    for (const candidate of document.querySelectorAll('canvas')) {
      const rect = candidate.getBoundingClientRect()
      if (rect.width > 500 && rect.height > 300) canvas = rect
    }
    const wrapper = document.querySelector('.xlsx-image')?.closest<HTMLElement>('.univer-z-10')
    if (!canvas || !wrapper) return null
    const box = wrapper.getBoundingClientRect()
    const inset = /inset\(\S+ (-?[\d.]+)px (-?[\d.]+)px/.exec(wrapper.style.clipPath)
    const hit = (x: number, y: number): string =>
      document.elementFromPoint(x, y)?.tagName.toLowerCase() ?? ''
    return {
      canvas: { right: canvas.right, bottom: canvas.bottom },
      box: { left: box.left, top: box.top, right: box.right, bottom: box.bottom },
      shown: {
        right: box.right - Math.max(0, Number(inset?.[1] ?? 0)),
        bottom: box.bottom - Math.max(0, Number(inset?.[2] ?? 0)),
      },
      hitBottom: hit(box.left + 20, canvas.bottom - 4),
      hitRight: hit(canvas.right - 4, box.top + 20),
    }
  })
}

test.describe('sheets: floating objects and the scrollbars', () => {
  test('a picture that reaches the window edge stops at the scrollbars', async () => {
    const scratch = await mkdtemp(join(tmpdir(), 'genoffice-picture-scrollbar-e2e-'))
    const workbook = join(scratch, 'picture-scrollbar.xlsx')
    await copyFile(FIXTURE, workbook)

    const launched = await launchShell({
      onboardingSeen: true,
      videoDir: 'sheets-picture-clear-of-scrollbars',
      openFile: workbook,
    })
    try {
      const sheets = await waitForPageWithUrl(launched.app, '://sheets/')
      await waitForWorkbook(sheets)

      await sheets.getByRole('button', { name: 'Insert', exact: true }).click()
      await sheets.getByRole('button', { name: 'Icons' }).click()
      const dialog = sheets.getByRole('dialog', { name: 'Icons' })
      await expect(dialog).toBeVisible()
      await dialog.locator('.icons-grid button').first().click()
      await expect(dialog).not.toBeVisible({ timeout: 10_000 })
      await expect(sheets.locator('.xlsx-image')).toBeVisible({ timeout: 15_000 })

      // At rest the picture sits inside the grid and nothing is cut.
      const resting = await probe(sheets)
      expect(resting).not.toBeNull()
      expect(resting!.shown).toEqual({ right: resting!.box.right, bottom: resting!.box.bottom })

      // Zoomed in, the picture is larger than a small window's grid...
      await sheets.evaluate(() => {
        const debug = (window as unknown as Record<string, unknown>).__genofficeDebug as {
          univerAPI: { getActiveWorkbook(): { getActiveSheet(): { zoom(ratio: number): void } } }
        }
        debug.univerAPI.getActiveWorkbook().getActiveSheet().zoom(4)
      })
      // ...and a smaller window brings both edges in over it.
      const roomy = await launched.app.evaluate(({ BrowserWindow }) => {
        const window = BrowserWindow.getAllWindows()[0]!
        const size = window.getContentSize()
        window.setContentSize(1000, 680)
        return size
      })
      await expect
        .poll(async () => {
          const state = await probe(sheets)
          return (
            state !== null &&
            state.box.bottom > state.canvas.bottom &&
            state.box.right > state.canvas.right &&
            state.shown.bottom < state.canvas.bottom &&
            state.shown.right < state.canvas.right
          )
        })
        .toBe(true)
      const zoomed = (await probe(sheets))!
      await sheets.screenshot({ path: screenshotPath('sheets-picture-clear-of-scrollbars') })

      // The visible part ends where the scrollbar lanes begin, and a pointer
      // on either lane reaches the canvas that draws the bars.
      expect(zoomed.shown.bottom).toBeLessThanOrEqual(zoomed.canvas.bottom - 8)
      expect(zoomed.shown.right).toBeLessThanOrEqual(zoomed.canvas.right - 8)
      expect(zoomed.shown.bottom).toBeGreaterThan(zoomed.canvas.bottom - 16)
      expect(zoomed.shown.right).toBeGreaterThan(zoomed.canvas.right - 16)
      expect(zoomed.hitBottom).toBe('canvas')
      expect(zoomed.hitRight).toBe('canvas')

      // Back in the larger window the picture fits again and is whole.
      await launched.app.evaluate(({ BrowserWindow }, [width, height]) => {
        BrowserWindow.getAllWindows()[0]?.setContentSize(width!, height!)
      }, roomy)
      await expect
        .poll(async () => {
          const state = await probe(sheets)
          return (
            state !== null &&
            state.box.bottom < state.canvas.bottom &&
            state.shown.bottom === state.box.bottom &&
            state.shown.right === state.box.right
          )
        })
        .toBe(true)
    } finally {
      await closeAndSaveVideo(launched, 'sheets-picture-clear-of-scrollbars')
    }
  })
})
