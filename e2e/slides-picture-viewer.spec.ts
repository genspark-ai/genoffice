import { test, expect } from '@playwright/test'
import { mkdtemp, writeFile, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import {
  addElement,
  addPicture,
  createBlankPptx,
  openPptx,
  savePptx,
  solidPng,
} from '../packages/pptx-engine/src/index'
import { launchShell, waitForPageWithUrl } from './helpers'

/**
 * A picture opens large in the viewer, as WPS opens it: a double-click once its
 * format pane is showing (the first double-click opens the pane, as PowerPoint
 * does), or View Picture on its context menu. Closing the viewer leaves the tab
 * and the pane as they were.
 */

const INCH = 914400
const pick = { timeout: 20_000 }

test('a second double-click on a picture opens it in the viewer, and so does View Picture', async () => {
  test.setTimeout(180_000)
  const opened = await openPptx(await createBlankPptx())
  addElement(opened.deck.slides[0]!, {
    kind: 'ellipse',
    offset: { x: 6 * INCH, y: INCH, cx: 3 * INCH, cy: 2.25 * INCH },
  })
  expect(
    addPicture(opened, opened.deck.slides[0]!, {
      bytes: solidPng(800, 600, [200, 40, 40]),
      ext: 'png',
      offset: { x: INCH, y: INCH, cx: 3 * INCH, cy: 2.25 * INCH },
    }),
  ).not.toBeNull()
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-picture-viewer-'))
  const pptx = join(dir, 'deck.pptx')
  await writeFile(pptx, await savePptx(opened))
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'slides-picture-viewer',
    openFile: pptx,
  })
  try {
    const page = await waitForPageWithUrl(launched.app, '://slides/')
    const canvas = page.locator('.stage-wrap canvas').first()
    await expect(canvas).toBeVisible({ timeout: 30_000 })
    const viewer = page.locator('.gs-imgview-mask')
    const pane = page.locator('.format-pane')
    // measured at each use: opening the format pane narrows the stage and rescales the slide
    const spot = async (xInch: number): Promise<[number, number]> => {
      const box = (await canvas.boundingBox())!
      return [box.x + (box.width * xInch) / 13.333, box.y + (box.height * 2.125) / 7.5]
    }
    const settled = async (): Promise<void> => {
      let last = ''
      await expect
        .poll(async () => {
          const now = JSON.stringify(await canvas.boundingBox())
          const same = now === last
          last = now
          return same
        }, pick)
        .toBe(true)
    }

    // the pane already open, but for another object: the picture's first double-click only opens its tab
    await page.mouse.click(...(await spot(7.5)), { button: 'right' })
    await page.locator('.ctx-menu .ctx-item', { hasText: /^Format Shape/ }).click(pick)
    await expect(pane).toBeVisible(pick)
    await settled()
    await page.mouse.dblclick(...(await spot(2.5)))
    await expect(page.locator('.ribbon-tab.active', { hasText: 'Picture Format' })).toBeVisible(
      pick,
    )
    await expect(pane).toBeVisible(pick)
    await page.waitForTimeout(400)
    await expect(viewer).toBeHidden()

    await page.mouse.dblclick(...(await spot(2.5)))
    await expect(viewer).toBeVisible(pick)
    await expect(viewer).toHaveCSS('position', 'fixed')
    await page.keyboard.press('Escape')
    await expect(viewer).toBeHidden(pick)
    await expect(pane).toBeVisible()
    await expect(page.locator('.ribbon-tab.active', { hasText: 'Picture Format' })).toBeVisible()

    await page.mouse.click(...(await spot(2.5)), { button: 'right' })
    await page.locator('.ctx-menu .ctx-item', { hasText: /^View Picture$/ }).click(pick)
    await expect(viewer).toBeVisible(pick)
  } finally {
    launched.app.process().kill('SIGKILL')
    await rm(dir, { recursive: true, force: true }).catch(() => {})
    await rm(launched.userDataDir, { recursive: true, force: true }).catch(() => {})
  }
})
