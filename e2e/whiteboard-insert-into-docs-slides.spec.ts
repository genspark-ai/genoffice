import { test, expect } from '@playwright/test'
import { mkdtemp, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import type { SlidesApi } from '../apps/slides/src/shared/ipc'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

test('the whiteboard inserts a picture of the board into a new document and a new presentation', async () => {
  test.setTimeout(180_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-whiteboard-insert-'))
  const boardPath = join(dir, 'plan.whiteboard')
  await writeFile(
    boardPath,
    JSON.stringify({
      format: 'genoffice-whiteboard',
      version: 2,
      title: 'Plan',
      pages: [
        {
          id: 'page',
          shapes: [
            {
              id: 'a',
              type: 'rectangle',
              x: 0,
              y: 0,
              width: 240,
              height: 120,
              color: '#ffffff',
              text: 'Plan',
            },
          ],
        },
      ],
    }),
  )
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'whiteboard-insert',
    openFile: boardPath,
  })
  try {
    const board = await waitForPageWithUrl(launched.app, '://whiteboard/')
    // with a file opened at launch the first window is not always the shell
    const shell = await waitForPageWithUrl(launched.app, 'shell/out')
    await expect(board.locator('[data-shape="a"]')).toBeVisible()
    await board.locator('button[aria-label="Export board"]').click()
    await board.locator('.panel-row', { hasText: 'Insert into Docs' }).click()
    const docs = await waitForPageWithUrl(launched.app, '://docs/')
    await expect(docs.locator('.doc-protected-image img')).toHaveCount(1, { timeout: 60_000 })
    await expect(docs.locator('.doc-protected-image img')).toBeVisible()
    await expect(board.locator('.error-banner')).toHaveCount(0)

    await shell.locator('.tab-bar .tab-item', { hasText: 'plan' }).click()
    await board.locator('button[aria-label="Export board"]').click()
    await board.locator('.panel-row', { hasText: 'Insert into Slides' }).click()
    const slides = await waitForPageWithUrl(launched.app, '://slides/')
    const pictures = () =>
      slides.evaluate(async () => {
        const api = (window as unknown as { slidesApi: SlidesApi }).slidesApi
        const slide = (await api.getRenderSlides())?.[0]
        return (slide?.nodes ?? [])
          .filter((node) => node.type === 'picture')
          .map(({ box }) => ({
            inside:
              box.x >= 0 &&
              box.y >= 0 &&
              box.x + box.w <= slide!.widthPx + 1 &&
              box.y + box.h <= slide!.heightPx + 1,
            centered:
              Math.abs(box.x + box.w / 2 - slide!.widthPx / 2) <= 1 &&
              Math.abs(box.y + box.h / 2 - slide!.heightPx / 2) <= 1,
          }))
      })
    await expect.poll(pictures, { timeout: 60_000 }).toEqual([{ inside: true, centered: true }])
    await expect(slides.locator('.stage-wrap canvas').first()).toBeVisible()
    await expect(board.locator('.error-banner')).toHaveCount(0)

    const TABS = await shell.locator('.tab-bar .tab-item').count()
    // one undo step takes the picture off the slide again
    await slides.evaluate(() => (window as unknown as { slidesApi: SlidesApi }).slidesApi.undo())
    await expect.poll(pictures).toEqual([])

    // with both already open, the picture goes into them instead of new ones
    const boardTab = shell.locator('.tab-bar .tab-item', { hasText: 'plan' })
    await boardTab.click()
    await board.locator('button[aria-label="Export board"]').click()
    await board.locator('.panel-row', { hasText: 'Insert into Slides' }).click()
    await expect.poll(pictures, { timeout: 60_000 }).toEqual([{ inside: true, centered: true }])
    await boardTab.click()
    await board.locator('button[aria-label="Export board"]').click()
    await board.locator('.panel-row', { hasText: 'Insert into Docs' }).click()
    await expect(docs.locator('.doc-protected-image img')).toHaveCount(2, { timeout: 60_000 })
    await expect(shell.locator('.tab-bar .tab-item')).toHaveCount(TABS)
    await expect(board.locator('.error-banner')).toHaveCount(0)
  } finally {
    await closeAndSaveVideo(launched, 'whiteboard-insert')
  }
})
