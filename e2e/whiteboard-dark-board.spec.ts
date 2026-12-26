import { test, expect } from '@playwright/test'
import { mkdtemp, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { onePage } from '../apps/whiteboard/tests/one-page'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

test('the dark theme shows a dark board, pictures of it keep the authored colours, and the title row switches it off', async () => {
  test.setTimeout(120_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-whiteboard-dark-board-'))
  const source = join(dir, 'dark.whiteboard')
  await writeFile(
    source,
    JSON.stringify(
      onePage(
        [
          {
            id: 'a',
            type: 'rectangle',
            x: 100,
            y: 100,
            width: 400,
            height: 300,
            color: '#ffffff',
            text: 'a',
          },
          {
            id: 'b',
            type: 'note',
            x: 600,
            y: 100,
            width: 300,
            height: 300,
            color: '#fef08a',
            text: 'b',
          },
        ],
        'dark',
      ),
    ),
  )
  const launched = await launchShell({
    onboardingSeen: true,
    settings: { theme: 'dark' },
    videoDir: 'whiteboard-dark-board',
    openFile: source,
  })
  try {
    const { app } = launched
    const board = await waitForPageWithUrl(app, '://whiteboard/')
    await expect(board.locator('[data-shape]')).toHaveCount(2)
    const ai = board.locator('button[aria-label="Genspark"][aria-pressed="true"]')
    if (await ai.count()) await ai.click()

    const workspace = board.locator('.workspace')
    const toggle = board.locator('button[aria-label="Dark Mode"]')
    const box = board.locator('[data-shape="a"] rect').first()
    const paint = () =>
      box.evaluate((rect) => ({
        authored: rect.getAttribute('fill'),
        shown: getComputedStyle(rect).fill,
      }))
    await expect(workspace).toHaveClass(/board-dark/)
    await expect(toggle).toHaveAttribute('aria-pressed', 'true')
    await expect(workspace).toHaveCSS('background-color', 'rgb(38, 39, 41)')
    expect(await paint()).toEqual({ authored: '#ffffff', shown: 'rgb(30, 30, 30)' })
    await board.screenshot({ path: test.info().outputPath('dark-board.png') })

    // the picture of the white box is white, as the board file has it
    await app.evaluate(({ clipboard }) => clipboard.clear())
    const copied = () =>
      app.evaluate(({ clipboard }) => {
        const image = clipboard.readImage()
        if (image.isEmpty()) return
        const { width, height } = image.getSize()
        const at = (Math.floor(height / 2) * width + Math.floor(width / 4)) * 4
        return image
          .toBitmap()
          .subarray(at, at + 3)
          .every((part) => part > 240)
      })
    await box.click()
    await expect(async () => {
      await board.keyboard.press('ControlOrMeta+Shift+C')
      await expect.poll(copied, { timeout: 2000 }).toBe(true)
    }).toPass()

    await toggle.click()
    await expect(workspace).not.toHaveClass(/board-dark/)
    await expect(toggle).toHaveAttribute('aria-pressed', 'false')
    expect(await paint()).toEqual({ authored: '#ffffff', shown: 'rgb(255, 255, 255)' })
    await board.screenshot({ path: test.info().outputPath('light-board.png') })
    await expect(board.locator('.error-banner')).toHaveCount(0)
  } finally {
    await closeAndSaveVideo(launched)
  }
})
