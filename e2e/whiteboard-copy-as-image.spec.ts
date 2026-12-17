import { test, expect } from '@playwright/test'
import { mkdtemp, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { blankBoard } from '../apps/whiteboard/src/shared/board'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

test('the selected objects are copied as a picture of just those objects', async () => {
  test.setTimeout(120_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-whiteboard-copy-image-'))
  const source = join(dir, 'picture.whiteboard')
  const box = (id: string, x: number, color: string) => ({
    id,
    type: 'rectangle',
    x,
    y: 100,
    width: 400,
    height: 300,
    color,
    text: id,
  })
  await writeFile(
    source,
    JSON.stringify({
      ...blankBoard('picture'),
      shapes: [box('a', 100, '#ff0000'), box('b', 600, '#00ff00')],
    }),
  )
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'whiteboard-copy-as-image',
    openFile: source,
  })
  try {
    const { app } = launched
    const board = await waitForPageWithUrl(app, '://whiteboard/')
    await expect(board.locator('[data-shape]')).toHaveCount(2)
    const ai = board.locator('button[aria-label="Genspark AI"][aria-pressed="true"]')
    if (await ai.count()) await ai.click()
    await app.evaluate(({ clipboard }) => clipboard.clear())
    // the size of the picture on the clipboard and its fill, read left of the label; the
    // bitmap is BGRA or RGBA by platform, so red and blue are told only from green
    const picture = () =>
      app.evaluate(({ clipboard }) => {
        const image = clipboard.readImage()
        if (image.isEmpty()) return
        const { width, height } = image.getSize()
        const at = (Math.floor(height / 2) * width + Math.floor(width / 4)) * 4
        const [first, green, third] = image.toBitmap().subarray(at, at + 3)
        return { width, height, fill: green > 200 ? 'green' : first + third > 200 ? 'red' : 'none' }
      })

    // with nothing selected the export covers the board, and cannot be narrowed
    await board.locator('button[aria-label="Export board"]').click()
    const only = board.getByRole('checkbox', { name: 'Selected objects only' })
    await expect(only).toBeDisabled()
    await board.keyboard.press('Escape')

    await board.locator('[data-shape="b"] rect').first().click({ button: 'right' })
    await board
      .getByRole('menu')
      .getByRole('menuitem', { name: /^Copy as image/ })
      .click()
    // b alone with its margin, not the 964 wide board
    await expect.poll(picture).toEqual({ width: 464, height: 364, fill: 'green' })

    // the clipboard belongs to the whole machine: copy again if another test took it meanwhile
    await board.locator('[data-shape="a"] rect').first().click()
    await expect(async () => {
      await board.keyboard.press('ControlOrMeta+Shift+C')
      await expect
        .poll(picture, { timeout: 2000 })
        .toEqual({ width: 464, height: 364, fill: 'red' })
    }).toPass()

    await board.locator('button[aria-label="Export board"]').click()
    await expect(only).toBeEnabled()
    await expect(only).not.toBeChecked()
    await only.check()
    await expect(only).toBeChecked()
    await expect(board.locator('.error-banner')).toHaveCount(0)
  } finally {
    await closeAndSaveVideo(launched)
  }
})
