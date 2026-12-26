import { test, expect } from '@playwright/test'
import { mkdtemp, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { onePage } from '../apps/whiteboard/tests/one-page'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

test('an object turns from the arrange panel and by its handle, and undo takes it back', async () => {
  test.setTimeout(120_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-whiteboard-rotate-'))
  const source = join(dir, 'rotate.whiteboard')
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
            width: 240,
            height: 120,
            color: '#bfdbfe',
            text: 'Turn',
          },
        ],
        'rotate',
      ),
    ),
  )
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'whiteboard-rotate',
    openFile: source,
  })
  try {
    const board = await waitForPageWithUrl(launched.app, '://whiteboard/')
    const shape = board.locator('[data-shape="a"]')
    await expect(shape).not.toHaveAttribute('transform', /rotate/)
    await shape.locator('rect').first().click()
    const handle = board.locator('[data-rotate]')
    await expect(handle).toBeVisible()

    await board.locator('.selection-tools button[aria-label="Arrange"]').click()
    await board.getByRole('button', { name: 'Rotate right 90°' }).click()
    await expect(shape).toHaveAttribute('transform', /rotate\(90 120 60\)/)
    const angle = board.locator('.popup-arrange').getByRole('spinbutton', { name: 'Angle' })
    await expect(angle).toHaveValue('90')
    await angle.fill('30')
    await expect(shape).toHaveAttribute('transform', /rotate\(30 120 60\)/)
    await board.getByRole('button', { name: 'Rotate left 90°' }).click()
    await expect(shape).toHaveAttribute('transform', /rotate\(300 120 60\)/)

    // the handle follows the object, and a drag on it turns the object again
    await board.keyboard.press('Escape')
    const middle = await shape.boundingBox()
    if (!middle) throw new Error('nothing to turn')
    const cx = middle.x + middle.width / 2
    const cy = middle.y + middle.height / 2
    await handle.hover()
    await board.mouse.down()
    await board.mouse.move(cx + 60, cy + 10, { steps: 5 })
    await board.mouse.move(cx + 80, cy, { steps: 5 })
    await board.mouse.up()
    await expect(shape).toHaveAttribute('transform', /rotate\(90 120 60\)/)

    await board.locator('button[aria-label^="Undo"]').click()
    await expect(shape).toHaveAttribute('transform', /rotate\(300 120 60\)/)

    // Alt with a side arrow turns it by a step, a quarter turn with Shift, and never nudges it
    await shape.locator('rect').first().click()
    await board.keyboard.press('Alt+ArrowRight')
    await expect(shape).toHaveAttribute('transform', /rotate\(315 120 60\)/)
    await board.keyboard.press('Alt+Shift+ArrowLeft')
    await expect(shape).toHaveAttribute('transform', /rotate\(225 120 60\)/)
    await expect(shape).toHaveAttribute('transform', /translate\(100[ ,]+100\)/)

    // the keys wait while a drag is under way, so letting go does not lose a turn
    const box = await shape.boundingBox()
    if (!box) throw new Error('nothing to drag')
    await board.mouse.move(box.x + box.width / 2, box.y + box.height / 2)
    await board.mouse.down()
    await board.mouse.move(box.x + box.width / 2 + 40, box.y + box.height / 2, { steps: 4 })
    await board.keyboard.press('Alt+ArrowRight')
    await board.mouse.up()
    await expect(shape).toHaveAttribute('transform', /rotate\(225 /)
    await expect(shape).not.toHaveAttribute('transform', /translate\(100[ ,]+100\)/)
    await board.locator('button[aria-label^="Undo"]').click()
    await expect(shape).toHaveAttribute('transform', /translate\(100[ ,]+100\) rotate\(225 /)
  } finally {
    await closeAndSaveVideo(launched, 'whiteboard-rotate')
  }
})
