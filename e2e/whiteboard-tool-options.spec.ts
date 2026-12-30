import { test, expect } from '@playwright/test'
import { mkdtemp, readFile, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { onePage } from '../apps/whiteboard/tests/one-page'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

test('the pen and the sticky note put down the look picked beside the rail, and the title row and status bar carry the board', async () => {
  test.setTimeout(120_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-whiteboard-tool-options-'))
  const source = join(dir, 'plan.board')
  await writeFile(
    source,
    JSON.stringify(
      onePage(
        [{ id: 'a', type: 'rectangle', x: 0, y: 0, width: 200, height: 120, color: '#ffffff' }],
        'plan',
      ),
    ),
  )
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'whiteboard-tool-options',
    openFile: source,
  })
  try {
    const board = await waitForPageWithUrl(launched.app, '://whiteboard/')
    await expect(board.locator('[data-shape]')).toHaveCount(1)
    await expect(board.locator('.board-name')).toHaveText('plan.board')
    await expect(board.locator('.board-status')).toContainText('Objects: 1')

    const canvas = board.locator('svg.canvas')
    const area = (await canvas.boundingBox())!
    const at = (x: number, y: number) => ({
      x: area.x + area.width * x,
      y: area.y + area.height * y,
    })
    const options = board.locator('.tool-options')
    await expect(options).toHaveCount(0)

    await board.locator('.tools button[aria-label^="Draw"]').click()
    await options.locator('button[aria-label="Red"]').click()
    await options.locator('button[aria-label="Line width 5"]').click()
    const from = at(0.6, 0.8)
    await board.mouse.move(from.x, from.y)
    await board.mouse.down()
    for (let step = 1; step <= 10; step++) await board.mouse.move(from.x + step * 10, from.y + step)
    await board.mouse.up()
    await expect(board.locator('.board-status')).toContainText('Objects: 2')

    await board.locator('.tools button[aria-label^="Sticky"]').click()
    await expect(options.locator('.pen-width')).toHaveCount(0)
    await options.locator('button[aria-label="Light green"]').click()
    const spot = at(0.8, 0.3)
    await board.mouse.click(spot.x, spot.y)
    await board.keyboard.press('Escape')
    await expect(board.locator('.board-status')).toContainText('Objects: 3')
    await expect(options).toHaveCount(0)

    await board.keyboard.press('ControlOrMeta+s')
    await expect
      .poll(async () => JSON.parse(await readFile(source, 'utf8')).pages[0].shapes.length)
      .toBe(3)
    const saved = JSON.parse(await readFile(source, 'utf8')).pages[0].shapes
    expect(saved.find((shape: { type: string }) => shape.type === 'pen')).toMatchObject({
      color: '#ef4444',
      strokeWidth: 5,
    })
    expect(saved.find((shape: { type: string }) => shape.type === 'note')).toMatchObject({
      color: '#bbf7d0',
    })

    // Undo sits in the title row and takes the note back
    await board.locator('.board-header button[aria-label="Undo"]').click()
    await expect(board.locator('.board-status')).toContainText('Objects: 2')

    // Enter on a status-bar button presses that button; it does not open the selection's text
    await board.locator('[data-shape="a"]').click()
    const dark = board.locator('.view-tools button[aria-label="Dark Mode"]')
    await dark.focus()
    await board.keyboard.press('Enter')
    await expect(dark).toHaveAttribute('aria-pressed', 'true')
    await expect(board.locator('.text-editor')).toHaveCount(0)
  } finally {
    await closeAndSaveVideo(launched)
  }
})

test('the Shapes button opens every shape and shows the one in hand, and undo is left to an input method that composes', async () => {
  test.setTimeout(120_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-whiteboard-shapes-button-'))
  const source = join(dir, 'shapes.whiteboard')
  await writeFile(source, JSON.stringify(onePage([], 'shapes')))
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'whiteboard-shapes-button',
    openFile: source,
  })
  try {
    const board = await waitForPageWithUrl(launched.app, '://whiteboard/')
    const shapes = board.locator('.tools button[data-opens="shapes"]')
    const shot = async (name: string) => {
      if (process.env.SHOTS) await board.screenshot({ path: `${process.env.SHOTS}/${name}.png` })
    }

    // the cards of an empty page are put away with their close button, and stay away
    const cards = board.locator('.start-templates')
    await expect(cards).toBeVisible()
    await shot('start-cards')
    await cards.getByRole('button', { name: 'Dismiss' }).click()
    await expect(cards).toHaveCount(0)
    await board.locator('.tools button[aria-label^="Sticky note"]').click()
    await board.keyboard.press('v')
    await expect(cards).toHaveCount(0)

    // one press shows the whole library; the shape picked is the one drawn on the button
    await shapes.click()
    await expect(board.locator('.popup-shapes .shape-grid button')).not.toHaveCount(0)
    await shot('shapes-panel')
    for (const name of ['Diamond', 'Ellipse', 'Rectangle']) {
      if (name !== 'Diamond') await shapes.click()
      await board.locator('.popup-shapes').getByRole('button', { name, exact: true }).click()
      await expect(board.locator('.popup-shapes')).toHaveCount(0)
      await expect(shapes).toHaveAttribute('aria-pressed', 'true')
      await expect(shapes.locator('.wb-shape')).toHaveCount(1)
      if (name === 'Diamond') await shot('shape-in-hand')
    }

    const area = (await board.locator('svg.canvas').boundingBox())!
    const at = (x: number, y: number) =>
      [area.x + area.width * x, area.y + area.height * y] as const
    await board.mouse.move(...at(0.6, 0.3))
    await board.mouse.down()
    await board.mouse.move(...at(0.75, 0.5), { steps: 5 })
    await board.mouse.up()
    const field = board.locator('textarea.text-editor')
    await expect(field).toBeFocused()
    await expect(shapes).toHaveAttribute('aria-pressed', 'false')
    const undo = (isComposing: boolean) =>
      field.evaluate((element, isComposing) => {
        const keys = { key: 'z', metaKey: true, bubbles: true, cancelable: true, isComposing }
        element.dispatchEvent(new KeyboardEvent('keydown', keys))
      }, isComposing)
    await undo(true)
    await expect(field).toBeFocused()
    await expect(board.locator('[data-shape]')).toHaveCount(1)
    await undo(false)
    await expect(board.locator('[data-shape]')).toHaveCount(0)
  } finally {
    await closeAndSaveVideo(launched, 'whiteboard-shapes-button')
  }
})
