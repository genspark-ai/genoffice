import { test, expect } from '@playwright/test'
import { mkdtemp, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { onePage } from '../apps/whiteboard/tests/one-page'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

test('text is underlined and stood at the top or bottom of its box, and a box is placed by number', async () => {
  test.setTimeout(120_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-whiteboard-text-stand-'))
  const source = join(dir, 'stand.whiteboard')
  await writeFile(
    source,
    JSON.stringify(
      onePage(
        [
          {
            id: 'a',
            type: 'rectangle',
            x: 120,
            y: 120,
            width: 240,
            height: 160,
            color: '#bfdbfe',
            text: 'Submit',
          },
        ],
        'stand',
      ),
    ),
  )
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'whiteboard-text-stand',
    openFile: source,
  })
  try {
    const board = await waitForPageWithUrl(launched.app, '://whiteboard/')
    const shape = board.locator('[data-shape="a"]')
    const box = shape.locator('rect').first()
    const words = shape.locator('text')
    await expect(words).toHaveText('Submit')
    const middle = Number(await words.getAttribute('y'))
    await box.click()
    await board.locator('.selection-tools button[aria-label="Style"]').click()
    const panel = board.locator('.popup-style')
    await expect(panel.getByRole('button', { name: 'Text in middle' })).toHaveAttribute(
      'aria-pressed',
      'true',
    )
    await panel.getByRole('button', { name: 'Underline' }).click()
    await expect(words).toHaveAttribute('text-decoration', 'underline')
    await panel.getByRole('button', { name: 'Text at bottom' }).click()
    await expect.poll(async () => Number(await words.getAttribute('y'))).toBeGreaterThan(middle)
    await panel.getByRole('button', { name: 'Text at top' }).click()
    await expect.poll(async () => Number(await words.getAttribute('y'))).toBeLessThan(middle)
    await board.keyboard.press('Escape')

    await board.locator('.selection-tools button[aria-label="Arrange"]').click()
    const arrange = board.locator('.popup-arrange')
    await expect(arrange.getByLabel('X', { exact: true })).toHaveValue('120')
    // a number is taken when it is whole: on Enter, or when the field is left
    await arrange.getByLabel('X', { exact: true }).fill('300.25')
    await expect(shape).toHaveAttribute('transform', 'translate(120 120)')
    await arrange.getByLabel('X', { exact: true }).press('Enter')
    await expect(shape).toHaveAttribute('transform', 'translate(300.25 120)')
    // Escape drops what is typed, then closes the panel
    await arrange.getByLabel('Y', { exact: true }).fill('130.5')
    await arrange.getByLabel('Y', { exact: true }).press('Enter')
    await expect(shape).toHaveAttribute('transform', 'translate(300.25 130.5)')
    await arrange.getByLabel('Y', { exact: true }).fill('999')
    await arrange.getByLabel('Y', { exact: true }).press('Escape')
    await expect(arrange.getByLabel('Y', { exact: true })).toHaveValue('130.5')
    await arrange.getByLabel('Y', { exact: true }).fill('120')
    await arrange.getByLabel('Y', { exact: true }).press('Enter')
    await arrange.getByLabel('X', { exact: true }).fill('300')
    await arrange.getByLabel('Width', { exact: true }).fill('320')
    await arrange.getByLabel('Width', { exact: true }).press('Enter')
    await expect(shape).toHaveAttribute('transform', 'translate(300 120)')
    await expect(box).toHaveAttribute('width', '320')
    await expect(arrange.getByLabel('Height', { exact: true })).toHaveValue('160')
    // a size that is none is not taken
    await arrange.getByLabel('Height', { exact: true }).fill('0')
    await arrange.getByLabel('Height', { exact: true }).press('Enter')
    await expect(box).toHaveAttribute('height', '160')
    await expect(arrange.getByLabel('Height', { exact: true })).toHaveValue('160')
    // a step, by the key or the arrow in the field, is taken at once and is one step to undo
    await arrange.getByLabel('X', { exact: true }).fill('300.25')
    await arrange.getByLabel('X', { exact: true }).press('ArrowUp')
    await expect(shape).toHaveAttribute('transform', 'translate(301.25 120)')
    const height = arrange.locator('label', { hasText: 'Height' })
    await height.locator('[data-step="down"]').click()
    await height.locator('[data-step="down"]').click()
    await expect(box).toHaveAttribute('height', '158')
    await arrange.getByLabel('Height', { exact: true }).press('Escape')
    await expect(arrange).toHaveCount(0)
    await board.locator('button[aria-label^="Undo"]').click()
    await expect(box).toHaveAttribute('height', '159')
  } finally {
    await closeAndSaveVideo(launched, 'whiteboard-text-stand')
  }
})
