import { test, expect, type Locator } from '@playwright/test'
import { mkdtemp, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { onePage } from '../apps/whiteboard/tests/one-page'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

/** Picks from one of the pane's lists by its label. */
const pick = async (pane: Locator, label: string | RegExp, option: string) => {
  await pane.getByRole('button', { name: label }).click()
  await pane.getByRole('option', { name: option, exact: true }).click()
}

test('the style panel sets the look of the selected object, and undo takes it back', async () => {
  test.setTimeout(120_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-whiteboard-style-'))
  const source = join(dir, 'style.whiteboard')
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
            text: 'Submit',
          },
        ],
        'style',
      ),
    ),
  )
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'whiteboard-style',
    openFile: source,
  })
  try {
    const board = await waitForPageWithUrl(launched.app, '://whiteboard/')
    const shape = board.locator('[data-shape="a"]')
    const box = shape.locator('rect').first()
    const words = shape.locator('text')
    await expect(words).toHaveText('Submit')
    await box.click()
    await board.locator('.selection-tools button[aria-label="Style"]').click()
    const panel = board.locator('.popup-style')
    await expect(panel).toBeVisible()
    // a rectangle has no line ends to set
    await expect(panel.getByLabel(/^End/)).toHaveCount(0)

    await pick(panel, 'Font size', '28')
    await panel.getByRole('button', { name: 'Bold' }).click()
    await panel.getByRole('button', { name: 'Align right' }).click()
    await pick(panel, 'Line width', '4')
    await pick(panel, 'Line style', '— — —')
    await expect(words).toHaveAttribute('font-size', '28')
    await expect(words).toHaveAttribute('font-weight', '600')
    await expect(words).toHaveAttribute('text-anchor', 'end')
    await expect(box).toHaveAttribute('stroke-width', '4')
    await expect(box).toHaveAttribute('stroke-dasharray', '16 12')
    await expect(panel.getByRole('button', { name: 'Bold' })).toHaveAttribute(
      'aria-pressed',
      'true',
    )

    await pick(panel, 'Fill opacity', '40%')
    await expect(box).toHaveAttribute('fill-opacity', '0.4')
    await pick(panel, 'Fill opacity', '100%')
    await expect(box).not.toHaveAttribute('fill-opacity')

    await panel.getByLabel('No fill').check()
    // a hollow object has no fill to see through
    await expect(panel.getByLabel('Fill opacity')).toHaveCount(0)
    await expect(box).toHaveAttribute('fill', 'transparent')
    await board.locator('button[aria-label^="Undo"]').click()
    await expect(box).toHaveAttribute('fill', '#bfdbfe')
    await expect(box).toHaveAttribute('stroke-dasharray', '16 12')
  } finally {
    await closeAndSaveVideo(launched, 'whiteboard-style')
  }
})
