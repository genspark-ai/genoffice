import { test, expect } from '@playwright/test'
import { mkdtemp, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { onePage } from '../apps/whiteboard/tests/one-page'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

test('a line ends in a ring, a bar or a cross, drawn on the board and picked in the style panel', async () => {
  test.setTimeout(120_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-whiteboard-ends-'))
  const source = join(dir, 'ends.board')
  const line = (id: string, y: number, extra: object) => ({
    id,
    type: 'arrow' as const,
    x: 120,
    y,
    width: 320,
    height: 1,
    color: '#253247',
    points: [
      { x: 0, y: 0 },
      { x: 320, y: 0 },
    ],
    ...extra,
  })
  await writeFile(
    source,
    JSON.stringify(
      onePage(
        [
          line('ring', 120, { head: 'hollowOval', tail: 'bar' }),
          line('cross', 200, { head: 'cross' }),
          line('plain', 280, {}),
        ],
        'ends',
      ),
    ),
  )
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'whiteboard-line-ends',
    openFile: source,
  })
  try {
    const board = await waitForPageWithUrl(launched.app, '://whiteboard/')
    const ring = board.locator('[data-shape="ring"]')
    // a ring is left unfilled
    await expect(ring.locator('circle')).not.toHaveAttribute('fill')
    // the bar across its start is one stroke, a cross two
    await expect(ring.locator(':scope > g > polyline')).toHaveCount(1)
    await expect(board.locator('[data-shape="cross"] > g > polyline')).toHaveCount(2)

    const plain = board.locator('[data-shape="plain"]')
    await plain.locator('polyline').first().click({ force: true })
    await board.locator('.selection-tools button[aria-label="Style"]').click()
    const panel = board.locator('.popup-style')
    await panel.getByRole('button', { name: 'End', exact: true }).click()
    await panel.getByRole('option', { name: '○', exact: true }).click()
    await expect(plain.locator('circle')).not.toHaveAttribute('fill')
    await panel.getByRole('button', { name: 'Start', exact: true }).click()
    await panel.getByRole('option', { name: '✕', exact: true }).click()
    await expect(plain.locator(':scope > g > polyline')).toHaveCount(2)
    await board.keyboard.press('Escape')
    await board.locator('button[aria-label^="Undo"]').click()
    await expect(plain.locator(':scope > g > polyline')).toHaveCount(0)
    await expect(plain.locator('circle')).toHaveCount(1)
  } finally {
    await closeAndSaveVideo(launched)
  }
})
