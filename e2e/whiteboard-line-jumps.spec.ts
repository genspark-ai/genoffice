import { test, expect } from '@playwright/test'
import { mkdtemp, readFile, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { blankBoard } from '../apps/whiteboard/src/shared/board'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

test('line jumps are set once for the board, a line can keep out of them, and the header hides them', async () => {
  test.setTimeout(120_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-whiteboard-jumps-'))
  const source = join(dir, 'jumps.whiteboard')
  const line = (id: string, x: number, y: number, dx: number, dy: number) => ({
    id,
    type: 'arrow',
    x,
    y,
    width: Math.max(1, dx),
    height: Math.max(1, dy),
    color: '#253247',
    points: [
      { x: 0, y: 0 },
      { x: dx, y: dy },
    ],
  })
  await writeFile(
    source,
    JSON.stringify({
      ...blankBoard('jumps'),
      // an upright line drawn first, and two level ones across it drawn above it
      shapes: [
        line('down', 300, 100, 0, 300),
        line('one', 100, 200, 400, 0),
        line('two', 100, 300, 400, 0),
      ],
    }),
  )
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'whiteboard-line-jumps',
    openFile: source,
  })
  try {
    const board = await waitForPageWithUrl(launched.app, '://whiteboard/')
    const hops = board.locator('[data-shape] path')
    const toggle = board.locator('.header-actions button[aria-label="Show line jumps"]')
    // a board without line jumps: every crossing is flat
    await expect(hops).toHaveCount(0)
    await expect(toggle).toHaveAttribute('aria-pressed', 'false')

    // set once for the board, every line hops the lines below it
    await board
      .locator('.header-actions button[aria-label="Grid, snapping and line jumps"]')
      .click()
    const prefs = board.locator('.popup-preferences')
    await prefs.getByLabel(/^Line jumps/).selectOption('arc')
    await expect(hops).toHaveCount(2)
    await expect(board.locator('[data-shape="one"] path')).toHaveAttribute(
      'd',
      /L190\.5 0 C190\.5 -12\.67 209\.5 -12\.67 209\.5 0/,
    )
    await expect(toggle).toHaveAttribute('aria-pressed', 'true')
    // by the board's axis: the upright line's runs hop, the level ones do not
    await prefs.getByLabel('Add line jumps to').selectOption('vertical')
    await expect(board.locator('[data-shape="down"] path')).toHaveCount(1)
    await expect(board.locator('[data-shape="one"] path')).toHaveCount(0)
    await prefs.getByLabel('Add line jumps to').selectOption('top')
    await expect(hops).toHaveCount(2)
    await board.keyboard.press('Escape')

    // one line keeps out of the board's line jumps
    const two = board.locator('[data-shape="two"]')
    const where = await two.evaluate((el) => {
      const r = el.getBoundingClientRect()
      return { x: r.x + 60, y: r.y + r.height / 2 }
    })
    await board.mouse.click(where.x, where.y)
    await board.locator('.selection-tools button[aria-label="Style"]').click()
    const style = board.locator('.popup-style')
    await style.getByLabel(/^Line jumps/).selectOption('never')
    await expect(two.locator('path')).toHaveCount(0)
    await expect(hops).toHaveCount(1)

    // the header hides them all and shows them again, keeping the style
    await toggle.click()
    await expect(hops).toHaveCount(0)
    await expect(toggle).toHaveAttribute('aria-pressed', 'false')
    await toggle.click()
    await expect(hops).toHaveCount(1)

    await board.keyboard.press('ControlOrMeta+s')
    await expect
      .poll(
        async () => {
          const saved = JSON.parse(await readFile(source, 'utf8'))
          return [saved.lineJumps, saved.shapes[2].jump]
        },
        { timeout: 15_000 },
      )
      .toEqual([{ style: 'arc' }, 'never'])
  } finally {
    await closeAndSaveVideo(launched, 'whiteboard-line-jumps')
  }
})
