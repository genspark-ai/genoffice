import { test, expect, type Locator } from '@playwright/test'
import { mkdtemp, readFile, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { onePage } from '../apps/whiteboard/tests/one-page'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

/** Picks from one of the pane's lists by its label. */
const pick = async (pane: Locator, label: string | RegExp, option: string) => {
  await pane.getByRole('button', { name: label }).click()
  await pane.getByRole('option', { name: option, exact: true }).click()
}

test('line jumps are set once for the board, a line can keep out of them, and the grid panel hides them', async () => {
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
    JSON.stringify(
      // an upright line drawn first, and two level ones across it drawn above it. The
      // board opens centred on them: kept close together, they stay in the middle of a
      // small window (CI's screen is 640 by 480), clear of the bars along its edges
      onePage(
        [
          line('down', 300, 20, 0, 120),
          line('one', 100, 60, 400, 0),
          line('two', 100, 100, 400, 0),
        ],
        'jumps',
      ),
    ),
  )
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'whiteboard-line-jumps',
    openFile: source,
  })
  try {
    const board = await waitForPageWithUrl(launched.app, '://whiteboard/')
    // the AI panel floats over the left of the board in a small window (CI's screen is
    // 640 by 480), where it would take the click meant for a line
    // the button is waited for: asked before it is drawn, the panel would stay open
    const ai = board.locator('button[aria-label="Genspark"]')
    await expect(ai).toBeVisible()
    if ((await ai.getAttribute('aria-pressed')) === 'true') {
      await ai.click()
      await expect(ai).toHaveAttribute('aria-pressed', 'false')
    }
    const hops = board.locator('[data-shape] path')
    const toggle = board.locator('.popup-preferences').getByLabel('Show line jumps')
    // a board without line jumps: every crossing is flat
    await expect(hops).toHaveCount(0)

    // set once for the board, every line hops the lines below it
    await board.locator('.view-tools button[aria-label="Grid, snapping and line jumps"]').click()
    const prefs = board.locator('.popup-preferences')
    await expect(toggle).not.toBeChecked()
    await pick(prefs, /^Line jumps/, '──⌒──')
    await expect(hops).toHaveCount(2)
    await expect(board.locator('[data-shape="one"] path')).toHaveAttribute(
      'd',
      /L190\.5 0 C190\.5 -12\.67 209\.5 -12\.67 209\.5 0/,
    )
    await expect(toggle).toBeChecked()
    // by the board's axis: the upright line's runs hop, the level ones do not
    await pick(prefs, 'Add line jumps to', 'Vertical lines')
    await expect(board.locator('[data-shape="down"] path')).toHaveCount(1)
    await expect(board.locator('[data-shape="one"] path')).toHaveCount(0)
    await pick(prefs, 'Add line jumps to', 'Line on top')
    await expect(hops).toHaveCount(2)
    await board.keyboard.press('Escape')

    // one line keeps out of the board's line jumps
    const two = board.locator('[data-shape="two"]')
    // clicked on the line itself, clear of its hop: what lies at that point is checked
    // first, so a click something else would take fails here and names it
    const hit = (await two.locator('polyline').first().boundingBox())!
    const point = { x: hit.x + hit.width * 0.75, y: hit.y + hit.height / 2 }
    const under = await board.evaluate(({ x, y }) => {
      const el = document.elementFromPoint(x, y)
      if (!el) return 'nothing: the point is outside the window'
      return el.closest('[data-shape]')?.getAttribute('data-shape') ?? el.tagName
    }, point)
    expect(under).toBe('two')
    await board.mouse.click(point.x, point.y)
    await board.locator('.selection-tools button[aria-label="Style"]').click()
    const style = board.locator('.popup-style')
    await pick(style, /^Line jumps/, 'Never')
    await expect(two.locator('path')).toHaveCount(0)
    await expect(hops).toHaveCount(1)

    // the grid panel's checkbox hides them all and shows them again, keeping the style
    await board.locator('.view-tools button[aria-label="Grid, snapping and line jumps"]').click()
    await toggle.click()
    await expect(hops).toHaveCount(0)
    await expect(toggle).not.toBeChecked()
    await toggle.click()
    await expect(hops).toHaveCount(1)

    await board.keyboard.press('ControlOrMeta+s')
    await expect
      .poll(
        async () => {
          const saved = JSON.parse(await readFile(source, 'utf8'))
          return [saved.pages[0].lineJumps, saved.pages[0].shapes[2].jump]
        },
        { timeout: 15_000 },
      )
      .toEqual([{ style: 'arc' }, 'never'])
  } finally {
    await closeAndSaveVideo(launched, 'whiteboard-line-jumps')
  }
})
