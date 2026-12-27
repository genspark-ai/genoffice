import { test, expect, type Locator } from '@playwright/test'
import { mkdtemp, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { ARROW_HEADS } from '../apps/whiteboard/src/shared/board'
import { onePage } from '../apps/whiteboard/tests/one-page'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

/** One of the pane's lists by its label. */
const list = (pane: Locator, label: string) =>
  pane.getByRole('button', { name: label, exact: true })
/** Picks from it by what the option says. */
const pick = async (pane: Locator, label: string, option: string) => {
  await list(pane, label).click()
  await pane.getByRole('option', { name: option, exact: true }).click()
}

test('a line takes a mark at each end, and a straight line bends where it is pulled', async () => {
  test.setTimeout(120_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-whiteboard-line-ends-'))
  const source = join(dir, 'ends.whiteboard')
  const box = (id: string, x: number, text: string) => ({
    id,
    type: 'rectangle' as const,
    x,
    y: 100,
    width: 160,
    height: 80,
    color: '#bfdbfe',
    text,
  })
  const line = { type: 'arrow' as const, x: 0, y: 0, width: 1, height: 1, color: '#253247' }
  const ends = [
    { x: 0, y: 0 },
    { x: 1, y: 0 },
  ]
  await writeFile(
    source,
    JSON.stringify(
      onePage(
        [
          box('a', 100, 'Order'),
          box('b', 560, 'Item'),
          { ...line, id: 'l', points: ends, from: 'a', to: 'b' },
          // one line for each head, shown at both its ends
          ...ARROW_HEADS.map((head, index) => ({
            ...line,
            id: head,
            x: 100 + (index % 2) * 330,
            y: 300 + Math.floor(index / 2) * 40,
            width: 290,
            points: [
              { x: 0, y: 0 },
              { x: 290, y: 0 },
            ],
            strokeWidth: 2,
            ends: 'both' as const,
            head,
          })),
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
    const held = board.locator('[data-shape="l"]')
    await expect(held).toBeVisible()
    // every head is drawn at both ends of its line
    await expect(board.locator('[data-shape="zeroOrOne"] circle')).toHaveCount(2)
    await expect(board.locator('[data-shape="hollowDiamond"] polygon')).toHaveCount(2)

    await held.locator('polyline').first().click({ force: true })
    await board.locator('.selection-tools button[aria-label="Style"]').click()
    const panel = board.locator('.popup-style')
    await expect(list(panel, 'End')).toHaveAttribute('data-value', 'open')
    await expect(list(panel, 'Start')).toHaveAttribute('data-value', 'none')
    await pick(panel, 'Start', '╫')
    await pick(panel, 'End', '○⋲')
    // two bars at the start; a ring and a foot at the end
    await expect(held.locator('circle')).toHaveCount(1)
    await expect(list(panel, 'Start')).toHaveAttribute('data-value', 'onlyOne')
    await board.keyboard.press('Escape')

    // the one run of the line offers a bend at its middle; pulled down, the line bends there
    const fresh = board.locator('.bend-handle.new')
    await expect(fresh).toHaveCount(1)
    const from = (await fresh.boundingBox())!
    const x = from.x + from.width / 2
    const y = from.y + from.height / 2
    await board.mouse.move(x, y)
    await board.mouse.down()
    await board.mouse.move(x, y + 40, { steps: 4 })
    await board.mouse.move(x, y + 90, { steps: 4 })
    await board.mouse.up()
    const bends = board.locator('.bend-handle:not(.new)')
    const corners = async () =>
      ((await held.locator('polyline').first().getAttribute('points')) ?? '').split(' ').length
    await expect(bends).toHaveCount(1)
    await expect.poll(corners).toBe(3)
    await expect(fresh).toHaveCount(2)

    // set back on the straight run, it is no bend
    const bent = (await bends.boundingBox())!
    await board.mouse.move(bent.x + bent.width / 2, bent.y + bent.height / 2)
    await board.mouse.down()
    await board.mouse.move(x, y + 40, { steps: 4 })
    await board.mouse.move(x, y, { steps: 4 })
    await board.mouse.up()
    await expect(bends).toHaveCount(0)
    await expect.poll(corners).toBe(2)
    await board.locator('button[aria-label^="Undo"]').click()
    await expect.poll(corners).toBe(3)
  } finally {
    await closeAndSaveVideo(launched, 'whiteboard-line-ends')
  }
})
