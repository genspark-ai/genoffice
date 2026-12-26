import { test, expect, type Page } from '@playwright/test'
import { mkdtemp, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { onePage } from '../apps/whiteboard/tests/one-page'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

const middle = async (board: Page, selector: string) => {
  const box = (await board.locator(selector).boundingBox())!
  return { x: box.x + box.width / 2, y: box.y + box.height / 2 }
}
const drag = async (board: Page, from: { x: number; y: number }, to: { x: number; y: number }) => {
  await board.mouse.move(from.x, from.y)
  await board.mouse.down()
  await board.mouse.move((from.x + to.x) / 2, (from.y + to.y) / 2, { steps: 4 })
  await board.mouse.move(to.x, to.y, { steps: 4 })
  await board.mouse.up()
}

test('a connector end is fixed to a chosen side, and the middle run of an elbow is dragged', async () => {
  test.setTimeout(120_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-whiteboard-sides-'))
  const source = join(dir, 'sides.whiteboard')
  const box = (id: string, x: number, y: number) => ({
    id,
    type: 'rectangle' as const,
    x,
    y,
    width: 160,
    height: 80,
    color: '#bfdbfe',
    text: id,
  })
  await writeFile(
    source,
    JSON.stringify(
      onePage(
        [
          box('a', 100, 100),
          box('b', 500, 300),
          {
            id: 'l',
            type: 'arrow' as const,
            x: 264,
            y: 140,
            width: 232,
            height: 200,
            color: '#253247',
            route: 'elbow' as const,
            points: [
              { x: 0, y: 0 },
              { x: 118, y: 0 },
              { x: 118, y: 200 },
              { x: 232, y: 200 },
            ],
            from: 'a',
            to: 'b',
          },
        ],
        'sides',
      ),
    ),
  )
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'whiteboard-connector-sides',
    openFile: source,
  })
  try {
    const board = await waitForPageWithUrl(launched.app, '://whiteboard/')
    const line = board.locator('[data-shape="l"] polyline').first()
    const path = async () =>
      ((await line.getAttribute('points')) ?? '')
        .trim()
        .split(/\s+/)
        .map((pair) => pair.split(',').map(Number))
    await expect(line).toBeVisible()
    // out of the right side of one, across the middle, into the left side of the other
    await expect.poll(async () => (await path()).length).toBe(4)
    const before = await path()

    await line.click({ force: true })
    const handle = board.locator('.bend-handle.segment')
    await expect(handle).toHaveCount(1)
    const at = await middle(board, '.bend-handle.segment')
    await drag(board, at, { x: at.x + 72, y: at.y + 30 })
    // the run moves across with the pointer; the ends stay where they were
    await expect.poll(async () => (await path())[1][0]).toBeGreaterThan(before[1][0] + 40)
    const set = await path()
    expect(set[0]).toEqual(before[0])
    expect(set[3]).toEqual(before[3])
    expect(set[1][0]).toBe(set[2][0])

    // the end over the other object: its four sides are offered, and the top one takes it
    const end = await middle(board, '.endpoint-handle[data-endpoint="end"]')
    const target = (await board.locator('[data-shape="b"]').boundingBox())!
    const top = { x: target.x + target.width / 2, y: target.y }
    await board.mouse.move(end.x, end.y)
    await board.mouse.down()
    await board.mouse.move(top.x - 30, top.y + 30, { steps: 4 })
    await expect(board.locator('.connect-port')).toHaveCount(4)
    await expect(board.locator('.connect-port.on')).toHaveCount(0)
    await board.mouse.move(top.x, top.y, { steps: 4 })
    await expect(board.locator('.connect-port.on')).toHaveAttribute('data-port', 'top')
    await board.mouse.up()
    await expect(board.locator('.connect-port')).toHaveCount(0)
    // it comes down into the top side: one corner, the last run upright
    await expect.poll(async () => (await path()).length).toBe(3)
    const fixed = await path()
    expect(fixed[1][0]).toBe(fixed[2][0])
    expect(fixed[2][1]).toBeGreaterThan(fixed[1][1])

    await board.locator('button[aria-label^="Undo"]').click()
    await expect.poll(path).toEqual(set)
  } finally {
    await closeAndSaveVideo(launched, 'whiteboard-connector-sides')
  }
})
