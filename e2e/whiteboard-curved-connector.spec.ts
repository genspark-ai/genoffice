import { test, expect } from '@playwright/test'
import { mkdtemp, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { onePage } from '../apps/whiteboard/tests/one-page'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

test('a connector is made curved, follows its objects, and goes back to straight', async () => {
  test.setTimeout(120_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-whiteboard-curved-'))
  const source = join(dir, 'curved.whiteboard')
  const node = (id: string, x: number, y: number) => ({
    id,
    type: 'rectangle',
    x,
    y,
    width: 120,
    height: 60,
    color: '#bfdbfe',
    text: id,
  })
  await writeFile(
    source,
    JSON.stringify(
      onePage(
        [
          node('a', 100, 100),
          node('b', 420, 300),
          {
            id: 'ab',
            type: 'arrow',
            x: 220,
            y: 130,
            width: 200,
            height: 200,
            color: '#253247',
            points: [
              { x: 0, y: 0 },
              { x: 200, y: 200 },
            ],
            from: 'a',
            to: 'b',
          },
        ],
        'curved',
      ),
    ),
  )
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'whiteboard-curved-connector',
    openFile: source,
  })
  try {
    const board = await waitForPageWithUrl(launched.app, '://whiteboard/')
    const line = board.locator('[data-shape="ab"] polyline').nth(1)
    const count = async () => ((await line.getAttribute('points')) ?? '').split(' ').length
    await expect.poll(count).toBe(2)
    await board.locator('[data-shape="ab"] polyline').first().click({ force: true })
    const tools = board.locator('.selection-tools')
    const curved = tools.getByRole('button', { name: 'Curved connector' })
    await expect(tools.getByRole('button', { name: 'Straight connector' })).toHaveAttribute(
      'aria-pressed',
      'true',
    )
    await curved.click()
    await expect(curved).toHaveAttribute('aria-pressed', 'true')
    await expect.poll(count).toBeGreaterThan(8)
    // level out of the first object and into the second
    const ends = async () => {
      const points = ((await line.getAttribute('points')) ?? '')
        .split(' ')
        .map((pair) => pair.split(',').map(Number))
      return [points[0][1], points[points.length - 1][1]]
    }
    const [before] = await ends()

    // the curve follows an object that is moved
    await board.keyboard.press('Escape')
    await expect(async () => {
      const box = (await board.locator('[data-shape="b"] rect').first().boundingBox())!
      await board.mouse.move(box.x + box.width / 2, box.y + box.height / 2)
      await board.mouse.down()
      await board.mouse.move(box.x + box.width / 2 + 40, box.y + box.height / 2 + 120, { steps: 6 })
      await board.mouse.up()
      expect((await ends())[1] - before).toBeGreaterThan(240)
    }).toPass()
    await expect.poll(count).toBeGreaterThan(8)

    await board.locator('[data-shape="ab"] polyline').first().click({ force: true })
    await tools.getByRole('button', { name: 'Elbow connector' }).click()
    await expect.poll(count).toBe(4)
    await tools.getByRole('button', { name: 'Straight connector' }).click()
    await expect.poll(count).toBe(2)
  } finally {
    await closeAndSaveVideo(launched, 'whiteboard-curved-connector')
  }
})
