import { test, expect } from '@playwright/test'
import { mkdtemp, readFile, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { onePage } from '../apps/whiteboard/tests/one-page'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

test('an elbow connector set to go round objects passes round the one in its way', async () => {
  test.setTimeout(120_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-whiteboard-avoid-'))
  const source = join(dir, 'avoid.whiteboard')
  const box = (id: string, x: number, y: number, width: number, height: number, text: string) => ({
    id,
    type: 'rectangle',
    x,
    y,
    width,
    height,
    color: '#dbeafe',
    text,
  })
  await writeFile(
    source,
    JSON.stringify(
      // kept close together: they stay in the middle of a small window (CI's screen is 640
      // by 480), clear of the bars along its edges
      onePage(
        [
          box('a', 0, 0, 100, 60, 'From'),
          box('b', 320, 0, 100, 60, 'To'),
          box('wall', 190, -20, 40, 100, ''),
          {
            id: 'line',
            type: 'arrow',
            x: 104,
            y: 30,
            width: 212,
            height: 1,
            color: '#253247',
            route: 'elbow',
            from: 'a',
            to: 'b',
            points: [
              { x: 0, y: 0 },
              { x: 212, y: 0 },
            ],
          },
        ],
        'avoid',
      ),
    ),
  )
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'whiteboard-avoid-route',
    openFile: source,
  })
  try {
    const board = await waitForPageWithUrl(launched.app, '://whiteboard/')
    const ai = board.locator('button[aria-label="Genspark"]')
    await expect(ai).toBeVisible()
    if ((await ai.getAttribute('aria-pressed')) === 'true') {
      await ai.click()
      await expect(ai).toHaveAttribute('aria-pressed', 'false')
    }
    const line = board.locator('[data-shape="line"] polyline').first()
    const corners = async () =>
      ((await line.getAttribute('points')) ?? '').trim().split(/\s+/).length
    // straight through the object between its ends
    expect(await corners()).toBe(2)

    const hit = (await line.boundingBox())!
    await board.mouse.click(hit.x + hit.width * 0.2, hit.y + hit.height / 2)
    await board.locator('.selection-tools button[aria-label="Style"]').click()
    const round = board.locator('.popup-style').getByLabel('Go round objects')
    await round.check()
    await expect.poll(corners).toBe(4)
    // over the object, clear of it
    const wall = (await board.locator('[data-shape="wall"]').boundingBox())!
    expect((await line.boundingBox())!.y).toBeLessThan(wall.y)

    await board.keyboard.press('ControlOrMeta+s')
    await expect
      .poll(async () => JSON.parse(await readFile(source, 'utf8')).pages[0].shapes[3].avoid, {
        timeout: 15_000,
      })
      .toBe(true)

    await round.uncheck()
    await expect.poll(corners).toBe(2)
    // keys are the pane's while it is open: closed, the board takes the step back
    await board.keyboard.press('Escape')
    await expect(board.locator('.popup-style')).toHaveCount(0)
    await board.keyboard.press('ControlOrMeta+z')
    await expect.poll(corners).toBe(4)
  } finally {
    await closeAndSaveVideo(launched, 'whiteboard-avoid-route')
  }
})
