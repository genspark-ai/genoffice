import { test, expect } from '@playwright/test'
import { mkdtemp, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { blankBoard } from '../apps/whiteboard/src/shared/board'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

test('objects copied on one whiteboard paste onto another', async () => {
  test.setTimeout(120_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-whiteboard-paste-'))
  const box = (id: string, x: number) => ({
    id,
    type: 'rectangle',
    x,
    y: 4000,
    width: 160,
    height: 100,
    color: '#bfdbfe',
    text: id,
  })
  const link = {
    id: 'link',
    type: 'arrow',
    x: 4160,
    y: 4050,
    width: 140,
    height: 1,
    color: '#111827',
    points: [
      { x: 0, y: 0 },
      { x: 140, y: 0 },
    ],
    from: 'a',
    to: 'b',
  }
  const source = join(dir, 'source.whiteboard')
  const target = join(dir, 'target.whiteboard')
  await writeFile(
    source,
    JSON.stringify({ ...blankBoard('source'), shapes: [box('a', 4000), box('b', 4300), link] }),
  )
  await writeFile(target, JSON.stringify({ ...blankBoard('target'), shapes: [box('t', 0)] }))
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'whiteboard-cross-board-paste',
    openFile: source,
  })
  try {
    const first = await waitForPageWithUrl(launched.app, '://whiteboard/')
    const shell = await waitForPageWithUrl(launched.app, 'shell/out')
    const closeAi = async (board: typeof first) => {
      const ai = board.locator('button[aria-label="Genspark AI"][aria-pressed="true"]')
      if (await ai.count()) await ai.click()
    }
    await expect(first.locator('[data-shape]')).toHaveCount(3)
    await closeAi(first)

    await shell.evaluate((path) => window.aiOffice.openPath(path), target)
    let second = first
    await expect
      .poll(async () => {
        for (const page of launched.app.windows()) {
          if (page === first) continue
          const href = await page.evaluate(() => window.location.href).catch(() => '')
          if (href.includes('://whiteboard/')) second = page
        }
        return second !== first
      })
      .toBe(true)
    const shapes = second.locator('[data-shape]')
    const menu = second.getByRole('menu')
    const canvas = second.locator('svg.canvas')
    await expect(shapes).toHaveCount(1)
    await closeAi(second)

    // nothing has been copied anywhere yet
    await canvas.click({ button: 'right', position: { x: 60, y: 60 } })
    await expect(menu.getByRole('menuitem', { name: 'Paste' })).toBeDisabled()
    await second.keyboard.press('Escape')

    await shell.locator('.tab-bar .tab-item', { hasText: 'source' }).click()
    await first.locator('[data-shape="a"] rect').first().click()
    await first.keyboard.press('ControlOrMeta+a')
    await first.keyboard.press('ControlOrMeta+c')

    await shell.locator('.tab-bar .tab-item', { hasText: 'target' }).click()
    const area = await canvas.boundingBox()
    if (!area) throw new Error('no canvas')
    const at = { x: Math.round(area.width / 2), y: area.height - 160 }
    await canvas.click({ button: 'right', position: at })
    await menu.getByRole('menuitem', { name: 'Paste' }).click()
    await expect(shapes).toHaveCount(4)
    // the copies are the selection, and sit around the pointer although they lay far off
    await expect(second.locator('.selection-box')).toHaveCount(2)
    const boxes = await Promise.all([1, 2].map((index) => shapes.nth(index).boundingBox()))
    const [left, right] = boxes.map((item) => {
      if (!item) throw new Error('nothing pasted')
      return item
    })
    expect(Math.abs((left.x + right.x + right.width) / 2 - (area.x + at.x))).toBeLessThan(3)
    expect(Math.abs(left.y + left.height / 2 - (area.y + at.y))).toBeLessThan(3)
    // new ids, and the connector joins the copies
    const ids = await shapes.evaluateAll((nodes) => nodes.map((n) => n.getAttribute('data-shape')))
    expect(ids).not.toContain('a')
    expect(new Set(ids).size).toBe(4)

    // dragging one copy takes its end of the connector along
    const arrow = () => shapes.nth(3).boundingBox()
    const before = await arrow()
    await second.keyboard.press('Escape')
    await canvas.click({ position: { x: 60, y: 60 } })
    await second.mouse.move(right.x + right.width / 2, right.y + right.height / 2)
    await second.mouse.down()
    await second.mouse.move(right.x + right.width / 2 + 80, right.y + right.height / 2, {
      steps: 5,
    })
    await second.mouse.up()
    expect((await arrow())!.width).toBeGreaterThan(before!.width + 40)

    // the keyboard pastes them too, a step aside from where the view's middle already holds one
    await second.keyboard.press('ControlOrMeta+z')
    await second.keyboard.press('ControlOrMeta+v')
    await expect(shapes).toHaveCount(7)
    await second.keyboard.press('ControlOrMeta+v')
    await expect(shapes).toHaveCount(10)
    const [one, two] = await Promise.all([4, 7].map((index) => shapes.nth(index).boundingBox()))
    expect(two!.x - one!.x).toBeGreaterThan(5)
    expect(two!.y - one!.y).toBeGreaterThan(5)

    // the source board is as it was
    await shell.locator('.tab-bar .tab-item', { hasText: 'source' }).click()
    await expect(first.locator('[data-shape]')).toHaveCount(3)
  } finally {
    await closeAndSaveVideo(launched, 'whiteboard-cross-board-paste')
  }
})
