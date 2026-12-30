import { test, expect } from '@playwright/test'
import { mkdtemp, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { onePage } from '../apps/whiteboard/tests/one-page'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

test('a mind map is put into each of the other structures, and grows in them', async () => {
  test.setTimeout(120_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-whiteboard-mind-structure-'))
  const empty = join(dir, 'empty.whiteboard')
  await writeFile(empty, JSON.stringify(onePage([], 'empty')))
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'whiteboard-mind-map-structure',
    openFile: empty,
  })
  try {
    const board = await waitForPageWithUrl(launched.app, '://whiteboard/')
    const ai = board.locator('button[aria-label="Genspark"][aria-pressed="true"]')
    await ai.waitFor({ timeout: 5000 }).catch(() => {})
    if (await ai.count()) await ai.click()
    await expect(ai).toHaveCount(0)
    await board.locator('button[aria-label="Templates"]').click()
    await board
      .locator('.popup-templates')
      .getByRole('button', { name: 'Mind map', exact: true })
      .click()
    const shapes = board.locator('[data-shape]')
    const topic = (text: string) => board.locator('[data-shape]', { hasText: text }).first()
    const mid = async (text: string) => {
      const box = (await topic(text).boundingBox())!
      return { x: box.x + box.width / 2, y: box.y + box.height / 2, left: box.x }
    }
    const fit = () => board.getByRole('button', { name: 'Fit board to screen' }).click()
    const shot = async (file: string) => {
      if (process.env.SHOTS) await board.screenshot({ path: `${process.env.SHOTS}/${file}.png` })
    }
    const structure = async (name: string, on = 'Topic 2') => {
      await fit()
      await topic(on).click()
      await board.getByRole('button', { name: 'Structure', exact: true }).click()
      const menu = board.locator('.popup-structure')
      // the menu opens beside the selection bar, clear of it
      const [bar, box] = await Promise.all(
        [board.locator('.selection-tools'), menu].map(async (at) => (await at.boundingBox())!),
      )
      const apart = (from: number, size: number, to: number, other: number) =>
        Math.max(to - (from + size), from - (to + other))
      const gap = Math.max(
        apart(bar.x, bar.width, box.x, box.width),
        apart(bar.y, bar.height, box.y, box.height),
      )
      expect(gap).toBeGreaterThanOrEqual(0)
      expect(gap).toBeLessThan(40)
      const row = menu.getByRole('button', { name })
      await row.click()
      await expect(row).toHaveAttribute('aria-current', 'page')
      await board.keyboard.press('Escape')
      await fit()
    }
    const main = ['Topic 1', 'Topic 2', 'Topic 3', 'Topic 4']
    await expect(shapes).toHaveCount(9)
    await fit()
    await topic('Topic 1').click()
    await board.keyboard.press('Tab')
    await board.keyboard.type('One')
    await board.keyboard.press('Enter')
    await board.keyboard.press('Enter')
    await board.keyboard.type('Two')
    await board.keyboard.press('Enter')
    await expect(shapes).toHaveCount(13)
    await fit()
    await shot('structure-0-mind-map')

    // a logic chart: every topic to the right of the central one, in the order they were
    await structure('Logic chart (right)')
    const center = await mid('Central topic')
    const right = await Promise.all(main.map(mid))
    for (const at of right) expect(at.x).toBeGreaterThan(center.x)
    expect(right.map((at) => at.y)).toEqual([...right.map((at) => at.y)].sort((a, b) => a - b))
    // a new main topic goes on on that side
    await topic('Central topic').click()
    await board.keyboard.press('Enter')
    await board.keyboard.type('Five')
    await board.keyboard.press('Enter')
    await expect(shapes).toHaveCount(15)
    await fit()
    expect((await mid('Five')).x).toBeGreaterThan((await mid('Central topic')).x)
    expect((await mid('Five')).y).toBeGreaterThan((await mid('Topic 4')).y)
    await shot('structure-1-logic-chart')

    // an org chart: the main topics in a row under the central one, subtopics under them
    await structure('Org chart')
    const row = await Promise.all([...main, 'Five'].map(mid))
    for (const at of row) expect(Math.abs(at.y - row[0].y)).toBeLessThan(2)
    expect(row[0].y).toBeGreaterThan((await mid('Central topic')).y)
    expect(row.map((at) => at.x)).toEqual([...row.map((at) => at.x)].sort((a, b) => a - b))
    expect((await mid('One')).y).toBeGreaterThan(row[0].y)
    expect((await mid('One')).x).toBeLessThan((await mid('Two')).x)
    // Tab adds a subtopic under, Enter a topic beside it in the row; the arrows walk the rows
    await topic('Topic 3').click()
    await board.keyboard.press('Tab')
    await board.keyboard.type('Under')
    await board.keyboard.press('Enter')
    await board.keyboard.press('Enter')
    await board.keyboard.type('Beside')
    await board.keyboard.press('Enter')
    await expect(shapes).toHaveCount(19)
    await fit()
    const [under, beside, three] = [await mid('Under'), await mid('Beside'), await mid('Topic 3')]
    expect(under.y).toBeGreaterThan(three.y)
    expect(Math.abs(beside.y - under.y)).toBeLessThan(2)
    expect(beside.x).toBeGreaterThan(under.x)
    await board.keyboard.press('ArrowLeft')
    await board.keyboard.press('ArrowUp')
    await board.keyboard.press('F2')
    await board.keyboard.type('!')
    await board.keyboard.press('Enter')
    await expect(board.locator('[data-shape]', { hasText: /^(!Topic 3|Topic 3!)$/ })).toHaveCount(1)
    await fit()
    await shot('structure-2-org-chart')

    // a tree chart: a list, each topic set in under the one it hangs from
    await structure('Tree chart')
    const list = ['Central topic', 'Topic 1', 'One', 'Two', 'Topic 2', 'Topic 3', 'Under', 'Beside']
    const lines = await Promise.all(list.map(mid))
    expect(lines.map((at) => at.y)).toEqual([...lines.map((at) => at.y)].sort((a, b) => a - b))
    expect(Math.abs(lines[1].left - lines[4].left)).toBeLessThan(2)
    expect(lines[2].left).toBeGreaterThan(lines[1].left)
    expect(lines[1].left).toBeGreaterThan(lines[0].left)
    await shot('structure-3-tree-chart')

    // a collapsed topic shows its count under it, and opens again as a list
    await topic('Topic 1').click()
    await board.keyboard.press('ControlOrMeta+/')
    await expect(shapes).toHaveCount(15)
    const mark = (await board.locator('.fold-mark').boundingBox())!
    const shut = (await topic('Topic 1').boundingBox())!
    expect(mark.y).toBeGreaterThan(shut.y + shut.height - 2)
    await board.keyboard.press('ControlOrMeta+/')
    await expect(shapes).toHaveCount(19)

    // a timeline: the main topics along a line out of the central one, lists above and below
    await structure('Timeline')
    const line = await mid('Central topic')
    const along = await Promise.all([...main, 'Five'].map(mid))
    for (const at of along) expect(Math.abs(at.y - line.y)).toBeLessThan(2)
    expect(along.map((at) => at.x)).toEqual([...along.map((at) => at.x)].sort((a, b) => a - b))
    expect(along[0].x).toBeGreaterThan(line.x)
    expect((await mid('One')).y).toBeLessThan(line.y)
    expect((await mid('Under')).y).toBeLessThan(line.y)
    await shot('structure-4-timeline')

    // a fishbone: bones above and below a spine in turn, the main topics at their far ends
    await structure('Fishbone')
    const spine = await mid('Central topic')
    const bones = await Promise.all([...main, 'Five'].map(mid))
    bones.forEach((at, index) =>
      expect(index % 2 ? at.y : spine.y).toBeGreaterThan(index % 2 ? spine.y : at.y),
    )
    expect((await mid('One')).y).toBeGreaterThan(bones[0].y)
    expect((await mid('One')).y).toBeLessThan(spine.y)
    await shot('structure-5-fishbone')
    // the central topic takes the whole fishbone along when it is dragged
    const before = await mid('Topic 4')
    await board.mouse.move(spine.x, spine.y)
    await board.mouse.down()
    await board.mouse.move(spine.x + 30, spine.y + 20, { steps: 4 })
    await board.mouse.move(spine.x + 60, spine.y + 40, { steps: 4 })
    await board.mouse.up()
    const after = await mid('Topic 4')
    expect(Math.abs(after.x - before.x - 60)).toBeLessThan(3)
    expect(Math.abs(after.y - before.y - 40)).toBeLessThan(3)
    await expect(shapes).toHaveCount(19)

    // back to a mind map: topics to both sides again
    await structure('Mind map')
    const back = await mid('Central topic')
    const sides = await Promise.all([...main, 'Five'].map(mid))
    expect(sides.some((at) => at.x < back.x)).toBe(true)
    expect(sides.some((at) => at.x > back.x)).toBe(true)
    await shot('structure-6-mind-map-again')
  } finally {
    await closeAndSaveVideo(launched, 'whiteboard-mind-map-structure')
  }
})
