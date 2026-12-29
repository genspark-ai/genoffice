import { test, expect } from '@playwright/test'
import { mkdtemp, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { onePage } from '../apps/whiteboard/tests/one-page'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

const MAP = `mindmap
  root((Launch))
    Market
      Ads
      Event
    Build
    Sell
`

test('a mind-map topic collapses and expands its subtopics', async () => {
  test.setTimeout(150_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-whiteboard-fold-'))
  const empty = join(dir, 'empty.whiteboard')
  const map = join(dir, 'map.mmd')
  await writeFile(empty, JSON.stringify(onePage([], 'empty')))
  await writeFile(map, MAP)
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'whiteboard-mind-map-collapse',
    openFile: empty,
  })
  try {
    const board = await waitForPageWithUrl(launched.app, '://whiteboard/')
    const ai = board.locator('button[aria-label="Genspark"][aria-pressed="true"]')
    if (await ai.count()) await ai.click()
    await board.getByRole('button', { name: 'More', exact: true }).click()
    const chooser = board.waitForEvent('filechooser')
    await board.getByRole('button', { name: /^Import diagram/ }).click()
    await (await chooser).setFiles(map)
    const shapes = board.locator('[data-shape]')
    const topic = (text: string) => board.locator('[data-shape]', { hasText: text }).first()
    await expect(shapes).toHaveCount(11)
    const shot = async (name: string) => {
      if (process.env.SHOTS) await board.screenshot({ path: `${process.env.SHOTS}/${name}.png` })
    }
    const canvas = (await board.locator('svg.canvas').boundingBox())!
    const away = () =>
      board.mouse.click(canvas.x + canvas.width - 40, canvas.y + canvas.height - 40)
    await away()
    const marks = board.locator('[data-fold]')
    await expect(marks).toHaveCount(0)

    // the selected topic with subtopics shows the mark they fold by
    await topic('Market').click()
    await expect(marks).toHaveCount(1)
    await expect(marks).toHaveAttribute('aria-expanded', 'true')
    await shot('1-mark-on-selected-topic')
    const gap = async () =>
      Math.abs((await topic('Build').boundingBox())!.y - (await topic('Market').boundingBox())!.y)
    const wide = await gap()
    await marks.click()
    // Ads, Event and their lines are off the page, kept by the topic
    await expect(shapes).toHaveCount(7)
    await expect(board.getByText('Objects: 7')).toBeVisible()
    await expect(marks).toHaveAttribute('aria-expanded', 'false')
    await expect(marks.locator('text')).toHaveText('2')
    // the topics in sight closed up
    expect(await gap()).toBeLessThan(wide)
    await away()
    await expect(marks).toHaveCount(1)
    await shot('2-collapsed')

    // Select all takes what is on the page
    await board.keyboard.press('ControlOrMeta+a')
    await expect(board.getByText('Selected: 7')).toBeVisible()
    await away()

    // found under the collapsed topic, a subtopic is brought back in sight
    await board.keyboard.press('ControlOrMeta+f')
    await board.keyboard.type('Ads')
    await board.getByRole('button', { name: 'Ads', exact: true }).click()
    await expect(shapes).toHaveCount(11)
    await expect(topic('Ads')).toBeVisible()
    await shot('3-found-and-opened')

    // from the menu, and back with the key
    await topic('Market').click({ button: 'right' })
    await shot('4-menu')
    await board.getByRole('menuitem', { name: /Collapse subtopics/ }).click()
    await expect(shapes).toHaveCount(7)
    await board.keyboard.press('ControlOrMeta+/')
    await expect(shapes).toHaveCount(11)
    await board.keyboard.press('ControlOrMeta+/')
    await expect(shapes).toHaveCount(7)

    // a collapsed topic opens to take a new subtopic
    await board.keyboard.press('Tab')
    await expect(shapes).toHaveCount(13)
    await board.keyboard.type('Pricing')
    await board.keyboard.press('ControlOrMeta+Enter')
    await expect(topic('Pricing')).toBeVisible()
    await expect(topic('Event')).toBeVisible()
    await shot('5-opened-for-new-subtopic')

    // collapsed, the topic is copied and removed as one object, its branch with it
    await topic('Market').click()
    await board.keyboard.press('ControlOrMeta+/')
    await expect(shapes).toHaveCount(7)
    // locked, it is left as it is: no mark to open it by, and the key does nothing
    await board.keyboard.press('ControlOrMeta+Shift+l')
    await expect(marks).toHaveCount(0)
    await board.keyboard.press('ControlOrMeta+/')
    await expect(shapes).toHaveCount(7)
    await board.keyboard.press('ControlOrMeta+Shift+l')
    await expect(marks).toHaveCount(1)
    await board.keyboard.press('ControlOrMeta+d')
    await expect(shapes).toHaveCount(8)
    await expect(marks).toHaveCount(2)
    await shot('6-collapsed-topic-duplicated')
    // the copy opens where it is, with a branch of its own
    await board.keyboard.press('ControlOrMeta+/')
    await expect(shapes).toHaveCount(14)
    await expect(board.locator('[data-shape]', { hasText: 'Pricing' })).toHaveCount(1)
    await shot('7-copy-opened')
    await board.keyboard.press('ControlOrMeta+z')
    await expect(shapes).toHaveCount(8)
  } finally {
    await closeAndSaveVideo(launched, 'whiteboard-mind-map-collapse')
  }
})
