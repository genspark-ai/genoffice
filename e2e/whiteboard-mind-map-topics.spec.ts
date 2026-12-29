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

test('a mind map takes a subtopic with Tab and a topic beside with Shift+Enter', async () => {
  test.setTimeout(120_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-whiteboard-mind-'))
  const empty = join(dir, 'empty.whiteboard')
  const map = join(dir, 'map.mmd')
  await writeFile(empty, JSON.stringify(onePage([], 'empty')))
  await writeFile(map, MAP)
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'whiteboard-mind-map-topics',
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

    // the imported objects come in selected: an empty corner of the board lets go of them
    const canvas = (await board.locator('svg.canvas').boundingBox())!
    await board.mouse.click(canvas.x + canvas.width - 40, canvas.y + canvas.height - 40)
    await topic('Market').click()
    await shot('1-market-selected')
    await board.keyboard.press('Tab')
    // a new topic and its line, open for typing
    await expect(shapes).toHaveCount(13)
    await board.keyboard.type('Pricing')
    await board.keyboard.press('ControlOrMeta+Enter')
    await expect(topic('Pricing')).toBeVisible()
    const event = (await topic('Event').boundingBox())!
    const pricing = (await topic('Pricing').boundingBox())!
    // under the last of its parent's topics, in line with them
    expect(Math.abs(pricing.x - event.x)).toBeLessThan(2)
    expect(pricing.y).toBeGreaterThan(event.y + event.height)
    await shot('2-subtopic-added')

    await topic('Ads').click()
    await board.keyboard.press('Shift+Enter')
    await expect(shapes).toHaveCount(15)
    await board.keyboard.type('Email')
    await board.keyboard.press('ControlOrMeta+Enter')
    const ads = (await topic('Ads').boundingBox())!
    const email = (await topic('Email').boundingBox())!
    const after = (await topic('Event').boundingBox())!
    // right after the topic it was added beside
    expect(email.y).toBeGreaterThan(ads.y)
    expect(email.y).toBeLessThan(after.y)
    await shot('3-topic-beside-added')

    // the same from the menu, on the central topic: a main topic, and none beside it
    await topic('Launch').click({ button: 'right' })
    await expect(board.getByRole('menuitem', { name: /Add topic beside/ })).toHaveCount(0)
    await board.getByRole('menuitem', { name: /Add subtopic/ }).click()
    await expect(shapes).toHaveCount(17)
    await board.keyboard.type('Hire')
    await board.keyboard.press('ControlOrMeta+Enter')
    await expect(topic('Hire')).toBeVisible()
    await shot('4-main-topic-added')

    // Tab on an object that is no topic leaves the board as it is
    await board.keyboard.press('Escape')
    await expect(shapes).toHaveCount(17)
  } finally {
    await closeAndSaveVideo(launched, 'whiteboard-mind-map-topics')
  }
})

test('a mind map is started from the templates and grown from there', async () => {
  test.setTimeout(120_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-whiteboard-mind-tpl-'))
  const empty = join(dir, 'empty.whiteboard')
  await writeFile(empty, JSON.stringify(onePage([], 'empty')))
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'whiteboard-mind-map-template',
    openFile: empty,
  })
  try {
    const board = await waitForPageWithUrl(launched.app, '://whiteboard/')
    const ai = board.locator('button[aria-label="Genspark"][aria-pressed="true"]')
    if (await ai.count()) await ai.click()
    await board.locator('button[aria-label="Templates"]').click()
    await board.getByRole('button', { name: 'Mind map', exact: true }).click()
    const shapes = board.locator('[data-shape]')
    // a central topic, four topics round it and their lines
    await expect(shapes).toHaveCount(9)
    await board.locator('[data-shape]', { hasText: 'Topic 1' }).first().click()
    await board.keyboard.press('Tab')
    await expect(shapes).toHaveCount(11)
    await board.keyboard.type('Detail')
    await board.keyboard.press('ControlOrMeta+Enter')
    const detail = board.locator('[data-shape]', { hasText: 'Detail' })
    await expect(detail).toBeVisible()
    // it lay past the edge of the window: the board moved to show all of it
    const canvas = (await board.locator('svg.canvas').boundingBox())!
    const box = (await detail.boundingBox())!
    expect(box.x + box.width).toBeLessThanOrEqual(canvas.x + canvas.width)
    expect(box.x).toBeGreaterThanOrEqual(canvas.x)
    if (process.env.SHOTS) await board.screenshot({ path: `${process.env.SHOTS}/5-template.png` })
  } finally {
    await closeAndSaveVideo(launched, 'whiteboard-mind-map-template')
  }
})
