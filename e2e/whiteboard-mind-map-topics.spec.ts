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
    await board
      .locator('.popup-templates')
      .getByRole('button', { name: 'Mind map', exact: true })
      .click()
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

test('a mind map of a board saved before its branches were marked goes on as one', async () => {
  test.setTimeout(120_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-whiteboard-old-mind-'))
  const file = join(dir, 'old.whiteboard')
  const box = (id: string, x: number, text: string) => ({
    id,
    type: 'rectangle',
    x,
    y: 0,
    width: 160,
    height: 48,
    color: '#bfdbfe',
    text,
  })
  const line = (id: string, from: string, to: string) => ({
    id,
    type: 'arrow',
    x: 0,
    y: 0,
    width: 1,
    height: 1,
    color: '#64748b',
    points: [
      { x: 0, y: 0 },
      { x: 1, y: 1 },
    ],
    from,
    to,
    route: 'elbow',
    ends: 'none',
  })
  const shapes = [
    box('root', 0, 'Plan'),
    box('right', 320, 'Build'),
    box('left', -320, 'Sell'),
    line('l1', 'root', 'right'),
    line('l2', 'root', 'left'),
  ]
  // as an earlier version wrote it: nothing says the branches are marked
  const { branches: _, ...old } = onePage(shapes as never, 'old')
  await writeFile(file, JSON.stringify(old))
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'whiteboard-old-mind-map',
    openFile: file,
  })
  try {
    const board = await waitForPageWithUrl(launched.app, '://whiteboard/')
    const all = board.locator('[data-shape]')
    await expect(all).toHaveCount(5)
    await board.locator('[data-shape]', { hasText: 'Build' }).first().click()
    await board.keyboard.press('Tab')
    await expect(all).toHaveCount(7)
  } finally {
    await closeAndSaveVideo(launched, 'whiteboard-old-mind-map')
  }
})

test('the selection bar of a topic inserts topics, a relationship, a boundary and a summary', async () => {
  test.setTimeout(120_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-whiteboard-mind-bar-'))
  const empty = join(dir, 'empty.whiteboard')
  await writeFile(empty, JSON.stringify(onePage([], 'empty')))
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'whiteboard-mind-map-bar',
    openFile: empty,
  })
  try {
    const board = await waitForPageWithUrl(launched.app, '://whiteboard/')
    // the assistant's panel opens a moment after the board and would lie over the left topics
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
    const bar = board.getByRole('toolbar', { name: 'Selection tools' })
    const press = (name: string) => bar.getByRole('button', { name, exact: true }).click()
    const name = async (text: string) => {
      await board.keyboard.type(text)
      await board.keyboard.press('ControlOrMeta+Enter')
    }
    // the map grows past a small window: it is brought back into view before a topic is picked
    const pick = async (text: string) => {
      await board.getByRole('button', { name: 'Fit board to screen' }).click()
      await topic(text).click()
    }
    const shot = async (file: string) => {
      if (process.env.SHOTS) await board.screenshot({ path: `${process.env.SHOTS}/${file}.png` })
    }
    // a summary is a brace beside its topics, as tall as they are, its name beyond it
    const braced = async (summary: string, text: string) => {
      const [brace, inner] = [
        (await topic(summary).boundingBox())!,
        (await topic(text).boundingBox())!,
      ]
      return (
        brace.x >= inner.x + inner.width &&
        brace.y <= inner.y + 1 &&
        brace.y + brace.height >= inner.y + inner.height - 1
      )
    }
    await expect(shapes).toHaveCount(9)

    // a subtopic and a topic beside it, from the buttons
    await pick('Topic 1')
    await shot('bar-1-topic-selected')
    await press('Add subtopic')
    await name('Detail')
    await expect(shapes).toHaveCount(11)
    await pick('Detail')
    await press('Add topic beside')
    await name('More')
    await expect(shapes).toHaveCount(13)

    // a parent between a topic and the central one: the central topic has no such button
    await pick('Topic 1')
    await press('Add parent topic')
    await name('Group')
    await expect(shapes).toHaveCount(15)
    await pick('Central topic')
    await expect(bar.getByRole('button', { name: 'Add parent topic' })).toBeDisabled()

    // a relationship to the topic picked next
    await pick('Topic 2')
    await press('Add relationship')
    await pick('Topic 3')
    await expect(shapes).toHaveCount(16)

    // a boundary around a topic and all under it, and a summary named at once
    await pick('Topic 4')
    await press('Add boundary')
    await expect(shapes).toHaveCount(17)
    await pick('Topic 2')
    await press('Add summary')
    // the name is typed where it is written: beyond the brace, not over the topics
    const typing = (await board.locator('textarea.text-editor').boundingBox())!
    const beside = (await topic('Topic 2').boundingBox())!
    expect(typing.x).toBeGreaterThanOrEqual(beside.x + beside.width)
    expect(typing.width).toBeGreaterThan(20)
    await name('Next quarter')
    await expect(shapes).toHaveCount(18)
    // the stand-in name was selected, so what is typed replaces it
    await expect(board.locator('[data-shape]', { hasText: 'Summary' })).toHaveCount(0)
    if (process.env.SHOTS) await board.screenshot({ path: `${process.env.SHOTS}/summary.png` })
    expect(await braced('Next quarter', 'Topic 2')).toBe(true)
    expect(await braced('Next quarter', 'Topic 1')).toBe(false)

    // the map is still one: a topic in the summary takes a subtopic, and stays in it
    const canvas = (await board.locator('svg.canvas').boundingBox())!
    await board.mouse.click(canvas.x + canvas.width - 40, canvas.y + canvas.height - 40)
    await pick('Topic 2')
    await board.keyboard.press('Tab')
    await name('Last')
    await expect(shapes).toHaveCount(20)
    expect(await braced('Next quarter', 'Last')).toBe(true)
    expect(await braced('Next quarter', 'Topic 2')).toBe(true)

    // a relationship that was started is called off by anything else done to the board
    await pick('Topic 3')
    await press('Add relationship')
    await press('Add subtopic')
    await name('Aside')
    await expect(shapes).toHaveCount(22)
    await pick('Central topic')
    await shot('bar-2-after-inserts')
  } finally {
    await closeAndSaveVideo(launched, 'whiteboard-mind-map-bar')
  }
})

test('a mind map is typed in a row with Enter and Tab, walked with the arrows and rearranged by dragging', async () => {
  test.setTimeout(120_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-whiteboard-mind-keys-'))
  const empty = join(dir, 'empty.whiteboard')
  await writeFile(empty, JSON.stringify(onePage([], 'empty')))
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'whiteboard-mind-map-keys',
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
    const box = async (text: string) => (await topic(text).boundingBox())!
    const fit = () => board.getByRole('button', { name: 'Fit board to screen' }).click()
    const shot = async (file: string) => {
      if (process.env.SHOTS) await board.screenshot({ path: `${process.env.SHOTS}/${file}.png` })
    }
    await expect(shapes).toHaveCount(9)

    // Enter adds a topic beside and ends its typing; Tab ends it and starts a subtopic
    await fit()
    await topic('Topic 1').click()
    await board.keyboard.press('Enter')
    await board.keyboard.type('Beside')
    await board.keyboard.press('Enter')
    await expect(shapes).toHaveCount(11)
    await board.keyboard.press('Tab')
    await board.keyboard.type('One')
    await board.keyboard.press('Tab')
    await board.keyboard.type('Two')
    await board.keyboard.press('Enter')
    await expect(shapes).toHaveCount(15)
    await expect(board.locator('textarea.text-editor')).toHaveCount(0)
    await fit()
    const [center, beside, one, two] = [
      await box('Central topic'),
      await box('Beside'),
      await box('One'),
      await box('Two'),
    ]
    const right = beside.x > center.x
    const outward = (a: { x: number }, b: { x: number }) => (right ? a.x > b.x : a.x < b.x)
    expect(outward(one, beside)).toBe(true)
    expect(outward(two, one)).toBe(true)

    // Enter on the central topic adds a main topic
    await topic('Central topic').click()
    await board.keyboard.press('Enter')
    await board.keyboard.type('Main')
    await board.keyboard.press('Enter')
    await expect(shapes).toHaveCount(17)

    // the arrows walk the map: from a subtopic back to the topic it hangs from
    await fit()
    await topic('Two').click()
    await board.keyboard.press(right ? 'ArrowLeft' : 'ArrowRight')
    await board.keyboard.press('F2')
    await board.keyboard.type('!')
    await board.keyboard.press('Enter')
    await expect(board.locator('[data-shape]', { hasText: /^(!One|One!)$/ })).toHaveCount(1)
    await shot('keys-1-typed-in-a-row')

    // a topic dragged beside another hangs from it, with what is under it
    await fit()
    const from = await box('Beside')
    const to = await box('Topic 2')
    await board.mouse.move(from.x + from.width / 2, from.y + from.height / 2)
    await board.mouse.down()
    const drop = {
      x: right ? to.x + to.width + 40 : to.x - 40,
      y: to.y + to.height / 2,
    }
    await board.mouse.move((from.x + drop.x) / 2, (from.y + drop.y) / 2, { steps: 6 })
    await board.mouse.move(drop.x, drop.y, { steps: 6 })
    await expect(board.locator('.connect-target')).toHaveCount(1)
    await shot('keys-2-dragging')
    await board.mouse.up()
    await expect(shapes).toHaveCount(17)
    await fit()
    const [parent, moved, kid] = [await box('Topic 2'), await box('Beside'), await box('One')]
    expect(outward(moved, parent)).toBe(true)
    expect(outward(kid, moved)).toBe(true)
    expect(Math.abs(moved.y + moved.height / 2 - (parent.y + parent.height / 2))).toBeLessThan(
      parent.height * 2,
    )
    await shot('keys-3-dropped')

    // a topic is copied with all under it, and deleted with it: the topic it hung from is
    // picked next, so a second Delete takes that one
    await topic('Beside').click()
    await board.keyboard.press('ControlOrMeta+d')
    await expect(shapes).toHaveCount(22)
    await board.keyboard.press('ControlOrMeta+z')
    await expect(shapes).toHaveCount(17)
    await fit()
    // a second click on the same topic so soon would be a double click
    await topic('Two').click()
    await topic('Beside').click()
    await shot('delete-1-before')
    await board.keyboard.press('Delete')
    await expect(shapes).toHaveCount(11)
    await expect(topic('Two')).toHaveCount(0)
    await fit()
    await shot('delete-2-branch-gone')
    await board.keyboard.press('Delete')
    await expect(shapes).toHaveCount(9)
    await expect(topic('Topic 2')).toHaveCount(0)
    await board.keyboard.press('ControlOrMeta+z')
    await board.keyboard.press('ControlOrMeta+z')
    await expect(shapes).toHaveCount(17)
  } finally {
    await closeAndSaveVideo(launched, 'whiteboard-mind-map-keys')
  }
})
