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

test('plan and flowchart templates, topic levels and a two-finger pinch', async () => {
  test.setTimeout(150_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-whiteboard-levels-'))
  const empty = join(dir, 'empty.whiteboard')
  const map = join(dir, 'map.mmd')
  await writeFile(empty, JSON.stringify(onePage([], 'empty')))
  await writeFile(map, MAP)
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'whiteboard-templates-levels-pinch',
    openFile: empty,
  })
  try {
    const board = await waitForPageWithUrl(launched.app, '://whiteboard/')
    const ai = board.locator('button[aria-label="Genspark"]')
    if ((await ai.getAttribute('aria-pressed')) !== 'true') await ai.click()
    // an empty board has nothing to extract from: the prompt comes with the first objects
    const extract = board.getByRole('button', { name: 'Extract action items' })
    await expect(board.locator('.ai-panel')).toBeVisible()
    await expect(extract).toHaveCount(0)
    const shot = async (name: string) => {
      if (process.env.SHOTS) await board.screenshot({ path: `${process.env.SHOTS}/${name}.png` })
    }
    await ai.click()

    const shapes = board.locator('[data-shape]')
    const templates = board.locator('.popup-templates')
    const named = (text: string) => board.locator('[data-shape]', { hasText: text }).first()
    const clear = async () => {
      await board.locator('svg.canvas').focus()
      await board.keyboard.press('ControlOrMeta+a')
      await board.keyboard.press('Delete')
      await expect(shapes).toHaveCount(0)
    }
    await board.locator('button[aria-label="Templates"]').click()
    await shot('2a-templates')
    await templates.getByRole('button', { name: 'Project plan', exact: true }).click()
    // four columns, a note in each
    await expect(shapes).toHaveCount(8)
    for (const title of ['Goals', 'Milestones', 'Tasks', 'Risks'])
      await expect(named(title)).toBeVisible()
    await shot('2-project-plan')
    await ai.click()
    await expect(extract).toBeVisible()
    await shot('1-action-items-prompt')
    await ai.click()
    await clear()

    await board.locator('button[aria-label="Templates"]').click()
    await templates.getByRole('button', { name: 'Flowchart', exact: true }).click()
    // six steps and the six lines between them
    await expect(shapes).toHaveCount(12)
    for (const text of ['Start', 'Done right?', 'Go on', 'Fix it', 'End', 'Yes', 'No'])
      await expect(named(text)).toBeVisible()
    await shot('3-flowchart')
    // a second template lands beside the first, not on it
    const flowchart = 12
    await board.locator('button[aria-label="Templates"]').click()
    await templates.getByRole('button', { name: 'Kanban', exact: true }).click()
    await expect(shapes).toHaveCount(flowchart + 6)
    const boxes = await shapes.evaluateAll((all) =>
      all.map((one) => {
        const { left, right } = one.getBoundingClientRect()
        return { left, right }
      }),
    )
    const right = Math.max(...boxes.slice(0, flowchart).map((one) => one.right))
    const left = Math.min(...boxes.slice(flowchart).map((one) => one.left))
    expect(left).toBeGreaterThan(right)
    await shot('3a-kanban-beside')
    await clear()

    await board.getByRole('button', { name: 'More', exact: true }).click()
    const chooser = board.waitForEvent('filechooser')
    await board.getByRole('button', { name: /^Import diagram/ }).click()
    await (await chooser).setFiles(map)
    await expect(shapes).toHaveCount(11)
    const canvas = (await board.locator('svg.canvas').boundingBox())!
    await board.mouse.click(canvas.x + canvas.width - 40, canvas.y + canvas.height - 40)
    const x = async (text: string) => (await named(text).boundingBox())!.x
    const y = async (text: string) => (await named(text).boundingBox())!.y
    const level = { market: await x('Market'), event: await x('Event') }
    await shot('4-map-before')

    // Shift+Tab: Event leaves Market and stands after it as a main topic
    await named('Event').click()
    await board.keyboard.press('Shift+Tab')
    await expect
      .poll(async () => Math.abs((await x('Event')) - (await x('Market'))))
      .toBeLessThan(40)
    expect(await y('Event')).toBeGreaterThan(await y('Market'))
    await expect(shapes).toHaveCount(11)
    await shot('5-event-up-a-level')
    await named('Event').click({ button: 'right' })
    await expect(board.getByRole('menuitem', { name: /Move topic up a level/ })).toBeDisabled()
    await shot('5a-menu')
    // and from the menu back down, under the topic above it
    await board.getByRole('menuitem', { name: /Move topic down a level/ }).click()
    await expect.poll(async () => Math.abs((await x('Event')) - (await x('Ads')))).toBeLessThan(2)
    expect(Math.abs((await x('Market')) - level.market)).toBeLessThan(2)
    expect(Math.abs((await x('Event')) - level.event)).toBeLessThan(2)
    await shot('6-event-down-a-level')

    // two fingers moving apart zoom the board about the spot between them
    await named('Build').click()
    await expect(board.getByText('Selected: 1')).toBeVisible()
    const zoom = board.locator('.zoom-tools .zoom-label')
    const before = parseInt((await zoom.textContent())!, 10)
    const centre = (await named('Launch').boundingBox())!
    const mid = { x: centre.x + centre.width / 2, y: centre.y + centre.height / 2 }
    const cdp = await board.context().newCDPSession(board)
    const touch = (type: string, spread?: number) =>
      cdp.send('Input.dispatchTouchEvent', {
        type: type as 'touchStart',
        touchPoints: spread
          ? [
              { x: mid.x - spread, y: mid.y + 120, id: 1 },
              { x: mid.x + spread, y: mid.y + 120, id: 2 },
            ]
          : [],
      })
    await touch('touchStart', 60)
    for (const spread of [80, 100, 120]) await touch('touchMove', spread)
    await touch('touchEnd')
    await expect.poll(async () => parseInt((await zoom.textContent())!, 10)).toBe(before * 2)
    const now = (await named('Launch').boundingBox())!
    expect(Math.abs(now.x + now.width / 2 - mid.x)).toBeLessThan(3)
    expect(now.width / centre.width).toBeCloseTo(2, 1)
    // nothing was drawn, picked or moved by the fingers
    await expect(shapes).toHaveCount(11)
    // the first finger landed on the empty board: what was selected still is
    await expect(board.getByText('Selected: 1')).toBeVisible()
    await shot('7-pinched')
  } finally {
    await closeAndSaveVideo(launched, 'whiteboard-templates-levels-pinch')
  }
})
