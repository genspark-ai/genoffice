import { test, expect } from '@playwright/test'
import { mkdtemp, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { onePage } from '../apps/whiteboard/tests/one-page'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

test('topics of a mind map take markers and labels, one marker of a group at a time', async () => {
  test.setTimeout(120_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-whiteboard-mind-markers-'))
  const empty = join(dir, 'empty.whiteboard')
  await writeFile(empty, JSON.stringify(onePage([], 'empty')))
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'whiteboard-mind-map-markers',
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
    const topic = (text: string) => board.locator('[data-shape]', { hasText: text }).first()
    const fit = () => board.getByRole('button', { name: 'Fit board to screen' }).click()
    const shot = async (file: string) => {
      if (process.env.SHOTS) await board.screenshot({ path: `${process.env.SHOTS}/${file}.png` })
    }
    const panel = board.locator('.popup-markers')
    const pick = (name: string) => panel.locator(`[data-marker-pick="${name}"]`)
    const marks = (text: string) =>
      topic(text)
        .locator('[data-marker]')
        .evaluateAll((all) => all.map((each) => each.getAttribute('data-marker')))
    await fit()
    await shot('markers-0-before')
    await topic('Topic 1').click()
    const wide = (await topic('Topic 1').boundingBox())!.width
    await board.getByRole('button', { name: 'Markers and labels', exact: true }).click()
    await pick('priority-1').click()
    await expect(pick('priority-1')).toHaveAttribute('aria-pressed', 'true')
    await pick('task-half').click()
    expect(await marks('Topic 1')).toEqual(['priority-1', 'task-half'])
    expect((await topic('Topic 1').boundingBox())!.width).toBeGreaterThan(wide)
    // another of the group takes the place of the first, the same again takes it off
    await pick('priority-3').click()
    expect(await marks('Topic 1')).toEqual(['priority-3', 'task-half'])
    await expect(pick('priority-1')).toHaveAttribute('aria-pressed', 'false')
    await pick('task-half').click()
    expect(await marks('Topic 1')).toEqual(['priority-3'])
    await pick('flag-red').click()

    const labels = panel.getByRole('textbox')
    await labels.fill('urgent, q3')
    await labels.press('Enter')
    await expect(topic('Topic 1').locator('[data-labels] text')).toHaveText(['urgent', 'q3'])
    await shot('markers-panel')
    await board.keyboard.press('Escape')

    // several topics at once
    await fit()
    await topic('Topic 2').click()
    await topic('Topic 3').click({ modifiers: ['Shift'] })
    await board.getByRole('button', { name: 'Markers and labels', exact: true }).click()
    await pick('star-yellow').click()
    await pick('symbol-right').click()
    expect(await marks('Topic 2')).toEqual(['star-yellow', 'symbol-right'])
    expect(await marks('Topic 3')).toEqual(['star-yellow', 'symbol-right'])
    await pick('symbol-right').click()
    expect(await marks('Topic 3')).toEqual(['star-yellow'])
    await board.keyboard.press('Escape')
    await fit()
    await board.mouse.click(40, 700)
    await shot('markers-1-after')

    // an undo takes the last marker back
    await topic('Topic 2').click()
    await board.keyboard.press('ControlOrMeta+z')
    expect(await marks('Topic 2')).toEqual(['star-yellow', 'symbol-right'])
  } finally {
    await closeAndSaveVideo(launched)
  }
})
