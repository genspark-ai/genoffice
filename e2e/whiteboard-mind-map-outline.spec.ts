import { test, expect } from '@playwright/test'
import { mkdtemp, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { onePage } from '../apps/whiteboard/tests/one-page'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

test('a mind map is read and typed as an outline beside the board', async () => {
  test.setTimeout(120_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-whiteboard-mind-outline-'))
  const empty = join(dir, 'empty.whiteboard')
  await writeFile(empty, JSON.stringify(onePage([], 'empty')))
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'whiteboard-mind-map-outline',
    openFile: empty,
  })
  try {
    const board = await waitForPageWithUrl(launched.app, '://whiteboard/')
    const ai = board.locator('button[aria-label="Genspark"][aria-pressed="true"]')
    await ai.waitFor({ timeout: 5000 }).catch(() => {})
    if (await ai.count()) await ai.click()
    await expect(ai).toHaveCount(0)
    const topic = (text: string) => board.locator('[data-shape]', { hasText: text }).first()
    const shapes = board.locator('[data-shape]')
    const shot = async (file: string) => {
      if (process.env.SHOTS) await board.screenshot({ path: `${process.env.SHOTS}/${file}.png` })
    }
    await board.locator('button[aria-label="Templates"]').click()
    await board
      .locator('.popup-templates')
      .getByRole('button', { name: 'Mind map', exact: true })
      .click()
    await expect(shapes).toHaveCount(9)
    await board.getByRole('button', { name: 'Fit board to screen' }).click()

    await topic('Topic 2').click()
    await board.getByRole('button', { name: 'Outline', exact: true }).click()
    const rows = board.locator('.popup-outline .outline-row')
    const lines = () =>
      rows.locator('input').evaluateAll((all) => all.map((i) => (i as HTMLInputElement).value))
    const levels = () => rows.evaluateAll((all) => all.map((row) => row.getAttribute('aria-level')))
    expect(await lines()).toEqual(['Central topic', 'Topic 1', 'Topic 2', 'Topic 3', 'Topic 4'])
    await expect(rows.nth(2)).toHaveAttribute('aria-selected', 'true')
    await shot('outline-0-open')

    // a line is the words of its topic
    const line = (at: number) => rows.nth(at).locator('input')
    await line(1).fill('Research')
    await line(1).press('Enter')
    await expect(topic('Research')).toBeVisible()
    // Enter went on to a new topic beside it, typed at once; Tab puts it under the one above
    await expect(rows).toHaveCount(6)
    await expect(line(2)).toBeFocused()
    await board.keyboard.type('Interviews')
    await board.keyboard.press('Tab')
    await expect(line(2)).toBeFocused()
    await expect(line(2)).toHaveValue('Interviews')
    expect(await levels()).toEqual(['1', '2', '3', '2', '2', '2'])
    await board.keyboard.press('Enter')
    await expect(rows).toHaveCount(7)
    await board.keyboard.type('Survey')
    await board.keyboard.press('ArrowUp')
    await expect(line(2)).toBeFocused()
    await expect(topic('Survey')).toBeVisible()
    await expect(topic('Interviews')).toBeVisible()
    await expect(shapes).toHaveCount(13)
    await shot('outline-1-typed')

    // Shift+Tab takes a line a level up, and an emptied line goes with Backspace
    await line(3).focus()
    await board.keyboard.press('Shift+Tab')
    expect(await levels()).toEqual(['1', '2', '3', '2', '2', '2', '2'])
    await expect(rows.filter({ has: board.locator('input:focus') })).toHaveAttribute(
      'aria-level',
      '2',
    )
    const survey = rows.filter({ has: board.locator('input:focus') }).locator('input')
    await expect(survey).toHaveValue('Survey')
    await survey.fill('')
    await survey.press('Backspace')
    await expect(rows).toHaveCount(6)
    await expect(shapes).toHaveCount(11)
    await expect(board.locator('[data-shape]', { hasText: 'Survey' })).toHaveCount(0)

    // Escape gives up what was typed in a line; undo from a line takes back the board's last step
    await line(1).fill('Draft')
    await line(1).press('Escape')
    await expect(line(1)).toHaveValue('Research')
    await expect(board.locator('.popup-outline')).toHaveCount(1)
    await line(1).press('ControlOrMeta+z')
    await expect(rows).toHaveCount(7)
    await expect(topic('Survey')).toBeVisible()
    await line(1).press('ControlOrMeta+Shift+z')
    await expect(rows).toHaveCount(6)
    // a step that takes the line's own words back leaves the caret in it for the next
    await line(1).fill('Reading')
    await line(1).press('ArrowDown')
    await expect(topic('Reading')).toBeVisible()
    await line(1).focus()
    await line(1).press('ControlOrMeta+z')
    await expect(line(1)).toHaveValue('Research')
    await expect(line(1)).toBeFocused()
    await line(1).press('ControlOrMeta+z')
    await expect(rows).toHaveCount(7)
    await line(1).press('ControlOrMeta+Shift+z')
    await expect(rows).toHaveCount(6)

    // a line with lines under it collapses and opens them, on the board too
    await rows.nth(1).getByRole('button', { name: 'Collapse subtopics' }).click()
    await expect(rows).toHaveCount(5)
    await expect(rows.nth(1).locator('.outline-count')).toHaveText('1')
    await expect(board.locator('[data-shape]', { hasText: 'Interviews' })).toHaveCount(0)
    await rows.nth(1).getByRole('button', { name: 'Expand subtopics' }).click()
    await expect(rows).toHaveCount(6)
    await expect(topic('Interviews')).toBeVisible()

    // Alt with an arrow takes a line past the one beside it
    expect(await lines()).toEqual([
      'Central topic',
      'Research',
      'Interviews',
      'Topic 2',
      'Topic 3',
      'Topic 4',
    ])
    await line(3).press('Alt+ArrowDown')
    await expect(line(4)).toHaveValue('Topic 2')
    await expect(line(4)).toBeFocused()
    await line(4).press('Alt+ArrowUp')
    await expect(line(3)).toHaveValue('Topic 2')

    // a line dragged by its mark onto another goes under it; onto its edge, beside it
    await rows.nth(5).locator('.outline-grip').dragTo(rows.nth(1))
    await expect
      .poll(lines)
      .toEqual(['Central topic', 'Research', 'Interviews', 'Topic 4', 'Topic 2', 'Topic 3'])
    expect(await levels()).toEqual(['1', '2', '3', '3', '2', '2'])
    await rows
      .nth(3)
      .locator('.outline-grip')
      .dragTo(rows.nth(2), { targetPosition: { x: 80, y: 2 } })
    await expect
      .poll(lines)
      .toEqual(['Central topic', 'Research', 'Topic 4', 'Interviews', 'Topic 2', 'Topic 3'])
    await shot('outline-2-dragged')

    // the outline stays while the board is worked on, and follows what is done there
    await board.getByRole('button', { name: 'Fit board to screen' }).click()
    await topic('Topic 4').click()
    await expect(rows.filter({ has: board.locator('input[value="Topic 4"]') })).toHaveAttribute(
      'aria-selected',
      'true',
    )
    await board.keyboard.press('Delete')
    await expect(rows).toHaveCount(5)
    await board.getByRole('button', { name: 'Close panel' }).click()
    await expect(board.locator('.popup-outline')).toHaveCount(0)
  } finally {
    await closeAndSaveVideo(launched)
  }
})
