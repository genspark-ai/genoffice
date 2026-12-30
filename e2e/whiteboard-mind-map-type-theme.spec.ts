import { test, expect } from '@playwright/test'
import { mkdtemp, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { onePage } from '../apps/whiteboard/tests/one-page'
import { MAP_THEMES } from '../apps/whiteboard/src/shared/mind-themes'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

test('typing on a selected topic writes into it, and a theme colours the whole map', async () => {
  test.setTimeout(120_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-whiteboard-mind-theme-'))
  const empty = join(dir, 'empty.whiteboard')
  await writeFile(empty, JSON.stringify(onePage([], 'empty')))
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'whiteboard-mind-map-type-theme',
    openFile: empty,
  })
  try {
    const board = await waitForPageWithUrl(launched.app, '://whiteboard/')
    const ai = board.locator('button[aria-label="Genspark"][aria-pressed="true"]')
    await ai.waitFor({ timeout: 5000 }).catch(() => {})
    if (await ai.count()) await ai.click()
    await expect(ai).toHaveCount(0)
    const topic = (text: string) => board.locator('[data-shape]', { hasText: text }).first()
    const fit = () => board.getByRole('button', { name: 'Fit board to screen' }).click()
    const shot = async (file: string) => {
      if (process.env.SHOTS) await board.screenshot({ path: `${process.env.SHOTS}/${file}.png` })
    }
    const filled = (text: string, colour: string) =>
      board.locator('[data-shape]', { hasText: text }).locator(`[fill="${colour}"]`)

    // with nothing selected a letter is still the shortcut of its tool
    await board.locator('.board-surface, svg').first().waitFor()
    await board.keyboard.press('h')
    await expect(board.locator('.tools button[aria-pressed="true"]')).toHaveAttribute(
      'aria-label',
      /^Pan/,
    )
    await board.keyboard.press('v')

    await board.locator('button[aria-label="Templates"]').click()
    await board
      .locator('.popup-templates')
      .getByRole('button', { name: 'Mind map', exact: true })
      .click()
    await expect(board.locator('[data-shape]')).toHaveCount(9)
    await fit()

    // the letters typed take the place of the words of the topic
    await topic('Topic 1').click()
    await board.keyboard.type('Head start')
    await expect(board.locator('textarea.text-editor')).toHaveValue('Head start')
    await board.keyboard.press('ControlOrMeta+Enter')
    await expect(topic('Head start')).toBeVisible()
    await expect(board.locator('[data-shape]', { hasText: 'Topic 1' })).toHaveCount(0)
    await expect(board.locator('[data-shape]')).toHaveCount(9)
    await board.keyboard.press('Escape')
    // a central topic collapsed over all of its map is still typed into
    await topic('Central topic').click()
    await board.keyboard.press('ControlOrMeta+/')
    await expect(board.locator('[data-shape]')).toHaveCount(1)
    await board.keyboard.type('Plan')
    await expect(board.locator('textarea.text-editor')).toHaveValue('Plan')
    await board.keyboard.press('ControlOrMeta+Enter')
    await expect(topic('Plan')).toBeVisible()
    await board.keyboard.press('ControlOrMeta+z')
    await board.keyboard.press('ControlOrMeta+z')
    await expect(board.locator('[data-shape]')).toHaveCount(9)
    await board.keyboard.press('Escape')
    await fit()
    await shot('theme-0-classic')

    await topic('Topic 2').click()
    await board.getByRole('button', { name: 'Structure', exact: true }).click()
    const picks = board.locator('.popup-structure .theme-pick')
    await expect(picks).toHaveCount(6)
    await expect(picks.and(board.locator('[aria-pressed="true"]'))).toHaveAttribute(
      'data-theme-name',
      'classic',
    )
    await shot('theme-1-panel')
    const fresh = board.locator('.theme-pick[data-theme-name="fresh"]')
    await fresh.click()
    await expect(fresh).toHaveAttribute('aria-pressed', 'true')
    await board.keyboard.press('Escape')
    await board.keyboard.press('Escape')
    await expect(filled('Central topic', MAP_THEMES.fresh.center)).not.toHaveCount(0)
    await expect(filled('Head start', MAP_THEMES.fresh.branch[0])).not.toHaveCount(0)
    await expect(filled('Topic 2', MAP_THEMES.fresh.branch[1])).not.toHaveCount(0)
    await fit()
    await shot('theme-2-fresh')

    // a new main topic takes the next colour of the theme, and one undo takes the theme back
    await topic('Central topic').click()
    await board.keyboard.press('Enter')
    await board.keyboard.type('Five')
    await board.keyboard.press('Enter')
    await expect(filled('Five', MAP_THEMES.fresh.branch[4])).not.toHaveCount(0)
    await board.keyboard.press('Escape')
    const undo = () => board.keyboard.press('ControlOrMeta+z')
    while ((await board.locator('[data-shape]').count()) > 9) await undo()
    await expect(board.locator('[data-shape]')).toHaveCount(9)
    await expect(filled('Central topic', MAP_THEMES.fresh.center)).not.toHaveCount(0)
    await undo()
    await expect(filled('Central topic', MAP_THEMES.classic.center)).not.toHaveCount(0)
    await expect(topic('Head start')).toBeVisible()

    // the colours a map was given by hand are kept as a theme, and put on again from it
    await fit()
    await topic('Topic 4').click()
    await topic('Central topic').click()
    await board.locator('.selection-tools').getByRole('button', { name: 'Color' }).first().click()
    await board.locator('.popup-color .color-chip').first().click()
    await board.keyboard.press('Escape')
    await topic('Topic 3').click()
    await board.getByRole('button', { name: 'Structure', exact: true }).click()
    await expect(picks.and(board.locator('[aria-pressed="true"]'))).toHaveCount(0)
    await board.getByRole('button', { name: 'Save colors as theme' }).click()
    await expect(picks).toHaveCount(7)
    const kept = board.locator('.theme-pick[data-theme-name="kept-1"]')
    await expect(kept).toHaveAttribute('aria-pressed', 'true')
    await expect(board.getByRole('button', { name: 'Save colors as theme' })).toHaveCount(0)
    await shot('theme-3-kept')
    await board.locator('.theme-pick[data-theme-name="mono"]').click()
    await expect(filled('Central topic', MAP_THEMES.mono.center)).not.toHaveCount(0)
    await kept.click()
    await expect(kept).toHaveAttribute('aria-pressed', 'true')
    await expect(filled('Central topic', '#fef08a')).not.toHaveCount(0)
    await expect(filled('Head start', MAP_THEMES.classic.branch[0])).not.toHaveCount(0)
    await kept.hover()
    await board.locator('.theme-kept').getByRole('button', { name: 'Remove' }).click()
    await expect(board.locator('.theme-kept')).toHaveCount(0)
    await expect(board.getByRole('button', { name: 'Save colors as theme' })).toBeVisible()
  } finally {
    await closeAndSaveVideo(launched)
  }
})
