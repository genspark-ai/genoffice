import { test, expect } from '@playwright/test'
import { mkdtemp, readFile, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import type { Board } from '../apps/whiteboard/src/shared/board'
import { onePage } from '../apps/whiteboard/tests/one-page'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

test('a board with auto save on writes its changes to its file when the window loses focus', async () => {
  test.setTimeout(120_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-whiteboard-auto-save-'))
  const source = join(dir, 'plan.whiteboard')
  await writeFile(source, JSON.stringify(onePage([], 'plan')))
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'whiteboard-auto-save',
    openFile: source,
  })
  try {
    const board = await waitForPageWithUrl(launched.app, '://whiteboard/')
    const ai = board.locator('button[aria-label="Genspark"][aria-pressed="true"]')
    if (await ai.count()) await ai.click()
    const state = board.locator('.save-state')
    const toggle = board.getByRole('switch', { name: 'Auto save' })
    const leave = () => board.evaluate(() => void window.dispatchEvent(new Event('blur')))
    const onDisk = async () => JSON.parse(await readFile(source, 'utf8')) as Board
    // a change to the board: one more rectangle, drawn clear of the palettes
    let drawn = 0
    const draw = async () => {
      await board.locator('.tools button[aria-label="Shapes"]').click()
      await board
        .locator('.popup-shapes')
        .getByRole('button', { name: 'Rectangle', exact: true })
        .click()
      const x = 420 + drawn * 160
      await board.mouse.move(x, 260)
      await board.mouse.down()
      await board.mouse.move(x + 120, 340, { steps: 4 })
      await board.mouse.up()
      // drawn, it waits for its words
      await expect(board.locator('.text-editor')).toBeFocused()
      await board.keyboard.press('Escape')
      drawn += 1
      await expect(board.locator('[data-shape]')).toHaveCount(drawn)
    }

    // off: a change stays unsaved
    await expect(toggle).not.toBeChecked()
    await draw()
    await expect(state).toHaveText('Unsaved changes')
    await leave()
    await board.waitForTimeout(500)
    expect((await onDisk()).pages[0].shapes).toHaveLength(0)

    await board.locator('.autosave-toggle').click()
    await expect(toggle).toBeChecked()
    await leave()
    await expect(state).toHaveText('Saved locally')
    expect((await onDisk()).pages[0].shapes).toHaveLength(1)

    // a file changed by something else is not written over, and the board says so
    await board.waitForTimeout(50)
    await writeFile(source, JSON.stringify(onePage([], 'other')))
    await draw()
    await leave()
    await expect(state).toHaveText('Auto save failed')
    expect((await onDisk()).title).toBe('other')
    expect((await onDisk()).pages[0].shapes).toHaveLength(0)
    await expect(board.getByRole('alert')).toHaveCount(0)
  } finally {
    await closeAndSaveVideo(launched)
  }
})
