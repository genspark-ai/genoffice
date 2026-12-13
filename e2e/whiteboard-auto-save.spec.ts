import { test, expect } from '@playwright/test'
import { mkdtemp, readFile, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { blankBoard, type Board } from '../apps/whiteboard/src/shared/board'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

test('a board with auto save on writes its changes to its file when the window loses focus', async () => {
  test.setTimeout(120_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-whiteboard-auto-save-'))
  const source = join(dir, 'plan.whiteboard')
  await writeFile(source, JSON.stringify(blankBoard('plan')))
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'whiteboard-auto-save',
    openFile: source,
  })
  try {
    const board = await waitForPageWithUrl(launched.app, '://whiteboard/')
    const ai = board.locator('button[aria-label="Genspark AI"][aria-pressed="true"]')
    if (await ai.count()) await ai.click()
    const state = board.locator('.save-state')
    const toggle = board.getByRole('switch', { name: 'Auto save' })
    const title = board.getByLabel('Board name')
    const leave = () => board.evaluate(() => void window.dispatchEvent(new Event('blur')))
    const onDisk = async () => (JSON.parse(await readFile(source, 'utf8')) as Board).title

    // off: a change stays unsaved
    await expect(toggle).not.toBeChecked()
    await title.fill('first')
    await title.press('Enter')
    await expect(state).toHaveText('Unsaved changes')
    await leave()
    await board.waitForTimeout(500)
    expect(await onDisk()).toBe('plan')

    await board.locator('.autosave-toggle').click()
    await expect(toggle).toBeChecked()
    await leave()
    await expect(state).toHaveText('Saved locally')
    expect(await onDisk()).toBe('first')

    // a file changed by something else is not written over, and the board says so
    await board.waitForTimeout(50)
    await writeFile(source, JSON.stringify(blankBoard('other')))
    await title.fill('second')
    await title.press('Enter')
    await leave()
    await expect(state).toHaveText('Auto save failed')
    expect(await onDisk()).toBe('other')
    await expect(board.getByRole('alert')).toHaveCount(0)
  } finally {
    await closeAndSaveVideo(launched)
  }
})
