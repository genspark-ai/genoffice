import { test, expect } from '@playwright/test'
import { mkdtemp, readFile, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { onePage } from '../apps/whiteboard/tests/one-page'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

test('an object is given an address, which its mark opens, and which is saved with it', async () => {
  test.setTimeout(120_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-whiteboard-link-'))
  const source = join(dir, 'link.whiteboard')
  await writeFile(
    source,
    JSON.stringify(
      onePage(
        [
          {
            id: 'b',
            type: 'rectangle',
            x: 100,
            y: 300,
            width: 200,
            height: 100,
            color: '#bfdbfe',
            text: 'Plan',
          },
          {
            id: 'a',
            type: 'rectangle',
            x: 100,
            y: 100,
            width: 200,
            height: 100,
            color: '#bfdbfe',
            text: 'Spec',
          },
        ],
        'link',
      ),
    ),
  )
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'whiteboard-object-link',
    openFile: source,
  })
  try {
    const { app } = launched
    const board = await waitForPageWithUrl(app, '://whiteboard/')
    await app.evaluate(({ shell }) => {
      const opened: string[] = []
      ;(globalThis as { __openedLinks?: string[] }).__openedLinks = opened
      shell.openExternal = async (url: string) => {
        opened.push(url)
      }
    })
    const opened = () =>
      app.evaluate(() => (globalThis as { __openedLinks?: string[] }).__openedLinks)
    const ai = board.locator('button[aria-label="Genspark"][aria-pressed="true"]')
    if (await ai.count()) await ai.click()
    const rect = board.locator('[data-shape="a"] rect').first()
    const mark = board.locator('[data-link="a"]')
    const panel = board.locator('.popup-link')
    const field = panel.getByLabel('Link address')
    await expect(mark).toHaveCount(0)

    await rect.click()
    await board.locator('.selection-tools button[aria-label="Link"]').click()
    await expect(field).toBeFocused()
    await expect(panel.getByRole('button', { name: 'Open link' })).toBeDisabled()
    // an address of another kind is not taken
    await field.fill('javascript:alert(1)')
    await expect(panel.getByRole('button', { name: 'Apply' })).toBeDisabled()
    await field.fill('example.com/spec')
    await field.press('Enter')
    await expect(mark).toHaveCount(1)
    await expect(mark.locator('title')).toHaveText('https://example.com/spec')

    await mark.click()
    await expect.poll(opened).toEqual(['https://example.com/spec'])
    // the click on the mark moved nothing
    await expect(board.locator('[data-shape="a"]')).toHaveAttribute(
      'transform',
      /translate\(100[ ,]+100\)/,
    )

    await rect.click({ button: 'right' })
    await board.getByRole('menu').getByRole('menuitem', { name: 'Open link' }).click()
    await expect.poll(opened).toHaveLength(2)

    // a right-click on the mark is one on its object
    await board.keyboard.press('Escape')
    await mark.click({ button: 'right' })
    await board.getByRole('menu').getByRole('menuitem', { name: 'Open link' }).click()
    await expect.poll(opened).toHaveLength(3)

    // with an object that has no address also selected, the one shown can be applied to both
    await board.keyboard.press('ControlOrMeta+A')
    await board.locator('.selection-tools button[aria-label="Link"]').click()
    await expect(field).toHaveValue('https://example.com/spec')
    await panel.getByRole('button', { name: 'Apply' }).click()
    await expect(board.locator('[data-link="b"]')).toHaveCount(1)
    await expect(panel.getByRole('button', { name: 'Apply' })).toBeDisabled()
    await board.locator('button[aria-label^="Undo"]').click()
    await expect(board.locator('[data-link="b"]')).toHaveCount(0)
    // by way of the other object, so this is not the second click of a double-click
    await board.locator('[data-shape="b"] rect').first().click()
    await rect.click()

    await board.keyboard.press('ControlOrMeta+S')
    await expect
      .poll(async () => JSON.parse(await readFile(source, 'utf8')).pages[0].shapes[1].link)
      .toBe('https://example.com/spec')

    // the panel, still open, follows the selection to the address this object has
    await expect(field).toHaveValue('https://example.com/spec')
    await panel.getByRole('button', { name: 'Remove' }).click()
    await expect(mark).toHaveCount(0)
    await board.locator('button[aria-label^="Undo"]').click()
    await expect(mark).toHaveCount(1)
  } finally {
    await closeAndSaveVideo(launched, 'whiteboard-object-link')
  }
})
