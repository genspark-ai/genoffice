import { test, expect } from '@playwright/test'
import { mkdtemp, readFile, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { onePage } from '../apps/whiteboard/tests/one-page'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

test('the style panel sets the font of the selected object, and the file keeps it', async () => {
  test.setTimeout(120_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-whiteboard-font-'))
  const source = join(dir, 'font.whiteboard')
  const box = (id: string, x: number, text: string) => ({
    id,
    type: 'rectangle',
    x,
    y: 100,
    width: 240,
    height: 120,
    color: '#bfdbfe',
    text,
  })
  await writeFile(
    source,
    JSON.stringify(onePage([box('a', 100, 'Quarterly review'), box('b', 400, 'Quarterly review')])),
  )
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'whiteboard-font',
    openFile: source,
  })
  try {
    const board = await waitForPageWithUrl(launched.app, '://whiteboard/')
    const shape = board.locator('[data-shape="a"]')
    const words = shape.locator('text')
    await expect(words).toHaveText('Quarterly review')
    const own = await words.getAttribute('font-family')
    await shape.locator('rect').first().click()
    await board.locator('.selection-tools button[aria-label="Style"]').click()
    const panel = board.locator('.popup-style')
    const menu = panel.getByRole('button', { name: 'Font', exact: true })
    await menu.click()
    // the menu offers the families this machine has: the first after the board's own
    const options = panel.getByRole('option')
    await expect(options.first()).toHaveText('Board font')
    const all = await options.count()
    const font = (await options.nth(1).textContent())!
    await panel.getByPlaceholder('Search fonts').fill(font.toLowerCase())
    await expect.poll(() => options.count()).toBeLessThan(all)
    await panel.getByRole('option', { name: font, exact: true }).click()
    await expect(words).toHaveAttribute('font-family', `"${font}", ${own}`)
    // the other object keeps the board's own
    await expect(board.locator('[data-shape="b"] text')).toHaveAttribute('font-family', own!)

    // typed in place, the words are in the same family
    await board.keyboard.press('Escape')
    await expect(panel).toBeHidden()
    await shape.locator('rect').first().dblclick()
    await expect(board.locator('textarea.text-editor')).toHaveCSS('font-family', new RegExp(font))
    await board.keyboard.press('Escape')

    await board.keyboard.press('ControlOrMeta+s')
    await expect
      .poll(async () => JSON.parse(await readFile(source, 'utf8')).pages[0].shapes[0].font)
      .toBe(font)

    await shape.locator('rect').first().click()
    await board.locator('.selection-tools button[aria-label="Style"]').click()
    await menu.click()
    await panel.getByRole('option', { name: 'Board font', exact: true }).click()
    await expect(words).toHaveAttribute('font-family', own!)
  } finally {
    await closeAndSaveVideo(launched, 'whiteboard-font')
  }
})
