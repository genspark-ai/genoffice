import { test, expect } from '@playwright/test'
import { mkdtemp, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { onePage } from '../apps/whiteboard/tests/one-page'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

test('the look of one object is copied onto others, from the menu and the keyboard', async () => {
  test.setTimeout(120_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-whiteboard-copy-style-'))
  const source = join(dir, 'look.whiteboard')
  const box = (id: string, x: number, extra: object = {}) => ({
    id,
    type: 'rectangle',
    x,
    y: 100,
    width: 160,
    height: 100,
    color: '#ffffff',
    text: id,
    ...extra,
  })
  await writeFile(
    source,
    JSON.stringify(
      onePage(
        [
          box('a', 100, { color: '#bfdbfe', stroke: '#ff0000', strokeWidth: 4, bold: true }),
          box('b', 300),
          box('c', 500),
        ],
        'look',
      ),
    ),
  )
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'whiteboard-copy-style',
    openFile: source,
  })
  try {
    const board = await waitForPageWithUrl(launched.app, '://whiteboard/')
    await expect(board.locator('[data-shape]')).toHaveCount(3)
    const ai = board.locator('button[aria-label="Genspark"][aria-pressed="true"]')
    if (await ai.count()) await ai.click()
    const rect = (id: string) => board.locator(`[data-shape="${id}"] rect`).first()
    const words = (id: string) => board.locator(`[data-shape="${id}"] text`)
    const item = (name: string) => board.getByRole('menu').getByRole('menuitem', { name })
    const styled = async (id: string) => {
      await expect(rect(id)).toHaveAttribute('fill', '#bfdbfe')
      await expect(rect(id)).toHaveAttribute('stroke', '#ff0000')
      await expect(rect(id)).toHaveAttribute('stroke-width', '4')
      await expect(words(id)).toHaveAttribute('font-weight', '600')
      await expect(words(id)).toHaveText(id)
    }

    // nothing to paste until a look has been copied
    await rect('b').click({ button: 'right' })
    await expect(item('Paste style')).toBeDisabled()
    await board.keyboard.press('Escape')

    await rect('a').click({ button: 'right' })
    await item('Copy style').click()
    await rect('b').click({ button: 'right' })
    await item('Paste style').click()
    await styled('b')

    await rect('c').click()
    // AltGr types a character, so it runs no shortcut
    await rect('c').evaluate((node) => {
      const init = { code: 'KeyV', key: 'v', ctrlKey: true, altKey: true, bubbles: true }
      node.dispatchEvent(new KeyboardEvent('keydown', { ...init, modifierAltGraph: true }))
      return new Promise<void>((done) => requestAnimationFrame(() => setTimeout(done, 50)))
    })
    await expect(rect('c')).toHaveAttribute('fill', '#ffffff')
    await board.keyboard.press('ControlOrMeta+Alt+V')
    await styled('c')

    // one undo step each
    await board.locator('button[aria-label^="Undo"]').click()
    await expect(rect('c')).toHaveAttribute('fill', '#ffffff')
    await styled('b')

    // among several selected, the look is taken from the one under the pointer
    await board.keyboard.press('ControlOrMeta+A')
    await rect('c').click({ button: 'right' })
    await item('Copy style').click()
    await board.keyboard.press('ControlOrMeta+Alt+V')
    await expect(rect('a')).toHaveAttribute('fill', '#ffffff')
    await expect(rect('b')).toHaveAttribute('stroke-width', '1')
    await board.locator('button[aria-label^="Undo"]').click()
    await styled('a')
    await styled('b')

    // the keys wait while a drag is under way, so the paste is not a step of its own
    const shape = board.locator('[data-shape="b"]')
    const home = await shape.getAttribute('transform')
    const at = (await rect('b').boundingBox())!
    await board.mouse.move(at.x + at.width / 2, at.y + at.height / 2)
    await board.mouse.down()
    await board.mouse.move(at.x + at.width / 2, at.y + at.height / 2 + 80, { steps: 4 })
    await board.keyboard.press('ControlOrMeta+Alt+V')
    await board.mouse.up()
    await expect(shape).not.toHaveAttribute('transform', home!)
    await styled('b')
    await board.locator('button[aria-label^="Undo"]').click()
    await expect(shape).toHaveAttribute('transform', home!)
    await styled('b')
  } finally {
    await closeAndSaveVideo(launched, 'whiteboard-copy-style')
  }
})
