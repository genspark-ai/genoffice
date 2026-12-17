import { test, expect } from '@playwright/test'
import { mkdtemp, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { blankBoard } from '../apps/whiteboard/src/shared/board'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

test('a right-click opens a menu for the object under it, and for the empty canvas', async () => {
  test.setTimeout(120_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-whiteboard-menu-'))
  const source = join(dir, 'menu.whiteboard')
  const box = (id: string, x: number) => ({
    id,
    type: 'rectangle',
    x,
    y: 100,
    width: 160,
    height: 100,
    color: '#bfdbfe',
    text: id,
  })
  await writeFile(
    source,
    JSON.stringify({ ...blankBoard('menu'), shapes: [box('a', 100), box('b', 400)] }),
  )
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'whiteboard-context-menu',
    openFile: source,
  })
  try {
    const board = await waitForPageWithUrl(launched.app, '://whiteboard/')
    const shapes = board.locator('[data-shape]')
    const menu = board.getByRole('menu')
    const item = (name: string) => menu.getByRole('menuitem', { name })
    await expect(shapes).toHaveCount(2)
    // the AI panel would cover the left of the board in a narrow window
    const ai = board.locator('button[aria-label="Genspark AI"][aria-pressed="true"]')
    if (await ai.count()) await ai.click()

    // the object under the pointer becomes the selection the menu acts on
    await board.locator('[data-shape="a"] rect').first().click()
    await board.locator('[data-shape="b"] rect').first().click({ button: 'right' })
    await expect(menu).toBeVisible()
    await expect(board.locator('.selection-box')).toHaveCount(1)
    await expect(item(/^Group/)).toBeDisabled()
    await item('Bring to front').focus()
    await board.keyboard.press('Escape')
    await expect(menu).toBeHidden()

    await board.locator('[data-shape="b"] rect').first().click({ button: 'right' })
    await item('Send to back').click()
    await expect(menu).toBeHidden()
    await expect(shapes.first()).toHaveAttribute('data-shape', 'b')

    await board.locator('[data-shape="b"] rect').first().click({ button: 'right' })
    await item(/^Copy(?! as| style)/).click()

    // on empty canvas the menu pastes where it was opened
    const canvas = board.locator('svg.canvas')
    const area = await canvas.boundingBox()
    if (!area) throw new Error('no canvas')
    const at = { x: area.width - 260, y: area.height - 220 }
    await canvas.click({ button: 'right', position: at })
    await expect(board.locator('.selection-box')).toHaveCount(0)
    await expect(item('Cut')).toHaveCount(0)
    await item('Paste').click()
    await expect(shapes).toHaveCount(3)
    const pasted = await shapes.last().boundingBox()
    if (!pasted) throw new Error('nothing pasted')
    expect(Math.abs(pasted.x + pasted.width / 2 - (area.x + at.x))).toBeLessThan(3)
    expect(Math.abs(pasted.y + pasted.height / 2 - (area.y + at.y))).toBeLessThan(3)

    // the keyboard still drives the board once the menu has closed
    await board.keyboard.press('Delete')
    await expect(shapes).toHaveCount(2)

    // a scroll closes the menu and leaves the keys with the board
    await canvas.click({ button: 'right', position: at })
    await expect(menu).toBeVisible()
    await board.mouse.wheel(0, 40)
    await expect(menu).toBeHidden()
    await board.keyboard.press('ControlOrMeta+a')
    await expect(board.locator('.selection-box')).toHaveCount(2)

    // the press ends an empty text box before the menu opens, so the menu is the clicked object's
    await board.keyboard.press('t')
    await canvas.click({ position: at })
    await expect(board.locator('.text-editor')).toBeVisible()
    await board.locator('[data-shape="a"] rect').first().click({ button: 'right' })
    await expect(board.locator('.text-editor')).toHaveCount(0)
    await expect(shapes).toHaveCount(2)
    await expect(item('Cut')).toBeVisible()
    await board.keyboard.press('Escape')

    // a long-press: the menu request arrives while the press is still down
    const held = await board.locator('[data-shape="b"]').boundingBox()
    if (!held) throw new Error('nothing to press')
    const press = { x: held.x + held.width / 2, y: held.y + held.height / 2 }
    const ask = (x: number, y: number) =>
      board.evaluate(
        ([clientX, clientY]) =>
          document
            .elementFromPoint(clientX, clientY)
            ?.dispatchEvent(
              new MouseEvent('contextmenu', { bubbles: true, cancelable: true, clientX, clientY }),
            ),
        [x, y],
      )
    await board.mouse.move(press.x, press.y)
    await board.mouse.down()
    await ask(press.x, press.y)
    await expect(item('Cut')).toBeVisible()
    await board.mouse.up()
    await expect(item('Cut')).toBeVisible()
    // the lift arriving as a click on the row under the finger runs nothing
    await item('Delete').evaluate((row) =>
      row.dispatchEvent(new MouseEvent('click', { bubbles: true, detail: 1 })),
    )
    await expect(item('Cut')).toBeVisible()
    await expect(shapes).toHaveCount(2)
    // the keyboard walks the rows and runs one
    await board.keyboard.press('End')
    await expect(item('Delete')).toBeFocused()
    await board.keyboard.press('Home')
    await expect(item('Cut')).toBeFocused()
    await board.keyboard.press('Escape')
    // but not in the middle of a drag
    await board.mouse.move(press.x, press.y)
    await board.mouse.down()
    await board.mouse.move(press.x + 40, press.y, { steps: 4 })
    await ask(press.x + 40, press.y)
    await board.mouse.move(press.x, press.y, { steps: 4 })
    await board.mouse.up()
    await expect(menu).toBeHidden()

    await canvas.click({ button: 'right', position: at })
    await item('Select all').click()
    await expect(board.locator('.selection-box')).toHaveCount(2)
    await board.locator('[data-shape="a"] rect').first().click({ button: 'right' })
    await item('Delete').click()
    await expect(shapes).toHaveCount(0)
  } finally {
    await closeAndSaveVideo(launched, 'whiteboard-context-menu')
  }
})
