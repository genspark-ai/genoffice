import { test, expect } from '@playwright/test'
import { mkdtemp, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { blankBoard } from '../apps/whiteboard/src/shared/board'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

test('text is edited where the shape shows it, with the shape still drawn', async () => {
  test.setTimeout(120_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-whiteboard-edit-'))
  const source = join(dir, 'edit.whiteboard')
  const base = { x: 100, y: 100, width: 240, height: 120, color: '#fde68a' }
  await writeFile(
    source,
    JSON.stringify({
      ...blankBoard('edit'),
      shapes: [{ ...base, id: 'a', type: 'ellipse', text: 'Submit', textColor: '#b91c1c' }],
    }),
  )
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'whiteboard-edit-in-place',
    openFile: source,
  })
  try {
    const board = await waitForPageWithUrl(launched.app, '://whiteboard/')
    const shape = board.locator('[data-shape="a"]')
    const drawn = shape.locator('ellipse')
    const words = shape.locator('text')
    await expect(words).toHaveText('Submit')
    const shown = (await words.boundingBox())!
    await drawn.dblclick()
    const editor = board.locator('textarea.text-editor')
    await expect(editor).toBeFocused()
    await expect(drawn).toBeVisible()

    const look = await editor.evaluate((node) => {
      const style = getComputedStyle(node)
      return { background: style.backgroundColor, align: style.textAlign, color: style.color }
    })
    expect(look).toEqual({
      background: 'rgba(0, 0, 0, 0)',
      align: 'center',
      color: 'rgb(185, 28, 28)',
    })
    const outer = (await drawn.boundingBox())!
    const inner = (await editor.boundingBox())!
    expect(Math.abs(inner.x - outer.x)).toBeLessThan(3)
    expect(Math.abs(inner.width - outer.width)).toBeLessThan(3)
    expect(Math.abs(inner.height - outer.height)).toBeLessThan(3)
    // the first line starts where the shape drew it, not at the top of the box
    const top = await editor.evaluate((node) => parseFloat(getComputedStyle(node).paddingTop))
    expect(Math.abs(inner.y + top - shown.y)).toBeLessThan(shown.height * 0.35)

    await editor.press('End')
    await editor.pressSequentially(' Application')
    // text taller than the shape stays in view instead of being cut off at its edge
    await editor.pressSequentially('\n1\n2\n3\n4\n5\n6\n7\n8')
    expect((await editor.boundingBox())!.height).toBeGreaterThan(outer.height + 20)
    await board.keyboard.press('Escape')
    await expect(editor).toHaveCount(0)
  } finally {
    await closeAndSaveVideo(launched, 'whiteboard-edit-in-place')
  }
})
