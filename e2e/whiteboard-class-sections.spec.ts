import { test, expect } from '@playwright/test'
import { mkdtemp, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { onePage } from '../apps/whiteboard/tests/one-page'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

test('a class is parted into sections by lines of dashes typed in its text', async () => {
  test.setTimeout(120_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-whiteboard-sections-'))
  const source = join(dir, 'classes.whiteboard')
  const shape = { type: 'rectangle', width: 220, height: 170, color: '#ffffff' }
  await writeFile(
    source,
    JSON.stringify(
      onePage(
        [
          { ...shape, id: 'a', shape: 'umlClass', x: 120, y: 120, text: 'Order' },
          {
            ...shape,
            id: 'b',
            shape: 'entity',
            x: 420,
            y: 120,
            text: 'customers\n---\nid\nname\nemail',
          },
        ],
        'classes',
      ),
    ),
  )
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'whiteboard-class-sections',
    openFile: source,
  })
  try {
    const board = await waitForPageWithUrl(launched.app, '://whiteboard/')
    const klass = board.locator('[data-shape="a"]')
    const table = board.locator('[data-shape="b"]')
    const shot = async (name: string) => {
      if (process.env.SHOT_OUT)
        await board.screenshot({ path: join(process.env.SHOT_OUT, `${name}.png`) })
    }
    // a table that came with a rule: its name over one section of three rows
    await expect(table.locator('text')).toHaveText(['customers', 'id', 'name', 'email'])
    await expect(table.locator('text').first()).toHaveAttribute('text-anchor', 'middle')
    await expect(table.locator('path').nth(1)).toHaveAttribute('d', 'M0 32H220')

    // an unparted class keeps its two fixed rules and its name in the band
    await expect(klass.locator('text')).toHaveText('Order')
    await expect(klass.locator('path').nth(1)).toHaveAttribute('d', /^M0 32H220M0 101H220$/)
    await klass.locator('path').first().dblclick()
    const editor = board.locator('textarea.text-editor')
    await editor.fill('Order\n---\n+ id: int\n+ total: number\n---\n+ pay(): void')
    // a member wider than the box stays one row, so the lines under it stay where they are
    await expect(editor).toHaveCSS('white-space', 'pre')
    const { width: narrow, x: left } = (await editor.boundingBox())!
    await editor.fill(
      'Order\n---\n+ a member that is a good deal wider than the box it is in\n+ id',
    )
    expect((await editor.boundingBox())!.width).toBeGreaterThan(narrow)
    // it grows to the right of lines set from the left, which stay where they are drawn
    expect((await editor.boundingBox())!.x).toBeCloseTo(left, 0)
    expect(await editor.evaluate((node) => node.scrollWidth <= node.clientWidth)).toBe(true)
    await editor.fill('Order\n---\n+ id: int\n+ total: number\n---\n+ pay(): void')
    // while it is typed, the dashes stand where the rules will be
    await expect(klass.locator('path')).toHaveCount(1)
    await shot('editing')
    await editor.press('ControlOrMeta+Enter')
    await expect(klass.locator('text')).toHaveText([
      'Order',
      '+ id: int',
      '+ total: number',
      '+ pay(): void',
    ])
    // the second rule falls under the two members, not at a fixed share of the box
    await expect(klass.locator('path').nth(1)).toHaveAttribute('d', 'M0 32H220M0 83.2H220')
    await shot('sections')

    // rows typed past the box are taken into it: it grows down and to the right
    await expect(klass.locator('path').first()).toHaveAttribute('d', 'M0 0H220V170H0Z')
    await klass.locator('path').first().dblclick()
    await editor.fill(
      ['Order', '---', '+ a member that is a good deal wider than the box it is in']
        .concat(Array.from({ length: 9 }, (_, index) => `+ field${index}`))
        .join('\n'),
    )
    await editor.press('ControlOrMeta+Enter')
    const grown = await klass.locator('path').first().getAttribute('d')
    const [, wide, tall] = /^M0 0H([\d.]+)V([\d.]+)H0Z$/.exec(grown ?? '') ?? []
    expect(Number(wide)).toBeGreaterThan(220)
    expect(Number(tall)).toBeGreaterThan(170)
    await shot('grown')
    // one undo takes back the rows and the size together
    await board.keyboard.press('ControlOrMeta+z')
    await expect(klass.locator('path').first()).toHaveAttribute('d', 'M0 0H220V170H0Z')
    await expect(klass.locator('text')).toHaveCount(4)

    await board.keyboard.press('ControlOrMeta+z')
    await expect(klass.locator('text')).toHaveText('Order')
  } finally {
    await closeAndSaveVideo(launched, 'whiteboard-class-sections')
  }
})
