/**
 * Double-click on a shape that holds text puts the caret in that text, whether
 * or not the shape was selected first: what is typed goes in the shape, and the
 * shape and the text around it stay.
 */
import { test, expect } from '@playwright/test'
import JSZip from 'jszip'
import { mkdtempSync, readFileSync, realpathSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl, reveal } from './helpers'
import { docxWith, para, saveFromMenu, shapeParagraph } from './docs-objects-fixture'

const TEXT =
  '<wps:txbx><w:txbxContent><w:p><w:r><w:t>Word</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr/>'

for (const selectedFirst of [false, true])
  test(`typing after a double-click goes in the shape, ${selectedFirst ? 'selected before' : 'not selected before'}`, async () => {
    const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-shape-typing-')))
    const docPath = join(dir, 'shape.docx')
    writeFileSync(
      docPath,
      await docxWith(
        para('One') +
          shapeParagraph(3, 300, 20, 120, 80).replace('<wps:bodyPr/>', TEXT) +
          Array.from({ length: 6 }, (_, i) => para(`Line ${i}`)).join(''),
      ),
    )
    const launched = await launchShell({
      onboardingSeen: true,
      videoDir: 'docs-shape-double-click-typing',
      openFile: docPath,
    })
    try {
      const page = await waitForPageWithUrl(launched.app, '://docs/')
      const box = page.locator('.doc-page .doc-textbox')
      await expect(box).toHaveText('Word', { timeout: 30_000 })
      if (selectedFirst) {
        await box.click()
        await page.waitForTimeout(700)
      }
      await box.dblclick()
      await expect
        .poll(() => page.evaluate(() => !!document.activeElement?.closest('.doc-textbox-editor')))
        .toBe(true)
      await page.keyboard.type('zz', { delay: 20 })
      await expect(box).toContainText('zz')
      await expect(page.locator('.doc-page > p', { hasText: 'zz' })).toHaveCount(0)
      await saveFromMenu(launched.app)
      await expect
        .poll(
          async () => {
            const zip = await JSZip.loadAsync(readFileSync(docPath))
            const xml = await zip.file('word/document.xml')!.async('string')
            const inBox = /<w:txbxContent>([\s\S]*?)<\/w:txbxContent>/.exec(xml)?.[1] ?? ''
            const text = inBox.replace(/<[^>]+>/g, '')
            return [text.includes('zz'), text.replace('zz', '')]
          },
          { timeout: 30_000 },
        )
        .toEqual([true, 'Word'])
    } finally {
      await closeAndSaveVideo(launched, 'docs-shape-double-click-typing')
      rmSync(dir, { recursive: true, force: true })
    }
  })

test('typing with a shape selected goes in the shape, a line stays, and Delete still deletes', async () => {
  test.setTimeout(120_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-shape-typing-')))
  const docPath = join(dir, 'shapes.docx')
  const gap = (name: string) => Array.from({ length: 5 }, (_, i) => para(`${name}${i}`)).join('')
  const line = shapeParagraph(5, 300, 20, 120, 60)
    .replace('prst="rect"', 'prst="line"')
    .replace(
      '</a:solidFill></wps:spPr>',
      '</a:solidFill><a:ln w="19050"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln></wps:spPr>',
    )
  writeFileSync(
    docPath,
    await docxWith(
      para('One') +
        shapeParagraph(3, 300, 20, 120, 60).replace('<wps:bodyPr/>', TEXT) +
        gap('a') +
        shapeParagraph(4, 300, 20, 120, 60) +
        gap('b') +
        line +
        gap('c') +
        shapeParagraph(6, 300, 20, 120, 15).replace('4472C4', '111111') +
        gap('d'),
    ),
  )
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'docs-shape-double-click-typing',
    openFile: docPath,
  })
  try {
    const page = await waitForPageWithUrl(launched.app, '://docs/')
    const boxes = page.locator('.doc-page .doc-textbox')
    await expect(boxes).toHaveCount(4, { timeout: 30_000 })
    const tab = page.locator('.ribbon-tab.active')
    const text = page.locator('.doc-page > p', { hasText: 'd4' })
    const type = async (nth: number, keys: string) => {
      await text.click()
      await expect(tab).not.toHaveText('Shape Format')
      await boxes.nth(nth).click({ force: true })
      await expect(tab).toHaveText('Shape Format')
      await page.keyboard.type(keys, { delay: 20 })
    }
    await type(0, 'xx')
    await expect(boxes.nth(0)).toHaveText('Wordxx')
    await type(1, 'yy')
    await expect(boxes.nth(1)).toHaveText('yy')
    await type(2, 'qq')
    await expect(boxes).toHaveCount(4)
    await expect(page.locator('.doc-page', { hasText: 'qq' })).toHaveCount(0)

    // a new colour leaves a low shape as low as it was
    const height = async () => Math.round((await boxes.nth(3).boundingBox())!.height)
    const low = await height()
    await text.click()
    await boxes.nth(3).click({ force: true })
    await (
      await reveal(
        page.locator('[data-ribbon-body] button[data-tip="Fill the selected shape with a color"]'),
      )
    ).click()
    await page.locator('.docs-color-pop .gcp-standard-row .gcp-swatch[title="Yellow"]').click()
    await expect
      .poll(() => boxes.nth(3).evaluate((el) => getComputedStyle(el).backgroundColor))
      .toBe('rgb(255, 255, 0)')
    await page.waitForTimeout(300)
    expect(await height()).toBe(low)

    // the caret waiting in a selected shape leaves its corner grip in reach: a drag resizes the shape
    await text.click()
    await boxes.nth(1).click({ force: true })
    await expect
      .poll(() => page.evaluate(() => !!document.activeElement?.closest('.doc-textbox-editor')))
      .toBe(true)
    const before = (await boxes.nth(1).boundingBox())!
    const grip = page.locator('.ProseMirror-selectednode .box-resize-handle')
    await expect(grip).toHaveCSS('pointer-events', 'auto')
    const at = (await grip.boundingBox())!
    await page.mouse.move(at.x + at.width / 2, at.y + at.height / 2)
    await page.mouse.down()
    await page.mouse.move(at.x + at.width / 2 + 30, at.y + at.height / 2 + 20, { steps: 5 })
    await page.mouse.up()
    await expect
      .poll(async () => Math.round((await boxes.nth(1).boundingBox())!.width - before.width))
      .toBe(30)
    await expect(boxes).toHaveCount(4)

    await text.click()
    await boxes.nth(3).click({ force: true })
    await page.keyboard.press('Delete')
    await expect(boxes).toHaveCount(3)

    await saveFromMenu(launched.app)
    await expect
      .poll(
        async () => {
          const zip = await JSZip.loadAsync(readFileSync(docPath))
          const xml = await zip.file('word/document.xml')!.async('string')
          return [...xml.matchAll(/<w:txbxContent>([\s\S]*?)<\/w:txbxContent>/g)].map((m) =>
            m[1].replace(/<[^>]+>/g, ''),
          )
        },
        { timeout: 30_000 },
      )
      .toEqual(['Wordxx', 'yy'])
  } finally {
    await closeAndSaveVideo(launched, 'docs-shape-double-click-typing')
    rmSync(dir, { recursive: true, force: true })
  }
})
