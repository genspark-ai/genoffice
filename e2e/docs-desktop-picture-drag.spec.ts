import { expect, test, type Locator } from '@playwright/test'
import { readFile, writeFile } from 'node:fs/promises'
import JSZip from 'jszip'
import { buildLaterPagePicturesDocx } from '../packages/docx-engine/tests/helpers/build-docx'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl } from './helpers'

function picturePosition(image: Locator) {
  return image.evaluate((img) => {
    const block = img.closest<HTMLElement>('[data-idx]')!
    const wrap = img.closest('.doc-img-wrap, .doc-inline-pic')!
    const paper = img.closest('.doc-page')!
    const pane = img.closest('.editor-scroll')!
    const zoom = img.closest<HTMLElement>('.doc-zoom')!
    const { x, y, width, height } = img.getBoundingClientRect()
    const css = getComputedStyle(block)
    return {
      x,
      y,
      width,
      height,
      blockTop: block.getBoundingClientRect().top,
      wrapTop: wrap.getBoundingClientRect().top,
      paperTop: paper.getBoundingClientRect().top,
      scrollTop: pane.scrollTop,
      paddingTop: css.paddingTop,
      style: block.style.cssText,
      scale: getComputedStyle(zoom).scale,
    }
  })
}

for (const pictureNumber of [2, 1]) {
  test(`desktop drag moves only picture ${pictureNumber} on a later page`, async () => {
    const file = test.info().outputPath('pictures.docx')
    await writeFile(file, await buildLaterPagePicturesDocx())
    const videoDir = `desktop-picture-drag-${pictureNumber}`
    const launched = await launchShell({
      openFile: file,
      onboardingSeen: true,
      recordVideo: false,
      videoDir,
    })
    try {
      // Picture Format must keep the editor stationary when the header runs out of width.
      await launched.app.evaluate(({ BrowserWindow }) => {
        BrowserWindow.getAllWindows()[0].setSize(1024, 760)
      })
      const page = await waitForPageWithUrl(launched.app, '://docs/')
      const viewport = page.locator('[data-model-viewport]')
      await expect(viewport).toHaveAttribute('aria-busy', 'false')
      const scroller = page.locator('.editor-scroll')
      const firstPage = viewport.locator('.doc-page').first()
      const firstPageHeight = (await firstPage.boundingBox())!.height
      await scroller.evaluate((element, offset) => {
        element.scrollTop = offset
      }, firstPageHeight)

      const pictures = viewport.locator('img.doc-inline-img:visible')
      await expect(pictures).toHaveCount(2)
      const carrierOf = (image: Locator) =>
        image.evaluate((element) => element.closest('[data-idx]')!.getAttribute('data-idx'))
      const id = await carrierOf(pictures.nth(pictureNumber - 1))
      const otherId = await carrierOf(pictures.nth(2 - pictureNumber))
      const target = scroller.locator(`[data-idx="${id}"]:has(img:visible)`)
      const other = scroller.locator(`[data-idx="${otherId}"]:has(img:visible)`)
      const image = target.locator('img.doc-inline-img, img.doc-protected-img')
      await image.scrollIntoViewIfNeeded()
      await expect(image).toBeInViewport({ ratio: 0.9 })
      const scrollTop = await scroller.evaluate((element) => element.scrollTop)
      expect(scrollTop).toBeGreaterThan(firstPageHeight / 2)

      const start = await picturePosition(image)
      const x = start.x + start.width / 2
      const y = start.y + start.height / 2
      await page.mouse.move(x, y)
      await page.mouse.down()
      await page.mouse.move(x + 40, y + 18, { steps: 8 })
      const beforeRelease = await picturePosition(image)
      await page.mouse.up()

      await expect(target).toHaveClass(/ProseMirror-selectednode/)
      await expect(other.locator('.ProseMirror-selectednode')).toHaveCount(0)
      await expect(
        page.getByRole('button', { name: 'Picture Format', exact: true }),
      ).toBeInViewport()
      await expect(target).toHaveClass(/img-wrap-topBottom/)
      await expect(
        scroller.locator('[data-native-paint-pending], [data-model-viewport][aria-busy="true"]'),
      ).toHaveCount(0)
      const landed = await picturePosition(image)
      await page.evaluate(async () => {
        for (let frame = 0; frame < 8; ++frame)
          await new Promise<void>((resolve) => requestAnimationFrame(() => resolve()))
      })
      const settled = await picturePosition(image)
      const positions = JSON.stringify({ start, beforeRelease, landed, settled })
      expect(Math.abs(landed.x - start.x - 40), positions).toBeLessThanOrEqual(4)
      expect(Math.abs(landed.y - start.y - 18), positions).toBeLessThanOrEqual(4)
      expect(Math.abs(landed.x - beforeRelease.x), positions).toBeLessThanOrEqual(3)
      expect(Math.abs(landed.y - beforeRelease.y), positions).toBeLessThanOrEqual(3)
      expect(Math.abs(settled.y - beforeRelease.y), positions).toBeLessThanOrEqual(3)
      const after = await scroller.evaluate((element) => element.scrollTop)
      expect(Math.abs(after - scrollTop)).toBeLessThanOrEqual(2)

      await page.evaluate(() =>
        (window as unknown as { __aidocs: { save(): Promise<void> } }).__aidocs.save(),
      )
      const archive = await JSZip.loadAsync(await readFile(file))
      const xml = await archive.file('word/document.xml')!.async('string')
      const persistedPictures = [...xml.matchAll(/<wp:(anchor|inline)\b/g)].map((match) => match[1])
      expect(persistedPictures).toEqual(
        pictureNumber === 1 ? ['anchor', 'inline'] : ['inline', 'anchor'],
      )
    } finally {
      await closeAndSaveVideo(launched, videoDir)
    }
  })
}
