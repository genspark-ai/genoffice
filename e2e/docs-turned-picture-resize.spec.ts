/**
 * A picture turned a quarter covers a box with its sides swapped, and its
 * handles sit on that box. Dragging one sizes the side it is on: the Picture
 * Format boxes keep showing the picture's own height and width (as Word does),
 * and the saved extent keeps the turn (genoffice#3091).
 */
import { test, expect, type Page } from '@playwright/test'
import JSZip from 'jszip'
import { mkdtempSync, readFileSync, realpathSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'
import { docxWith, para, saveFromMenu } from './docs-objects-fixture'

const EMU = 9525

const turnedPicture = (id: number, w: number, h: number, rot: number) =>
  `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">` +
  `<wp:extent cx="${w * EMU}" cy="${h * EMU}"/><wp:docPr id="${id}" name="Picture ${id}"/>` +
  `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
  `<pic:pic><pic:nvPicPr><pic:cNvPr id="${id}" name="Picture ${id}"/><pic:cNvPicPr/></pic:nvPicPr>` +
  `<pic:blipFill><a:blip r:embed="rIdImg"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
  `<pic:spPr><a:xfrm rot="${rot * 60000}"><a:off x="0" y="0"/><a:ext cx="${w * EMU}" cy="${h * EMU}"/></a:xfrm>` +
  `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>` +
  `</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`

const PICTURES = '.doc-page[contenteditable="true"] img:not(.ProseMirror-separator)'

/** the size boxes of Picture Format, height first */
const sizeBoxes = (page: Page): Promise<string[]> =>
  page.evaluate(() =>
    [...document.querySelectorAll<HTMLInputElement>('.table-size-inputs input')].map(
      (input) => input.value,
    ),
  )

const shown = async (page: Page, nth: number): Promise<number[]> => {
  const box = await page.locator(PICTURES).nth(nth).boundingBox()
  return box ? [Math.round(box.x), Math.round(box.width), Math.round(box.height)] : []
}

async function dragHandle(page: Page, side: string, dx: number, dy: number): Promise<void> {
  const box = await page.locator(`.img-resize-handle-${side}:visible`).first().boundingBox()
  if (!box) throw new Error(`no ${side} handle on the selected picture`)
  const x = box.x + box.width / 2
  const y = box.y + box.height / 2
  await page.mouse.move(x, y)
  await page.mouse.down()
  await page.mouse.move(x + dx / 2, y + dy / 2, { steps: 3 })
  await page.mouse.move(x + dx, y + dy, { steps: 3 })
  await page.mouse.up()
}

test('a handle of a quarter-turned picture sizes the side it is on', async () => {
  test.setTimeout(120_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-turned-picture-')))
  const docPath = join(dir, 'turned.docx')
  writeFileSync(
    docPath,
    await docxWith(
      para('Above') +
        `<w:p>${turnedPicture(1, 100, 180, 270)}</w:p>` +
        `<w:p><w:r><w:t xml:space="preserve">Before </w:t></w:r>${turnedPicture(2, 60, 110, 90)}<w:r><w:t xml:space="preserve"> after.</w:t></w:r></w:p>` +
        para('Below'),
    ),
  )
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'docs-turned-picture-resize',
    openFile: docPath,
  })
  try {
    const { app } = launched
    const page = await waitForPageWithUrl(app, '://docs/')
    await page.waitForFunction(
      () => Boolean((window as unknown as { __aidocs?: { editor?: unknown } }).__aidocs?.editor),
      undefined,
      { timeout: 30_000 },
    )
    const pictures = page.locator(PICTURES)
    await expect(pictures).toHaveCount(2, { timeout: 30_000 })

    // a picture on a line of its own: 100x180 turned to cover 180x100
    await pictures.nth(0).click()
    await expect(page.locator('.ribbon-tab.active')).toHaveText('Picture Format')
    const [left] = await shown(page, 0)
    expect(await shown(page, 0)).toEqual([left, 180, 100])
    // the boxes show the picture's own sides, as Word does
    expect(await sizeBoxes(page)).toEqual(['1.88"', '1.04"'])
    await dragHandle(page, 'e', 40, 0)
    await expect.poll(() => shown(page, 0)).toEqual([left, 220, 100])
    await expect.poll(() => sizeBoxes(page)).toEqual(['2.29"', '1.04"'])
    await dragHandle(page, 's', 0, 30)
    await expect.poll(() => shown(page, 0)).toEqual([left, 220, 130])
    await expect.poll(() => sizeBoxes(page)).toEqual(['2.29"', '1.35"'])
    await page.screenshot({ path: test.info().outputPath('block-picture.png') })

    // a picture among the text of a line
    await pictures.nth(1).click()
    const [runLeft] = await shown(page, 1)
    await dragHandle(page, 'e', 40, 0)
    await expect.poll(() => shown(page, 1)).toEqual([runLeft, 150, 60])
    await expect.poll(() => sizeBoxes(page)).toEqual(['1.56"', '0.63"'])

    await saveFromMenu(app)
    const extents = async (): Promise<string[]> => {
      const zip = await JSZip.loadAsync(readFileSync(docPath))
      const xml = (await zip.file('word/document.xml')?.async('string')) ?? ''
      return [...xml.matchAll(/<a:xfrm rot="(\d+)"[^>]*>.*?<a:ext cx="(\d+)" cy="(\d+)"/g)].map(
        (m) => `${Number(m[1]) / 60000}:${Number(m[2]) / EMU}x${Number(m[3]) / EMU}`,
      )
    }
    await expect.poll(extents, { timeout: 20_000 }).toEqual(['270:130x220', '90:60x150'])
  } finally {
    await closeAndSaveVideo(launched, 'docs-turned-picture-resize')
    rmSync(dir, { recursive: true, force: true })
  }
})
