import { test, expect } from '@playwright/test'
import { mkdir, writeFile } from 'node:fs/promises'
import { deflateSync } from 'node:zlib'
import { PDFDocument, StandardFonts } from 'pdf-lib'
import { launchShell, waitForPageWithUrl } from './helpers'

function crc32(bytes: Uint8Array): number {
  let crc = ~0
  for (const byte of bytes) {
    crc ^= byte
    for (let k = 0; k < 8; k++) crc = (crc >>> 1) ^ (0xedb88320 & -(crc & 1))
  }
  return ~crc >>> 0
}

function chunk(type: string, data: Uint8Array): Buffer {
  const body = Buffer.concat([Buffer.from(type, 'latin1'), data])
  const out = Buffer.alloc(body.length + 8)
  out.writeUInt32BE(data.length, 0)
  body.copy(out, 4)
  out.writeUInt32BE(crc32(body), body.length + 4)
  return out
}

/** Red left half, blue right half */
function twoTonePng(size: number): Uint8Array {
  const rows = Buffer.alloc(size * (1 + size * 3))
  for (let y = 0; y < size; y++) {
    for (let x = 0; x < size; x++) {
      rows[y * (1 + size * 3) + 1 + x * 3 + (x < size / 2 ? 0 : 2)] = 255
    }
  }
  const header = Buffer.alloc(13)
  header.writeUInt32BE(size, 0)
  header.writeUInt32BE(size, 4)
  header.set([8, 2, 0, 0, 0], 8)
  return Buffer.concat([
    Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
    chunk('IHDR', header),
    chunk('IDAT', deflateSync(rows)),
    chunk('IEND', new Uint8Array()),
  ])
}

async function pictureOnPagePdf(): Promise<Uint8Array> {
  const doc = await PDFDocument.create()
  const page = doc.addPage([612, 400])
  const font = await doc.embedFont(StandardFonts.Helvetica)
  page.drawText('Quarterly report', { x: 72, y: 340, size: 22, font })
  page.drawText('Footer note', { x: 72, y: 60, size: 12, font })
  const picture = await doc.embedPng(twoTonePng(64))
  page.drawImage(picture, { x: 72, y: 100, width: 200, height: 200 })
  return doc.save()
}

/**
 * Night mode inverts the page bitmap so paper turns dark and ink turns light.
 * A picture is not ink: it has to keep the colors it has in the file.
 */
test('pictures keep their colors in night mode', async () => {
  const dir = test.info().outputPath('files')
  await mkdir(dir, { recursive: true })
  const pdfPath = `${dir}/picture.pdf`
  await writeFile(pdfPath, await pictureOnPagePdf())
  const userDataDir = test.info().outputPath('userdata')
  await mkdir(userDataDir, { recursive: true })

  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'pdf-night-images',
    openFile: pdfPath,
    userDataDir,
  })
  try {
    const page = await waitForPageWithUrl(launched.app, '://pdf/')
    await expect(page.locator('.textLayer span').first()).toBeVisible({ timeout: 30_000 })

    const tabs = page.locator('.ribbon-tab')
    const night = page.locator('button.rb-big[aria-pressed]', { hasText: /night/i })
    for (let i = 0; i < (await tabs.count()) && !(await night.count()); i++) {
      await tabs.nth(i).click()
    }
    if ((await night.getAttribute('aria-pressed')) !== 'true') await night.click()
    await expect(page.locator('.pdf-scroll.pdf-night')).toBeVisible()

    const layer = page.locator('.pdf-page-content canvas.pdf-night-images').first()
    await expect(layer).toBeVisible()
    expect(await layer.evaluate((el) => getComputedStyle(el).filter)).toBe('none')
    expect(
      await page
        .locator('.pdf-page-content canvas:not(.pdf-night-images)')
        .first()
        .evaluate((el) => getComputedStyle(el).filter.includes('invert')),
    ).toBe(true)

    // The layer spans the 612pt page; the picture sits at x 72..272, across its middle
    const pixels = await layer.evaluate((el: HTMLCanvasElement) => {
      const context = el.getContext('2d')!
      const at = (fx: number) => [
        ...context.getImageData(Math.floor(el.width * fx), el.height >> 1, 1, 1).data,
      ]
      return { left: at(122 / 612), right: at(222 / 612), paper: at(400 / 612) }
    })
    expect(pixels.left).toEqual([255, 0, 0, 255])
    expect(pixels.right).toEqual([0, 0, 255, 255])
    expect(pixels.paper[3]).toBe(0)

    await page
      .locator('.pdf-page')
      .first()
      .screenshot({
        path: test.info().outputPath('night-pictures-kept.png'),
      })

    // The sidebar thumbnail shows the same page, so its picture keeps its colors too
    await expect(page.locator('.pdf-thumb-box canvas.pdf-night-images').first()).toBeVisible()

    // Two pending text edits, one above and one below the picture: the re-rendered
    // patch between them covers the picture and must not invert it again
    await page.locator('.ribbon-tab', { hasText: /^Edit$/ }).click()
    await page.locator('button.rb-big:not(.rb-group-fold)', { hasText: 'Edit text' }).click()
    const paper = (await page.locator('.pdf-page').first().boundingBox())!
    for (const line of ['Quarterly report', 'Footer note']) {
      await page.locator('.textLayer span', { hasText: line }).click()
      const editor = page.locator('textarea.pdf-textedit-input')
      await expect(editor).toBeVisible()
      await editor.evaluate((el: HTMLTextAreaElement) =>
        el.setSelectionRange(el.value.length, el.value.length),
      )
      await page.keyboard.type(' x')
      await page.mouse.click(paper.x + paper.width - 40, paper.y + paper.height / 2)
    }
    const patch = page.locator('img.pdf-page-livepreview:not(.pdf-livepreview-pictures)')
    await expect(patch).toBeVisible()
    expect(await patch.evaluate((el) => getComputedStyle(el).filter.includes('invert'))).toBe(true)
    const patchPictures = page.locator('img.pdf-page-livepreview.pdf-livepreview-pictures')
    await expect(patchPictures).toBeVisible()
    expect(await patchPictures.evaluate((el) => getComputedStyle(el).filter)).toBe('none')
    expect(await patchPictures.evaluate((el) => getComputedStyle(el).maskImage)).toContain(
      'data:image/svg+xml',
    )
    await expect(page.locator('img.pdf-thumb-livepreview.pdf-livepreview-pictures')).toBeVisible()
    await page
      .locator('.pdf-page')
      .first()
      .screenshot({
        path: test.info().outputPath('night-pending-edits.png'),
      })
    await page.keyboard.press('ControlOrMeta+s')
    await expect(page.locator('.tb-save-ok')).toBeVisible({ timeout: 20_000 })

    await page.locator('.ribbon-tab').first().click()
    for (let i = 0; i < (await tabs.count()) && !(await night.isVisible()); i++) {
      await tabs.nth(i).click()
    }
    await night.click()
    await expect(page.locator('canvas.pdf-night-images')).toHaveCount(0)
  } finally {
    await launched.app.close()
  }
})
