import { test, expect } from '@playwright/test'
import { mkdtemp, readFile, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { deflateSync } from 'node:zlib'
import { PDFArray, PDFDict, PDFDocument, PDFName, PDFNumber, PDFStream } from 'pdf-lib'
import { launchShell, waitForPageWithUrl, closeAndSaveVideo, screenshotPath } from './helpers'

const PAGE = { width: 595, height: 842 }
const MM = 72 / 25.4

const crcTable = Array.from({ length: 256 }, (_, n) => {
  let c = n
  for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1
  return c >>> 0
})
const crc = (bytes: Buffer) => {
  let c = 0xffffffff
  for (const b of bytes) c = crcTable[(c ^ b) & 0xff]! ^ (c >>> 8)
  return (c ^ 0xffffffff) >>> 0
}
const chunk = (type: string, data: Buffer) => {
  const body = Buffer.concat([Buffer.from(type, 'latin1'), data])
  const out = Buffer.alloc(body.length + 8)
  out.writeUInt32BE(data.length, 0)
  body.copy(out, 4)
  out.writeUInt32BE(crc(body), body.length + 4)
  return out
}

/** A scanned seal: an opaque white sheet with a red ring 200 px across, off-center */
function scannedSeal(): Buffer {
  const width = 480
  const height = 320
  const rows = Buffer.alloc((width * 3 + 1) * height)
  for (let y = 0; y < height; y++) {
    for (let x = 0; x < width; x++) {
      const d = Math.hypot(x + 0.5 - 300, y + 0.5 - 150)
      const ink = d <= 100 && d >= 84
      const at = y * (width * 3 + 1) + 1 + x * 3
      rows[at] = ink ? 214 : 255
      rows[at + 1] = ink ? 32 : 255
      rows[at + 2] = ink ? 32 : 255
    }
  }
  const head = Buffer.alloc(13)
  head.writeUInt32BE(width, 0)
  head.writeUInt32BE(height, 4)
  head.set([8, 2, 0, 0, 0], 8)
  return Buffer.concat([
    Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
    chunk('IHDR', head),
    chunk('IDAT', deflateSync(rows)),
    chunk('IEND', Buffer.alloc(0)),
  ])
}

test('A picture seal lands at the width set, without its white paper, and can be resized', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-pdf-seal-'))
  const pdfPath = join(dir, 'contract.pdf')
  const sealPath = join(dir, 'seal.png')
  const doc = await PDFDocument.create()
  const first = doc.addPage([PAGE.width, PAGE.height])
  for (let i = 0; i < 12; i++) {
    first.drawText('This agreement is made between the two parties named below.', {
      x: 60,
      y: 760 - i * 28,
      size: 13,
    })
  }
  await writeFile(pdfPath, await doc.save({ useObjectStreams: false }))
  await writeFile(sealPath, scannedSeal())

  const stamps = async () => {
    const saved = await PDFDocument.load(await readFile(pdfPath))
    const annots = saved.getPage(0).node.lookupMaybe(PDFName.of('Annots'), PDFArray)
    const out: { rect: number[]; cutOut: boolean }[] = []
    for (let i = 0; i < (annots?.size() ?? 0); i++) {
      const annot = annots!.lookup(i, PDFDict)
      if (annot.lookup(PDFName.of('Subtype')) !== PDFName.of('Stamp')) continue
      const rect = annot
        .lookup(PDFName.of('Rect'), PDFArray)
        .asArray()
        .map((n) => (n as PDFNumber).asNumber())
      const image = annot
        .lookup(PDFName.of('AP'), PDFDict)
        .lookup(PDFName.of('N'), PDFStream)
        .dict.lookup(PDFName.of('Resources'), PDFDict)
        .lookup(PDFName.of('XObject'), PDFDict)
        .lookup(PDFName.of('Im0'), PDFStream)
      out.push({ rect, cutOut: image.dict.has(PDFName.of('SMask')) })
    }
    return out
  }

  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'pdf-seal',
    openFile: pdfPath,
  })
  try {
    const page = await waitForPageWithUrl(launched.app, '://pdf/')
    const content = page.locator('.pdf-page-content').first()
    await expect(content.locator('canvas')).toBeVisible()
    const dialog = page.getByRole('dialog', { name: 'Add stamp' })
    const width = dialog.getByRole('spinbutton')
    const place = dialog.getByRole('button', { name: 'Place', exact: true })
    const clickPage = async (fx: number, fy: number) => {
      const box = (await content.boundingBox())!
      await page.mouse.click(box.x + box.width * fx, box.y + box.height * fy)
    }

    await page.getByRole('button', { name: 'Annotate', exact: true }).click()
    await page.getByRole('button', { name: 'Stamp', exact: true }).click()
    await expect(place).toBeDisabled()
    await dialog.locator('input[type="file"]').setInputFiles(sealPath)
    await expect(dialog.getByLabel('Remove white background')).toBeChecked()
    await expect(width).toHaveValue('40')
    await width.fill('30')
    // the margins of the scan are cropped away, so the ring is as wide as it is tall
    await expect(dialog.getByText('× 30 mm')).toBeVisible()
    await page.screenshot({ path: screenshotPath('pdf-seal-dialog') })
    await place.click()
    await clickPage(0.5, 0.3)
    await page.screenshot({ path: screenshotPath('pdf-seal-placed') })
    await page.keyboard.press('ControlOrMeta+s')
    await expect.poll(async () => (await stamps()).length).toBe(1)
    const [placed] = await stamps()
    expect(placed!.cutOut).toBe(true)
    expect(placed!.rect[2]! - placed!.rect[0]!).toBeCloseTo(30 * MM, 1)
    expect(placed!.rect[3]! - placed!.rect[1]!).toBeCloseTo(30 * MM, 1)
    // centered on the click, give or take the pixel the pointer snaps to
    expect(Math.abs((placed!.rect[0]! + placed!.rect[2]!) / 2 - PAGE.width * 0.5)).toBeLessThan(2)
    expect(Math.abs((placed!.rect[1]! + placed!.rect[3]!) / 2 - PAGE.height * 0.7)).toBeLessThan(2)

    // The seal was kept for reuse with its width; the signature list does not show it
    await page.getByRole('button', { name: 'Sign', exact: true }).click()
    const signDialog = page.getByRole('dialog', { name: 'Add signature' })
    await expect(signDialog).toBeVisible()
    await expect(signDialog.locator('.pdf-sign-saved-pick')).toHaveCount(0)
    await page.keyboard.press('Escape')
    await page.getByRole('button', { name: 'Stamp', exact: true }).click()
    await expect(dialog.locator('.pdf-sign-saved-pick')).toHaveCount(1)
    await dialog.locator('.pdf-sign-saved-pick').click()
    await expect(width).toHaveValue('30')
    await width.fill('50')
    await place.click()
    await clickPage(0.25, 0.15)

    // Select the new seal and pull its bottom-right corner outwards
    await clickPage(0.25, 0.15)
    const handle = page.locator('.pdf-draw-handle').nth(3)
    await expect(handle).toBeVisible()
    const grip = (await handle.boundingBox())!
    const from = { x: grip.x + grip.width / 2, y: grip.y + grip.height / 2 }
    await page.mouse.move(from.x, from.y)
    await page.mouse.down()
    await page.mouse.move(from.x + 30, from.y + 30, { steps: 5 })
    await page.mouse.move(from.x + 60, from.y + 60, { steps: 5 })
    await page.mouse.up()
    await page.screenshot({ path: screenshotPath('pdf-seal-resized') })
    await page.keyboard.press('ControlOrMeta+s')
    await expect.poll(async () => (await stamps()).length).toBe(2)
    const resized = (await stamps()).find((s) => s.rect[0]! < 200)!
    const w = resized.rect[2]! - resized.rect[0]!
    const h = resized.rect[3]! - resized.rect[1]!
    expect(w).toBeGreaterThan(50 * MM + 10)
    expect(w / h).toBeCloseTo(1, 2)
  } finally {
    await closeAndSaveVideo(launched, 'pdf-seal')
  }
})
