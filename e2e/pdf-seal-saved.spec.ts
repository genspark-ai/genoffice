import { test, expect } from '@playwright/test'
import type { Page } from '@playwright/test'
import { mkdir, mkdtemp, readFile, rm, stat, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { deflateSync } from 'node:zlib'
import { PDFArray, PDFDict, PDFDocument, PDFName, PDFNumber, PDFStream } from 'pdf-lib'
import { launchShell, waitForPageWithUrl, closeAndSaveVideo, screenshotPath } from './helpers'

const PAGE = { width: 595, height: 842 }
const MM = 72 / 25.4
const SEAL_PX = 200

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

/** A round seal on white paper: a red ring with a bar across it, edge to edge */
function sealPicture(): Buffer {
  const rows = Buffer.alloc((SEAL_PX * 3 + 1) * SEAL_PX)
  for (let y = 0; y < SEAL_PX; y++) {
    for (let x = 0; x < SEAL_PX; x++) {
      const d = Math.hypot(x + 0.5 - SEAL_PX / 2, y + 0.5 - SEAL_PX / 2)
      const ink = (d <= 100 && d >= 86) || (d < 86 && Math.abs(y - SEAL_PX / 2) < 9)
      const at = y * (SEAL_PX * 3 + 1) + 1 + x * 3
      rows[at] = ink ? 214 : 255
      rows[at + 1] = ink ? 32 : 255
      rows[at + 2] = ink ? 32 : 255
    }
  }
  const head = Buffer.alloc(13)
  head.writeUInt32BE(SEAL_PX, 0)
  head.writeUInt32BE(SEAL_PX, 4)
  head.set([8, 2, 0, 0, 0], 8)
  return Buffer.concat([
    Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
    chunk('IHDR', head),
    chunk('IDAT', deflateSync(rows)),
    chunk('IEND', Buffer.alloc(0)),
  ])
}

async function workDir(name: string): Promise<string> {
  const base = process.env.GENOFFICE_SEAL_SPEC_DIR
  if (!base) return mkdtemp(join(tmpdir(), `genoffice-${name}-`))
  await mkdir(join(base, name), { recursive: true })
  return join(base, name)
}

/** A directory made for one run goes with it; one the caller named is theirs to keep */
async function dropWorkDir(dir: string): Promise<void> {
  if (!process.env.GENOFFICE_SEAL_SPEC_DIR) await rm(dir, { recursive: true, force: true })
}

async function contract(path: string, pages: number): Promise<void> {
  const doc = await PDFDocument.create()
  for (let p = 0; p < pages; p++) {
    const page = doc.addPage([PAGE.width, PAGE.height])
    for (let i = 0; i < 12; i++) {
      page.drawText(`Page ${p + 1}: this agreement is made between the two parties.`, {
        x: 60,
        y: 760 - i * 28,
        size: 13,
      })
    }
  }
  await writeFile(path, await doc.save({ useObjectStreams: false }))
}

interface Stamp {
  page: number
  rect: number[]
  imageWidth: number
}

async function stampsIn(path: string): Promise<{ stamps: Stamp[]; images: number }> {
  const saved = await PDFDocument.load(await readFile(path))
  const stamps: Stamp[] = []
  saved.getPages().forEach((page, index) => {
    const annots = page.node.lookupMaybe(PDFName.of('Annots'), PDFArray)
    for (let i = 0; i < (annots?.size() ?? 0); i++) {
      const annot = annots!.lookup(i, PDFDict)
      if (annot.lookup(PDFName.of('Subtype')) !== PDFName.of('Stamp')) continue
      const image = annot
        .lookup(PDFName.of('AP'), PDFDict)
        .lookup(PDFName.of('N'), PDFStream)
        .dict.lookup(PDFName.of('Resources'), PDFDict)
        .lookup(PDFName.of('XObject'), PDFDict)
        .lookup(PDFName.of('Im0'), PDFStream)
      stamps.push({
        page: index,
        rect: annot
          .lookup(PDFName.of('Rect'), PDFArray)
          .asArray()
          .map((n) => (n as PDFNumber).asNumber()),
        imageWidth: image.dict.lookup(PDFName.of('Width'), PDFNumber).asNumber(),
      })
    }
  })
  // every object of the file, reachable or not: a picture left behind counts
  const images = saved.context
    .enumerateIndirectObjects()
    .filter(
      ([, object]) =>
        object instanceof PDFStream &&
        object.dict.get(PDFName.of('Subtype')) === PDFName.of('Image') &&
        object.dict.has(PDFName.of('SMask')),
    ).length
  return { stamps, images }
}

async function pickSeal(page: Page, sealPath: string) {
  await page.getByRole('button', { name: 'Annotate', exact: true }).click()
  await page.getByRole('button', { name: 'Stamp', exact: true }).click()
  const dialog = page.getByRole('dialog', { name: 'Add stamp' })
  await dialog.locator('input[type="file"]').setInputFiles(sealPath)
  await expect(dialog.getByText('× 40 mm')).toBeVisible()
  return dialog
}

/** The stamps of the file load a moment after the page paints, and a click before
    that selects nothing: click until the corner handles answer */
async function selectSavedSeal(page: Page, point: { x: number; y: number }): Promise<void> {
  await expect(async () => {
    await page.mouse.click(point.x, point.y)
    await expect(page.locator('.pdf-draw-handle')).toHaveCount(4, { timeout: 1000 })
  }).toPass()
}

async function drag(page: Page, from: { x: number; y: number }, dx: number, dy: number) {
  await page.mouse.move(from.x, from.y)
  await page.mouse.down()
  await page.mouse.move(from.x + dx / 2, from.y + dy / 2, { steps: 5 })
  await page.mouse.move(from.x + dx, from.y + dy, { steps: 5 })
  await page.mouse.up()
}

test('A seal saved in the file is resized, moved and removed in place', async () => {
  const dir = await workDir('seal-saved')
  const pdfPath = join(dir, 'contract.pdf')
  const sealPath = join(dir, 'seal.png')
  await contract(pdfPath, 1)
  await writeFile(sealPath, sealPicture())

  let launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'pdf-seal-saved',
    openFile: pdfPath,
  })
  try {
    let page = await waitForPageWithUrl(launched.app, '://pdf/')
    let content = page.locator('.pdf-page-content').first()
    await expect(content.locator('canvas')).toBeVisible()
    const at = async (fx: number, fy: number) => {
      const box = (await content.boundingBox())!
      return { x: box.x + box.width * fx, y: box.y + box.height * fy }
    }
    const clickPage = async (fx: number, fy: number) => {
      const point = await at(fx, fy)
      await page.mouse.click(point.x, point.y)
    }

    const dialog = await pickSeal(page, sealPath)
    await dialog.getByRole('button', { name: 'Place', exact: true }).click()
    await clickPage(0.5, 0.3)
    await page.keyboard.press('ControlOrMeta+s')
    await expect.poll(async () => (await stampsIn(pdfPath)).stamps.length).toBe(1)
    const placed = await stampsIn(pdfPath)
    const sizeAfterPlacing = (await stat(pdfPath)).size
    expect(placed.stamps[0]!.rect[2]! - placed.stamps[0]!.rect[0]!).toBeCloseTo(40 * MM, 1)
    if (process.env.GENOFFICE_SEAL_SPEC_DIR) {
      await writeFile(join(dir, 'placed.pdf'), await readFile(pdfPath))
    }

    // The seal now lives in the file: a click selects it with the same corner handles
    await expect(page.locator('.pdf-scroll .pdf-draw-shape')).toHaveCount(0)
    await selectSavedSeal(page, await at(0.5, 0.3))
    const handles = page.locator('.pdf-draw-handle')
    // Escape lets go of it, also where the seal leaves no bare page to click
    await page.keyboard.press('Escape')
    await expect(handles).toHaveCount(0)
    await selectSavedSeal(page, await at(0.5, 0.3))
    await page.mouse.move(5, 5)
    // the page raster gives the seal up to the drawing layer, so it is not shown twice
    await expect(page.locator('.pdf-page-livepreview').first()).toBeVisible()
    await page.screenshot({ path: screenshotPath('pdf-seal-saved-selected') })
    const grip = (await handles.nth(3).boundingBox())!
    await drag(page, { x: grip.x + grip.width / 2, y: grip.y + grip.height / 2 }, 60, 60)
    await expect(handles).toHaveCount(4)
    await page.screenshot({ path: screenshotPath('pdf-seal-saved-resized') })
    await page.keyboard.press('ControlOrMeta+s')
    await expect
      .poll(async () => {
        const [stamp] = (await stampsIn(pdfPath)).stamps
        return stamp!.rect[2]! - stamp!.rect[0]!
      })
      .toBeGreaterThan(40 * MM + 10)
    const resized = await stampsIn(pdfPath)
    expect(resized.stamps).toHaveLength(1)
    expect(resized.images).toBe(placed.images)
    const [big] = resized.stamps
    expect((big!.rect[2]! - big!.rect[0]!) / (big!.rect[3]! - big!.rect[1]!)).toBeCloseTo(1, 2)
    // top-left stayed where it was: the bottom-right corner was the one pulled
    expect(big!.rect[0]!).toBeCloseTo(placed.stamps[0]!.rect[0]!, 0)
    expect(big!.rect[3]!).toBeCloseTo(placed.stamps[0]!.rect[3]!, 0)
    // only the annotation was written again, behind the bytes already there
    expect((await stat(pdfPath)).size - sizeAfterPlacing).toBeLessThan(2000)
    if (process.env.GENOFFICE_SEAL_SPEC_DIR) {
      await writeFile(join(dir, 'resized.pdf'), await readFile(pdfPath))
    }

    // Reopened in a new session, it is dragged somewhere else
    await closeAndSaveVideo(launched, 'pdf-seal-saved')
    launched = await launchShell({
      onboardingSeen: true,
      videoDir: 'pdf-seal-saved',
      openFile: pdfPath,
    })
    page = await waitForPageWithUrl(launched.app, '://pdf/')
    content = page.locator('.pdf-page-content').first()
    await expect(content.locator('canvas')).toBeVisible()
    await selectSavedSeal(page, await at(0.5, 0.3))
    await drag(page, await at(0.5, 0.3), -120, 150)
    await page.mouse.move(5, 5)
    await page.screenshot({ path: screenshotPath('pdf-seal-saved-moved') })
    await page.keyboard.press('ControlOrMeta+s')
    await expect
      .poll(async () => (await stampsIn(pdfPath)).stamps[0]!.rect[0]!)
      .toBeLessThan(big!.rect[0]! - 30)
    const moved = await stampsIn(pdfPath)
    expect(moved.stamps).toHaveLength(1)
    expect(moved.images).toBe(placed.images)
    expect(moved.stamps[0]!.rect[2]! - moved.stamps[0]!.rect[0]!).toBeCloseTo(
      big!.rect[2]! - big!.rect[0]!,
      0,
    )
    if (process.env.GENOFFICE_SEAL_SPEC_DIR) {
      await writeFile(join(dir, 'moved.pdf'), await readFile(pdfPath))
    }

    // Moved and then undone, nothing is left to save; selected and deleted, it is gone
    const box = (await content.boundingBox())!
    const scale = box.width / PAGE.width
    const [x1, y1, x2, y2] = moved.stamps[0]!.rect as [number, number, number, number]
    const center = {
      x: box.x + ((x1 + x2) / 2) * scale,
      y: box.y + (PAGE.height - (y1 + y2) / 2) * scale,
    }
    // the reload after the save takes the moved drawing away: only then is a click the file's seal
    await expect(page.locator('.pdf-scroll .pdf-draw-shape')).toHaveCount(0)
    await selectSavedSeal(page, center)
    await drag(page, center, 40, 0)
    await expect(page.locator('.pdf-scroll .pdf-draw-shape')).toHaveCount(1)
    await page.keyboard.press('ControlOrMeta+z')
    await expect(page.locator('.pdf-scroll .pdf-draw-shape')).toHaveCount(0)
    await selectSavedSeal(page, center)
    await page.keyboard.press('Delete')
    await page.keyboard.press('ControlOrMeta+s')
    await expect.poll(async () => (await stampsIn(pdfPath)).stamps.length).toBe(0)
  } finally {
    await closeAndSaveVideo(launched, 'pdf-seal-saved')
    await dropWorkDir(dir)
  }
})

test('A cross-page seal puts one strip of the seal at the right edge of every page', async () => {
  const dir = await workDir('seal-paging')
  const pdfPath = join(dir, 'contract.pdf')
  const sealPath = join(dir, 'seal.png')
  await contract(pdfPath, 5)
  await writeFile(sealPath, sealPicture())

  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'pdf-seal-paging',
    openFile: pdfPath,
  })
  try {
    const page = await waitForPageWithUrl(launched.app, '://pdf/')
    const content = page.locator('.pdf-page-content').first()
    await expect(content.locator('canvas')).toBeVisible()

    const dialog = await pickSeal(page, sealPath)
    await dialog.getByLabel('Cross-page stamp').check()
    await expect(dialog.getByRole('textbox', { name: 'Pages' })).toHaveValue('1-5')
    await page.screenshot({ path: screenshotPath('pdf-seal-paging-dialog') })
    await dialog.getByRole('button', { name: 'Place', exact: true }).click()
    const box = (await content.boundingBox())!
    await page.mouse.move(box.x + box.width * 0.6, box.y + box.height * 0.5)
    await expect(page.locator('.pdf-sign-ghost')).toBeVisible()
    await page.screenshot({ path: screenshotPath('pdf-seal-paging-ghost') })
    await page.mouse.click(box.x + box.width * 0.6, box.y + box.height * 0.5)
    await expect(page.locator('.pdf-scroll .pdf-draw-shape').first()).toBeVisible()
    await page.mouse.move(5, 5)
    await page.screenshot({ path: screenshotPath('pdf-seal-paging-placed') })

    // the five strips are one step to undo and to redo
    await page.keyboard.press('ControlOrMeta+z')
    await expect(page.locator('.pdf-scroll .pdf-draw-shape')).toHaveCount(0)
    await page.keyboard.press('ControlOrMeta+Shift+z')
    await expect(page.locator('.pdf-scroll .pdf-draw-shape').first()).toBeVisible()

    await page.keyboard.press('ControlOrMeta+s')
    await expect.poll(async () => (await stampsIn(pdfPath)).stamps.length).toBe(5)
    const { stamps } = await stampsIn(pdfPath)
    expect(stamps.map((s) => s.page)).toEqual([0, 1, 2, 3, 4])
    for (const stamp of stamps) {
      expect(stamp.rect[2]!).toBeCloseTo(PAGE.width, 1)
      expect(stamp.rect[2]! - stamp.rect[0]!).toBeCloseTo((40 * MM) / 5, 1)
      expect(stamp.rect[3]! - stamp.rect[1]!).toBeCloseTo(40 * MM, 1)
      expect(stamp.rect[1]!).toBeCloseTo(stamps[0]!.rect[1]!, 1)
      expect(Math.abs((stamp.rect[1]! + stamp.rect[3]!) / 2 - PAGE.height / 2)).toBeLessThan(2)
    }
    expect(stamps.reduce((sum, s) => sum + s.imageWidth, 0)).toBe(SEAL_PX)
  } finally {
    await closeAndSaveVideo(launched, 'pdf-seal-paging')
    await dropWorkDir(dir)
  }
})
