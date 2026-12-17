/**
 * A text frame (w:framePr) moves with the mouse: a click in it shows its
 * border, a drag on the border carries it down the page, and the saved file
 * holds the frame beside the paragraph it was dropped at.
 */
import { test, expect, type Page } from '@playwright/test'
import JSZip from 'jszip'
import { mkdirSync, mkdtempSync, readFileSync, realpathSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'
import { docxWith, saveFromMenu } from './docs-objects-fixture'

const documentXml = async (file: string): Promise<string> => {
  const zip = await JSZip.loadAsync(readFileSync(file))
  return (await zip.file('word/document.xml')?.async('string')) ?? ''
}

const ready = (page: Page) =>
  page.waitForFunction(
    () => Boolean((window as unknown as { __aidocs?: { editor?: unknown } }).__aidocs?.editor),
    undefined,
    { timeout: 30_000 },
  )

const body = (t: string) =>
  `<w:p><w:r><w:t>${t} ${'lorem ipsum dolor sit amet '.repeat(12)}</w:t></w:r></w:p>`
const frame =
  '<w:p><w:pPr><w:framePr w:w="1417" w:h="1167" w:hRule="exact" w:wrap="around" w:vAnchor="text" w:hAnchor="page" w:x="10348" w:y="1"/></w:pPr><w:r><w:t>Side note</w:t></w:r></w:p>'

test('a text frame is dragged by its border and saved where it was dropped', async () => {
  test.setTimeout(240_000)
  const dir = realpathSync(
    mkdtempSync(join(process.env.TMPDIR ?? tmpdir(), 'genoffice-e2e-frame-drag-')),
  )
  const userDataDir = join(dir, 'user-data')
  mkdirSync(userDataDir)
  const docPath = join(dir, 'frame.docx')
  writeFileSync(docPath, await docxWith(frame + body('One') + body('Two') + body('Three')))
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'docs-frame-drag',
    openFile: docPath,
    userDataDir,
  })
  try {
    const { app } = launched
    const page = await waitForPageWithUrl(app, '://docs/')
    await ready(page)
    const box = page.locator('.doc-page .doc-para-frame')
    await expect(box).toHaveCount(1, { timeout: 30_000 })
    const third = page.locator('.doc-page p', { hasText: 'Three' })

    await box.click()
    await expect(box).toHaveClass(/doc-frame-active/)
    const from = (await box.boundingBox())!
    const target = (await third.boundingBox())!
    const dy = target.y + 12 - from.y
    await page.mouse.move(from.x - 2, from.y + from.height / 2)
    await page.mouse.down()
    await page.mouse.move(from.x - 2, from.y + from.height / 2 + dy / 2, { steps: 5 })
    await expect(page.locator('.doc-frame-drag-ghost')).toHaveCount(1)
    await page.mouse.move(from.x - 2, from.y + from.height / 2 + dy, { steps: 5 })
    await page.mouse.up()
    await expect(page.locator('.doc-frame-drag-ghost')).toHaveCount(0)

    await expect
      .poll(async () => Math.abs((await box.boundingBox())!.y - (from.y + dy)))
      .toBeLessThan(2)
    expect(Math.abs((await box.boundingBox())!.x - from.x)).toBeLessThan(1)
    await page.screenshot({ path: test.info().outputPath('dropped.png') })

    await saveFromMenu(app)
    await expect
      .poll(
        async () => {
          const xml = await documentXml(docPath)
          const paras = xml.match(/<w:p>[\s\S]*?<\/w:p>/g) ?? []
          const at = paras.findIndex((p) => p.includes('<w:framePr'))
          const y = Number(/<w:framePr[^>]*w:y="(\d+)"/.exec(xml)?.[1] ?? -1)
          return [at, paras[at + 1]?.includes('Three') ?? false, y > 100 && y < 300]
        },
        { timeout: 30_000 },
      )
      .toEqual([2, true, true])

    await page.keyboard.press('ControlOrMeta+z')
    await expect.poll(async () => Math.abs((await box.boundingBox())!.y - from.y)).toBeLessThan(2)
  } finally {
    await closeAndSaveVideo(launched, 'docs-frame-drag')
    rmSync(dir, { recursive: true, force: true })
  }
})
