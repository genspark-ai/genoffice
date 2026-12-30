import { test, expect } from '@playwright/test'
import { chmod, mkdtemp, readFile, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { dirname, join } from 'node:path'
import { PDFArray, PDFDocument, PDFName } from 'pdf-lib'
import { launchShell, waitForPageWithUrl, closeAndSaveVideo, screenshotPath } from './helpers'

const PAGE = { width: 400, height: 600 }
const STROKE_TOP = 80

// Windows has no folder mode to refuse a new file with.
test.skip(process.platform === 'win32', 'needs POSIX permissions')

test('Save on a file that cannot be written says so and goes on to Save As', async () => {
  const locked = await mkdtemp(join(tmpdir(), 'genoffice-pdf-refused-'))
  const elsewhere = await mkdtemp(join(tmpdir(), 'genoffice-pdf-refused-out-'))
  const pdfPath = join(locked, 'ink.pdf')
  const copyPath = join(elsewhere, 'ink-copy.pdf')
  const doc = await PDFDocument.create()
  const first = doc.addPage([PAGE.width, PAGE.height])
  const y = PAGE.height - STROKE_TOP
  first.node.set(
    PDFName.of('Annots'),
    doc.context.obj([
      doc.context.register(
        doc.context.obj({
          Type: 'Annot',
          Subtype: 'Ink',
          Rect: [98, y - 2, 302, y + 2],
          InkList: [[100, y, 300, y]],
          C: [0.86, 0.22, 0.18],
          BS: { W: 2 },
          F: 4,
        }),
      ),
    ]),
  )
  const source = await doc.save({ useObjectStreams: false })
  await writeFile(pdfPath, source)
  await chmod(pdfPath, 0o444)
  await chmod(locked, 0o555)
  const inkCount = async (path: string) => {
    const saved = await PDFDocument.load(await readFile(path))
    return saved.getPage(0).node.lookupMaybe(PDFName.of('Annots'), PDFArray)?.size() ?? 0
  }

  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'pdf-save-refused-goes-to-save-as',
    openFile: pdfPath,
  })
  try {
    const page = await waitForPageWithUrl(launched.app, '://pdf/')
    const content = page.locator('.pdf-page-content').first()
    await expect(content.locator('canvas')).toBeVisible()
    await expect(async () => {
      const box = (await content.boundingBox())!
      await page.mouse.click(box.x + box.width / 2, box.y + (box.height * STROKE_TOP) / PAGE.height)
      await expect(page.locator('.pdf-del-popup')).toBeVisible({ timeout: 1000 })
    }).toPass({ timeout: 15_000 })
    await page.locator('.pdf-del-popup-danger').click()

    await launched.app.evaluate(({ dialog }, out) => {
      const asked = ((globalThis as Record<string, unknown>).saveDialogStarts ??= []) as string[]
      dialog.showSaveDialog = async (...args: unknown[]) => {
        const options = args[args.length - 1] as { defaultPath?: string }
        asked.push(options.defaultPath ?? '')
        return { canceled: false, filePath: out }
      }
    }, copyPath)
    await page.keyboard.press('ControlOrMeta+s')

    await expect(page.getByText('Use Save As to save it somewhere else')).toBeVisible()
    await page.screenshot({ path: screenshotPath('pdf-save-refused') })
    await expect.poll(() => inkCount(copyPath).catch(() => -1)).toBe(0)
    // the dialog started outside the folder that refuses new files, under the same name
    const starts = await launched.app.evaluate(
      () => (globalThis as Record<string, unknown>).saveDialogStarts as string[],
    )
    expect(starts).toHaveLength(1)
    expect(dirname(starts[0]!)).not.toBe(locked)
    expect(starts[0]!.endsWith('ink.pdf')).toBe(true)
    expect(Buffer.compare(await readFile(pdfPath), Buffer.from(source))).toBe(0)
  } finally {
    await chmod(locked, 0o755)
    await closeAndSaveVideo(launched, 'pdf-save-refused-goes-to-save-as')
  }
})
