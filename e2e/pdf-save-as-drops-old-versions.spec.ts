import { test, expect } from '@playwright/test'
import { mkdtemp, readFile, stat, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { PDFDocument } from 'pdf-lib'
import { launchShell, waitForPageWithUrl, closeAndSaveVideo } from './helpers'

test('Save As of a file saved many times writes the copy without the replaced versions', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-pdf-save-as-'))
  const pdfPath = join(dir, 'two.pdf')
  const copyPath = join(dir, 'copy.pdf')
  const doc = await PDFDocument.create()
  doc.addPage([400, 600])
  doc.addPage([400, 600])
  await writeFile(pdfPath, await doc.save({ useObjectStreams: false }))
  const widths = async (path: string) =>
    (await PDFDocument.load(await readFile(path))).getPages().map((p) => Math.round(p.getWidth()))
  // every incremental update ends the file with one more of these
  const writes = async (path: string) =>
    (await readFile(path)).toString('latin1').split('%%EOF').length - 1

  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'pdf-save-as-drops-old-versions',
    openFile: pdfPath,
  })
  try {
    const page = await waitForPageWithUrl(launched.app, '://pdf/')
    await expect(page.locator('.pdf-thumb')).toHaveCount(2)

    // each change is written to the file at once, so the document has nothing pending
    await page.getByText('Pages', { exact: true }).first().click()
    const sizes: [string, number][] = [
      ['A4', 595],
      ['Letter', 612],
      ['A3', 842],
      ['Legal', 612],
      ['A4', 595],
      ['A3', 842],
    ]
    for (const [name, width] of sizes) {
      await page.getByRole('button', { name: 'Page size', exact: true }).click()
      await page.getByRole('button', { name, exact: true }).click()
      await expect.poll(() => widths(pdfPath)).toEqual([width, width])
    }
    expect(await writes(pdfPath)).toBe(sizes.length + 1)

    await launched.app.evaluate(({ dialog, Menu }, out) => {
      dialog.showSaveDialog = async () => ({ canceled: false, filePath: out })
      const saveAs = Menu.getApplicationMenu()!
        .items.flatMap((top) => top.submenu?.items ?? [])
        .find((item) => item.accelerator === 'CmdOrCtrl+Shift+S')!
      saveAs.click()
    }, copyPath)

    await expect.poll(() => writes(copyPath).catch(() => 0)).toBe(1)
    expect(await widths(copyPath)).toEqual([842, 842])
    expect((await stat(copyPath)).size).toBeLessThan((await stat(pdfPath)).size)
    expect(await writes(pdfPath)).toBe(sizes.length + 1)
  } finally {
    await closeAndSaveVideo(launched, 'pdf-save-as-drops-old-versions')
  }
})
