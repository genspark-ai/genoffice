import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { expect, test } from '@playwright/test'
import { buildDocx } from '../packages/docx-engine/tests/helpers/build-docx'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl } from './helpers'

test('the PDF submenu previews in the document tab and saves directly for conversion', async () => {
  const workspace = await mkdtemp(join(tmpdir(), 'docs-pdf-output-'))
  const source = join(workspace, 'Forest.docx')
  const destination = join(workspace, 'Converted.pdf')
  await writeFile(
    source,
    await buildDocx({ bodyXml: '<w:p><w:r><w:t>Forest canopy</w:t></w:r></w:p>' }),
  )
  const shell = await launchShell({
    onboardingSeen: true,
    recordVideo: false,
    videoDir: 'docs-pdf-output',
  })
  try {
    await shell.page.evaluate((path) => Reflect.get(window, 'aiOffice').openPath(path), source)
    const editor = await waitForPageWithUrl(shell.app, '://docs/index')
    await expect(editor.locator('.editor-scroll .ProseMirror').first()).toContainText(
      'Forest canopy',
    )
    await shell.app.evaluate(({ dialog }, path) => {
      Reflect.set(globalThis, 'pdfOutputPicks', 0)
      dialog.showSaveDialog = async () => {
        Reflect.set(globalThis, 'pdfOutputPicks', Reflect.get(globalThis, 'pdfOutputPicks') + 1)
        return { canceled: false, filePath: path }
      }
    }, destination)
    const picks = () => shell.app.evaluate(() => Reflect.get(globalThis, 'pdfOutputPicks'))
    const tabs = () => shell.page.locator('.tab-title').allTextContents()
    const sourceTabs = await tabs()
    const sawProgress = () => editor.evaluate(() => Reflect.get(window, 'pdfOutputSawProgress'))
    await editor.evaluate(() => {
      new MutationObserver(() => {
        if (document.querySelector('.doc-output-progress progress')?.checkVisibility())
          Reflect.set(window, 'pdfOutputSawProgress', true)
      }).observe(document.body, { childList: true, subtree: true })
    })
    const choose = async (action: 'Preview' | 'Convert') => {
      await editor.getByRole('button', { name: 'Convert', exact: true }).click()
      await editor.getByRole('menuitem', { name: 'Convert to PDF', exact: true }).click()
      await editor
        .getByRole('menu', { name: 'Convert to PDF', exact: true })
        .getByRole('menuitem', { name: action, exact: true })
        .click()
    }

    await choose('Preview')
    const preview = editor.getByRole('dialog', { name: 'PDF · Preview' })
    await expect(preview.locator('canvas')).toBeVisible()
    expect(await picks()).toBe(0)
    expect(await sawProgress()).toBe(true)
    expect(await tabs()).toEqual(sourceTabs)
    await expect(editor.locator('.pagination-preview')).toHaveCount(0)
    await preview.getByRole('button', { name: 'Close', exact: true }).click()
    await expect(preview).toHaveCount(0)
    await expect(editor.locator('.editor-scroll .ProseMirror').first()).toBeVisible()

    await editor.evaluate(() => Reflect.set(window, 'pdfOutputSawProgress', false))
    await choose('Convert')
    await expect.poll(picks).toBe(1)
    await expect(editor.locator('.app-toast.success')).toContainText('Converted.pdf')
    expect(await sawProgress()).toBe(true)
    expect((await readFile(destination)).subarray(0, 4).toString()).toBe('%PDF')
    await expect(editor.locator('.pagination-preview, .doc-output-preview')).toHaveCount(0)
    expect(await tabs()).toEqual(sourceTabs)
  } finally {
    await closeAndSaveVideo(shell, 'docs-pdf-output')
    await rm(workspace, { recursive: true, force: true })
  }
})
