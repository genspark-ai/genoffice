import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { expect, test } from '@playwright/test'
import { buildDocx } from '../packages/docx-engine/tests/helpers/build-docx'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl } from './helpers'

test('the PDF submenu previews in the document tab and saves directly for conversion', async () => {
  const workspace = await mkdtemp(join(tmpdir(), 'docs-pdf-output-'))
  const source = join(workspace, 'Forest.docx')
  const destinations = ['Converted.pdf', 'Exported from preview.pdf'].map((name) =>
    join(workspace, name),
  )
  await writeFile(
    source,
    await buildDocx({
      bodyXml:
        '<w:p><w:r><w:t>Forest canopy</w:t></w:r></w:p>' +
        '<w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>Forest floor</w:t></w:r></w:p>',
    }),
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
    await shell.app.evaluate(({ dialog }, paths) => {
      let count = 0
      Reflect.set(globalThis, 'pdfOutputPicks', count)
      dialog.showSaveDialog = async () => {
        const filePath = paths[count++]
        Reflect.set(globalThis, 'pdfOutputPicks', count)
        return { canceled: false, filePath }
      }
    }, destinations)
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
    const preview = editor.locator('.pagination-preview')
    const pages = preview.locator('.pv-page')
    await expect(pages).toHaveCount(2)
    await expect(pages.nth(0)).toBeInViewport()
    const coversEditor = await preview.evaluate((surface) => {
      const { top, left, right, bottom } = surface.getBoundingClientRect()
      return top === 0 && left === 0 && right === innerWidth && bottom === innerHeight
    })
    expect(coversEditor).toBe(true)
    await preview.locator('.pv-scroll').evaluate((scroll) => {
      scroll.scrollTop = scroll.scrollHeight
    })
    await expect(pages.nth(1)).toBeInViewport()
    expect(await picks()).toBe(0)
    expect(await tabs()).toEqual(sourceTabs)
    await expect(editor.locator('.doc-output-preview')).toHaveCount(0)
    await editor.keyboard.press('Escape')
    await expect(preview).toHaveCount(0)
    await expect(editor.locator('.editor-scroll .ProseMirror').first()).toBeVisible()

    const assertConverted = async (index: number, name: string) => {
      await expect.poll(picks).toBe(index + 1)
      await expect(editor.locator('.app-toast.success').filter({ hasText: name })).toBeVisible()
      expect(await sawProgress()).toBe(true)
      expect((await readFile(destinations[index])).subarray(0, 4).toString()).toBe('%PDF')
      await expect(editor.locator('.pagination-preview, .doc-output-preview')).toHaveCount(0)
      expect(await tabs()).toEqual(sourceTabs)
    }

    await editor.evaluate(() => Reflect.set(window, 'pdfOutputSawProgress', false))
    await choose('Convert')
    await assertConverted(0, 'Converted.pdf')

    await choose('Preview')
    await expect(pages).toHaveCount(2)
    expect(await picks()).toBe(1)
    await editor.evaluate(() => Reflect.set(window, 'pdfOutputSawProgress', false))
    await preview.getByRole('button', { name: 'Export PDF', exact: true }).click()
    await assertConverted(1, 'Exported from preview.pdf')
  } finally {
    await closeAndSaveVideo(shell, 'docs-pdf-output')
    await rm(workspace, { recursive: true, force: true })
  }
})
