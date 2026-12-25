import { mkdtemp, readFile, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { test, expect } from '@playwright/test'
import JSZip from 'jszip'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl } from './helpers'

// The export takes a picture of the chart and of the frame. The logo doesn't exist.
const PAGE = `<!doctype html>
<html><body>
<h1>Sales</h1>
<svg width="200" height="100"><rect width="200" height="100" fill="#22aa66"/></svg>
<iframe title="Map" srcdoc="<p>Map</p>" width="300" height="100"></iframe>
<p><img src="gone.png" alt="Logo"></p>
</body></html>`

test('html: a page is exported to Word with its pictures', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-html-word-'))
  const page = join(dir, 'sales.html')
  const target = join(dir, 'sales.docx')
  await writeFile(page, PAGE)
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'html-export-word',
    openFile: page,
  })
  try {
    const editor = await waitForPageWithUrl(launched.app, '://html/')
    await expect(editor.frameLocator('.preview-frame').locator('h1')).toHaveText('Sales')
    const start = Date.now()
    await launched.app.evaluate(({ dialog, webContents }, filePath) => {
      dialog.showSaveDialog = (async () => ({
        canceled: false,
        filePath,
      })) as typeof dialog.showSaveDialog
      const html = webContents.getAllWebContents().find((wc) => wc.getURL().includes('://html/'))
      html?.send('html:export-request', 'docx')
    }, target)

    let pictures: string[] = []
    await expect(async () => {
      const zip = await JSZip.loadAsync(await readFile(target))
      pictures = Object.keys(zip.files).filter((name) => name.endsWith('.png'))
    }).toPass({ timeout: 60_000 })
    expect(pictures).toHaveLength(2)
    // waiting for the logo would take 15 seconds
    expect(Date.now() - start).toBeLessThan(15_000)
  } finally {
    await closeAndSaveVideo(launched, 'html-export-word')
  }
})
