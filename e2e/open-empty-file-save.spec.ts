import { test, expect } from '@playwright/test'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'
import { mkdtemp, writeFile, stat, readFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'

/**
 * A 0-byte office file (touch, aborted download) opens as a blank document
 * that still belongs to its path, so a plain Save writes the file itself
 * instead of failing the parse and silently saving elsewhere.
 */
const KINDS = [
  { ext: 'docx', url: '://docs/' },
  { ext: 'xlsx', url: '://sheets/' },
  { ext: 'pptx', url: '://slides/' },
]

for (const { ext, url } of KINDS) {
  test(`empty .${ext} opens blank and saves back to its own path`, async () => {
    const dir = await mkdtemp(join(tmpdir(), 'genoffice-empty-'))
    const filename = `empty.${ext}`
    const filePath = join(dir, filename)
    await writeFile(filePath, '')
    const launched = await launchShell({
      onboardingSeen: true,
      videoDir: `open-empty-${ext}`,
      openFile: filePath,
    })
    const { app } = launched
    try {
      await app.evaluate(({ dialog }) => {
        dialog.showSaveDialog = (async () => {
          throw new Error('Save must not fall back to Save As')
        }) as typeof dialog.showSaveDialog
      })
      const editor = await waitForPageWithUrl(app, url)
      if (ext === 'xlsx') {
        await expect(editor.getByRole('button', { name: /^Save As \(/ })).toBeEnabled()
        await expect(editor.locator('.app-shell')).toHaveAttribute('aria-busy', 'false')
      } else {
        await expect(editor.locator('footer .status-msg')).toContainText(`Opened ${filename}`)
      }
      await app.evaluate(({ Menu }) => {
        const save = Menu.getApplicationMenu()
          ?.items.find((item) => item.label === 'File')
          ?.submenu?.items.find((item) => item.label === 'Save')
        if (!save) throw new Error('File → Save is unavailable for the active tab')
        save.click()
      })
      await expect
        .poll(async () => (await stat(filePath)).size, { timeout: 15_000 })
        .toBeGreaterThan(0)
      expect((await readFile(filePath)).subarray(0, 2).toString()).toBe('PK')
      // the tab still shows the file, not an untitled document
      const shellPage = await waitForPageWithUrl(app, 'shell/out')
      await expect(shellPage.locator('.tab-bar .tab-item:not(.tab-home)')).toContainText(filename)
    } finally {
      await closeAndSaveVideo(launched, `open-empty-${ext}`)
    }
  })
}
