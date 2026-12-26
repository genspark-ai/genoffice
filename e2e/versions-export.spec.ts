import { test, expect, type ElectronApplication, type Page } from '@playwright/test'
import { mkdtemp, readFile, writeFile, access } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import JSZip from 'jszip'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

/**
 * Version-history export (design: docs/versions-export-design.md, interview
 * 2026-12-25) — the e2e gate:
 *  - the panel header export button stays disabled on the empty history
 *    (no-HEAD baseline) and enables with the first version;
 *  - clicking it runs the main-process save dialog (overridden here to a
 *    fixed path — the native dialog itself is not testable) and writes the
 *    archive: one file per version + manifest.json with the document path,
 *    the version count and round-trippable bytes.
 */

/** the shell chrome window that paints the drawer (owns the tab strip) */
async function shellChrome(app: ElectronApplication): Promise<Page> {
  for (const w of app.windows()) {
    if (
      (await w
        .locator('.tab-versions-btn')
        .count()
        .catch(() => 0)) > 0
    )
      return w
  }
  throw new Error(
    `no shell chrome window; windows: ${app
      .windows()
      .map((w) => w.url().slice(0, 60))
      .join(' | ')}`,
  )
}

test('export the full version history from the unified panel', async () => {
  test.setTimeout(300_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-versions-export-'))
  const filePath = join(dir, 'note.md')
  const zipPath = join(dir, 'history-export.zip')
  await writeFile(filePath, '# Unified\n\nbase text\n', 'utf8')

  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'versions-export',
    openFile: filePath,
  })
  try {
    const { app } = launched
    const page = await waitForPageWithUrl(app, '://markdown/')
    await page.waitForTimeout(2500)

    // the native save dialog is the user flow; the test answers it directly
    await app.evaluate(({ dialog }, target) => {
      dialog.showSaveDialog = (async () => ({
        canceled: false,
        filePath: target,
      })) as typeof dialog.showSaveDialog
    }, zipPath)

    const chrome = await shellChrome(app)
    await chrome.locator('.tab-versions-btn').click()
    const drawer = chrome.locator('.sv-drawer')
    await expect(drawer).toBeVisible({ timeout: 20_000 })
    const exportBtn = drawer.locator('.sv-export-btn')

    // empty history (no-HEAD baseline): the button waits for a first version
    await expect(exportBtn).toBeDisabled({ timeout: 10_000 })

    // one save starts the history and enables the export
    await page.locator('.doc-editor').click()
    await page.keyboard.type(' EXPORT-MARK', { delay: 10 })
    await page.keyboard.press('Control+s')
    await expect(exportBtn).toBeEnabled({ timeout: 30_000 })

    await exportBtn.click()
    await expect
      .poll(
        async () => {
          try {
            await access(zipPath)
            return true
          } catch {
            return false
          }
        },
        { timeout: 30_000, message: 'the archive appears' },
      )
      .toBe(true)

    const zip = await JSZip.loadAsync(await readFile(zipPath))
    expect(Object.keys(zip.files)).toContain('manifest.json')
    const manifest = JSON.parse(await zip.file('manifest.json')!.async('string'))
    expect(manifest.format).toBe('genoffice-versions-v1')
    expect(manifest.document).toBe(filePath)
    expect(manifest.versions).toHaveLength(1)
    expect(manifest.errors).toEqual([])
    const versionFile = manifest.versions[0].file
    expect(Object.keys(zip.files)).toContain(versionFile)
    const bytes = await zip.file(versionFile)!.async('nodebuffer')
    expect(bytes.toString('utf8')).toContain('EXPORT-MARK')
  } finally {
    await closeAndSaveVideo(launched, 'versions-export')
  }
})
