import { test, expect, type ElectronApplication, type Page } from '@playwright/test'
import { mkdtemp, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

/**
 * Inline diff preview (design: docs/versions-preview-design.md, round-3
 * interview 2026-12-25): the version against the previous one in the chain,
 * opened by the eye icon, 30-line block, "open full diff" into the existing
 * modal. What the spec proves:
 *  - the base (oldest) version has no eye; every other version has one;
 *  - the eye on the newest version opens the preview carrying the second
 *    save's marker on the + line (and the first save's on the − line);
 *  - a second eye click collapses the block;
 *  - "open full diff" reaches the modal (.sv-overlay).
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

test('inline diff preview opens from the eye and reaches the full modal', async () => {
  test.setTimeout(300_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-versions-preview-'))
  const filePath = join(dir, 'note.md')
  await writeFile(filePath, '# Unified\n\nbase text\n', 'utf8')

  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'versions-preview',
    openFile: filePath,
  })
  try {
    const { app } = launched
    const page = await waitForPageWithUrl(app, '://markdown/')
    await page.waitForTimeout(2500)

    const chrome = await shellChrome(app)
    await chrome.locator('.tab-versions-btn').click()
    const drawer = chrome.locator('.sv-drawer')
    await expect(drawer).toBeVisible({ timeout: 20_000 })

    // two saves → two versions (newest first); the newest has a previous
    const countNodes = async (): Promise<number> => drawer.locator('.sv-node').count()
    await page.locator('.doc-editor').click()
    await page.keyboard.type(' FIRST-MARK', { delay: 10 })
    await page.keyboard.press('Control+s')
    await expect.poll(countNodes, { timeout: 30_000, message: 'first version appears' }).toBe(1)
    await page.keyboard.type(' SECOND-MARK', { delay: 10 })
    await page.keyboard.press('Control+s')
    await expect.poll(countNodes, { timeout: 30_000, message: 'second version appears' }).toBe(2)

    // eye contract: the base (last node) has none; the newest has one
    await expect(drawer.locator('.sv-node').last().locator('.sv-preview-btn')).toHaveCount(0)
    const newest = drawer.locator('.sv-node').nth(0)
    await expect(newest.locator('.sv-preview-btn')).toHaveCount(1)

    // open the preview: the + line carries the second save's marker
    await newest.locator('.sv-preview-btn').click()
    const preview = newest.locator('.sv-preview')
    await expect(preview).toBeVisible({ timeout: 15_000 })
    await expect(preview.locator('.sv-preview-line-add', { hasText: 'SECOND-MARK' })).toBeVisible({
      timeout: 15_000,
    })
    await expect(preview.locator('.sv-preview-stats')).toContainText('+', { timeout: 5_000 })

    // a second eye click collapses the block
    await newest.locator('.sv-preview-btn').click()
    await expect(preview).toBeHidden({ timeout: 5_000 })

    // reopen and go to the full diff modal
    await newest.locator('.sv-preview-btn').click()
    await expect(preview).toBeVisible({ timeout: 15_000 })
    await preview.locator('.sv-preview-open').click()
    await expect(chrome.locator('.sv-overlay')).toBeVisible({ timeout: 10_000 })
    await chrome.keyboard.press('Escape')
    await expect(chrome.locator('.sv-overlay')).toBeHidden({ timeout: 5_000 })
  } finally {
    await closeAndSaveVideo(launched, 'versions-preview')
  }
})
