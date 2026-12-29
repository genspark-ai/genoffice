import { test, expect } from '@playwright/test'
import { mkdtemp, readFile, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { listVersions } from '@genoffice/doc-versioning'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

/**
 * The one versions drawer for a non-docs document (2026-12-24 unification):
 * the tab-strip clock, the global toggle, and the per-app ribbon entry all
 * open the same full-featured panel; it lists the git-backed versions, diffs
 * two of them with the full viewer, and persists the mirror toggle.
 */

test('shell versions panel lists and diffs versions of a non-docs document', async () => {
  test.setTimeout(240_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-versions-panel-'))
  const mdPath = join(dir, 'panel.md')
  await writeFile(mdPath, '# Panel\n\nfirst revision\n', 'utf8')

  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'shell-versions-panel',
    openFile: mdPath,
  })
  try {
    const { app } = launched
    const page = await waitForPageWithUrl(app, '://markdown/')
    await expect(page.locator('.doc-editor')).toBeVisible({ timeout: 30_000 })

    // two saves with DISTINCT content → two versions (a no-op save is
    // deduplicated away by design)
    await page.locator('.doc-editor').click()
    await page.keyboard.type(' revision-two', { delay: 10 })
    await page.keyboard.press('Control+s')
    await page.waitForTimeout(1500)
    await page.keyboard.type(' revision-three', { delay: 10 })
    await page.keyboard.press('Control+s')
    await page.waitForTimeout(1500)

    // open the panel the way a user does: the clock button on the tab strip
    // (the explicit entry point; the tab menu and the global toggle use the
    // same chrome IPC)
    let shellWin: import('@playwright/test').Page | null = null
    for (const w of launched.app.windows()) {
      const btn = w.locator('.tab-versions-btn')
      if ((await btn.count().catch(() => 0)) > 0) {
        await btn.first().click()
        shellWin = w
        break
      }
    }
    if (!shellWin) {
      throw new Error(
        `no tab-versions-btn; windows: ${launched.app
          .windows()
          .map((w) => w.url().slice(0, 60))
          .join(' | ')}`,
      )
    }

    // the drawer paints in the shell chrome, right of the document
    const drawer = shellWin.locator('.sv-drawer')
    await expect(drawer).toBeVisible({ timeout: 20_000 })
    await expect
      .poll(() => shellWin!.locator('.sv-node').count(), { timeout: 20_000 })
      .toBeGreaterThanOrEqual(2)

    // the drawer's count matches the store (no phantom/missing rows)
    const stored = await listVersions({ userDataDir: launched.userDataDir, docPath: mdPath })
    expect(stored.length).toBeGreaterThanOrEqual(2)
    await expect(shellWin.locator('.sv-drawer .sv-count')).toHaveText(String(stored.length))

    // pick two versions → diff modal inside the drawer (full viewer)
    await shellWin.locator('.sv-node').nth(0).click()
    await shellWin.locator('.sv-node').nth(1).click()
    await expect(shellWin.locator('.sv-modal')).toBeVisible({ timeout: 20_000 })
    await expect(shellWin.locator('.sv-modal .sv-hunk').first()).toBeVisible({ timeout: 20_000 })
    await expect(shellWin.locator('.sv-modal')).toContainText('revision-three', {
      timeout: 15_000,
    })
    await expect(shellWin.locator('.sv-modal .sv-diff-toolbar')).toBeVisible()
    await shellWin.locator('.sv-modal .sv-close-btn').click()
    await expect(shellWin.locator('.sv-modal')).toBeHidden({ timeout: 10_000 })
    await expect(shellWin.locator('.sv-drawer .sv-from-badge')).toHaveCount(0)

    // mirror toggle persists in the profile setting file
    const mirror = shellWin.locator('.sv-drawer .sv-mirror input')
    await expect(mirror).not.toBeChecked()
    await shellWin.locator('.sv-drawer .sv-mirror').click()
    await expect(mirror).toBeChecked()
    await expect
      .poll(async () => {
        const raw = await readFile(
          join(launched.userDataDir, 'external-git-mirror.json'),
          'utf8',
        ).catch(() => '')
        return raw.includes('true')
      })
      .toBe(true)

    // hide via the drawer close button, then show again via the global button
    await shellWin.locator('.sv-drawer .sv-close-btn').click()
    await expect(shellWin.locator('.sv-drawer')).toBeHidden({ timeout: 10_000 })
    const btn2 = shellWin.locator('.tab-versions-btn')
    await btn2.click()
    await expect(drawer).toBeVisible({ timeout: 20_000 })
    await expect(shellWin.locator('.sv-drawer .sv-mirror input')).toBeChecked()

    // per-app ribbon entry (markdown QA row): close, then open via the ribbon;
    // the entry pins this document in the drawer
    await shellWin.locator('.sv-drawer .sv-close-btn').click()
    await expect(drawer).toBeHidden({ timeout: 10_000 })
    await page.locator('.qa-versions').click()
    await expect(drawer).toBeVisible({ timeout: 20_000 })
    await expect(drawer.locator('.sv-path')).toContainText('panel.md')
  } finally {
    await closeAndSaveVideo(launched, 'shell-versions-panel')
  }
})
