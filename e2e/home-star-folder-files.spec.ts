/**
 * genspark-ai/genoffice#3167: "Star all files in this folder" on a Home
 * folder's menu stars the documents in it (not its subfolders'), so Home's
 * Ask AI can answer from the whole folder without starring files one by one.
 */
import { test, expect } from '@playwright/test'
import { mkdirSync, mkdtempSync, realpathSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { launchShell, closeAndSaveVideo } from './helpers'

test('a folder menu stars every document in that folder', async () => {
  const root = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-star-folder-')))
  const clients = join(root, 'Clients')
  mkdirSync(join(clients, 'Archive'), { recursive: true })
  writeFileSync(join(clients, 'brief.md'), '# Brief\n')
  writeFileSync(join(clients, 'notes.md'), '# Notes\n')
  writeFileSync(join(clients, 'Archive', 'old.md'), '# Old\n')
  writeFileSync(join(root, 'elsewhere.md'), '# Elsewhere\n')
  const launched = await launchShell({
    onboardingSeen: true,
    settings: { defaultSaveDir: root },
    videoDir: 'home-star-folder-files',
  })
  const { page } = launched
  try {
    const starred = () =>
      page.evaluate(async () =>
        (await window.aiOffice.starred()).entries.map((e) => e.path.split(/[\\/]/).pop()).sort(),
      )
    expect(await starred()).toEqual([])

    const row = page.locator('.folder-panel .tree .tree-row', {
      has: page.locator('.tree-name', { hasText: 'Clients' }),
    })
    await expect(row).toBeVisible()
    const more = row.locator('.folder-more-btn')
    await more.hover()
    await more.click()
    const item = page.locator('.folder-menu [role="menuitem"]', {
      hasText: 'Star all files in this folder',
    })
    await expect(item).toBeVisible()
    await item.click()
    await expect(page.locator('.folder-menu')).toHaveCount(0)

    // the folder's own documents, not its subfolder's, nor the root's
    await expect.poll(starred).toEqual(['brief.md', 'notes.md'])

    // again: nothing new, nothing doubled
    await more.hover()
    await more.click()
    await item.click()
    await expect.poll(starred).toEqual(['brief.md', 'notes.md'])
  } finally {
    await closeAndSaveVideo(launched, 'home-star-folder-files')
    rmSync(root, { recursive: true, force: true })
  }
})
