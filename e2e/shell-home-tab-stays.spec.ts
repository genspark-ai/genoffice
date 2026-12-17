/**
 * genspark-ai/genoffice#2990: with "Stay on Home when opening a document" on,
 * a document opened from Home is added as a tab in the background (dormant,
 * loaded when first shown) while Home stays on screen; and however many tabs
 * are open, the Home tab never scrolls out of the strip.
 */
import { test, expect, type Page } from '@playwright/test'
import { mkdtemp, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

const VIDEO_DIR = 'shell-home-tab-stays'

const openFromHome = (page: Page, path: string) =>
  page.evaluate((p) => window.aiOffice.openPath(p), path)

/** is the Home tab fully inside the visible part of the strip? */
const homeInView = (page: Page) =>
  page.evaluate(() => {
    const strip = document.querySelector('.tab-strip')!.getBoundingClientRect()
    const home = document.querySelector('.tab-item.tab-home')!.getBoundingClientRect()
    return home.left >= strip.left - 1 && home.right <= strip.right + 1
  })

test('opening from Home stays on Home, and the Home tab never scrolls away', async () => {
  test.setTimeout(240_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-home-stays-'))
  const notes = Array.from({ length: 14 }, (_, i) => join(dir, `note-${i + 1}.md`))
  for (const [i, path] of notes.entries()) await writeFile(path, `# Note ${i + 1}\n`)
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: VIDEO_DIR,
    settings: { stayOnHomeWhenOpening: true },
  })
  try {
    const { app, page } = launched
    const homeTab = page.locator('.tab-item.tab-home')
    await expect(homeTab).toHaveClass(/\bactive\b/)

    // opened from Home: a tab appears, dormant, and Home stays on screen
    await openFromHome(page, notes[0]!)
    const first = page.locator('.tab-item', { hasText: 'note-1.md' })
    await expect(first).toBeVisible()
    await expect(first).toHaveClass(/\btab-dormant\b/)
    await expect(homeTab).toHaveClass(/\bactive\b/)
    // nothing was loaded for it yet
    expect(app.windows().some((w) => w.url().includes('://markdown/'))).toBe(false)

    // opening it again leaves Home on screen and adds no second tab
    await openFromHome(page, notes[0]!)
    await expect(page.locator('.tab-item', { hasText: 'note-1.md' })).toHaveCount(1)
    await expect(homeTab).toHaveClass(/\bactive\b/)

    // clicking the tab loads the document
    await first.click()
    await expect(first).toHaveClass(/\bactive\b/)
    const editor = await waitForPageWithUrl(app, '://markdown/')
    await expect(editor.locator('.ProseMirror h1')).toHaveText('Note 1', { timeout: 30_000 })

    // fill the strip: from Home, then switch to the last tab so the strip scrolls to its end
    await homeTab.click()
    for (const path of notes.slice(1)) await openFromHome(page, path)
    await expect(page.locator('.tab-item:not(.tab-home)')).toHaveCount(notes.length)
    const overflowing = await page.evaluate(() => {
      const strip = document.querySelector('.tab-strip') as HTMLElement
      return strip.scrollWidth > strip.clientWidth
    })
    expect(overflowing).toBe(true)
    await page.evaluate(() => {
      const strip = document.querySelector('.tab-strip') as HTMLElement
      strip.scrollLeft = strip.scrollWidth
    })
    await expect.poll(() => homeInView(page)).toBe(true)
    // the active tab scrolled into view sits clear of Home, not under it
    const last = page.locator('.tab-item', { hasText: `note-${notes.length}.md` })
    await last.click()
    await expect(last).toHaveClass(/\bactive\b/)
    const clear = await page.evaluate(() => {
      const home = document.querySelector('.tab-item.tab-home')!.getBoundingClientRect()
      const active = document.querySelector('.tab-item.active')!.getBoundingClientRect()
      return active.left >= home.right - 1
    })
    expect(clear).toBe(true)
    await expect.poll(() => homeInView(page)).toBe(true)
    await page.screenshot({ path: test.info().outputPath('strip.png') })
  } finally {
    await closeAndSaveVideo(launched, VIDEO_DIR)
    await rm(dir, { recursive: true, force: true })
  }
})

test('with the setting off, opening from Home still switches to the document', async () => {
  test.setTimeout(120_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-home-switch-'))
  const path = join(dir, 'plain.md')
  await writeFile(path, '# Plain\n')
  const launched = await launchShell({ onboardingSeen: true, videoDir: VIDEO_DIR })
  try {
    const { page } = launched
    await openFromHome(page, path)
    const tab = page.locator('.tab-item', { hasText: 'plain.md' })
    await expect(tab).toHaveClass(/\bactive\b/)
    await expect(page.locator('.tab-item.tab-home')).not.toHaveClass(/\bactive\b/)
  } finally {
    await closeAndSaveVideo(launched, VIDEO_DIR)
    await rm(dir, { recursive: true, force: true })
  }
})
