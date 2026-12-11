/**
 * User Markdown themes (genspark-ai/genoffice#3170): CSS files in
 * <userData>/markdown-themes/ are listed in the theme menu, apply when picked,
 * update when the file is saved, survive a reload, and fall back to the
 * default paper when the file is removed.
 */
import { test, expect, type Page } from '@playwright/test'
import { mkdir, mkdtemp, rm, unlink, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

const VIDEO_DIR = 'markdown-user-themes'

const theme = (heading: string) =>
  [
    '/* name: Legal brief */',
    `.doc-page { --md-paper-light: rgb(253, 246, 227); background: rgb(253, 246, 227); }`,
    `.doc-editor h1 { color: ${heading}; }`,
    // a rule aimed at the app chrome stays inside the theme's scope only while it is picked
    '& { --brief-probe: on; }',
  ].join('\n')

const looks = (page: Page) =>
  page.evaluate(() => ({
    attr: document.documentElement.getAttribute('data-markdown-theme'),
    paper: getComputedStyle(document.querySelector('.doc-page')!).backgroundColor,
    heading: getComputedStyle(document.querySelector('.doc-editor h1')!).color,
    probe: getComputedStyle(document.documentElement).getPropertyValue('--brief-probe').trim(),
  }))

test('a CSS file in the themes folder is a theme: listed, applied, live, persisted', async () => {
  test.setTimeout(240_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-md-themes-'))
  const userDataDir = await mkdtemp(join(tmpdir(), 'genoffice-md-themes-user-'))
  const themesDir = join(userDataDir, 'markdown-themes')
  await mkdir(themesDir)
  const themeFile = join(themesDir, 'brief.css')
  await writeFile(themeFile, theme('rgb(200, 0, 0)'))
  const docPath = join(dir, 'brief.md')
  await writeFile(docPath, '# Statement of facts\n\nThe parties agree to the following.\n')
  const launched = await launchShell({
    onboardingSeen: true,
    openFile: docPath,
    userDataDir,
    videoDir: VIDEO_DIR,
  })
  try {
    const page = await waitForPageWithUrl(launched.app, '://markdown/')
    await page.locator('.ProseMirror').first().waitFor({ timeout: 45_000 })
    const before = await looks(page)

    // the menu lists it after the built-in themes, with the folder item last
    await page.locator('.md-theme-wrap > .rb-btn').first().click()
    const menu = page.locator('.md-theme-menu')
    await expect(menu.locator('.md-theme-section')).toHaveText('Your themes')
    await expect(menu.locator('.md-theme-item')).toHaveCount(8)
    await expect(menu.locator('.md-theme-item').last()).toHaveText('Legal brief')
    await expect(menu.locator('.md-theme-action')).toHaveText('Open themes folder…')
    await page.screenshot({ path: test.info().outputPath('menu.png') })

    await menu.locator('.md-theme-item', { hasText: 'Legal brief' }).click()
    await expect
      .poll(() => looks(page))
      .toEqual({
        attr: 'user:brief.css',
        paper: 'rgb(253, 246, 227)',
        heading: 'rgb(200, 0, 0)',
        probe: 'on',
      })
    await page.screenshot({ path: test.info().outputPath('picked.png') })

    // saving the file shows at once
    await writeFile(themeFile, theme('rgb(0, 90, 160)'))
    await expect
      .poll(() => looks(page).then((l) => l.heading), { timeout: 10_000 })
      .toBe('rgb(0, 90, 160)')

    // the pick is saved: a reload comes back with it
    await page.reload()
    await page.locator('.ProseMirror').first().waitFor({ timeout: 45_000 })
    await expect
      .poll(() => looks(page))
      .toMatchObject({ attr: 'user:brief.css', heading: 'rgb(0, 90, 160)' })

    // the file is removed: back to the default paper, nothing of the theme left
    await unlink(themeFile)
    await expect.poll(() => looks(page), { timeout: 10_000 }).toEqual(before)
    await page.locator('.md-theme-wrap > .rb-btn').first().click()
    await expect(menu.locator('.md-theme-section')).toHaveCount(0)
    await expect(menu.locator('.md-theme-item')).toHaveCount(7)
  } finally {
    await closeAndSaveVideo(launched, VIDEO_DIR)
    await rm(dir, { recursive: true, force: true })
    await rm(userDataDir, { recursive: true, force: true })
  }
})
