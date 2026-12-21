/**
 * User Markdown themes (genspark-ai/genoffice#3170): CSS files in
 * <userData>/markdown-themes/ are listed in the theme menu, apply when picked,
 * update when the file is saved, survive a reload, and fall back to the
 * default paper when the file is removed.
 */
import { test, expect, type Page } from '@playwright/test'
import { createServer } from 'node:http'
import { mkdir, mkdtemp, rm, unlink, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

const VIDEO_DIR = 'markdown-user-themes'

const theme = (heading: string) =>
  [
    '/* name: Legal brief */',
    // the paper through its documented variables only
    `.doc-page { --surface: rgb(253, 246, 227); --md-paper-light: rgb(253, 246, 227); }`,
    `.doc-editor h1 { color: ${heading}; }`,
    '.doc-page { --text: rgb(10, 20, 30); --brief-line: rgb(40, 50, 60); }',
    // a shorthand that uses var(), with a later longhand overriding part of it
    '.doc-editor h1 { border: 2px solid var(--brief-line); border-left: 0; }',
    // `&` is the canvas around the page, and applies only while the theme is picked
    '& { --brief-probe: on; }',
  ].join('\n')

const looks = (page: Page) =>
  page.evaluate(() => ({
    attr: document.documentElement.getAttribute('data-markdown-theme'),
    paper: getComputedStyle(document.querySelector('.doc-page')!).backgroundColor,
    heading: getComputedStyle(document.querySelector('.doc-editor h1')!).color,
    text: getComputedStyle(document.querySelector('.doc-editor p')!).color,
    border: ['border-top-width', 'border-top-color', 'border-left-width']
      .map((name) =>
        getComputedStyle(document.querySelector('.doc-editor h1')!).getPropertyValue(name),
      )
      .join(' '),
    probe: getComputedStyle(document.querySelector('.editor-scroll')!)
      .getPropertyValue('--brief-probe')
      .trim(),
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
    await page.locator('.md-theme-wrap > .rb-big').first().click()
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
        text: 'rgb(10, 20, 30)',
        border: '2px rgb(40, 50, 60) 0px',
        probe: 'on',
      })
    await page.screenshot({ path: test.info().outputPath('picked.png') })

    // an explicit Light document page sets the paper variables on
    // html[data-doc-theme='light'] .doc-page; the theme's still win
    await page.evaluate(() => document.documentElement.setAttribute('data-doc-theme', 'light'))
    await expect
      .poll(() => looks(page))
      .toMatchObject({ paper: 'rgb(253, 246, 227)', text: 'rgb(10, 20, 30)' })
    await page.evaluate(() => document.documentElement.removeAttribute('data-doc-theme'))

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
    await page.locator('.md-theme-wrap > .rb-big').first().click()
    await expect(menu.locator('.md-theme-section')).toHaveCount(0)
    await expect(menu.locator('.md-theme-item')).toHaveCount(7)
  } finally {
    await closeAndSaveVideo(launched, VIDEO_DIR)
    await rm(dir, { recursive: true, force: true })
    await rm(userDataDir, { recursive: true, force: true })
  }
})

test('a theme cannot reach the app chrome, escape its scope or make requests', async () => {
  test.setTimeout(240_000)
  let requests = 0
  const server = createServer((_, res) => {
    requests += 1
    res.end('')
  })
  await new Promise<void>((done) => server.listen(0, '127.0.0.1', done))
  const port = (server.address() as { port: number }).port
  const remote = (path: string) =>
    `md-remote:///${encodeURIComponent(`http://127.0.0.1:${port}/${path}`)}`

  const dir = await mkdtemp(join(tmpdir(), 'genoffice-md-themes-'))
  const userDataDir = await mkdtemp(join(tmpdir(), 'genoffice-md-themes-user-'))
  const themesDir = join(userDataDir, 'markdown-themes')
  await mkdir(themesDir)
  await writeFile(
    join(themesDir, 'hostile.css'),
    [
      '/* name: Hostile */',
      `@import url("http://127.0.0.1:${port}/import.css");`,
      `@font-face { font-family: HostileFace; src: local('Helvetica'), url("http://127.0.0.1:${port}/f.woff2"); }`,
      '.ribbon, .status-bar, .md-theme-wrap { display: none !important; }',
      // a nested rule that places `&` itself, an escaped bracket ahead of a comma, a string keyframes name
      'p { :root:has(&) .ribbon { visibility: hidden !important; } }',
      '.a\\(, .status-bar { visibility: hidden !important; }',
      `@keyframes "x { } .ribbon { background-image: url(http://127.0.0.1:${port}/k.png); visibility: hidden } @keyframes y" { from { opacity: 1 } }`,
      // a stray brace: the rules after it must stay scoped
      '.doc-page { color: rgb(1, 2, 3); } }',
      'html body .ribbon { visibility: hidden !important; }',
      '& ~ .status-bar, :root + * { display: none !important; }',
      `.doc-page { background-image: url("${remote('bg.png')}"); }`,
      `a[href*="example"] { background-image: url("${remote('leak')}"); }`,
      '.doc-editor h1 { background-image: url(file:///etc/hosts); }',
      // a URL function spelled with an escape in a custom property, and one in a var() fallback
      `a[href*="example"] { --leak: \\75rl(${remote('escaped')}); background-image: var(--leak); }`,
      `a[href*="example"] { --set: \\69mage-set("${remote('set')}" 1x); background: var(--set); }`,
      `.doc-editor h1 { background: var(--none, url("${remote('fallback')}")); }`,
      // a property name that would close the rule if written unescaped
      '.doc-page { --\\7d\\7d: {} .ribbon { visibility: hidden !important } }',
      '.doc-editor p { background-image: url("data:image/gif;base64,R0lGODlhAQABAAAAACw="); }',
    ].join('\n'),
  )
  const docPath = join(dir, 'hostile.md')
  await writeFile(docPath, '# Title\n\nSee [the site](https://example.com).\n')
  const launched = await launchShell({
    onboardingSeen: true,
    openFile: docPath,
    userDataDir,
    videoDir: VIDEO_DIR,
  })
  try {
    const page = await waitForPageWithUrl(launched.app, '://markdown/')
    await page.locator('.ProseMirror').first().waitFor({ timeout: 45_000 })
    await page.locator('.md-theme-wrap > .rb-big').first().click()
    await page.locator('.md-theme-menu .md-theme-item', { hasText: 'Hostile' }).click()
    await expect
      .poll(() => page.evaluate(() => document.documentElement.getAttribute('data-markdown-theme')))
      .toBe('user:hostile.css')
    // the document rules apply, including those after the stray brace
    await expect
      .poll(() => page.evaluate(() => getComputedStyle(document.querySelector('.doc-page')!).color))
      .toBe('rgb(1, 2, 3)')

    const state = await page.evaluate(() => {
      const shown = (selector: string) => {
        const el = document.querySelector(selector)
        if (!el) return 'missing'
        const style = getComputedStyle(el)
        return style.display !== 'none' && style.visibility !== 'hidden'
      }
      const css = document.getElementById('md-user-theme')?.textContent ?? ''
      return {
        ribbon: shown('.ribbon'),
        statusBar: shown('.status-bar'),
        themeButton: shown('.md-theme-wrap'),
        pageImage: getComputedStyle(document.querySelector('.doc-page')!).backgroundImage,
        linkImage: getComputedStyle(document.querySelector('.doc-editor a')!).backgroundImage,
        headingImage: getComputedStyle(document.querySelector('.doc-editor h1')!).backgroundImage,
        paragraphImage: getComputedStyle(document.querySelector('.doc-editor p')!).backgroundImage,
        forbidden: /md-remote|file:|@import|127\.0\.0\.1/.test(css),
        fontFace: /@font-face \{[^}]*src: local\("?'?Helvetica/.test(css),
      }
    })
    expect(state).toMatchObject({
      ribbon: true,
      statusBar: true,
      themeButton: true,
      pageImage: 'none',
      linkImage: 'none',
      headingImage: 'none',
      forbidden: false,
      fontFace: true,
    })
    expect(state.paragraphImage).toContain('data:image/gif')
    await page.waitForTimeout(1_500)
    expect(requests).toBe(0)
    await page.screenshot({ path: test.info().outputPath('hostile.png') })
  } finally {
    await closeAndSaveVideo(launched, VIDEO_DIR)
    server.close()
    await rm(dir, { recursive: true, force: true })
    await rm(userDataDir, { recursive: true, force: true })
  }
})
