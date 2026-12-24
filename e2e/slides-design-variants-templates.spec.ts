import { test, expect, _electron as electron, type ElectronApplication } from '@playwright/test'
import { copyFile, mkdtemp, readFile, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { createRequire } from 'node:module'
import JSZip from 'jszip'
import type { SlidesApi } from '../apps/slides/src/shared/ipc'
import { holdEvaluations } from './helpers'

declare global {
  interface Window {
    slidesApi: SlidesApi
  }
}

/**
 * Design > Variants and Format > Theme Colors… swap the theme's colour scheme
 * and nothing else; File > Save as Template… and New from Template… write and
 * open a .potx. The dialogs are reached through the application menu, and the
 * ribbon group through its folded form when the window is narrow, so the
 * window's width does not matter.
 */

const FIXTURE = resolve('packages/pptx-engine/tests/fixtures/01_standard_business.pptx')
const TEMPLATE_TYPE =
  'application/vnd.openxmlformats-officedocument.presentationml.template.main+xml'
const PRESENTATION_TYPE =
  'application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml'

async function launch(dir: string, pptx: string): Promise<ElectronApplication> {
  const require = createRequire(resolve('apps/slides/package.json'))
  const { ELECTRON_RUN_AS_NODE: _node, ...env } = process.env
  const app = await electron.launch({
    executablePath: require('electron'),
    args: [
      ...(process.platform === 'linux' ? ['--no-sandbox', '--disable-gpu'] : []),
      resolve('apps/slides'),
      pptx,
    ],
    env: { ...env, GENOFFICE_USER_DATA: join(dir, 'user-data'), GENOFFICE_LANG: 'en' },
  })
  holdEvaluations(app)
  return app
}

const clickMenu = (app: ElectronApplication, ...labels: string[]): Promise<boolean> =>
  app.evaluate(({ Menu }, path) => {
    let items = Menu.getApplicationMenu()?.items ?? []
    let item: Electron.MenuItem | undefined
    for (const label of path) {
      item = items.find((entry) => entry.label === label)
      items = item?.submenu?.items ?? []
    }
    item?.click()
    return !!item
  }, labels)

const answerSave = (app: ElectronApplication, path: string): Promise<void> =>
  app.evaluate(({ dialog }, filePath) => {
    dialog.showSaveDialog = (async () => ({ canceled: false, filePath })) as never
  }, path)

const answerOpen = (app: ElectronApplication, path: string): Promise<void> =>
  app.evaluate(({ dialog }, picked) => {
    dialog.showOpenDialog = (async () => ({ canceled: false, filePaths: [picked] })) as never
  }, path)

async function parts(pptx: string): Promise<Map<string, string>> {
  const zip = await JSZip.loadAsync(await readFile(pptx))
  const out = new Map<string, string>()
  for (const name of Object.keys(zip.files)) {
    if (!zip.files[name]!.dir) out.set(name, await zip.file(name)!.async('base64'))
  }
  return out
}

const text = (b64: string): string => Buffer.from(b64, 'base64').toString('utf8')
const SCHEME = /<a:clrScheme\b[\s\S]*?<\/a:clrScheme>/
const isTheme = (name: string): boolean => /^ppt\/theme\/theme\d+\.xml$/.test(name)

for (const width of [1100, 1600])
  test(`a variant swaps the theme colours and nothing else, in one step that Undo takes back (${width} wide)`, async () => {
    test.setTimeout(240_000)
    const dir = await mkdtemp(join(tmpdir(), 'genoffice-variants-'))
    const pptx = join(dir, 'deck.pptx')
    await copyFile(FIXTURE, pptx)
    const before = await parts(pptx)
    const app = await launch(dir, pptx)
    try {
      const page = await app.firstWindow()
      await app.evaluate(({ BrowserWindow }, w) => {
        for (const win of BrowserWindow.getAllWindows()) win.setContentSize(w, 800)
      }, width)
      await expect(page.locator('.stage-wrap canvas').first()).toBeVisible({ timeout: 30_000 })
      const scheme = (): Promise<string> =>
        page.evaluate(async () => (await window.slidesApi.getThemeColors())?.colors.accent1 ?? '')
      expect(await scheme()).toBe('4F81BD')

      // Format > Theme Colors…: the deck wears an Office scheme, so Office's are the list
      expect(await clickMenu(app, 'Format', 'Theme Colors…')).toBe(true)
      const dialog = page.locator('.theme-colors-dlg')
      await expect(dialog).toBeVisible()
      await expect(dialog.locator(':focus')).toHaveCount(1)
      const rows = dialog.getByRole('radio')
      await expect(rows).toHaveCount(3)
      await expect(rows.nth(1)).toBeChecked()
      await page.screenshot({
        path: `e2e/artifacts/screenshots/slides-theme-colors-dialog-${width}.png`,
      })
      await rows.nth(2).check()
      await dialog.getByRole('button', { name: 'OK' }).click()
      await expect(dialog).toHaveCount(0)
      await expect.poll(scheme).toBe('DDDDDD')

      await page.evaluate(() => window.slidesApi.save())
      const after = await parts(pptx)
      expect([...after.keys()].sort()).toEqual([...before.keys()].sort())
      for (const [name, bytes] of before) {
        if (!isTheme(name)) {
          expect(after.get(name) === bytes, name).toBe(true)
          continue
        }
        const was = text(bytes)
        const now = text(after.get(name)!)
        expect(now.replace(SCHEME, ''), name).toBe(was.replace(SCHEME, ''))
        expect(SCHEME.exec(now)![0]).toContain('<a:accent1><a:srgbClr val="DDDDDD"/></a:accent1>')
      }

      // the Design tab offers the same schemes as cards; the one in use is marked
      await page.locator('.ribbon-tab-scroller .ribbon-tab', { hasText: /^Design$/ }).click()
      // Variants is one big menu button; the cards live in its menu
      const variantsBtn = page.locator(
        '[data-ribbon-group="designVariants"] button.rb-big:not(.rb-group-fold)',
        {
          hasText: 'Variants',
        },
      )
      const cards = page.locator('.rb-drop .variant-card')
      await variantsBtn.click()
      await expect(cards).toHaveCount(3)
      await expect(page.locator('.variant-card.active')).toHaveAttribute('aria-label', 'Variant 3')
      await cards.first().click()
      // a pick closes the menu
      await expect(cards).toHaveCount(0)
      await expect.poll(scheme).toBe('4472C4')

      expect(await clickMenu(app, 'Edit', 'Undo')).toBe(true)
      await expect.poll(scheme).toBe('DDDDDD')
      expect(await clickMenu(app, 'Edit', 'Undo')).toBe(true)
      await expect.poll(scheme).toBe('4F81BD')
      await page.evaluate(() => window.slidesApi.save())
    } finally {
      app.process().kill('SIGKILL')
      await rm(dir, { recursive: true, force: true }).catch(() => {})
    }
  })

test('a deck saved as a template opens as a new untitled presentation', async () => {
  test.setTimeout(240_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-template-'))
  const pptx = join(dir, 'deck.pptx')
  const potx = join(dir, 'brand.potx')
  const fresh = join(dir, 'from-template.pptx')
  await copyFile(FIXTURE, pptx)
  const before = await parts(pptx)
  const app = await launch(dir, pptx)
  try {
    const page = await app.firstWindow()
    await expect(page.locator('.stage-wrap canvas').first()).toBeVisible({ timeout: 30_000 })
    const count = (): Promise<number> =>
      page.evaluate(async () => (await window.slidesApi.getRenderSlides())?.length ?? 0)
    const slides = await count()

    await answerSave(app, potx)
    expect(await clickMenu(app, 'File', 'Save as Template…')).toBe(true)
    await expect
      .poll(() =>
        parts(potx).then(
          (p) => p.size,
          () => 0,
        ),
      )
      .toBe(before.size)
    const template = await parts(potx)
    expect(text(template.get('[Content_Types].xml')!)).toBe(
      text(before.get('[Content_Types].xml')!).replace(PRESENTATION_TYPE, TEMPLATE_TYPE),
    )
    // the deck itself is still the presentation it was
    await page.evaluate(() => window.slidesApi.save())
    expect(text((await parts(pptx)).get('[Content_Types].xml')!)).toContain(PRESENTATION_TYPE)

    await page.evaluate(() => window.slidesApi.deleteSlide(0))
    await expect.poll(count).toBe(slides - 1)
    await page.evaluate(() => window.slidesApi.save())

    // the template is outside the templates folder: the gallery's Choose a File… reaches it
    await answerOpen(app, potx)
    expect(await clickMenu(app, 'File', 'New from Template…')).toBe(true)
    await page.locator('.template-gallery-dlg .template-browse').click()
    await expect.poll(count).toBe(slides)
    await expect(page.locator('.template-gallery-dlg')).toHaveCount(0)

    // what it saves is a presentation; the template on disk stays one
    await answerSave(app, fresh)
    expect(await clickMenu(app, 'File', 'Save As…')).toBe(true)
    await expect
      .poll(() =>
        parts(fresh).then(
          (p) => p.size,
          () => 0,
        ),
      )
      .toBe(before.size)
    expect(text((await parts(fresh)).get('[Content_Types].xml')!)).toBe(
      text(before.get('[Content_Types].xml')!),
    )
    expect(text((await parts(potx)).get('[Content_Types].xml')!)).toContain(TEMPLATE_TYPE)
  } finally {
    app.process().kill('SIGKILL')
    await rm(dir, { recursive: true, force: true }).catch(() => {})
  }
})
