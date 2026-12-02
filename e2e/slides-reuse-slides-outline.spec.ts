import { test, expect, _electron as electron, type ElectronApplication } from '@playwright/test'
import { copyFile, mkdtemp, readFile, writeFile, rm } from 'node:fs/promises'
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
 * Insert > Slides From, as PowerPoint has it: Reuse Slides takes pages out of
 * another presentation, Outline makes slides from a text file. Both are one
 * step for Undo. File starts with New Presentation, Open and Open Recent.
 * Everything is driven through the application menu, so the window's width
 * (and what the ribbon folds away) does not matter.
 */

const FIXTURE = resolve('packages/pptx-engine/tests/fixtures/01_standard_business.pptx')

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

/** the file picker answers with this path */
const pickFile = (app: ElectronApplication, path: string): Promise<void> =>
  app.evaluate(({ dialog }, picked) => {
    dialog.showOpenDialog = (async () => ({ canceled: false, filePaths: [picked] })) as never
  }, path)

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

const menuLabels = (app: ElectronApplication, ...labels: string[]): Promise<string[]> =>
  app.evaluate(({ Menu }, path) => {
    let items = Menu.getApplicationMenu()?.items ?? []
    for (const label of path) items = items.find((e) => e.label === label)?.submenu?.items ?? []
    return items.map((entry) => entry.label || entry.type)
  }, labels)

async function slideTexts(pptx: string): Promise<string[]> {
  const zip = await JSZip.loadAsync(await readFile(pptx))
  const rels = await zip.file('ppt/_rels/presentation.xml.rels')!.async('string')
  const order = await zip.file('ppt/presentation.xml')!.async('string')
  const targets = new Map(
    [...rels.matchAll(/<Relationship\b[^>]*>/g)].map((m) => [
      /Id="([^"]+)"/.exec(m[0])![1]!,
      /Target="([^"]+)"/.exec(m[0])![1]!,
    ]),
  )
  const out: string[] = []
  for (const m of order.matchAll(/<p:sldId\b[^>]*r:id="([^"]+)"/g)) {
    const xml = await zip
      .file(`ppt/${targets.get(m[1]!)!.replace(/^\/ppt\//, '')}`)!
      .async('string')
    out.push(xml)
  }
  return out
}

const plain = (xml: string): string =>
  [...xml.matchAll(/<a:t>([^<]*)<\/a:t>/g)].map((m) => m[1]).join('|')

test('Reuse Slides lists another presentation in a pane; a click puts that page after the current slide', async () => {
  test.setTimeout(240_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-reuse-slides-'))
  const pptx = join(dir, 'deck.pptx')
  const source = join(dir, 'source.pptx')
  await copyFile(FIXTURE, pptx)
  await copyFile(FIXTURE, source)
  const app = await launch(dir, pptx)
  try {
    const page = await app.firstWindow()
    await expect(page.locator('.stage-wrap canvas').first()).toBeVisible({ timeout: 30_000 })
    const count = (): Promise<number> =>
      page.evaluate(async () => (await window.slidesApi.getRenderSlides())?.length ?? 0)
    const before = await count()
    expect(before).toBeGreaterThan(3)

    await pickFile(app, source)
    expect(await clickMenu(app, 'Insert', 'Slides From', 'Reuse Slides…')).toBe(true)
    // the pages come up in a pane beside the slide; a click puts one in after the current slide
    const pane = page.locator('.reuse-pane')
    const thumbs = pane.locator('.reuse-thumb')
    await expect(thumbs).toHaveCount(before)
    await expect(page.locator('.modal')).toHaveCount(0)
    await thumbs.nth(3).click()
    await expect.poll(count).toBe(before + 1)
    await thumbs.nth(1).click()
    await expect.poll(count).toBe(before + 2)
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-reuse-slides.png' })
    await expect(pane).toBeVisible()

    await page.evaluate(() => window.slidesApi.save())
    const saved = await slideTexts(pptx)
    expect(saved).toHaveLength(before + 2)
    // each after the one before it, right after the first slide
    expect(plain(saved[1]!)).toBe(plain(saved[5]!))
    expect(plain(saved[2]!)).toBe(plain(saved[3]!))
    expect(plain(saved[1]!)).not.toBe(plain(saved[2]!))

    // each click is its own step for Undo; the pane closes from its header
    expect(await clickMenu(app, 'Edit', 'Undo')).toBe(true)
    await expect.poll(count).toBe(before + 1)
    await pane.getByRole('button', { name: 'Close Reuse Slides' }).click()
    await expect(pane).toHaveCount(0)
    expect(await clickMenu(app, 'Edit', 'Undo')).toBe(true)
    await expect.poll(count).toBe(before)
    await page.evaluate(() => window.slidesApi.save())
  } finally {
    app.process().kill('SIGKILL')
    await rm(dir, { recursive: true, force: true }).catch(() => {})
  }
})

test('Slides From Outline makes a slide per top-level line, with the lines under it as body levels', async () => {
  test.setTimeout(240_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-outline-'))
  const pptx = join(dir, 'deck.pptx')
  const outline = join(dir, 'outline.txt')
  await copyFile(FIXTURE, pptx)
  await writeFile(outline, 'Plan\n\tGoals\n\t\tRevenue\nBudget\n\tHiring\n')
  const app = await launch(dir, pptx)
  try {
    const page = await app.firstWindow()
    await expect(page.locator('.stage-wrap canvas').first()).toBeVisible({ timeout: 30_000 })
    const count = (): Promise<number> =>
      page.evaluate(async () => (await window.slidesApi.getRenderSlides())?.length ?? 0)
    const before = await count()

    await pickFile(app, outline)
    expect(await clickMenu(app, 'Insert', 'Slides From', 'Outline…')).toBe(true)
    await expect.poll(count).toBe(before + 2)

    await page.evaluate(() => window.slidesApi.save())
    const saved = await slideTexts(pptx)
    expect(plain(saved[1]!)).toBe('Plan|Goals|Revenue')
    expect(plain(saved[2]!)).toBe('Budget|Hiring')
    expect(saved[1]).toMatch(/<a:pPr\b[^>]*lvl="1"/)

    expect(await clickMenu(app, 'Edit', 'Undo')).toBe(true)
    await expect.poll(count).toBe(before)
    await page.evaluate(() => window.slidesApi.save())
  } finally {
    app.process().kill('SIGKILL')
    await rm(dir, { recursive: true, force: true }).catch(() => {})
  }
})

test('File starts with New Presentation, New from Template, Open and Open Recent, which lists the deck just opened', async () => {
  test.setTimeout(240_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-file-menu-'))
  const pptx = join(dir, 'deck.pptx')
  await copyFile(FIXTURE, pptx)
  const app = await launch(dir, pptx)
  try {
    const page = await app.firstWindow()
    await expect(page.locator('.stage-wrap canvas').first()).toBeVisible({ timeout: 30_000 })
    expect((await menuLabels(app, 'File')).slice(0, 4)).toEqual([
      'New Presentation',
      'New from Template…',
      'Open…',
      'Open Recent',
    ])
    await expect.poll(() => menuLabels(app, 'File', 'Open Recent')).toContain('deck.pptx')
    expect(await menuLabels(app, 'Insert', 'Slides From')).toEqual(['Reuse Slides…', 'Outline…'])
  } finally {
    app.process().kill('SIGKILL')
    await rm(dir, { recursive: true, force: true }).catch(() => {})
  }
})
