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
 * Leftovers of the PowerPoint alignment: the Notes & Handouts tab of Header
 * and Footer, date fields that show today, RTF outlines, a Fit that gives the
 * same zoom every time, Effects in the format pane for a multiple selection,
 * and moving between the masters where there is no menu bar. Commands are
 * started from the application menu, so the window's width does not matter.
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

const part = async (pptx: string, path: string): Promise<string> =>
  (await (await JSZip.loadAsync(await readFile(pptx))).file(path)?.async('string')) ?? ''

async function open(
  name: string,
): Promise<{ app: ElectronApplication; dir: string; pptx: string }> {
  const dir = await mkdtemp(join(tmpdir(), `genoffice-${name}-`))
  const pptx = join(dir, 'deck.pptx')
  await copyFile(FIXTURE, pptx)
  return { app: await launch(dir, pptx), dir, pptx }
}

async function close(app: ElectronApplication, dir: string): Promise<void> {
  app.process().kill('SIGKILL')
  await rm(dir, { recursive: true, force: true }).catch(() => {})
}

test('Header and Footer has a Notes & Handouts tab; an inserted date shows today', async () => {
  test.setTimeout(240_000)
  const { app, dir, pptx } = await open('hf-notes')
  try {
    const page = await app.firstWindow()
    await expect(page.locator('.stage-wrap canvas').first()).toBeVisible({ timeout: 30_000 })

    expect(await clickMenu(app, 'Insert', 'Header and Footer…')).toBe(true)
    const dialog = page.locator('.modal')
    await expect(dialog.getByRole('tab')).toHaveText(['Slide', 'Notes & Handouts'])
    await dialog.getByRole('tab', { name: 'Notes & Handouts' }).click()
    await dialog.getByRole('checkbox', { name: 'Header' }).check()
    await dialog.getByRole('textbox', { name: 'Header' }).fill('Draft copy')
    await dialog.getByRole('checkbox', { name: 'Page Number' }).check()
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-hf-notes-handouts.png' })
    await dialog.getByRole('button', { name: 'Apply to All' }).click()
    await expect(dialog).toHaveCount(0)

    const corners = (): Promise<Record<string, string>> =>
      page.evaluate(async () => {
        const [texts] = await window.slidesApi.notesPageTexts([0])
        return Object.fromEntries((texts ?? []).map((t) => [t.type, t.text]))
      })
    await expect.poll(corners).toMatchObject({ hdr: 'Draft copy', sldNum: '1' })
    const handout = await page.evaluate(() => window.slidesApi.handoutPageTexts(2))
    expect(handout?.pages.map((texts) => texts.find((t) => t.type === 'hdr')?.text)).toEqual([
      'Draft copy',
      'Draft copy',
    ])
    expect(handout?.pages[1]?.find((t) => t.type === 'sldNum')?.text).toBe('2')

    await page.evaluate(() => window.slidesApi.save())
    const handoutMaster = await part(pptx, 'ppt/handoutMasters/handoutMaster1.xml')
    expect(handoutMaster).toContain('<a:t>Draft copy</a:t>')
    expect(handoutMaster).toMatch(/<p:hf\b/)
    const notesMaster = await part(pptx, 'ppt/notesMasters/notesMaster1.xml')
    expect(notesMaster).toContain('<a:t>Draft copy</a:t>')
    expect(notesMaster).toMatch(/<p:hf\b/)

    // reopened, the tab shows what was applied
    expect(await clickMenu(app, 'Insert', 'Header and Footer…')).toBe(true)
    await dialog.getByRole('tab', { name: 'Notes & Handouts' }).click()
    await expect(dialog.getByRole('textbox', { name: 'Header' })).toHaveValue('Draft copy')
    await dialog.getByRole('button', { name: 'Cancel' }).click()

    // a date field shows the day it is looked at, in PowerPoint's first format
    const before = await page.evaluate(
      async () => (await window.slidesApi.getRenderSlides())?.[0]?.nodes.length ?? 0,
    )
    expect(await clickMenu(app, 'Insert', 'Date and Time')).toBe(true)
    const shown = (): Promise<string[]> =>
      page.evaluate(async () => {
        const nodes = (await window.slidesApi.getRenderSlides())?.[0]?.nodes ?? []
        return nodes.map((node) =>
          ('text' in node ? (node.text?.lines ?? []) : [])
            .map((line) => line.runs.map((run) => run.text).join(''))
            .join('\n'),
        )
      })
    const today = await page.evaluate(() => {
      const d = new Date()
      return `${d.getMonth() + 1}/${d.getDate()}/${d.getFullYear()}`
    })
    await expect.poll(async () => (await shown()).length).toBe(before + 1)
    await expect.poll(shown).toContain(today)
    await page.keyboard.press('Escape')
    await page.evaluate(() => window.slidesApi.save())
  } finally {
    await close(app, dir)
  }
})

test('Slides From Outline reads an RTF file by its heading styles', async () => {
  test.setTimeout(240_000)
  const { app, dir, pptx } = await open('outline-rtf')
  try {
    const page = await app.firstWindow()
    await expect(page.locator('.stage-wrap canvas').first()).toBeVisible({ timeout: 30_000 })
    const outline = join(dir, 'outline.rtf')
    await writeFile(
      outline,
      [
        '{\\rtf1\\ansi\\ansicpg1252{\\fonttbl{\\f0 Arial;}}',
        '{\\stylesheet{\\s0 Normal;}{\\s1 heading 1;}{\\s2 heading 2;}}',
        '\\pard\\s1 Plan\\par',
        '\\pard\\s2 Goals\\par',
        '\\pard Revenue\\par',
        '\\pard\\s1 Budget\\par',
        '\\pard\\s2 Hiring\\par}',
      ].join('\n'),
    )
    const count = (): Promise<number> =>
      page.evaluate(async () => (await window.slidesApi.getRenderSlides())?.length ?? 0)
    const before = await count()
    await pickFile(app, outline)
    expect(await clickMenu(app, 'Insert', 'Slides From', 'Outline…')).toBe(true)
    await expect.poll(count).toBe(before + 2)

    await page.evaluate(() => window.slidesApi.save())
    const texts = async (n: number): Promise<string> =>
      [...(await part(pptx, `ppt/slides/slide${n}.xml`)).matchAll(/<a:t>([^<]*)<\/a:t>/g)]
        .map((m) => m[1])
        .join('|')
    const all = await Promise.all(
      Array.from({ length: before + 2 }, (_, i) => texts(i + 1).catch(() => '')),
    )
    expect(all).toContain('Plan|Goals|Revenue')
    expect(all).toContain('Budget|Hiring')
  } finally {
    await close(app, dir)
  }
})

test('Fit gives the same zoom every time; the format pane shows Effects for a multiple selection', async () => {
  test.setTimeout(240_000)
  const { app, dir } = await open('fit-effects')
  try {
    const page = await app.firstWindow()
    await expect(page.locator('.stage-wrap canvas').first()).toBeVisible({ timeout: 30_000 })
    const value = page.locator('.zoom-value')
    const dialog = page.locator('.view-zoom-dlg')
    const zoomTo = async (name: string): Promise<void> => {
      expect(await clickMenu(app, 'View', 'Zoom', 'Zoom…')).toBe(true)
      await expect(dialog).toBeVisible()
      await expect(dialog.locator(':focus')).toHaveCount(1)
      await dialog.getByRole('radio', { name }).check()
      await dialog.getByRole('button', { name: 'OK' }).click()
      await expect(dialog).toHaveCount(0)
    }
    const settled = async (): Promise<string> => {
      let text = ''
      await expect
        .poll(async () => {
          const before = text
          text = (await value.textContent()) ?? ''
          return text !== '' && text === before
        })
        .toBe(true)
      return text
    }
    const opened = await settled()
    for (const percent of ['200%', '400%']) {
      await zoomTo(percent)
      await expect(value).toHaveText(percent)
      await zoomTo('Fit')
      await expect(value).not.toHaveText(percent)
      expect(await settled()).toBe(opened)
    }

    // every object of the slide picked: the pane has Effects and nothing else
    const wrap = (await page.locator('.stage-wrap').boundingBox())!
    await page.mouse.click(wrap.x + 6, wrap.y + 6)
    await page.keyboard.press('ControlOrMeta+A')
    expect(await clickMenu(app, 'Format', 'Format Object…')).toBe(true)
    const pane = page.locator('.format-pane')
    await expect(pane).toBeVisible()
    await expect(pane.locator('.fp-subtabs')).toHaveCount(0)
    await expect(pane.locator('.fp-sec', { hasText: 'Shadow' })).toBeVisible()
    await page.screenshot({
      path: 'e2e/artifacts/screenshots/slides-format-pane-multi-effects.png',
    })
    await page.evaluate(() => window.slidesApi.save())
  } finally {
    await close(app, dir)
  }
})

test('without a menu bar the master bar moves between the three masters', async () => {
  test.skip(process.platform === 'darwin', 'macOS switches masters from the menu bar')
  test.setTimeout(240_000)
  const { app, dir } = await open('master-switch')
  try {
    const page = await app.firstWindow()
    await expect(page.locator('.stage-wrap canvas').first()).toBeVisible({ timeout: 30_000 })
    expect(await clickMenu(app, 'View', 'Master', 'Slide Master')).toBe(true)
    const view = page.locator('.master-view')
    const title = view.locator('.master-bar-title')
    await expect(title).toHaveText('Slide Master')
    await title.click()
    await expect(view.getByRole('menuitemradio')).toHaveText([
      'Slide Master',
      'Handout Master',
      'Notes Master',
    ])
    await view.getByRole('menuitemradio', { name: 'Handout Master' }).click()
    await expect(title).toHaveText('Handout Master')
    await expect(view).toHaveAttribute('data-master', 'handout')
    await title.click()
    await view.getByRole('menuitemradio', { name: 'Notes Master' }).click()
    await expect(title).toHaveText('Notes Master')
    await view.locator('.master-close-btn').click()
    await expect(view).toHaveCount(0)
    await page.evaluate(() => window.slidesApi.save())
  } finally {
    await close(app, dir)
  }
})
