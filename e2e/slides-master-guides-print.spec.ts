import {
  test,
  expect,
  _electron as electron,
  type ElectronApplication,
  type Locator,
  type Page,
} from '@playwright/test'
import { mkdtemp, readFile, writeFile, rm } from 'node:fs/promises'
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
 * Guides on the slide master and its layouts, kept where PowerPoint keeps
 * them; a guide's own right-click menu with its colour; and the Print dialog's
 * layouts and options. Everything is reached through the application menu, the
 * right-click menu or the dialog itself, which are the same at every window width.
 */

const FIXTURE = resolve('packages/pptx-engine/tests/fixtures/01_standard_business.pptx')
const MASTER_URI = '{27BBF7A9-308A-43DC-89C8-2F10F3537804}'
const LAYOUT_URI = '{DCECCB84-F9BA-43D5-87BE-67443E8EF086}'

interface Deck {
  app: ElectronApplication
  page: Page
  dir: string
  pptx: string
}

async function openDeck(): Promise<Deck> {
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-master-guides-'))
  const pptx = join(dir, 'deck.pptx')
  await writeFile(pptx, await readFile(FIXTURE))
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
  const page = await app.firstWindow()
  await expect(page.locator('.stage-wrap canvas').first()).toBeVisible({ timeout: 30_000 })
  return { app, page, dir, pptx }
}

async function closeDeck({ app, dir }: Deck): Promise<void> {
  try {
    app.process().kill('SIGKILL')
  } catch {
    // already gone
  }
  await rm(dir, { recursive: true, force: true }).catch(() => {})
}

const menuClick = (app: ElectronApplication, path: string[]): Promise<boolean> =>
  app.evaluate(({ Menu }, labels) => {
    let items = Menu.getApplicationMenu()?.items ?? []
    let item: Electron.MenuItem | undefined
    for (const label of labels) {
      item = items.find((entry) => entry.label === label)
      items = item?.submenu?.items ?? []
    }
    if (!item?.enabled) return false
    item.click()
    return true
  }, path)

async function parts(pptx: string, like: RegExp): Promise<Array<[string, string]>> {
  const zip = await JSZip.loadAsync(await readFile(pptx))
  const names = Object.keys(zip.files)
    .filter((name) => like.test(name))
    .sort()
  return Promise.all(names.map(async (name) => [name, await zip.file(name)!.async('string')]))
}

const guideList = (xml: string, uri: string): string[] =>
  [
    ...(xml.split(`uri="${uri}"`)[1]?.split('</p:ext>')[0] ?? '').matchAll(
      /<p15:guide\b[^>]*>.*?<\/p15:guide>/g,
    ),
  ].map((m) => m[0])

/** presses a guide a little way in from its end, clear of the guides that cross it */
async function pressGuide(
  page: Page,
  line: import('@playwright/test').Locator,
  how: 'right' | 'double',
): Promise<void> {
  const b = (await line.boundingBox())!
  const at: [number, number] =
    b.width > b.height ? [b.x + 30, b.y + b.height / 2] : [b.x + b.width / 2, b.y + 30]
  if (how === 'double') await page.mouse.dblclick(...at)
  else await page.mouse.click(...at, { button: 'right' })
}

/**
 * Presses a row of a flyout where it is. The flyout closes when the pointer leaves its row, and
 * a pointer travelling to it can cross the gap between the two while the flyout is still settling.
 */
const pick = async (row: import('@playwright/test').Locator): Promise<void> => {
  await expect(row).toBeVisible()
  await row.evaluate((el: HTMLElement) => el.click())
}

/** the colour a guide is drawn in */
const colourOf = (line: import('@playwright/test').Locator) =>
  line.evaluate((el) => getComputedStyle(el).getPropertyValue('--slides-guide-color').trim())

const save = (page: Page) => page.evaluate(() => window.slidesApi.save())
const size = (app: ElectronApplication, w: number, h: number) =>
  app.evaluate(
    ({ BrowserWindow }, [w, h]) => BrowserWindow.getAllWindows()[0]!.setContentSize(w, h),
    [w, h] as const,
  )

for (const width of [1100, 1600]) {
  test(`guides of the slide master and a layout are added, moved, coloured, deleted and kept in the file (${width} px)`, async () => {
    test.setTimeout(240_000)
    const deck = await openDeck()
    const { app, page } = deck
    try {
      await size(app, width, 800)
      await expect
        .poll(() => menuClick(app, ['View', 'Master', 'Slide Master']), { timeout: 20_000 })
        .toBe(true)
      const master = page.locator('.master-view')
      await expect(master).toBeVisible({ timeout: 20_000 })
      const lines = (kind: string) => master.locator(`.guide-line[data-guide="${kind}"]`)
      const stage = master.locator('.stage-rel')
      await expect(lines('master')).toHaveCount(0)

      // the right-click menu of the master adds the guides: the first of each through the centre
      // a spot of the page on screen that no shape covers: its right-click menu is the page's own
      const empty = async () => {
        const b = (await stage.boundingBox())!
        const right = Math.min(b.x + b.width, await page.evaluate(() => window.innerWidth))
        const bottom = Math.min(b.y + b.height, await page.evaluate(() => window.innerHeight))
        const spots: Array<[number, number]> = [
          [right - 8, b.y + 6],
          [b.x + 8, b.y + 6],
          [b.x + 8, bottom - 8],
          [right - 8, bottom - 8],
          [(b.x + right) / 2, b.y + 6],
        ]
        for (const [x, y] of spots) {
          await page.mouse.click(x, y, { button: 'right' })
          const row = page.locator('.ctx-item', { hasText: /^Grid and Guides/ })
          if (await row.isVisible().catch(() => false)) return
          await page.keyboard.press('Escape')
        }
        throw new Error('no empty spot on the page to right-click')
      }
      const add = async (label: string) => {
        await empty()
        await page.locator('.ctx-item', { hasText: /^Grid and Guides/ }).hover()
        await pick(page.locator('.ctx-submenu .ctx-item', { hasText: label }))
      }
      await add('Add Vertical Guide')
      await expect(lines('master')).toHaveCount(1)
      await add('Add Horizontal Guide')
      await add('Add Vertical Guide')
      await expect(lines('master')).toHaveCount(3)
      await expect.poll(() => colourOf(lines('master').first())).toBe('#F26B43')
      await page.screenshot({ path: `e2e/artifacts/screenshots/slides-master-guides-${width}.png` })

      // the first of each goes through the centre of the 13.33in slide: 3840 and 2160 eighths of a point
      // a guide's own menu: the two adds, Color and Delete; the colour picked is the guide's
      await pressGuide(page, lines('master').nth(1), 'right')
      await expect(
        page.locator('.ctx-menu').first().locator('> .ctx-item, > .ctx-sub-host > .ctx-item'),
      ).toHaveText(['Add Vertical Guide', 'Add Horizontal Guide', /^Color/, 'Delete'])
      await page.locator('.ctx-item', { hasText: /^Color/ }).hover()
      await page.screenshot({ path: `e2e/artifacts/screenshots/slides-guide-menu-${width}.png` })
      await pick(page.locator('.ctx-submenu .ctx-swatch[aria-label="#0070C0"]'))
      await expect.poll(() => colourOf(lines('master').nth(1))).toBe('#0070C0')

      // dragged: the guide moves; double-clicked: it goes
      const third = lines('master').nth(2)
      const b = (await third.boundingBox())!
      const s = (await stage.boundingBox())!
      await page.mouse.move(b.x + b.width / 2, s.y + s.height * 0.3)
      await page.mouse.down()
      await page.mouse.move(s.x + s.width * 0.25, s.y + s.height * 0.3, { steps: 4 })
      await page.mouse.up()
      await expect
        .poll(async () => ((await third.boundingBox())!.x + 4 - s.x) / s.width, { timeout: 10_000 })
        .toBeCloseTo(0.25, 1)

      // a layout has guides of its own, in its own colour, over the master's
      await master.locator('.master-thumb-layout').first().click()
      await expect(lines('layout')).toHaveCount(0)
      await expect(lines('master')).toHaveCount(3)
      await add('Add Horizontal Guide')
      await add('Add Horizontal Guide')
      await expect(lines('layout')).toHaveCount(2)
      await expect.poll(() => colourOf(lines('layout').first())).toBe('#FBAE40')
      await pressGuide(page, lines('layout').nth(1), 'double')
      await expect(lines('layout')).toHaveCount(1)
      // the master's guides are not the layout's to move
      await expect(lines('master').first()).not.toHaveClass(/guide-draggable/)

      // a shape edited on the layout afterwards keeps the guides in the part
      await master.locator('.master-close-btn').click()
      await expect(master).toHaveCount(0)
      await save(page)
      const [[, masterXml]] = await parts(deck.pptx, /^ppt\/slideMasters\/slideMaster1\.xml$/)
      expect(guideList(masterXml!, MASTER_URI)).toEqual([
        '<p15:guide id="1" pos="3840" userDrawn="1"><p15:clr><a:srgbClr val="F26B43"/></p15:clr></p15:guide>',
        '<p15:guide id="2" orient="horz" pos="2160" userDrawn="1"><p15:clr><a:srgbClr val="0070C0"/></p15:clr></p15:guide>',
        expect.stringMatching(
          /^<p15:guide id="3" pos="(?:1[89]|20)\d\d" userDrawn="1"><p15:clr><a:srgbClr val="F26B43"\/><\/p15:clr><\/p15:guide>$/,
        ),
      ])
      const layouts = await parts(deck.pptx, /^ppt\/slideLayouts\/slideLayout\d+\.xml$/)
      const withGuides = layouts.filter(([, xml]) => xml.includes(LAYOUT_URI))
      expect(withGuides).toHaveLength(1)
      expect(guideList(withGuides[0]![1], LAYOUT_URI)).toEqual([
        '<p15:guide id="1" orient="horz" pos="2160" userDrawn="1"><p15:clr><a:srgbClr val="FBAE40"/></p15:clr></p15:guide>',
      ])
      // the slides' own list is another one, and was not written
      const [[, pres]] = await parts(deck.pptx, /^ppt\/presentation\.xml$/)
      expect(pres).not.toContain('sldGuideLst')

      // in Normal view the slide shows its master's guides, and they are not editable there
      const normal = page.locator('.stage-wrap').first()
      await expect(normal.locator('.guide-line[data-guide="master"]')).toHaveCount(3)
      await expect(normal.locator('.guide-line[data-guide="master"].guide-draggable')).toHaveCount(
        0,
      )
      await expect(normal.locator('.guide-line[data-guide="slide"]')).toHaveCount(2)
      await page.screenshot({
        path: `e2e/artifacts/screenshots/slides-normal-master-guides-${width}.png`,
      })

      // reopened in the master view, the guides are read from the file
      await expect
        .poll(() => menuClick(app, ['View', 'Master', 'Slide Master']), { timeout: 20_000 })
        .toBe(true)
      await expect(lines('master')).toHaveCount(3)
      await expect.poll(() => colourOf(lines('master').nth(1))).toBe('#0070C0')
      // Delete from the guide's menu
      await pressGuide(page, lines('master').nth(0), 'right')
      await page.locator('.ctx-item', { hasText: /^Delete$/ }).click()
      await expect(lines('master')).toHaveCount(2)
    } finally {
      await closeDeck(deck)
    }
  })
}

test("a slide guide's menu and colour in Normal view; the colour is written as PowerPoint writes one", async () => {
  test.setTimeout(240_000)
  const deck = await openDeck()
  const { app, page } = deck
  try {
    await size(app, 1100, 800)
    expect(await menuClick(app, ['View', 'Grid and Guides', 'Guides'])).toBe(true)
    const lines = page.locator('.stage-wrap .guide-line[data-guide="slide"]')
    await expect(lines).toHaveCount(2)
    await expect.poll(() => colourOf(lines.first())).toBe('#A4A3A4')
    await pressGuide(page, lines.first(), 'right')
    await expect(
      page.locator('.ctx-menu').first().locator('> .ctx-item, > .ctx-sub-host > .ctx-item'),
    ).toHaveText(['Add Vertical Guide', 'Add Horizontal Guide', /^Color/, 'Delete'])
    await page.locator('.ctx-item', { hasText: /^Color/ }).hover()
    await pick(page.locator('.ctx-submenu .ctx-swatch[aria-label="#FF0000"]'))
    await expect.poll(() => colourOf(lines.first())).toBe('#FF0000')
    await pressGuide(page, lines.first(), 'right')
    await page.locator('.ctx-item', { hasText: /^Add Vertical Guide$/ }).click()
    await expect(lines).toHaveCount(3)
    await save(page)
    const [[, pres]] = await parts(deck.pptx, /^ppt\/presentation\.xml$/)
    expect(pres).toContain('<p15:clr><a:srgbClr val="FF0000"/></p15:clr></p15:guide>')
    expect(pres!.match(/<p15:guide /g)).toHaveLength(3)
    // Delete takes the guide that was right-clicked
    await pressGuide(page, lines.nth(1), 'right')
    await page.locator('.ctx-item', { hasText: /^Delete$/ }).click()
    await expect(lines).toHaveCount(2)
  } finally {
    await closeDeck(deck)
  }
})

async function pickLayout(dialog: Locator, value: string): Promise<void> {
  await dialog.getByRole('button', { name: 'Layout', exact: true }).click()
  await dialog.locator(`[role="option"][data-value="${value}"]`).click()
}

for (const width of [720, 1100, 1600]) {
  test(`the Print dialog has PowerPoint's layouts and options, and each reaches the preview (${width} px)`, async () => {
    test.setTimeout(240_000)
    const deck = await openDeck()
    const { app, page } = deck
    try {
      await size(app, width, 800)
      expect(await menuClick(app, ['File', 'Print…'])).toBe(true)
      const dialog = page.locator('.modal.print-dialog')
      await expect(dialog).toBeVisible({ timeout: 20_000 })
      const frame = dialog.frameLocator('iframe')
      await expect(frame.locator('.page').first()).toBeVisible({ timeout: 60_000 })
      const layout = dialog.getByRole('button', { name: 'Layout', exact: true })
      const layoutItems = dialog.getByRole('listbox').getByRole('option')
      const orientation = (value: string) =>
        dialog.locator(`input[name="print-orientation"][value="${value}"]`)
      const frameBox = dialog.locator('input[name="print-frame"]')
      const numbers = dialog.locator('input[name="print-numbers"]')

      await layout.click()
      await expect(layoutItems).toHaveText([
        'Slides',
        'Handouts (2 slides per page)',
        'Handouts (3 slides per page)',
        'Handouts (4 slides per page)',
        'Handouts (6 slides per page)',
        'Handouts (9 slides per page)',
        'Notes',
        'Outline',
      ])
      // Escape closes the open list alone
      await page.keyboard.press('Escape')
      await expect(layoutItems).toHaveCount(0)
      await expect(dialog).toBeVisible()
      await expect(dialog.locator('.print-range label.print-radio')).toHaveText([
        'Print all slides',
        'Print slides range',
        'Print selected slides',
        'Print custom shows',
      ])

      // Slides: across the page, Frame slides offered and off, slide numbers greyed
      await expect(layout).toHaveAttribute('data-value', 'full')
      await expect(orientation('landscape')).toBeChecked()
      await expect(frameBox).toBeEnabled()
      await expect(frameBox).not.toBeChecked()
      await expect(numbers).toBeDisabled()
      await expect(dialog.locator('input[name="print-hidden"]')).toBeDisabled()
      const slideCount = await frame.locator('.page').count()
      expect(slideCount).toBeGreaterThan(2)
      await orientation('portrait').check()
      await expect
        .poll(
          () =>
            frame
              .locator('.page')
              .first()
              .evaluate((el) => el.clientHeight > el.clientWidth),
          { timeout: 15_000 },
        )
        .toBe(true)

      // Handouts: upright, framed and numbered until unticked
      await pickLayout(dialog, 'handout3')
      await expect(frame.locator('.page.handout.h3').first()).toBeVisible({ timeout: 15_000 })
      await expect(frameBox).toBeChecked()
      await expect(numbers).toBeChecked()
      await expect(frame.locator('.cell .num').first()).toHaveText('1')
      await expect(frame.locator('.cell img').first()).toHaveCSS('border-top-style', 'solid')
      await page.screenshot({
        path: `e2e/artifacts/screenshots/slides-print-handouts-${width}.png`,
      })
      await numbers.uncheck()
      await frameBox.uncheck()
      await expect(frame.locator('.cell .num')).toHaveCount(0)
      await expect(frame.locator('.cell img').first()).toHaveCSS('border-top-style', 'none')

      // Notes and Outline: upright, both boxes greyed
      await pickLayout(dialog, 'notes')
      await expect(frame.locator('.page.notes').first()).toBeVisible({ timeout: 15_000 })
      await expect(frameBox).toBeDisabled()
      await expect(numbers).toBeDisabled()
      await pickLayout(dialog, 'outline')
      await expect(frame.locator('.page.outline').first()).toBeVisible({ timeout: 15_000 })
      await expect(frameBox).toBeDisabled()
      await expect(numbers).toBeDisabled()
      await expect(frame.locator('.ol')).toHaveCount(slideCount)
      await expect(frame.locator('.ol-num').first()).toHaveText('1')
      await expect(frame.locator('.ol-title').first()).not.toHaveText('')
      await expect(frame.locator('img')).toHaveCount(0)
      await page.screenshot({ path: `e2e/artifacts/screenshots/slides-print-outline-${width}.png` })

      // the range: From and to, then the selected slide
      await dialog.locator('input[name="print-from"]').fill('2')
      await dialog.locator('input[name="print-to"]').fill('3')
      await expect(dialog.locator('input[name="print-range"][value="range"]')).toBeChecked()
      await expect(frame.locator('.ol-num')).toHaveText(['2', '3'])
      await dialog.locator('input[name="print-to"]').fill('1')
      for (const end of ['print-from', 'print-to'])
        await expect(dialog.locator(`input[name="${end}"]`)).toHaveAttribute('aria-invalid', 'true')
      await dialog.locator('input[name="print-from"]').fill('99')
      await expect(dialog.locator('input[name="print-from"]')).toHaveAttribute(
        'aria-invalid',
        'true',
      )
      await expect(dialog.locator('input[name="print-to"]')).toHaveAttribute(
        'aria-invalid',
        'false',
      )
      await dialog.locator('input[name="print-range"][value="selected"]').check()
      await expect(frame.locator('.ol-num')).toHaveText(['1'])
      await expect(dialog.locator('input[name="print-range"][value="show"]')).toBeDisabled()

      // Header/Footer… opens the Header and Footer dialog over it; Escape there leaves Print open
      await dialog.locator('button[name="print-header-footer"]').click()
      const hf = page.locator('.modal', { hasText: 'Header and Footer' }).first()
      await expect(hf).toBeVisible()
      await expect(dialog).toBeHidden()
      await page.keyboard.press('Escape')
      await expect(hf).toHaveCount(0)
      await expect(dialog).toBeVisible()
      await expect(layout).toHaveAttribute('data-value', 'outline')
      await expect(frame.locator('.ol-num')).toHaveText(['1'], { timeout: 60_000 })

      // nothing of the dialog is cut off at this width
      const box = (await dialog.boundingBox())!
      expect(box.x).toBeGreaterThanOrEqual(0)
      expect(box.x + box.width).toBeLessThanOrEqual(width)
      const options = dialog.locator('.print-options')
      expect(await options.evaluate((el) => el.scrollWidth <= el.clientWidth)).toBe(true)
      await page.keyboard.press('Escape')
      await expect(dialog).toHaveCount(0)
    } finally {
      await closeDeck(deck)
    }
  })
}

test('Header/Footer… from Print: after OK and after Cancel the preview shows pages again and every layout prints', async () => {
  test.setTimeout(240_000)
  const deck = await openDeck()
  const { app, page } = deck
  try {
    await size(app, 1100, 800)
    // the job is taken in the main process instead of going to a printer
    await app.evaluate(({ ipcMain }) => {
      const taken: string[] = []
      ;(globalThis as { printed?: string[] }).printed = taken
      ipcMain.removeHandler('slides:print')
      ipcMain.handle('slides:print', (_e, op: { layout?: string; pngsBase64: string[] }) => {
        taken.push(`${op.layout}:${op.pngsBase64.length}`)
        return { ok: true }
      })
    })
    const errors: string[] = []
    page.on('pageerror', (err) => errors.push(String(err)))
    const dialog = page.locator('.modal.print-dialog')
    const frame = dialog.frameLocator('iframe')
    const hf = page.locator('.modal', { hasText: 'Header and Footer' }).first()
    const pageOf: Record<string, string> = {
      full: '.page.full img',
      handout3: '.page.handout.h3 .cell img',
      notes: '.page.notes img',
      outline: '.page.outline .ol',
    }
    const shown = async (layout: string) => {
      await expect(dialog).toBeVisible()
      await expect(frame.locator(pageOf[layout]!).first()).toBeVisible({ timeout: 60_000 })
      if (layout === 'outline') return
      // the pictures are there, not addresses that were let go
      await expect
        .poll(
          () =>
            frame
              .locator(pageOf[layout]!)
              .first()
              .evaluate((img: HTMLImageElement) => img.complete && img.naturalWidth > 0),
          { timeout: 30_000 },
        )
        .toBe(true)
    }
    let slides = 0
    for (const layout of Object.keys(pageOf)) {
      await expect.poll(() => menuClick(app, ['File', 'Print…']), { timeout: 20_000 }).toBe(true)
      await pickLayout(dialog, layout)
      await shown(layout)

      // Cancel: nothing changed, the same pages are back
      await dialog.locator('button[name="print-header-footer"]').click()
      await expect(hf).toBeVisible()
      await expect(dialog).toBeHidden()
      await hf.locator('.modal-actions button', { hasText: /^Cancel$/ }).click()
      await expect(hf).toHaveCount(0)
      await shown(layout)

      // OK with a change: the slides are drawn again and the pages come back
      await dialog.locator('button[name="print-header-footer"]').click()
      await expect(hf).toBeVisible()
      await hf
        .locator('label', { hasText: /^Slide number$/ })
        .first()
        .locator('input')
        .click()
      await hf.locator('.modal-actions button', { hasText: /^Apply to All$/ }).click()
      await expect(hf).toHaveCount(0)
      await shown(layout)
      await expect(dialog.getByRole('button', { name: 'Layout', exact: true })).toHaveAttribute(
        'data-value',
        layout,
      )

      slides ||= await page.evaluate(async () => (await window.slidesApi.getRenderSlides())!.length)
      await dialog.locator('.modal-actions button.primary').click()
      await expect(dialog).toHaveCount(0, { timeout: 30_000 })
    }
    expect(await app.evaluate(() => (globalThis as { printed?: string[] }).printed)).toEqual(
      Object.keys(pageOf).map((layout) => `${layout}:${slides}`),
    )
    expect(errors).toEqual([])
  } finally {
    await closeDeck(deck)
  }
})

test('an edit made from Print reaches the preview and the printout: the handout and notes header, and a slide footer', async () => {
  test.setTimeout(240_000)
  const deck = await openDeck()
  const { app, page } = deck
  try {
    await size(app, 1100, 800)
    // the print window's own print call is answered here, keeping the document it was handed
    await app.evaluate(({ app }) => {
      const printed: string[] = []
      ;(globalThis as { printedHtml?: string[] }).printedHtml = printed
      app.on('browser-window-created', (_e, win) => {
        win.webContents.print = ((_options: unknown, done?: (ok: boolean, why: string) => void) => {
          void win.webContents
            .executeJavaScript('document.documentElement.outerHTML')
            .then((html: string) => {
              printed.push(html)
              done?.(true, '')
            })
        }) as typeof win.webContents.print
      })
    })
    const printedHtml = () =>
      app.evaluate(() => (globalThis as { printedHtml?: string[] }).printedHtml ?? [])
    const dialog = page.locator('.modal.print-dialog')
    const frame = dialog.frameLocator('iframe')
    const hf = page.locator('.modal', { hasText: 'Header and Footer' }).first()
    const openPrint = async (layout: string) => {
      await expect.poll(() => menuClick(app, ['File', 'Print…']), { timeout: 20_000 }).toBe(true)
      await pickLayout(dialog, layout)
      await expect(frame.locator('.page').first()).toBeVisible({ timeout: 60_000 })
    }
    const print = async (): Promise<string> => {
      const before = (await printedHtml()).length
      await dialog.locator('.modal-actions button.primary').click()
      await expect(dialog).toHaveCount(0, { timeout: 30_000 })
      await expect
        .poll(async () => (await printedHtml()).length, { timeout: 30_000 })
        .toBe(before + 1)
      return (await printedHtml())[before]!
    }

    // Handouts: the header typed on the Notes and Handouts tab is on the pages once it is written
    await openPrint('handout3')
    await expect(frame.locator('.pf', { hasText: 'Board pack' })).toHaveCount(0)
    await dialog.locator('button[name="print-header-footer"]').click()
    await expect(hf).toBeVisible()
    await hf.getByRole('tab', { name: 'Notes & Handouts' }).click()
    const headerBox = hf.locator('label', { hasText: /^Header$/ }).locator('input')
    if (!(await headerBox.isChecked())) await headerBox.click()
    await hf.locator('input[aria-label="Header"]').fill('Board pack')
    await hf.locator('.modal-actions button.primary').click()
    await expect(hf).toHaveCount(0)
    await expect(dialog).toBeVisible()
    await expect(frame.locator('.page.handout .pf', { hasText: 'Board pack' }).first()).toBeVisible(
      {
        timeout: 30_000,
      },
    )
    expect(await print()).toMatch(/<div class="pf"[^>]*>Board pack<\/div>/)

    // Notes: a later change of the same header, made over the Notes layout
    await openPrint('notes')
    await expect(frame.locator('.page.notes .pf', { hasText: 'Board pack' }).first()).toBeVisible({
      timeout: 30_000,
    })
    await dialog.locator('button[name="print-header-footer"]').click()
    await hf.getByRole('tab', { name: 'Notes & Handouts' }).click()
    await hf.locator('input[aria-label="Header"]').fill('Final pack')
    await hf.locator('.modal-actions button.primary').click()
    await expect(hf).toHaveCount(0)
    await expect(frame.locator('.page.notes .pf', { hasText: 'Final pack' }).first()).toBeVisible({
      timeout: 30_000,
    })
    await expect(frame.locator('.pf', { hasText: 'Board pack' })).toHaveCount(0)
    const notesHtml = await print()
    expect(notesHtml).toMatch(/<div class="pf"[^>]*>Final pack<\/div>/)
    expect(notesHtml).not.toContain('Board pack')

    // Slides: a footer is part of the slide's picture, which is drawn again and printed
    const firstPicture = (html: string) =>
      /<div class="page full"><img src="([^"]+)"/.exec(html)?.[1]
    await openPrint('full')
    const plain = firstPicture(await print())
    expect(plain).toMatch(/^data:image\/png;base64,/)
    await openPrint('full')
    await dialog.locator('button[name="print-header-footer"]').click()
    await expect(hf).toBeVisible()
    const footerBox = hf.getByRole('checkbox', { name: 'Footer' })
    if (!(await footerBox.isChecked())) await footerBox.click()
    await hf.getByRole('textbox', { name: 'Footer' }).fill('Confidential')
    await hf.locator('.modal-actions button', { hasText: /^Apply to All$/ }).click()
    await expect(hf).toHaveCount(0)
    await expect(frame.locator('.page.full img').first()).toBeVisible({ timeout: 60_000 })
    const withFooter = firstPicture(await print())
    expect(withFooter).toMatch(/^data:image\/png;base64,/)
    expect(withFooter).not.toBe(plain)
  } finally {
    await closeDeck(deck)
  }
})
